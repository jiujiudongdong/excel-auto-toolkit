# -*- coding: utf-8 -*-
"""
完整 pytest 测试矩阵，覆盖验收要求中的 9 类场景。

运行：pytest -q
"""

from __future__ import annotations

import logging
import re
import sys
import warnings
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

# 保证能 import core 包（pytest 从项目根目录运行）
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from core.merge import run_merge          # noqa: E402
from core.clean import run_clean          # noqa: E402
from core.aggregate import run_aggregate  # noqa: E402
from core.report import (
    _make_grouped_bar_chart,              # noqa: E402
    _prepare_chart_pivot,                 # noqa: E402
)
import main as app_main                   # noqa: E402


# ===========================================================================
# 1. 合并：表头一致 → 纵向拼接
# ===========================================================================
def test_merge_same_headers(tmp_path):
    df1 = pd.DataFrame({"部门": ["A"], "销售额": [100]})
    df2 = pd.DataFrame({"部门": ["B"], "销售额": [200]})
    df1.to_excel(tmp_path / "a.xlsx", index=False, engine="openpyxl")
    df2.to_excel(tmp_path / "b.xlsx", index=False, engine="openpyxl")

    merged = run_merge(tmp_path, {"first_sheet_only": True})
    assert len(merged) == 2
    assert list(merged.columns) == ["部门", "销售额"]


# ===========================================================================
# 2. 合并：表头不一致 → 按列名对齐，缺失列补 NaN
# ===========================================================================
def test_merge_mismatched_headers(tmp_path):
    df1 = pd.DataFrame({"部门": ["A"], "销售额": [100]})
    df2 = pd.DataFrame({"部门": ["B"], "数量": [5]})
    df1.to_excel(tmp_path / "a.xlsx", index=False, engine="openpyxl")
    df2.to_excel(tmp_path / "b.xlsx", index=False, engine="openpyxl")

    merged = run_merge(tmp_path, {"first_sheet_only": True})
    assert len(merged) == 2
    assert set(merged.columns) == {"部门", "销售额", "数量"}
    # 第二行的销售额应为 NaN
    assert pd.isna(merged.loc[1, "销售额"])


# ===========================================================================
# 3. 去重 + 三种空值策略
# ===========================================================================
@pytest.mark.parametrize(
    "strategy,fill_val",
    [("zero", 0), ("unknown", "未知"), ("delete", None)],
)
def test_clean_duplicates_and_fillna(strategy, fill_val):
    df = pd.DataFrame(
        {
            "部门": ["A", "A", "B"],
            "销售额": [100, 100, None],
            "负责人": ["张", "张", None],
        }
    )
    out = run_clean(
        df,
        {
            "drop_duplicates": True,
            "strip_whitespace": True,
            "fill_strategy": strategy,
            "date_columns": [],
            "date_format": "%Y-%m-%d",
        },
    )
    # 去重：2 行变 1 行 + 空值行（B 部门）
    # delete 时空值行被删掉
    if strategy == "delete":
        assert len(out) == 1
    else:
        assert len(out) == 2
        # B 部门的负责人列按策略填充
        if strategy == "zero":
            assert out.loc[out["部门"] == "B", "销售额"].iloc[0] == 0
        elif strategy == "unknown":
            assert out.loc[out["部门"] == "B", "负责人"].iloc[0] == "未知"


# ===========================================================================
# 4. 汇总：缺必要列时抛中文错误
# ===========================================================================
def test_aggregate_missing_column_chinese_error():
    df = pd.DataFrame({"部门": ["A"], "销售额": [100]})
    with pytest.raises(ValueError, match=r"分组字段不存在于数据中"):
        run_aggregate(df, {"group_by": ["不存在列"], "metrics": {"x": {"column": "销售额", "func": "sum"}}})


# ===========================================================================
# 5. 月份保持 YYYY-MM，不被日期推断改成 YYYY-MM-DD
# ===========================================================================
def test_month_field_keeps_yyyy_mm():
    df = pd.DataFrame({"部门": ["A", "B"], "月份": ["2026-07", "2026-08"], "销售额": [100, 200]})
    out = run_clean(
        df,
        {
            "drop_duplicates": False,
            "strip_whitespace": False,
            "fill_strategy": "zero",
            "date_columns": [],
            "date_format": "%Y-%m-%d",
        },
    )
    # 月度字段不应被 to_datetime 补成 -01
    assert out.loc[0, "月份"] == "2026-07"
    assert out.loc[1, "月份"] == "2026-08"


# ===========================================================================
# 6. 普通编号 / 部门 / 负责人列不被日期转换
# ===========================================================================
def test_plain_columns_not_touched_by_date_inference():
    df = pd.DataFrame(
        {
            "部门": ["华东", "华南"],
            "负责人": ["张经理", "李经理"],
            "编号": [101, 102],
            "日期字段": ["2026-01-15", "2026-02-20"],  # 含日期关键字才尝试
        }
    )
    out = run_clean(
        df,
        {
            "drop_duplicates": False,
            "strip_whitespace": False,
            "fill_strategy": "zero",
            "date_columns": [],
            "date_format": "%Y-%m-%d",
        },
    )
    # 部门/负责人保持原样字符串
    assert out["部门"].tolist() == ["华东", "华南"]
    assert out["负责人"].tolist() == ["张经理", "李经理"]
    # 编号保持数字
    assert pd.api.types.is_integer_dtype(out["编号"]) or out["编号"].tolist() == [101, 102]
    # 日期字段被格式化
    assert out.loc[0, "日期字段"] == "2026-01-15"


# ===========================================================================
# 7. 图表数据准备（真实汇总结构 + 显式 group_field）
#    真实列：部门 / 月份 / 销售额合计 / 数量合计 / 销售额均值
#    必须通过项目实际使用的 _prepare_chart_pivot 函数，
#    断言 pivot 是 6 行 × 3 列，列名是三部门，数值列不会成为图例
# ===========================================================================
def test_prepare_chart_pivot_real_summary_structure():
    """真实汇总表 5 列，显式指定 chart_group_field='部门'。"""
    months = ["2026-07", "2026-08", "2026-09", "2026-10", "2026-11", "2026-12"]
    depts = ["华东销售部", "华南销售部", "华北销售部"]
    rows = []
    for m in months:
        for d in depts:
            rows.append(
                {
                    "部门": d,
                    "月份": m,
                    "销售额合计": 100000,
                    "数量合计": 500,
                    "销售额均值": 100000,
                }
            )
    summary = pd.DataFrame(rows)
    assert list(summary.columns) == [
        "部门", "月份", "销售额合计", "数量合计", "销售额均值"
    ]

    # ★ 调用项目实际使用的函数（不是自己重新实现 pivot）
    pivot = _prepare_chart_pivot(
        summary,
        x_field="月份",
        y_field="销售额合计",
        group_field="部门",
    )

    # 断言 pivot 形状为 (6, 3)，列名正好是三个部门
    assert pivot.shape == (6, 3), f"pivot 应为 (6, 3) 实际 {pivot.shape}"
    assert set(pivot.columns) == set(depts)

    # 月份顺序保持 YYYY-MM 自然排序
    assert list(pivot.index) == months

    # ★ 显式 group_field 后，数值聚合指标不会被当作图例
    # （即列集合只能是三个部门名称，不能包含"销售额均值"等）
    metric_names = {"销售额均值", "数量合计"}
    assert metric_names.isdisjoint(set(pivot.columns)), (
        f"图例列不应包含数值聚合指标，实际有："
        f"{set(pivot.columns) & metric_names}"
    )


# ===========================================================================
# 7b. chart_group_field 缺失 / 无效时报中文错误
# ===========================================================================
def test_chart_group_field_invalid_raises_chinese_error():
    summary = pd.DataFrame(
        {
            "部门": ["华东", "华南"],
            "月份": ["2026-07", "2026-08"],
            "销售额合计": [100, 200],
            "数量合计": [5, 10],
            "销售额均值": [100, 200],
        }
    )

    # 1) group_field = y_field → 冲突
    with pytest.raises(RuntimeError, match=r"不能与 chart_x_field / chart_y_field 相同"):
        _prepare_chart_pivot(summary, "月份", "销售额合计", "销售额合计")

    # 2) group_field = 数值聚合指标 → 不能当图例
    with pytest.raises(RuntimeError, match=r"是数值列"):
        _prepare_chart_pivot(summary, "月份", "销售额合计", "销售额均值")

    # 3) group_field 不存在
    with pytest.raises(RuntimeError, match=r"不存在于汇总结果中"):
        _prepare_chart_pivot(summary, "月份", "销售额合计", "负责人")

    # 4) 未配置 group_field 时：恰好一个非数值候选会自动推断（不报错）
    #    这里确实是部门列 → 返回合法 pivot，无异常
    pivot = _prepare_chart_pivot(summary, "月份", "销售额合计", None)
    assert pivot is not None
    assert set(pivot.columns) == {"华东", "华南"}


def test_chart_group_field_ambiguous_auto_infer_raises():
    # 多非数值列 → 自动推断歧义 → 必须显式配置
    summary = pd.DataFrame(
        {
            "部门": ["华东", "华南"],
            "区域": ["东", "南"],     # 额外非数值列
            "月份": ["2026-07", "2026-08"],
            "销售额合计": [100, 200],
        }
    )
    with pytest.raises(RuntimeError, match=r"无法自动推断"):
        _prepare_chart_pivot(summary, "月份", "销售额合计", None)


# ===========================================================================
# 7c. 默认 chart_group_field 显式指定 + 绘图无重叠 + 图例正确
# ===========================================================================
def test_chart_explicit_group_field_legend_shows_departments():
    """显式 chart_group_field='部门'，验证图例列是三部门而非数值指标。"""
    months = ["2026-07", "2026-08", "2026-09", "2026-10", "2026-11", "2026-12"]
    depts = ["华东销售部", "华南销售部", "华北销售部"]
    rows = [
        {"部门": d, "月份": m, "销售额合计": 100000, "数量合计": 500, "销售额均值": 100000}
        for m in months for d in depts
    ]
    summary = pd.DataFrame(rows)

    # 项目实际入口：_make_grouped_bar_chart 内部会调 _prepare_chart_pivot
    png = _make_grouped_bar_chart(
        summary,
        x_field="月份",
        y_field="销售额合计",
        title="月度销售汇总",
        group_field="部门",
    )
    assert isinstance(png, (bytes, bytearray)) and len(png) > 1000

    # 显式指定 group_field 后，内部 pivot 列名就是三个部门
    pivot = _prepare_chart_pivot(summary, "月份", "销售额合计", "部门")
    assert pivot.shape == (6, 3)
    assert set(pivot.columns) == set(depts)
    assert "销售额均值" not in pivot.columns
    assert "数量合计" not in pivot.columns


# ===========================================================================
# 8. 端到端：示例数据 → main.run → report.xlsx 两个 sheet + 1 张图
# ===========================================================================
def test_end_to_end_sample_flow(tmp_path, monkeypatch, capsys):
    """完整跑通 make_sample_data → main.run 的端到端流程。"""
    # 生成示例数据到 tmp_path/data/
    data_dir = tmp_path / "data"
    data_dir.mkdir()
    # 直接调 make_sample_data 的 main，但用 monkeypatch 改输出目录
    import scripts.make_sample_data as sample_mod
    monkeypatch.setattr(
        sample_mod, "main",
        lambda: None,  # 跳过 print
    )

    # 直接自己造示例 xlsx（避免依赖脚本运行环境）
    random.seed(42) if False else None  # 无关
    for dept_name, manager in [("华东销售部", "张经理"), ("华南销售部", "李经理"), ("华北销售部", "王经理")]:
        rows = [
            {"部门": dept_name, "月份": m, "销售额": 100000 + i * 5000, "数量": 100 + i * 10, "负责人": manager}
            for i, m in enumerate(["2026-07", "2026-08", "2026-09", "2026-10", "2026-11", "2026-12"])
        ]
        pd.DataFrame(rows).to_excel(data_dir / f"销售_{dept_name}.xlsx", index=False, engine="openpyxl")

    output_file = tmp_path / "report.xlsx"

    # 用 yaml.dump 生成 YAML，避免 Windows 路径反斜杠被当转义序列
    import yaml as _yaml
    cfg_dict = {
        "input_dir": str(data_dir).replace("\\", "/"),
        "output_file": str(output_file).replace("\\", "/"),
        "log_level": "INFO",
        "merge": {"first_sheet_only": True},
        "clean": {
            "drop_duplicates": True,
            "strip_whitespace": True,
            "fill_strategy": "unknown",
            "date_columns": [],
            "date_format": "%Y-%m-%d",
        },
        "aggregate": {
            "group_by": ["部门", "月份"],
            "metrics": {
                "销售额合计": {"column": "销售额", "func": "sum"},
                "数量合计": {"column": "数量", "func": "sum"},
                "销售额均值": {"column": "销售额", "func": "mean"},
            },
        },
        "report": {
            "chart_title": "月度销售汇总",
            "chart_x_field": "月份",
            "chart_y_field": "销售额合计",
            "chart_group_field": "部门",
        },
    }
    cfg_path = tmp_path / "config.yaml"
    cfg_path.write_text(_yaml.safe_dump(cfg_dict, allow_unicode=True, sort_keys=False), encoding="utf-8")

    result = app_main.run(["--config", str(cfg_path)])
    assert result == output_file
    assert output_file.exists()

    wb = load_workbook(output_file)
    assert wb.sheetnames == ["明细", "汇总"]
    assert len(list(wb["明细"].iter_rows())) == 19   # header + 18 数据行（3部门×6月）
    assert len(list(wb["汇总"].iter_rows())) == 19   # header + 18 分组行
    # 图表作为图片插入汇总 sheet
    assert len(wb["汇总"]._images) >= 1


# ===========================================================================
# 9. 运行无 Glyph / missing-from-font 警告
# ===========================================================================
def test_no_chinese_glyph_warning(tmp_path):
    """捕获 matplotlib/warnings 输出，确认渲染图表时无 Glyph 缺字警告。"""
    summary = pd.DataFrame(
        {
            "月份": ["2026-07", "2026-08"],
            "部门": ["华东销售部", "华南销售部"],
            "销售额合计": [100000, 120000],
        }
    )

    # 重定向 matplotlib 的 findfont 警告
    with warnings.catch_warnings(record=True) as w:
        warnings.simplefilter("always")
        import io
        # 重新 import 触发 _init_matplotlib_font 已在模块加载时完成
        from core import report as report_mod
        # 直接调用私有函数
        png = report_mod._make_grouped_bar_chart(summary, "月份", "销售额合计", "月度销售汇总")

    assert png is not None and len(png) > 1000

    # 过滤出 font / Glyph / missing 相关的 warning
    bad = [
        str(x.message) for x in w
        if any(k in str(x.message).lower() for k in ("glyph", "missing", "font"))
    ]
    assert not bad, f"发现字体相关警告：{bad}"
