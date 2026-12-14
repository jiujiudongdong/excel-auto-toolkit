# -*- coding: utf-8 -*-
"""
报表生成模块

输出 report.xlsx，包含：
  - "明细" sheet：清洗后的原始数据
  - "汇总" sheet：分组聚合结果
汇总页附加一张基于 matplotlib 生成的柱状图。

图表数据准备逻辑独立为 _prepare_chart_pivot，方便单独测试，
也避免在绘图函数内部用 other_cols[-1] 这种脆弱的自动推断。
"""

from __future__ import annotations

import io
import logging
from pathlib import Path
from typing import Any

import matplotlib
import pandas as pd

# 必须在 import matplotlib.pyplot 之前设置后端，否则 Agg 不生效
matplotlib.use("Agg")

import matplotlib.pyplot as plt  # noqa: E402
from matplotlib import font_manager  # noqa: E402
from openpyxl.drawing.image import Image as XLImage  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

logger = logging.getLogger("excel-auto-toolkit")


# ---------------------------------------------------------------------------
# 全局字体初始化：模块 import 时一次性设置，避免子图创建后再设置失效
# ---------------------------------------------------------------------------
def _init_matplotlib_font() -> None:
    """为 matplotlib 配置可用的中文字体。

    候选链按平台偏好排序：微软雅黑 (Windows) → 黑体 → 宋体 →
    PingFang SC / 冬青黑体 (macOS) → Noto Sans CJK (Linux)。
    实际选择系统中已安装的第一个。找不到中文库时 matplotlib 会回退，
    但 axes.unicode_minus=False 保证负号不崩。
    """
    candidates = [
        "Microsoft YaHei", "微软雅黑",
        "SimHei", "黑体",
        "SimSun", "宋体",
        "PingFang SC",
        "Hiragino Sans GB",
        "Noto Sans CJK SC",
        "WenQuanYi Micro Hei",
        "DejaVu Sans",  # 最终兜底（英文环境至少能跑）
    ]
    installed = {f.name for f in font_manager.fontManager.ttflist}
    chosen = next((c for c in candidates if c in installed), None)

    plt.rcParams["axes.unicode_minus"] = False
    if chosen:
        plt.rcParams["font.sans-serif"] = [chosen] + candidates
        logger.debug(f"matplotlib 字体已设置为：{chosen}")
    else:
        logger.warning(
            "⚠ 未在系统中找到候选中文字体（微软雅黑/黑体/宋体等），"
            "图表中文可能显示为方框。"
        )


_init_matplotlib_font()


# ---------------------------------------------------------------------------
# 图表数据准备：独立函数，便于单元测试和真实绘图共用同一逻辑
# ---------------------------------------------------------------------------
def _prepare_chart_pivot(
    summary: pd.DataFrame,
    x_field: str,
    y_field: str,
    group_field: str | None = None,
) -> pd.DataFrame | None:
    """把汇总表整理成绘图所需的 pivot 结构。

    Args:
        summary: 聚合后的 DataFrame（真实列例如 部门/月份/销售额合计/数量合计/销售额均值）
        x_field: x 轴字段（月份）
        y_field: y 轴值字段（销售额合计）
        group_field: 系列分组字段（部门）。None 时走自动推断规则。

    Returns:
        pivot DataFrame：index=x_field, columns=group_field, values=y_field。
        若无可分组字段，返回 None（调用方应画普通单系列柱）。

    Raises:
        RuntimeError: 字段缺失或自动推断存在歧义
    """
    if x_field not in summary.columns:
        raise RuntimeError(
            f"chart_x_field={x_field!r} 不存在于汇总结果中；"
            f"当前可用列：{list(summary.columns)}"
        )
    if y_field not in summary.columns:
        raise RuntimeError(
            f"chart_y_field={y_field!r} 不存在于汇总结果中；"
            f"当前可用列：{list(summary.columns)}"
        )

    numeric_cols = set(summary.select_dtypes(include="number").columns)
    excluded = {x_field, y_field}

    if group_field is not None:
        # 用户显式指定：严格校验
        if group_field in excluded:
            raise RuntimeError(
                f"chart_group_field 不能与 chart_x_field / chart_y_field 相同，"
                f"当前值={group_field!r}，被排除的字段={excluded}"
            )
        if group_field in numeric_cols:
            raise RuntimeError(
                f"chart_group_field={group_field!r} 是数值列（可能是聚合指标），"
                f"不应作为图例分组；可用非数值列："
                f"{[c for c in summary.columns if c not in excluded and c not in numeric_cols]}"
            )
        if group_field not in summary.columns:
            raise RuntimeError(
                f"chart_group_field={group_field!r} 不存在于汇总结果中；"
                f"当前可用列：{list(summary.columns)}"
            )
    else:
        # 自动推断：只允许在"恰好存在一个非数值非 x/y 的候选列"时才工作
        non_numeric_other = [
            c for c in summary.columns
            if c not in excluded and c not in numeric_cols
        ]
        if len(non_numeric_other) == 0:
            # 完全没有可分组字段 → 画单系列
            return None
        if len(non_numeric_other) > 1:
            raise RuntimeError(
                "图表分组字段无法自动推断：除 chart_x_field / chart_y_field 外"
                f"还存在多个非数值候选列 {non_numeric_other}；"
                "请在 config.yaml 的 report 节显式配置 chart_group_field"
            )
        group_field = non_numeric_other[0]
        logger.info(f"    ℹ 自动推断 chart_group_field={group_field}")

    pivot = summary.pivot_table(
        index=x_field,
        columns=group_field,
        values=y_field,
        aggfunc="sum",
    )
    pivot = pivot.sort_index()  # YYYY-MM 自然排序
    return pivot


# ---------------------------------------------------------------------------
# 绘图：用 pivot 数据画柱状图
# ---------------------------------------------------------------------------
def _make_grouped_bar_chart(
    summary: pd.DataFrame,
    x_field: str,
    y_field: str,
    title: str,
    group_field: str | None = None,
) -> bytes:
    """绘制柱状图（单系列或多系列分组），返回 PNG 字节流。"""
    pivot = _prepare_chart_pivot(summary, x_field, y_field, group_field)
    fig, ax = plt.subplots(figsize=(10, 5))

    if pivot is None:
        # 单系列：summary 只有 x_field / y_field 两列
        categories = summary[x_field].astype(str).tolist()
        values = summary[y_field].tolist()
        bars = ax.bar(categories, values, color="#4472C4")
        for bar in bars:
            ax.text(
                bar.get_x() + bar.get_width() / 2,
                bar.get_height(),
                f"{bar.get_height():,.0f}",
                ha="center", va="bottom", fontsize=8,
            )
    else:
        # 多系列分组柱：pivot.index = 月份, pivot.columns = 部门
        categories = pivot.index.astype(str).tolist()
        groups = list(pivot.columns)
        n = len(groups)
        x = list(range(len(categories)))
        width = 0.8 / max(n, 1)
        colors = plt.cm.tab10.colors

        for i, grp in enumerate(groups):
            offset = (i - (n - 1) / 2) * width
            vals = pivot[grp].tolist()
            bars = ax.bar(
                [xi + offset for xi in x],
                vals,
                width=width * 0.9,
                label=str(grp),
                color=colors[i % len(colors)],
            )
            # 柱顶数值标签：柱子较多时只在柱子够高（max 20% 以上）时显示，
            # 否则完全不画，避免叠字。fontsize 压到 7。
            vmax = max((v for v in vals if pd.notna(v)), default=1)
            for bar, v in zip(bars, vals):
                if pd.isna(v):
                    continue
                if vmax > 0 and v / vmax < 0.2 and n > 3:
                    continue
                ax.text(
                    bar.get_x() + bar.get_width() / 2,
                    v,
                    f"{v:,.0f}",
                    ha="center", va="bottom", fontsize=7,
                )

        ax.set_xticks(x)
        ax.set_xticklabels(categories)
        ax.legend(loc="upper left", fontsize=9)

    ax.set_title(title, fontsize=14)
    ax.set_xlabel(x_field)
    ax.set_ylabel(y_field)
    plt.xticks(rotation=30, ha="right")
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=120)
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# 列宽自动调整
# ---------------------------------------------------------------------------
def _auto_col_width(ws, df: pd.DataFrame) -> None:
    """根据内容自动调整列宽（近似值，中文字符按 2 个宽度估算）。"""
    for idx, col in enumerate(df.columns, start=1):
        values = df[col].astype(str).head(500).tolist()
        max_len = max([len(str(col))] + [len(v) for v in values])
        width = min(max(max_len * 1.2, 10), 40)
        ws.column_dimensions[get_column_letter(idx)].width = width


# ---------------------------------------------------------------------------
# 报表主入口
# ---------------------------------------------------------------------------
def run_report(
    output_file: Path,
    detail: pd.DataFrame,
    summary: pd.DataFrame,
    cfg: dict[str, Any],
) -> None:
    """将明细与汇总写入 Excel，并在汇总页插入柱状图。

    Raises:
        RuntimeError: 图表字段不存在或写入失败
    """
    # 先写入两个 sheet
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        detail.to_excel(writer, sheet_name="明细", index=False)
        summary.to_excel(writer, sheet_name="汇总", index=False)

    from openpyxl import load_workbook

    wb = load_workbook(output_file)
    _auto_col_width(wb["明细"], detail)
    ws = wb["汇总"]
    _auto_col_width(ws, summary)

    title = cfg.get("chart_title", "数据汇总")
    x_field = cfg.get("chart_x_field")
    y_field = cfg.get("chart_y_field")
    group_field = cfg.get("chart_group_field")

    if x_field and y_field:
        png_bytes = _make_grouped_bar_chart(
            summary, x_field, y_field, title, group_field
        )
        img = XLImage(io.BytesIO(png_bytes))
        img.width = 700
        img.height = 360
        anchor_col = get_column_letter(summary.shape[1] + 3)
        ws.add_image(img, f"{anchor_col}2")
        logger.info(f"    已生成柱状图：{y_field} 按 {x_field}")
    else:
        logger.info("    ℹ 未配置 chart_x_field / chart_y_field，跳过图表")

    wb.save(output_file)
