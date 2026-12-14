# -*- coding: utf-8 -*-
"""
生成示例销售数据。

输出：data/销售_<部门>.xlsx，每个部门 6 条记录（半年），
字段：部门 / 月份 / 销售额 / 数量 / 负责人。

运行：python scripts/make_sample_data.py
"""

from __future__ import annotations

import random
from pathlib import Path

import pandas as pd

# 固定随机种子，保证每次运行数据一致
random.seed(42)

# 三个示例部门，各自的负责人与销售额基线
_DEPARTMENTS = [
    {"部门": "华东销售部", "负责人": "张经理", "base": 120000},
    {"部门": "华南销售部", "负责人": "李经理", "base": 95000},
    {"部门": "华北销售部", "负责人": "王经理", "base": 80000},
]

_MONTHS = ["2026-07", "2026-08", "2026-09", "2026-10", "2026-11", "2026-12"]


def _build_rows(dept_info: dict) -> list[dict]:
    """为单个部门生成 6 个月的销售行。"""
    rows = []
    for month in _MONTHS:
        sales = round(dept_info["base"] * random.uniform(0.7, 1.3), 2)
        qty = random.randint(80, 200)
        rows.append(
            {
                "部门": dept_info["部门"],
                "月份": month,
                "销售额": sales,
                "数量": qty,
                "负责人": dept_info["负责人"],
            }
        )
    return rows


def main() -> None:
    out_dir = Path(__file__).resolve().parent.parent / "data"
    out_dir.mkdir(parents=True, exist_ok=True)

    print(f"输出目录：{out_dir}")
    for dept in _DEPARTMENTS:
        df = pd.DataFrame(_build_rows(dept))
        file_path = out_dir / f"销售_{dept['部门']}.xlsx"
        df.to_excel(file_path, index=False, engine="openpyxl")
        print(f"  ✓ {file_path.name} — {len(df)} 行")

    print(f"\n共生成 {len(_DEPARTMENTS)} 个示例文件。")
    print("运行主程序：python main.py")


if __name__ == "__main__":
    main()
