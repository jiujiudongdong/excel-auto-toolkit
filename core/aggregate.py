# -*- coding: utf-8 -*-
"""
汇总统计模块

按 config.yaml 中配置的分组字段与聚合指标，生成汇总 DataFrame。
"""

from __future__ import annotations

import logging
from typing import Any

import pandas as pd

logger = logging.getLogger("excel-auto-toolkit")


_VALID_FUNCS = {"sum", "mean", "count", "max", "min"}


def run_aggregate(df: pd.DataFrame, cfg: dict[str, Any]) -> pd.DataFrame:
    """执行分组聚合。

    Args:
        df: 清洗后的 DataFrame
        cfg: aggregate 节配置，包含 group_by 与 metrics

    Raises:
        RuntimeError: 数据为空或分组无结果
        ValueError: 配置缺失或列不存在
    """
    if df.empty:
        raise RuntimeError("输入 DataFrame 为空，无法汇总")

    group_by = cfg.get("group_by") or []
    metrics = cfg.get("metrics") or {}

    if not group_by:
        raise ValueError("aggregate.group_by 未配置，至少指定一个分组字段")
    if not metrics:
        raise ValueError("aggregate.metrics 未配置，至少指定一个聚合指标")

    # 校验分组字段
    missing_group = [c for c in group_by if c not in df.columns]
    if missing_group:
        raise ValueError(f"分组字段不存在于数据中：{missing_group}")

    # 校验指标
    agg_spec: dict[str, list[str]] = {}  # 列 -> [func]
    rename_map: dict[tuple[str, str], str] = {}  # (col, func) -> 输出列名
    for out_name, spec in metrics.items():
        if not isinstance(spec, dict):
            raise ValueError(
                f"metrics.{out_name} 格式错误，应为 {{column, func}} 字典"
            )
        col = spec.get("column")
        func = spec.get("func")
        if not col or not func:
            raise ValueError(f"metrics.{out_name} 缺少 column 或 func")
        if col not in df.columns:
            raise ValueError(
                f"metrics.{out_name} 引用的列不存在：{col}"
            )
        if func not in _VALID_FUNCS:
            raise ValueError(
                f"metrics.{out_name} 不支持的 func={func}，"
                f"可选：{sorted(_VALID_FUNCS)}"
            )
        agg_spec.setdefault(col, []).append(func)
        rename_map[(col, func)] = out_name

    logger.info(f"    分组字段：{group_by}")
    logger.info(f"    聚合指标：{list(metrics.keys())}")

    grouped = df.groupby(group_by, dropna=False).agg(agg_spec)

    # 多级列扁平化并重命名
    grouped.columns = [
        rename_map.get((c, f), f"{c}_{f}") for c, f in grouped.columns
    ]
    grouped = grouped.reset_index()

    if grouped.empty:
        raise RuntimeError("汇总结果为空，请检查 group_by 是否有有效值")

    return grouped
