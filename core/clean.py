# -*- coding: utf-8 -*-
"""
数据清洗模块

支持：去重、首尾空格清理、空值填充策略、日期列统一格式。
所有策略均由 config.yaml 驱动。
"""

from __future__ import annotations

import logging
import re
from typing import Any

import pandas as pd

logger = logging.getLogger("excel-auto-toolkit")

_VALID_STRATEGIES = {"zero", "unknown", "delete"}

# 列名中出现这些关键字才会被认为"可能是日期列"，进入自动推断
_DATE_NAME_KEYWORDS = ("日期", "时间", "date", "time")

# 月度格式正则：YYYY-MM（匹配 2026-07、2026-12 等）
_MONTH_PATTERN = re.compile(r"^\d{4}-\d{2}$")


def _fill_na(df: pd.DataFrame, strategy: str) -> pd.DataFrame:
    """按指定策略处理空值。"""
    if strategy == "zero":
        # 只对数值列填 0；字符串列保持原样（后续 delete 会删 NaN 行，
        # unknown 会填 "未知"）。避免对 string dtype 填 int 触发 Pandas4Warning。
        num_cols = df.select_dtypes(include="number").columns
        str_cols = df.select_dtypes(include=["object", "string"]).columns
        df = df.copy()
        df[num_cols] = df[num_cols].fillna(0)
        df[str_cols] = df[str_cols].fillna("0")
        return df
    if strategy == "unknown":
        # 数值列填 0，其余填 "未知"，避免类型混乱
        num_cols = df.select_dtypes(include="number").columns
        df = df.copy()
        df[num_cols] = df[num_cols].fillna(0)
        df = df.fillna("未知")
        return df
    if strategy == "delete":
        before = len(df)
        df = df.dropna().reset_index(drop=True)
        logger.info(f"    删除含空值行：{before - len(df)} 行")
        return df
    raise ValueError(
        f"未知的 fill_strategy：{strategy}，可选值：{sorted(_VALID_STRATEGIES)}"
    )


def _strip_whitespace(df: pd.DataFrame) -> pd.DataFrame:
    """对所有 object / string 类型列去除首尾空格。"""
    str_cols = df.select_dtypes(include=["object", "string"]).columns
    if len(str_cols) == 0:
        return df
    df = df.copy()
    df[str_cols] = df[str_cols].apply(
        lambda col: col.where(
            col.isna(), col.astype(str).str.strip()
        )
    )
    return df


def _looks_like_monthly(values: pd.Series) -> bool:
    """判断整列是否全部为 YYYY-MM 格式（允许少量空值）。"""
    non_null = values.dropna().astype(str)
    if len(non_null) == 0:
        return False
    return bool(non_null.apply(lambda v: bool(_MONTH_PATTERN.match(v))).all())


def _normalize_dates(
    df: pd.DataFrame, date_cols: list[str], date_format: str
) -> pd.DataFrame:
    """日期/月度字段统一格式化。

    策略：
      - 用户显式配置的 date_columns → 强制解析，失败给出中文 warning
      - 未显式配置时，只对"列名含日期关键字"的 object 列尝试自动推断
        * 若整列都是 YYYY-MM → 原样保留（月度，不自动补 -01）
        * 否则用 to_datetime 严格解析，整列可解析则格式化，不能则跳过
      - 普通列（部门、负责人、编号等）不会被日期推断误伤
    """
    df = df.copy()
    date_cols = list(date_cols or [])

    if date_cols:
        missing = [c for c in date_cols if c not in df.columns]
        if missing:
            raise ValueError(f"清洗配置中的日期列不存在：{missing}")
        for col in date_cols:
            if _looks_like_monthly(df[col]):
                logger.info(
                    f"    强制日期列 {col} 检测到月度格式（YYYY-MM），原样保留"
                )
                continue
            try:
                parsed = pd.to_datetime(df[col], errors="raise")
                df[col] = parsed.dt.strftime(date_format)
                logger.info(f"    强制日期列：{col}")
            except (ValueError, TypeError):
                logger.warning(
                    f"    ⚠ 强制日期列 {col} 解析失败，将跳过该列"
                    "（若该列确实是日期，请检查是否混入了非日期字符串）"
                )
        return df

    # 未显式配置：自动推断，但对列名有关键字门槛
    for col in df.select_dtypes(include=["object", "string"]).columns:
        col_name_lower = col.lower()
        if not any(k in col_name_lower for k in _DATE_NAME_KEYWORDS):
            continue  # 普通列（如"部门"、"负责人"、"编号"）不碰

        if _looks_like_monthly(df[col]):
            logger.info(
                f"    自动识别月度列：{col}（保持 YYYY-MM）"
            )
            continue

        try:
            parsed = pd.to_datetime(df[col], errors="raise")
            df[col] = parsed.dt.strftime(date_format)
            logger.info(f"    自动识别日期列：{col}")
        except (ValueError, TypeError):
            # 不能完整解析就跳过，不产生静默 NaT
            continue

    return df


def run_clean(df: pd.DataFrame, cfg: dict[str, Any]) -> pd.DataFrame:
    """执行完整清洗流程。

    Args:
        df: 待清洗的 DataFrame（通常来自 merge）
        cfg: clean 节配置

    Raises:
        RuntimeError: 清洗后数据为空等明确的中文错误
        ValueError: 配置项非法
    """
    if df.empty:
        raise RuntimeError("输入 DataFrame 为空，无法清洗")

    # 1) 去重
    if cfg.get("drop_duplicates", True):
        before = len(df)
        df = df.drop_duplicates().reset_index(drop=True)
        logger.info(f"    去重：删除 {before - len(df)} 行重复数据")

    # 2) 首尾空格
    if cfg.get("strip_whitespace", True):
        df = _strip_whitespace(df)

    # 3) 日期归一化（月度保留 YYYY-MM，不自动补 -01）
    date_cols = cfg.get("date_columns", []) or []
    df = _normalize_dates(df, date_cols, cfg.get("date_format", "%Y-%m-%d"))

    # 4) 空值处理
    strategy = cfg.get("fill_strategy", "unknown")
    df = _fill_na(df, strategy)

    if df.empty:
        raise RuntimeError(
            "清洗后数据为空，请检查 fill_strategy=delete 是否删除了全部数据"
        )

    return df
