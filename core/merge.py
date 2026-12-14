# -*- coding: utf-8 -*-
"""
多表合并模块

读取指定目录下所有 xlsx 文件，表头一致则纵向合并，
表头不一致则按列名对齐合并，缺失列自动补空值。
"""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

import pandas as pd

logger = logging.getLogger("excel-auto-toolkit")


def _list_xlsx_files(input_dir: Path) -> list[Path]:
    """列出目录下所有 xlsx 文件（忽略临时文件 ~$ 开头）。"""
    if not input_dir.exists():
        raise FileNotFoundError(f"输入目录不存在：{input_dir}")
    files = sorted(
        p for p in input_dir.glob("*.xlsx") if not p.name.startswith("~$")
    )
    if not files:
        raise RuntimeError(f"目录 {input_dir} 下未找到任何 .xlsx 文件")
    return files


def run_merge(input_dir: Path, cfg: dict[str, Any]) -> pd.DataFrame:
    """执行多表合并，返回合并后的 DataFrame。

    Args:
        input_dir: 存放待合并 xlsx 的目录
        cfg: merge 节配置，当前支持 first_sheet_only

    Raises:
        RuntimeError: 目录无文件、合并后为空等明确的中文错误
    """
    first_sheet_only = cfg.get("first_sheet_only", True)
    files = _list_xlsx_files(input_dir)
    logger.info(f"  发现 {len(files)} 个文件待合并")

    frames: list[pd.DataFrame] = []
    for file in files:
        try:
            if first_sheet_only:
                df = pd.read_excel(file, engine="openpyxl")
                sheets = [df]
            else:
                xls = pd.ExcelFile(file, engine="openpyxl")
                sheets = [
                    pd.read_excel(xls, sheet_name=s) for s in xls.sheet_names
                ]
        except Exception as exc:  # noqa: BLE001
            logger.warning(f"  ⚠ 跳过文件 {file.name}：读取失败（{exc}）")
            continue

        for sheet in sheets:
            if sheet.empty and sheet.shape[0] == 0:
                logger.warning(f"  ⚠ 跳过空 sheet：{file.name}")
                continue
            frames.append(sheet)
            logger.info(
                f"    ↳ {file.name}：{sheet.shape[0]} 行 × {sheet.shape[1]} 列"
            )

    if not frames:
        raise RuntimeError("所有文件均为空表或全部读取失败，无法合并")

    # 表头对齐合并；ignore_index 重新编号
    merged = pd.concat(frames, ignore_index=True, sort=False)

    if merged.empty:
        raise RuntimeError("合并结果为空，请检查源文件是否均没有有效数据行")

    # 空列不报错，但提醒
    empty_cols = [c for c in merged.columns if merged[c].isna().all()]
    if empty_cols:
        logger.info(f"  ℹ 合并后全空列：{empty_cols}（会在清洗阶段处理）")

    return merged
