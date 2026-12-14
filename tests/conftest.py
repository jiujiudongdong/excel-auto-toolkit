# -*- coding: utf-8 -*-
"""测试共享 fixture。"""

from __future__ import annotations

import sys
from pathlib import Path

# vendor 路径注入（与 main.py 保持一致）
_PROJECT_ROOT = Path(__file__).resolve().parent.parent
_VENDOR_DIR = _PROJECT_ROOT / "_vendor"
if _VENDOR_DIR.is_dir():
    sys.path.insert(0, str(_VENDOR_DIR))

import pytest
import pandas as pd


@pytest.fixture
def tmp_xlsx_factory(tmp_path):
    """工厂 fixture：把 DataFrame 写到 tmp_path 下的 .xlsx，返回 Path。

    用法：
        p = tmp_xlsx_factory("a.xlsx", df)
    """

    def _write(filename: str, df: pd.DataFrame) -> "pathlib.Path":
        p = tmp_path / filename
        df.to_excel(p, index=False, engine="openpyxl")
        return p

    return _write
