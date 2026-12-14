# -*- coding: utf-8 -*-
"""
Excel 自动化处理工具主入口

功能：多表合并 → 数据清洗 → 汇总统计 → 报表生成
用法：python main.py [--input 目录] [--output 文件] [--config 配置文件]
"""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path
from typing import Any

# 本地 vendor 支持：优先使用项目内 _vendor/ 下的依赖（沙箱 / 无 root 权限场景）
_PROJECT_ROOT = Path(__file__).resolve().parent
_VENDOR_DIR = _PROJECT_ROOT / "_vendor"
if _VENDOR_DIR.is_dir():
    sys.path.insert(0, str(_VENDOR_DIR))

import yaml

from core.aggregate import run_aggregate
from core.clean import run_clean
from core.merge import run_merge
from core.report import run_report


def setup_logging(level: str = "INFO") -> logging.Logger:
    """初始化统一格式的控制台日志。"""
    logger = logging.getLogger("excel-auto-toolkit")
    logger.setLevel(getattr(logging, level.upper(), logging.INFO))
    if logger.handlers:
        return logger
    handler = logging.StreamHandler(sys.stdout)
    handler.setFormatter(
        logging.Formatter("[%(asctime)s] %(message)s", datefmt="%H:%M:%S")
    )
    logger.addHandler(handler)
    return logger


def load_config(config_path: Path) -> dict[str, Any]:
    """读取 YAML 配置文件。文件不存在或格式错误时给出中文提示。"""
    if not config_path.exists():
        raise FileNotFoundError(f"配置文件不存在：{config_path}")
    try:
        with config_path.open("r", encoding="utf-8") as f:
            cfg = yaml.safe_load(f) or {}
    except yaml.YAMLError as exc:
        raise ValueError(f"配置文件解析失败，请检查 YAML 语法：{exc}") from exc
    return cfg


def resolve_path(raw: str | None, config_dir: Path, default: str) -> Path:
    """将配置中的路径解析为绝对路径；相对路径以配置文件目录为基准。"""
    target = Path(raw) if raw else Path(default)
    if not target.is_absolute():
        target = config_dir / target
    return target.resolve()


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """解析命令行参数。命令行优先级高于配置文件。"""
    parser = argparse.ArgumentParser(
        description="Excel 自动化处理工具：合并、清洗、汇总、报表"
    )
    parser.add_argument("--input", "-i", type=str, help="输入目录（覆盖配置）")
    parser.add_argument("--output", "-o", type=str, help="输出文件路径（覆盖配置）")
    parser.add_argument(
        "--config",
        "-c",
        type=str,
        default="config.yaml",
        help="配置文件路径，默认 config.yaml",
    )
    return parser.parse_args(argv)


def run(argv: list[str] | None = None) -> Path:
    """执行完整流程，返回最终输出文件路径。"""
    args = parse_args(argv)
    config_path = Path(args.config).resolve()
    config_dir = config_path.parent

    cfg = load_config(config_path)
    logger = setup_logging(cfg.get("log_level", "INFO"))

    input_dir = resolve_path(
        args.input or cfg.get("input_dir"), config_dir, "data"
    )
    output_file = resolve_path(
        args.output or cfg.get("output_file"), config_dir, "report.xlsx"
    )

    logger.info(f"配置文件：{config_path}")
    logger.info(f"输入目录：{input_dir}")
    logger.info(f"输出文件：{output_file}")

    # 步骤 1：合并
    logger.info("[1/4] 正在合并…")
    merged = run_merge(input_dir, cfg.get("merge", {}))
    logger.info(f"  合并完成，共 {len(merged)} 行、{len(merged.columns)} 列")

    # 步骤 2：清洗
    logger.info("[2/4] 正在清洗…")
    cleaned = run_clean(merged, cfg.get("clean", {}))
    logger.info(f"  清洗完成，剩余 {len(cleaned)} 行")

    # 步骤 3：汇总
    logger.info("[3/4] 正在汇总统计…")
    summary = run_aggregate(cleaned, cfg.get("aggregate", {}))
    logger.info(f"  汇总完成，共 {len(summary)} 个分组")

    # 步骤 4：生成报表
    logger.info("[4/4] 正在生成报表…")
    output_file.parent.mkdir(parents=True, exist_ok=True)
    run_report(output_file, cleaned, summary, cfg.get("report", {}))
    logger.info(f"  报表已生成：{output_file}")

    logger.info("🎉 全部完成！")
    return output_file


if __name__ == "__main__":
    try:
        run()
    except FileNotFoundError as exc:
        print(f"❌ 文件未找到：{exc}", file=sys.stderr)
        sys.exit(1)
    except ValueError as exc:
        print(f"❌ 配置或数据有误：{exc}", file=sys.stderr)
        sys.exit(2)
    except RuntimeError as exc:
        print(f"❌ 运行失败：{exc}", file=sys.stderr)
        sys.exit(3)
