"""Command-line interface for the Excel merger."""

from __future__ import annotations

import argparse
import sys
from typing import Sequence

from . import __version__
from .errors import MergeBlockedError
from .pipeline import execute


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="merge.py",
        description="合并多个部门的 Excel/CSV 上报表，检测异常并输出三 Sheet 质检工作簿。",
    )
    parser.add_argument(
        "--input",
        required=True,
        metavar="DIR",
        help="输入目录（只读取直接子文件中的 .xlsx / .xls / .csv）",
    )
    parser.add_argument(
        "--output",
        required=True,
        metavar="FILE.xlsx",
        help="输出 Excel 路径；不得位于输入目录内",
    )
    parser.add_argument(
        "--config",
        metavar="FILE.json",
        help="可选配置；省略时查 <input>/config.json，再回退内置默认值",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"office-automation {__version__}",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = _parser()
    try:
        args = parser.parse_args(argv)
    except SystemExit as exc:
        return int(exc.code)
    try:
        result = execute(args.input, args.output, args.config)
    except MergeBlockedError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    except Exception as exc:  # pragma: no cover - defensive top-level boundary
        print(f"内部错误（{type(exc).__name__}）：{exc}", file=sys.stderr)
        return 1
    print(
        f"合并完成：{len(result.source_files)} 个来源文件，"
        f"总行数 {result.total_rows}，异常行数 {result.abnormal_rows}，"
        f"发现 {len(result.findings)} 条；输出：{args.output}"
    )
    return 0
