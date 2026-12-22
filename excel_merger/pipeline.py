"""End-to-end orchestration for one merge run."""

from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path
from typing import Callable

from .config import resolve_config
from .errors import OutputError
from .models import MergeResult
from .reader import read_tables
from .rules import analyze
from .writer import write_result_atomic


def _validate_paths(input_dir: str | Path, output_path: str | Path) -> tuple[Path, Path]:
    source = Path(input_dir).expanduser()
    if not source.exists():
        raise OutputError(f"输入目录不存在：{source}")
    if not source.is_dir():
        raise OutputError(f"--input 必须是目录：{source}")
    source_resolved = source.resolve()

    target = Path(output_path).expanduser()
    if target.suffix.lower() != ".xlsx":
        raise OutputError(f"输出文件必须使用 .xlsx 后缀：{target}")
    target_resolved = target.resolve(strict=False)
    if target_resolved == source_resolved or source_resolved in target_resolved.parents:
        raise OutputError("输出文件不能位于输入目录内，以免下次把它当成输入上报表")
    if target.exists() and target.is_dir():
        raise OutputError(f"输出路径是目录：{target}")
    parent = target_resolved.parent
    if not parent.exists() or not parent.is_dir():
        raise OutputError(f"输出目录不存在：{parent}")
    return source_resolved, target_resolved


def execute(
    input_dir: str | Path,
    output_path: str | Path,
    config_path: str | None = None,
    *,
    clock: Callable[[], datetime] | None = None,
) -> MergeResult:
    """Validate, read, analyze, and atomically write one workbook."""

    source, target = _validate_paths(input_dir, output_path)
    captured_at = clock() if clock is not None else datetime.now(timezone.utc)
    settings, _ = resolve_config(source, config_path)
    tables = read_tables(source)
    result = analyze(tables, settings, captured_at=captured_at)
    write_result_atomic(result, target)
    return result
