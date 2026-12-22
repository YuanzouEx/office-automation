"""Value objects shared by the reader, rule engine, and workbook writer."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class ExcelError:
    """An actual Excel error cell, distinct from a user-entered error string."""

    text: str


@dataclass
class SourceRow:
    source_file: str
    source_index: int
    row_number: int
    values: dict[str, Any]


@dataclass
class SourceTable:
    source_file: str
    source_index: int
    path: Path
    headers: list[str]
    rows: list[SourceRow]


@dataclass(frozen=True)
class Finding:
    source_file: str
    source_index: int
    row_number: int
    rule_id: str
    severity: str
    field_name: str | None
    field_index: int
    original_value: str | None
    message: str


@dataclass
class EvaluatedRow:
    raw: SourceRow
    values: dict[str, Any]
    date_ok: dict[str, bool] = field(default_factory=dict)
    numeric_ok: dict[str, bool] = field(default_factory=dict)
    findings: list[Finding] = field(default_factory=list)


@dataclass(frozen=True)
class SourceStats:
    source_file: str
    total_rows: int
    share: float
    abnormal_rows: int
    valid_rows: int


@dataclass
class MergeResult:
    columns: list[str]
    source_files: list[str]
    findings: list[Finding]
    merged_rows: list[EvaluatedRow]
    import_time: str
    total_rows: int
    valid_rows: int
    abnormal_rows: int
    rule_counts: dict[str, int]
    source_stats: list[SourceStats]

    @property
    def merged_row_count(self) -> int:
        return len(self.merged_rows)
