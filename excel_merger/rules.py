"""The frozen R1-R5 data validation and normalization pipeline."""

from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime, time, timedelta, timezone
from typing import Any

from .config import Settings, validate_settings_columns
from .errors import InputError
from .models import (
    EvaluatedRow,
    Finding,
    MergeResult,
    SourceRow,
    SourceStats,
    SourceTable,
)
from .values import (
    check_numeric,
    display_value,
    exact_value_key,
    is_blank,
    normalized_text_key,
    parse_date_cell,
)


RULE_NAMES: dict[str, str] = {
    "R1": "完全重复行",
    "R2": "关键字段为空",
    "R3": "日期格式不统一",
    "R4": "数值异常",
    "R5": "跨文件重复",
}
RULE_IDS: tuple[str, ...] = tuple(RULE_NAMES)
SEVERITY_RANK = {"ERROR": 0, "WARNING": 1}


def _compare_headers(
    tables: list[SourceTable],
) -> list[str]:
    baseline = tables[0]
    base_set = set(baseline.headers)
    problems: list[str] = []
    for table in tables[1:]:
        own_set = set(table.headers)
        missing = [name for name in baseline.headers if name not in own_set]
        extra = [name for name in table.headers if name not in base_set]
        if missing or extra:
            parts: list[str] = []
            if missing:
                parts.append("缺少列：" + "、".join(missing))
            if extra:
                parts.append("多出列：" + "、".join(extra))
            problems.append(f"- {table.source_file}：" + "；".join(parts))
    if problems:
        raise InputError(
            "R6 列名不一致，已停止合并，不生成输出。\n"
            f"基准列（{baseline.source_file}）：" + "、".join(baseline.headers)
            + "\n"
            + "\n".join(problems)
        )
    return list(baseline.headers)


def _canonicalize_rows(
    tables: list[SourceTable], columns: list[str]
) -> list[SourceTable]:
    canonical: list[SourceTable] = []
    for table in tables:
        rows: list[SourceRow] = []
        for row in table.rows:
            values = {column: row.values[column] for column in columns}
            rows.append(
                SourceRow(
                    source_file=row.source_file,
                    source_index=row.source_index,
                    row_number=row.row_number,
                    values=values,
                )
            )
        canonical.append(
            SourceTable(
                source_file=table.source_file,
                source_index=table.source_index,
                path=table.path,
                headers=list(columns),
                rows=rows,
            )
        )
    return canonical


class _RowFactory:
    def __init__(self, columns: list[str]) -> None:
        self.columns = columns
        self.index = {name: i for i, name in enumerate(columns)}

    def finding(
        self,
        row: SourceRow,
        rule_id: str,
        severity: str,
        field_name: str | None,
        original_value: str | None,
        message: str,
    ) -> Finding:
        return Finding(
            source_file=row.source_file,
            source_index=row.source_index,
            row_number=row.row_number,
            rule_id=rule_id,
            severity=severity,
            field_name=field_name,
            field_index=-1 if field_name is None else self.index[field_name],
            original_value=original_value,
            message=message,
        )


def _normalized_key_component(
    row: EvaluatedRow, column: str, settings: Settings
) -> tuple[Any, ...] | None:
    raw = row.raw.values[column]
    if is_blank(raw):
        return None
    if column in settings.date_columns:
        if not row.date_ok.get(column, False):
            return None
        return ("datetime", row.values[column])
    if column in settings.numeric_columns:
        if not row.numeric_ok.get(column, False):
            return None
        return exact_value_key(row.values[column])

    value = row.values[column]
    if isinstance(value, str):
        text = normalized_text_key(value)
        if not text:
            return None
        return ("text", text)
    if isinstance(value, (datetime, date, time, timedelta)):
        return exact_value_key(value)
    if isinstance(value, (bool, int, float)):
        return exact_value_key(value)
    return exact_value_key(value)


def _numeric_key(row: EvaluatedRow, settings: Settings) -> tuple[Any, ...]:
    return tuple(
        _normalized_key_component(row, column, settings)
        for column in settings.unique_key
    )


def _sort_component(component: tuple[Any, ...] | None) -> tuple[Any, ...]:
    if component is None:
        return (1, 0, "")
    kind = component[0]
    value = component[1]
    if kind == "number":
        return (0, 0, value)
    if kind == "datetime":
        return (0, 1, value)
    if kind == "text":
        return (0, 2, value)
    if kind == "bool":
        return (0, 3, int(value))
    if kind == "time":
        return (0, 4, value)
    # Errors and unusual source types still sort deterministically after the
    # ordinary scalar kinds but are not treated as missing for R5.
    return (0, 5, repr(component))


def _merged_sort_key(row: EvaluatedRow, settings: Settings) -> tuple[Any, ...]:
    components = [
        _normalized_key_component(row, column, settings)
        for column in settings.unique_key
    ]
    # Any missing/unparseable component moves the whole record after every
    # fully usable key, rather than merely sorting that component last.
    key_missing = 1 if any(component is None for component in components) else 0
    key_parts = tuple(_sort_component(component) for component in components)
    return (
        key_missing,
        key_parts,
        row.raw.source_file.casefold(),
        row.raw.source_file,
        row.raw.source_index,
        row.raw.row_number,
    )


def analyze(
    tables: list[SourceTable],
    settings: Settings,
    *,
    captured_at: datetime | None = None,
) -> MergeResult:
    """Execute R1-R5, normalize cells, and compute all summary statistics."""

    columns = _compare_headers(tables)
    validate_settings_columns(settings, columns)
    tables = _canonicalize_rows(tables, columns)
    factory = _RowFactory(columns)
    findings: list[Finding] = []
    total_rows = sum(len(table.rows) for table in tables)

    # R1: keep the first exact row in deterministic read order.
    kept_by_value: dict[tuple[Any, ...], SourceRow] = {}
    survivors: list[EvaluatedRow] = []
    for table in tables:
        for row in table.rows:
            exact_key = tuple(
                exact_value_key(row.values[column]) for column in columns
            )
            first = kept_by_value.get(exact_key)
            if first is not None:
                findings.append(
                    factory.finding(
                        row,
                        "R1",
                        "ERROR",
                        None,
                        None,
                        (
                            f"与 {first.source_file} 第 {first.row_number} 行完全重复，"
                            "已保留首条并从合并总表移除"
                        ),
                    )
                )
                continue
            kept_by_value[exact_key] = row
            survivors.append(EvaluatedRow(raw=row, values=dict(row.values)))

    # R2-R4 on each surviving row; valid values are normalized for output.
    for evaluated in survivors:
        raw = evaluated.raw
        for column in settings.required_columns:
            if is_blank(raw.values[column]):
                evaluated.findings.append(
                    factory.finding(
                        raw,
                        "R2",
                        "ERROR",
                        column,
                        None,
                        f"必填字段“{column}”为空",
                    )
                )

        for column in settings.date_columns:
            value = raw.values[column]
            if is_blank(value):
                continue
            result = parse_date_cell(value)
            if result.valid and result.normalized is not None:
                evaluated.values[column] = result.normalized
                evaluated.date_ok[column] = True
                continue
            evaluated.date_ok[column] = False
            shown = display_value(value)
            if result.reason == "time_component":
                message = f"日期“{shown}”包含非午夜时间部分，无法统一为纯日期"
            elif result.reason == "unrecognized":
                message = f"日期“{shown}”无法无歧义地解析为有效日期"
            else:
                message = f"原值“{shown}”不是有效日期类型或格式"
            evaluated.findings.append(
                factory.finding(
                    raw,
                    "R3",
                    "WARNING",
                    column,
                    shown,
                    message,
                )
            )

        for column in settings.numeric_columns:
            value = raw.values[column]
            if is_blank(value):
                continue
            limit = settings.max_value.get(column)
            result = check_numeric(value, limit)
            if result.normalized_ok:
                evaluated.values[column] = result.normalized
                evaluated.numeric_ok[column] = True
            else:
                evaluated.numeric_ok[column] = False
            if result.reasons:
                shown = display_value(value)
                if not result.valid_number:
                    reason = result.reasons[0]
                    if isinstance(value, str):
                        message = f"数值“{shown}”{reason}"
                    else:
                        message = f"原值“{shown}”：{reason}"
                else:
                    message = "数值异常：" + "；".join(result.reasons)
                evaluated.findings.append(
                    factory.finding(
                        raw,
                        "R4",
                        "WARNING",
                        column,
                        shown,
                        message,
                    )
                )

    # R5 on survivors only. A key participates only when every component is
    # present and successfully normalized.
    groups: dict[tuple[Any, ...], list[EvaluatedRow]] = defaultdict(list)
    if settings.unique_key:
        for evaluated in survivors:
            key = _numeric_key(evaluated, settings)
            if any(component is None for component in key):
                continue
            groups[key].append(evaluated)
        for key, members in groups.items():
            if len({member.raw.source_file for member in members}) < 2:
                continue
            ordered = sorted(
                members,
                key=lambda item: (
                    item.raw.source_file.casefold(),
                    item.raw.source_file,
                    item.raw.source_index,
                    item.raw.row_number,
                ),
            )
            conflicts = "、".join(
                f"{member.raw.source_file} 第 {member.raw.row_number} 行"
                for member in ordered
            )
            # Build the display from the normalized values of the first member.
            first = ordered[0]
            def key_display(column: str) -> str | None:
                value = first.values[column]
                if column in settings.date_columns and first.date_ok.get(column):
                    return value.strftime("%Y-%m-%d")
                if isinstance(value, str):
                    return normalized_text_key(value)
                return display_value(value)

            key_text = "，".join(
                f"{column}={key_display(column)}"
                for column in settings.unique_key
            )
            for member in members:
                member.findings.append(
                    factory.finding(
                        member.raw,
                        "R5",
                        "WARNING",
                        None,
                        None,
                        f"唯一键 {key_text} 在多个来源文件中重复；冲突记录：{conflicts}",
                    )
                )

    for evaluated in survivors:
        findings.extend(evaluated.findings)

    findings.sort(
        key=lambda item: (
            SEVERITY_RANK[item.severity],
            item.source_index,
            item.row_number,
            int(item.rule_id[1:]),
            item.field_index,
        )
    )

    abnormal_keys = {
        (finding.source_index, finding.row_number) for finding in findings
    }
    rule_counts = {rule_id: 0 for rule_id in RULE_IDS}
    for finding in findings:
        rule_counts[finding.rule_id] += 1

    source_stats: list[SourceStats] = []
    for table in tables:
        abnormal = sum(
            1
            for row in table.rows
            if (row.source_index, row.row_number) in abnormal_keys
        )
        total = len(table.rows)
        source_stats.append(
            SourceStats(
                source_file=table.source_file,
                total_rows=total,
                share=total / total_rows,
                abnormal_rows=abnormal,
                valid_rows=total - abnormal,
            )
        )

    abnormal_rows = len(abnormal_keys)
    valid_rows = total_rows - abnormal_rows
    merged_rows = sorted(
        survivors, key=lambda item: _merged_sort_key(item, settings)
    )
    captured = captured_at or datetime.now(timezone.utc)
    if captured.tzinfo is None:
        captured = captured.replace(tzinfo=timezone.utc)
    import_time = captured.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    return MergeResult(
        columns=columns,
        source_files=[table.source_file for table in tables],
        findings=findings,
        merged_rows=merged_rows,
        import_time=import_time,
        total_rows=total_rows,
        valid_rows=valid_rows,
        abnormal_rows=abnormal_rows,
        rule_counts=rule_counts,
        source_stats=source_stats,
    )
