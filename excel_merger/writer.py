"""Three-sheet Excel rendering and atomic output replacement."""

from __future__ import annotations

import os
import tempfile
import math
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .errors import OutputError
from .models import EvaluatedRow, ExcelError, Finding, MergeResult
from .rules import RULE_IDS, RULE_NAMES


MERGED_SHEET = "合并总表"
REPORT_SHEET = "异常报告"
SUMMARY_SHEET = "统计摘要"
REPORT_COLUMNS = (
    "source_file",
    "row_number",
    "rule_id",
    "severity",
    "field_name",
    "original_value",
    "message",
)

# Exportable constants make the color contract explicit and testable.
ERROR_FILL_RGB = "FFC7CE"
ERROR_FONT_RGB = "9C0006"
WARNING_FILL_RGB = "FFD59A"
WARNING_FONT_RGB = "7F4F00"
HEADER_FILL_RGB = "1F4E78"
HEADER_FONT_RGB = "FFFFFF"

ERROR_FILL = PatternFill(fill_type="solid", fgColor=ERROR_FILL_RGB)
ERROR_FONT = Font(color=ERROR_FONT_RGB)
WARNING_FILL = PatternFill(fill_type="solid", fgColor=WARNING_FILL_RGB)
WARNING_FONT = Font(color=WARNING_FONT_RGB)
HEADER_FILL = PatternFill(fill_type="solid", fgColor=HEADER_FILL_RGB)
HEADER_FONT = Font(bold=True, color=HEADER_FONT_RGB)
TITLE_FONT = Font(bold=True, color=HEADER_FONT_RGB, size=16)
SECTION_FILL = PatternFill(fill_type="solid", fgColor="D9EAF7")
SECTION_FONT = Font(bold=True, color="1F4E78")


def _put(cell: Any, value: Any) -> None:
    """Write a value while keeping text literal (never a formula)."""

    if isinstance(value, ExcelError):
        value = value.text
    if value is None:
        cell.value = None
        return
    cell.value = value
    if isinstance(value, str):
        # CSV text such as "=HYPERLINK(...)" must remain plain text.
        cell.data_type = "s"


def _style_header(cell: Any, *, center: bool = False) -> None:
    cell.fill = HEADER_FILL
    cell.font = HEADER_FONT
    cell.alignment = Alignment(
        horizontal="center" if center else "left", vertical="center"
    )


def _style_problem(cell: Any, severity: str) -> None:
    if severity == "ERROR":
        cell.fill = ERROR_FILL
        cell.font = ERROR_FONT
    else:
        cell.fill = WARNING_FILL
        cell.font = WARNING_FONT


def _display_width(value: Any) -> int:
    if value is None:
        return 0
    text = str(value)
    longest = 0
    for line in text.splitlines() or [""]:
        width = sum(2 if ord(character) > 127 else 1 for character in line)
        longest = max(longest, width)
    return longest


def _set_widths(ws: Any, widths: list[int], minimum: int = 10, maximum: int = 42) -> None:
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = max(
            minimum, min(maximum, width + 4)
        )


def _row_severity(findings: list[Finding]) -> str | None:
    if any(finding.severity == "ERROR" for finding in findings):
        return "ERROR"
    if any(finding.severity == "WARNING" for finding in findings):
        return "WARNING"
    return None


def _write_merged(ws: Any, result: MergeResult) -> None:
    headers = [*result.columns, "source_file", "import_time"]
    for col_index, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_index)
        _put(cell, header)
        _style_header(cell)
    widths = [_display_width(header) for header in headers]

    for row_index, evaluated in enumerate(result.merged_rows, start=2):
        severity = _row_severity(evaluated.findings)
        for col_index, column in enumerate(result.columns, start=1):
            cell = ws.cell(row=row_index, column=col_index)
            value = evaluated.values[column]
            _put(cell, value)
            if column in evaluated.date_ok and evaluated.date_ok[column]:
                cell.number_format = "yyyy-mm-dd"
            if severity is not None:
                _style_problem(cell, severity)
            widths[col_index - 1] = max(
                widths[col_index - 1], _display_width(display_for_width(value))
            )

        source_cell = ws.cell(row=row_index, column=len(result.columns) + 1)
        _put(source_cell, evaluated.raw.source_file)
        time_cell = ws.cell(row=row_index, column=len(result.columns) + 2)
        _put(time_cell, result.import_time)
        if severity is not None:
            _style_problem(source_cell, severity)
            _style_problem(time_cell, severity)
        widths[len(result.columns)] = max(
            widths[len(result.columns)], _display_width(evaluated.raw.source_file)
        )
        widths[len(result.columns) + 1] = max(
            widths[len(result.columns) + 1], _display_width(result.import_time)
        )

    _set_widths(ws, widths)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{1 + len(result.merged_rows)}"
    ws.sheet_view.showGridLines = False


def display_for_width(value: Any) -> Any:
    if isinstance(value, (int, float)):
        return str(value)
    if value is None:
        return ""
    return value


def _write_report(ws: Any, result: MergeResult) -> None:
    widths = [len(name) for name in REPORT_COLUMNS]
    for col_index, header in enumerate(REPORT_COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_index)
        _put(cell, header)
        _style_header(cell)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_index, finding in enumerate(result.findings, start=2):
        values = (
            finding.source_file,
            finding.row_number,
            finding.rule_id,
            finding.severity,
            finding.field_name,
            finding.original_value,
            finding.message,
        )
        for col_index, value in enumerate(values, start=1):
            cell = ws.cell(row=row_index, column=col_index)
            _put(cell, value)
            _style_problem(cell, finding.severity)
            cell.alignment = Alignment(
                vertical="top", wrap_text=(col_index == 7)
            )
            widths[col_index - 1] = max(
                widths[col_index - 1], _display_width(value)
            )
        ws.row_dimensions[row_index].height = 30

    _set_widths(
        ws,
        [
            widths[0],
            widths[1],
            widths[2],
            widths[3],
            widths[4],
            widths[5],
            min(max(widths[6], 36), 72),
        ],
        minimum=11,
        maximum=72,
    )
    message_width = ws.column_dimensions[get_column_letter(7)].width or 40
    for row_index, finding in enumerate(result.findings, start=2):
        line_count = sum(
            max(1, math.ceil(_display_width(part) / max(message_width - 2, 1)))
            for part in (finding.message.splitlines() or [""])
        )
        ws.row_dimensions[row_index].height = max(18, line_count * 15 + 4)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{1 + len(result.findings)}"
    ws.sheet_view.showGridLines = False


def _summary_header(ws: Any, row: int, col: int, text: str) -> None:
    cell = ws.cell(row=row, column=col)
    _put(cell, text)
    _style_header(cell)
    cell.alignment = Alignment(horizontal="center", vertical="center")


def _summary_section(ws: Any, row: int, col_start: int, col_end: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=col_start, end_row=row, end_column=col_end)
    cell = ws.cell(row=row, column=col_start)
    _put(cell, text)
    cell.fill = SECTION_FILL
    cell.font = SECTION_FONT
    cell.alignment = Alignment(horizontal="left", vertical="center")


def _write_summary(ws: Any, result: MergeResult) -> None:
    ws.merge_cells("A1:F1")
    title = ws["A1"]
    _put(title, "Excel 多表合并与异常检测｜统计摘要")
    title.fill = HEADER_FILL
    title.font = TITLE_FONT
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    _summary_section(ws, 3, 1, 2, "整体指标")
    _summary_section(ws, 3, 4, 6, "各规则触发次数")
    _summary_header(ws, 4, 1, "指标")
    _summary_header(ws, 4, 2, "数值")
    _summary_header(ws, 4, 4, "规则编号")
    _summary_header(ws, 4, 5, "规则名称")
    _summary_header(ws, 4, 6, "触发次数")

    overall = (
        ("总行数", result.total_rows),
        ("有效行数", result.valid_rows),
        ("异常行数", result.abnormal_rows),
        ("合并总表行数", result.merged_row_count),
    )
    for offset, (label, value) in enumerate(overall):
        row = 5 + offset
        _put(ws.cell(row=row, column=1), label)
        _put(ws.cell(row=row, column=2), value)

    for offset, rule_id in enumerate(RULE_IDS):
        row = 5 + offset
        _put(ws.cell(row=row, column=4), rule_id)
        _put(ws.cell(row=row, column=5), RULE_NAMES[rule_id])
        _put(ws.cell(row=row, column=6), result.rule_counts[rule_id])

    _summary_section(ws, 11, 1, 5, "各来源文件统计")
    source_headers = ("来源文件", "原始行数", "行数占比", "异常行数", "有效行数")
    for col, header in enumerate(source_headers, start=1):
        _summary_header(ws, 12, col, header)
    for offset, stats in enumerate(result.source_stats):
        row = 13 + offset
        _put(ws.cell(row=row, column=1), stats.source_file)
        _put(ws.cell(row=row, column=2), stats.total_rows)
        share = ws.cell(row=row, column=3)
        _put(share, stats.share)
        share.number_format = "0.00%"
        _put(ws.cell(row=row, column=4), stats.abnormal_rows)
        _put(ws.cell(row=row, column=5), stats.valid_rows)

    last_source_row = 12 + len(result.source_stats)
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.style = 10
    chart.title = "各文件异常数对比"
    chart.x_axis.title = "来源文件"
    chart.y_axis.title = "异常行数"
    chart.y_axis.scaling.min = 0
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    data = Reference(
        ws,
        min_col=4,
        min_row=12,
        max_row=last_source_row,
    )
    categories = Reference(
        ws,
        min_col=1,
        min_row=13,
        max_row=last_source_row,
    )
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    chart.legend = None
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    chart.dataLabels.showSerName = False
    chart.dataLabels.showCatName = False
    chart.dataLabels.showLegendKey = False
    chart.dataLabels.showPercent = False
    chart.dataLabels.showBubbleSize = False
    chart.width = 19
    chart.height = 9
    ws.add_chart(chart, f"A{last_source_row + 2}")

    _set_widths(ws, [18, 12, 14, 12, 24, 12], minimum=12, maximum=30)
    ws.sheet_view.showGridLines = False


def build_workbook(result: MergeResult) -> Workbook:
    workbook = Workbook()
    merged = workbook.active
    merged.title = MERGED_SHEET
    report = workbook.create_sheet(REPORT_SHEET)
    summary = workbook.create_sheet(SUMMARY_SHEET)
    _write_merged(merged, result)
    _write_report(report, result)
    _write_summary(summary, result)
    workbook.active = 0
    workbook.properties.creator = "office-automation"
    workbook.properties.title = "Excel 多表合并与异常检测"
    workbook.properties.description = (
        "多部门 Excel 上报表合并、异常标注与统计摘要；由 office-automation 生成。"
    )
    return workbook


def write_result_atomic(result: MergeResult, output_path: Path) -> None:
    """Write beside the target, fsync, and atomically replace it."""

    parent = output_path.parent
    if not parent.exists() or not parent.is_dir():
        raise OutputError(f"输出目录不存在：{parent}")
    workbook = build_workbook(result)
    temp_name: str | None = None
    try:
        descriptor, temp_name = tempfile.mkstemp(
            prefix=f".{output_path.stem}.tmp-",
            suffix=".xlsx",
            dir=str(parent),
        )
        os.close(descriptor)
        workbook.save(temp_name)
        with open(temp_name, "rb") as stream:
            try:
                os.fsync(stream.fileno())
            except OSError:
                pass
        os.replace(temp_name, output_path)
        temp_name = None
    except Exception as exc:
        raise OutputError(f"无法写入输出文件 {output_path}：{exc}") from exc
    finally:
        if temp_name is not None:
            try:
                os.unlink(temp_name)
            except OSError:
                pass
