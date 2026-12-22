from __future__ import annotations

import json
import zipfile
from datetime import datetime

from openpyxl import load_workbook

from conftest import FIXED_NOW, make_csv, make_xlsx
from excel_merger.pipeline import execute
from excel_merger.writer import (
    ERROR_FILL_RGB,
    HEADER_FILL_RGB,
    REPORT_COLUMNS,
    REPORT_SHEET,
    SUMMARY_SHEET,
    WARNING_FILL_RGB,
    MERGED_SHEET,
)


def _interaction_dataset(root):
    input_dir = root / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "a.xlsx",
        [
            ["甲", "bad-date", "bad-num"],
            ["", "2026-01-02", "bad-num"],
            ["乙", "2026-01-01", "oops"],
            ["丙", "2026-01-03", 1],
        ],
    )
    make_xlsx(
        input_dir / "b.xlsx",
        [
            ["甲", "bad-date", "bad-num"],
            ["乙", "2026-01-01", 5],
        ],
    )
    output = root / "result.xlsx"
    result = execute(input_dir, output, clock=lambda: FIXED_NOW)
    return result, output


def _rgb(cell):
    return (cell.fill.fgColor.rgb or "")[-6:]


def test_sheets_columns_rows_timestamps_and_normalized_values(tmp_path):
    result, output = _interaction_dataset(tmp_path)
    workbook = load_workbook(output, data_only=False)
    assert workbook.sheetnames == [MERGED_SHEET, REPORT_SHEET, SUMMARY_SHEET]
    sheet = workbook[MERGED_SHEET]
    assert [cell.value for cell in sheet[1]] == [
        "单位名称",
        "上报日期",
        "数值",
        "source_file",
        "import_time",
    ]
    actual_rows = [
        (
            row[3],
            row[0],
            row[1],
            row[2],
            row[4],
        )
        for row in sheet.iter_rows(min_row=2, values_only=True)
    ]
    assert [(item[0], item[1]) for item in actual_rows] == [
        ("a.xlsx", "丙"),
        ("a.xlsx", "乙"),
        ("b.xlsx", "乙"),
        ("a.xlsx", "甲"),
        ("a.xlsx", None),
    ]
    assert actual_rows[0][2] == datetime(2026, 1, 3)
    assert actual_rows[0][3] == 1
    assert actual_rows[1][2] == datetime(2026, 1, 1)
    assert actual_rows[1][3] == "oops"
    assert actual_rows[2][2] == datetime(2026, 1, 1)
    assert actual_rows[2][3] == 5
    assert actual_rows[3][2] == "bad-date"
    assert actual_rows[3][3] == "bad-num"
    assert actual_rows[4][2] == datetime(2026, 1, 2)
    assert actual_rows[4][3] == "bad-num"
    assert {item[4] for item in actual_rows} == {"2026-12-22T07:08:09Z"}
    assert sheet.freeze_panes == "A2"
    assert sheet.auto_filter.ref == "A1:E6"
    assert [sheet.cell(row=r, column=2).number_format for r in (2, 3, 4, 6)] == [
        "yyyy-mm-dd"
    ] * 4
    assert sheet.cell(row=5, column=2).number_format != "yyyy-mm-dd"
    # Removed R1 row never appears in the merged sheet.
    assert not (
        sheet.cell(row=2, column=4).value == "b.xlsx"
        and sheet.cell(row=2, column=1).value == "甲"
    )
    workbook.close()


def test_merged_sheet_fill_priority_and_audit_column_colors(tmp_path):
    _, output = _interaction_dataset(tmp_path)
    workbook = load_workbook(output)
    sheet = workbook[MERGED_SHEET]
    by_source = {
        (row[3].value, row[0].value): row
        for row in sheet.iter_rows(min_row=2)
    }
    # a.xlsx 丙 is valid; every non-valid survivor is warning or error.
    valid_row = by_source[("a.xlsx", "丙")]
    assert all(cell.fill.fill_type is None for cell in valid_row)
    warning_rows = [
        by_source[("a.xlsx", "乙")],
        by_source[("b.xlsx", "乙")],
        by_source[("a.xlsx", "甲")],
    ]
    for row in warning_rows:
        assert all(_rgb(cell) == WARNING_FILL_RGB for cell in row)
    error_row = by_source[("a.xlsx", None)]
    assert all(_rgb(cell) == ERROR_FILL_RGB for cell in error_row)
    header = sheet[1][0]
    assert _rgb(header) == HEADER_FILL_RGB
    assert header.font.bold is True
    workbook.close()


def test_report_columns_ordering_values_and_colors(tmp_path):
    result, output = _interaction_dataset(tmp_path)
    workbook = load_workbook(output)
    sheet = workbook[REPORT_SHEET]
    assert tuple(cell.value for cell in sheet[1]) == REPORT_COLUMNS
    rows = list(sheet.iter_rows(min_row=2))
    assert len(rows) == len(result.findings) == 8
    actual = [
        (
            row[0].value,
            row[1].value,
            row[2].value,
            row[3].value,
            row[4].value,
            row[5].value,
            row[6].value,
        )
        for row in rows
    ]
    assert [(r[0], r[1], r[2], r[3]) for r in actual] == [
        ("a.xlsx", 3, "R2", "ERROR"),
        ("b.xlsx", 2, "R1", "ERROR"),
        ("a.xlsx", 2, "R3", "WARNING"),
        ("a.xlsx", 2, "R4", "WARNING"),
        ("a.xlsx", 3, "R4", "WARNING"),
        ("a.xlsx", 4, "R4", "WARNING"),
        ("a.xlsx", 4, "R5", "WARNING"),
        ("b.xlsx", 3, "R5", "WARNING"),
    ]
    assert actual[0][4:6] == ("单位名称", None)
    assert actual[1][4:6] == (None, None)
    assert actual[2][4:6] == ("上报日期", "bad-date")
    assert actual[3][4:6] == ("数值", "bad-num")
    assert actual[5][4:6] == ("数值", "oops")
    assert actual[6][4:6] == (None, None)
    assert "完全重复" in actual[1][6] and "a.xlsx 第 2 行" in actual[1][6]
    for row, expected in zip(rows, actual):
        expected_color = ERROR_FILL_RGB if expected[3] == "ERROR" else WARNING_FILL_RGB
        assert all(_rgb(cell) == expected_color for cell in row)
    assert sheet.freeze_panes == "A2"
    assert sheet.auto_filter.ref == "A1:G9"
    workbook.close()


def test_summary_static_values_percentages_rules_and_native_chart(tmp_path):
    _, output = _interaction_dataset(tmp_path)
    workbook = load_workbook(output, data_only=False)
    sheet = workbook[SUMMARY_SHEET]
    assert sheet["B5"].value == 6
    assert sheet["A5"].value == "总行数"
    assert sheet["B6"].value == 1
    assert sheet["A6"].value == "有效行数"
    assert sheet["B7"].value == 5
    assert sheet["A7"].value == "异常行数"
    assert sheet["B8"].value == 5
    assert sheet["A8"].value == "合并总表行数"

    rule_counts = {
        sheet.cell(row=row, column=4).value: sheet.cell(row=row, column=6).value
        for row in range(5, 10)
    }
    assert rule_counts == {"R1": 1, "R2": 1, "R3": 1, "R4": 3, "R5": 2}
    assert [sheet.cell(row=row, column=4).value for row in range(5, 10)] == [
        "R1",
        "R2",
        "R3",
        "R4",
        "R5",
    ]
    assert sheet["A13"].value == "a.xlsx"
    assert [sheet.cell(row=13, column=col).value for col in range(2, 6)] == [4, 4 / 6, 3, 1]
    assert [sheet.cell(row=14, column=col).value for col in range(2, 6)] == [2, 2 / 6, 2, 0]
    assert sheet["C13"].number_format == "0.00%"
    assert sheet["C14"].number_format == "0.00%"
    # Every summary cell is a static value, never a formula.
    assert all(
        cell.data_type != "f"
        for row in sheet.iter_rows()
        for cell in row
    )
    assert len(sheet._charts) == 1
    chart = sheet._charts[0]
    assert chart.type == "col"
    assert chart.anchor._from.row >= 14
    workbook.close()

    with zipfile.ZipFile(output) as archive:
        chart_names = [name for name in archive.namelist() if name.startswith("xl/charts/chart")]
        assert len(chart_names) == 1
        chart_xml = archive.read(chart_names[0]).decode("utf-8")
        assert 'barDir val="col"' in chart_xml
        assert "各文件异常数对比" in chart_xml
        assert "异常行数" in chart_xml
        assert "来源文件" in chart_xml
        assert "'统计摘要'!$D$13:$D$14" in chart_xml
        assert "'统计摘要'!$A$13:$A$14" in chart_xml


def test_summary_keeps_zero_rule_counts_and_zero_anomaly_sources(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(input_dir / "a.xlsx", [["甲", "2026-01-01", -1]])
    make_xlsx(input_dir / "b.xlsx", [["乙", "2026-01-02", 2]])
    output = tmp_path / "out.xlsx"
    result = execute(input_dir, output, clock=lambda: FIXED_NOW)
    assert result.rule_counts == {"R1": 0, "R2": 0, "R3": 0, "R4": 1, "R5": 0}
    workbook = load_workbook(output)
    sheet = workbook[SUMMARY_SHEET]
    assert [sheet.cell(row=row, column=6).value for row in range(5, 10)] == [0, 0, 0, 1, 0]
    assert [sheet["A13"].value, sheet["B13"].value, sheet["D13"].value, sheet["E13"].value] == [
        "a.xlsx",
        1,
        1,
        0,
    ]
    assert [sheet["A14"].value, sheet["B14"].value, sheet["D14"].value, sheet["E14"].value] == [
        "b.xlsx",
        1,
        0,
        1,
    ]
    workbook.close()


def test_csv_formula_like_text_stays_literal_in_all_sheets(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_csv(input_dir / "a.csv", [["甲", "=1+1"]], headers=["单位名称", "备注"])
    make_csv(input_dir / "b.csv", [["乙", "=HYPERLINK(\"https://example.invalid\")"]], headers=["单位名称", "备注"])
    config = tmp_path / "config.json"
    config.write_text(
        json.dumps(
            {
                "required_columns": ["单位名称", "备注"],
                "date_columns": [],
                "unique_key": [],
                "numeric_columns": [],
                "max_value": {},
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    output = tmp_path / "out.xlsx"
    execute(input_dir, output, str(config), clock=lambda: FIXED_NOW)
    workbook = load_workbook(output, data_only=False)
    merged = workbook[MERGED_SHEET]
    values = {row[0].value: row[1] for row in merged.iter_rows(min_row=2)}
    assert values["甲"].value == "=1+1"
    assert values["甲"].data_type == "s"
    assert values["乙"].value.startswith("=HYPERLINK")
    assert values["乙"].data_type == "s"
    report = workbook[REPORT_SHEET]
    # R2 blank? No. Nothing was flagged, so report has no data rows.
    assert report.max_row == 1
    workbook.close()


def test_round_trip_restores_all_three_sheet_names_with_unicode(tmp_path):
    result, output = _interaction_dataset(tmp_path)
    assert result.import_time == "2026-12-22T07:08:09Z"
    workbook = load_workbook(output, read_only=True)
    assert sorted(workbook.sheetnames) == sorted(["合并总表", "异常报告", "统计摘要"])
    workbook.close()
