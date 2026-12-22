from __future__ import annotations

import json
from datetime import datetime

from openpyxl import Workbook, load_workbook

from conftest import FIXED_NOW, make_xlsx
from excel_merger.pipeline import execute


def _run(input_dir, tmp_path, clock=lambda: FIXED_NOW, config=None):
    output = tmp_path / "out.xlsx"
    return execute(input_dir, output, config, clock=clock), output


def _by_unit(result):
    return {
        row.raw.values["单位名称"]: row
        for row in result.merged_rows
        if isinstance(row.raw.values["单位名称"], str)
    }


def test_r1_duplicates_keep_first_remove_rest_and_report_only_r1(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "a.xlsx",
        [
            ["甲", "2026-01-01", 10],
            ["甲", "2026-01-01", 10.0],
            ["乙", "2026-01-02", None],
            ["乙", "2026-01-02", None],
        ],
    )
    make_xlsx(
        input_dir / "b.xlsx",
        [["甲", "2026-01-01", 10.0]],
    )
    result, _ = _run(input_dir, tmp_path)
    r1 = [finding for finding in result.findings if finding.rule_id == "R1"]
    assert len(r1) == 3
    assert all(f.severity == "ERROR" and f.field_name is None for f in r1)
    assert all(f.original_value is None for f in r1)
    assert [(f.source_file, f.row_number) for f in r1] == [
        ("a.xlsx", 3),
        ("a.xlsx", 5),
        ("b.xlsx", 2),
    ]
    # The kept blank-number row gets R2; its removed duplicate only gets R1.
    r2 = [finding for finding in result.findings if finding.rule_id == "R2"]
    assert [(f.source_file, f.row_number, f.field_name) for f in r2] == [
        ("a.xlsx", 4, "数值")
    ]
    assert "a.xlsx 第 2 行" in r1[0].message
    assert result.merged_row_count == 2
    assert result.total_rows == 5
    assert result.abnormal_rows == 4
    assert result.valid_rows == 1
    assert result.rule_counts == {"R1": 3, "R2": 1, "R3": 0, "R4": 0, "R5": 0}
    assert [row.raw.values["单位名称"] for row in result.merged_rows] == ["乙", "甲"]


def test_r1_type_aware_equality_without_rule_side_effects(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "data.xlsx",
        [
            ["甲", None],
            ["甲", ""],
            ["甲", " "],
            ["甲", "1"],
            ["甲", 1],
            ["乙", 1],
            ["乙", 1.0],
            ["丙", datetime(2026, 1, 1)],
            ["丙", datetime(2026, 1, 1, 0, 0)],
            ["丁", datetime(2026, 1, 1)],
            ["丁", "2026-01-01"],
            ["戊", True],
            ["戊", 1],
        ],
        headers=["键", "值"],
    )
    config = tmp_path / "config.json"
    config.write_text(
        json.dumps(
            {
                "required_columns": [],
                "date_columns": [],
                "unique_key": [],
                "numeric_columns": [],
                "max_value": {},
            }
        ),
        encoding="utf-8",
    )
    result, _ = _run(input_dir, tmp_path, config=str(config))
    duplicates = [f for f in result.findings if f.rule_id == "R1"]
    assert [(f.row_number) for f in duplicates] == [3, 8, 10]
    assert len(result.findings) == 3
    assert result.total_rows == 13
    assert result.merged_row_count == 10


def test_r2_each_blank_required_field_is_a_finding_and_rows_stay(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "data.xlsx",
        [
            ["甲", "2026-01-01", 1],
            ["", "2026-01-02", 2],
            ["乙", "", "   "],
            ["   ", "2026-01-03", None],
        ],
    )
    result, _ = _run(input_dir, tmp_path)
    r2 = [f for f in result.findings if f.rule_id == "R2"]
    assert result.rule_counts["R2"] == 5
    assert result.rule_counts["R3"] == 0
    assert result.rule_counts["R4"] == 0
    assert all(f.severity == "ERROR" and f.original_value is None for f in r2)
    assert [(f.row_number, f.field_name) for f in r2] == [
        (3, "单位名称"),
        (4, "上报日期"),
        (4, "数值"),
        (5, "单位名称"),
        (5, "数值"),
    ]
    assert result.merged_row_count == 4
    assert result.abnormal_rows == 3
    assert result.valid_rows == 1


def test_r3_accepts_every_whitelisted_format_and_normalizes_dates(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "data.xlsx",
        [
            ["甲", "2026-01-01", 1],
            ["乙", "2026/1/2", 2],
            ["丙", "2026.02.03", 3],
            ["丁", "2026年2月4日", 4],
            ["戊", "20260205", 5],
            ["己", datetime(2026, 2, 6), 6],
            ["庚", datetime(2026, 2, 7, 0, 0, 0), 7],
            ["辛", " 2026-02-08 ", 8],
            ["壬", "20240229", 9],
        ],
    )
    result, output = _run(input_dir, tmp_path)
    assert result.rule_counts["R3"] == 0
    assert not [f for f in result.findings if f.rule_id == "R3"]
    expected = [
        datetime(2026, 1, 1),
        datetime(2026, 1, 2),
        datetime(2026, 2, 3),
        datetime(2026, 2, 4),
        datetime(2026, 2, 5),
        datetime(2026, 2, 6),
        datetime(2026, 2, 7),
        datetime(2026, 2, 8),
        datetime(2024, 2, 29),
    ]
    rows_by_unit = _by_unit(result)
    assert [
        rows_by_unit[unit].values["上报日期"]
        for unit in ["甲", "乙", "丙", "丁", "戊", "己", "庚", "辛", "壬"]
    ] == expected
    workbook = load_workbook(output)
    sheet = workbook["合并总表"]
    values = [sheet.cell(row=row, column=2) for row in range(2, 11)]
    assert all(isinstance(cell.value, datetime) for cell in values)
    assert all(cell.number_format == "yyyy-mm-dd" for cell in values)
    workbook.close()


def test_r3_rejections_preserve_original_and_are_warnings(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "data.xlsx",
        [
            ["甲", "12月5日", 1],
            ["乙", "2026.02.30", 2],
            ["丙", 45292, 3],
            ["丁", datetime(2026, 1, 1, 8, 30), 4],
            ["戊", "2026-02-29", 5],
            ["己", "1899-12-31", 6],
            ["庚", "2026-01-01 00:00:00", 7],
            ["辛", True, 8],
        ],
    )
    result, _ = _run(input_dir, tmp_path)
    r3 = [f for f in result.findings if f.rule_id == "R3"]
    assert len(r3) == 8
    assert result.rule_counts["R3"] == 8
    assert all(f.severity == "WARNING" and f.field_name == "上报日期" for f in r3)
    assert result.rule_counts["R4"] == 0
    assert result.rule_counts["R5"] == 0
    rows = _by_unit(result)
    assert rows["甲"].raw.values["上报日期"] == "12月5日"
    assert rows["乙"].raw.values["上报日期"] == "2026.02.30"
    assert rows["丙"].values["上报日期"] == 45292
    assert rows["丁"].values["上报日期"] == datetime(2026, 1, 1, 8, 30)
    assert "包含非午夜时间部分" in next(f.message for f in r3 if f.row_number == 5)
    assert "无法无歧义" in next(f.message for f in r3 if f.row_number == 2)
    assert all(not evaluated.date_ok.get("上报日期", False) for evaluated in result.merged_rows)
    assert any(f.original_value == "2026-01-01 08:30:00" for f in r3)
    assert any(f.original_value == "TRUE" for f in r3)


def test_r4_valid_boundaries_are_normalized_without_findings(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    valid = [
        ("zero", 0),
        ("max", 99999),
        ("space", " 12.50 "),
        ("plus", "+3"),
        ("dot", ".5"),
        ("exp", "1e3"),
        ("negzero", "-0"),
        ("tiny", 0.1),
        ("leading", "0007"),
    ]
    make_xlsx(
        input_dir / "data.xlsx",
        [[name, "2026-01-01", value] for name, value in valid],
    )
    result, _ = _run(input_dir, tmp_path)
    assert result.rule_counts["R4"] == 0
    assert len(result.findings) == 0
    rows = _by_unit(result)
    assert rows["space"].values["数值"] == 12.5
    assert rows["plus"].values["数值"] == 3
    assert rows["dot"].values["数值"] == 0.5
    assert rows["exp"].values["数值"] == 1000
    assert rows["negzero"].values["数值"] == 0
    assert rows["tiny"].values["数值"] == 0.1
    assert rows["leading"].values["数值"] == 7
    assert rows["zero"].values["数值"] == 0
    assert rows["max"].values["数值"] == 99999
    assert all(row.numeric_ok["数值"] for row in result.merged_rows)


def test_r4_rejections_boundaries_and_precision_guard(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    rows = [
        ("neg_actual", -5),
        ("neg_text", "-2.5"),
        ("over_text", "100000"),
        ("over_actual", 100000.5),
        ("comma", "1,234"),
        ("currency", "¥100"),
        ("percent", "12%"),
        ("fullwidth", "１２３"),
        ("nan", "NaN"),
        ("inf", "inf"),
        ("boolean", True),
        ("long_integer", "12345678901234567890"),
        ("neg_long", "-99999999999999999999"),
        ("huge_exp", "1e400"),
    ]
    make_xlsx(
        input_dir / "data.xlsx",
        [[name, "2026-01-01", value] for name, value in rows],
    )
    result, _ = _run(input_dir, tmp_path)
    r4 = [f for f in result.findings if f.rule_id == "R4"]
    assert result.rule_counts["R4"] == len(rows)
    assert all(f.severity == "WARNING" and f.field_name == "数值" for f in r4)
    by_name = _by_unit(result)
    assert by_name["neg_actual"].values["数值"] == -5
    assert by_name["neg_text"].values["数值"] == -2.5
    assert by_name["over_text"].values["数值"] == 100000
    assert by_name["over_actual"].values["数值"] == 100000.5
    for name in ("comma", "currency", "percent", "fullwidth", "nan", "inf"):
        assert by_name[name].values["数值"] == dict(rows)[name]
        assert not by_name[name].numeric_ok["数值"]
    assert by_name["boolean"].values["数值"] is True
    for name in ("long_integer", "neg_long", "huge_exp"):
        assert by_name[name].values["数值"] == dict(rows)[name]
        assert isinstance(by_name[name].values["数值"], str)
        assert not by_name[name].numeric_ok["数值"]
    messages = {
        evaluated.raw.values["单位名称"]: next(
            finding.message
            for finding in evaluated.findings
            if finding.rule_id == "R4"
        )
        for evaluated in result.merged_rows
    }
    assert "负数" in messages["neg_actual"]
    assert "超过上限 99999" in messages["over_text"]
    assert "可保真" in messages["long_integer"]
    assert "负数" in messages["neg_long"] and "可保真" in messages["neg_long"]
    assert "超过上限" in messages["huge_exp"] and "可保真" in messages["huge_exp"]
    assert messages["comma"].count("数值") == 1


def test_r4_skips_blank_and_honors_absent_upper_bound(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "data.xlsx",
        [["甲", "2026-01-01", 1000000], ["乙", "2026-01-02", "   "]],
    )
    config = tmp_path / "config.json"
    config.write_text('{"max_value": {}}', encoding="utf-8")
    result, _ = _run(input_dir, tmp_path, config=str(config))
    assert result.rule_counts["R4"] == 0
    # Whitespace-only optional numeric is blank but not required here.
    config.write_text(
        json.dumps(
            {
                "required_columns": ["单位名称"],
                "max_value": {},
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    result, _ = _run(input_dir, tmp_path, config=str(config))
    assert result.rule_counts["R4"] == 0
    assert result.rule_counts["R2"] == 0


def test_r5_marks_every_member_of_cross_file_groups_only(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "a.xlsx",
        [
            ["总部", "2026-01-01", 10],
            [" 分部 ", "2026/01/02", 20],
            ["Case", "2026-01-03", 30],
            ["同文件", "2026-01-04", 40],
            ["同文件", "2026-01-04", 41],
            ["孤儿", "坏日期", 50],
            ["缺键", "", 60],
        ],
    )
    make_xlsx(
        input_dir / "b.xlsx",
        [
            ["总部", "2026.01.01", 11],
            ["分部", "2026-01-02", 21],
            ["case", "2026-01-03", 31],
            ["孤儿", "坏日期", 51],
        ],
    )
    make_xlsx(
        input_dir / "c.xlsx",
        [
            ["总部", "20260101", 12],
            [" 总部 ", "2026-01-01", 13],
        ],
    )
    result, _ = _run(input_dir, tmp_path)
    r5 = [f for f in result.findings if f.rule_id == "R5"]
    assert len(r5) == 6
    assert all(f.severity == "WARNING" and f.field_name is None for f in r5)
    assert all(f.original_value is None for f in r5)
    locations = {(f.source_file, f.row_number) for f in r5}
    assert locations == {
        ("a.xlsx", 2),
        ("a.xlsx", 3),
        ("b.xlsx", 2),
        ("b.xlsx", 3),
        ("c.xlsx", 2),
        ("c.xlsx", 3),
    }
    for finding in r5:
        assert "冲突记录" in finding.message
        if (finding.source_file, finding.row_number) in {
            ("a.xlsx", 2),
            ("b.xlsx", 2),
            ("c.xlsx", 2),
            ("c.xlsx", 3),
        }:
            assert "a.xlsx 第 2 行" in finding.message
            assert "b.xlsx 第 2 行" in finding.message
            assert "c.xlsx 第 2 行" in finding.message
            assert "c.xlsx 第 3 行" in finding.message
            assert "2026-01-01" in finding.message
    # Lower-case "case" is a different case-sensitive text key.
    assert not any(f.source_file == "b.xlsx" and f.row_number == 4 for f in r5)
    # Same-file collisions alone are outside R5.
    assert not any(f.row_number in (5, 6) and f.source_file == "a.xlsx" for f in r5)
    # Invalid/blank date keys are skipped by R5 (but still get R3/R2).
    assert not any(f.source_file == "a.xlsx" and f.row_number in (7, 8) for f in r5)
    assert result.rule_counts["R3"] == 2
    assert result.rule_counts["R2"] == 1


def test_rule_interactions_short_circuit_r1_and_allow_multi_hit_rows(tmp_path):
    input_dir = tmp_path / "in"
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
    result, _ = _run(input_dir, tmp_path)
    assert result.rule_counts == {
        "R1": 1,
        "R2": 1,
        "R3": 1,
        "R4": 3,
        "R5": 2,
    }
    assert len(result.findings) == 8
    duplicate = next(f for f in result.findings if f.rule_id == "R1")
    assert (duplicate.source_file, duplicate.row_number) == ("b.xlsx", 2)
    assert [
        finding.rule_id
        for finding in result.findings
        if finding.source_file == "b.xlsx" and finding.row_number == 2
    ] == ["R1"]
    a_rows = {row.raw.row_number: row for row in result.merged_rows if row.raw.source_file == "a.xlsx"}
    assert {f.rule_id for f in a_rows[2].findings} == {"R3", "R4"}
    assert {f.rule_id for f in a_rows[3].findings} == {"R2", "R4"}
    assert {f.rule_id for f in a_rows[4].findings} == {"R4", "R5"}
    assert result.total_rows == 6
    assert result.abnormal_rows == 5
    assert result.valid_rows == 1
    assert result.merged_row_count == 5
    assert [f.severity for f in result.findings] == [
        "ERROR",
        "ERROR",
        "WARNING",
        "WARNING",
        "WARNING",
        "WARNING",
        "WARNING",
        "WARNING",
    ]
