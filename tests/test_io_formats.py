from __future__ import annotations

from datetime import datetime

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from conftest import (
    BASE_HEADERS,
    FIXED_NOW,
    inject_formula_cache,
    make_csv,
    make_xls,
    make_xlsx,
)
from excel_merger.errors import InputError, MergeBlockedError, OutputError
from excel_merger.pipeline import execute


def _run(input_dir, tmp_path, config=None):
    output = tmp_path / "out.xlsx"
    result = execute(input_dir, output, config, clock=lambda: FIXED_NOW)
    return result, output


@pytest.mark.parametrize("encoding", ["utf-8-sig", "utf-8", "gb18030"])
def test_csv_supported_encodings_round_trip_chinese(tmp_path, encoding):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_csv(input_dir / "部门.csv", [["行政部", "2026-01-01", "10"]], encoding=encoding)
    result, output = _run(input_dir, tmp_path)
    assert result.total_rows == 1
    assert result.merged_rows[0].values["单位名称"] == "行政部"
    assert result.merged_rows[0].values["数值"] == 10
    workbook = load_workbook(output, read_only=True)
    assert workbook["合并总表"]["A2"].value == "行政部"
    workbook.close()


def test_csv_invalid_encoding_is_blocking(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    (input_dir / "broken.csv").write_bytes(b"\xff\xff\xff")
    with pytest.raises(InputError, match="UTF-8 或 GB18030"):
        _run(input_dir, tmp_path)


def test_csv_only_comma_separator_is_accepted(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    (input_dir / "semi.csv").write_text(
        "单位名称;上报日期;数值\n甲;2026-01-01;10\n", encoding="utf-8"
    )
    with pytest.raises(MergeBlockedError):
        _run(input_dir, tmp_path)


def test_csv_logical_row_numbers_quoted_newlines_blank_records_and_padding(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    text = (
        "单位名称,上报日期,数值\n"
        '"甲","2026-01-01","10"\n'
        "\n"
        '"乙","2026-01-02","20"\n'
        '"多行\n单位","2026-01-03","30"\n'
        '"丙","2026-01-04"\n'
        '"丁","2026-01-05","40",,\n'
    )
    (input_dir / "logical.csv").write_bytes(text.encode("utf-8"))
    result, _ = _run(input_dir, tmp_path)
    assert sorted(row.raw.row_number for row in result.merged_rows) == [2, 4, 5, 6, 7]
    by_name = {row.raw.values["单位名称"]: row for row in result.merged_rows}
    assert by_name["甲"].raw.row_number == 2
    assert by_name["乙"].raw.row_number == 4  # blank logical record takes position 3
    assert by_name["多行\n单位"].raw.row_number == 5  # one logical record across two lines
    assert by_name["丙"].raw.row_number == 6
    assert by_name["丙"].values["数值"] is None
    assert by_name["丁"].raw.row_number == 7  # extra empty CSV fields tolerated
    assert result.total_rows == 5
    assert result.rule_counts["R2"] == 1
    finding = next(f for f in result.findings if f.rule_id == "R2")
    assert (finding.source_file, finding.row_number, finding.field_name) == (
        "logical.csv",
        6,
        "数值",
    )


def test_csv_extra_nonblank_fields_and_malformed_quotes_are_blocking(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    (input_dir / "wide.csv").write_text(
        "单位名称,上报日期,数值\n甲,2026-01-01,10,意外\n", encoding="utf-8"
    )
    with pytest.raises(InputError, match="超过表头"):
        _run(input_dir, tmp_path)
    (input_dir / "wide.csv").write_text(
        '单位名称,上报日期,数值\n"甲,2026-01-01,10\n', encoding="utf-8"
    )
    with pytest.raises(InputError, match="合法 CSV"):
        _run(input_dir, tmp_path)


@pytest.mark.parametrize(
    "content",
    [b"", "\ufeff单位名称,上报日期,数值\n".encode("utf-8"), "单位名称,上报日期,数值\n  , , \n".encode("utf-8")],
)
def test_csv_empty_header_only_or_blank_rows_are_blocking(tmp_path, content):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    (input_dir / "empty.csv").write_bytes(content)
    with pytest.raises(InputError):
        _run(input_dir, tmp_path)


def test_xlsx_hidden_rows_and_columns_read_but_trailing_formatted_area_trimmed(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "台账"
    sheet.append(BASE_HEADERS)
    sheet.append(["甲", "2026-01-01", 10])
    sheet.append(["乙", "2026-01-02", 20])
    sheet.row_dimensions[3].hidden = True
    sheet.column_dimensions["B"].hidden = True
    sheet["Z100"].fill = PatternFill(fill_type="solid", fgColor="FFFF00")
    path = input_dir / "hidden.xlsx"
    workbook.save(path)
    result, _ = _run(input_dir, tmp_path)
    assert result.total_rows == 2
    assert result.columns == BASE_HEADERS
    assert {row.raw.values["单位名称"] for row in result.merged_rows} == {"甲", "乙"}
    assert all(isinstance(row.values["上报日期"], datetime) for row in result.merged_rows)
    assert result.rule_counts["R2"] == 0


def test_xlsx_multiple_nonempty_visible_sheets_fatal_hidden_and_empty_ignored(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    workbook = Workbook()
    first = workbook.active
    first.title = "一月"
    first.append(BASE_HEADERS)
    first.append(["甲", "2026-01-01", 1])
    second = workbook.create_sheet("二月")
    second.append(BASE_HEADERS)
    second.append(["乙", "2026-02-01", 2])
    workbook.save(input_dir / "multi.xlsx")
    with pytest.raises(InputError, match="多个非空可见 Sheet.*一月、二月"):
        _run(input_dir, tmp_path)

    (input_dir / "multi.xlsx").unlink()
    workbook = Workbook()
    visible = workbook.active
    visible.title = "上报表"
    visible.append(BASE_HEADERS)
    visible.append(["甲", "2026-01-01", 1])
    workbook.create_sheet("空模板")
    hidden = workbook.create_sheet("隐藏附表")
    hidden.append(BASE_HEADERS)
    hidden.append(["乙", "2026-02-01", 2])
    hidden.sheet_state = "hidden"
    workbook.save(input_dir / "single.xlsx")
    result, _ = _run(input_dir, tmp_path)
    assert result.total_rows == 1
    assert result.merged_rows[0].values["单位名称"] == "甲"


def test_xlsx_merged_cells_are_blocking(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    workbook = Workbook()
    sheet = workbook.active
    sheet.append([*BASE_HEADERS, "备注"])
    sheet.append(["甲", "2026-01-01", 1, "x"])
    sheet.merge_cells("D2:E2")
    workbook.save(input_dir / "merged.xlsx")
    with pytest.raises(InputError, match="合并单元格"):
        _run(input_dir, tmp_path)


def test_xlsx_formula_without_cached_result_is_blocking(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    path = make_xlsx(input_dir / "formula.xlsx", [["甲", "2026-01-01", "=1+2"]])
    with pytest.raises(InputError, match="没有缓存结果"):
        _run(input_dir, tmp_path)
    # A real cached result is used; the formula source is never treated as data.
    inject_formula_cache(path, "C2", 3)
    result, output = _run(input_dir, tmp_path)
    assert result.total_rows == 1
    assert result.rule_counts["R4"] == 0
    assert result.merged_rows[0].values["数值"] == 3
    workbook = load_workbook(output, data_only=False)
    assert workbook["合并总表"]["C2"].value == 3
    workbook.close()


def test_xlsx_cached_empty_formula_is_blank_not_missing_cache(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    path = make_xlsx(
        input_dir / "empty_formula.xlsx",
        [["甲", "2026-01-01", '=IF(1=1,"","x")']],
    )
    inject_formula_cache(path, "C2", None)
    result, _ = _run(input_dir, tmp_path)
    assert result.rule_counts["R2"] == 1
    finding = next(f for f in result.findings if f.rule_id == "R2")
    assert finding.field_name == "数值"
    assert result.merged_rows[0].values["数值"] is None


def test_xlsx_corrupt_file_is_blocking(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    (input_dir / "corrupt.xlsx").write_bytes(b"not a zip file")
    with pytest.raises(InputError, match="无法读取"):
        _run(input_dir, tmp_path)


def test_legacy_xls_reads_real_dates_numbers_and_text(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xls(
        input_dir / "旧系统.xls",
        [
            ["甲", datetime(2026, 1, 1), 10],
            ["乙", "2026/01/02", 20.5],
        ],
    )
    result, output = _run(input_dir, tmp_path)
    assert result.source_files == ["旧系统.xls"]
    assert result.total_rows == 2
    assert result.rule_counts["R3"] == 0
    assert result.rule_counts["R4"] == 0
    by_name = {row.raw.values["单位名称"]: row for row in result.merged_rows}
    assert by_name["甲"].values["上报日期"] == datetime(2026, 1, 1)
    assert by_name["甲"].values["数值"] == 10
    assert by_name["乙"].values["上报日期"] == datetime(2026, 1, 2)
    assert by_name["乙"].values["数值"] == 20.5
    workbook = load_workbook(output, read_only=True)
    assert workbook["合并总表"]["D2"].value == "旧系统.xls"
    workbook.close()


def test_directory_discovery_is_top_level_sorted_and_skips_hidden_temp(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(input_dir / "a部门.xlsx", [["甲", "2026-01-01", 1]])
    make_csv(input_dir / "B部门.csv", [["乙", "2026-01-02", 2]])
    (input_dir / "~$锁文件.xlsx").write_bytes(b"corrupt")
    (input_dir / ".hidden.xlsx").write_bytes(b"corrupt")
    (input_dir / "说明.txt").write_text("ignored", encoding="utf-8")
    nested = input_dir / "子目录"
    nested.mkdir()
    make_xlsx(nested / "子文件.xlsx", [["丙", "2026-01-03", 3]])
    result, _ = _run(input_dir, tmp_path)
    assert result.source_files == ["a部门.xlsx", "B部门.csv"]
    assert result.total_rows == 2
    assert {row.raw.values["单位名称"] for row in result.merged_rows} == {"甲", "乙"}


def test_no_supported_files_is_blocking(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    (input_dir / "note.txt").write_text("no data", encoding="utf-8")
    with pytest.raises(InputError, match="没有可读"):
        _run(input_dir, tmp_path)


def test_output_inside_input_bad_suffix_missing_dirs_and_directory_target(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(input_dir / "a.xlsx", [["甲", "2026-01-01", 1]])
    with pytest.raises(OutputError, match="不能位于输入目录内"):
        execute(input_dir, input_dir / "result.xlsx")
    assert not (input_dir / "result.xlsx").exists()
    with pytest.raises(MergeBlockedError, match=".xlsx"):
        execute(input_dir, tmp_path / "result.xls")
    with pytest.raises(MergeBlockedError, match="输出目录不存在"):
        execute(input_dir, tmp_path / "missing" / "result.xlsx")
    with pytest.raises(MergeBlockedError, match="输入目录不存在"):
        execute(tmp_path / "absent", tmp_path / "result.xlsx")
    file_input = tmp_path / "input-file"
    file_input.write_text("x", encoding="utf-8")
    with pytest.raises(MergeBlockedError, match="--input 必须是目录"):
        execute(file_input, tmp_path / "result.xlsx")
    directory_target = tmp_path / "already-a-directory.xlsx"
    directory_target.mkdir()
    with pytest.raises(MergeBlockedError, match="输出路径是目录"):
        execute(input_dir, directory_target)
