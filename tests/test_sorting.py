from __future__ import annotations

import json

from conftest import FIXED_NOW, make_xlsx
from excel_merger.pipeline import execute


def _config(tmp_path, **overrides):
    base = {
        "required_columns": [],
        "date_columns": [],
        "unique_key": [],
        "numeric_columns": [],
        "max_value": {},
    }
    base.update(overrides)
    path = tmp_path / "config.json"
    path.write_text(json.dumps(base, ensure_ascii=False), encoding="utf-8")
    return str(path)


def test_merged_sort_is_typed_unicode_sensitive_and_missing_last(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "a.xlsx",
        [
            ["A", "2026-01-02", "1"],
            ["A", "2026-01-01", "2"],
            ["A", "2026-01-01", "8"],
            ["a", "2026-01-01", "3"],
            ["B", "invalid", "4"],
            ["", "2026-01-01", "5"],
            ["  a  ", "2026-01-02", "9"],
            ["B", "2026-01-03", "10"],
        ],
    )
    make_xlsx(input_dir / "b.xlsx", [["A", "2026-01-01", "7"]])
    config_path = tmp_path / "schema.json"
    config_path.write_text(
        json.dumps(
            {
                "required_columns": ["单位名称"],
                "date_columns": ["上报日期"],
                "unique_key": ["单位名称", "上报日期"],
                "numeric_columns": ["数值"],
                "max_value": {},
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    result = execute(input_dir, tmp_path / "out.xlsx", str(config_path), clock=lambda: FIXED_NOW)
    actual = [(r.raw.source_file, r.raw.row_number) for r in result.merged_rows]
    assert actual == [
        ("a.xlsx", 3),
        ("a.xlsx", 4),
        ("b.xlsx", 2),
        ("a.xlsx", 2),
        ("a.xlsx", 9),
        ("a.xlsx", 5),
        ("a.xlsx", 8),
        ("a.xlsx", 6),
        ("a.xlsx", 7),
    ]
    # R5 is computed on normalized trimmed keys across all three A rows.
    assert result.rule_counts["R5"] == 3
    assert result.rule_counts["R3"] == 1
    assert result.rule_counts["R2"] == 1


def test_numeric_unique_key_sorts_numerically_and_invalid_key_last(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "a.xlsx",
        [
            ["10", "a"],
            ["2", "b"],
            ["100.5", "c"],
            ["3.5", "d"],
            ["bad", "e"],
            [None, "空键"],
        ],
        headers=["序号", "备注"],
    )
    config = _config(
        tmp_path,
        unique_key=["序号"],
        numeric_columns=["序号"],
        max_value={},
    )
    result = execute(input_dir, tmp_path / "out.xlsx", config, clock=lambda: FIXED_NOW)
    values = [row.values["序号"] for row in result.merged_rows]
    assert values[:4] == [2, 3.5, 10, 100.5]
    assert values[4:] == ["bad", None]
    assert [(row.raw.source_file, row.raw.row_number) for row in result.merged_rows[4:]] == [
        ("a.xlsx", 6),
        ("a.xlsx", 7),
    ]
    assert result.rule_counts["R4"] == 1  # "bad"; blank is only a required issue, and R2 is off


def test_empty_unique_key_falls_back_to_source_then_input_order(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(input_dir / "a.xlsx", [["z"], ["a"]], headers=["任意"])
    make_xlsx(input_dir / "b.xlsx", [["m"]], headers=["任意"])
    config = _config(tmp_path)
    result = execute(input_dir, tmp_path / "out.xlsx", config, clock=lambda: FIXED_NOW)
    assert [
        (row.raw.source_file, row.raw.row_number) for row in result.merged_rows
    ] == [("a.xlsx", 2), ("a.xlsx", 3), ("b.xlsx", 2)]
    assert result.findings == []
