from __future__ import annotations

import json
from decimal import Decimal
from pathlib import Path

import pytest

from conftest import BASE_HEADERS, make_xlsx
from excel_merger.config import (
    builtin_settings,
    resolve_config,
    validate_settings_columns,
)
from excel_merger.errors import ConfigError
from excel_merger.pipeline import execute


def test_builtin_defaults_equal_specification_example():
    settings = builtin_settings()
    assert settings.required_columns == ("单位名称", "上报日期", "数值")
    assert settings.date_columns == ("上报日期",)
    assert settings.unique_key == ("单位名称", "上报日期")
    assert settings.numeric_columns == ("数值",)
    assert settings.max_value == {"数值": Decimal("99999")}


def test_empty_object_inherits_defaults_and_partial_overlay_replaces_keys(tmp_path):
    (tmp_path / "config.json").write_text("{}", encoding="utf-8")
    inherited, chosen = resolve_config(tmp_path, None)
    assert inherited == builtin_settings()
    assert chosen == tmp_path / "config.json"

    (tmp_path / "config.json").write_text(
        json.dumps(
            {
                "required_columns": ["单位名称"],
                "numeric_columns": [],
                "max_value": {},
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    overridden, _ = resolve_config(tmp_path, None)
    assert overridden.required_columns == ("单位名称",)
    assert overridden.date_columns == ("上报日期",)
    assert overridden.unique_key == ("单位名称", "上报日期")
    assert overridden.numeric_columns == ()
    assert overridden.max_value == {}


def test_disabling_each_optional_rule_is_possible(tmp_path):
    raw = {
        "required_columns": [],
        "date_columns": [],
        "unique_key": [],
        "numeric_columns": [],
        "max_value": {},
    }
    (tmp_path / "config.json").write_text(
        json.dumps(raw, ensure_ascii=False), encoding="utf-8"
    )
    settings, _ = resolve_config(tmp_path, None)
    assert settings.required_columns == ()
    assert settings.date_columns == ()
    assert settings.unique_key == ()
    assert settings.numeric_columns == ()
    assert settings.max_value == {}


def test_explicit_config_has_priority_over_input_directory(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    (input_dir / "config.json").write_text(
        json.dumps({"required_columns": []}), encoding="utf-8"
    )
    explicit = tmp_path / "explicit.json"
    explicit.write_text(
        json.dumps({"required_columns": ["数值"]}, ensure_ascii=False),
        encoding="utf-8",
    )
    settings, chosen = resolve_config(input_dir, str(explicit))
    assert chosen == explicit
    assert settings.required_columns == ("数值",)


@pytest.mark.parametrize(
    "payload",
    [
        '{"unknown": []}',
        '{"required_columns": "单位名称"}',
        '{"required_columns": [1]}',
        '{"required_columns": [""]}',
        '{"required_columns": ["单位名称", "单位名称"]}',
        '{"max_value": {"数值": true}}',
        '{"max_value": {"数值": -1}}',
        '{"max_value": {"数值": "99999"}}',
        '{"max_value": {"数值": null}}',
        '{"max_value": {"金额": 10}}',
        '{"date_columns": ["数值"]}',
        '{"max_value": {"数值": 1}, "max_value": {"数值": 2}}',
        '{"max_value": {"数值": NaN}}',
        '{"max_value": {"数值": Infinity}}',
        "[]",
        "not-json",
    ],
)
def test_invalid_configuration_is_blocking(tmp_path, payload):
    (tmp_path / "config.json").write_text(payload, encoding="utf-8")
    with pytest.raises(ConfigError):
        resolve_config(tmp_path, None)


def test_malformed_utf8_and_missing_explicit_config_are_blocking(tmp_path):
    (tmp_path / "config.json").write_bytes(b"\xff\xfe{")
    with pytest.raises(ConfigError):
        resolve_config(tmp_path, None)
    with pytest.raises(ConfigError):
        resolve_config(tmp_path, str(tmp_path / "absent.json"))


def test_config_columns_must_exist_in_real_headers():
    settings = builtin_settings()
    validate_settings_columns(settings, list(BASE_HEADERS))
    with pytest.raises(ConfigError, match="不存在"):
        validate_settings_columns(settings, ["部门", "日期", "金额"])


def test_unknown_custom_columns_without_override_is_fatal(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "a.xlsx",
        [["行政部", "2026-01-01", 1]],
        headers=["部门", "日期", "金额"],
    )
    with pytest.raises(ConfigError, match="不存在"):
        execute(input_dir, tmp_path / "out.xlsx")


def test_full_override_works_for_a_different_flat_schema(tmp_path):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    make_xlsx(
        input_dir / "a.xlsx",
        [["行政部", "2026-01-01", 10]],
        headers=["部门", "日期", "金额"],
    )
    make_xlsx(
        input_dir / "b.xlsx",
        [["财务部", "2026-01-02", -2]],
        headers=["金额", "部门", "日期"],  # order-only difference is allowed
    )
    config = tmp_path / "config.json"
    config.write_text(
        json.dumps(
            {
                "required_columns": ["部门", "日期", "金额"],
                "date_columns": ["日期"],
                "unique_key": ["部门", "日期"],
                "numeric_columns": ["金额"],
                "max_value": {"金额": 100},
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    result = execute(input_dir, tmp_path / "out.xlsx", str(config))
    assert result.columns == ["部门", "日期", "金额"]
    assert result.total_rows == 2
    assert result.rule_counts["R4"] == 1
