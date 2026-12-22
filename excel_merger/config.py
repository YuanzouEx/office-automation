"""Strict configuration loading and validation."""

from __future__ import annotations

import json
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any

from .errors import ConfigError


DEFAULT_CONFIG: dict[str, Any] = {
    "required_columns": ["单位名称", "上报日期", "数值"],
    "date_columns": ["上报日期"],
    "unique_key": ["单位名称", "上报日期"],
    "numeric_columns": ["数值"],
    "max_value": {"数值": 99999},
}
CONFIG_KEYS = tuple(DEFAULT_CONFIG)


@dataclass(frozen=True)
class Settings:
    required_columns: tuple[str, ...]
    date_columns: tuple[str, ...]
    unique_key: tuple[str, ...]
    numeric_columns: tuple[str, ...]
    max_value: dict[str, Decimal]


def _strict_pairs(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for key, value in pairs:
        if key in result:
            raise ConfigError(f"配置含重复的 JSON 键：{key!r}")
        result[key] = value
    return result


def _reject_constant(token: str) -> None:
    raise ConfigError(f"配置不允许非有限数字常量：{token}")


def _string_list(raw: dict[str, Any], key: str) -> tuple[str, ...]:
    value = raw[key]
    if not isinstance(value, list):
        raise ConfigError(f"配置项 {key} 必须是字符串数组")
    result: list[str] = []
    for item in value:
        if not isinstance(item, str) or not item.strip():
            raise ConfigError(f"配置项 {key} 只能包含非空列名字符串")
        if item in result:
            raise ConfigError(f"配置项 {key} 含重复列名：{item!r}")
        result.append(item)
    return tuple(result)


def _parse_settings(raw: Any, origin: str) -> Settings:
    if not isinstance(raw, dict):
        raise ConfigError(f"{origin}：配置顶层必须是 JSON 对象")
    unknown = [key for key in raw if key not in DEFAULT_CONFIG]
    if unknown:
        raise ConfigError(f"{origin}：未知配置键：{', '.join(map(str, unknown))}")

    effective = dict(DEFAULT_CONFIG)
    effective.update(raw)
    required = _string_list(effective, "required_columns")
    dates = _string_list(effective, "date_columns")
    unique = _string_list(effective, "unique_key")
    numeric = _string_list(effective, "numeric_columns")

    overlap = [col for col in dates if col in numeric]
    if overlap:
        raise ConfigError(
            "同一列不能同时是日期列和数值列：" + "、".join(overlap)
        )

    max_raw = effective["max_value"]
    if not isinstance(max_raw, dict):
        raise ConfigError("配置项 max_value 必须是对象")
    max_value: dict[str, Decimal] = {}
    for column, bound in max_raw.items():
        if not isinstance(column, str) or not column.strip():
            raise ConfigError("配置项 max_value 的键必须是非空列名")
        if isinstance(bound, bool) or not isinstance(bound, (int, Decimal)):
            raise ConfigError(f"max_value[{column!r}] 必须是 JSON 数字")
        decimal_bound = Decimal(bound) if isinstance(bound, int) else bound
        if not decimal_bound.is_finite() or decimal_bound < 0:
            raise ConfigError(
                f"max_value[{column!r}] 必须是有限且不小于 0 的数字"
            )
        if column not in numeric:
            raise ConfigError(
                f"max_value 引用了未列入 numeric_columns 的列：{column!r}"
            )
        max_value[column] = decimal_bound

    return Settings(
        required_columns=required,
        date_columns=dates,
        unique_key=unique,
        numeric_columns=numeric,
        max_value=max_value,
    )


def builtin_settings() -> Settings:
    """Return the effective built-in settings (the specification example)."""

    return _parse_settings({}, "内置默认配置")


def _read_json(path: Path) -> Any:
    try:
        text = path.read_text(encoding="utf-8-sig")
    except FileNotFoundError as exc:
        raise ConfigError(f"配置文件不存在：{path}") from exc
    except (OSError, UnicodeError) as exc:
        raise ConfigError(f"无法读取配置文件 {path}：{exc}") from exc
    try:
        return json.loads(
            text,
            object_pairs_hook=_strict_pairs,
            parse_float=Decimal,
            parse_constant=_reject_constant,
        )
    except ConfigError:
        raise
    except (json.JSONDecodeError, ValueError) as exc:
        raise ConfigError(f"配置不是合法 JSON（{path}）：{exc}") from exc


def resolve_config(input_dir: Path, cli_config: str | None) -> tuple[Settings, Path | None]:
    """Apply the CLI -> input directory -> built-in configuration precedence."""

    chosen: Path | None
    origin: str
    if cli_config is not None:
        chosen = Path(cli_config).expanduser()
        if not chosen.exists():
            raise ConfigError(f"配置文件不存在：{chosen}")
        if not chosen.is_file():
            raise ConfigError(f"配置路径不是普通文件：{chosen}")
        origin = f"配置文件 {chosen}"
    else:
        candidate = input_dir / "config.json"
        if candidate.exists():
            if not candidate.is_file():
                raise ConfigError(f"配置路径不是普通文件：{candidate}")
            chosen = candidate
            origin = f"配置文件 {candidate}"
        else:
            chosen = None
            origin = "内置默认配置"
    if chosen is None:
        return builtin_settings(), None
    return _parse_settings(_read_json(chosen), origin), chosen


def validate_settings_columns(settings: Settings, columns: list[str]) -> None:
    """Ensure every configured column exists in the canonical merged header."""

    referenced = set(settings.required_columns)
    referenced.update(settings.date_columns)
    referenced.update(settings.unique_key)
    referenced.update(settings.numeric_columns)
    referenced.update(settings.max_value)
    missing = sorted(referenced.difference(columns))
    if missing:
        raise ConfigError(
            "配置引用的列在输入表头中不存在：" + "、".join(missing)
        )
