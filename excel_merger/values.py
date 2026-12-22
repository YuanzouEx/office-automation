"""Cell-level parsing, display, and comparison rules."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation
from typing import Any

from .models import ExcelError


NUMERIC_PATTERN = re.compile(
    r"^[+-]?(?:(?:\d+(?:\.\d*)?)|(?:\.\d+))(?:[eE][+-]?\d+)?$",
    re.ASCII,
)
DATE_PATTERNS = (
    re.compile(r"^(?P<y>\d{4})-(?P<m>\d{1,2})-(?P<d>\d{1,2})$", re.ASCII),
    re.compile(r"^(?P<y>\d{4})/(?P<m>\d{1,2})/(?P<d>\d{1,2})$", re.ASCII),
    re.compile(r"^(?P<y>\d{4})\.(?P<m>\d{1,2})\.(?P<d>\d{1,2})$", re.ASCII),
    re.compile(r"^(?P<y>\d{4})年(?P<m>\d{1,2})月(?P<d>\d{1,2})日$", re.ASCII),
    re.compile(r"^(?P<y>\d{4})(?P<m>\d{2})(?P<d>\d{2})$", re.ASCII),
)


def is_blank(value: Any) -> bool:
    """True for R2-style blank values (including whitespace-only text)."""

    return value is None or (isinstance(value, str) and not value.strip())


def is_empty_representation(value: Any) -> bool:
    """Only None / the empty string are interchangeable for R1."""

    return value is None or (isinstance(value, str) and value == "")


def decimal_to_plain(value: Decimal) -> str:
    """Render a Decimal without exponent or insignificant trailing zeros."""

    if value.is_zero():
        return "0"
    rendered = format(value, "f")
    if "." in rendered:
        rendered = rendered.rstrip("0").rstrip(".")
    return rendered


def display_value(value: Any) -> str | None:
    """Readable canonical text used by report original_value and messages."""

    if value is None:
        return None
    if isinstance(value, ExcelError):
        return value.text
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if math.isnan(value):
            return "NaN"
        if math.isinf(value):
            return "Infinity" if value > 0 else "-Infinity"
        return decimal_to_plain(Decimal(str(value)))
    if isinstance(value, str):
        return value
    if isinstance(value, datetime):
        if value.tzinfo is not None:
            return value.isoformat(sep=" ")
        return value.isoformat(sep=" ")
    if isinstance(value, (date, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return str(value)
    return str(value)


def numeric_decimal(value: Any) -> Decimal | None:
    """Normalize a finite int/float to a comparable Decimal."""

    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    if isinstance(value, float) and not math.isfinite(value):
        return None
    return Decimal(value) if isinstance(value, int) else Decimal(str(value))


def exact_value_key(value: Any) -> tuple[Any, ...]:
    """R1 equality key: type-aware, no text trimming or date normalization."""

    if is_empty_representation(value):
        return ("blank",)
    if isinstance(value, ExcelError):
        return ("error", value.text)
    if isinstance(value, bool):
        return ("bool", value)
    if isinstance(value, (int, float)):
        if isinstance(value, float) and math.isnan(value):
            return ("nan",)
        number = numeric_decimal(value)
        if number is None:
            return ("infinity", str(value))
        return ("number", number)
    if isinstance(value, str):
        return ("text", value)
    if isinstance(value, datetime):
        return ("datetime", value)
    if isinstance(value, date):
        return ("datetime", datetime(value.year, value.month, value.day))
    if isinstance(value, time):
        return ("time", value)
    if isinstance(value, timedelta):
        return ("timedelta", value)
    return ("other", type(value).__name__, repr(value))


@dataclass(frozen=True)
class DateResult:
    valid: bool
    normalized: datetime | None = None
    reason: str = ""


def parse_date_cell(value: Any) -> DateResult:
    """Parse only true date cells and the frozen whitelist of strings."""

    if isinstance(value, ExcelError):
        return DateResult(False, reason="type")
    if isinstance(value, bool) or isinstance(value, (int, float)):
        return DateResult(False, reason="type")
    if isinstance(value, datetime):
        if (
            value.hour == 0
            and value.minute == 0
            and value.second == 0
            and value.microsecond == 0
        ):
            return DateResult(
                True,
                normalized=datetime(value.year, value.month, value.day),
            )
        return DateResult(False, reason="time_component")
    if isinstance(value, date):
        return DateResult(
            True, normalized=datetime(value.year, value.month, value.day)
        )
    if not isinstance(value, str):
        return DateResult(False, reason="type")

    text = value.strip()
    for pattern in DATE_PATTERNS:
        match = pattern.fullmatch(text)
        if match is None:
            continue
        year, month, day = int(match["y"]), int(match["m"]), int(match["d"])
        if year < 1900 or year > 9999:
            return DateResult(False, reason="unrecognized")
        try:
            normalized = datetime(year, month, day)
        except ValueError:
            return DateResult(False, reason="unrecognized")
        return DateResult(True, normalized=normalized)
    return DateResult(False, reason="unrecognized")


@dataclass(frozen=True)
class NumericResult:
    valid_number: bool
    normalized_ok: bool
    normalized: Any
    reasons: tuple[str, ...]


def _overflow_reason(bound: Decimal | None = None) -> str:
    if bound is not None:
        return f"超过上限 {decimal_to_plain(bound)}"
    return "超出 Excel 数值可保真表示范围"


def check_numeric(
    value: Any, max_value: Decimal | None
) -> NumericResult:
    """Classify and optionally normalize one nonblank numeric-column value."""

    reasons: list[str] = []
    if isinstance(value, ExcelError):
        return NumericResult(
            False, False, value, ("Excel 错误值不是有效数值",)
        )
    if isinstance(value, bool):
        return NumericResult(False, False, value, ("布尔值不是有效数值",))
    if isinstance(value, (datetime, date, time, timedelta)):
        return NumericResult(False, False, value, ("日期或时间不是有效数值",))

    if isinstance(value, (int, float)):
        number = numeric_decimal(value)
        if number is None:
            return NumericResult(False, False, value, ("不是有限数值",))
        if number < 0:
            reasons.append("负数")
        if max_value is not None and number > max_value:
            reasons.append(f"超过上限 {decimal_to_plain(max_value)}")
        return NumericResult(True, True, value, tuple(reasons))

    if not isinstance(value, str):
        return NumericResult(
            False, False, value, (f"类型 {type(value).__name__} 不是有效数值",)
        )

    text = value.strip()
    if not NUMERIC_PATTERN.fullmatch(text):
        return NumericResult(False, False, value, ("不是有效的有限十进制数",))
    try:
        number = Decimal(text)
    except InvalidOperation:
        return NumericResult(False, False, value, ("不是有效的有限十进制数",))
    if not number.is_finite():
        return NumericResult(False, False, value, ("不是有限数值",))

    if number < 0:
        reasons.append("负数")
    if max_value is not None and number > max_value:
        reasons.append(f"超过上限 {decimal_to_plain(max_value)}")

    try:
        as_float = float(number)
    except (OverflowError, ValueError):
        return NumericResult(
            True,
            False,
            value,
            tuple(reasons + ["超出 Excel 数值可保真表示范围"]),
        )
    precision_lost = False
    if not math.isfinite(as_float):
        precision_lost = True
        reasons.append(_overflow_reason())
    else:
        try:
            round_trip = Decimal(repr(as_float))
        except InvalidOperation:
            precision_lost = True
            reasons.append(_overflow_reason())
        else:
            if round_trip != number:
                precision_lost = True
                reasons.append(_overflow_reason())

    if precision_lost:
        return NumericResult(True, False, value, tuple(reasons))
    if number == number.to_integral_value() and abs(number) < Decimal("1e15"):
        normalized: int | float = int(number)
    else:
        normalized = as_float
    return NumericResult(True, True, normalized, tuple(reasons))


def normalized_text_key(value: str) -> str:
    return value.strip()
