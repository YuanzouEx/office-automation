from __future__ import annotations

import csv
import re
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable

import pytest
from openpyxl import Workbook


ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

BASE_HEADERS = ["单位名称", "上报日期", "数值"]
FIXED_NOW = datetime(2026, 12, 22, 7, 8, 9, tzinfo=timezone.utc)


def make_xlsx(
    path: Path,
    rows: Iterable[Iterable[Any]],
    headers: Iterable[Any] = BASE_HEADERS,
    title: str = "上报表",
) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = title
    sheet.append(list(headers))
    for row in rows:
        sheet.append(list(row))
    workbook.save(path)
    return path


def make_csv(
    path: Path,
    rows: Iterable[Iterable[Any]],
    headers: Iterable[Any] = BASE_HEADERS,
    encoding: str = "utf-8-sig",
) -> Path:
    with path.open("w", encoding=encoding, newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(list(headers))
        for row in rows:
            writer.writerow(list(row))
    return path


def make_xls(
    path: Path,
    rows: Iterable[Iterable[Any]],
    headers: Iterable[Any] = BASE_HEADERS,
    title: str = "上报表",
) -> Path:
    import xlwt

    workbook = xlwt.Workbook(encoding="utf-8")
    sheet = workbook.add_sheet(title, cell_overwrite_ok=True)
    date_style = xlwt.easyxf(num_format_str="YYYY-MM-DD")
    for col, header in enumerate(headers):
        sheet.write(0, col, header)
    for row_index, row in enumerate(rows, start=1):
        for col, value in enumerate(row):
            if isinstance(value, datetime):
                sheet.write(row_index, col, value, date_style)
            elif value is not None and not isinstance(value, (str, bool, int, float)):
                sheet.write(row_index, col, str(value))
            else:
                sheet.write(row_index, col, value)
    workbook.save(str(path))
    return path


def inject_formula_cache(path: Path, coordinate: str, cached: Any) -> None:
    """Add a cached result to an openpyxl-written formula cell for tests."""

    with zipfile.ZipFile(path) as archive:
        contents = {name: archive.read(name) for name in archive.namelist()}
    xml_name = "xl/worksheets/sheet1.xml"
    xml = contents[xml_name].decode("utf-8")
    pattern = re.compile(
        rf'<c r="{re.escape(coordinate)}"([^>]*)>(.*?)</c>', re.DOTALL
    )
    match = pattern.search(xml)
    assert match, f"formula cell not found: {coordinate}"
    attributes = match.group(1)
    inner = match.group(2)
    assert "<f>" in inner or "<f " in inner
    inner = re.sub(r"<v>.*?</v>", "", inner, flags=re.DOTALL)
    if isinstance(cached, str):
        attributes = re.sub(r'\s+t="[^"]*"', "", attributes) + ' t="str"'
        cached_xml = f"<v>{cached}</v>"
    elif cached is None:
        attributes = re.sub(r'\s+t="[^"]*"', "", attributes) + ' t="str"'
        cached_xml = "<v></v>"
    elif isinstance(cached, bool):
        attributes = re.sub(r'\s+t="[^"]*"', "", attributes) + ' t="b"'
        cached_xml = f"<v>{1 if cached else 0}</v>"
    else:
        cached_xml = f"<v>{cached}</v>"
    replacement = f'<c r="{coordinate}"{attributes}>{inner}{cached_xml}</c>'
    xml = pattern.sub(lambda _: replacement, xml, count=1)
    contents[xml_name] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in contents.items():
            archive.writestr(name, data)


@pytest.fixture
def fixed_clock():
    return lambda: FIXED_NOW
