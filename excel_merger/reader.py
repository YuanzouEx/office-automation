"""Directory discovery and value-level readers for xlsx, xls, and csv."""

from __future__ import annotations

import csv
import io
import os
import posixpath
import sys
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterable
from xml.etree import ElementTree

from openpyxl import load_workbook

from .errors import InputError
from .models import ExcelError, SourceRow, SourceTable
from .values import is_blank


RESERVED_COLUMNS = frozenset({"source_file", "import_time"})
SUPPORTED_SUFFIXES = frozenset({".xlsx", ".xls", ".csv"})
_EXCEL_ERROR_TEXT = {
    0x00: "#NULL!",
    0x07: "#DIV/0!",
    0x0F: "#VALUE!",
    0x17: "#REF!",
    0x1D: "#NAME?",
    0x24: "#NUM!",
    0x2A: "#N/A",
    0x2B: "#GETTING_DATA",
}


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _is_hidden(entry: os.DirEntry[str]) -> bool:
    name = entry.name
    if name.startswith(".") or name.startswith("~$"):
        return True
    try:
        attributes = getattr(entry.stat(follow_symlinks=False), "st_file_attributes", 0)
    except OSError:
        return False
    return bool(attributes & 0x2)  # FILE_ATTRIBUTE_HIDDEN on Windows


def discover_inputs(input_dir: Path) -> list[Path]:
    """Return supported direct-child files in deterministic filename order."""

    if not input_dir.exists():
        raise InputError(f"输入目录不存在：{input_dir}")
    if not input_dir.is_dir():
        raise InputError(f"--input 必须是目录：{input_dir}")
    candidates: list[Path] = []
    try:
        with os.scandir(input_dir) as iterator:
            for entry in iterator:
                if _is_hidden(entry) or not entry.is_file():
                    continue
                path = Path(entry.path)
                if path.suffix.lower() in SUPPORTED_SUFFIXES:
                    candidates.append(path)
    except OSError as exc:
        raise InputError(f"无法扫描输入目录 {input_dir}：{exc}") from exc
    candidates.sort(key=lambda p: (p.name.casefold(), p.name))
    if not candidates:
        raise InputError(f"输入目录没有可读的 .xlsx / .xls / .csv 文件：{input_dir}")
    return candidates


def _validate_headers(raw_headers: Iterable[Any], source_file: str) -> list[str]:
    headers: list[str] = []
    for index, value in enumerate(raw_headers, start=1):
        if not isinstance(value, str):
            raise InputError(
                f"{source_file} 的表头第 {index} 列不是文本：{value!r}"
            )
        if not value.strip():
            raise InputError(f"{source_file} 的表头第 {index} 列为空")
        if value in headers:
            raise InputError(f"{source_file} 含重复列名：{value!r}")
        if value in RESERVED_COLUMNS:
            raise InputError(f"{source_file} 使用了保留列名：{value}")
        headers.append(value)
    if not headers:
        raise InputError(f"{source_file} 没有表头")
    return headers


def _finish_table(
    source_file: str,
    source_index: int,
    path: Path,
    matrix: dict[tuple[int, int], Any],
) -> SourceTable:
    nonblank = [
        (row, col)
        for (row, col), value in matrix.items()
        if not is_blank(value)
    ]
    if not nonblank:
        raise InputError(f"{source_file} 没有表头")
    last_row = max(row for row, _ in nonblank)
    last_col = max(col for _, col in nonblank)
    raw_headers = [matrix.get((1, col)) for col in range(1, last_col + 1)]
    headers = _validate_headers(raw_headers, source_file)
    if last_row < 2:
        raise InputError(f"{source_file} 只有表头，没有数据行")

    rows: list[SourceRow] = []
    for row_number in range(2, last_row + 1):
        values = [matrix.get((row_number, col)) for col in range(1, last_col + 1)]
        if all(is_blank(value) for value in values):
            continue
        rows.append(
            SourceRow(
                source_file=source_file,
                source_index=source_index,
                row_number=row_number,
                values=dict(zip(headers, values)),
            )
        )
    if not rows:
        raise InputError(f"{source_file} 只有空行，没有数据行")
    return SourceTable(
        source_file=source_file,
        source_index=source_index,
        path=path,
        headers=headers,
        rows=rows,
    )


def _xlsx_formula_cache(path: Path, sheet_name: str) -> dict[str, bool]:
    """Map formula coordinates to whether their XML carries a real cached value.

    openpyxl writes ``<f>...</f><v></v>`` for uncalculated formulas. A real
    cached empty string is typed (normally ``t="str"``), while non-empty
    caches carry text in ``v``. Both cases are distinguished here.
    """

    try:
        with zipfile.ZipFile(path) as archive:
            workbook_root = ElementTree.fromstring(archive.read("xl/workbook.xml"))
            rels_root = ElementTree.fromstring(
                archive.read("xl/_rels/workbook.xml.rels")
            )
            relationship_targets: dict[str, str] = {}
            for rel in rels_root:
                if _local_name(rel.tag) == "Relationship":
                    relationship_targets[rel.attrib["Id"]] = rel.attrib["Target"]
            relationship_id = None
            for sheet in workbook_root.iter():
                if _local_name(sheet.tag) == "sheet" and sheet.attrib.get("name") == sheet_name:
                    for key, value in sheet.attrib.items():
                        if _local_name(key) == "id":
                            relationship_id = value
                            break
                    break
            if relationship_id is None:
                raise InputError(f"无法定位 {path.name} 的 Sheet：{sheet_name}")
            target = relationship_targets[relationship_id]
            if target.startswith("/"):
                member = target.lstrip("/")
            else:
                member = posixpath.normpath(posixpath.join("xl", target))
            sheet_root = ElementTree.fromstring(archive.read(member))
            result: dict[str, bool] = {}
            for cell in sheet_root.iter():
                if _local_name(cell.tag) != "c":
                    continue
                coordinate = cell.attrib.get("r")
                if not coordinate:
                    continue
                formula_node = None
                value_node = None
                for child in cell:
                    name = _local_name(child.tag)
                    if name == "f":
                        formula_node = child
                    elif name == "v":
                        value_node = child
                if formula_node is None:
                    continue
                cell_type = cell.attrib.get("t", "")
                cached = False
                if value_node is not None:
                    cached = bool(value_node.text) or cell_type in {
                        "str",
                        "s",
                        "inlineStr",
                        "b",
                        "e",
                    }
                result[coordinate] = cached
            return result
    except InputError:
        raise
    except (KeyError, OSError, zipfile.BadZipFile, ElementTree.ParseError) as exc:
        raise InputError(f"无法检查 {path.name} 的公式缓存：{exc}") from exc


def _convert_openpyxl_value(value: Any, cell: Any) -> Any:
    if isinstance(value, str) and getattr(cell, "data_type", None) == "e":
        return ExcelError(value)
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    return value


def _read_xlsx(path: Path, source_file: str, source_index: int) -> SourceTable:
    workbook_formula = None
    workbook_values = None
    try:
        workbook_formula = load_workbook(path, data_only=False, read_only=False)
        workbook_values = load_workbook(path, data_only=True, read_only=False)
        visible_nonempty: list[str] = []
        for sheet in workbook_formula.worksheets:
            if sheet.sheet_state != "visible":
                continue
            has_content = False
            for row in sheet.iter_rows():
                for cell in row:
                    value = cell.value
                    if not is_blank(value):
                        has_content = True
                        break
                if has_content:
                    break
            if has_content:
                visible_nonempty.append(sheet.title)
        if not visible_nonempty:
            raise InputError(f"{source_file} 没有非空的可见 Sheet")
        if len(visible_nonempty) > 1:
            names = "、".join(visible_nonempty)
            raise InputError(
                f"{source_file} 含多个非空可见 Sheet（{names}）；每个文件只能有一张上报表"
            )
        title = visible_nonempty[0]
        sheet = workbook_formula[title]
        cached_sheet = workbook_values[title]
        merged = list(sheet.merged_cells.ranges)
        if merged:
            ranges = "、".join(str(item) for item in merged[:8])
            suffix = " 等" if len(merged) > 8 else ""
            raise InputError(
                f"{source_file} 的 Sheet {title!r} 含合并单元格（{ranges}{suffix}），只支持规则数据表"
            )
        cache_map = _xlsx_formula_cache(path, title)
        matrix: dict[tuple[int, int], Any] = {}
        for row in sheet.iter_rows(
            min_row=1, max_row=sheet.max_row, min_col=1, max_col=sheet.max_column
        ):
            for cell in row:
                coordinate = cell.coordinate
                cached_cell = cached_sheet[coordinate]
                if cell.data_type == "f":
                    if not cache_map.get(coordinate, False):
                        raise InputError(
                            f"{source_file} 的 {title}!{coordinate} 含公式但没有缓存结果；"
                            "请在 Excel 中重算并保存后重试"
                        )
                    value = _convert_openpyxl_value(cached_cell.value, cached_cell)
                else:
                    value = _convert_openpyxl_value(cell.value, cell)
                matrix[(cell.row, cell.column)] = value
    except InputError:
        raise
    except Exception as exc:
        raise InputError(f"无法读取 {source_file}：{exc}") from exc
    finally:
        if workbook_formula is not None:
            workbook_formula.close()
        if workbook_values is not None:
            workbook_values.close()
    return _finish_table(source_file, source_index, path, matrix)


def _read_xls(path: Path, source_file: str, source_index: int) -> SourceTable:
    try:
        import xlrd
    except ImportError as exc:
        raise InputError("读取 .xls 需要安装 xlrd") from exc
    try:
        book = xlrd.open_workbook(filename=str(path), on_demand=False)
    except Exception as exc:
        raise InputError(f"无法读取 {source_file}：{exc}") from exc

    visible_nonempty: list[Any] = []
    for sheet in book.sheets():
        if sheet.visibility != 0:
            continue
        has_content = False
        for r in range(sheet.nrows):
            for c in range(sheet.ncols):
                if not is_blank(sheet.cell_value(r, c)):
                    has_content = True
                    break
            if has_content:
                break
        if has_content:
            visible_nonempty.append(sheet)
    if not visible_nonempty:
        raise InputError(f"{source_file} 没有非空的可见 Sheet")
    if len(visible_nonempty) > 1:
        names = "、".join(sheet.name for sheet in visible_nonempty)
        raise InputError(
            f"{source_file} 含多个非空可见 Sheet（{names}）；每个文件只能有一张上报表"
        )
    sheet = visible_nonempty[0]
    if sheet.merged_cells:
        raise InputError(
            f"{source_file} 的 Sheet {sheet.name!r} 含合并单元格，只支持规则数据表"
        )

    try:
        matrix: dict[tuple[int, int], Any] = {}
        for r in range(sheet.nrows):
            for c in range(sheet.ncols):
                cell = sheet.cell(r, c)
                value: Any
                if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    value = None
                elif cell.ctype == xlrd.XL_CELL_TEXT:
                    value = cell.value
                elif cell.ctype == xlrd.XL_CELL_NUMBER:
                    value = cell.value
                elif cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        value = xlrd.xldate_as_datetime(cell.value, book.datemode)
                    except Exception:
                        value = cell.value
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    value = bool(cell.value)
                elif cell.ctype == xlrd.XL_CELL_ERROR:
                    value = ExcelError(_EXCEL_ERROR_TEXT.get(cell.value, "#ERROR"))
                else:
                    value = cell.value
                matrix[(r + 1, c + 1)] = value
    except Exception as exc:
        raise InputError(f"无法解析 {source_file}：{exc}") from exc
    finally:
        try:
            book.release_resources()
        except Exception:
            pass
    return _finish_table(source_file, source_index, path, matrix)


def _decode_csv(data: bytes, source_file: str) -> str:
    try:
        return data.decode("utf-8-sig", errors="strict")
    except UnicodeDecodeError:
        try:
            return data.decode("gb18030", errors="strict")
        except UnicodeDecodeError as exc:
            raise InputError(
                f"{source_file} 无法按 UTF-8 或 GB18030 解码"
            ) from exc


def _read_csv(path: Path, source_file: str, source_index: int) -> SourceTable:
    try:
        text = _decode_csv(path.read_bytes(), source_file)
    except OSError as exc:
        raise InputError(f"无法读取 {source_file}：{exc}") from exc
    if "\x00" in text:
        raise InputError(f"{source_file} 含有 NUL 字符，不是有效 CSV")
    try:
        csv.field_size_limit(min(sys.maxsize, 2**31 - 1))
    except OverflowError:
        pass
    reader = csv.reader(
        io.StringIO(text, newline=""),
        delimiter=",",
        quotechar='"',
        doublequote=True,
        skipinitialspace=False,
        strict=True,
    )
    try:
        raw_records = list(reader)
    except csv.Error as exc:
        raise InputError(f"{source_file} 不是合法 CSV：{exc}") from exc
    if not raw_records:
        raise InputError(f"{source_file} 是空文件，没有表头")
    headers = _validate_headers(raw_records[0], source_file)
    width = len(headers)
    rows: list[SourceRow] = []
    for record_number, record in enumerate(raw_records[1:], start=2):
        if len(record) > width:
            extras = record[width:]
            if any(not is_blank(value) for value in extras):
                raise InputError(
                    f"{source_file} 第 {record_number} 条记录有 {len(record)} 列，超过表头的 {width} 列"
                )
            record = record[:width]
        padded: list[Any] = list(record) + [None] * (width - len(record))
        if all(is_blank(value) for value in padded):
            continue
        rows.append(
            SourceRow(
                source_file=source_file,
                source_index=source_index,
                row_number=record_number,
                values=dict(zip(headers, padded)),
            )
        )
    if not rows:
        raise InputError(f"{source_file} 只有表头或空行，没有数据行")
    return SourceTable(
        source_file=source_file,
        source_index=source_index,
        path=path,
        headers=headers,
        rows=rows,
    )


def read_tables(input_dir: Path) -> list[SourceTable]:
    """Read every supported top-level input into its own table."""

    paths = discover_inputs(input_dir)
    tables: list[SourceTable] = []
    for index, path in enumerate(paths):
        name = path.name
        suffix = path.suffix.lower()
        if suffix == ".xlsx":
            table = _read_xlsx(path, name, index)
        elif suffix == ".xls":
            table = _read_xls(path, name, index)
        else:
            table = _read_csv(path, name, index)
        tables.append(table)
    return tables
