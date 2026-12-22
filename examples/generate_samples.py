"""Rebuild the synthetic tool-7 demo inputs.

All names, dates, and numbers are fictional.  ``xlwt`` is only needed to
regenerate the legacy .xls sample; it is a development dependency.
"""

from __future__ import annotations

import csv
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook


ROOT = Path(__file__).resolve().parent / "reports"
HEADERS = ["单位名称", "上报日期", "数值"]


def write_xlsx(path: Path, rows: list[list[object]]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "部门上报表"
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)
    workbook.save(path)


def write_csv(path: Path, rows: list[list[object]], encoding: str) -> None:
    with path.open("w", encoding=encoding, newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(HEADERS)
        writer.writerows(rows)


def write_xls(path: Path, rows: list[list[object]]) -> None:
    import xlwt

    workbook = xlwt.Workbook(encoding="utf-8")
    sheet = workbook.add_sheet("部门上报表")
    date_style = xlwt.easyxf(num_format_str="YYYY-MM-DD")
    for col, header in enumerate(HEADERS):
        sheet.write(0, col, header)
    for row_index, row in enumerate(rows, start=1):
        for col, value in enumerate(row):
            if isinstance(value, datetime):
                sheet.write(row_index, col, value, date_style)
            else:
                sheet.write(row_index, col, value)
    workbook.save(str(path))


def main() -> None:
    ROOT.mkdir(parents=True, exist_ok=True)

    write_xlsx(
        ROOT / "01_行政部.xlsx",
        [
            ["行政部", "2026-12-01", 120.5],
            ["行政部", "2026/12/02", 80],
            ["行政部", "2026.12.03", -5],
            ["行政部", "2026年12月04日", 35],
            ["行政部", "2026-12-05", 50],
            ["行政部", "12月6日", 20],
            ["行政部", "2026-12-07", "1,200"],
            ["行政部", "2026-12-08", 99999],
        ],
    )
    write_xlsx(
        ROOT / "02_信息部.xlsx",
        [
            ["信息部", "2026-12-01", "1200"],
            ["信息部", "2026-12-02", 100000],
            ["信息部", "2026-12-03", 55.25],
            ["信息部", "2026-12-04", 88],
            ["信息部", "2026-12-05", 90],
            ["信息部", "2026-12-06", "12345678901234567890"],
            ["行政部", "2026-12-01", 120.5],  # exact duplicate of 01_行政部.xlsx row 2
            ["信息部", "2026-12-07", "NaN"],
        ],
    )
    write_csv(
        ROOT / "03_运维部.csv",
        [
            ["运维部", "2026-12-01", "300"],
            ["运维部", "2026-12-02", ""],
            ["运维部", "2026-12-03", "待确认"],
            ["运维部", "2026-12-04", "-12"],
            ["运维部", "2026-12-05", "450"],
            ["   ", "2026-12-06", "20"],
            ["运维部", "2026-02-30", "70"],
        ],
        encoding="utf-8-sig",
    )
    write_xls(
        ROOT / "04_财务部.xls",
        [
            ["财务部", datetime(2026, 12, 1), 1000.50],
            ["财务部", "2026/12/02", "75"],
            ["财务部", "2026-12-03", 50000],
            ["财务部", "2026-12-04", -0.5],
            ["财务部", "2026-12-05", 66],
            ["财务部", "2026-12-06", 99999.01],
        ],
    )
    write_csv(
        ROOT / "05_行政部_补报.csv",
        [
            ["行政部", "2026-12-05", "55"],
            ["行政部", "20261207", "45"],
            ["行政部", "2026-13-01", "10"],
            ["财务部", "2026-12-03", "50000"],
        ],
        encoding="gb18030",
    )
    print(f"已重建合成样例：{ROOT}")


if __name__ == "__main__":
    main()
