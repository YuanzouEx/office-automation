from __future__ import annotations

from openpyxl import load_workbook

from conftest import FIXED_NOW, ROOT
from excel_merger.pipeline import execute


def test_curated_sample_matches_readme_statistics(tmp_path):
    output = tmp_path / "demo.xlsx"
    result = execute(
        ROOT / "examples" / "reports",
        output,
        clock=lambda: FIXED_NOW,
    )
    assert result.source_files == [
        "01_行政部.xlsx",
        "02_信息部.xlsx",
        "03_运维部.csv",
        "04_财务部.xls",
        "05_行政部_补报.csv",
    ]
    assert result.total_rows == 33
    assert result.valid_rows == 13
    assert result.abnormal_rows == 20
    assert result.merged_row_count == 32
    assert len(result.findings) == 21
    assert result.rule_counts == {"R1": 1, "R2": 2, "R3": 3, "R4": 9, "R5": 6}
    assert [stats.abnormal_rows for stats in result.source_stats] == [4, 4, 5, 3, 4]
    workbook = load_workbook(output, read_only=True)
    assert workbook["合并总表"].max_row == 33  # header + 32 survivors
    assert workbook["异常报告"].max_row == 22  # header + 21 findings
    workbook.close()
