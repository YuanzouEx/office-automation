from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

from conftest import ROOT, make_csv, make_xlsx
from excel_merger import cli
from excel_merger.errors import OutputError
from excel_merger.pipeline import execute


def _invoke(*args: str, env_extra: dict[str, str] | None = None):
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    if env_extra:
        env.update(env_extra)
    return subprocess.run(
        [sys.executable, str(ROOT / "merge.py"), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
        cwd=str(ROOT),
        timeout=60,
    )


def test_cli_success_exit0_even_with_data_anomalies(tmp_path):
    input_dir = tmp_path / "reports"
    input_dir.mkdir()
    make_xlsx(input_dir / "a.xlsx", [["甲", "2026-01-01", -1]])
    output = tmp_path / "result.xlsx"
    completed = _invoke("--input", str(input_dir), "--output", str(output))
    assert completed.returncode == 0, completed.stderr
    assert completed.stderr == ""
    assert "合并完成" in completed.stdout
    assert "1 个来源文件" in completed.stdout
    assert "总行数 1" in completed.stdout
    assert "异常行数 1" in completed.stdout
    assert "发现 1 条" in completed.stdout
    assert output.exists()
    workbook = load_workbook(output, read_only=True)
    assert workbook.sheetnames == ["合并总表", "异常报告", "统计摘要"]
    workbook.close()


def test_cli_r6_exit2_lists_all_mismatches_and_preserves_existing_output(tmp_path):
    input_dir = tmp_path / "reports"
    input_dir.mkdir()
    make_xlsx(input_dir / "a.xlsx", [["甲", "2026-01-01", 1]])
    make_xlsx(
        input_dir / "b.xlsx",
        [["乙", "2026-01-02", 2]],
        headers=["单位名称", "上报日期", "金额"],
    )
    make_csv(
        input_dir / "c.csv",
        [["丙", "2026-01-03", 3]],
        headers=["单位名称", "数值", "上报日期", "备注"],
    )
    output = tmp_path / "result.xlsx"
    output.write_bytes(b"OLD OUTPUT MUST SURVIVE")
    completed = _invoke("--input", str(input_dir), "--output", str(output))
    assert completed.returncode == 2
    assert completed.stdout == ""
    assert "R6" in completed.stderr and "Traceback" not in completed.stderr
    assert "b.xlsx" in completed.stderr and "缺少列：数值" in completed.stderr
    assert "多出列：金额" in completed.stderr
    assert "c.csv" in completed.stderr and "多出列：备注" in completed.stderr
    assert output.read_bytes() == b"OLD OUTPUT MUST SURVIVE"
    assert list(tmp_path.glob(".result.tmp-*")) == []


def test_cli_r6_without_existing_output_creates_nothing(tmp_path):
    input_dir = tmp_path / "reports"
    input_dir.mkdir()
    make_xlsx(input_dir / "a.xlsx", [["甲", "2026-01-01", 1]])
    make_csv(
        input_dir / "b.csv",
        [["乙", "2026-01-02", 2]],
        headers=["单位编号", "上报日期", "数值"],
    )
    output = tmp_path / "result.xlsx"
    completed = _invoke("--input", str(input_dir), "--output", str(output))
    assert completed.returncode == 2
    assert "R6" in completed.stderr
    assert not output.exists()
    assert list(tmp_path.glob(".result.tmp-*")) == []


@pytest.mark.parametrize(
    "extra_args, expected",
    [
        ((), "usage:"),
        (("--input", "does-not-exist", "--output", "result.xlsx"), "输入目录不存在"),
        (("--input", ".", "--output", "report.xls"), ".xlsx"),
    ],
)
def test_cli_usage_and_path_errors_return_2(tmp_path, extra_args, expected, capsys):
    code = cli.main(list(extra_args))
    captured = capsys.readouterr()
    assert code == 2
    assert expected in captured.err
    assert "Traceback" not in captured.err


def test_cli_missing_output_parent_returns_2(tmp_path, capsys):
    input_dir = tmp_path / "in"
    input_dir.mkdir()
    code = cli.main(
        ["--input", str(input_dir), "--output", str(tmp_path / "absent" / "x.xlsx")]
    )
    captured = capsys.readouterr()
    assert code == 2
    assert "输出目录不存在" in captured.err


def test_cli_bad_config_returns_2_without_output(tmp_path, capsys):
    input_dir = tmp_path / "reports"
    input_dir.mkdir()
    make_xlsx(input_dir / "a.xlsx", [["甲", "2026-01-01", 1]])
    (input_dir / "config.json").write_text('{"typo_key": []}', encoding="utf-8")
    output = tmp_path / "result.xlsx"
    code = cli.main(["--input", str(input_dir), "--output", str(output)])
    captured = capsys.readouterr()
    assert code == 2
    assert "未知配置键" in captured.err
    assert not output.exists()


def test_cli_unexpected_error_returns_1_and_no_traceback(tmp_path, capsys, monkeypatch):
    def explode(*args, **kwargs):
        raise RuntimeError("boom")

    monkeypatch.setattr(cli, "execute", explode)
    code = cli.main(["--input", "x", "--output", "y.xlsx"])
    captured = capsys.readouterr()
    assert code == 1
    assert "内部错误" in captured.err and "boom" in captured.err
    assert "Traceback" not in captured.err


def test_cli_help_and_version_exit0(capsys):
    assert cli.main(["--help"]) == 0
    help_text = capsys.readouterr().out
    assert "usage:" in help_text and "--config" in help_text
    assert cli.main(["--version"]) == 0
    assert capsys.readouterr().out.strip() == "office-automation 1.1.0"


def test_atomic_replace_failure_preserves_old_target_and_cleans_temp(tmp_path, monkeypatch):
    input_dir = tmp_path / "reports"
    input_dir.mkdir()
    make_xlsx(input_dir / "a.xlsx", [["甲", "2026-01-01", 1]])
    output = tmp_path / "result.xlsx"
    output.write_bytes(b"EXISTING CONTENT")
    calls = {"count": 0}

    def fail_replace(source, destination):
        calls["count"] += 1
        raise OSError("simulated replace failure")

    monkeypatch.setattr("excel_merger.writer.os.replace", fail_replace)
    with pytest.raises(OutputError, match="无法写入输出文件"):
        execute(input_dir, output)
    assert calls["count"] == 1
    assert output.read_bytes() == b"EXISTING CONTENT"
    assert list(tmp_path.glob(".result.tmp-*")) == []


def test_atomic_success_replaces_existing_target(tmp_path):
    input_dir = tmp_path / "reports"
    input_dir.mkdir()
    make_xlsx(input_dir / "a.xlsx", [["甲", "2026-01-01", 1]])
    output = tmp_path / "result.xlsx"
    output.write_bytes(b"OLD")
    result = execute(input_dir, output)
    assert result.total_rows == 1
    assert output.read_bytes().startswith(b"PK")
    assert list(tmp_path.glob(".result.tmp-*")) == []


def test_cli_accepts_input_directory_config_without_explicit_flag(tmp_path):
    input_dir = tmp_path / "reports"
    input_dir.mkdir()
    make_xlsx(input_dir / "a.xlsx", [["甲", "2026-01-01", -999999]])
    (input_dir / "config.json").write_text(
        '{"numeric_columns": [], "max_value": {}}', encoding="utf-8"
    )
    output = tmp_path / "result.xlsx"
    completed = _invoke("--input", str(input_dir), "--output", str(output))
    assert completed.returncode == 0, completed.stderr
    assert "异常行数 0" in completed.stdout
