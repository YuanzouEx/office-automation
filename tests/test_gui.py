from __future__ import annotations

import threading
import time
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace

import pytest

tk = pytest.importorskip("tkinter")

from conftest import ROOT
from excel_merger import gui
from excel_merger.errors import MergeBlockedError
from excel_merger.gui import MergeApp


def _all_text(widget):
    texts = []
    try:
        texts.append(str(widget.cget("text")))
    except Exception:
        pass
    for child in widget.winfo_children():
        texts.extend(_all_text(child))
    return texts


def _wait(root, app, timeout=10.0):
    deadline = time.monotonic() + timeout
    while app._busy and time.monotonic() < deadline:
        root.update()
        time.sleep(0.01)
    root.update()
    assert not app._busy, "background GUI work did not finish"


def _stub_result(total=3, valid=1, abnormal=2, findings=None, counts=None):
    if findings is None:
        findings = [object(), object()]
    if counts is None:
        counts = {"R1": 0, "R2": 1, "R3": 0, "R4": 1, "R5": 0}
    return SimpleNamespace(
        total_rows=total,
        valid_rows=valid,
        abnormal_rows=abnormal,
        findings=findings,
        rule_counts=counts,
        merged_row_count=total,
    )


@pytest.fixture(scope="module")
def tk_host():
    # Reuse one hidden interpreter: repeatedly creating/destroying Tk roots in
    # the same Windows process can make Tcl occasionally fail to load its
    # bundled library files.
    host = tk.Tk()
    host.withdraw()
    yield host
    try:
        host.destroy()
    except Exception:
        pass


@pytest.fixture
def app(tk_host):
    window = tk.Toplevel(tk_host)
    window.withdraw()
    instance = MergeApp(window, clock=lambda: datetime(2026, 12, 22, 8, 9, 10))
    yield window, instance
    try:
        if window.winfo_exists():
            window.destroy()
    except Exception:
        pass


def test_initial_window_is_idle_and_ready(app):
    root, instance = app
    assert root.title() == gui.WINDOW_TITLE
    assert instance.input_var.get() == ""
    assert instance.output_var.get() == ""
    assert instance.config_var.get() == ""
    assert instance._busy is False
    assert str(instance.input_entry.cget("state")) == "normal"
    assert str(instance.start_button.cget("state")) == "normal"
    assert "准备就绪" in instance.status_var.get()
    texts = _all_text(instance.result_area)
    assert "运行结果会显示在这里" in texts
    assert "选择输入文件夹和输出位置" in texts[1]


def test_choose_input_suggests_output_next_to_input_then_respects_manual_output(app, tmp_path, monkeypatch):
    root, instance = app
    reports = tmp_path / "行政部报表"
    reports.mkdir()
    monkeypatch.setattr(gui.filedialog, "askdirectory", lambda **kwargs: str(reports))
    instance._choose_input()
    assert Path(instance.input_var.get()) == reports
    expected = str(tmp_path / "行政部报表_合并结果_20261222_080910.xlsx")
    assert instance.output_var.get() == expected
    assert instance._auto_output_value == expected
    # A user-edited output is never overwritten when the input is changed.
    instance.output_var.set(str(tmp_path / "我的结果.xlsx"))
    other = tmp_path / "信息部报表"
    other.mkdir()
    monkeypatch.setattr(gui.filedialog, "askdirectory", lambda **kwargs: str(other))
    instance._choose_input()
    assert Path(instance.input_var.get()) == other
    assert instance.output_var.get() == str(tmp_path / "我的结果.xlsx")
    # Cancelling the dialog changes nothing.
    monkeypatch.setattr(gui.filedialog, "askdirectory", lambda **kwargs: "")
    instance._choose_input()
    assert Path(instance.input_var.get()) == other


def test_choose_output_and_config_dialogs(app, tmp_path, monkeypatch):
    root, instance = app
    target = tmp_path / "gui-result.xlsx"
    cfg = tmp_path / "config.json"
    cfg.write_text("{}", encoding="utf-8")
    monkeypatch.setattr(gui.filedialog, "asksaveasfilename", lambda **kwargs: str(target))
    monkeypatch.setattr(gui.filedialog, "askopenfilename", lambda **kwargs: str(cfg))
    instance._choose_output()
    assert instance.output_var.get() == str(target)
    assert instance._auto_output_value is None
    instance._choose_config()
    assert instance.config_var.get() == str(cfg)
    assert "自定义配置" in instance.status_var.get()
    instance._clear_config()
    assert instance.config_var.get() == ""
    assert "已清除" in instance.status_var.get()


def test_start_requires_input_and_output_without_launching_worker(app, monkeypatch):
    root, instance = app
    warnings = []
    monkeypatch.setattr(gui.messagebox, "showwarning", lambda *a, **k: warnings.append((a, k)))
    instance._start()
    assert warnings and "输入" in warnings[-1][0][0]
    assert instance._busy is False
    instance.input_var.set("some-input")
    instance._start()
    assert len(warnings) == 2
    assert "输出" in warnings[-1][0][0]
    assert instance._busy is False


def test_real_pipeline_runs_in_background_and_renders_result(app, tmp_path, monkeypatch):
    root, instance = app
    output = tmp_path / "可视化结果.xlsx"
    instance.input_var.set(str(ROOT / "examples" / "reports"))
    instance.output_var.set(str(output))
    started = time.monotonic()
    instance._start()
    assert instance._busy is True
    assert str(instance.input_entry.cget("state")) == "disabled"
    assert str(instance.start_button.cget("state")) == "disabled"
    _wait(root, instance)
    assert time.monotonic() - started < 10
    assert instance._busy is False
    assert output.exists()
    assert instance._last_result.total_rows == 33
    assert instance._last_result.abnormal_rows == 20
    assert len(instance._last_result.findings) == 21
    assert "合并完成" in instance.status_var.get()
    assert "总行数 33" in instance.status_var.get()
    texts = _all_text(instance.result_area)
    for value in ("合并完成", "33", "13", "20", "21", "打开结果 Excel", "打开输出文件夹"):
        assert value in texts
    assert any("合并总表保留 32 行" in text for text in texts)
    assert any("R1 1" in text and "R4 9" in text for text in texts)
    assert str(instance.input_entry.cget("state")) == "normal"
    assert str(instance.start_button.cget("state")) == "normal"


def test_blocked_error_is_inline_and_in_messagebox_and_keeps_old_output(app, tmp_path, monkeypatch):
    root, instance = app
    existing = tmp_path / "old.xlsx"
    existing.write_bytes(b"OLD")

    def blocked(*args):
        raise MergeBlockedError("R6 列名不一致，已停止合并。\n- b.xlsx：缺少列：数值")

    instance.runner = blocked
    errors = []
    monkeypatch.setattr(gui.messagebox, "showerror", lambda *a, **k: errors.append((a, k)))
    monkeypatch.setattr(gui.messagebox, "askyesno", lambda *a, **k: True)
    instance.input_var.set(str(tmp_path))
    instance.output_var.set(str(existing))
    instance._start()
    _wait(root, instance)
    assert existing.read_bytes() == b"OLD"
    assert instance._busy is False
    assert "合并已停止" in instance.status_var.get()
    assert len(errors) == 1
    assert "无法完成合并" == errors[0][0][0]
    texts = _all_text(instance.result_area)
    assert any("未能完成合并" in text for text in texts)
    assert any("R6 列名不一致" in text for text in texts)
    assert instance._last_output is None


def test_unexpected_error_is_contained(app, monkeypatch):
    root, instance = app

    def broken(*args):
        raise RuntimeError("boom")

    instance.runner = broken
    errors = []
    monkeypatch.setattr(gui.messagebox, "showerror", lambda *a, **k: errors.append((a, k)))
    instance.input_var.set("in")
    instance.output_var.set("out.xlsx")
    instance._start()
    _wait(root, instance)
    assert "未预期错误" in instance.status_var.get()
    assert len(errors) == 1 and "程序内部错误" == errors[0][0][0]
    assert any("RuntimeError: boom" in text for text in _all_text(instance.result_area))


def test_overwrite_prompt_yes_and_no(app, tmp_path, monkeypatch):
    root, instance = app
    output = tmp_path / "exists.xlsx"
    output.write_bytes(b"OLD")
    calls = []

    def runner(input_text, output_text, config_text):
        calls.append((input_text, output_text, config_text))
        return _stub_result()

    instance.runner = runner
    instance.input_var.set(str(tmp_path))
    instance.output_var.set(str(output))
    answers = iter([False, True])
    questions = []

    def ask(*args, **kwargs):
        questions.append(args[0])
        return next(answers)

    monkeypatch.setattr(gui.messagebox, "askyesno", ask)
    instance._start()
    assert not instance._busy and calls == []
    instance._start()
    _wait(root, instance)
    assert len(calls) == 1 and len(questions) == 2
    assert "覆盖已有文件" in questions[0]
    assert output.exists()  # stub runner doesn't write; the GUI's contract is delegated


def test_missing_suffix_is_appended_and_config_is_forwarded(app, tmp_path):
    root, instance = app
    calls = []

    def runner(input_text, output_text, config_text):
        calls.append((input_text, output_text, config_text))
        return _stub_result()

    instance.runner = runner
    instance.input_var.set("  in-dir  ")
    instance.output_var.set(str(tmp_path / "no-suffix"))
    instance.config_var.set(" custom.json ")
    instance._start()
    _wait(root, instance)
    assert calls == [("in-dir", str(tmp_path / "no-suffix.xlsx"), "custom.json")]
    assert instance.output_var.get() == str(tmp_path / "no-suffix.xlsx")


def test_open_result_and_folder_use_injected_opener(app, tmp_path, monkeypatch):
    root, instance = app
    output = tmp_path / "result.xlsx"
    output.write_bytes(b"placeholder")
    opened = []
    instance.runner = lambda *args: _stub_result()
    instance._open_path = lambda path: opened.append(Path(path))
    instance.input_var.set("in")
    instance.output_var.set(str(output))
    monkeypatch.setattr(gui.messagebox, "askyesno", lambda *a, **k: True)
    instance._start()
    _wait(root, instance)
    instance._open_result()
    instance._open_folder()
    assert opened == [output, tmp_path]
    # Missing result: warning instead of crashing.
    warnings = []
    monkeypatch.setattr(gui.messagebox, "showwarning", lambda *a, **k: warnings.append(a[0]))
    output.unlink()
    instance._open_result()
    assert warnings and "文件不存在" in warnings[-1]


def test_reset_returns_to_pristine_state(app, tmp_path, monkeypatch):
    root, instance = app
    output = tmp_path / "result.xlsx"
    instance.runner = lambda *args: _stub_result()
    instance.input_var.set("in")
    instance.output_var.set(str(output))
    instance.config_var.set("cfg.json")
    instance._start()
    _wait(root, instance)
    instance._reset()
    assert instance.input_var.get() == ""
    assert instance.output_var.get() == ""
    assert instance.config_var.get() == ""
    assert instance._last_result is None and instance._last_output is None
    assert instance._busy is False
    assert "准备就绪" in instance.status_var.get()
    assert "运行结果会显示在这里" in _all_text(instance.result_area)


def test_close_is_prevented_while_busy_then_allowed(app, monkeypatch):
    root, instance = app
    info = []
    monkeypatch.setattr(gui.messagebox, "showinfo", lambda *a, **k: info.append(a[0]))
    instance._busy = True
    instance._on_close()
    assert info and "进行" in info[0]
    assert root.winfo_exists()
    instance._busy = False
    instance._on_close()
    # root has now been destroyed; cleanup fixture tolerates it.


def test_responsive_during_blocking_worker(app, tmp_path):
    root, instance = app
    entered = threading.Event()
    release = threading.Event()

    def slow(input_text, output_text, config_text):
        entered.set()
        release.wait(5)
        return _stub_result()

    instance.runner = slow
    instance.input_var.set("in")
    instance.output_var.set(str(tmp_path / "out.xlsx"))
    instance._start()
    assert entered.wait(2)
    # Tk still processes UI events while the worker is blocked.
    marker = {"called": False}
    root.after(1, lambda: marker.__setitem__("called", True))
    for _ in range(20):
        root.update()
        if marker["called"]:
            break
        time.sleep(0.01)
    assert marker["called"]
    assert instance._busy
    release.set()
    _wait(root, instance)
    assert not instance._busy
