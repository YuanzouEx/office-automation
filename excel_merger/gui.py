"""A friendly Tkinter desktop front end for tool 7.

The GUI is intentionally only a thin shell around :func:`pipeline.execute`:
all rule decisions remain in the tested CLI pipeline.  Background work posts
plain result tuples through a queue; Tk widgets are touched only on the main
thread.
"""

from __future__ import annotations

import ctypes
import json
import os
import queue
import sys
import threading
import time
import webbrowser
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from .errors import MergeBlockedError
from .pipeline import execute


APP_TITLE = "工具7 · Excel 多表合并与异常检测"
WINDOW_TITLE = "工具7 - Excel 多表合并与异常检测"

FONT = "Microsoft YaHei UI"
BG = "#F2F6FA"
CARD = "#FFFFFF"
TEXT = "#182B49"
MUTED = "#5F7088"
BORDER = "#D6E0EC"
ACCENT = "#1F5FAF"
ACCENT_HOVER = "#174B8C"
ACCENT_SOFT = "#E7F0FB"
SUCCESS = "#137547"
SUCCESS_BG = "#EAF7F0"
ERROR = "#B42318"
ERROR_BG = "#FDEEEE"
WARNING = "#B54708"


def _enable_windows_dpi_awareness() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _asset_path(name: str) -> Path:
    """Find bundled assets both from source and from a PyInstaller one-file."""

    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1]))
    return base / "assets" / name


def _apply_icon(root: tk.Tk) -> None:
    try:
        icon = _asset_path("tool7.ico")
        if icon.exists():
            root.iconbitmap(default=str(icon))
    except Exception:
        # An icon is cosmetic; never prevent the tool from opening.
        pass
    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "YuanzouEx.OfficeAutomation.Tool7"
            )
        except Exception:
            pass


def _open_with_shell(path: Path) -> None:
    if hasattr(os, "startfile"):
        os.startfile(str(path))  # type: ignore[attr-defined]
    else:
        webbrowser.open(path.resolve().as_uri())


def _clean_path(value: str) -> str:
    cleaned = value.strip()
    if len(cleaned) >= 2 and cleaned[0] == cleaned[-1] and cleaned[0] in {'"', "'"}:
        cleaned = cleaned[1:-1].strip()
    return cleaned


class MergeApp:
    """Window controller; also directly constructible in GUI tests."""

    def __init__(
        self,
        root: tk.Tk,
        *,
        runner: Callable[..., Any] = execute,
        opener: Callable[[Path], Any] | None = None,
        clock: Callable[[], datetime] = datetime.now,
    ) -> None:
        self.root = root
        self.runner = runner
        self._open_path = opener or _open_with_shell
        self._clock = clock
        self._queue: queue.Queue[tuple[Any, ...]] = queue.Queue()
        self._busy = False
        self._last_result: Any = None
        self._last_output: Path | None = None
        self._auto_output_value: str | None = None

        self.input_var = tk.StringVar(master=root)
        self.output_var = tk.StringVar(master=root)
        self.config_var = tk.StringVar(master=root)
        self.status_var = tk.StringVar(master=root, value="准备就绪，请选择上报表文件夹。")

        self._configure_window()
        self._build_ui()
        self._set_busy(False)
        self._show_placeholder(
            "运行结果会显示在这里",
            "选择输入文件夹和输出位置，然后点击“开始合并”。",
            TEXT,
        )
        root.protocol("WM_DELETE_WINDOW", self._on_close)
        root.after(80, self._poll_queue)

    # ------------------------------------------------------------------ style
    def _configure_window(self) -> None:
        self.root.title(WINDOW_TITLE)
        self.root.configure(bg=BG)
        self.root.geometry("960x820")
        self.root.minsize(880, 760)
        self.root.option_add("*Font", (FONT, 10))
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(
            "Tool7.Horizontal.TProgressbar",
            troughcolor="#DDE7F2",
            background=ACCENT,
            bordercolor=BG,
            lightcolor=ACCENT,
            darkcolor=ACCENT,
            thickness=7,
        )
        self.root.update_idletasks()
        width, height = 960, 820
        x = max(0, (self.root.winfo_screenwidth() - width) // 2)
        y = max(0, (self.root.winfo_screenheight() - height) // 2 - 20)
        self.root.geometry(f"{width}x{height}+{x}+{y}")

    def _make_button(
        self,
        parent: tk.Misc,
        text: str,
        command: Callable[[], Any],
        *,
        primary: bool = False,
        soft: bool = True,
        small: bool = False,
    ) -> tk.Button:
        if primary:
            bg, fg, hover = ACCENT, "#FFFFFF", ACCENT_HOVER
            font = (FONT, 12, "bold")
            padx, pady = 30, 11
        else:
            bg = ACCENT_SOFT if soft else "#EEF2F7"
            fg = ACCENT if soft else TEXT
            hover = "#D5E4F7" if soft else "#E2E8F0"
            font = (FONT, 9 if small else 10)
            padx, pady = (12, 6) if small else (15, 7)
        return tk.Button(
            parent,
            text=text,
            command=command,
            bg=bg,
            fg=fg,
            activebackground=hover,
            activeforeground=fg,
            disabledforeground="#9AA7B8",
            relief="flat",
            bd=0,
            highlightthickness=0,
            cursor="hand2",
            font=font,
            padx=padx,
            pady=pady,
        )

    def _make_entry(
        self, parent: tk.Misc, variable: tk.StringVar, *, state: str = "normal"
    ) -> tk.Entry:
        entry = tk.Entry(
            parent,
            textvariable=variable,
            state=state,
            bg="#F9FBFD",
            fg=TEXT,
            disabledbackground="#EFF3F8",
            disabledforeground=MUTED,
            insertbackground=ACCENT,
            relief="flat",
            highlightthickness=1,
            highlightbackground=BORDER,
            highlightcolor=ACCENT,
            font=(FONT, 10),
        )
        return entry

    # ------------------------------------------------------------------ layout
    def _build_ui(self) -> None:
        header = tk.Frame(self.root, bg="#123B5D", height=94)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(
            header,
            text="工具7 · Excel 多表合并与异常检测",
            bg="#123B5D",
            fg="#FFFFFF",
            font=(FONT, 21, "bold"),
            anchor="w",
        ).pack(fill="x", padx=30, pady=(17, 1))
        tk.Label(
            header,
            text="多部门上报表自动合并、异常标注与统计摘要",
            bg="#123B5D",
            fg="#CFE3F6",
            font=(FONT, 10),
            anchor="w",
        ).pack(fill="x", padx=31)

        self.main = tk.Frame(self.root, bg=BG)
        self.main.pack(fill="both", expand=True, padx=24, pady=(12, 8))

        self.input_entry, self.input_button = self._path_card(
            step="1",
            title="选择上报表文件夹",
            hint="只读取该文件夹顶层的 .xlsx / .xls / .csv 文件，不递归子文件夹。",
            variable=self.input_var,
            button_text="选择文件夹…",
            command=self._choose_input,
        )
        self.output_entry, self.output_button = self._path_card(
            step="2",
            title="保存合并结果",
            hint="结果为一个 .xlsx 工作簿；请保存在输入文件夹之外的已有目录。",
            variable=self.output_var,
            button_text="选择保存位置…",
            command=self._choose_output,
        )
        self.config_entry, self.config_button, self.config_clear = self._config_card()

        action_row = tk.Frame(self.main, bg=BG)
        action_row.pack(fill="x", pady=(8, 0))
        self.start_button = self._make_button(
            action_row, "开始合并", self._start, primary=True
        )
        self.start_button.pack(side="left")
        self.reset_button = self._make_button(
            action_row, "重置", self._reset, soft=False
        )
        self.reset_button.pack(side="left", padx=(12, 0))
        tk.Label(
            action_row,
            text="本地运行 · 文件不会上传",
            bg=BG,
            fg=MUTED,
            font=(FONT, 9),
        ).pack(side="right", padx=(0, 4))

        status_row = tk.Frame(self.main, bg=BG)
        status_row.pack(fill="x", pady=(11, 2))
        self.status_label = tk.Label(
            status_row,
            textvariable=self.status_var,
            bg=BG,
            fg=TEXT,
            font=(FONT, 10, "bold"),
            anchor="w",
            justify="left",
        )
        self.status_label.pack(fill="x")
        self.progress = ttk.Progressbar(
            status_row,
            mode="indeterminate",
            style="Tool7.Horizontal.TProgressbar",
        )

        self.result_card = tk.Frame(
            self.main,
            bg=CARD,
            highlightthickness=1,
            highlightbackground=BORDER,
        )
        self.result_card.pack(fill="both", expand=True, pady=(7, 0))
        self.result_area = tk.Frame(self.result_card, bg=CARD)
        self.result_area.pack(fill="both", expand=True, padx=17, pady=11)
        self._controls: list[tk.Widget] = [
            self.input_entry,
            self.input_button,
            self.output_entry,
            self.output_button,
            self.config_entry,
            self.config_button,
            self.config_clear,
            self.start_button,
            self.reset_button,
        ]
        self.root.bind("<Control-Return>", lambda _event: self._start())

    def _path_card(
        self,
        *,
        step: str,
        title: str,
        hint: str,
        variable: tk.StringVar,
        button_text: str,
        command: Callable[[], Any],
    ) -> tuple[tk.Entry, tk.Button]:
        card = tk.Frame(
            self.main,
            bg=CARD,
            highlightthickness=1,
            highlightbackground=BORDER,
        )
        card.pack(fill="x", pady=(0, 8))
        tk.Label(
            card,
            text=f"{step}  {title}",
            bg=CARD,
            fg=TEXT,
            font=(FONT, 11, "bold"),
            anchor="w",
        ).pack(fill="x", padx=16, pady=(9, 5))
        row = tk.Frame(card, bg=CARD)
        row.pack(fill="x", padx=16)
        entry = self._make_entry(row, variable)
        entry.pack(side="left", fill="x", expand=True, ipady=6)
        button = self._make_button(row, button_text, command)
        button.pack(side="left", padx=(9, 0))
        tk.Label(
            card,
            text=hint,
            bg=CARD,
            fg=MUTED,
            font=(FONT, 8),
            anchor="w",
            justify="left",
        ).pack(fill="x", padx=16, pady=(4, 8))
        return entry, button

    def _config_card(self) -> tuple[tk.Entry, tk.Button, tk.Button]:
        card = tk.Frame(
            self.main,
            bg=CARD,
            highlightthickness=1,
            highlightbackground=BORDER,
        )
        card.pack(fill="x")
        tk.Label(
            card,
            text="3  可选：检查规则配置",
            bg=CARD,
            fg=TEXT,
            font=(FONT, 11, "bold"),
            anchor="w",
        ).pack(fill="x", padx=16, pady=(9, 5))
        row = tk.Frame(card, bg=CARD)
        row.pack(fill="x", padx=16)
        entry = self._make_entry(row, self.config_var)
        entry.pack(side="left", fill="x", expand=True, ipady=6)
        choose = self._make_button(row, "选择配置…", self._choose_config, small=True)
        choose.pack(side="left", padx=(9, 0))
        clear = self._make_button(row, "清除", self._clear_config, soft=False, small=True)
        clear.pack(side="left", padx=(6, 0))
        tk.Label(
            card,
            text=(
                "不选择时自动使用输入目录里的 config.json；都没有则用内置规则"
                "（单位名称 / 上报日期 / 数值，上限 99999）。"
            ),
            bg=CARD,
            fg=MUTED,
            font=(FONT, 8),
            anchor="w",
            justify="left",
        ).pack(fill="x", padx=16, pady=(4, 8))
        return entry, choose, clear

    # ---------------------------------------------------------------- dialogs
    def _choose_input(self) -> None:
        if self._busy:
            return
        current = _clean_path(self.input_var.get())
        initial = current if current and Path(current).is_dir() else str(Path.home())
        selected = filedialog.askdirectory(
            parent=self.root,
            title="选择上报表所在文件夹",
            initialdir=initial,
            mustexist=True,
        )
        if not selected:
            return
        source = Path(selected)
        self.input_var.set(str(source))
        current_output = self.output_var.get().strip()
        if not current_output or current_output == self._auto_output_value:
            stamp = self._clock().strftime("%Y%m%d_%H%M%S")
            suggested = source.parent / f"{source.name}_合并结果_{stamp}.xlsx"
            self.output_var.set(str(suggested))
            self._auto_output_value = str(suggested)
        self._set_status("已选择输入文件夹，确认输出位置后即可开始。", TEXT)

    def _choose_output(self) -> None:
        if self._busy:
            return
        current_output = _clean_path(self.output_var.get())
        current_input = _clean_path(self.input_var.get())
        if current_output:
            initial_dir = str(Path(current_output).parent)
            initial_file = Path(current_output).name
        elif current_input:
            initial_dir = str(Path(current_input).parent)
            initial_file = f"{Path(current_input).name}_合并结果.xlsx"
        else:
            initial_dir = str(Path.home())
            initial_file = "合并结果.xlsx"
        selected = filedialog.asksaveasfilename(
            parent=self.root,
            title="选择合并结果保存位置",
            initialdir=initial_dir,
            initialfile=initial_file,
            defaultextension=".xlsx",
            filetypes=[("Excel 工作簿", "*.xlsx")],
            confirmoverwrite=False,
        )
        if selected:
            self.output_var.set(selected)
            self._auto_output_value = None
            self._set_status("已选择输出位置。", TEXT)

    def _choose_config(self) -> None:
        if self._busy:
            return
        current_input = _clean_path(self.input_var.get())
        initial = current_input if current_input and Path(current_input).is_dir() else str(Path.home())
        selected = filedialog.askopenfilename(
            parent=self.root,
            title="选择 JSON 配置文件",
            initialdir=initial,
            filetypes=[("JSON 配置", "*.json"), ("所有文件", "*.*")],
        )
        if selected:
            self.config_var.set(selected)
            self._set_status("已选择自定义配置；将在开始合并时校验。", TEXT)

    def _clear_config(self) -> None:
        if self._busy:
            return
        self.config_var.set("")
        self._set_status("已清除自定义配置。", TEXT)

    # ------------------------------------------------------------------ state
    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        state = "disabled" if busy else "normal"
        for widget in self._controls:
            try:
                widget.configure(state=state)
            except tk.TclError:
                pass
        if busy:
            try:
                self.progress.pack(fill="x", pady=(7, 0))
                self.progress.start(12)
            except tk.TclError:
                pass
            self.root.configure(cursor="watch")
        else:
            try:
                self.progress.stop()
                self.progress.pack_forget()
            except tk.TclError:
                pass
            self.root.configure(cursor="")

    def _set_status(self, text: str, color: str) -> None:
        self.status_var.set(text)
        self.status_label.configure(fg=color)

    def _clear_result(self) -> None:
        for child in self.result_area.winfo_children():
            child.destroy()

    def _show_placeholder(self, title: str, detail: str, color: str) -> None:
        self._clear_result()
        tk.Label(
            self.result_area,
            text=title,
            bg=CARD,
            fg=color,
            font=(FONT, 13, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(12, 3))
        tk.Label(
            self.result_area,
            text=detail,
            bg=CARD,
            fg=MUTED,
            font=(FONT, 10),
            anchor="w",
            justify="left",
            wraplength=840,
        ).pack(fill="x", pady=(0, 12))

    def _render_error(self, title: str, detail: str) -> None:
        self._clear_result()
        tk.Label(
            self.result_area,
            text=title,
            bg=CARD,
            fg=ERROR,
            font=(FONT, 14, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(2, 5))
        tk.Label(
            self.result_area,
            text=detail,
            bg=CARD,
            fg=TEXT,
            font=(FONT, 10),
            anchor="w",
            justify="left",
            wraplength=850,
        ).pack(fill="x", pady=(0, 4))

    def _render_success(self, result: Any) -> None:
        self._clear_result()
        tk.Label(
            self.result_area,
            text="合并完成",
            bg=CARD,
            fg=SUCCESS,
            font=(FONT, 15, "bold"),
            anchor="w",
        ).pack(fill="x")
        tk.Label(
            self.result_area,
            text="已生成三个 Sheet：合并总表 / 异常报告 / 统计摘要",
            bg=CARD,
            fg=MUTED,
            font=(FONT, 9),
            anchor="w",
        ).pack(fill="x", pady=(1, 8))

        metrics = (
            ("总行数", result.total_rows, TEXT),
            ("有效行数", result.valid_rows, SUCCESS),
            ("异常行数", result.abnormal_rows, WARNING),
            ("发现条数", len(result.findings), ACCENT),
        )
        tiles = tk.Frame(self.result_area, bg=CARD)
        tiles.pack(fill="x")
        for index, (label, value, color) in enumerate(metrics):
            tiles.grid_columnconfigure(index, weight=1, uniform="metric")
            tile = tk.Frame(tiles, bg="#F7F9FC", highlightthickness=1, highlightbackground="#E5ECF4")
            tile.grid(row=0, column=index, sticky="nsew", padx=(0 if index == 0 else 8, 0))
            tk.Label(
                tile,
                text=str(value),
                bg="#F7F9FC",
                fg=color,
                font=(FONT, 20, "bold"),
            ).pack(pady=(5, 0))
            tk.Label(
                tile,
                text=label,
                bg="#F7F9FC",
                fg=MUTED,
                font=(FONT, 9),
            ).pack(pady=(0, 5))

        counts = "   ".join(
            f"{rule_id} {result.rule_counts.get(rule_id, 0)}"
            for rule_id in ("R1", "R2", "R3", "R4", "R5")
        )
        tk.Label(
            self.result_area,
            text=f"合并总表保留 {result.merged_row_count} 行    ·    {counts}",
            bg=CARD,
            fg=TEXT,
            font=(FONT, 9),
            anchor="w",
        ).pack(fill="x", pady=(9, 7))
        buttons = tk.Frame(self.result_area, bg=CARD)
        buttons.pack(fill="x")
        open_result = self._make_button(buttons, "打开结果 Excel", self._open_result, small=True)
        open_result.pack(side="left")
        open_folder = self._make_button(
            buttons, "打开输出文件夹", self._open_folder, soft=False, small=True
        )
        open_folder.pack(side="left", padx=(8, 0))
        tk.Label(
            buttons,
            text="红色行 = ERROR    橙色行 = WARNING",
            bg=CARD,
            fg=MUTED,
            font=(FONT, 8),
        ).pack(side="right")

    # ------------------------------------------------------------------ actions
    def _start(self) -> None:
        if self._busy:
            return
        input_text = _clean_path(self.input_var.get())
        output_text = _clean_path(self.output_var.get())
        config_text = _clean_path(self.config_var.get())
        if not input_text:
            messagebox.showwarning("请选择输入", "请先选择存放上报表的文件夹。", parent=self.root)
            return
        if not output_text:
            messagebox.showwarning("请选择输出", "请先选择合并结果的保存位置。", parent=self.root)
            return
        self.input_var.set(input_text)
        self.output_var.set(output_text)
        output_path = Path(output_text)
        if not output_path.suffix:
            output_path = output_path.with_suffix(".xlsx")
            output_text = str(output_path)
            self.output_var.set(output_text)
        if output_path.exists() and output_path.is_file():
            overwrite = messagebox.askyesno(
                "覆盖已有文件？",
                f"{output_path}\n\n该文件已存在。继续将在合并成功后用新结果原子替换它；失败则保持原文件不变。是否覆盖？",
                parent=self.root,
            )
            if not overwrite:
                return

        self._last_result = None
        self._last_output = None
        self._set_busy(True)
        self._set_status("正在合并并检查数据，请稍候…", ACCENT)
        self._show_placeholder(
            "正在处理，请稍候…",
            "大文件或许多文件可能需要一些时间。处理完成前请不要关闭窗口。",
            ACCENT,
        )
        config_value: str | None = config_text or None
        worker = threading.Thread(
            target=self._run_worker,
            args=(input_text, output_text, config_value),
            name="tool7-gui-merge",
            daemon=True,
        )
        worker.start()
        self._worker = worker

    def _run_worker(self, input_text: str, output_text: str, config_text: str | None) -> None:
        """Runs off the UI thread and must never touch a Tk widget."""

        try:
            result = self.runner(input_text, output_text, config_text)
        except MergeBlockedError as exc:
            self._queue.put(("blocked", str(exc)))
        except Exception as exc:  # Defensive: keep the window responsive.
            self._queue.put(("unexpected", f"{type(exc).__name__}: {exc}"))
        else:
            self._queue.put(("success", result, Path(output_text)))

    def _poll_queue(self) -> None:
        try:
            while True:
                message = self._queue.get_nowait()
                kind = message[0]
                if kind == "success":
                    self._on_success(message[1], message[2])
                elif kind == "blocked":
                    self._on_blocked(message[1])
                elif kind == "unexpected":
                    self._on_unexpected(message[1])
        except queue.Empty:
            pass
        try:
            self.root.after(80, self._poll_queue)
        except tk.TclError:
            pass

    def _on_success(self, result: Any, output_path: Path) -> None:
        self._last_result = result
        self._last_output = output_path
        self._set_busy(False)
        self._set_status(
            f"合并完成：总行数 {result.total_rows}，异常行数 {result.abnormal_rows}，"
            f"发现 {len(result.findings)} 条。",
            SUCCESS,
        )
        self._render_success(result)

    def _on_blocked(self, detail: str) -> None:
        self._set_busy(False)
        self._set_status("合并已停止：未生成新输出，也未覆盖已有结果。", ERROR)
        self._render_error("未能完成合并", detail)
        messagebox.showerror("无法完成合并", detail, parent=self.root)

    def _on_unexpected(self, detail: str) -> None:
        self._set_busy(False)
        self._set_status("发生未预期错误：未生成新输出，也未覆盖已有结果。", ERROR)
        self._render_error("发生未预期错误", detail)
        messagebox.showerror("程序内部错误", detail, parent=self.root)

    def _reset(self) -> None:
        if self._busy:
            return
        self.input_var.set("")
        self.output_var.set("")
        self.config_var.set("")
        self._auto_output_value = None
        self._last_result = None
        self._last_output = None
        self._set_status("准备就绪，请选择上报表文件夹。", TEXT)
        self._show_placeholder(
            "运行结果会显示在这里",
            "选择输入文件夹和输出位置，然后点击“开始合并”。",
            TEXT,
        )
        self.input_entry.focus_set()

    def _open_result(self) -> None:
        if self._last_output is None or not self._last_output.exists():
            messagebox.showwarning("文件不存在", "结果文件已不存在，可能被移动或删除。", parent=self.root)
            return
        try:
            self._open_path(self._last_output)
        except Exception as exc:
            messagebox.showerror("无法打开结果", str(exc), parent=self.root)

    def _open_folder(self) -> None:
        if self._last_output is None or not self._last_output.parent.exists():
            messagebox.showwarning("文件夹不存在", "输出文件夹已不存在。", parent=self.root)
            return
        try:
            self._open_path(self._last_output.parent)
        except Exception as exc:
            messagebox.showerror("无法打开文件夹", str(exc), parent=self.root)

    def _on_close(self) -> None:
        if self._busy:
            messagebox.showinfo(
                "合并仍在进行",
                "请等待本次合并完成后再关闭窗口，避免中断文件写入。",
                parent=self.root,
            )
            return
        self.root.destroy()


def main() -> int:
    _enable_windows_dpi_awareness()
    if len(sys.argv) == 5 and sys.argv[1] == "--smoke-test":
        return run_smoke_test(Path(sys.argv[2]), Path(sys.argv[3]), Path(sys.argv[4]))
    root = tk.Tk()
    _apply_icon(root)
    MergeApp(root)
    root.mainloop()
    return 0


def run_smoke_test(input_dir: Path, output_path: Path, report_path: Path) -> int:
    """Hidden, scripted GUI run used to verify the frozen one-file build."""

    # No modal dialogs in automated smoke mode.
    messagebox.showerror = lambda *args, **kwargs: None  # type: ignore[assignment]
    messagebox.showwarning = lambda *args, **kwargs: None  # type: ignore[assignment]
    messagebox.showinfo = lambda *args, **kwargs: None  # type: ignore[assignment]
    messagebox.askyesno = lambda *args, **kwargs: True  # type: ignore[assignment]
    root = tk.Tk()
    _apply_icon(root)
    root.withdraw()
    app = MergeApp(root, runner=execute)
    app.input_var.set(str(input_dir))
    app.output_var.set(str(output_path))
    app._start()
    deadline = time.monotonic() + 120
    while app._busy and time.monotonic() < deadline:
        root.update()
        time.sleep(0.02)
    root.update()
    result = app._last_result
    report = {
        "ok": bool(result is not None and output_path.exists() and not app._busy),
        "title": str(root.title()),
        "tk_version": str(root.tk.call("info", "patchlevel")),
        "frozen": bool(getattr(sys, "frozen", False)),
        "busy": bool(app._busy),
        "status": app.status_var.get(),
        "output": str(output_path),
        "total_rows": getattr(result, "total_rows", None),
        "valid_rows": getattr(result, "valid_rows", None),
        "abnormal_rows": getattr(result, "abnormal_rows", None),
        "findings": len(result.findings) if result is not None else None,
        "rule_counts": getattr(result, "rule_counts", None),
    }
    report_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    root.destroy()
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
