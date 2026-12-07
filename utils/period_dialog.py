#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
程序运行前的参数输入弹窗：会计期间（默认当月）与运行模式（默认完整运行）。
留空或 60 秒无操作按默认参数运行。
"""
import re
from datetime import date

from log.loggingConfig import logger


DEFAULT_TIMEOUT_SECONDS = 60

MODE_FULL = "完整运行"
MODE_OUTPUT_ONLY = "只生成运行表"
MODE_JOURNAL_ONLY = "只分录录入"
RUN_MODES = (MODE_FULL, MODE_OUTPUT_ONLY, MODE_JOURNAL_ONLY)
DEFAULT_MODE = MODE_FULL


def default_period():
    """默认会计期间：当月。"""
    return f"{date.today():%Y-%m}"


def _valid_period(text):
    match = re.fullmatch(r"(\d{4})[-/年]?(\d{1,2})月?", text)
    if not match:
        return False
    return 1 <= int(match.group(2)) <= 12


def ask_run_options(timeout=DEFAULT_TIMEOUT_SECONDS):
    """弹出会计期间与运行模式，返回 (会计期间, 运行模式)；无法弹窗时返回默认值。"""
    period = default_period()
    try:
        return _show_dialog(timeout, period)
    except Exception as exc:
        logger.warning(f"无法显示运行参数弹窗，按默认参数运行：{exc}")
        return period, DEFAULT_MODE


def _show_dialog(timeout, period_default):
    import tkinter as tk

    root = tk.Tk()
    root.title("运行参数")
    root.resizable(False, False)
    root.attributes("-topmost", True)
    result = {"value": (period_default, DEFAULT_MODE), "closed": False}
    remaining = {"value": max(1, int(timeout))}
    timer = {"id": None}

    frame = tk.Frame(root, padx=20, pady=16)
    frame.pack(fill="both", expand=True)

    tk.Label(frame, text="会计期间（默认当月，如 2026-10 或 202610）：").pack(anchor="w")
    entry = tk.Entry(frame, width=30)
    entry.insert(0, period_default)
    entry.pack(fill="x", pady=(8, 10))
    entry.focus_set()
    entry.selection_range(0, tk.END)

    tk.Label(frame, text="运行模式（默认完整运行）：").pack(anchor="w")
    mode_var = tk.StringVar(value=DEFAULT_MODE)
    mode_frame = tk.Frame(frame)
    mode_frame.pack(fill="x", pady=(4, 8))
    for mode in RUN_MODES:
        tk.Radiobutton(
            mode_frame, text=mode, value=mode, variable=mode_var, anchor="w"
        ).pack(fill="x")

    tk.Label(
        frame,
        text="60 秒无操作自动关闭，按默认参数运行",
        fg="#666666",
    ).pack(anchor="w")
    countdown = tk.Label(frame, text="", fg="#cc0000")
    countdown.pack(anchor="e", pady=(6, 0))
    error_label = tk.Label(frame, text="", fg="#cc0000")
    error_label.pack(anchor="w")

    def close(value=None):
        if result["closed"]:
            return
        result["closed"] = True
        if value is not None:
            result["value"] = value
        if timer["id"] is not None:
            root.after_cancel(timer["id"])
            timer["id"] = None
        root.destroy()

    def tick():
        if result["closed"]:
            return
        remaining["value"] -= 1
        if remaining["value"] <= 0:
            close()
            return
        countdown.config(text=f"{remaining['value']} 秒无操作将自动关闭")
        timer["id"] = root.after(1000, tick)

    def reset(event=None):
        if result["closed"]:
            return
        remaining["value"] = max(1, int(timeout))
        countdown.config(text=f"{remaining['value']} 秒无操作将自动关闭")
        if timer["id"] is not None:
            root.after_cancel(timer["id"])
        timer["id"] = root.after(1000, tick)

    def confirm(event=None):
        text = entry.get().strip() or period_default
        if not _valid_period(text):
            error_label.config(text="格式不正确，请输入 YYYY-MM 或 YYYYMM，例如 2026-10")
            reset()
            return
        close((text, mode_var.get()))

    buttons = tk.Frame(frame)
    buttons.pack(pady=(10, 0))
    tk.Button(buttons, text="确定", width=10, command=confirm).pack()

    root.bind("<KeyPress>", reset)
    root.bind("<ButtonPress>", reset)
    root.bind("<Return>", confirm)
    root.bind("<Escape>", lambda event: close())
    root.protocol("WM_DELETE_WINDOW", close)

    root.update_idletasks()
    width, height = root.winfo_width(), root.winfo_height()
    x = (root.winfo_screenwidth() - width) // 2
    y = (root.winfo_screenheight() - height) // 2
    root.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    reset()
    entry.focus_set()
    root.mainloop()
    return result["value"]
