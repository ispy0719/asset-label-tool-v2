# -*- coding: utf-8 -*-
"""主键唯一性校验未通过时的选择窗口。

不再直接报错中断：用户可选择返回修改数据、导出带「问题分析」列的问题
数据表格，或继续打印/保存无问题数据。
"""
from __future__ import annotations

import os
import subprocess
import tkinter as tk
from tkinter import messagebox, ttk


def _open_folder_of(path: str):
    """打开导出文件所在文件夹（Windows 优先在资源管理器中选中该文件）。"""
    abs_path = os.path.abspath(path)
    folder = os.path.dirname(abs_path)
    if not os.path.isdir(folder):
        return
    if os.name == "nt":
        try:
            if os.path.exists(abs_path):
                subprocess.Popen(["explorer", f"/select,{os.path.normpath(abs_path)}"])
            else:
                os.startfile(folder)
            return
        except Exception:
            pass
        try:
            os.startfile(folder)
        except Exception:
            pass
        return
    try:
        subprocess.Popen(["xdg-open", folder])
    except Exception:
        pass


def show_primary_key_problem_dialog(parent, message: str,
                                    export_callback=None) -> str:
    """弹出主键唯一性提示，返回 ``'back'`` 或 ``'continue'``。

    ``export_callback`` 可选：无参可调用对象，返回
    ``{'path': ..., 'count': ...}`` 或 ``{'error': ...}``；点击「导出问题
    数据表格」时调用，导出结果在窗口内提示，不关闭窗口。
    """
    result = {"choice": "back"}
    dlg = tk.Toplevel(parent)
    dlg.title("主键唯一性校验未通过")
    dlg.transient(parent)
    dlg.resizable(False, False)
    try:
        import ui_theme
        ui_theme.apply_theme(dlg)
    except Exception:
        pass

    body = ttk.Frame(dlg, padding=16)
    body.pack(fill="both", expand=True)
    ttk.Label(
        body, text="主键唯一性校验未通过",
        font=("Microsoft YaHei UI", 11, "bold")).pack(anchor="w")
    ttk.Label(
        body, text=str(message or ""), wraplength=560, justify="left"
    ).pack(anchor="w", pady=(10, 6))
    ttk.Label(
        body,
        text="有问题的数据不能生成唯一标签，可以导出查看原因；"
             "其余无问题数据仍可继续打印。",
        wraplength=560, justify="left",
    ).pack(anchor="w", pady=(0, 14))

    def choose(choice: str):
        result["choice"] = choice
        dlg.destroy()

    def do_export():
        if export_callback is None:
            return
        try:
            outcome = export_callback() or {}
        except Exception as e:                       # noqa: BLE001 - 界面兜底
            messagebox.showerror("导出失败", str(e), parent=dlg)
            return
        if outcome.get("error"):
            messagebox.showerror(
                "导出失败", str(outcome["error"]), parent=dlg)
            return
        if outcome.get("path"):
            messagebox.showinfo(
                "问题数据已导出",
                f"已导出 {outcome.get('count', 0)} 行问题数据"
                f"（原表样式，含「问题分析」列）：\n{outcome['path']}",
                parent=dlg)
            _open_folder_of(str(outcome["path"]))

    buttons = ttk.Frame(body)
    buttons.pack(fill="x", pady=(2, 0))
    ttk.Button(buttons, text="返回并修改数据",
               command=lambda: choose("back")).pack(side="left")
    ttk.Button(buttons, text="导出问题数据表格",
               command=do_export).pack(side="left", padx=(8, 0))
    ttk.Button(buttons, text="继续打印无问题数据",
               command=lambda: choose("continue")).pack(side="right")

    dlg.protocol("WM_DELETE_WINDOW", lambda: choose("back"))
    dlg.bind("<Escape>", lambda _e: choose("back"))
    dlg.update_idletasks()
    try:
        px, py = parent.winfo_rootx(), parent.winfo_rooty()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        w, h = dlg.winfo_reqwidth(), dlg.winfo_reqheight()
        dlg.geometry(f"+{px + max(0, (pw - w) // 2)}"
                     f"+{py + max(0, (ph - h) // 2)}")
    except Exception:
        pass
    try:
        dlg.grab_set()
    except Exception:
        pass
    dlg.focus_force()
    dlg.wait_window()
    return result["choice"]
