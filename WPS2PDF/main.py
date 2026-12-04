"""WPS 文档批量转 PDF —— 程序入口。"""
from __future__ import annotations

import os
import sys
import traceback


def _enable_dpi_awareness() -> None:
    if os.name != "nt":
        return
    try:
        from ctypes import windll

        try:
            windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def _fatal(message: str, detail: str = "") -> None:
    """依赖缺失等致命错误的可视化提示。"""
    try:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("无法启动", message + ("\n\n" + detail if detail else ""))
        root.destroy()
    except Exception:
        sys.stderr.write(message + "\n" + detail + "\n")
    raise SystemExit(1)


def main() -> None:
    if os.name != "nt":
        _fatal("本程序依赖 Windows 上的 WPS Office / Microsoft Office，暂不支持当前系统。")

    if len(sys.argv) > 1 and sys.argv[1] == "--worker":
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        from app.worker_proc import main as worker_main

        worker_main()
        return

    _enable_dpi_awareness()

    missing = []
    try:
        import win32com.client  # noqa: F401
    except Exception:
        missing.append("pywin32（COM 自动化）")
    try:
        import fitz  # noqa: F401
    except Exception:
        missing.append("PyMuPDF（PDF 处理）")
    try:
        import tkinter  # noqa: F401
    except Exception:
        missing.append("tkinter（图形界面）")
    if missing:
        _fatal("缺少运行依赖：" + "、".join(missing),
               "请使用随附的 启动.bat 运行，或执行：\n"
               'pip install pywin32 pymupdf')

    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from app import paths

    paths.normalize_cwd()
    from app.ui import run

    def _hook(exc_type, exc, tb):
        detail = "".join(traceback.format_exception(exc_type, exc, tb))
        try:
            from tkinter import messagebox

            messagebox.showerror("程序异常", f"{exc_type.__name__}: {exc}\n\n{detail[-1500:]}")
        except Exception:
            sys.stderr.write(detail)

    sys.excepthook = _hook
    run()


if __name__ == "__main__":
    main()
