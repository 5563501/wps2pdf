"""路径与运行环境工具。"""
from __future__ import annotations

import os
import sys


def app_root() -> str:
    """程序根目录（源码运行时为 WPS2PDF/，打包后为 exe 所在目录）。"""
    if getattr(sys, "frozen", False):
        base = os.path.dirname(os.path.abspath(sys.executable))
    else:
        base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    # 从 Git Bash / 网络路径启动时，cwd 可能带正斜杠或双斜杠，
    # Office 用它拼临时文件名会失败，这里统一规范成 Windows 路径。
    return os.path.normpath(base)


def resource_path(*parts: str) -> str:
    """只读资源（图标等）路径：打包后从 PyInstaller 解包目录取，源码运行时从项目目录取。"""
    candidates = []
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(os.path.join(meipass, *parts))
    candidates.append(os.path.join(app_root(), *parts))
    for candidate in candidates:
        if os.path.exists(candidate):
            return candidate
    return candidates[-1]


def normalize_cwd() -> None:
    """把进程工作目录规范化为合法 Windows 路径（Office COM 依赖 cwd 生成临时文件）。"""
    try:
        current = os.getcwd()
    except OSError:
        return
    fixed = os.path.normpath(current)
    if fixed != current:
        try:
            os.chdir(fixed)
        except OSError:
            pass


def data_dir() -> str:
    """可写的用户数据目录（配置、日志）。"""
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    path = os.path.join(base, "WPS2PDF")
    try:
        os.makedirs(path, exist_ok=True)
        return path
    except OSError:
        fallback = os.path.join(app_root(), "userdata")
        os.makedirs(fallback, exist_ok=True)
        return fallback


def log_dir() -> str:
    path = os.path.join(data_dir(), "logs")
    os.makedirs(path, exist_ok=True)
    return path


def temp_dir() -> str:
    """本程序专用的临时目录。"""
    path = os.path.join(os.environ.get("TEMP") or os.environ.get("TMP") or data_dir(), "WPS2PDF_tmp")
    os.makedirs(path, exist_ok=True)
    return path
