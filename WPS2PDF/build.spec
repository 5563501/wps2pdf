# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 打包配置：单文件、无控制台窗口、内置图标。

用法（在 WPS2PDF 目录下）：
    pyinstaller build.spec --noconfirm --clean
产物：dist/WPS2PDF.exe
"""
import os

project_dir = globals().get("SPECPATH") or os.path.abspath(os.getcwd())

hidden = [
    "app.worker_proc",
    "app.office",
    "app.runner",
    "app.ui",
    "app.postprocess",
    "app.scanner",
    "app.formats",
    "app.config",
    "app.paths",
    "app.icons",
    "pythoncom",
    "pywintypes",
    "win32com",
    "win32com.client",
    "win32com.client.dynamic",
    "win32api",
    "win32con",
]

excludes = [
    "PySide2", "PySide6", "PyQt5", "PyQt6", "shiboken2", "shiboken6",
    "matplotlib", "numpy", "pandas", "scipy", "IPython", "jupyter",
    "pytest", "setuptools", "pip", "wheel", "PIL",
]

a = Analysis(
    ["main.py"],
    pathex=[project_dir],
    binaries=[],
    datas=[("assets/app.ico", "assets")],
    hiddenimports=hidden,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="WPS2PDF",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,           # 不弹黑框
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=os.path.join(project_dir, "assets", "app.ico"),
    version=os.path.join(project_dir, "assets", "version_info.txt"),
)
