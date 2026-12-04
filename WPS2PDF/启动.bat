@echo off
chcp 65001 >nul
cd /d "%~dp0"
setlocal enabledelayedexpansion
title WPS 文档批量转 PDF

set "PY="
for %%C in (
  "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
  "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
  "%ProgramFiles%\Python313\python.exe"
  "%ProgramFiles%\Python312\python.exe"
  "%ProgramFiles(x86)%\Python313\python.exe"
) do (
  if not defined PY if exist %%C (
    %%~C -c "import tkinter, fitz, win32com.client" >nul 2>&1
    if !errorlevel! equ 0 set "PY=%%~C"
  )
)
if not defined PY (
  for %%X in (python.exe) do (
    if not defined PY set "CAND=%%~$PATH:X"
  )
  if defined CAND (
    "!CAND!" -c "import tkinter, fitz, win32com.client" >nul 2>&1
    if !errorlevel! equ 0 set "PY=!CAND!"
  )
)
if not defined PY goto nopy

set "PYW=!PY:python.exe=pythonw.exe!"
if not exist "!PYW!" set "PYW=!PY!"
start "" "!PYW!" "%~dp0main.py"
exit /b 0

:nopy
echo.
echo   未找到可用的 Python 运行环境。
echo   本程序需要 Python 3.9+ 以及 pywin32、PyMuPDF 两个库。
echo   安装命令： pip install pywin32 pymupdf
echo.
pause
exit /b 1
