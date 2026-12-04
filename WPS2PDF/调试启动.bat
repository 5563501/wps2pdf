@echo off
chcp 65001 >nul
cd /d "%~dp0"
setlocal enabledelayedexpansion
title WPS 文档批量转 PDF - 调试模式

set "PY="
for %%C in (
  "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
  "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
  "%ProgramFiles%\Python313\python.exe"
  "%ProgramFiles%\Python312\python.exe"
) do (
  if not defined PY if exist %%C set "PY=%%~C"
)
if not defined PY (
  for %%X in (python.exe) do if not defined PY set "PY=%%~$PATH:X"
)
if not defined PY (
  echo 未找到 Python，请先安装 Python 3.9+ 及 pywin32、pymupdf。
  pause
  exit /b 1
)

echo 使用解释器：!PY!
echo 控制台将输出运行日志，关闭窗口即退出程序。
echo.
"!PY!" "%~dp0main.py"
echo.
echo 程序已退出，退出码 %errorlevel%。
pause
