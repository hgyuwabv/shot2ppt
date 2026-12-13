@echo off
chcp 65001 >nul
title shot2ppt - 截图监控中
cd /d "%~dp0"
set "PY="
if exist "%~dp0.venv\Scripts\python.exe" set "PY=%~dp0.venv\Scripts\python.exe"
if not defined PY set "PY=python"
"%PY%" shot2ppt.py watch
echo.
echo 已停止。按任意键关闭窗口。
pause >nul
