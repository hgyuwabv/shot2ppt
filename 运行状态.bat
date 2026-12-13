@echo off
chcp 65001 >nul
title shot2ppt - 运行状态
cd /d "%~dp0"
set "PY="
if exist "%~dp0.venv\Scripts\python.exe" set "PY=%~dp0.venv\Scripts\python.exe"
if not defined PY set "PY=python"
"%PY%" shot2ppt.py status
echo.
pause >nul
