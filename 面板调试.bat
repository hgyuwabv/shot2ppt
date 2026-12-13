@echo off
chcp 65001 >nul
title shot2ppt - 面板（调试模式）
cd /d "%~dp0"
set "PY="
if exist "%~dp0.venv\Scripts\python.exe" set "PY=%~dp0.venv\Scripts\python.exe"
if not defined PY set "PY=python"
echo 面板即将打开；如果没弹出来，这个窗口里会显示报错信息，截图发我。
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0shot2ppt_panel.ps1"
echo.
echo 面板已退出。按任意键关闭。
pause >nul
