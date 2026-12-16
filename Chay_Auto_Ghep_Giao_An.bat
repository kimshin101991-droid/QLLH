@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY_EXE=%~dp0.venv\Scripts\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=python"
echo Dang khoi dong ung dung Auto Ghep Giao An Tuan tai http://127.0.0.1:5055 ...
"%PY_EXE%" app.py
pause
