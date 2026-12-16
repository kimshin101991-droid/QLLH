@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY_EXE=%~dp0.venv\Scripts\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=python"
"%PY_EXE%" tao_tuan_auto.py --week 2 --out "C:\Users\kimsh\Documents\TUAN 2 - 2026-2027 (Hoan Chinh).docx"
echo.
echo Da tao xong: C:\Users\kimsh\Documents\TUAN 2 - 2026-2027 (Hoan Chinh).docx
pause
