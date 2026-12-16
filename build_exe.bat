@echo off
chcp 65001 >nul
cd /d "%~dp0"
.\.venv\Scripts\pyinstaller.exe --noconfirm --onefile --windowed --name "AutoGhepGiaoAnTuan" --add-data "assets;assets" --exclude-module PIL --collect-all docx --hidden-import lxml.etree --hidden-import lxml._elementpath gui_app.py
if %errorlevel% neq 0 (
    echo Loi khi dong goi EXE!
    pause
    exit /b %errorlevel%
)
copy /Y "dist\AutoGhepGiaoAnTuan.exe" "AutoGhepGiaoAnTuan.exe" >nul
echo Da dong goi xong: %~dp0AutoGhepGiaoAnTuan.exe
pause
