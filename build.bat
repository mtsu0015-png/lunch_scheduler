@echo off
chcp 65001 > nul
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    python -m venv .venv
    if errorlevel 1 (
        echo [エラー] Python が見つかりません。
        pause
        exit /b 1
    )
)
".venv\Scripts\pip.exe" install --upgrade pip
".venv\Scripts\pip.exe" install -r requirements.txt
".venv\Scripts\python.exe" test_lunch_parser.py
if errorlevel 1 (
    pause
    exit /b 1
)
".venv\Scripts\pyinstaller.exe" --noconfirm --clean --onefile --windowed --collect-all pdfplumber --collect-all pdfminer --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes --name LunchScheduler gui_app.py
if errorlevel 1 (
    pause
    exit /b 1
)
echo ビルド完了: %~dp0dist\LunchScheduler.exe
pause
