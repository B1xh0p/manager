@echo off
setlocal

set "ROOT=%~dp0"
cd /d "%ROOT%"

if not exist ".venv\Scripts\python.exe" (
    echo Missing .venv\Scripts\python.exe
    exit /b 1
)

call ".venv\Scripts\python.exe" -m pip install --upgrade pip
call ".venv\Scripts\python.exe" -m pip install -r requirements.txt pyinstaller

call ".venv\Scripts\pyinstaller.exe" ^
  --noconfirm ^
  --clean ^
  --windowed ^
  --name CanvasTaskCenter ^
  --add-data "dashboard.py;." ^
  --add-data "sync_canvas.py;." ^
  --add-data "requirements.txt;." ^
  --add-data "accounts_template.xlsx;." ^
  --collect-all streamlit ^
  --collect-all altair ^
  --collect-data pandas ^
  --collect-data openpyxl ^
  app_launcher.py

echo.
echo Build finished. Check dist\CanvasTaskCenter\
