@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
py -3.11 -m venv .venv
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt
pyinstaller --noconfirm --clean --windowed --onefile --name DMS_Excel_Cleaner --hidden-import engine cleaner.py
if errorlevel 1 (echo Build failed.& pause& exit /b 1)
echo EXE created at: dist\DMS_Excel_Cleaner.exe
pause
