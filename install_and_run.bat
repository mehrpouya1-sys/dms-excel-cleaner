@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================
echo   DMS Excel Cleaner - Setup and Run
echo ============================================
where py >nul 2>nul
if errorlevel 1 (
  echo Python 3.11 or newer was not found.
  echo Install Python from https://www.python.org/downloads/windows/
  echo During installation, enable Add Python to PATH.
  pause
  exit /b 1
)
py -3 -m venv .venv
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt
if errorlevel 1 (echo Dependency installation failed.& pause & exit /b 1)
python cleaner.py
pause
