@echo off
REM ── Job Tracker App — Windows Start Script ─────────────────────────────────
cd /d "%~dp0"

echo.
echo ==================================================
echo   ^🚀 Job Tracker App
echo ==================================================

REM Check Python
python --version 2>NUL || (echo Python not found. Install from https://python.org & pause & exit /b 1)

REM Create venv if needed
if not exist ".venv" (
  echo.
  echo ^📦 Creating virtual environment...
  python -m venv .venv
)

REM Activate
call .venv\Scripts\activate.bat

REM Install deps
echo.
echo ^📦 Installing dependencies...
pip install -q -r requirements.txt

REM Create outputs dir
if not exist "outputs" mkdir outputs

echo.
echo ^✅ Ready! Opening http://localhost:8888
echo.

REM Try to open browser
start http://localhost:8888

REM Launch app
python app.py
pause
