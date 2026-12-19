@echo off
cd /d "%~dp0"
if exist .venv\Scripts\python.exe goto check_packages
echo First start: creating Python environment...
where py >nul 2>nul
if not errorlevel 1 (
    py -3 -m venv .venv || goto failed
) else (
    where python >nul 2>nul || goto python_missing
    python --version >nul 2>nul || goto python_missing
    python -m venv .venv || goto failed
)
:check_packages
.venv\Scripts\python.exe -c "import streamlit, pandas, openpyxl, altair" >nul 2>nul
if errorlevel 1 (
    echo Installing packages, this takes a few minutes...
    .venv\Scripts\python.exe -m pip install -r requirements.txt || goto failed
)
:run
echo Keep this window open while you use the app. Close it to stop.
.venv\Scripts\python.exe run.py
if errorlevel 1 goto failed
exit /b 0
:python_missing
echo Python 3 is required. Install it from https://www.python.org/downloads/ and try again.
pause
exit /b 1
:failed
echo Start failed. Review the error above.
pause
exit /b 1
