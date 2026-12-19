@echo off
cd /d "%~dp0"

rem A working .venv with Python 3.10+ is reused; packages are checked below.
.venv\Scripts\python.exe -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
if not errorlevel 1 goto check_packages

rem First start, or .venv copied from another computer: find Python 3.10+
rem (the py launcher first, then python from PATH).
set "PY="
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul && set "PY=py -3"
if not defined PY python -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul && set "PY=python"
if not defined PY goto python_missing
echo First start: creating Python environment...
if exist .venv rmdir /s /q .venv
%PY% -m venv .venv || goto failed

:check_packages
rem Also repairs an install interrupted on the first start.
.venv\Scripts\python.exe -c "import streamlit, pandas, openpyxl, altair" >nul 2>nul
if errorlevel 1 (
    echo Installing packages, this takes a few minutes and needs internet...
    .venv\Scripts\python.exe -m pip install -r requirements.txt || goto failed
)
:run
echo Keep this window open while you use the app. Close it to stop.
.venv\Scripts\python.exe run.py
if errorlevel 1 goto failed
exit /b 0
:python_missing
echo Python 3.10 or newer was not found.
echo Install it from https://www.python.org/downloads/ ^(tick "Add python.exe to PATH"^) and run start.bat again.
pause
exit /b 1
:failed
echo Start failed. Review the error above.
pause
exit /b 1
