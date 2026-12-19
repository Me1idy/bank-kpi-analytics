@echo off
cd /d "%~dp0"
if exist .venv\Scripts\streamlit.exe goto run

rem First start: find Python 3.10+ (the py launcher first, then python from PATH).
set "PY="
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1 && set "PY=py -3"
if not defined PY python -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1 && set "PY=python"
if not defined PY (
  echo Python 3.10 or newer was not found.
  echo Install it from python.org ^(tick "Add python.exe to PATH"^) and run start.bat again.
  goto failed
)
echo First start: installing packages, this takes a few minutes and needs internet...
rem A half-installed .venv from an interrupted first start is rebuilt from scratch.
if exist .venv rmdir /s /q .venv
%PY% -m venv .venv || goto failed
.venv\Scripts\python.exe -m pip install -r requirements.txt || goto failed
:run
echo Keep this window open while you use the app. Close it to stop.
.venv\Scripts\python.exe run.py
if not errorlevel 1 exit /b 0
:failed
echo Start failed. Review the error above.
pause
exit /b 1
