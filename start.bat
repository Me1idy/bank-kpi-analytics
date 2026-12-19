@echo off
cd /d "%~dp0"
if exist .venv\Scripts\streamlit.exe goto run
echo First start: installing packages, this takes a few minutes...
py -3 -m venv .venv || goto failed
.venv\Scripts\python.exe -m pip install -r requirements.txt || goto failed
:run
echo Keep this window open while you use the app. Close it to stop.
.venv\Scripts\python.exe run.py
if not errorlevel 1 exit /b 0
:failed
echo Start failed. Review the error above.
pause
exit /b 1
