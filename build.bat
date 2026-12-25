@echo off
setlocal
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
  echo Python 3 is required to build. Install Python 3.10 or newer and try again.
  pause
  exit /b 1
)
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)"
if errorlevel 1 (
  echo Python 3.10 or newer is required to build.
  pause
  exit /b 1
)
py -3 -m venv .build-venv
if errorlevel 1 goto failed
call .build-venv\Scripts\activate.bat
if not exist wheelhouse\ (
  echo Missing wheelhouse folder. Place approved build dependency wheels in wheelhouse\ for an offline build.
  goto failed
)
python -m pip install --no-index --find-links "%~dp0wheelhouse" -r requirements.txt
if errorlevel 1 goto failed
pyinstaller --noconfirm --clean --onefile --name BankKPI --add-data "app.py;." --add-data "analytics.py;." --add-data "ui.py;." --add-data "report_store.py;." --add-data "excel_export.py;." --add-data "static;static" --collect-all streamlit --collect-all pandas --collect-all openpyxl --collect-all altair --collect-all pyarrow --exclude-module pandas.tests --exclude-module pyarrow.tests run.py
if errorlevel 1 goto failed
copy /Y config.json dist\config.json
if errorlevel 1 goto failed
echo Build complete: dist\BankKPI.exe and dist\config.json
pause
exit /b 0
:failed
echo Build failed. Review the error above.
pause
exit /b 1
