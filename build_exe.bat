@echo off
setlocal
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
  py -3.12 -m venv .venv || exit /b 1
)
.venv\Scripts\python.exe -m pip install -r requirements.txt || exit /b 1
.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean --onefile --name VacationPlan --add-data "templates;templates" --add-data "static;static" --add-data "sqlite_schema.sql;." app.py || exit /b 1
copy /y README_PORTABLE.txt dist\README.txt >nul
 echo Run dist\VacationPlan.exe
