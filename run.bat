@echo off
cd /d "%~dp0"
if exist "dist\VacationPlan.exe" (
  start "VacationPlan" "dist\VacationPlan.exe"
) else (
  echo VacationPlan.exe was not found. Download it or run build_exe.bat first.
  pause
  exit /b 1
)
