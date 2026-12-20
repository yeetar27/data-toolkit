@echo off
cd /d "%~dp0"
python --version >nul 2>&1
if errorlevel 1 (
  echo Python was not found. Please install Python first, then try again.
  pause
  exit /b
)
python toolkit.py watch --open-folder
echo.
echo The automatic reports have stopped. Double-click this file again to restart them.
pause
