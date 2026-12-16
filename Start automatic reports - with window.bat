@echo off
cd /d "%~dp0"
python --version >nul 2>&1
if errorlevel 1 (
  echo Python was not found. Please install Python first, then try again.
  pause
  exit /b
)
if not exist "%~dp0Statement Inbox" mkdir "%~dp0Statement Inbox"
start "" explorer "%~dp0Statement Inbox"
python toolkit.py watch
echo.
echo The automatic reports have stopped. Double-click this file again to restart them.
pause
