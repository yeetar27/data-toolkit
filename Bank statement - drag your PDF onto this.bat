@echo off
cd /d "%~dp0"
echo.
if "%~1"=="" (
  echo To use this: drag your bank statement PDF and drop it on top of this file.
  echo.
  pause
  exit /b
)
echo Reading your statement. If it asks for a password, type it and press Enter.
echo.
python toolkit.py finance %*
echo.
echo The Excel report was saved in the data-toolkit folder.
echo.
pause
