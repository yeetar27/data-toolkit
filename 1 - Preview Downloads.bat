@echo off
cd /d "%~dp0"
echo.
echo === PREVIEW: this only SHOWS what would move. Nothing is changed. ===
echo.
python toolkit.py files "%USERPROFILE%\Downloads"
echo.
echo If it looks right, close this window and double-click "2 - Organise Downloads".
echo.
pause
