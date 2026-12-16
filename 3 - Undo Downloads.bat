@echo off
cd /d "%~dp0"
echo.
echo === UNDO: puts the files from the last run back where they were. ===
echo.
python toolkit.py files "%USERPROFILE%\Downloads" --undo
echo.
pause
