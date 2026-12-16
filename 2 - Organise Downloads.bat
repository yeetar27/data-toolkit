@echo off
cd /d "%~dp0"
echo.
echo === This will MOVE the files in your Downloads folder into tidy folders. ===
echo You can undo it afterwards with "3 - Undo Downloads".
echo To cancel, just close this window now.
echo.
pause
python toolkit.py files "%USERPROFILE%\Downloads" --apply
echo.
echo Done. Open your Downloads folder to see the result.
echo.
pause
