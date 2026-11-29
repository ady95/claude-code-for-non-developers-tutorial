@echo off
chcp 65001 > nul
cd /d "%~dp0"
".venv\Scripts\python.exe" -X utf8 check_report_numbers.py %*
echo.
pause
