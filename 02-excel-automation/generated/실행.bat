@echo off
cd /d "%~dp0"
".venv\Scripts\python.exe" -X utf8 merge_sales.py
echo.
pause
