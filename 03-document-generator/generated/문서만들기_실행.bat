@echo off
rem Double-click this file to create quotations and transaction statements.
chcp 65001 >nul
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [setup] Creating Python environment for the first time. Please wait...
    python -m venv .venv
    if errorlevel 1 (
        echo [error] Python is not installed. Please install Python from https://www.python.org
        pause
        exit /b 1
    )
    ".venv\Scripts\python.exe" -m pip install -q openpyxl
)

".venv\Scripts\python.exe" "%~dp0make_documents.py"
echo.
pause
