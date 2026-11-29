@echo off
chcp 65001 > nul
cd /d "%~dp0"
set PYTHONUTF8=1
set PY=python
if exist ".venv\Scripts\python.exe" set PY=.venv\Scripts\python.exe
%PY% run_monitor.py
echo.
pause
