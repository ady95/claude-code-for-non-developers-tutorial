@echo off
chcp 65001 > nul
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
echo 계산 검사를 실행합니다. 마지막 줄에 OK 가 나오면 모두 통과한 것입니다.
echo.
".venv\Scripts\python.exe" -m unittest -v test_calc
echo.
pause
