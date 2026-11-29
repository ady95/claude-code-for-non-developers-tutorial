@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 고객관리 프로그램 - 이 창을 닫으면 프로그램이 꺼집니다

if not exist ".venv\Scripts\python.exe" (
    echo [오류] .venv 폴더가 없습니다. 프로그램 설치가 필요합니다.
    pause
    exit /b 1
)

rem 이미 켜져 있으면 브라우저만 연다
netstat -ano | findstr /R /C:"127.0.0.1:8501 .*LISTENING" >nul
if %errorlevel%==0 (
    start "" http://localhost:8501
    exit /b 0
)

echo.
echo  고객관리 프로그램을 켜는 중입니다. 잠시 후 브라우저가 열립니다.
echo.
echo  ※ 이 검은 창은 프로그램 본체입니다. 쓰는 동안 닫지 마세요.
echo  ※ 끄려면: 화면 왼쪽의 [프로그램 끄기] 버튼을 누르거나, 이 창을 닫으세요.
echo.

start "" /b cmd /c "timeout /t 5 /nobreak >nul & start http://localhost:8501"
".venv\Scripts\python.exe" -m streamlit run app.py
