@echo off
chcp 65001 > nul
cd /d "%~dp0"
title 매출 대시보드 - 이 창을 닫으면 대시보드가 꺼집니다

if exist ".venv\Scripts\python.exe" goto run
echo [안내] 아직 설치가 되지 않았습니다.
echo        먼저 "처음_설치.bat"을 더블클릭해 설치를 마친 뒤 다시 실행해 주세요.
echo.
pause
exit /b 1

:run
echo ============================================================
echo  매출 대시보드를 켭니다. 잠시 뒤 브라우저에 화면이 열립니다.
echo  화면이 저절로 열리지 않으면 브라우저 주소창에
echo  http://localhost:8501 을 입력하세요.
echo.
echo  [끄는 방법] 이 검은 창을 닫으세요 (오른쪽 위 X).
echo              또는 이 창을 누른 뒤 Ctrl + C 를 누르세요.
echo ============================================================
echo.
rem 화면 준비가 끝나면(최대 60초 기다림) 브라우저를 엽니다.
start "" /b powershell -NoProfile -WindowStyle Hidden -Command "for($i=0;$i -lt 60;$i++){try{if((Invoke-WebRequest http://localhost:8501/_stcore/health -UseBasicParsing -TimeoutSec 2).Content -eq 'ok'){Start-Process 'http://localhost:8501';break}}catch{};Start-Sleep 1}"
".venv\Scripts\python.exe" -m streamlit run app.py --server.port 8501
echo.
echo [안내] 대시보드가 멈췄습니다. 위에 나온 내용을 확인해 주세요.
echo        "읽어보세요.txt"의 "문제가 생겼을 때"를 보세요.
pause
