@echo off
chcp 65001 > nul
cd /d "%~dp0"
title 매출 대시보드 - 이 창을 닫으면 대시보드가 꺼집니다

if not exist ".venv\Scripts\python.exe" (
  echo [안내] 프로그램 실행 환경^(.venv^)이 없습니다. 이 폴더를 처음 받은 경우 담당자에게 설치를 요청해 주세요.
  pause
  exit /b 1
)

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
