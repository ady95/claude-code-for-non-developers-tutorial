@echo off
chcp 65001 > nul
cd /d "%~dp0"
title 매출 대시보드 - 처음 설치
set PYTHONIOENCODING=utf-8
set PIP_DISABLE_PIP_VERSION_CHECK=1

echo ============================================================
echo  매출 대시보드 처음 설치를 시작합니다.
echo  인터넷에서 필요한 프로그램 부품을 내려받으므로 몇 분 걸립니다.
echo  끝났다는 안내가 나올 때까지 이 창을 닫지 마세요.
echo ============================================================
echo.

rem ---- 1. 이 컴퓨터의 Python 찾기 (3.11 이상이어야 함)
set "PYEXE="
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)" > nul 2> nul
if not errorlevel 1 set "PYEXE=py -3"
if defined PYEXE goto found_python
python -c "import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)" > nul 2> nul
if not errorlevel 1 set "PYEXE=python"
if defined PYEXE goto found_python

echo [문제] 이 컴퓨터에서 Python 3.11 이상을 찾지 못했습니다.
echo        Python이 없거나 버전이 낮습니다. "읽어보세요.txt"의
echo        "문제가 생겼을 때" 1번을 보세요.
goto fail

:found_python
echo [1/3] Python을 찾았습니다.
%PYEXE% --version
echo.

rem ---- 2. 이 폴더 안에 실행 환경(.venv) 만들기
if not exist ".venv\Scripts\python.exe" goto make_venv
".venv\Scripts\python.exe" -c "import sys" > nul 2> nul
if not errorlevel 1 goto have_venv
echo 이전에 만들다 만 실행 환경이 있어 지우고 새로 만듭니다.
rmdir /s /q ".venv"

:make_venv
echo [2/3] 이 폴더 안에 실행 환경(.venv)을 만드는 중입니다...
%PYEXE% -m venv .venv
if errorlevel 1 goto fail_venv
if not exist ".venv\Scripts\python.exe" goto fail_venv
goto install

:have_venv
echo [2/3] 실행 환경(.venv)이 이미 있습니다. 그대로 씁니다.

:install
echo.
echo [3/3] 필요한 프로그램 부품을 내려받아 설치하는 중입니다...
echo       (글자가 많이 지나가도 정상입니다.)
echo.
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto fail_pip
".venv\Scripts\python.exe" -c "import streamlit, pandas, openpyxl, altair" > nul 2> nul
if errorlevel 1 goto fail_pip

echo.
echo ============================================================
echo  설치가 끝났습니다.
echo  이제 "대시보드_실행.bat"을 더블클릭하면 대시보드가 켜집니다.
echo  이 설치 파일은 다시 실행하지 않아도 됩니다.
echo ============================================================
echo.
pause
exit /b 0

:fail_venv
echo.
echo [문제] 실행 환경(.venv)을 만들지 못했습니다.
echo        "읽어보세요.txt"의 "문제가 생겼을 때"를 보세요.
goto fail

:fail_pip
echo.
echo [문제] 프로그램 부품을 설치하지 못했습니다.
echo        인터넷 연결을 확인한 뒤 이 파일을 다시 더블클릭해 보세요.
echo        그래도 안 되면 "읽어보세요.txt"의 "문제가 생겼을 때"를 보세요.
goto fail

:fail
echo.
echo  이 창의 내용을 화면 캡처해서 대시보드를 전달한 담당자에게 보내 주세요.
echo.
pause
exit /b 1
