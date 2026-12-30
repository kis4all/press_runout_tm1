@echo off
chcp 65001 >nul
setlocal

set "APP_DIR=C:\tm1\pc_program"
set "PYTHON_EXE=%APP_DIR%\venv\Scripts\pythonw.exe"
set "SCRIPT=%APP_DIR%\test_press_runout_01.py"

REM 실행 전 파일 확인
if not exist "%PYTHON_EXE%" (
    echo [오류] 가상환경 파이썬을 찾을 수 없습니다: "%PYTHON_EXE%"
    pause
    exit /b 1
)
if not exist "%SCRIPT%" (
    echo [오류] 실행할 스크립트를 찾을 수 없습니다: "%SCRIPT%"
    pause
    exit /b 1
)

REM 콘솔 창 없이 실행 (오류는 프로그램 화면과 error_log.txt에 표시)
start "" "%PYTHON_EXE%" "%SCRIPT%"
exit /b 0
