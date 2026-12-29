@echo off
chcp 65001 >nul
setlocal

set "APP_DIR=C:\tm1\pc_program"
set "PYTHON_EXE=%APP_DIR%\venv\Scripts\python.exe"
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

REM 가상환경의 파이썬으로 직접 실행 (activate 불필요)
"%PYTHON_EXE%" "%SCRIPT%"
set "EXIT_CODE=%ERRORLEVEL%"

REM 오류로 종료된 경우에만 창 유지
if not "%EXIT_CODE%"=="0" (
    echo.
    echo [오류] 프로그램이 비정상 종료되었습니다. 종료 코드: %EXIT_CODE%
    pause
)
exit /b %EXIT_CODE%
