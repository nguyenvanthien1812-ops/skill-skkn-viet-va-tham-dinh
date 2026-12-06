@echo off
chcp 65001 >nul
title Cap Nhat Tu Dong - Bo Skill Viet & Tham Dinh SKKN (2026)

echo.
echo ====================================================================
echo   CẬP NHẬT TỰ ĐỘNG - BỘ SKILL VIẾT ^& THẨM ĐỊNH SKKN CHUẨN 2026
echo ====================================================================
echo.

set "PYTHON_EXE="
py -c "import sys" >nul 2>nul && set "PYTHON_EXE=py"
if "%PYTHON_EXE%"=="" python -c "import sys" >nul 2>nul && set "PYTHON_EXE=python"
if "%PYTHON_EXE%"=="" (
    for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*") do if exist "%%D\python.exe" set "PYTHON_EXE=%%D\python.exe"
)
if "%PYTHON_EXE%"=="" (
    for /d %%D in ("C:\Program Files\Python3*") do if exist "%%D\python.exe" set "PYTHON_EXE=%%D\python.exe"
)

if "%PYTHON_EXE%"=="" (
    echo [!] Khong tim thay Python tren may! Vui long chay "cai_dat_tu_dong.bat" truoc.
    pause
    exit /b 1
)

set "UP_SCRIPT="
if exist "%~dp0scripts\updater.py" (
    set "UP_SCRIPT=%~dp0scripts\updater.py"
) else if exist "%~dp0.agents\skills\viet-sang-kien-kinh-nghiem\scripts\updater.py" (
    set "UP_SCRIPT=%~dp0.agents\skills\viet-sang-kien-kinh-nghiem\scripts\updater.py"
) else if exist "%~dp0.agents\skills\tham-dinh-sang-kien-kinh-nghiem\scripts\updater.py" (
    set "UP_SCRIPT=%~dp0.agents\skills\tham-dinh-sang-kien-kinh-nghiem\scripts\updater.py"
)

if "%UP_SCRIPT%"=="" (
    echo [X] Khong tim thay script updater.py!
    pause
    exit /b 1
)

echo [*] Dang kiem tra ban cap nhat moi nhat...
"%PYTHON_EXE%" "%UP_SCRIPT%"

echo.
pause
