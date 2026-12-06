@echo off
chcp 65001 >nul
title Cap Nhat Tu Dong - Bo Skill Viet & Tham Dinh SKKN (2026)

echo.
echo ====================================================================
echo   CẬP NHẬT TỰ ĐỘNG - BỘ SKILL VIẾT ^& THẨM ĐỊNH SKKN (2026)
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
    echo [!] Chua tim thay Python tren may! Vui long chay CAI_DAT_TU_DONG.bat truoc.
    pause
    exit /b 1
)

echo [*] Dang kiem tra ban cap nhat moi nhat tu GitHub Public...
"%PYTHON_EXE%" "%~dp0.agents\skills\viet-sang-kien-kinh-nghiem\scripts\updater.py"

echo.
pause
