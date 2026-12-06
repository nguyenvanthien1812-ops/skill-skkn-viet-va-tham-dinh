@echo off
chcp 65001 >nul
title NAP SKILL THAM DINH SANG KIEN KINH NGHIEM VAO ANTIGRAVITY

echo.
echo ====================================================================
echo   TỰ ĐỘNG NẠP SKILL THẨM ĐỊNH SKKN (65 TIÊU CHÍ V4.0 - 2026) VÀO ANTIGRAVITY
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

if exist "%~dp0scripts\license_manager.py" (
    if "%PYTHON_EXE%"=="" (
        echo [!] Chua tim thay Python! Vui long chay cai_dat_tu_dong.bat truoc.
        pause
        exit /b 1
    )
    "%PYTHON_EXE%" "%~dp0scripts\license_manager.py" --silent-check >nul 2>nul
    if errorlevel 1 (
        echo.
        echo ====================================================================
        echo   [!] MAY CHUA DUOC KICH HOAT BAN QUYEN!
        echo   Vui long chay LAY_MA_MAY.bat gui cho Tac gia, sau do chay
        echo   KICH_HOAT_BAN_QUYEN.bat truoc khi nap vao Antigravity.
        echo ====================================================================
        echo.
        pause
        exit /b 1
    )
)

echo [*] Dang dong bo skill vao ca hai thu muc Antigravity (.gemini\config va .gemini\antigravity)...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$src = (Get-Item -LiteralPath '%~dp0').FullName; $targets = @((Join-Path $env:USERPROFILE '.gemini\config\skills\tham-dinh-sang-kien-kinh-nghiem'), (Join-Path $env:USERPROFILE '.gemini\antigravity\skills\tham-dinh-sang-kien-kinh-nghiem')); $cands = @((Join-Path '%~dp0' 'license.key'), (Join-Path $env:USERPROFILE '.gemini\license.key'), (Join-Path $env:USERPROFILE '.gemini\config\skills\tham-dinh-sang-kien-kinh-nghiem\license.key'), (Join-Path $env:USERPROFILE '.gemini\antigravity\skills\tham-dinh-sang-kien-kinh-nghiem\license.key')); $srcLic = $cands | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1; foreach ($dst in $targets) { if (!(Test-Path $dst)) { New-Item -ItemType Directory -Path $dst -Force | Out-Null }; $items = Get-ChildItem -LiteralPath $src | Where-Object { $_.Name -notin @('__pycache__', '.git') } | Select-Object -ExpandProperty FullName; Copy-Item -LiteralPath $items -Destination $dst -Recurse -Force; if ($srcLic) { Copy-Item -LiteralPath $srcLic -Destination (Join-Path $dst 'license.key') -Force -ErrorAction SilentlyContinue } }; if ($srcLic) { Copy-Item -LiteralPath $srcLic -Destination (Join-Path $env:USERPROFILE '.gemini\license.key') -Force -ErrorAction SilentlyContinue }" >nul 2>&1

echo.
echo ====================================================================
echo   [HOAN TAT] DA NAP SKILL THAM DINH SKKN VAO ANTIGRAVITY!
echo.
echo   Thay/Co mo Antigravity va nhan: "Toi muon tham dinh SKKN..."
echo ====================================================================
echo.
pause
