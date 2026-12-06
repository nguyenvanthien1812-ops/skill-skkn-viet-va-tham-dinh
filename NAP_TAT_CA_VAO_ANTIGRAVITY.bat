@echo off
chcp 65001 >nul
title Nap Bo Skill Viet & Tham Dinh SKKN vao Antigravity

echo.
echo ====================================================================
echo   NẠP ĐỒNG BỘ CẢ 2 SKILL VIẾT ^& THẨM ĐỊNH SKKN VÀO ANTIGRAVITY
echo ====================================================================
echo.

set "PYTHON_EXE="
py -c "import sys" >nul 2>nul && set "PYTHON_EXE=py"
if "%PYTHON_EXE%"=="" python -c "import sys" >nul 2>nul && set "PYTHON_EXE=python"
if "%PYTHON_EXE%"=="" (
    echo [!] Chua tim thay Python! Vui long cai Python 3.9+ va chay CAI_DAT_TU_DONG.bat.
    pause
    exit /b 1
)

"%PYTHON_EXE%" "%~dp0.agents\skills\viet-sang-kien-kinh-nghiem\scripts\license_manager.py" --silent-check >nul 2>nul
if errorlevel 1 (
    echo [!] MAY CHUA CO BAN QUYEN HOP LE!
    echo     Vui long chay LAY_MA_MAY.bat gui Tac gia, sau do chay KICH_HOAT_BAN_QUYEN.bat.
    pause
    exit /b 1
)

for %%S in (viet-sang-kien-kinh-nghiem tham-dinh-sang-kien-kinh-nghiem) do (
    echo [*] Dang nap skill: %%S ...
    powershell -NoProfile -ExecutionPolicy Bypass -Command "$src = Join-Path '%~dp0.agents\skills' '%%S'; foreach ($root in @((Join-Path $env:USERPROFILE '.gemini\config\skills'), (Join-Path $env:USERPROFILE '.gemini\antigravity\skills'))) { $dst = Join-Path $root '%%S'; if (!(Test-Path $dst)) { New-Item -ItemType Directory -Path $dst -Force | Out-Null }; $items = Get-ChildItem -LiteralPath $src | Where-Object { $_.Name -notin @('__pycache__', '.git') } | Select-Object -ExpandProperty FullName; Copy-Item -LiteralPath $items -Destination $dst -Recurse -Force }" >nul 2>&1
)

powershell -NoProfile -ExecutionPolicy Bypass -Command "$cands = @((Join-Path $env:USERPROFILE '.gemini\license.key'), (Join-Path '%~dp0.agents\skills\viet-sang-kien-kinh-nghiem' 'license.key'), (Join-Path '%~dp0.agents\skills\tham-dinh-sang-kien-kinh-nghiem' 'license.key')); $srcLic = $cands | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1; if ($srcLic) { foreach ($d in @((Join-Path $env:USERPROFILE '.gemini\license.key'), (Join-Path $env:USERPROFILE '.gemini\config\skills\viet-sang-kien-kinh-nghiem\license.key'), (Join-Path $env:USERPROFILE '.gemini\config\skills\tham-dinh-sang-kien-kinh-nghiem\license.key'), (Join-Path $env:USERPROFILE '.gemini\antigravity\skills\viet-sang-kien-kinh-nghiem\license.key'), (Join-Path $env:USERPROFILE '.gemini\antigravity\skills\tham-dinh-sang-kien-kinh-nghiem\license.key'))) { Copy-Item -LiteralPath $srcLic -Destination $d -Force -ErrorAction SilentlyContinue } }" >nul 2>&1

echo.
echo ====================================================================
echo   [HOÀN TẤT] ĐÃ NẠP ĐỒNG BỘ CẢ 2 SKILL SKKN VÀO ANTIGRAVITY!
echo   Thầy/Cô có thể mở Antigravity và nhắn:
echo     - "Tôi muốn viết sáng kiến kinh nghiệm..."
echo     - "Thẩm định giúp tôi sáng kiến này..."
echo ====================================================================
echo.
pause
