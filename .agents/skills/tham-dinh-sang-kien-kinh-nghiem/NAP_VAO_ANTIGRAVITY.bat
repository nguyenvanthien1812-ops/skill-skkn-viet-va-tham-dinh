@echo off
chcp 65001 >nul
title NAP SKILL THAM DINH SANG KIEN KINH NGHIEM VAO ANTIGRAVITY

echo.
echo ====================================================================
echo   TỰ ĐỘNG NẠP SKILL THẨM ĐỊNH SKKN (65 TIÊU CHÍ V3.0) VÀO ANTIGRAVITY
echo ====================================================================
echo.

if exist "%~dp0scripts\license_manager.py" (
    python "%~dp0scripts\license_manager.py" --silent-check >nul 2>nul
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

set "TARGET_DIR=%USERPROFILE%\.gemini\config\skills\tham-dinh-sang-kien-kinh-nghiem"

echo [*] Dang tao thu muc skill tren may tinh...
if not exist "%TARGET_DIR%" mkdir "%TARGET_DIR%"

echo [*] Dang sao chep toan bo file skill vao Antigravity (ho tro 100%% Unicode tieng Viet)...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$src = (Get-Item -LiteralPath '%~dp0').FullName; $dst = '%TARGET_DIR%'; if (!(Test-Path $dst)) { New-Item -ItemType Directory -Path $dst -Force | Out-Null }; $items = Get-ChildItem -LiteralPath $src | Where-Object { $_.Name -notin @('__pycache__', '.git') } | Select-Object -ExpandProperty FullName; Copy-Item -LiteralPath $items -Destination $dst -Recurse -Force" >nul 2>&1

powershell -NoProfile -ExecutionPolicy Bypass -Command "$srcLic = Join-Path '%~dp0' 'license.key'; $dstLic = Join-Path '%TARGET_DIR%' 'license.key'; $usrLic = Join-Path $env:USERPROFILE '.gemini\license.key'; if (Test-Path -LiteralPath $srcLic) { Copy-Item -LiteralPath $srcLic -Destination $dstLic -Force -ErrorAction SilentlyContinue; Copy-Item -LiteralPath $srcLic -Destination $usrLic -Force -ErrorAction SilentlyContinue }" >nul 2>&1

echo.
echo ====================================================================
echo   🎉 [HOÀN TẤT] ĐÃ NẠP SKILL THẨM ĐỊNH SKKN VÀO ANTIGRAVITY!
echo.
echo   Thầy/Cô mở Antigravity và nhắn: "Tôi muốn thẩm định SKKN..."
echo ====================================================================
echo.
pause
