@echo off
chcp 65001 >nul
title Cai Dat Tu Dong 1-Click - Skill Viet SKKN (2026)

echo.
echo ====================================================================
echo    HỆ THỐNG CÀI ĐẶT TỰ ĐỘNG 1-CLICK - SKILL VIẾT SKKN (2026)
echo ====================================================================
echo.

set "PYTHON_EXE="
py -c "import sys" >nul 2>nul && set "PYTHON_EXE=py"
if "%PYTHON_EXE%"=="" python -c "import sys" >nul 2>nul && set "PYTHON_EXE=python"
if "%PYTHON_EXE%"=="" (
    echo [!] Chua tim thay Python tren may tinh. Vui long cai Python 3.9+ va tich Add to PATH.
    pause
    exit /b 1
)

echo [OK] Python da san sang!
echo [*] Dang cai dat cac thu vien can thiet (python-docx, openpyxl, lxml, cryptography, matplotlib, numpy, scipy, olefile, latex2mathml, qrcode, requests, pypdf, pdfplumber, pymupdf, rapidocr-onnxruntime, opencv-python-headless)...
%PYTHON_EXE% -m pip install --upgrade pip --quiet
%PYTHON_EXE% -m pip install python-docx openpyxl lxml cryptography matplotlib numpy scipy olefile latex2mathml qrcode requests pypdf pdfplumber pymupdf rapidocr-onnxruntime opencv-python-headless pillow --quiet

echo.
echo [*] Kiem tra ban quyen...
%PYTHON_EXE% "%~dp0scripts\license_manager.py" --silent-check >nul 2>nul
if errorlevel 1 (
    echo [!] Vui long chay LAY_MA_MAY.bat gui Tac gia, sau do chay KICH_HOAT_BAN_QUYEN.bat de kich hoat!
    pause
    exit /b 1
) else (
    echo [OK] Ban quyen hop le!
)

echo.
echo ====================================================================
echo   [HOÀN TẤT] CÀI ĐẶT MÔI TRƯỜNG THÀNH CÔNG!
echo   Nhấp đúp "NAP_VAO_ANTIGRAVITY.bat" hoặc "VIET_SKKN.bat" để dùng.
echo ====================================================================
echo.
pause
