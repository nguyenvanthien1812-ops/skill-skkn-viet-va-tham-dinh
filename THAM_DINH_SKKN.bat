@echo off
chcp 65001 >nul
title BỘ CÔNG CỤ THẨM ĐỊNH SÁNG KIẾN KINH NGHIỆM (65 TIÊU CHÍ v4.0 - 2026)
cls
echo.
echo ╔══════════════════════════════════════════════════════════════════════════╗
echo ║   BỘ CÔNG CỤ THẨM ĐỊNH SÁNG KIẾN KINH NGHIỆM ^& BIỆN PHÁP GVDG (v4.0)  ║
echo ║   65 Tiêu chí | OCR ^& Pháp y Ảnh 91/2025 | GRIM, t-test ^& Crossref     ║
echo ╚══════════════════════════════════════════════════════════════════════════╝
echo.

set "BASE_DIR=%~dp0"
if exist "%BASE_DIR%scripts\skkn_reviewer_cli.py" (
    set "SCRIPT=%BASE_DIR%scripts\skkn_reviewer_cli.py"
    set "TPL_DIR=%BASE_DIR%templates"
) else (
    set "SCRIPT=%BASE_DIR%.agents\skills\tham-dinh-sang-kien-kinh-nghiem\scripts\skkn_reviewer_cli.py"
    set "TPL_DIR=%BASE_DIR%.agents\skills\tham-dinh-sang-kien-kinh-nghiem\templates"
)

if not exist "%SCRIPT%" (
    echo [LỖI] Không tìm thấy tệp thực thi: %SCRIPT%
    pause
    exit /b 1
)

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
    echo [LỖI] Không tìm thấy Python trên máy tính. Vui lòng chạy CAI_DAT_TU_DONG.bat trước.
    pause
    exit /b 1
)

"%PYTHON_EXE%" -c "import docx, openpyxl, lxml, cryptography" >nul 2>&1
if errorlevel 1 (
    echo [THÔNG BÁO] Đang cài đặt các thư viện cần thiết...
    "%PYTHON_EXE%" -m pip install python-docx openpyxl lxml cryptography pypdf pdfplumber pymupdf scipy rapidocr-onnxruntime opencv-python-headless pillow --quiet
)

echo Chọn tác vụ Thầy/Cô muốn thực hiện:
echo   [1] Thẩm định 01 tệp SKKN / Biện pháp (.docx hoặc .pdf/scan) + Comment Word
echo   [2] Chấm hàng loạt cả THƯ MỤC cho Hội đồng + Ma trận trùng lặp chéo (.xlsx)
echo   [3] Máy tính Thống kê Thực nghiệm (Điểm TB, Độ lệch chuẩn S, t-test, SMD)
echo   [4] Chuyển Công văn / Phiếu chấm Sở (.docx/.pdf) sang biểu điểm JSON
echo   [5] Mở thư mục Bộ Phôi mẫu SKKN ^& Đơn chuẩn 2026 (templates)
echo.
set /p "TASK_TYPE=  Nhập lựa chọn [1/2/3/4/5, Enter = 1]: "
if "%TASK_TYPE%"=="" set "TASK_TYPE=1"

if "%TASK_TYPE%"=="5" (
    if exist "%TPL_DIR%" (
        explorer "%TPL_DIR%"
        echo Đã mở thư mục Phôi mẫu: %TPL_DIR%
    ) else (
        echo [LỖI] Không tìm thấy thư mục templates: %TPL_DIR%
    )
    pause
    exit /b 0
)

if "%TASK_TYPE%"=="4" (
    echo.
    set /p "RUB_DOC=  Kéo thả file Công văn / Phiếu chấm của Sở (.docx/.pdf): "
    set "RUB_DOC=%RUB_DOC:"=%"
    if not exist "%RUB_DOC%" (
        echo [LỖI] Không tìm thấy tệp: "%RUB_DOC%"
        pause
        exit /b 1
    )
    "%PYTHON_EXE%" "%SCRIPT%" --convert-rubric "%RUB_DOC%"
    pause
    exit /b 0
)

if "%TASK_TYPE%"=="3" (
    "%PYTHON_EXE%" "%SCRIPT%" --calc-stats interactive
    pause
    exit /b 0
)

if "%TASK_TYPE%"=="2" (
    echo.
    echo Kéo thả THƯ MỤC chứa các file SKKN (.docx/.pdf) vào đây rồi nhấn Enter:
    set /p "TARGET_PATH=  1. Đường dẫn thư mục hồ sơ: "
    set "TARGET_PATH=%TARGET_PATH:"=%"
    if not exist "%TARGET_PATH%\*" (
        echo [LỖI] Không tìm thấy thư mục: "%TARGET_PATH%"
        pause
        exit /b 1
    )
) else (
    echo.
    echo Kéo thả TỆP SKKN (.docx, .pdf hoặc PDF scan) vào cửa sổ này rồi nhấn Enter:
    set /p "TARGET_PATH=  1. Đường dẫn tệp SKKN / Biện pháp: "
    set "TARGET_PATH=%TARGET_PATH:"=%"
    if not exist "%TARGET_PATH%" (
        echo [LỖI] Không tìm thấy tệp: "%TARGET_PATH%"
        pause
        exit /b 1
    )
)

echo.
echo   Chọn chế độ thẩm định:
echo     [1] SKKN Ngành Giáo dục chuẩn NĐ 13/2012 ^& TT 67/2026 (Mặc định - Chấm mù Xã/Sở)
echo     [2] SKKN Xét cấp cơ sở / Trường (Cho phép ghi tên tác giả ^& đơn vị)
echo     [3] Báo cáo Biện pháp Giáo viên dạy giỏi (Thông tư 22/2019/TT-BGDĐT)
echo     [4] Sáng kiến Đa ngành / Hành chính / Kỹ thuật (Phụ lục I TT 18/2013)
echo     [5] SKKN Xét Cấp Tỉnh / Sở GD^&ĐT ^& NCKHSPƯD (Chuẩn Loại A + Thống kê t-test)
set /p "MODE_CHOICE=  2. Nhập lựa chọn [1/2/3/4/5, Enter = 1]: "

set "PROFILE=skkn_gdpt"
set "BLIND_FLAG=--blind"
if "%MODE_CHOICE%"=="2" (
    set "PROFILE=skkn_gdpt"
    set "BLIND_FLAG=--no-blind"
)
if "%MODE_CHOICE%"=="3" (
    set "PROFILE=bien_phap_gvdg"
    set "BLIND_FLAG=--no-blind"
)
if "%MODE_CHOICE%"=="4" (
    set "PROFILE=skkn_da_nganh"
    set "BLIND_FLAG=--no-blind"
)
if "%MODE_CHOICE%"=="5" (
    set "PROFILE=skkn_cap_tinh"
    set "BLIND_FLAG=--blind"
)

echo.
set "RUB_ARG="
set /p "CUSTOM_RUB=  3. (Tùy chọn) Kéo thả file Phiếu chấm Sở .docx/.json nếu có [Enter để bỏ qua]: "
set "CUSTOM_RUB=%CUSTOM_RUB:"=%"
if not "%CUSTOM_RUB%"=="" (
    echo %CUSTOM_RUB% | findstr /i ".json" >nul && set "RUB_ARG=--rubric-json "%CUSTOM_RUB%"" || set "RUB_ARG=--rubric-doc "%CUSTOM_RUB%""
)

echo.
set "DEFAULT_OUT=%USERPROFILE%\Desktop\BAO_CAO_THAM_DINH_SKKN"
set /p "OUT_DIR=  4. Thư mục lưu Báo cáo [Enter = Desktop\BAO_CAO_THAM_DINH_SKKN]: "
if "%OUT_DIR%"=="" set "OUT_DIR=%DEFAULT_OUT%"

echo.
echo ══════════════════════════════════════════════════════════════════════════
echo   Đang chạy kiểm định 65 tiêu chí (v4.0), OCR Pháp y Ảnh và Kiểm toán...
echo ══════════════════════════════════════════════════════════════════════════
echo.

if "%TASK_TYPE%"=="2" (
    "%PYTHON_EXE%" "%SCRIPT%" --folder "%TARGET_PATH%" --profile %PROFILE% %BLIND_FLAG% %RUB_ARG% --output "%OUT_DIR%"
) else (
    "%PYTHON_EXE%" "%SCRIPT%" --file "%TARGET_PATH%" --profile %PROFILE% %BLIND_FLAG% %RUB_ARG% --output "%OUT_DIR%"
)

echo.
echo ══════════════════════════════════════════════════════════════════════════
echo   Hoàn tất! Báo cáo lưu tại: %OUT_DIR%
echo ══════════════════════════════════════════════════════════════════════════
echo.
set /p "OPEN_DIR=  Mở thư mục kết quả ngay? (Y/N): "
if /i "%OPEN_DIR%"=="Y" explorer "%OUT_DIR%"
pause
