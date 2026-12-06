@echo off
chcp 65001 >nul
title BỘ CÔNG CỤ VIẾT & HOÀN THIỆN SÁNG KIẾN KINH NGHIỆM (CHUẨN GIÁO VIÊN 20 NĂM - 2026)
cls
echo.
echo ╔══════════════════════════════════════════════════════════════════════════╗
echo ║   BỘ CÔNG CỤ VIẾT ^& HOÀN THIỆN SÁNG KIẾN KINH NGHIỆM - BIỆN PHÁP GVDG  ║
echo ║   Văn phong GV 20 năm (0%% mùi AI) | Hình vẽ tự nhiên | MathType OLE 100%% ║
echo ╚══════════════════════════════════════════════════════════════════════════╝
echo.

set "BASE_DIR=%~dp0"
if exist "%BASE_DIR%scripts\skkn_natural_humanizer.py" (
    set "SKILL_DIR=%BASE_DIR%"
) else (
    set "SKILL_DIR=%BASE_DIR%.agents\skills\viet-sang-kien-kinh-nghiem\"
)

set "SCRIPTS=%SKILL_DIR%scripts"
set "TPL_DIR=%SKILL_DIR%templates"
set "REVIEW_CLI=%BASE_DIR%.agents\skills\tham-dinh-sang-kien-kinh-nghiem\scripts\skkn_reviewer_cli.py"

if not exist "%SCRIPTS%\skkn_natural_humanizer.py" (
    echo [LỖI] Không tìm thấy thư mục scripts của skill: %SCRIPTS%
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

echo Chọn tác vụ Thầy/Cô muốn thực hiện:
echo   [0] Chạy Pipeline Khép Kín Toàn Diện (Xuất trọn bộ SKKN Word MathType OLE + Sổ điểm Excel + 7 Hình vẽ + 5 Hồ sơ Pháp lý + Kiểm định Loại A)
echo   [1] Làm sạch 100%% dấu vết AI ^& Tự nhiên hóa file Word SKKN có sẵn (Bảo toàn MathType OLE)
echo   [2] Sinh Bộ Số liệu Thực nghiệm + Xuất File Excel Sổ điểm Sống (.xlsx) chuẩn GRIM ^& t-test
echo   [3] Xuất trọn bộ 5 Hồ sơ Pháp lý đi kèm (Đơn M1/Phụ lục 1 + Biên bản Tổ CM + Giấy xác nhận Hiệu trưởng + Kịch bản bảo vệ + Mã QR)
echo   [4] Xử lý Ảnh chụp lớp học thực tế: Làm mờ mặt học sinh (Luật 91/2025) ^& xóa dấu đỏ Chấm mù
echo   [5] Xuất bộ 7 Hình vẽ ^& Biểu đồ 300 DPI mẫu phong cách Giáo viên tự vẽ (Word/GeoGebra/Excel)
echo   [6] Kiểm định chéo file SKKN qua Bộ 65 Tiêu chí Vàng v4.0 (Chấm điểm Loại A trước khi nộp)
echo   [7] Mở thư mục 5 Phôi mẫu SKKN ^& Đơn chuẩn 2026 (templates)
echo.
set /p "TASK_TYPE=  Nhập lựa chọn [0/1/2/3/4/5/6/7, Enter = 0]: "
if "%TASK_TYPE%"=="" set "TASK_TYPE=0"

if "%TASK_TYPE%"=="0" (
    echo.
    set "OUT_MASTER=%USERPROFILE%\Desktop\TRON_BO_HO_SO_SKKN_LOAI_A_2026"
    set /p "SPEC_IN=  Kéo thả file JSON đặc tả SKKN (hoặc nhấn Enter để xuất Bộ SKKN Mẫu Loại A hoàn chỉnh): "
    set "SPEC_IN=%SPEC_IN:"=%"
    if not "%SPEC_IN%"=="" (
        "%PYTHON_EXE%" "%SCRIPTS%\skkn_master_pipeline.py" --spec "%SPEC_IN%" --out-dir "%OUT_MASTER%"
    ) else (
        "%PYTHON_EXE%" "%SCRIPTS%\skkn_master_pipeline.py" --out-dir "%OUT_MASTER%"
    )
    echo.
    echo [HOÀN TẤT] Đã xuất trọn bộ Hồ sơ SKKN Loại A tại: %OUT_MASTER%
    explorer "%OUT_MASTER%"
    pause
    exit /b 0
)

if "%TASK_TYPE%"=="7" (
    if exist "%TPL_DIR%" (
        explorer "%TPL_DIR%"
        echo Đã mở thư mục Phôi mẫu: %TPL_DIR%
    ) else (
        echo [LỖI] Không tìm thấy thư mục templates: %TPL_DIR%
    )
    pause
    exit /b 0
)

if "%TASK_TYPE%"=="1" (
    echo.
    set /p "DOC_IN=  Kéo thả file Word SKKN (.docx) cần làm sạch dấu vết AI vào đây: "
    set "DOC_IN=%DOC_IN:"=%"
    if not exist "%DOC_IN%" (
        echo [LỖI] Không tìm thấy tệp: "%DOC_IN%"
        pause
        exit /b 1
    )
    "%PYTHON_EXE%" "%SCRIPTS%\skkn_natural_humanizer.py" --docx "%DOC_IN%"
    echo.
    echo [HOÀN TẤT] File đã được làm sạch văn phong AI và bảo toàn 100%% công thức MathType OLE!
    pause
    exit /b 0
)

if "%TASK_TYPE%"=="2" (
    echo.
    set /p "C_EXP=  1. Tên lớp Thực nghiệm [Enter = 12A2]: "
    if "%C_EXP%"=="" set "C_EXP=12A2"
    set /p "N_EXP=  2. Sĩ số lớp Thực nghiệm [Enter = 43]: "
    if "%N_EXP%"=="" set "N_EXP=43"
    set /p "C_CTRL=  3. Tên lớp Đối chứng [Enter = 12A1]: "
    if "%C_CTRL%"=="" set "C_CTRL=12A1"
    set /p "N_CTRL=  4. Sĩ số lớp Đối chứng [Enter = 42]: "
    if "%N_CTRL%"=="" set "N_CTRL=42"
    set "OUT_XLSX=%USERPROFILE%\Desktop\HO_SO_SKKN_2026\So_Diem_Thuc_Nghiem_Minh_Chung.xlsx"
    "%PYTHON_EXE%" "%SCRIPTS%\skkn_stats_and_data.py" --class-exp "%C_EXP%" --n-exp %N_EXP% --class-ctrl "%C_CTRL%" --n-ctrl %N_CTRL% --out-excel "%OUT_XLSX%"
    echo.
    echo [HOÀN TẤT] Đã xuất Sổ điểm Excel thực nghiệm sống tại: %OUT_XLSX%
    explorer "%USERPROFILE%\Desktop\HO_SO_SKKN_2026"
    pause
    exit /b 0
)

if "%TASK_TYPE%"=="3" (
    echo.
    set /p "DOC_SKKN=  Kéo thả file Word SKKN (.docx) đã viết (hoặc nhấn Enter để tạo bộ mẫu): "
    set "DOC_SKKN=%DOC_SKKN:"=%"
    set "OUT_PACK=%USERPROFILE%\Desktop\HO_SO_PHAP_LY_SKKN_2026"
    if not "%DOC_SKKN%"=="" (
        "%PYTHON_EXE%" "%SCRIPTS%\skkn_legal_and_evidence_pack.py" --from-docx "%DOC_SKKN%" --out-dir "%OUT_PACK%"
    ) else (
        "%PYTHON_EXE%" "%SCRIPTS%\skkn_legal_and_evidence_pack.py" --out-dir "%OUT_PACK%"
    )
    echo.
    echo [HOÀN TẤT] Đã xuất trọn bộ 5 ấn phẩm pháp lý + Kịch bản bảo vệ + Mã QR tại: %OUT_PACK%
    explorer "%OUT_PACK%"
    pause
    exit /b 0
)

if "%TASK_TYPE%"=="4" (
    echo.
    set /p "IMG_IN=  Kéo thả bức ảnh chụp lớp học (.jpg/.png) cần làm mờ mặt học sinh ^& dấu đỏ: "
    set "IMG_IN=%IMG_IN:"=%"
    if not exist "%IMG_IN%" (
        echo [LỖI] Không tìm thấy ảnh: "%IMG_IN%"
        pause
        exit /b 1
    )
    "%PYTHON_EXE%" "%SCRIPTS%\skkn_photo_privacy_guard.py" --image "%IMG_IN%"
    pause
    exit /b 0
)

if "%TASK_TYPE%"=="5" (
    set "FIG_OUT=%USERPROFILE%\Desktop\HINH_VE_SKKN_TU_NHIEN_300DPI"
    "%PYTHON_EXE%" "%SCRIPTS%\skkn_natural_figures.py" --demo-dir "%FIG_OUT%"
    echo.
    echo [HOÀN TẤT] Đã xuất 7 hình vẽ ^& biểu đồ 300 DPI chuẩn phong cách giáo viên tại: %FIG_OUT%
    explorer "%FIG_OUT%"
    pause
    exit /b 0
)

if "%TASK_TYPE%"=="6" (
    if exist "%BASE_DIR%THAM_DINH_SKKN.bat" (
        call "%BASE_DIR%THAM_DINH_SKKN.bat"
    ) else (
        echo [LỖI] Không tìm thấy THAM_DINH_SKKN.bat
        pause
    )
    exit /b 0
)

pause
