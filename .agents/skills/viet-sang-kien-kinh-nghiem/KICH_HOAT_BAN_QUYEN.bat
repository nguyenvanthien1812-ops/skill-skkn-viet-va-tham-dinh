@echo off
chcp 65001 >nul
title Kich Hoat Ban Quyen - Bo Skill Viet & Tham Dinh SKKN
echo.
python "%~dp0scripts\license_manager.py" --activate
if errorlevel 1 (
    py "%~dp0scripts\license_manager.py" --activate
)
echo.
pause
