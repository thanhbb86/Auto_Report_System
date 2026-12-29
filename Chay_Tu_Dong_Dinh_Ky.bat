@echo off
chcp 65001 >nul
title Khởi Động Hệ Thống Gửi Báo Cáo Định Kỳ
color 0A
cls
echo ========================================================
echo   KHỞI ĐỘNG HỆ THỐNG GỬI BÁO CÁO ĐỊNH KỲ
echo ========================================================
cd /d "%~dp0"

python --version >nul 2>&1
if %errorlevel% neq 0 (
    color 0C
    echo [!] Không tìm thấy Python trên máy tính.
    pause
    exit /b 1
)

python scheduler_service.py
echo.
pause
