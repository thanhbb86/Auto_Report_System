@echo off
chcp 65001 >nul
title Kiểm Tra Gửi Báo Cáo Tự Động (VNPD)
color 0A
cls
echo ========================================================
echo   KIỂM TRA CHẠY NGAY BÁO CÁO ZALO 4.3 (CHỐT CÔNG TƠ)
echo ========================================================
cd /d "%~dp0"

python --version >nul 2>&1
if %errorlevel% neq 0 (
    color 0C
    echo [!] Không tìm thấy Python trên máy tính.
    pause
    exit /b 1
)

python zalo_sender.py chot_cong_to --dry-run
echo.
pause
