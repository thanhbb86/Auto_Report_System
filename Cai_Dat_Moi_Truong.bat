@echo off
chcp 65001 >nul
title Cai Dat Moi Truong Python - VNPD AutoReport
color 0A
cls
echo ==============================================================================
echo        HUONG DAN TU DONG CAI DAT MOI TRUONG PYTHON CHO UNG DUNG VNPD
echo ==============================================================================
echo.

:: 1. Kiem tra Python
python --version >nul 2>&1
if %errorlevel% neq 0 goto :no_python

echo [1/3] Da phat hien Python tren may tinh:
python --version
echo.

:: 2. Cai dat thu vien tu requirements.txt
echo [2/3] Dang tien hanh cai dat cac thu vien can thiet...
echo (Qua trinh nay co the mat 1 - 3 phut tuy thuoc vao toc do mang)...
echo.
cd /d "%~dp0"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
if %errorlevel% neq 0 goto :pip_error

:: 3. Cai dat Chromium cho Playwright
echo.
echo [3/3] Dang cai dat trinh duyet Chromium cho Playwright...
python -m playwright install chromium
if %errorlevel% neq 0 goto :pw_error

echo.
echo ==============================================================================
echo   [HOAN TAT] CAI DAT MOI TRUONG THANH CONG!
echo   Bay gio ban co the nhap dup vao "Mo_Bang_Dieu_Khien.bat" de su dung ung dung.
echo ==============================================================================
echo.
pause
exit /b 0

:no_python
color 0C
echo [!] KHONG TIM THAY PYTHON TREN MAY TINH CUA BAN!
echo.
echo Vui long cai dat Python truoc theo cac buoc sau:
echo 1. Tai Python 3.11 hoac 3.12 tu trang chu: https://www.python.org/downloads/
echo 2. KHI CAI DAT, BAT BUOC TICH CHON VAO O:
echo    "[v] Add python.exe to PATH" (o goc duoi cung man hinh cai dat).
echo 3. Sau khi cai xong, hay mo lai file nay.
echo.
pause
exit /b 1

:pip_error
color 0C
echo.
echo [!] CO LOI XAY RA TRONG KHI CAI DAT THU VIEN!
echo Vui long kiem tra lai ket noi mang Internet hoac phien ban Python.
echo (Khuyen dung Python 3.11 hoac 3.12, tranh cac ban thu nghiem 3.14 hoac 3.15 chua on dinh).
echo.
pause
exit /b 1

:pw_error
color 0C
echo.
echo [!] CO LOI KHI TAI CHROMIUM CHO PLAYWRIGHT!
echo Vui long kiem tra lai ket noi mang Internet.
echo.
pause
exit /b 1
