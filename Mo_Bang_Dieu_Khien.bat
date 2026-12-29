@echo off
cd /d "%~dp0"

:: 1. Kiem tra Python
python --version >nul 2>&1
if %errorlevel% neq 0 goto :no_python

:: 2. Kiem tra thu vien
python -c "import app_desktop" >nul 2>&1
if %errorlevel% neq 0 goto :missing_libs

:: 3. Khoi dong giao dien UI/UX Pro Max (pywebview)
start "" pythonw app_desktop.py
exit /b 0

:no_python
chcp 65001 >nul
color 0C
echo ==============================================================================
echo [!] KHONG TIM THAY PYTHON TREN MAY TINH CUA BAN!
echo ==============================================================================
echo Vui long cai dat Python 3.11 hoac 3.12 va tich chon "Add python.exe to PATH".
echo.
pause
exit /b 1

:missing_libs
chcp 65001 >nul
color 0C
echo ==============================================================================
echo [!] CAC THU VIEN CAN THIET CHUA DUOC CAI DAT DAY DU!
echo ==============================================================================
echo Vui long nhap dup vao file "Cai_Dat_Moi_Truong.bat" de tu dong cai dat thu vien.
echo.
echo Chi tiet loi kiem tra thu vien:
python -c "import app_desktop"
echo.
pause
exit /b 1
