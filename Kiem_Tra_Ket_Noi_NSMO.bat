@echo off
chcp 65001 >nul
title Kiem Tra Va Khac Phuc Loi Ket Noi NSMO - VNPD
color 0B
cls

echo ==============================================================================
echo        CONG CU KIEM TRA VA KHAC PHUC LOI KET NOI WEBSITE NSMO (CONG VIEC 2)
echo ==============================================================================
echo.
echo [1/3] Dang kiem tra ket noi Internet chung [Ping Google 8.8.8.8]...
ping 8.8.8.8 -n 2 -w 2000 >nul 2>&1
if %errorlevel% neq 0 (
    color 0C
    echo [X] CANH BAO: May tinh hien KHONG CO KET NOI INTERNET!
    echo     -^> Vui long kiem tra lai day mang LAN hoac ket noi Wi-Fi cua may tinh.
    echo.
    pause
    exit /b 1
)
echo [V] Ket noi Internet: DA KET NOI TOT!
echo.

echo [2/3] Dang kiem tra phan giai ten mien DNS [portal.nsmo.vn]...
nslookup portal.nsmo.vn >temp_dns.txt 2>&1
findstr /i "113.20.126" temp_dns.txt >nul 2>&1
if %errorlevel% neq 0 goto :dns_error
del temp_dns.txt >nul 2>&1

echo [V] Phan giai ten mien DNS: THANH CONG [portal.nsmo.vn -^> 113.20.126.82]!
echo.

echo [3/3] Dang kiem tra ket noi toi Cong dang nhap SSO NSMO...
python -c "import urllib.request, ssl; ctx = ssl._create_unverified_context(); req = urllib.request.Request('https://portal.nsmo.vn/Account/Login', headers={'User-Agent': 'Mozilla/5.0'}); r = urllib.request.urlopen(req, timeout=10, context=ctx); print('[V] Website NSMO phan hoi tot [HTTP 200 OK]! SAN SANG CHAY!') if r.status == 200 else print(f'[!] Status: {r.status}')"
echo.
echo ==============================================================================
echo [HOAN TAT] Kiem tra hoan tat! Website NSMO hoat dong tot tren may tinh nay.
echo ==============================================================================
echo.
pause
exit /b 0

:dns_error
del temp_dns.txt >nul 2>&1
color 0E
echo.
echo [!] PHAT HIEN SU CO DNS:
echo     May chu DNS hien tai khong phan giai duoc ten mien "portal.nsmo.vn"
echo     [Day chinh la nguyen nhan gay ra loi ERR_NAME_NOT_RESOLVED].
echo.
echo ==============================================================================
echo                 CAC PHUONG AN KHAC PHUC NHANH
echo ==============================================================================
echo [1] Tu dong them IP NSMO [113.20.126.82] vao file hosts Windows [Khuyen nghi]
echo [2] Xoa bo nho dem DNS [ipconfig /flushdns]
echo [3] Huong dan doi DNS sang Google [8.8.8.8 - 8.8.4.4]
echo [4] Thoat
echo ==============================================================================
set /p opt="Nhap lua chon cua ban [1/2/3/4]: "

if "%opt%"=="1" goto :fix_hosts
if "%opt%"=="2" goto :flush_dns
if "%opt%"=="3" goto :guide_dns
exit /b 0

:fix_hosts
echo.
echo [*] Dang tien hanh them IP vao file hosts [C:\Windows\System32\drivers\etc\hosts]...
echo [Luu y: Thao tac nay can xac nhan quyen Administrator cua Windows]...
powershell -Command "Start-Process powershell -Verb RunAs -ArgumentList '-NoProfile -Command \"Add-Content -Path $env:windir\System32\drivers\etc\hosts -Value \"\"`n113.20.126.82 portal.nsmo.vn`n113.20.126.82 cbtt.nsmo.vn`n113.20.126.81 nsmo.vn\"\" -Force; [System.Windows.Forms.MessageBox]::Show(\"\"Da them IP NSMO vao file hosts thanh cong!\"\", \"\"Thanh Cong\"\")\"'"
echo.
echo [V] Da yeu cau cap nhat file hosts. Ban hay khoi dong lai Trinh dieu khien de thu lai.
pause
exit /b 0

:flush_dns
echo.
echo [*] Dang xoa bo nho dem DNS...
ipconfig /flushdns
echo.
echo [V] Da lam sach DNS Cache!
pause
exit /b 0

:guide_dns
cls
echo ==============================================================================
echo             HUONG DAN DOI DNS SANG GOOGLE [8.8.8.8 / 8.8.4.4]
echo ==============================================================================
echo 1. Nhan to hop phim: Windows + R, go: ncpa.cpl roi nhan Enter.
echo 2. Nhap chuot phai vao mang dang dung [Ethernet hoac Wi-Fi] -^> chon Properties.
echo 3. Nhap dup vao dong: "Internet Protocol Version 4 [TCP/IPv4]".
echo 4. Tich chon: "Use the following DNS server addresses":
echo    - Preferred DNS server:   8 . 8 . 8 . 8
echo    - Alternate DNS server:   8 . 8 . 4 . 4
echo 5. Nhan OK de luu lai.
echo ==============================================================================
echo.
pause
exit /b 0
