# BHPP Report Auto v2.0 — Hệ Thống Tự Động Hóa Báo Cáo Vận Hành (VNPD)

Ứng dụng Windows Desktop tự động hóa 4 nhóm công việc báo cáo định kỳ cho **Nhà máy Thủy điện Bắc Bình (VNPD)**, xây dựng với giao diện **UI/UX Pro Max (`pywebview`)**, tích hợp **Tự động cập nhật tại chỗ (In-Place Auto-Updater)** qua GitHub Releases và đóng gói chuẩn chống nhận nhầm virus (Kaspersky PDM / Windows Defender).

## 1. Tính năng chính
- **Dashboard Tổng Quan thời gian thực:** Theo dõi 12 công việc / 24 khung giờ, lọc trạng thái, kiểm tra số liệu nhanh, bật/tắt tự động 2 cấp và cảnh báo nhấp nháy vàng trước giờ gửi.
- **Công việc 1 — Gửi Email Báo Cáo (OWA Chrome):** Tự tìm file từ Google Drive/cục bộ, kiểm tra Excel và gửi 3 báo cáo (`BCSX_NMD`, `SL NAM`, `Tình hình VH & Bản chào giá`), hỗ trợ song song OWA Modern & OWA Classic.
- **Công việc 2 — Upload Biểu Mẫu NSMO (`cbtt.nsmo.vn`):** Tự đăng nhập SSO (`portal.nsmo.vn`), tự động fallback DNS IP `113.20.126.82`, kiểm tra và công bố 3 biểu mẫu (`Thông tin thủy văn`, `BCSX Nhà máy điện`, `BCSX Trạm điện`).
- **Công việc 3 — Điền 3 Web Form Thủy Văn (01h / 07h / 13h / 19h):** Hồ thủy điện BCT (`hothuydien.atmt.gov.vn`), CSDL Thủy điện VN (`thuydienvietnam.vn`) và PMIS QLKT (`qlkt.vnpd.vn`).
- **Công việc 4 — Báo Cáo Zalo (4.1, 4.2 & 4.3):**
  - `4.1` (07:30 sáng) & `4.2` (16:30 chiều): Đọc sheet `data`, suy luận tổ máy H1/H2, hỗ trợ ô nhập tay ghi đè.
  - `4.3` (00:05 đầu ngày): Xuất Google Sheet chốt công tơ thành file `.xlsx` giữ nguyên tên gốc và gửi kèm nội dung `"Kính gửi anh sản lượng chốt công tơ cuối ngày dd/mm/yyyy"` (ngày hôm qua) qua Zalo Web / Zalo PC.
- **Quản Trị Hệ Thống (2 vai trò `Admin` & `Operater`):** Mật khẩu mã hóa **PBKDF2-HMAC-SHA256 + salt**, phân quyền chặt ở cả backend & UI, quản lý khóa Google Drive API, hành vi ứng dụng, sao lưu/khôi phục cấu hình.
- **Tự Động Cập Nhật Tại Chỗ (In-Place Auto-Updater):** Kiểm tra & cập nhật trực tiếp từ GitHub Releases (hỗ trợ cả Public/Private Repo + LAN/file `.zip`), xác minh `SHA-256`, tự rollback khi lỗi, **không cần gỡ bản cũ và giữ nguyên 100% dữ liệu tại `%LOCALAPPDATA%\BHPPReportAuto\`**.

## 2. Công nghệ sử dụng
- **UI Desktop:** Python 3.12 + `pywebview` (Edge WebView2) + HTML5 / CSS3 / Vanilla JS (100% offline, SVG icons, Dark/Light mode).
- **Tự động hóa & Dữ liệu:** `playwright`, `openpyxl`, `google-api-python-client`, `schedule`, `pystray`, `pywin32`.
- **Đóng gói & Ký số:** PyInstaller (`--onedir --noupx`, `VSVersionInfo`), Inno Setup 6 (`ISCC.exe`), Authenticode SHA-256 + RFC 3161 Timestamp.

## 3. Cấu trúc thư mục chính
```text
├── app_desktop.py          # Điểm vào chính pywebview + JS-Python API + Tray + Scheduler
├── app_paths.py            # Cô lập dữ liệu (%LOCALAPPDATA%\BHPPReportAuto) & Atomic JSON write
├── auth_manager.py         # Xác thực 2 vai trò Admin / Operater (PBKDF2-HMAC-SHA256)
├── version.py              # Phiên bản & đọc build_meta.json
├── updater.py              # In-Place Auto-Updater (GitHub Releases / LAN / ZIP + SHA-256 + Rollback)
├── ui/                     # Giao diện UI/UX Pro Max (index.html, styles.css, icons.js, app.js)
├── email_sender.py         # Công việc 1 (OWA Chrome)
├── nsmo_data_checker.py    # Lõi tải Google Drive & kiểm tra Excel
├── nsmo_uploader.py        # Công việc 2 (NSMO)
├── webform_filler.py       # Công việc 3 (3 Web Form Thủy văn)
├── zalo_sender.py          # Công việc 4 (Zalo 4.1, 4.2 & 4.3 Excel)
├── scheduler_service.py    # Bộ lập lịch chạy độc lập / CLI
├── packaging/              # PyInstaller spec, Inno Setup 6 script, sign_tool.ps1, build_release.ps1
├── certs/                  # Chứng chỉ công khai (.cer) & Install_Internal_Cert.bat
├── docs/                   # Báo cáo kiểm định bảo mật & chống nhận nhầm Kaspersky
└── release.ps1             # Script 1 lệnh đóng gói, ký số & phát hành GitHub Release mới
```

## 4. Cài đặt & Phát hành phiên bản mới
- **Chạy từ mã nguồn (Dev):**
  ```powershell
  pip install -r requirements.txt
  python app_desktop.py
  ```
- **Cài đặt trên máy trạm (End-user):** Tải và chạy `BHPPReportAuto_Setup_vX.Y.Z.exe` từ mục **Releases**. (Tùy chọn: chạy `certs\Install_Internal_Cert.bat` 1 lần với quyền Admin để máy tin cậy chứng chỉ nội bộ).
- **Phát hành phiên bản cập nhật mới (Admin/Dev):**
  ```powershell
  .\release.ps1 -Version "2.0.1" -Notes "Mô tả nội dung cập nhật"
  ```
  Sau khi phát hành, các máy đang cài đặt chỉ cần vào **Quản Trị Hệ Thống → Kiểm tra bản mới → Cập nhật ngay & Khởi động lại**.
