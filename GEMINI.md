# Project Rules: BHPP Report Auto (VNPD)

## 1. Tech Stack & Architecture
- Type: Windows Desktop App | Stack: Python 3.12, `pywebview` 6.x (Edge WebView2), HTML5/CSS3/Vanilla JS (offline), Playwright, `openpyxl`, Google Drive API v3, `schedule`, `pystray`, `pywin32`.
- Core flow: `app_desktop.py` làm host WebView2 + JS-Python Bridge (`DesktopAPI`), chạy lập lịch nền & worker thread cho 4 nhóm công việc (CV1 Email OWA, CV2 NSMO, CV3 3 Web Form thủy văn, CV4 Zalo PC 4.1/4.2/4.3) và In-Place Auto-Updater qua GitHub Releases (`thanhbb86/Auto_Report_System`).

## 2. Core Directory Map
- `app_desktop.py`, `ui/`: Điểm vào chính WebView2 và giao diện UI/UX Pro Max (100% SVG, Dark/Light).
- `app_paths.py`, `auth_manager.py`, `version.py`, `updater.py`: Cô lập dữ liệu `%LOCALAPPDATA%\BHPPReportAuto\`, Atomic JSON write, RBAC 2 vai trò (`Admin`/`Operater`, PBKDF2-SHA256) và Auto-Updater tại chỗ.
- `email_sender.py`, `nsmo_data_checker.py`, `nsmo_uploader.py`, `webform_filler.py`, `zalo_sender.py`, `scheduler_service.py`: Backend nghiệp vụ 4 công việc.
- `packaging/`, `certs/`, `release.ps1`: Đóng gói PyInstaller (`--onedir --noupx`), Inno Setup 6 (`C:\BHPPReportAuto`), ký số SHA-256 + RFC 3161 Timestamp (Thumbprint `98E047EB51BCF832727D41B57FE70EA6B21ED27D`).
- `docs/`: `LOCKED_BUGS.md`, `SECURITY_AV_AUDIT.md`.

## 3. Standard Commands (Dev / Test / Build)
- Dev: `python app_desktop.py`
- Syntax check: `python -m py_compile app_desktop.py updater.py version.py` & `node --check ui\app.js`
- Local build & sign: `powershell -NoProfile -ExecutionPolicy Bypass -File .\release.ps1 -Version "X.Y.Z" -Notes "..." -LocalOnly`
- Full GitHub Release: `powershell -NoProfile -ExecutionPolicy Bypass -File .\release.ps1 -Version "X.Y.Z" -Notes "..."`

## 4. App-Specific Conventions & Constraints
- CV1.3 (`bao_cao_3`) đặt `"hidden": true` (ẩn trên UI/lập lịch, **không xóa** khỏi config); CV3 chỉ gồm 3.1–3.3 (đã xóa 3.4); CV4 chỉ dùng **Zalo PC (`Zalo.exe`)**, gồm 4.1, 4.2 và 4.3 (`chot_cong_to`, Google Sheet `1wA8Wg7HneXY3_vtm866-35tST2sXwQWLLogqiYeZUVU`, giữ tên file gốc + ngày hôm qua).
- Quản trị chỉ có 2 vai trò `Admin` & `Operater` (không có `User`); dữ liệu nhạy cảm (`config.json`, `credentials.json`, `*.pfx`, `*.key`) tuyệt đối không commit và không đóng gói vào `.exe`/`Setup.exe`.
- Không dùng `pandas`/`numpy`/`tkinter` trong bundle; bộ cài Inno Setup 6 cài mặc định tại `C:\BHPPReportAuto`, Autostart mặc định bỏ tích (`Flags: unchecked`).
- **Quy tắc đóng gói & xuất bản (chỉ 1 file `.exe`, không bản portable):** Từ nay khi sửa code chỉ chỉnh sửa mã nguồn và xuất duy nhất **1 file cài đặt `.exe`** (`BHPPReportAuto_Setup_vX.Y.Z.exe` biên dịch bằng Inno Setup 6 từ build tạm PyInstaller `--onedir --noupx` đã ký số SHA-256). **Không xuất/không giữ lại bản portable** (`dist/`, thư mục chạy rời, file build tạm `build/`) sau khi build để tránh làm nặng dự án.

## 5. Sensitive Areas & Locked Bugs
- **TUYỆT ĐỐI KHÔNG gắn thuộc tính public (không có dấu `_`) chứa `webview.Window` hay `pystray.Icon` lên `DesktopAPI`** (sẽ gây deadlock `pywebview 6.x` lúc khởi động).
- **Bảo toàn toàn bộ các khối `@FIXED`** trong `app_desktop.py`, `email_sender.py`, `nsmo_data_checker.py`, `nsmo_uploader.py`, `webform_filler.py`, `zalo_sender.py`, `scheduler_service.py`.
- Danh sách đầy đủ toàn bộ lỗi đã khóa: bắt buộc đọc `docs/LOCKED_BUGS.md` trước khi sửa các module liên quan.
