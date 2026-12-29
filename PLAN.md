# PLAN.md — Nâng cấp toàn diện BHPP Report Auto (v2.0)

## 1. Mục tiêu & Phạm vi (Scope)
Nâng cấp ứng dụng **BHPP Report Auto (VNPD)** từ bản Portable Tkinter sang ứng dụng Windows Desktop hiện đại chuẩn **UI/UX Pro Max (`pywebview`)**, bổ sung nghiệp vụ Zalo 4.3, tinh gọn nghiệp vụ 3.4, hoàn thiện phân quyền quản trị 2 vai trò, đóng gói chuẩn `.exe` + Bộ cài Windows **Inno Setup 6**, ký số Authenticode SHA-256 và rà soát chống nhận nhầm virus (Kaspersky PDM / Windows Defender).

### Luồng người dùng & Tiêu chí nghiệm thu (Acceptance Criteria)
1. **Giao diện UI/UX Pro Max (`pywebview`):**
   - Giao diện App Shell (Sidebar điều hướng + Topbar + Dashboard KPI & bảng lọc thời gian thực + Panel chi tiết CV1–CV4 + Drawer/Panel Nhật ký trực tiếp) tuân thủ [MASTER.md](design-system/bhpp-report-auto/MASTER.md) & [tokens.css](design-system/bhpp-report-auto/tokens.css).
   - 100% SVG icons (không dùng emoji làm icon), hỗ trợ chuyển Dark/Light mode đạt tương phản ≥ 4.5:1, chạy hoàn toàn offline (không phụ thuộc CDN).
   - Giữ nguyên 100% logic backend và toàn bộ các khối `@FIXED` trong `email_sender.py`, `nsmo_data_checker.py`, `nsmo_uploader.py`, `webform_filler.py`, `zalo_sender.py`, `scheduler_service.py`.
2. **Xóa Công việc 3.4:**
   - Loại bỏ hoàn toàn `cv3_4` khỏi Dashboard, Tab CV3, `config.json`, `scheduler_service.py`, `webform_filler.py` và bộ cảnh báo trước giờ chạy. CV3 chỉ còn đúng 3 công việc (3.1, 3.2, 3.3).
3. **Thêm Công việc 4.3 (Gửi file Excel chốt công tơ qua Zalo):**
   - Xuất Google Sheet ID `1wA8Wg7HneXY3_vtm866-35tST2sXwQWLLogqiYeZUVU` thành file `.xlsx` **giữ nguyên tên file gốc trên Google Drive**.
   - Nội dung tin nhắn: `"Kính gửi anh sản lượng chốt công tơ cuối ngày dd/mm/yyyy"` với `dd/mm/yyyy` cố định là **ngày hôm qua** (`dd-1/mm/yyyy`), lịch mặc định `00:05` (tùy chỉnh được giờ chạy & danh sách người/nhóm nhận).
   - Hỗ trợ gửi cả **file `.xlsx` đính kèm + tin nhắn văn bản** trên cả 3 chế độ (`hybrid_web_first`, `zalo_web`, `zalo_pc`) và có nút Kiểm tra / Chạy thử xem trước trên GUI.
4. **Hoàn thiện Quản trị hệ thống (2 vai trò `Admin` & `Operater`):**
   - Xóa hoàn toàn vai trò `User`.
   - Mật khẩu lưu dạng **PBKDF2-HMAC-SHA256 + salt** trong cấu hình ứng dụng (tự động migrate từ mặc định lần đầu, không lưu plaintext trong mã nguồn).
   - **Admin:** Toàn quyền cấu hình hệ thống, nạp/kiểm tra `credentials.json`, bật/tắt Hành vi ứng dụng, đổi mật khẩu cho `Admin` và `Operater`, toàn quyền CV1–CV4.
   - **Operater:** Được cấu hình & vận hành đầy đủ CV1–CV4 (lịch, nguồn file, người nhận, ô nhập tay, chạy kiểm tra/gửi); **khóa** mục Khóa Drive API, Hành vi ứng dụng và Quản lý tài khoản/đổi mật khẩu.
5. **Đóng gói `.exe` + Bộ cài Windows (chuyển từ Portable):**
   - Tách rõ thư mục cài đặt (Read-only, VD `%LOCALAPPDATA%\Programs\BHPPReportAuto` hoặc `C:\Program Files\...`) và thư mục dữ liệu runtime (`%LOCALAPPDATA%\BHPPReportAuto\` chứa `config.json`, `credentials.json`, `logs/`, `temp_uploads/`, `browser_profile*`), tự động migrate cấu hình cũ nếu chạy từ bản cũ.
   - Đóng gói PyInstaller `--onedir --noupx` + gắn PE Version Info (`VSVersionInfo`) + `app_icon.ico`, loại bỏ thư viện nặng dư thừa (`pandas`/`numpy`/`scipy`/`matplotlib`).
   - Biên dịch bộ cài Windows chuẩn bằng **Inno Setup 6** (`ISCC.exe`) có tùy chọn Desktop icon, Autostart (`Flags: unchecked`), Uninstaller sạch, `CloseApplications=yes`.
6. **Rà soát bảo mật & Chống nhận nhầm Kaspersky / Defender:**
   - Tái sử dụng chứng chỉ nội bộ hiện có trên máy (`ThuyDienDaiNinh Internal CodeSigning`, Thumbprint `98E047EB51BCF832727D41B57FE70EA6B21ED27D`) ký SHA-256 Authenticode + RFC 3161 Timestamp cho cả `BHPPReportAuto.exe` và `BHPPReportAuto_Setup_v2.0.0.exe`.
   - Xuất file `.cer` công khai + `certs/Install_Internal_Cert.bat` cho máy cài đặt.
   - Kiểm định chữ ký số (`Get-AuthenticodeSignature`), quét Windows Defender (`MpCmdRun.exe`), và lập báo cáo rà soát Anti-AV (Kaspersky PDM) trong `docs/SECURITY_AV_AUDIT.md`.

---

## 2. Ràng buộc kỹ thuật (Technical Constraints — Desktop App)
- **Ngôn ngữ & UI Stack:** Python `3.12.10` + `pywebview` (Edge WebView2) + HTML5/CSS3/Vanilla JS nội tuyến hoàn toàn offline theo Design Tokens trong `design-system/bhpp-report-auto/`.
- **Quản lý đường dẫn & Cô lập dữ liệu:** Dùng `pathlib.Path` qua module dùng chung `app_paths.py`:
  - `APP_DIR`: thư mục chứa binary/code (`sys._MEIPASS` / `sys.executable` khi frozen).
  - `DATA_DIR`: `%LOCALAPPDATA%\BHPPReportAuto\` khi chạy bản cài đặt (fallback về thư mục dự án khi chạy dev mode qua cờ `--portable` hoặc chưa cài đặt).
  - Ghi `config.json` và `task_execution_status.json` bằng **Atomic File Write** (`.tmp` → kiểm tra JSON hợp lệ → `os.replace`) với `encoding="utf-8-sig"` / `utf-8`.
- **Đa luồng & Ổn định:** Toàn bộ tác vụ Playwright, Google Drive API, kiểm tra Excel, gửi Zalo chạy trên Background Worker Thread; bọc `try-except-finally` có timeout ≤ 15s cho I/O cục bộ/API, không chặn UI thread, đóng sạch Tray/Scheduler/Webview khi thoát (không lạm dụng `os._exit` trước khi dọn tài nguyên).
- **Chống hồi quy (`@FIXED`):** Giữ nguyên toàn bộ 12 vùng khóa `@FIXED` trong [GEMINI.md](GEMINI.md). Xóa `pandas` khỏi `email_sender.py` (không chạm khối `@FIXED`).
- **Đóng gói & Anti-AV (Global Rule #6 + `windows-desktop-packaging`):**
  - Bắt buộc `--onedir` + `--noupx` + `VSVersionInfo` + `app_icon.ico`.
  - Cấm spawn PowerShell ẩn, cấm `taskkill /F`, Autostart registry chỉ bật khi Admin gạt công tắc (hoặc người dùng tích chọn opt-in trong Inno Setup 6).
  - Ký Authenticode SHA-256 + RFC 3161 Timestamp bằng chứng chỉ CNG Thumbprint `98E047EB51BCF832727D41B57FE70EA6B21ED27D`.

---

## 3. Cấu trúc thư mục & File tác động

```text
auto_report_system/
├── PLAN.md                              # [Mới] Kế hoạch triển khai này
├── GEMINI.md                            # [Cập nhật nhẹ] Cập nhật kiến trúc v2.0, giữ nguyên toàn bộ mục Lỗi đã khóa
├── .gitignore                           # [Mới/Cập nhật] Chặn secrets, *.pfx/*.key, dist/, build/, dist_installer/, logs/, browser_profile*
├── app_paths.py                         # [Mới] Chuẩn hóa APP_DIR / DATA_DIR (%LOCALAPPDATA%\BHPPReportAuto), atomic JSON write, migrate từ bản cũ
├── auth_manager.py                      # [Mới] Quản lý xác thực 2 vai trò Admin/Operater (PBKDF2-HMAC-SHA256 + salt, đổi mật khẩu)
├── app_desktop.py                       # [Mới] Điểm vào chính pywebview + JS-Python Bridge API + System Tray + Scheduler + Single Instance Mutex + Cảnh báo trước giờ
├── ui/                                  # [Mới] Giao diện UI/UX Pro Max (100% offline, không CDN)
│   ├── index.html                       # App Shell: Login overlay, Sidebar, Dashboard, CV1-4, Quản trị hệ thống, Log drawer, Modal cảnh báo
│   ├── styles.css                       # Design tokens từ tokens.css, Dark/Light themes, responsive table/forms/toasts
│   ├── icons.js                         # Bộ SVG icons chuẩn Lucide (không emoji)
│   └── app.js                           # State management, gọi window.pywebview.api.*, realtime polling, RBAC UI enforcement
├── email_sender.py                      # [Sửa nhẹ] Bỏ import pandas không cần thiết; dùng DATA_DIR từ app_paths
├── nsmo_data_checker.py                 # [Sửa nhẹ] Hỗ trợ xuất/lấy tên gốc Google Sheet cho CV4.3; dùng DATA_DIR
├── nsmo_uploader.py                     # [Sửa nhẹ] Dùng DATA_DIR cho browser_profile & screenshots (giữ nguyên @FIXED)
├── webform_filler.py                    # [Sửa] Xóa mọi tham chiếu cv3_4; dùng DATA_DIR (giữ nguyên @FIXED)
├── zalo_sender.py                       # [Sửa] Thêm nghiệp vụ CV4.3 (tải Excel từ Google Sheet ID giữ nguyên tên gốc + gửi file đính kèm + text qua Zalo Web & Zalo PC); dùng DATA_DIR (giữ nguyên @FIXED)
├── scheduler_service.py                 # [Sửa] Xóa cv3_4, thêm cv4/gui_san_luong (4.3), dùng app_paths & atomic write (giữ nguyên @FIXED)
├── config.json                          # [Sửa] Xóa cv3_4, thêm cv4.tasks.chot_cong_to (4.3), bỏ đường dẫn cứng E:/auto_report_system, bỏ role User
├── requirements.txt                     # [Sửa] Thêm pywebview, loại bỏ pandas không dùng
├── Mo_Bang_Dieu_Khien.bat               # [Sửa] Trỏ khởi chạy app_desktop.py
├── Chay_Thu_Nghiem.bat                  # [Sửa] Sửa lệnh gọi hợp lệ qua scheduler_service.py (bỏ test_send.py không tồn tại)
├── packaging/                           # [Mới] Đóng gói & Ký số Windows
│   ├── bhpp_report_auto.spec            # PyInstaller --onedir --noupx, excludes nặng, bundle ui/ + app_icon.ico + app_logo.png
│   ├── version_info.py                  # PE Version Info (VSVersionInfo) cho BHPPReportAuto.exe
│   ├── installer.iss                    # Inno Setup 6 script (tùy chọn Desktop icon, Autostart unchecked, CloseApplications=yes)
│   ├── sign_tool.ps1                    # Ký Authenticode SHA-256 + RFC 3161 Timestamp + Verify + MpCmdRun Defender scan
│   └── build_release.ps1                # Script 1 lệnh: PyInstaller -> Sign .exe -> ISCC -> Sign Setup.exe -> Verify & Defender Scan
├── certs/                               # [Mới] Chứng chỉ công khai phân phối nội bộ (KHÔNG chứa private key)
│   ├── ThuyDienDaiNinh_CodeSigning.cer  # Xuất từ Cert:\CurrentUser\My (Thumbprint 98E047EB...)
│   ├── cert_info.json                   # Metadata thumbprint/subject/notAfter
│   └── Install_Internal_Cert.bat        # Script cài 1 lần vào LocalMachine\Root & TrustedPublisher
└── docs/
    └── SECURITY_AV_AUDIT.md             # [Mới] Báo cáo rà soát bảo mật & chống nhận nhầm Kaspersky PDM / Defender
```

---

## 4. Kế hoạch triển khai (Checklist)

- [x] **Task 1 — Hạ tầng đường dẫn, lưu trữ an toàn & xác thực 2 vai trò (`app_paths.py`, `auth_manager.py`):**
  - *Input:* `config.json`, yêu cầu AppData isolation & phân quyền `Admin` / `Operater`.
  - *Action:* Tạo `app_paths.py` (xác định `APP_DIR`/`DATA_DIR` `%LOCALAPPDATA%\BHPPReportAuto`, atomic JSON read/write, tự migrate file từ thư mục cũ nếu lần đầu mở bản cài đặt) và `auth_manager.py` (xác thực 2 vai trò `Admin`/`Operater` với PBKDF2-HMAC-SHA256 + salt, đổi mật khẩu, bỏ hoàn toàn vai trò `User`).
  - *Done Criteria:* Unit test xác thực đúng/sai mật khẩu, đổi mật khẩu, atomic write và migrate config chạy pass 100%.

- [x] **Task 2 — Cập nhật Backend: Xóa CV3.4, thêm CV4.3 & bỏ phụ thuộc `pandas`:**
  - *Input:* `webform_filler.py`, `zalo_sender.py`, `scheduler_service.py`, `email_sender.py`, `nsmo_data_checker.py`, `nsmo_uploader.py`, `config.json`.
  - *Action:*
    1. Xóa toàn bộ cấu hình & nhánh xử lý `cv3_4` ở `webform_filler.py`, `scheduler_service.py`, `config.json`.
    2. Bổ sung `chot_cong_to` (Công việc 4.3) vào `zalo_sender.py`, `scheduler_service.py`, `config.json`: tải Google Sheet ID `1wA8Wg7HneXY3_vtm866-35tST2sXwQWLLogqiYeZUVU` sang `.xlsx` giữ nguyên tên file gốc, ghép nội dung `"Kính gửi anh sản lượng chốt công tơ cuối ngày {dd/mm/yyyy_yesterday}"` (lịch mặc định `00:05`), hỗ trợ gửi file đính kèm + văn bản qua cả Zalo Web (`input[type="file"]`) và Zalo PC (Clipboard `CF_HDROP` file + dán + gửi text).
    3. Xóa `import pandas` không cần thiết trong `email_sender.py`; cập nhật đường dẫn động dùng `app_paths.py` ở các module; giữ nguyên 100% các vùng `@FIXED`.
  - *Done Criteria:* Test tải & xuất đúng tên file gốc của Google Sheet 4.3 + tạo đúng nội dung ngày hôm qua; kiểm tra không còn tham chiếu `cv3_4`; import sạch toàn bộ backend không cần `pandas`.

- [x] **Task 3 — Xây dựng giao diện UI/UX Pro Max (`ui/` + `app_desktop.py`):**
  - *Input:* `design-system/bhpp-report-auto/MASTER.md`, `tokens.css`, toàn bộ chức năng của `gui_manager.py`.
  - *Action:*
    1. Xây dựng `ui/index.html`, `ui/styles.css`, `ui/icons.js`, `ui/app.js` theo mẫu App Shell (Sidebar 6 mục: Dashboard, CV1 Email, CV2 NSMO, CV3 Web Form 3.1–3.3, CV4 Zalo 4.1–4.3, Quản trị hệ thống) + thanh Nhật ký trực tiếp + Dark/Light toggle + Modal cảnh báo nhấp nháy vàng trước giờ chạy + Màn hình đăng nhập 2 vai trò `Admin`/`Operater`.
    2. Xây dựng `app_desktop.py` tích hợp `pywebview` API Bridge, bộ lập lịch nhúng, System Tray (`pystray`), Single Instance Mutex, cảnh báo trước giờ (đã sửa đúng tên CV3.1–3.3 và thêm CV4.3), Windows Autostart opt-in, và cưỡng chế phân quyền RBAC ở cả backend API lẫn UI.
    3. Cập nhật `Mo_Bang_Dieu_Khien.bat`, `Chay_Thu_Nghiem.bat`, `requirements.txt`.
  - *Done Criteria:* Khởi chạy `python app_desktop.py` mở mượt cửa sổ WebView2, đăng nhập `Admin` & `Operater` phân quyền chính xác, đổi mật khẩu hoạt động, Dashboard cập nhật realtime, kiểm tra số liệu CV1–CV4 (gồm 4.3) chạy trên worker thread không đơ UI.

- [x] **Task 4 — Đóng gói `.exe`, Bộ cài Inno Setup 6 & Ký số Authenticode SHA-256:**
  - *Input:* `windows-desktop-packaging` skill templates, chứng chỉ CNG Thumbprint `98E047EB51BCF832727D41B57FE70EA6B21ED27D`, `ISCC.exe`.
  - *Action:*
    1. Tạo `packaging/version_info.py`, `packaging/bhpp_report_auto.spec` (`--onedir`, `--noupx`, exclude `pandas`/`numpy`/`matplotlib`/`scipy`), `packaging/installer.iss`, `packaging/sign_tool.ps1`, `packaging/build_release.ps1`.
    2. Xuất chứng chỉ công khai sang `certs/ThuyDienDaiNinh_CodeSigning.cer`, `certs/cert_info.json`, `certs/Install_Internal_Cert.bat`.
    3. Cập nhật `.gitignore` chặn sạch secrets & build artifacts.
    4. Chạy full build: PyInstaller → Ký `BHPPReportAuto.exe` → Biên dịch `ISCC.exe` → Ký `BHPPReportAuto_Setup_v2.0.0.exe`.
  - *Done Criteria:* Tạo thành công `dist/BHPPReportAuto/BHPPReportAuto.exe` và `dist_installer/BHPPReportAuto_Setup_v2.0.0.exe`; `Get-AuthenticodeSignature` xác nhận đúng Thumbprint + RFC 3161 Timestamp cho cả 2 file.

- [x] **Task 5 — Rà soát Bảo mật & Chống nhận nhầm Kaspersky PDM / Defender:**
  - *Input:* Toàn bộ mã nguồn, binary đã đóng gói, bộ cài đã ký số.
  - *Action:*
    1. Rà soát tĩnh toàn bộ mã nguồn chống các hành vi heuristic Kaspersky PDM (PowerShell ẩn, `taskkill /F`, ghi Registry ngoài ý muốn, thực thi `%TEMP%`, đóng gói packer/UPX, `keybd_event` trong Zalo PC vs ưu tiên Zalo Web).
    2. Rà soát không còn mật khẩu hardcode hoặc đường dẫn tuyệt đối ổ đĩa chung trong mã nguồn/bộ cài; đảm bảo bộ cài không đóng gói kèm `credentials.json` hay mật khẩu sản xuất.
    3. Chạy quét cục bộ Windows Defender (`MpCmdRun.exe`) trên `BHPPReportAuto.exe` và `BHPPReportAuto_Setup_v2.0.0.exe`.
    4. Viết báo cáo chi tiết + hướng dẫn cài `.cer` nội bộ và xử lý False Positive (Kaspersky OpenTIP) vào `docs/SECURITY_AV_AUDIT.md`.
  - *Done Criteria:* Quét Defender sạch (0 threats), chữ ký số hợp lệ, báo cáo `docs/SECURITY_AV_AUDIT.md` liệt kê rõ từng hạng mục kiểm tra và khuyến nghị vận hành với Kaspersky.

- [x] **Task 6 — Nghiệm thu & Bàn giao:**
  - *Action:* Chạy kiểm thử tổng thể theo toàn bộ Acceptance Criteria (mở bản `.exe` đã đóng gói, test đăng nhập Admin/Operater, đổi mật khẩu, Dashboard, CV3 chỉ còn 3.1–3.3, kiểm tra CV4.3 tải Google Sheet giữ tên gốc + sinh tin nhắn ngày hôm qua, verify chữ ký bộ cài), rà soát không lộ secret/API key trong git, đối chiếu [GEMINI.md](GEMINI.md) và gợi ý người dùng chạy `/push` lên GitHub.

---

## 5. Rủi ro & Phòng tránh

| Rủi ro | Ảnh hưởng | Biện pháp phòng tránh |
| :--- | :--- | :--- |
| **Kaspersky PDM gắn cờ hành vi giả lập phím (`keybd_event` / `SetForegroundWindow`) của Zalo PC** | Có thể bật cảnh báo PDM khi chạy chế độ `zalo_pc` | Ký số SHA-256 + Timestamp, dùng `--onedir --noupx`, cài `.cer` nội bộ 1 lần, khuyến nghị ưu tiên chế độ `hybrid_web_first` / `zalo_web` (không dùng `keybd_event`), chỉ gọi Win32 khi dùng Zalo PC và ghi rõ trong báo cáo rà soát. |
| **Gửi file `.xlsx` đính kèm qua Zalo PC** | Ctrl+V văn bản không dán được file đính kèm | Với Zalo Web: nạp trực tiếp qua `input[type="file"]` rồi gửi text. Với Zalo PC: nạp đường dẫn file vào Windows Clipboard dạng `CF_HDROP` (`DROPFILES` struct qua `win32clipboard`/`ctypes`) để Ctrl+V gửi file tự nhiên, sau đó dán text và Enter. |
| **Playwright Chromium trên máy cài bộ cài mới** | Bản `.exe` mở Chrome thất bại nếu máy chưa có Chrome/Chromium | Cấu hình sẵn dùng trình duyệt hệ thống (`channel="chrome"`, fallback `channel="msedge"` có sẵn trên mọi Windows 10/11) nên không cần tải thêm 150MB Chromium khi cài đặt. |
| **Mất cấu hình cũ khi chuyển từ Portable sang bản cài đặt** | Người dùng phải nhập lại URL/lịch/tài khoản | `app_paths.py` tự động dò và copy 1 lần `config.json` / `credentials.json` từ thư mục cũ (nếu có) sang `%LOCALAPPDATA%\BHPPReportAuto\`, kèm chức năng Export/Import cấu hình trong Tab Quản trị. |
| **Hồi quy các lỗi đã khóa `@FIXED`** | Tái phát lỗi DNS NSMO, timeout `networkidle`, OWA Modern, Trạm điện B61/B62 | Giữ nguyên 100% logic các hàm `@FIXED` trong các module backend; chỉ wrap gọi từ `app_desktop.py` (pywebview bridge). |

---

## Trạng thái bàn giao phiên gần nhất (2026-12-29)
- **Đã hoàn thành:** Nâng cấp trọn bộ lên **v2.0.3** (`pywebview` UI/UX Pro Max, bỏ CV3.4, ẩn CV1.3 giữ nguyên cấu hình, thêm CV4.3 gửi file Excel chốt công tơ qua Zalo PC, tinh gọn CV4 chỉ dùng Zalo PC, hoàn thiện quản trị 2 vai trò Admin/Operater PBKDF2, tích hợp In-Place Auto-Updater qua GitHub Releases, đóng gói Inno Setup 6 cài mặc định tại `C:\BHPPReportAuto` ký số SHA-256 + DigiCert Timestamp, và sửa triệt để lỗi treo khởi động `pywebview 6.x`).
- **GitHub & Phát hành:** Kho Public https://github.com/thanhbb86/Auto_Report_System (nhánh `main`, commit `4d64b80`) — Release mới nhất: https://github.com/thanhbb86/Auto_Report_System/releases/tag/v2.0.3 (`OK=True`, không cần Token).
- **Kiểm định thực tế:** `inject_pywebview` `0.05ms`, cửa sổ WebView2 nạp trong `0.89s`, chạy mượt trên máy đang bật Kaspersky (0 cảnh báo/cách ly), kiểm định bảo mật lưu tại `docs/SECURITY_AV_AUDIT.md`.
- **Tồn đọng:** Không có lỗi chặn; bản cài đặt trên `C:\BHPPReportAuto` sẵn sàng cập nhật 1-click lên `v2.0.3` (hoặc cài qua `dist_installer/BHPPReportAuto_Setup_v2.0.3.exe`).
- **Bước tiếp theo ưu tiên:** Người dùng nghiệm thu vận hành thực tế `v2.0.3` trên `C:\BHPPReportAuto` (đặc biệt CV4.3 gửi file Excel qua Zalo PC) hoặc yêu cầu bổ sung tính năng mới.
