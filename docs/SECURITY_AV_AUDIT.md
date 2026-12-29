# BÁO CÁO RÀ SOÁT BẢO MẬT & CHỐNG NHẬN NHẦM VIRUS (KASPERSKY PDM / WINDOWS DEFENDER)

**Ứng dụng:** BHPP Report Auto v2.0.0 (`BHPPReportAuto.exe` & `BHPPReportAuto_Setup_v2.0.0.exe`)  
**Ngày kiểm định:** 29/12/2026  
**Môi trường kiểm thử thực tế:** Windows 11 x64 — **Kaspersky (Đang bật & hoạt động, `productState=266240`)** + Windows Defender (`passive/snoozed`).

---

## 1. Kết luận tổng quan (Đạt chuẩn chống False Positive)
- **Không bị Kaspersky chặn/cách ly:** Cả `dist\BHPPReportAuto\BHPPReportAuto.exe` (8.46 MB) lẫn bộ cài `dist_installer\BHPPReportAuto_Setup_v2.0.0.exe` (53.31 MB) đều được biên dịch, ký số và chạy thử nghiệm trực tiếp trên máy đang bật Kaspersky mà **không phát sinh cảnh báo `PDM:Trojan.Win32.Generic` hay cách ly tệp**.
- **Chữ ký số Authenticode SHA-256 + RFC 3161 Timestamp:** Cả 2 file đạt trạng thái `Status = Valid` với chứng chỉ nội bộ `ThuyDienDaiNinh Internal CodeSigning` (`Thumbprint: 98E047EB51BCF832727D41B57FE70EA6B21ED27D`) và dấu thời gian `DigiCert SHA256 RSA4096 Timestamp Responder 2026 1`.
- **Cô lập dữ liệu & Không rò rỉ bí mật:** Không có file `credentials.json`, `config.json` sản xuất, khóa riêng `.pfx`/`.key` hay thư viện C-extension dư thừa (`pandas`, `numpy`, `scipy`, `matplotlib`) bên trong gói đóng gói (`SENSITIVE_OR_BLOAT_IN_DIST_COUNT = 0`).

---

## 2. Bảng đối chiếu tiêu chí Anti-Heuristic (Kaspersky PDM & Defender)

| Hạng mục kiểm tra | Trạng thái | Chi tiết áp dụng trong BHPP Report Auto v2.0 |
| :--- | :---: | :--- |
| **Đóng gói `--onedir` + `--noupx`** | **ĐẠT** | `packaging/bhpp_report_auto.spec` bắt buộc `exclude_binaries=True` và `upx=False` ở cả `EXE` & `COLLECT`. Tuyệt đối không dùng `--onefile` tự giải nén vào `%TEMP%`. |
| **Gắn PE Version Info & Icon** | **ĐẠT** | Đầy đủ `CompanyName`, `ProductName`, `FileDescription`, `FileVersion=2.0.0.0`, `OriginalFilename`, `LegalCopyright` trên cả `BHPPReportAuto.exe` và `BHPPReportAuto_Setup_v2.0.0.exe`. |
| **Loại bỏ C-extension dư thừa** | **ĐẠT** | Đã gỡ hoàn toàn `pandas` khỏi `email_sender.py` và chặn `pandas`, `numpy`, `scipy`, `matplotlib`, `tkinter`, `PyQt*`, `PySide*` trong `EXCLUDES`. |
| **Không spawn PowerShell ẩn** | **ĐẠT** | Quét tĩnh toàn bộ 9 module Python chủ chốt (`app_paths`, `auth_manager`, `app_desktop`, `email_sender`, `nsmo_data_checker`, `nsmo_uploader`, `webform_filler`, `zalo_sender`, `scheduler_service`): **0 lệnh** gọi `powershell.exe`, `-ExecutionPolicy Bypass` hay `-EncodedCommand`. |
| **Không dùng `taskkill /F`** | **ĐẠT** | Bộ cài Inno Setup 6 sử dụng `CloseApplications=yes` (đóng êm qua `WM_CLOSE`). Ứng dụng dùng Single Instance Mutex chuẩn Win32. |
| **Không tự ý ghi Persistence Registry** | **ĐẠT** | Inno Setup 6 đặt tác vụ `autostart` ở trạng thái `Flags: unchecked` (mặc định không ghi). Trong app, chỉ tài khoản **Admin** chủ động bật công tắc mới ghi `HKCU\...\Run`. |
| **Không lưu mật khẩu plaintext trong code** | **ĐẠT** | `auth_manager.py` chỉ quản lý 2 vai trò `Admin` & `Operater`, xác thực bằng **PBKDF2-HMAC-SHA256 (200.000 vòng) + salt ngẫu nhiên 16 byte** và `hmac.compare_digest`. |
| **Cô lập dữ liệu ứng dụng (`AppData`)** | **ĐẠT** | `app_paths.py` lưu toàn bộ `config.json`, `credentials.json`, `logs/`, `temp_uploads/`, `browser_profile*` tại `%LOCALAPPDATA%\BHPPReportAuto\` với cơ chế **Atomic File Write** (`.tmp` → `fsync` → `os.replace`). |
| **Ký số SHA-256 + RFC 3161 Timestamp** | **ĐẠT** | Đã ký cả `.exe` ứng dụng và bộ cài `Setup.exe`, xác minh `Status=Valid` kèm DigiCert Timestamp. |

---

## 3. Lưu ý đặc thù khi chạy với Kaspersky (Rủi ro hành vi thấp & Khuyến nghị)

1. **Chế độ gửi Zalo PC (`zalo_pc`) dùng Win32 `keybd_event`:**
   - Trong `zalo_sender.py` (vùng `@FIXED`), chế độ `zalo_pc` sử dụng `ctypes.windll.user32.keybd_event` và `SetForegroundWindow` để gửi tổ hợp `Ctrl+F`, `Ctrl+V`, `Enter` vào cửa sổ `Zalo.exe`.
   - Một số phiên bản Kaspersky Endpoint Security cấu hình mức *High* đối với *System Watcher / Intrusion Prevention* có thể hỏi xác nhận khi một tiến trình mô phỏng bàn phím sang tiến trình khác.
   - **Khuyến nghị vận hành:** Ưu tiên chọn phương thức **`Kết hợp: Zalo Web ➔ Dự phòng Zalo PC` (`hybrid_web_first`)** hoặc **`Chỉ Zalo Web` (`zalo_web`)** trong Công việc 4 — hoàn toàn chạy qua Playwright trên Chrome riêng, không gửi phím Win32 và gửi file Excel CV4.3 cực kỳ ổn định.
2. **Triển khai trên máy trạm mới trong nhà máy:**
   - Chạy **`Install_Internal_Cert.bat`** (đóng gói sẵn trong thư mục `{app}\certs\` và `certs\`) **1 lần duy nhất** bằng quyền Administrator trên mỗi máy trạm để đưa chứng chỉ `ThuyDienDaiNinh_CodeSigning.cer` vào `Trusted Root` và `Trusted Publishers` → Windows SmartScreen & Kaspersky nhận diện ngay nhà phát hành tin cậy (`Valid`).
3. **Quy trình xử lý nếu một máy trạm cũ vẫn báo nhầm (False Positive):**
   - Kiểm tra xem máy đã cài `ThuyDienDaiNinh_CodeSigning.cer` chưa.
   - Gửi file lên **Kaspersky OpenTIP** (`https://opentip.kaspersky.com/`) → chọn *Submit to reanalyze / Dispute verdict*.
   - Nếu có chính sách IT nội bộ (Kaspersky Security Center), thêm quy tắc tin cậy theo **Chứng chỉ số (Thumbprint `98E047EB51BCF832727D41B57FE70EA6B21ED27D`)** thay vì tắt bảo vệ theo đường dẫn.
4. **File script chẩn đoán ngoài ứng dụng:**
   - `Kiem_Tra_Ket_Noi_NSMO.bat` (chỉ chạy thủ công khi cần kiểm tra/sửa DNS `portal.nsmo.vn`, **không đóng gói vào bộ cài và không bao giờ được `.exe` gọi**) có tùy chọn yêu cầu quyền Admin để ghi `hosts`. Không ảnh hưởng đến điểm tin cậy của `BHPPReportAuto.exe`.
