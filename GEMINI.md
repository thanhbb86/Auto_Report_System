---
trigger: always_on
description: "Quy chuẩn toàn cục: Cô lập dữ liệu máy tính, chống sập ứng dụng và chống tái phát lỗi"
---

# 1. CÔ LẬP HỆ THỐNG VÀ BẢO VỆ DỮ LIỆU MÁY TÍNH (SANDBOX & SAFETY)
- **Giới hạn thư mục (Workspace Containment):** Tuyệt đối KHÔNG đọc, ghi, sửa đổi hoặc xóa bất kỳ file/thư mục nào nằm ngoài thư mục gốc của dự án hiện tại (Workspace Root).
- **Bảo vệ đường dẫn hệ thống:** Cấm truy cập hoặc can thiệp vào thư mục cá nhân (`Documents`, `Desktop`, `Downloads`), thư mục hệ điều hành (`C:\Windows`, `/System`, `/etc`), hoặc Registry/Keychain của máy tính trừ khi có yêu cầu rõ ràng bằng văn bản từ người dùng.
- **Lưu trữ cục bộ an toàn (App Data Isolation):** Khi viết code cho ứng dụng Desktop hoặc Mobile có thao tác lưu file, cấu hình hoặc database (SQLite, Hive, JSON, Cache, Logs), bắt buộc sử dụng API chuẩn của hệ điều hành để trỏ vào vùng Sandbox riêng của ứng dụng (như `AppData`, `ApplicationSupportDirectory`, `getApplicationDocumentsDirectory`) hoặc thư mục con nội bộ của dự án. Không dùng đường dẫn tuyệt đối (hardcoded paths) trỏ ra ổ đĩa chung.
- **Kiểm soát lệnh hệ thống (Terminal Safety):** Cấm tự ý thực thi các lệnh xóa hàng loạt (`rm -rf`, `del /f /s /q`, `Remove-Item -Recurse -Force`), lệnh thay đổi biến môi trường toàn cục (Global PATH), hoặc cài đặt phần mềm cấp hệ thống (`npm install -g`, `pip install` ngoài môi trường ảo `venv`) khi chưa được phép.

# 2. TIÊU CHUẨN ĐỘ ỔN ĐỊNH VÀ HIỆU NĂNG CỐT LÕI (STABILITY & SMOOTHNESS)
- **Xử lý ngoại lệ triệt để:** Mọi tác vụ I/O (đọc/ghi file, gọi API mạng, truy vấn Database, kết nối phần cứng) bắt buộc bọc trong khối `try-catch-finally`, có cơ chế `timeout` (tối đa 15 giây) và trả về trạng thái an toàn (fallback) khi lỗi, tuyệt đối không để văng ứng dụng (unhandled exception/crash).
- **Quản lý bộ nhớ (Zero Memory Leak):** Mọi biến lắng nghe sự kiện (`EventListeners`), luồng dữ liệu (`Streams`), bộ đếm thời gian (`Timers`), và kết nối cơ sở dữ liệu bắt buộc phải được đóng/hủy (`dispose`/`cancel`/`close`) ngay khi màn hình hoặc component bị hủy.
- **Bảo vệ luồng giao diện (Main/UI Thread Protection):** Tuyệt đối không thực hiện các vòng lặp nặng, giải mã JSON/Excel lớn, hoặc xử lý file đồng bộ (synchronous I/O) trên Main/UI Thread. Bắt buộc đẩy sang luồng phụ (Background Thread / Async Worker / Isolates).
- **Ghi file nguyên tử (Atomic File Write):** Khi lưu dữ liệu quan trọng xuống ổ cứng/bộ nhớ máy, phải ghi vào file tạm (`.tmp`) hoặc kiểm tra toàn vẹn dữ liệu trước khi ghi đè lên file chính để tránh hỏng file (corrupt data) khi mất điện hoặc tắt ứng dụng đột ngột.

# 3. CHỐNG TÁI PHÁT LỖI VÀ BẢO VỆ LOGIC ĐÃ SỬA (ANTI-REGRESSION)
- **Nguyên tắc Phẫu thuật cục bộ (Surgical Edits Only):** Khi thực hiện task mới, CHỈ được phép thêm hoặc sửa đúng hàm/component liên quan trực tiếp đến yêu cầu. Tuyệt đối KHÔNG tự ý viết lại toàn bộ file, không tự ý "dọn dẹp" (refactor), đổi tên biến hoặc xóa các khối `if/else`, `try/catch` kiểm soát lỗi ngoại lệ đã có sẵn.
- **Tôn trọng vùng code khóa (`@FIXED` / `@LOCKED`):** Bất kỳ đoạn code nào có comment đánh dấu `// @FIXED:`, `# @FIXED:` hoặc `// DO NOT MODIFY` là vùng cấm. Tuyệt đối không được xóa hoặc thay đổi logic bên trong các khối này nếu chưa hỏi ý kiến người dùng.
- **Đối chiếu trước khi ghi (Diff Verification):** Trước khi áp dụng thay đổi lên một file hiện có, bắt buộc phải đọc kỹ code hiện tại của file đó để đảm bảo không làm mất các bản vá lỗi (bug fixes) hoặc cấu hình encoding/đường dẫn đã thiết lập ở các task trước.
- **Tự động đóng đinh lỗi (Bug Pinning):** Mỗi khi sửa xong một lỗi do người dùng phản ánh, bắt buộc thực hiện 2 bước:
  1. Thêm comment ngay trên đoạn code vừa sửa: `# @FIXED [Ngày-Tháng]: [Mô tả ngắn lỗi & lý do] - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY`.
  2. Ghi nhận lỗi và cách khắc phục vào mục "DANH SÁCH LỖI ĐÃ KHÓA" trong file Workspace Rule của dự án.

# 3. DANH SÁCH LỖI ĐÃ KHÓA

- **[09-11-2026 - nsmo_uploader.py / _get_browser_args]:**
  - *Triệu chứng lỗi:* Lỗi `net::ERR_NAME_NOT_RESOLVED` khi Playwright truy cập `https://portal.nsmo.vn/Account/Login` trên máy tính khác hoặc máy tính có DNS mạng nội bộ không phân giải được tên miền NSMO.
  - *Nguyên nhân & Cách sửa:* DNS máy tính không có bản ghi cho `portal.nsmo.vn` / `cbtt.nsmo.vn`. Bổ sung hàm kiểm tra DNS tự động qua `socket.gethostbyname()`; nếu phân giải thất bại, tự động kích hoạt tham số Chromium `--host-resolver-rules="MAP portal.nsmo.vn 113.20.126.82, MAP cbtt.nsmo.vn 113.20.126.82, MAP nsmo.vn 113.20.126.81"` để trỏ trực tiếp IP máy chủ NSMO.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại hàm `_get_browser_args` trong file `nsmo_uploader.py`.

- **[09-11-2026 - nsmo_uploader.py / _wait_page_ready]:**
  - *Triệu chứng lỗi:* Lỗi `Timeout 30000ms exceeded` khi chuyển từ `portal.nsmo.vn` sang `cbtt.nsmo.vn` trong tiến trình Công việc 2.
  - *Nguyên nhân & Cách sửa:* Lệnh `wait_for_load_state("networkidle", timeout=30000)` bị treo vô tận vì website NSMO duy trì các kết nối WebSocket, SignalR và tải ảnh ngầm liên tục, khiến trạng thái mạng không bao giờ "idle". Đã thay thế toàn bộ bằng hàm `_wait_page_ready` dùng `wait_for_load_state("load", timeout=15000)` kết hợp độ trễ an toàn.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại hàm `_wait_page_ready` trong file `nsmo_uploader.py`.

- **[09-11-2026 - nsmo_uploader.py / _navigate_to_cbtt_module]:**
  - *Triệu chứng lỗi:* Trình duyệt sau khi đăng nhập thành công vào portal.nsmo.vn không vào được phân hệ upload biểu mẫu mà bị kẹt tại màn hình trang chủ cbtt.nsmo.vn.
  - *Nguyên nhân & Cách sửa:* Hệ thống menu đa cấp của NSMO phụ thuộc hover chuột dễ trượt. Áp dụng cơ chế điều hướng trực tiếp bằng URL nghiệp vụ đích (`DEFAULT_TARGET_URLS`: `/thongtinthuyvan/index`, `/BaoCaoSanXuatNhaMayDien`, `/BaoCaoSanXuatTram`), kết hợp tự động phát hiện và tái xác thực SSO nếu phiên bị chuyển về Login.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại hàm `_navigate_to_cbtt_module` trong file `nsmo_uploader.py`.

- **[09-11-2026 - gui_manager.py / _build_cv2_ui & _save_cv2_config]:**
  - *Triệu chứng lỗi:* Công việc 2 thiếu tùy chọn "Tự động nhấn nút 'Đồng ý / Lưu' sau khi điền đủ số liệu (Bỏ tích = xem trước)" như 3 công việc còn lại (CV1, CV3, CV4).
  - *Nguyên nhân & Cách sửa:* Bổ sung Checkbutton `self.nsmo_auto_publish_var` vào giao diện cấu hình Công việc 2, đồng bộ hai chiều với trường `auto_click_publish` trong `config.json` và cấu hình NSMO để hỗ trợ chế độ xem trước an toàn.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại hàm `_build_cv2_ui` và `_save_cv2_config` trong file `gui_manager.py`.

- **[07-11-2026 - gui_manager.py / _build_dashboard_ui & _refresh_dashboard_ui]:**
  - *Triệu chứng lỗi:* Giao diện Dashboard hiển thị nhãn rườm rà `(Mẹ)`, `(Mẹ khóa)`, chữ `Dừng`, và màu sắc các ô trạng thái không phân biệt rõ ràng trực quan.
  - *Nguyên nhân & Cách sửa:* Thiết kế lại bảng Dashboard bằng Canvas Grid Table hỗ trợ định dạng màu sắc động cho từng cell (🟢 Sẵn sàng / 🟡 Chưa sẵn sàng; 🟢 BẬT / 🔴 TẮT; ✅ Thành công / ❌ Không thành công / ⏳ Chờ gửi). Thay thế toàn bộ từ khóa `Dừng` thành `Tắt` và loại bỏ hoàn toàn các chuỗi `(Mẹ)` và `(Mẹ khóa)`.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại hàm `_build_dashboard_ui` và `_refresh_dashboard_ui` trong file `gui_manager.py`.

- **[07-11-2026 - gui_manager.py / Khởi tạo AppUserModelID]:**
  - *Triệu chứng lỗi:* Khi chạy chương trình thông qua file script `.bat`, thanh Taskbar Windows hiển thị biểu tượng mặc định của Python thay vì logo riêng của ứng dụng BHPP Report Auto.
  - *Nguyên nhân & Cách sửa:* Windows gộp tiến trình chạy script vào ID của Python. Kích hoạt lệnh `ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("vnpd.bhpp.reportauto.app.v1")` ngay khi nạp module để Windows tách riêng ứng dụng và hiển thị đúng file icon `.ico`.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại đầu file `gui_manager.py`.

- **[05-11-2026 - zalo_sender.py / copy_text_to_clipboard & _send_keys_native]:**
  - *Triệu chứng lỗi:* Lỗi `DLL load failed` hoặc thiếu runtime MFC (`mfc140u.dll`) khi chạy tự động hóa Zalo trên một số máy trạm không có thư viện Visual C++.
  - *Nguyên nhân & Cách sửa:* Loại bỏ hoàn toàn module `win32ui` và `pywinauto`. Xây dựng cơ chế gửi phím `_send_keys_native` bằng `ctypes.windll.user32.keybd_event` thuần của Windows, kết hợp fallback sao chép Clipboard qua `tkinter` khi `win32clipboard` bận.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại hàm `copy_text_to_clipboard` và `_send_keys_native` trong file `zalo_sender.py`.

- **[05-11-2026 - webform_filler.py / run_cv3_1_hothuydien & _set_hothuydien_time]:**
  - *Triệu chứng lỗi:* Tiến trình tự động điền form thủy văn `hothuydien.atmt.gov.vn` bị dừng tại màn hình tra cứu danh sách hoặc giá trị Giờ đo không được form ghi nhận sau khi submit.
  - *Nguyên nhân & Cách sửa:* Bổ sung hậu tố `&do=form` để mở thẳng màn hình nhập liệu và tự động kích hoạt `+ Thêm mới` nếu ở màn hình tìm kiếm. Sử dụng API nội bộ của plugin `bootstrap-timepicker` qua JS Evaluate (`tp.hour = hr; tp.minute = mn; tp.update()`) để đồng bộ hoàn toàn với trình xác thực dữ liệu của website.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại hàm `run_cv3_1_hothuydien` và `_set_hothuydien_time` trong file `webform_filler.py`.

- **[12-11-2026 - email_sender.py / nsmo_data_checker.py]:**
  - *Triệu chứng lỗi:* Báo cáo Email 2 (Báo cáo sản lượng ngày - SL NAM) báo lỗi không tìm thấy file nào khớp với `['SL NAM 2026', 'SL NAM']` trong Thư mục Google Drive (ID: `1zSuhFtBqcRfGE8yVybfT6k0fA1hLMO2f`), mặc dù file thực tế `San Luong Nam 2026.xlsx` đã có sẵn trên thư mục.
  - *Nguyên nhân & Cách sửa:* Tên cấu hình tìm kiếm mặc định sử dụng từ viết tắt `SL NAM` trong khi file thực tế trên Google Drive được đặt theo tên đầy đủ `San Luong Nam 2026.xlsx`. Cơ chế tìm kiếm cũ của Drive API (`name contains 'SL NAM'`) chỉ so khớp tiền tố từng từ nên không thể nhận diện được từ viết tắt. Đã nâng cấp 3 lớp xử lý: 1) Hàm `_expand_report_candidates` trong `email_sender.py` tự động mở rộng từ viết tắt hai chiều (`SL NAM` <-> `San Luong Nam` / `Sản Lượng Năm`); 2) Bổ sung cơ chế quét trực tiếp danh sách file trong thư mục chỉ định qua Drive API kết hợp thuật toán so khớp chuẩn hóa `normalize_match_key` trong `nsmo_data_checker.py` (bỏ dấu tiếng Việt, ký tự đặc biệt và giải mã viết tắt); 3) Đồng bộ `fallback_pattern` trong `config.json`.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại hàm `_expand_report_candidates` trong file `email_sender.py` và khối `@FIXED` tại hàm `find_and_download_from_drive_folder` trong file `nsmo_data_checker.py`.

- **[13-11-2026 - nsmo_data_checker.py / validate_tram_dien_excel]:**
  - *Triệu chứng lỗi:* Công việc 2.3 (Báo cáo sản xuất - Trạm điện): 1) Khi kiểm tra số liệu báo lỗi thiếu giá trị tại ô B61, B62 trong khi số liệu trạm nằm ở ô M61, M62; 2) Khi upload lên website NSMO báo lỗi đỏ: `Website NSMO báo lỗi khi đọc file mẫu: Tồn tại giá trị không hợp lệ Điện áp MBA, thời điểm: Sản lượng 110 → 220 (MWh)`.
  - *Nguyên nhân & Cách sửa:* Biểu mẫu trạm điện ghi số liệu A giao / A nhận tại cột M (ô M61, M62). Ô B61, B62 để trống là bình thường đối với dữ liệu nhà máy, nhưng trình đọc file của website NSMO lại yêu cầu cột B (Điện áp MBA) phải có số (nếu trống sẽ bôi đỏ và chặn). Đã sửa hàm `validate_tram_dien_excel`: 1) Không báo lỗi ở B61, B62 mà chỉ kiểm tra số liệu A giao tại M61 và A nhận tại M62; 2) Tự động điền 0 vào B61 và B62 trong file tải về trước khi gửi lên NSMO để web đọc hợp lệ 100%; 3) Định dạng tóm tắt hiển thị theo chuẩn: `Sản lượng giao nhận / - A giao (Ô M61) / - A nhận (Ô M62)`.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại hàm `validate_tram_dien_excel` trong file `nsmo_data_checker.py`.

- **[13-11-2026 - gui_manager.py / scheduler_service.py - Đồng bộ Dashboard & Làm sạch chú thích giao diện]:**
  - *Triệu chứng lỗi:* 1) Dashboard hoạt động không tốt khi liên kết với 4 công việc: Bấm nút Bật/Tắt tự động bị trơ khi nhóm mẹ đang tắt; Trạng thái gửi báo cáo không tự động cập nhật khi bộ lập lịch ngầm chạy mà vẫn giữ "⏳ Chờ gửi / Chưa chạy"; Trạng thái số liệu không cập nhật ngay lên Dashboard sau khi bấm kiểm tra ở các tab con; 2) Toàn bộ giao diện chứa nhiều chú thích rườm rà trong dấu ngoặc đơn `(...)` ở tiêu đề tab, nhãn cột, tên công việc và mô tả tùy chọn.
  - *Nguyên nhân & Cách sửa:* 1) Nâng cấp `_set_subtask_auto` và `_on_dashboard_toggle_auto`: Khi toggle subtask, nếu nhóm cha đang tắt thì tự động bật nhóm cha và reload bộ lập lịch ngầm; 2) Nâng cấp `_refresh_dashboard_ui` tự động nạp lại `task_execution_status.json` từ đĩa và bổ sung polling ngầm mỗi 5 giây (`_auto_poll_dashboard`); nâng cấp `record_task_status` trong `scheduler_service.py` để tự động suy luận và lưu cả key theo mốc giờ `group:sub:slot_time`; 3) Đồng bộ `_data_state_cache` và làm mới Dashboard từ tất cả các hàm kiểm tra và gửi báo cáo tại 4 tab con; 4) Rà soát và làm sạch toàn bộ chú thích `(...)` trên toàn bộ giao diện (Tab lớn, Tab con, Bảng Dashboard, các Checkbutton, Label, Messagebox, Dialog), đồng thời giữ nguyên 100% chú thích `(...)` trong khung Nhật ký hệ thống theo đúng yêu cầu.
  - *Quy tắc khóa:* Giữ nguyên các khối `@FIXED` tại `gui_manager.py` và `scheduler_service.py`.

- **[17-11-2026 - email_sender.py / send_via_owa_chrome]:**
  - *Triệu chứng lỗi:* Khi chạy Báo cáo Email 1.1 và 1.2, ứng dụng bị dừng tại màn hình nhập email và báo lỗi: `Page.click: Timeout 30000ms exceeded. Call log: - waiting for locator("#lnkHdrattachfile")`.
  - *Nguyên nhân & Cách sửa:* Trình duyệt Chrome khi mở ở chế độ hiển thị (headful) được máy chủ Exchange chuyển hướng sang giao diện hiện đại OWA Modern (Rich UI - `#path=/mail`), trong khi mã nguồn cũ sử dụng các định danh cố định `#lnkHdrattachfile`, `#attach`, `#txtto`, `#txtsbj` vốn chỉ tồn tại trên giao diện rút gọn OWA Classic (Light Mode). Đã nâng cấp hàm `send_via_owa_chrome` để tự động nhận diện song song 2 giao diện: 1) Nếu là OWA Modern: Tự động đính kèm trực tiếp qua `input[type="file"]`, điền người nhận qua `input[aria-label="Đến"]`, tiêu đề qua `input[placeholder*="chủ đề"]`, nội dung qua `div[role="textbox"]` (bảo toàn chữ ký mặc định), và nút Gửi `button[aria-label="Gửi"]`; 2) Nếu là OWA Classic: Duy trì tương thích hoàn toàn với các locator `#lnkHdr...`.
  - *Quy tắc khóa:* Giữ nguyên khối `@FIXED` tại hàm `send_via_owa_chrome` trong file `email_sender.py`.

- **[29-12-2026 - app_desktop.py / DesktopAPI & _reload_scheduler]:**
  - *Triệu chứng lỗi:* Khi mở ứng dụng bản đóng gói `BHPPReportAuto.exe` (pywebview 6.x), cửa sổ bị treo rất lâu hoặc đơ cứng ngay lúc khởi động.
  - *Nguyên nhân & Cách sửa:* 1) `pywebview 6.x` gọi `inject_pywebview()` quét đệ quy mọi thuộc tính public (không có dấu `_`) trên `js_api` (`DesktopAPI`). Do `self.window = win` không có tiền tố `_`, `pywebview` gọi `getattr(win, 'height')` ngay trước khi sự kiện `loaded` kích hoạt → gây deadlock trực tiếp trên WinForms/WebView2; 2) Bộ lập lịch nhúng chạy đồng bộ trong khi giữ `_sched_lock` và `on_closing()` gọi `evaluate_js()` trực tiếp trên luồng UI; 3) `setInterval` trong `ui/app.js` có thể chồng chéo IPC. Đã sửa dứt điểm: đổi toàn bộ thuộc tính nội bộ trên `DesktopAPI` sang tiền tố `_` (`_window`, `_tray_icon`, `_config`, ...), bọc các job lập lịch sang worker thread bất đồng bộ, gọi `evaluate_js` ngoài luồng UI, cô lập `storage_path` WebView2 vào `%LOCALAPPDATA%\BHPPReportAuto\webview_cache`, khởi tạo `pystray` sau khi WebView2 sẵn sàng, và chuyển polling JS sang vòng `setTimeout` không chồng chéo kèm so sánh diff trước khi re-render Dashboard.
  - *Quy tắc khóa:* Giữ nguyên các khối `@FIXED` tại `DesktopAPI` và `_reload_scheduler` trong `app_desktop.py`; tuyệt đối không gắn thuộc tính public (không `_`) chứa đối tượng `webview.Window` hay `pystray.Icon` lên `js_api`.




