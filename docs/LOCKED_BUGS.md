# LOCKED BUGS — BHPP Report Auto

> Bắt buộc đối chiếu tài liệu này trước khi chỉnh sửa bất kỳ module backend hoặc `app_desktop.py` nào. Mọi khối đánh dấu `# @FIXED` trong mã nguồn là vùng khóa.

## [31-12-2026] Số liệu nhập tay CV4.1/4.2 không được nhận khi chạy tự động nếu không bấm `Đọc Sheet & Tạo tin nhắn xem trước` (`app_desktop.py`, `ui/app.js`)
- **Triệu chứng:** Khi người dùng nhập tay giá trị ghi đè vào các ô của CV4.1 (`khung_0730`) / CV4.2 (`khung_1630`) rồi đóng/chuyển tab hoặc để lịch tự động chạy mà không bấm nút `Đọc Sheet & Tạo tin nhắn xem trước`, `config.json` không cập nhật nên bộ lập lịch vẫn lấy giá trị cũ.
- **Cách khắc phục (`@FIXED`):**
  1. `app_desktop.py`: Thêm `DesktopAPI.save_cv4_manual_cells(sub_key, manual_cells, visible_manual_cells)` ghi nguyên tử `config.json` dưới `_cfg_lock` (không reload scheduler, không spam log), đồng bộ cả `manual_d3` / `manual_b10` / `manual_c10` / `default_shift_staff` / `default_equipment_status`.
  2. `ui/app.js`: Gắn `input` (debounce `300ms`), `change`/`blur` (lưu ngay), lưu ngay khi thêm/ẩn/xóa ô nhập tay, và flush pending timer khi chuyển subtab/trang, kèm nhãn trạng thái `✓ Đã tự lưu HH:MM:SS`.
- **Quy tắc khóa:** Giữ nguyên `save_cv4_manual_cells` trong `app_desktop.py` và cơ chế `_cv4ManualSaveTimer` / `_cv4FlushPending` trong `ui/app.js`.

## [31-12-2026] CV3.3 PMIS báo `Timeout 30000ms exceeded` dù đã lưu thành công (`webform_filler.py / run_cv3_3_pmis`)
- **Triệu chứng:** Khi chạy tự động CV3.3 (`auto_submit=true`) trên `qlkt.vnpd.vn`, Dashboard báo `Lỗi: : Timeout 30000ms exceeded.` dù máy chủ PMIS đã lưu xong số liệu (`Ghi thành công!`).
- **Nguyên nhân gốc:** Hàm `PrimeFaces.widget.DataTable.updateRow()` trên `qlkt.vnpd.vn` dùng `g.replaceWith(a); h.replaceWith(f);` khi cập nhật dòng vừa lưu làm **mất thuộc tính `data-ri`** trên thẻ `<tr>`. Lệnh `wait_for_function` cũ chỉ tìm `tr[data-ri='${ri}']` nên luôn trả về `null` và kẹt đủ 30 giây.
- **Cách khắc phục (`@FIXED`):** Lưu thêm `target_idx` song song `target_ri`; khi mở chế độ sửa và chờ AJAX lưu xong, tra lại dòng dự phòng theo nội dung cột Giờ đo (`targetHour`) và `rowIdx`; đợi `0.35s` sau `check_btn.click()` trước khi kiểm tra `PrimeFaces.ajax.Queue.isEmpty()`, vẫn giữ kiểm tra lỗi `.ui-messages-error, .ui-growl-message-error`.
- **Quy tắc khóa:** Giữ nguyên 2 khối `# @FIXED [31-12-2026]` trong `run_cv3_3_pmis` tại `webform_filler.py`.

## [30-12-2026] Shortcut Desktop vẫn giữ icon cũ sau khi Auto-Update (`updater.py / prepare_and_launch_inplace_update`)
- **Triệu chứng:** Sau khi cập nhật tại chỗ lên `v2.0.7` (có đổi `app_icon.ico`), shortcut Desktop `BHPP Report Auto` vẫn hiển thị biểu tượng xanh cũ do Windows Shell Icon Cache lưu theo đường dẫn `BHPPReportAuto.exe`.
- **Cách khắc phục (`@FIXED`):** Trong helper `.bat` của `updater.py`, bổ sung lệnh `%SystemRoot%\System32\ie4uinit.exe -show` ngay sau khi `robocopy` ghi đè thành công để Windows làm mới cache icon cho shortcut mà không cần khởi động lại Explorer hay dùng `taskkill /F`.
- **Quy tắc khóa:** Giữ nguyên dòng `ie4uinit.exe -show` trong `prepare_and_launch_inplace_update` tại `updater.py`.

## [29-12-2026] File Excel CV4.3 giữ công thức `IMPORTRANGE`/`TODAY()-1` khi xuất từ Google Sheet (`zalo_sender.py / flatten_excel_formulas_to_values`)
- **Triệu chứng:** File `Số liệu công tơ 171M và 171DP1.xlsx` xuất từ Google Sheet gửi qua Zalo vẫn chứa công thức `=IFERROR(__xludf.DUMMYFUNCTION("ARRAYFORMULA(IMPORTRANGE(...))"), ...)` tại `B4:E5` và `=today()-1` tại `A2`.
- **Cách khắc phục (`@FIXED`):** Thêm `flatten_excel_formulas_to_values()` trong `zalo_sender.py` và gọi tự động trong `prepare_cv4_3_file_and_message()`: thay mọi ô công thức sang giá trị đã tính (values-only) bằng ghi nguyên tử `.tmp.xlsx`, giữ nguyên 100% định dạng (`#,##0.0`, `dd"/"mm"/"yyyy`), merge cells, font và viền.
- **Quy tắc khóa:** Giữ nguyên khối `@FIXED` tại `flatten_excel_formulas_to_values` trong `zalo_sender.py`.

## [29-12-2026] Zalo PC nhận nhầm cửa sổ IDE/Browser & không focus được trên Windows 11 (`zalo_sender.py / send_via_zalo_pc`)
- **Triệu chứng:** Chạy Công việc 4 (đặc biệt CV4.3) không thấy Zalo PC bung lên hay gửi tin/file; phím tắt `Ctrl+F`/`Ctrl+V` bị gửi nhầm sang cửa sổ khác hoặc không tác dụng.
- **Nguyên nhân gốc:**
  1. `_enum_cb` lọc theo `"zalo" in title.lower() and "Chrome_WidgetWin" in cls_name` → bắt nhầm cửa sổ IDE/trình duyệt có chữ `zalo` trong tiêu đề (ví dụ `zalo_sender.py`) thay vì tiến trình `Zalo.exe`.
  2. Gọi `SetForegroundWindow` từ worker thread nền không dùng `AttachThreadInput` bị Windows 11 chặn focus khi Zalo PC đang thu nhỏ.
  3. Dán file trước khi dán text ở chế độ xem trước (`auto_send=False`) có thể khiến hộp thoại preview file chặn thao tác dán text; thiếu format `Preferred DropEffect` cạnh `CF_HDROP`.
- **Cách khắc phục (`@FIXED`):**
  1. `_find_zalo_pc_window`: Lọc đích danh tiến trình `zalo.exe` qua `QueryFullProcessImageNameW` + `Chrome_WidgetWin` + tiêu đề chính xác `Zalo`, ưu tiên cửa sổ chính hiển thị/thu nhỏ và diện tích lớn nhất.
  2. `_bring_window_to_foreground`: Dùng `AttachThreadInput` + `SW_RESTORE`/`BringWindowToTop`/`SetForegroundWindow` có kiểm tra lại `GetForegroundWindow()`.
  3. `copy_file_to_clipboard`: Ghi đủ `CF_HDROP` + `Preferred DropEffect` (`DROPEFFECT_COPY`) có retry khi clipboard bận; dán text trước rồi mới dán file đính kèm.
- **Quy tắc khóa:** Giữ nguyên khối `@FIXED` của `_find_zalo_pc_window`, `_bring_window_to_foreground` và `send_via_zalo_pc` trong `zalo_sender.py`.

## [29-12-2026] Startup Hang / Freeze trên `pywebview 6.x` (`app_desktop.py`, `ui/app.js`)
- **Triệu chứng:** Khi mở `BHPPReportAuto.exe`, ứng dụng bị treo rất lâu hoặc đơ cứng hoàn toàn ngay lúc khởi động.
- **Nguyên nhân gốc:**
  1. `DesktopAPI` gắn thuộc tính public `self.window = win` (và `self.tray_icon`). Trong `pywebview 6.x`, hàm `webview.util.inject_pywebview()` quét đệ quy mọi thuộc tính không có tiền tố `_` trên `js_api`, gọi `getattr(win, 'height')` ngay trước khi sự kiện `loaded` kích hoạt → **deadlock trực tiếp trên WinForms/WebView2**.
  2. Bộ lập lịch nhúng chạy đồng bộ trong khi giữ `_sched_lock` và `on_closing()` gọi `evaluate_js` trực tiếp trên luồng UI.
  3. `setInterval` không khóa chống chồng chéo trong `ui/app.js` và thiếu `storage_path` riêng cho WebView2.
- **Cách khắc phục (`@FIXED`):**
  1. Đổi toàn bộ thuộc tính & helper nội bộ trên `DesktopAPI` sang tiền tố `_` (`_window`, `_tray_icon`, `_config`, `_data_dir`, `_log`, `_notify`, `_setup_tray`, `_restore_from_tray`).
  2. Bọc mọi job của `_embedded_sched` vào `_run_in_worker(...)` (bất đồng bộ, nhả lock tức thì).
  3. Gọi `evaluate_js` ngoài luồng UI, khởi tạo `pystray` trên daemon thread sau khi WebView2 sẵn sàng, và gán `storage_path` riêng tại `%LOCALAPPDATA%\BHPPReportAuto\webview_cache`.
  4. Chuyển polling JS sang chuỗi `setTimeout` không chồng chéo và chỉ re-render Dashboard khi payload đổi diff.
- **Quy tắc khóa:** Tuyệt đối không gắn thuộc tính public (không có dấu `_`) chứa đối tượng `webview.Window` hay `pystray.Icon` lên `DesktopAPI`.

## [17-11-2026] Timeout `#lnkHdrattachfile` trên OWA Modern (`email_sender.py / send_via_owa_chrome`)
- **Triệu chứng:** CV1.1/1.2 dừng với lỗi `waiting for locator("#lnkHdrattachfile")`.
- **Cách sửa (`@FIXED`):** Tự động nhận diện song song OWA Modern (Rich UI: `input[type="file"]`, `aria-label="Đến"`, `div[role="textbox"]`, `button[aria-label="Gửi"]`) và OWA Classic (`#lnkHdr...`).

## [13-11-2026] Đồng bộ Dashboard 2 chiều & trạng thái lịch (`app_desktop.py`, `scheduler_service.py`)
- **Triệu chứng:** Toggle subtask bị trơ khi nhóm cha tắt; trạng thái theo mốc giờ không đồng bộ.
- **Cách sửa (`@FIXED`):** Khi bật subtask mà nhóm cha đang tắt thì tự bật nhóm cha & reload scheduler; `record_task_status` tự suy luận và lưu thêm key `group:sub:slot_time`.

## [13-11-2026] Sai ô sản lượng & lỗi đỏ Điện áp MBA Trạm điện (`nsmo_data_checker.py / validate_tram_dien_excel`)
- **Triệu chứng:** Báo thiếu B61/B62 và web NSMO báo lỗi đỏ `Điện áp MBA` khi upload Trạm điện.
- **Cách sửa (`@FIXED`):** Kiểm tra A giao/A nhận tại `M61`/`M62`, tự động điền `0` vào `B61`/`B62` trước khi upload.

## [12-11-2026] Không tìm thấy file `SL NAM` trên Drive (`email_sender.py`, `nsmo_data_checker.py`)
- **Triệu chứng:** Không khớp `SL NAM 2026` với `San Luong Nam 2026.xlsx` trong Google Drive folder.
- **Cách sửa (`@FIXED`):** Mở rộng từ viết tắt 2 chiều trong `_expand_report_candidates` + quét trực tiếp folder Drive kết hợp `normalize_match_key`.

## [09-11-2026] Lỗi DNS, Timeout `networkidle` & Kẹt trang chủ NSMO (`nsmo_uploader.py`)
- **Triệu chứng:** `net::ERR_NAME_NOT_RESOLVED`, timeout `networkidle`, kẹt trang chủ `cbtt.nsmo.vn`.
- **Cách sửa (`@FIXED`):**
  - `_get_browser_args`: Tự kiểm tra DNS, fallback `--host-resolver-rules` trỏ IP `113.20.126.82` / `113.20.126.81`.
  - `_wait_page_ready`: Dùng `wait_for_load_state("load", timeout=15000)` thay vì `networkidle`.
  - `_navigate_to_cbtt_module`: Điều hướng thẳng URL đích (`DEFAULT_TARGET_URLS`) + tự tái xác thực SSO.

## [07-11-2026] Icon Taskbar Windows (`app_desktop.py`)
- **Cách sửa (`@FIXED`):** Gọi `ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("vnpd.bhpp.reportauto.app.v2")` ngay đầu file để Taskbar hiển thị đúng logo ứng dụng.

## [05-11-2026] Lỗi `mfc140u.dll` & Clipboard Zalo PC (`zalo_sender.py`)
- **Cách sửa (`@FIXED`):** Loại bỏ `win32ui`/`pywinauto`, dùng `_send_keys_native` bằng `ctypes.windll.user32.keybd_event` thuần và fallback Clipboard kép.

## [05-11-2026] Kẹt màn hình tra cứu & không lưu Giờ đo CV3.1 (`webform_filler.py`)
- **Cách sửa (`@FIXED`):** Mở thẳng `&do=form` + fallback `+ Thêm mới` và đồng bộ Giờ đo qua jQuery `bootstrap-timepicker` API (`tp.hour/tp.minute/tp.update()`).
