# LOCKED BUGS — BHPP Report Auto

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
