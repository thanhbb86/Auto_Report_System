# DANH SÁCH LỖI ĐÃ KHÓA (LOCKED BUGS)

- **[29-12-2026 - packaging/bhpp_report_auto.spec / EXCLUDES & hiddenimports]:**
  - *Triệu chứng lỗi:* Khi chạy bản đóng gói `.exe` (`BHPPReportAuto.exe`), bấm **Kiểm tra kết nối Google Drive API** báo lỗi: `Kết nối Google Drive API thất bại: No module named 'unittest'`.
  - *Nguyên nhân & Cách sửa:* Chuỗi import `googleapiclient.discovery -> httplib2 -> httplib2.auth -> pyparsing -> pyparsing.testing` gọi `import unittest` ở thời điểm chạy, nhưng `unittest` trước đó bị đưa vào danh sách `EXCLUDES` của PyInstaller. Đã gỡ `"unittest"` khỏi `EXCLUDES` và bổ sung `"unittest"` vào `hiddenimports` trong `packaging/bhpp_report_auto.spec`.
  - *Quy tắc khóa:* Giữ nguyên khối `# @FIXED [29-12-2026]` tại `packaging/bhpp_report_auto.spec`. Không bao giờ exclude `unittest`.
