import os
import re
import sys
import time
import json
import shutil
import struct
import subprocess
import openpyxl
from datetime import datetime, date, timedelta

for _stream in (sys.stdout, sys.stderr):
    if _stream is not None and hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

from app_paths import get_data_dir, resolve_credentials_path
from nsmo_data_checker import NSMODataChecker


class ZaloReportSender:
    """
    Module tự động hóa Công việc 4: Đọc số liệu từ Google Sheets / Excel (song song Google Drive API & Thư mục máy tính),
    suy luận trạng thái tổ máy (L3, M3, N3 / E10, F10, G10), hoặc xuất file Excel chốt công tơ (CV4.3),
    và gửi trực tiếp qua ứng dụng Zalo PC (Zalo.exe) cài trên Windows.
    """

    DEFAULT_MORNING_TEMPLATE = (
        "Báo cáo sáng {A3}: MNHĐN lúc 07h00: {B3} m; Qv: {C3} m3/s; Qvtb: {D3} m3/s; MNHBB: {E3} m. "
        "SL 171ĐN: {G2} MWh, SL 171BB: {H2} MWh. Tổn thất: {K2} %. "
        "Sản lượng từ đầu tháng đến hết ngày {A2} là: {I2} MWh. "
        "Sản lượng từ đầu năm đến hết ngày {A2} là: {J2} MWh. "
        "{TO_MAY}. Ca đêm: {CA_TRUC}. Hệ thống thiết bị: {THIET_BI}."
    )

    DEFAULT_AFTERNOON_TEMPLATE = (
        "Báo cáo anh chiều {A10}: MNHĐN 16h00 : {B10} m, Qv ={C10} m3/s; MNHBB: {D10} m. "
        "{TO_MAY}. Ca đêm: {CA_TRUC}. Hệ thống thiết bị: {THIET_BI}."
    )

    DEFAULT_CHOT_CONG_TO_SHEET_ID = "1wA8Wg7HneXY3_vtm866-35tST2sXwQWLLogqiYeZUVU"
    DEFAULT_CHOT_CONG_TO_TEMPLATE = "Kính gửi anh sản lượng chốt công tơ cuối ngày {dd/mm/yyyy_yesterday}"

    SLOT_FIELD_DEFS = {
        "khung_0730": [
            ("A3", "Báo cáo sáng (A3)", False),
            ("B3", "MNHĐN lúc 07h00 (B3)", False),
            ("C3", "Qv (C3)", False),
            ("D3", "Qvtb (D3)", True),
            ("E3", "MNHBB (E3)", False),
            ("G2", "SL 171ĐN (G2)", False),
            ("H2", "SL 171BB (H2)", False),
            ("K2", "Tổn thất % (K2)", False),
            ("A2", "Đến hết ngày (A2)", False),
            ("I2", "SL từ đầu tháng (I2)", False),
            ("J2", "SL từ đầu năm (J2)", False),
            ("L3", "Tổ máy phát tổng P (L3)", False),
            ("M3", "Tổ máy H1 phát (M3)", False),
            ("N3", "Tổ máy H2 phát (N3)", False),
            ("O3", "Ca đêm (O3)", True),
            ("P3", "Hệ thống thiết bị (P3)", True),
        ],
        "khung_1630": [
            ("A10", "Báo cáo anh chiều (A10)", False),
            ("B10", "MNHĐN 16h00 (B10)", True),
            ("C10", "Qv (C10)", True),
            ("D10", "MNHBB (D10)", False),
            ("E10", "Tổ máy phát P (E10)", False),
            ("F10", "Tổ máy H1 phát (F10)", False),
            ("G10", "Tổ máy H2 phát (G10)", False),
            ("H10", "Ca đêm (H10)", True),
            ("I10", "Hệ thống thiết bị (I10)", True),
        ],
    }

    def __init__(self, config: dict, base_dir: str = None):
        self.config = config
        self.zalo_cfg = config.get("zalo_config", {})
        self.base_dir = base_dir or str(get_data_dir())

        raw_creds = (
            self.zalo_cfg.get("credentials_file")
            or config.get("nsmo_config", {}).get("credentials_file")
            or ""
        )
        creds_file = str(resolve_credentials_path(raw_creds))
        self.checker = NSMODataChecker(self.base_dir, creds_file)

    @staticmethod
    def find_zalo_pc_exe(custom_path: str = None) -> str:
        if custom_path and os.path.exists(custom_path):
            return custom_path
        candidates = [
            os.path.expandvars(r"%LOCALAPPDATA%\Programs\Zalo\Zalo.exe"),
            os.path.expandvars(r"%APPDATA%\ZaloPC\Zalo.exe"),
            r"C:\Program Files\Zalo\Zalo.exe",
            r"C:\Program Files (x86)\Zalo\Zalo.exe",
        ]
        for p in candidates:
            if os.path.exists(p):
                return p
        return ""

    # @FIXED [05-11-2026]: Khắc phục lỗi clipboard bận bằng cơ chế fallback kép win32clipboard + tkinter - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    @staticmethod
    def copy_text_to_clipboard(text: str):
        """Sao chép chuỗi Unicode tiếng Việt vào Windows Clipboard an toàn."""
        try:
            import win32clipboard
            import win32con
            win32clipboard.OpenClipboard()
            try:
                win32clipboard.EmptyClipboard()
                win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
            finally:
                win32clipboard.CloseClipboard()
            return
        except Exception:
            pass

        # Dự phòng qua tkinter nếu win32clipboard bận
        import tkinter as tk
        r = tk.Tk()
        r.withdraw()
        r.clipboard_clear()
        r.clipboard_append(text)
        r.update()
        r.destroy()

    @staticmethod
    def copy_file_to_clipboard(file_path: str):
        """
        Sao chép tệp tin vào Windows Clipboard dưới định dạng CF_HDROP (DROPFILES) + Preferred DropEffect (COPY)
        bằng Win32 API thuần (không PowerShell) để có thể dán (Ctrl+V) gửi file trực tiếp vào Zalo PC.
        """
        abs_path = os.path.abspath(file_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"Không tìm thấy file để sao chép vào Clipboard: {abs_path}")

        import win32clipboard
        import win32con

        # Cấu trúc DROPFILES: pFiles=20, pt=(0,0), fNC=0, fWide=1 (Unicode UTF-16LE)
        dropfiles_header = struct.pack("IiiII", 20, 0, 0, 0, 1)
        encoded_files = (abs_path + "\0\0").encode("utf-16-le")
        payload = dropfiles_header + encoded_files
        cf_drop_effect = win32clipboard.RegisterClipboardFormat("Preferred DropEffect")
        drop_copy = struct.pack("<I", 1)  # DROPEFFECT_COPY

        last_err = None
        for _ in range(5):
            try:
                win32clipboard.OpenClipboard()
                try:
                    win32clipboard.EmptyClipboard()
                    win32clipboard.SetClipboardData(win32con.CF_HDROP, payload)
                    win32clipboard.SetClipboardData(cf_drop_effect, drop_copy)
                finally:
                    win32clipboard.CloseClipboard()
                return
            except Exception as ex:
                last_err = ex
                time.sleep(0.15)
        raise RuntimeError(f"Không thể ghi file vào Windows Clipboard (Clipboard đang bận): {last_err}")

    # @FIXED [05-11-2026]: Loại bỏ phụ thuộc win32ui/mfc140u.dll bằng ctypes user32.keybd_event thuần - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    @staticmethod
    def _send_keys_native(keys: str):
        """
        Giả lập gửi phím Windows an toàn bằng ctypes Win32 API tích hợp sẵn của Python.
        Hoàn toàn độc lập, không phụ thuộc pywinauto hay win32ui/mfc140u.dll, hoạt động 100% trên mọi máy Windows.
        """
        import ctypes
        user32 = ctypes.windll.user32
        KEYEVENTF_KEYUP = 0x0002

        VK_BACK = 0x08
        VK_TAB = 0x09
        VK_RETURN = 0x0D
        VK_CONTROL = 0x11
        VK_MENU = 0x12  # ALT
        VK_ESCAPE = 0x1B
        VK_SPACE = 0x20
        VK_A = 0x41
        VK_F = 0x46
        VK_V = 0x56

        def press(vk):
            user32.keybd_event(vk, 0, 0, 0)

        def release(vk):
            user32.keybd_event(vk, 0, KEYEVENTF_KEYUP, 0)

        def combo(*vks):
            for vk in vks:
                press(vk)
                time.sleep(0.02)
            time.sleep(0.04)
            for vk in reversed(vks):
                release(vk)
                time.sleep(0.02)

        k = keys.strip()
        if k == "%":
            combo(VK_MENU)
        elif k.lower() == "^f":
            combo(VK_CONTROL, VK_F)
        elif k.lower() in ("^a{backspace}", "^a{back}"):
            combo(VK_CONTROL, VK_A)
            time.sleep(0.05)
            combo(VK_BACK)
        elif k.lower() == "^v":
            combo(VK_CONTROL, VK_V)
        elif k.lower() in ("{enter}", "~"):
            combo(VK_RETURN)
        elif k.lower() == "{esc}":
            combo(VK_ESCAPE)
        elif k.lower() == "{tab}":
            combo(VK_TAB)
        elif k.lower() == "{space}":
            combo(VK_SPACE)
        else:
            for ch in k:
                vk = user32.VkKeyScanW(ord(ch)) & 0xFF
                if vk > 0:
                    press(vk)
                    time.sleep(0.01)
                    release(vk)
                    time.sleep(0.01)

    @staticmethod
    def _to_float_safe(val, default: float = 0.0) -> float:
        if val is None:
            return default
        s = str(val).strip().replace(",", "")
        if not s or "#" in s or "DIV" in s.upper():
            return default
        try:
            return float(s)
        except ValueError:
            return default

    @staticmethod
    def format_num(val, decimals: int = 4, thousands_sep: bool = False) -> str:
        """Định dạng số sạch gọn, giữ dấu chấm thập phân, tùy chọn dấu phẩy hàng nghìn."""
        if val is None or str(val).strip() == "":
            return ""
        s_raw = str(val).strip()
        if "#" in s_raw or "DIV" in s_raw.upper():
            return "0.00" if decimals == 2 else "0"
        try:
            num = round(float(s_raw.replace(",", "")), decimals)
        except ValueError:
            return s_raw

        if abs(num) < 1e-9:
            num = 0.0

        if thousands_sep:
            formatted = f"{num:,.{decimals}f}"
        else:
            formatted = f"{num:.{decimals}f}"

        if "." in formatted:
            formatted = formatted.rstrip("0").rstrip(".")
        return formatted if formatted != "-0" and formatted != "" else "0"

    @staticmethod
    def format_date_cell(val, short_ddmm: bool = False) -> str:
        if val is None:
            return ""
        if isinstance(val, (datetime, date)):
            return val.strftime("%d/%m") if short_ddmm else val.strftime("%d/%m/%Y")
        s = str(val).strip()
        m = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](\d{4})", s)
        if m:
            d, mo, y = int(m.group(1)), int(m.group(2)), m.group(3)
            return f"{d:02d}/{mo:02d}" if short_ddmm else f"{d:02d}/{mo:02d}/{y}"
        return s

    @classmethod
    def infer_generator_status(
        cls, l_val, m_val, n_val, style: str = "morning", total_decimals: int = 2
    ) -> str:
        """
        Suy luận câu trạng thái phát công suất của Tổ máy H1, H2 từ 3 ô (Tổng P, P_H1, P_H2):
        - style='morning' (dòng 3: L3, M3, N3):
            + M3 > 0 và N3 > 0: 'Tổ máy H1, H2 phát tổng {L3} MW'
            + M3 = 0 và N3 > 0: 'Tổ máy H1 ngừng, H2 phát {N3} MW'
            + N3 = 0 và M3 > 0: 'Tổ máy H1 phát {M3} MW, H2 ngừng'
            + Cả 3 = 0: 'Tổ máy H1, H2 ngừng'
        - style='afternoon' (dòng 10: E10, F10, G10):
            + F10 > 0 và G10 > 0: 'Tổ máy H1, H2 phát P={E10} MW'
            + F10 = 0 và G10 > 0: 'Tổ máy H1 ngừng, H2 phát P={G10} MW'
            + G10 = 0 và F10 > 0: 'Tổ máy H1 phát P={F10} MW, H2 ngừng'
            + Cả 3 = 0: 'Tổ máy H1, H2 ngừng'
        """
        p_total = cls._to_float_safe(l_val, 0.0)
        p_h1 = cls._to_float_safe(m_val, 0.0)
        p_h2 = cls._to_float_safe(n_val, 0.0)

        s_h1 = cls.format_num(p_h1, decimals=2)
        s_h2 = cls.format_num(p_h2, decimals=2)
        effective_total = p_total if p_total > 0 else (p_h1 + p_h2)
        s_total = cls.format_num(effective_total, decimals=total_decimals)

        is_aft = (str(style).lower() == "afternoon")
        if p_h1 > 0 and p_h2 > 0:
            return f"Tổ máy H1, H2 phát P={s_total} MW" if is_aft else f"Tổ máy H1, H2 phát tổng {s_total} MW"
        elif p_h1 <= 0 and p_h2 > 0:
            return f"Tổ máy H1 ngừng, H2 phát P={s_h2} MW" if is_aft else f"Tổ máy H1 ngừng, H2 phát {s_h2} MW"
        elif p_h1 > 0 and p_h2 <= 0:
            return f"Tổ máy H1 phát P={s_h1} MW, H2 ngừng" if is_aft else f"Tổ máy H1 phát {s_h1} MW, H2 ngừng"
        else:
            if p_total > 0:
                return f"Tổ máy H1, H2 phát P={s_total} MW" if is_aft else f"Tổ máy H1, H2 phát tổng {s_total} MW"
            return "Tổ máy H1, H2 ngừng"

    def _download_sheet_by_id(self, file_id: str, output_path: str, creds_path: str = None) -> str:
        """Tải trực tiếp Google Sheet theo ID qua Google Drive API (credentials.json) hoặc HTTP export."""
        eff_creds = creds_path or self.checker.credentials_file
        if eff_creds and not os.path.isabs(eff_creds):
            eff_creds = os.path.join(self.base_dir, eff_creds)
        if eff_creds and os.path.exists(eff_creds):
            try:
                import io
                from googleapiclient.http import MediaIoBaseDownload
                service = self.checker.get_drive_service(eff_creds)
                meta = service.files().get(
                    fileId=file_id, fields="id, name, mimeType", supportsAllDrives=True
                ).execute()
                fh = io.BytesIO()
                if meta.get("mimeType") == "application/vnd.google-apps.spreadsheet":
                    req = service.files().export_media(
                        fileId=file_id,
                        mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                else:
                    req = service.files().get_media(fileId=file_id, supportsAllDrives=True)
                downloader = MediaIoBaseDownload(fh, req)
                done = False
                while not done:
                    _, done = downloader.next_chunk()
                with open(output_path, "wb") as f:
                    f.write(fh.getvalue())
                print(f"[✓] [Drive API] Đã tải trực tiếp Sheet '{meta.get('name')}' ({len(fh.getvalue()):,} bytes)")
                return output_path
            except Exception as e:
                print(f"[!] Drive API tải theo ID không thành công ({e}), thử HTTP export...")
        return self.checker.download_file_by_id(file_id, output_path, is_google_sheet=True)

    def prepare_zalo_excel(self, task_cfg: dict, custom_creds_path: str = None) -> str:
        """
        Tải hoặc lấy file Excel dữ liệu nguồn của Công việc 4 từ Google Drive API hoặc Thư mục máy tính.
        Hỗ trợ tìm cả tên 'thuyvan_daininh' lẫn 'Bao cao cho Lanh dao nha may qua Zalo' và tải trực tiếp theo URL Sheet.
        """
        source_mode = task_cfg.get("source_mode", self.zalo_cfg.get("source_mode", "google_drive"))
        search_name = task_cfg.get("drive_search_name", self.zalo_cfg.get("drive_search_name", "thuyvan_daininh")).strip()
        search_base = search_name[:-5] if search_name.lower().endswith(".xlsx") else search_name
        target_filename = f"{search_base}.xlsx"

        candidates = [search_base]
        if "bao cao cho lanh dao" not in search_base.lower():
            candidates.append("Bao cao cho Lanh dao nha may qua Zalo")

        if source_mode == "google_drive":
            folder_url = task_cfg.get("google_drive_folder_url", self.zalo_cfg.get("google_drive_folder_url", "")).strip()
            direct_url = task_cfg.get("google_drive_url", self.zalo_cfg.get("google_drive_url", "")).strip()
            creds_to_use = custom_creds_path or self.checker.credentials_file

            if "/spreadsheets/d/" in folder_url:
                direct_url = folder_url
                folder_url = ""

            # Nếu người dùng đã chỉ định URL trực tiếp của Google Sheet (ví dụ 1bKF31CFCxlejx_GDvhu_7F-IXy5PjzCnmXRgXG_g8EY),
            # ưu tiên tìm file khớp tên 'thuyvan_daininh' mới nhất trong folder trước, nếu chưa đổi tên thì tải thẳng theo Sheet ID
            if folder_url:
                try:
                    return self.checker.find_and_download_from_drive_folder(
                        folder_url=folder_url,
                        search_candidates=candidates,
                        target_filename=target_filename,
                        custom_creds_path=creds_to_use
                    )
                except Exception as e:
                    if direct_url:
                        fid = self.checker.extract_google_file_id(direct_url)
                        out_path = os.path.join(self.checker.temp_dir, target_filename)
                        return self._download_sheet_by_id(fid, out_path, creds_to_use)
                    raise e

            if direct_url:
                fid = self.checker.extract_google_file_id(direct_url)
                out_path = os.path.join(self.checker.temp_dir, target_filename)
                return self._download_sheet_by_id(fid, out_path, creds_to_use)

            raise ValueError("Chưa cấu hình URL Google Sheet / Thư mục Google Drive cho Công việc 4.")

        elif source_mode == "local_file":
            raw_local = task_cfg.get("local_file_path", self.zalo_cfg.get("local_file_path", "")).strip()
            return self.checker.prepare_from_local_folder_or_file(
                raw_local_path=raw_local,
                search_candidates=candidates,
                target_filename=target_filename
            )
        else:
            raise ValueError(f"Chế độ nguồn dữ liệu không hợp lệ: {source_mode}")

    @classmethod
    def parse_recipients_list(cls, task_cfg_or_raw, default_recipient: str = "My Documents") -> list[str]:
        """
        Tách danh sách nhiều Nhóm / Người nhận Zalo từ cấu hình (hỗ trợ ngăn cách bằng dấu ';' hoặc ',' hoặc xuống dòng).
        """
        raw_items = []
        if isinstance(task_cfg_or_raw, dict):
            rcp_list = task_cfg_or_raw.get("recipients")
            rcp_str = str(task_cfg_or_raw.get("recipient_name", "")).strip()
            if rcp_str:
                raw_items.extend(re.split(r"[;,\n]+", rcp_str))
            elif isinstance(rcp_list, list):
                for item in rcp_list:
                    raw_items.extend(re.split(r"[;,\n]+", str(item)))
        elif isinstance(task_cfg_or_raw, list):
            for item in task_cfg_or_raw:
                raw_items.extend(re.split(r"[;,\n]+", str(item)))
        elif isinstance(task_cfg_or_raw, str):
            raw_items.extend(re.split(r"[;,\n]+", task_cfg_or_raw))

        cleaned = []
        seen_low = set()
        for it in raw_items:
            s = it.strip()
            if s and s.lower() not in seen_low:
                cleaned.append(s)
                seen_low.add(s.lower())

        if not cleaned:
            fallback = (default_recipient or "My Documents").strip() or "My Documents"
            return [fallback]
        return cleaned

    def build_message_from_sheet(
        self, task_key: str, task_cfg: dict = None, custom_creds_path: str = None
    ) -> tuple[bool, str, str, dict, list]:
        """
        Đọc sheet 'data' (hoặc 'daininh') từ file 'Bao cao cho Lanh dao nha may qua Zalo', suy luận tổ máy (L3, M3, N3),
        kết hợp giá trị ô D3 nhập tay (nếu có) và kết xuất nội dung tin nhắn báo cáo hoàn chỉnh.
        Trả về: (is_ready, file_path, message_text, summary_dict, warnings_list)
        """
        tasks = self.zalo_cfg.get("tasks", {})
        task_cfg = task_cfg or tasks.get(task_key, {})

        file_path = self.prepare_zalo_excel(task_cfg, custom_creds_path=custom_creds_path)
        preferred_sheet = task_cfg.get("sheet_name", self.zalo_cfg.get("sheet_name", "data")).strip()
        warnings = []

        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = None
        # Tìm khớp tên sheet (hỗ trợ cả 'data', 'daininh', 'đininh' hoặc sheet đầu tiên)
        norm_pref = preferred_sheet.lower().replace("đ", "d")
        for sname in wb.sheetnames:
            norm_s = sname.lower().replace("đ", "d")
            if norm_s == norm_pref or (norm_pref in ("daininh", "dininh") and norm_s == "data"):
                ws = wb[sname]
                break
        if ws is None:
            ws = wb[wb.sheetnames[0]]

        template_str = task_cfg.get("message_template", "").strip()
        if not template_str:
            template_str = (
                self.DEFAULT_MORNING_TEMPLATE if task_key == "khung_0730" else self.DEFAULT_AFTERNOON_TEMPLATE
            )

        # Các ô nhập tay trên giao diện (ưu tiên dùng khi có nhập ở bất kỳ ô nào của 4.1 hoặc 4.2)
        manual_overrides = {}
        for m_key, m_cell in [("manual_d3", "D3"), ("manual_b10", "B10"), ("manual_c10", "C10")]:
            v_str = str(task_cfg.get(m_key, "")).strip()
            if v_str != "":
                manual_overrides[m_cell] = v_str
        if isinstance(task_cfg.get("manual_cells"), dict):
            for mc, mv in task_cfg["manual_cells"].items():
                if mv is not None and str(mv).strip() != "":
                    manual_overrides[str(mc).strip().upper()] = str(mv).strip()

        def _norm_manual_num(s_val: str) -> str:
            s_val = str(s_val).strip()
            if re.match(r"^-?\d+,\d+$", s_val):
                return s_val.replace(",", ".")
            return s_val

        # Xác định 3 ô Tổ máy (Tổng P, P_H1, P_H2), ô Ca trực và ô Hệ thống thiết bị theo khung giờ
        is_afternoon_slot = (task_key == "khung_1630")
        gen_style = task_cfg.get("generator_style", "afternoon" if is_afternoon_slot else "morning")

        raw_gen_cells = str(task_cfg.get("generator_cells", "")).strip()
        if raw_gen_cells:
            parsed_gc = [x.strip().upper() for x in re.split(r"[;,\s]+", raw_gen_cells) if x.strip()]
        else:
            parsed_gc = []

        if len(parsed_gc) >= 3:
            c_tot, c_h1, c_h2 = parsed_gc[0], parsed_gc[1], parsed_gc[2]
        elif is_afternoon_slot and "generator_row" not in task_cfg:
            c_tot, c_h1, c_h2 = "E10", "F10", "G10"
        elif is_afternoon_slot and int(task_cfg.get("generator_row", 10)) == 10:
            c_tot, c_h1, c_h2 = "E10", "F10", "G10"
        else:
            gen_row = int(task_cfg.get("generator_row", 3))
            c_tot, c_h1, c_h2 = f"L{gen_row}", f"M{gen_row}", f"N{gen_row}"

        l_val = _norm_manual_num(manual_overrides[c_tot]) if c_tot in manual_overrides else ws[c_tot].value
        m_val = _norm_manual_num(manual_overrides[c_h1]) if c_h1 in manual_overrides else ws[c_h1].value
        n_val = _norm_manual_num(manual_overrides[c_h2]) if c_h2 in manual_overrides else ws[c_h2].value

        # Nếu ô Tổng P không nhập tay thì tôn trọng định dạng số lẻ '0.0' trên Excel (ví dụ 28.249 -> 28.2)
        if c_tot in manual_overrides:
            tot_decimals = 2
        else:
            tot_nfmt = str(ws[c_tot].number_format or "")
            tot_decimals = 1 if ("0.0" in tot_nfmt and "0.00" not in tot_nfmt) else 2
        to_may_text = self.infer_generator_status(l_val, m_val, n_val, style=gen_style, total_decimals=tot_decimals)

        # Đọc Ca trực & Hệ thống thiết bị (ưu tiên giá trị nhập tay trên giao diện nếu có)
        default_shift_cell = "H10" if is_afternoon_slot else f"O{task_cfg.get('generator_row', 3)}"
        default_equip_cell = "I10" if is_afternoon_slot else f"P{task_cfg.get('generator_row', 3)}"
        shift_cell = str(task_cfg.get("shift_cell", default_shift_cell)).strip().upper()
        equip_cell = str(task_cfg.get("equip_cell", default_equip_cell)).strip().upper()

        manual_ca = manual_overrides.get(shift_cell, "").strip() or task_cfg.get("default_shift_staff", "").strip()
        sheet_ca = ws[shift_cell].value
        if (sheet_ca is None or str(sheet_ca).strip() == "") and not is_afternoon_slot:
            sheet_ca = ws["O2"].value

        if manual_ca != "":
            ca_truc_text = manual_ca
            ca_src = f"{shift_cell} (nhập tay)"
        elif sheet_ca is not None and str(sheet_ca).strip() != "":
            ca_truc_text = str(sheet_ca).strip()
            ca_src = shift_cell
        else:
            ca_truc_text = "..."
            ca_src = shift_cell
            warnings.append(f"Ô {shift_cell} (Ca đêm) đang trống trên sheet và chưa nhập tay trên giao diện.")

        default_eq_word = "Bình thường" if is_afternoon_slot else "bình thường"
        manual_tb = manual_overrides.get(equip_cell, "").strip()
        ui_tb = task_cfg.get("default_equipment_status", default_eq_word).strip()
        sheet_tb = ws[equip_cell].value

        if manual_tb != "" and manual_tb.lower() != default_eq_word.lower():
            thiet_bi_text = manual_tb
            tb_src = f"{equip_cell} (nhập tay)"
        elif sheet_tb is not None and str(sheet_tb).strip() != "":
            thiet_bi_text = str(sheet_tb).strip()
            tb_src = equip_cell
        else:
            thiet_bi_text = manual_tb or ui_tb or default_eq_word
            tb_src = equip_cell

        gen_tag = " (có ô nhập tay)" if any(c in manual_overrides for c in (c_tot, c_h1, c_h2)) else ""
        extracted_cells = {
            f"[{c_tot}, {c_h1}, {c_h2}] Suy luận Tổ máy{gen_tag}": to_may_text,
            f"Ca đêm ({ca_src})": ca_truc_text,
            f"Hệ thống thiết bị ({tb_src})": thiet_bi_text,
        }

        # Hàm thay thế động mọi biến {Ô_EXCEL} hoặc {Ô_EXCEL:định_dạng} trong mẫu tin nhắn
        def replace_token(match: re.Match) -> str:
            token = match.group(1).strip()
            upper_tok = token.upper()

            if upper_tok == "TO_MAY":
                return to_may_text
            if upper_tok in ("CA_TRUC", "CA_DEM", "CA_NGAY", "CA_CHIEU"):
                return ca_truc_text
            if upper_tok == "THIET_BI":
                return thiet_bi_text

            fmt_hint = ""
            cell_coord = upper_tok
            if ":" in token:
                parts = token.split(":", 1)
                cell_coord = parts[0].strip().upper()
                fmt_hint = parts[1].strip()

            if not re.match(r"^[A-Z]{1,2}\d{1,4}$", cell_coord):
                return match.group(0)

            col_letters = re.match(r"^([A-Z]+)", cell_coord).group(1)
            is_manual = cell_coord in manual_overrides
            raw_v = manual_overrides[cell_coord] if is_manual else ws[cell_coord].value
            label_key = f"{cell_coord} (nhập tay)" if is_manual else cell_coord

            if raw_v is None or str(raw_v).strip() == "":
                warnings.append(f"Ô {cell_coord} trên sheet '{ws.title}' hiện đang trống (và chưa nhập tay).")
                extracted_cells[cell_coord] = "TRỐNG ('...')"
                return "..."

            # Xử lý ô kiểu Ngày tháng (ví dụ A2 -> dd/mm, A3 / A10 -> dd/mm/yyyy)
            if isinstance(raw_v, (datetime, date)) or col_letters == "A":
                short_mode = (cell_coord == "A2" and fmt_hint != "dd/mm/yyyy") or (fmt_hint == "dd/mm")
                res = self.format_date_cell(raw_v, short_ddmm=short_mode)
                extracted_cells[label_key] = res
                return res

            if is_manual:
                raw_v = _norm_manual_num(raw_v)

            # Xử lý ô Tổn thất K2 (2 chữ số thập phân, xử lý #DIV/0!)
            if col_letters == "K":
                s_k = str(raw_v).strip()
                if "#" in s_k or "DIV" in s_k.upper():
                    res = "0.00"
                else:
                    num_k = self._to_float_safe(raw_v, 0.0)
                    if not is_manual:
                        nfmt = str(ws[cell_coord].number_format or "")
                        if "%" in nfmt and abs(num_k) < 1.0 and num_k != 0:
                            num_k *= 100.0
                    res = f"{num_k:.2f}"
                extracted_cells[label_key] = res
                return res

            # Xử lý ô Sản lượng lũy kế tháng/năm I2, J2 (có dấu phẩy ngăn cách hàng nghìn: 6,423.6562)
            if cell_coord in ("I2", "J2") or fmt_hint == ",":
                res = self.format_num(raw_v, decimals=4, thousands_sep=True)
                extracted_cells[label_key] = res
                return res

            # Hỗ trợ định dạng số chữ số thập phân tường minh (ví dụ {D10:.1f} hoặc {D10:.2f})
            m_dec = re.match(r"^\.(\d+)f$", fmt_hint)
            dec_places = int(m_dec.group(1)) if m_dec else 4

            # Các ô số thông thường khác (B3, C3, D3, E3, G2, H2, B10, C10, D10...)
            res = self.format_num(raw_v, decimals=dec_places, thousands_sep=False)
            extracted_cells[label_key] = res
            return res

        compiled_msg = re.sub(r"\{([^{}]+)\}", replace_token, template_str)
        # Chuẩn hóa khoảng trắng thừa và dấu chấm lặp nếu có ô trống ('...' + '.')
        compiled_msg = re.sub(r"\.{4,}", "...", compiled_msg)
        lines = [re.sub(r"[ \t]{2,}", " ", ln).strip() for ln in compiled_msg.splitlines()]
        compiled_msg = "\n".join(lines).strip()

        rcp_list = self.parse_recipients_list(task_cfg, self.zalo_cfg.get("default_recipient", "My Documents"))
        summary = {
            "File nguồn": os.path.basename(file_path),
            "Sheet đang đọc": ws.title,
            "Người nhận / Nhóm Zalo": f"{len(rcp_list)} người/nhóm ({'; '.join(rcp_list)})",
            "Các giá trị trích xuất": extracted_cells,
        }
        return len(warnings) == 0, file_path, compiled_msg, summary, warnings

    # @FIXED [29-12-2026]: Chuyển toàn bộ ô công thức (A2, B4:E5 IMPORTRANGE/DUMMYFUNCTION...) trong file Excel CV4.3 sang giá trị thuần (values-only) mà vẫn giữ nguyên định dạng/merge - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    @staticmethod
    def flatten_excel_formulas_to_values(file_path: str) -> int:
        """
        Thay thế mọi ô chứa công thức trong file .xlsx xuất ra bằng giá trị đã tính (values-only),
        giữ nguyên 100% định dạng ô, number_format, border, font, merge cells và độ rộng cột.
        Ghi nguyên tử qua file tạm (.tmp.xlsx) trước khi thay thế file đích.
        """
        wb_val = openpyxl.load_workbook(file_path, data_only=True)
        wb_edit = openpyxl.load_workbook(file_path, data_only=False)
        replaced_count = 0
        try:
            for sname in wb_edit.sheetnames:
                ws_edit = wb_edit[sname]
                ws_val = wb_val[sname]
                for row in ws_edit.iter_rows():
                    for cell in row:
                        raw = cell.value
                        is_formula = (isinstance(raw, str) and raw.startswith("=")) or hasattr(raw, "text")
                        if not is_formula:
                            continue
                        cached = ws_val[cell.coordinate].value
                        if cached is None and isinstance(raw, str):
                            # Dự phòng trích giá trị số ở nhánh fallback của IFERROR(__xludf.DUMMYFUNCTION(...), <num>)
                            m_fb = re.search(r",\s*(-?\d+(?:\.\d+)?)\s*\)\s*$", raw)
                            if m_fb:
                                num = float(m_fb.group(1))
                                cached = int(num) if num.is_integer() else round(num, 6)
                        if isinstance(cached, float):
                            cached = round(cached, 10)
                            if cached.is_integer():
                                cached = int(cached)
                        cell.value = cached
                        replaced_count += 1
                if hasattr(ws_edit, "array_formulae") and isinstance(ws_edit.array_formulae, dict):
                    ws_edit.array_formulae.clear()

            if replaced_count > 0:
                tmp_path = f"{file_path}.tmp.xlsx"
                try:
                    wb_edit.save(tmp_path)
                    os.replace(tmp_path, file_path)
                finally:
                    if os.path.exists(tmp_path):
                        try:
                            os.remove(tmp_path)
                        except Exception:
                            pass
        finally:
            try:
                wb_val.close()
            except Exception:
                pass
            try:
                wb_edit.close()
            except Exception:
                pass
        return replaced_count

    def prepare_cv4_3_file_and_message(
        self, task_cfg: dict = None, custom_creds_path: str = None, now: datetime = None
    ) -> tuple[bool, str, str, dict, list]:
        """
        Chuẩn bị Công việc 4.3:
        - Xuất file Excel (.xlsx) từ Google Sheet ID (mặc định 1wA8Wg7HneXY3_vtm866-35tST2sXwQWLLogqiYeZUVU),
          giữ nguyên tên file gốc trên Google Drive và chuyển toàn bộ công thức sang giá trị thuần (values-only).
        - Sinh tin nhắn kèm theo với ngày cố định là HÔM QUA (dd-1/mm/yyyy):
          'Kính gửi anh sản lượng chốt công tơ cuối ngày dd/mm/yyyy'
        Trả về: (is_ready, file_path, message_text, summary_dict, warnings_list)
        """
        tasks = self.zalo_cfg.get("tasks", {})
        task_cfg = task_cfg or tasks.get("chot_cong_to", {})
        now = now or datetime.now()
        yesterday = now - timedelta(days=1)
        yesterday_str = yesterday.strftime("%d/%m/%Y")
        warnings = []

        source_mode = task_cfg.get("source_mode", "google_drive")
        sheet_id_or_url = (
            task_cfg.get("google_sheet_id")
            or task_cfg.get("google_drive_url")
            or self.DEFAULT_CHOT_CONG_TO_SHEET_ID
        ).strip()

        if source_mode == "local_file":
            raw_local = str(task_cfg.get("local_file_path", "")).strip()
            if not raw_local or not os.path.isfile(raw_local):
                raise FileNotFoundError(f"Không tìm thấy file Excel cục bộ cho CV4.3: {raw_local}")
            original_name = os.path.basename(raw_local)
            file_path = os.path.join(self.checker.temp_dir, original_name)
            if os.path.abspath(raw_local) != os.path.abspath(file_path):
                shutil.copy2(raw_local, file_path)
        else:
            file_path, original_name = self.checker.export_google_sheet_with_original_name(
                sheet_id_or_url=sheet_id_or_url,
                custom_creds_path=custom_creds_path,
                fallback_name="SanLuongChotCongTo.xlsx",
            )

        # Chuyển toàn bộ ô công thức (VD: B4:E5, A2) sang giá trị số/ngày thuần trước khi gửi
        try:
            flat_cnt = self.flatten_excel_formulas_to_values(file_path)
            if flat_cnt > 0:
                print(f"[✓] Đã chuyển {flat_cnt} ô công thức sang giá trị thuần (values-only) trong '{original_name}'")
        except Exception as ex:
            warnings.append(f"Không thể chuyển công thức sang giá trị thuần cho '{original_name}': {ex}")

        # Kiểm tra tính toàn vẹn của file Excel xuất ra
        sheet_names = []
        file_size = os.path.getsize(file_path) if os.path.exists(file_path) else 0
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
            sheet_names = list(wb.sheetnames)
            wb.close()
        except Exception as ex:
            warnings.append(f"Không thể kiểm tra cấu trúc file Excel '{original_name}': {ex}")

        template_str = str(task_cfg.get("message_template", "")).strip() or self.DEFAULT_CHOT_CONG_TO_TEMPLATE
        # Cố định thay thế dd/mm/yyyy bằng ngày HÔM QUA theo đúng nghiệp vụ chốt cuối ngày
        msg_text = self.checker.format_dynamic_date_placeholders(template_str, now)
        msg_text = msg_text.replace("dd/mm/yyyy", yesterday_str).strip()

        rcp_list = self.parse_recipients_list(task_cfg, self.zalo_cfg.get("default_recipient", "My Documents"))
        summary = {
            "File Excel đính kèm": original_name,
            "Dung lượng": f"{file_size:,} bytes",
            "Danh sách Sheet": ", ".join(sheet_names) if sheet_names else "Không xác định",
            "Ngày chốt công tơ (Hôm qua)": yesterday_str,
            "Người nhận / Nhóm Zalo": f"{len(rcp_list)} người/nhóm ({'; '.join(rcp_list)})",
            "Nội dung tin nhắn": msg_text,
        }
        return len(warnings) == 0 and file_size > 0, file_path, msg_text, summary, warnings

    # @FIXED [29-12-2026]: Lọc đúng tiến trình Zalo.exe (tránh nhận nhầm cửa sổ IDE/Chrome có chữ 'zalo' trong tiêu đề) và dùng AttachThreadInput để ép focus cửa sổ Zalo PC trên Windows 11 - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    @staticmethod
    def _get_process_basename(pid: int) -> str:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        h = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
        if not h:
            return ""
        try:
            buf = ctypes.create_unicode_buffer(512)
            sz = ctypes.c_ulong(512)
            if kernel32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(sz)):
                return os.path.basename(buf.value).lower()
            return ""
        finally:
            kernel32.CloseHandle(h)

    @classmethod
    def _find_zalo_pc_window(cls, allow_hidden: bool = False):
        import win32gui
        import win32process

        candidates = []

        def _enum_cb(hwnd, _):
            cls_name = win32gui.GetClassName(hwnd)
            if "Chrome_WidgetWin" not in cls_name:
                return
            title = win32gui.GetWindowText(hwnd).strip()
            if title.lower() != "zalo":
                return
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            proc_name = cls._get_process_basename(pid)
            if proc_name != "zalo.exe":
                return
            is_vis = bool(win32gui.IsWindowVisible(hwnd))
            is_iconic = bool(win32gui.IsIconic(hwnd))
            if not is_vis and not allow_hidden:
                return
            try:
                l, t, r, b = win32gui.GetWindowRect(hwnd)
                area = max(0, r - l) * max(0, b - t)
            except Exception:
                area = 0
            # Ưu tiên: cửa sổ đang hiển thị > đang thu nhỏ (main window) > diện tích lớn nhất (loại popup nhỏ 352x84)
            score = (1 if is_vis else 0, 1 if is_iconic else 0, area)
            candidates.append((score, hwnd))

        win32gui.EnumWindows(_enum_cb, None)
        if not candidates:
            return None
        candidates.sort(key=lambda x: x[0], reverse=True)
        return candidates[0][1]

    @classmethod
    def _bring_window_to_foreground(cls, hwnd) -> bool:
        import ctypes
        import win32con
        import win32gui
        import win32process

        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32

        for _ in range(4):
            try:
                if win32gui.IsIconic(hwnd):
                    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                else:
                    win32gui.ShowWindow(hwnd, win32con.SW_SHOW)

                fg_hwnd = win32gui.GetForegroundWindow()
                if fg_hwnd == hwnd:
                    return True

                cur_tid = kernel32.GetCurrentThreadId()
                fg_tid = win32process.GetWindowThreadProcessId(fg_hwnd)[0] if fg_hwnd else 0
                tgt_tid = win32process.GetWindowThreadProcessId(hwnd)[0]

                attached_fg = False
                attached_tgt = False
                try:
                    if fg_tid and fg_tid != cur_tid:
                        attached_fg = bool(user32.AttachThreadInput(cur_tid, fg_tid, True))
                    if tgt_tid and tgt_tid != cur_tid and tgt_tid != fg_tid:
                        attached_tgt = bool(user32.AttachThreadInput(cur_tid, tgt_tid, True))
                    cls._send_keys_native("%")
                    win32gui.BringWindowToTop(hwnd)
                    win32gui.SetForegroundWindow(hwnd)
                finally:
                    if attached_tgt:
                        user32.AttachThreadInput(cur_tid, tgt_tid, False)
                    if attached_fg:
                        user32.AttachThreadInput(cur_tid, fg_tid, False)
            except Exception:
                pass
            time.sleep(0.35)
            if win32gui.GetForegroundWindow() == hwnd:
                return True
        return win32gui.GetForegroundWindow() == hwnd

    def send_via_zalo_pc(
        self,
        recipients,
        message_text: str,
        auto_send: bool = True,
        attachment_path: str = None,
    ) -> bool:
        """
        Gửi tin nhắn trực tiếp tới 1 hoặc nhiều Nhóm / Người nhận qua ứng dụng Zalo PC (Zalo.exe) cài trên Windows:
        1. Tìm đúng cửa sổ tiến trình Zalo.exe (hoặc gọi Zalo.exe để bung lên từ khay hệ thống)
        2. Ép focus cửa sổ Zalo PC lên tiền cảnh (AttachThreadInput + SW_RESTORE)
        3. Lặp qua từng người/nhóm: ESC -> Ctrl+F -> dán tên -> Enter -> dán nội dung & dán file (nếu có) -> Enter
        """
        import win32gui
        send_keys = self._send_keys_native

        recipient_list = self.parse_recipients_list(recipients, self.zalo_cfg.get("default_recipient", "My Documents"))
        zalo_exe = self.find_zalo_pc_exe(self.zalo_cfg.get("zalo_pc_path", ""))
        if not zalo_exe:
            raise FileNotFoundError(
                "Không tìm thấy phần mềm Zalo PC (Zalo.exe) trên máy tính. "
                "Vui lòng cài đặt Zalo PC hoặc chỉ định đúng đường dẫn Zalo.exe trong mục Công việc 4."
            )

        print(f"[*] [Zalo PC] Đang kích hoạt cửa sổ ứng dụng Zalo PC ({zalo_exe}) cho {len(recipient_list)} người/nhóm...")
        target_hwnd = self._find_zalo_pc_window(allow_hidden=False)
        if not target_hwnd:
            subprocess.Popen([zalo_exe])
            # Chờ cửa sổ chính của Zalo PC xuất hiện (tối đa 15 giây)
            for attempt in range(30):
                target_hwnd = self._find_zalo_pc_window(allow_hidden=(attempt >= 6))
                if target_hwnd:
                    break
                time.sleep(0.5)

        if not target_hwnd:
            raise RuntimeError("Không tìm thấy cửa sổ tiến trình Zalo.exe trên màn hình (có thể Zalo chưa đăng nhập hoặc màn hình Windows đang bị khóa).")

        # Đưa cửa sổ Zalo PC lên tiền cảnh bằng AttachThreadInput
        focused = self._bring_window_to_foreground(target_hwnd)
        print(f"[{'✓' if focused else '!'}] [Zalo PC] Đã nhận diện cửa sổ Zalo.exe (hwnd={target_hwnd}, focused={focused})")
        time.sleep(0.8)

        for r_idx, recipient in enumerate(recipient_list, start=1):
            if win32gui.GetForegroundWindow() != target_hwnd:
                self._bring_window_to_foreground(target_hwnd)
                time.sleep(0.3)

            print(f"[*] [Zalo PC] ({r_idx}/{len(recipient_list)}) Đang tìm hội thoại '{recipient}' (Ctrl+F)...")
            self.copy_text_to_clipboard(recipient.strip())
            time.sleep(0.2)
            send_keys("{ESC}")
            time.sleep(0.2)
            send_keys("^f")
            time.sleep(0.5)
            send_keys("^a{BACKSPACE}")
            time.sleep(0.2)
            send_keys("^v")
            time.sleep(1.5)

            # Nhấn Enter để chọn hội thoại khớp đầu tiên trong danh sách tìm kiếm
            send_keys("{ENTER}")
            time.sleep(1.2)

            # Dán nội dung báo cáo trước (tránh hộp thoại preview file chặn thao tác dán text ở chế độ xem trước)
            if message_text and message_text.strip():
                print(f"[*] [Zalo PC] Đang dán nội dung báo cáo vào khung chat '{recipient}'...")
                self.copy_text_to_clipboard(message_text)
                time.sleep(0.3)
                send_keys("^v")
                time.sleep(0.8)
                if auto_send:
                    print(f"[*] [Zalo PC] Đang nhấn Enter để gửi tin nhắn tới '{recipient}'...")
                    send_keys("{ENTER}")
                    time.sleep(1.0)

            # Nếu có file đính kèm (Công việc 4.3), dán file qua CF_HDROP + Preferred DropEffect
            if attachment_path and os.path.exists(attachment_path):
                print(f"[*] [Zalo PC] Đang dán file đính kèm '{os.path.basename(attachment_path)}' vào khung chat '{recipient}'...")
                self.copy_file_to_clipboard(attachment_path)
                time.sleep(0.35)
                send_keys("^v")
                time.sleep(1.8)
                if auto_send:
                    print(f"[*] [Zalo PC] Đang nhấn Enter để gửi file đính kèm tới '{recipient}'...")
                    send_keys("{ENTER}")
                    time.sleep(1.5)

            if not auto_send:
                print(f"[!] [Zalo PC] Chế độ Xem trước đang bật: Đã dán sẵn nội dung{' & file đính kèm' if attachment_path else ''} vào ô chat '{recipient}' (chưa nhấn Enter gửi).")
                continue

            print(f"[✓] [Zalo PC] ({r_idx}/{len(recipient_list)}) Đã gửi thành công tới '{recipient}' qua ứng dụng Zalo PC!")

        return True

    def run_zalo_task(self, task_key: str, override_auto_send: bool = None) -> bool:
        """
        Thực thi trọn vẹn chu trình gửi báo cáo Zalo tới 1 hoặc nhiều Nhóm / Người nhận cho khung giờ tương ứng.
        """
        tasks = self.zalo_cfg.get("tasks", {})
        if task_key not in tasks:
            raise ValueError(f"Không tìm thấy cấu hình khung giờ Zalo: {task_key}")

        task_cfg = tasks[task_key]
        task_name = task_cfg.get("name", f"Báo cáo Zalo ({task_key})")
        recipient_list = self.parse_recipients_list(task_cfg, self.zalo_cfg.get("default_recipient", "My Documents"))
        rcp_display = "; ".join(recipient_list)

        auto_send = (
            bool(self.zalo_cfg.get("auto_send", True))
            if override_auto_send is None
            else bool(override_auto_send)
        )

        print("=" * 68)
        print(f"BẮT ĐẦU CÔNG VIỆC 4: {task_name.upper()}")
        print(
            f"Thời điểm chạy: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')} | "
            f"Phương thức: Zalo PC (Zalo.exe) | Gửi tới ({len(recipient_list)}): {rcp_display}"
        )
        print("=" * 68)

        is_excel_task = (task_key == "chot_cong_to") or (task_cfg.get("task_type") == "excel_file")
        attachment_path = None
        if is_excel_task:
            is_ready, file_path, msg_text, summary, warnings = self.prepare_cv4_3_file_and_message(task_cfg)
            attachment_path = file_path
            print(f" -> File Excel xuất từ Google Sheet: {file_path} ({summary.get('Dung lượng', '')})")
        else:
            is_ready, file_path, msg_text, summary, warnings = self.build_message_from_sheet(task_key, task_cfg)
            print(f" -> File dữ liệu: {file_path} (Sheet: {summary['Sheet đang đọc']})")
        if warnings:
            print(" -> Lưu ý dữ liệu:")
            for w in warnings:
                print(f"      ! {w}")

        print("\n--- NỘI DUNG TIN NHẮN SẼ GỬI QUA ZALO PC ---")
        print(msg_text)
        if attachment_path:
            print(f"[Đính kèm Excel]: {os.path.basename(attachment_path)}")
        print("--------------------------------------------\n")

        # Luôn copy sẵn vào Clipboard để tiện sử dụng
        try:
            self.copy_text_to_clipboard(msg_text)
        except Exception:
            pass

        return self.send_via_zalo_pc(
            recipient_list, msg_text, auto_send=auto_send, attachment_path=attachment_path
        )


if __name__ == "__main__":
    if sys.stdout.encoding != "utf-8":
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass

    base_dir = os.path.dirname(os.path.abspath(__file__))
    config_path = os.path.join(base_dir, "config.json")
    with open(config_path, "r", encoding="utf-8-sig") as f:
        cfg = json.load(f)

    t_arg = sys.argv[1] if len(sys.argv) > 1 else "khung_0730"
    dry_flag = "--dry-run" in sys.argv

    sender = ZaloReportSender(cfg, base_dir)
    sender.run_zalo_task(t_arg, override_auto_send=(False if dry_flag else None))
