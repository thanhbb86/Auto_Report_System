import os
import sys
import time
import json
import openpyxl
from datetime import datetime
from playwright.sync_api import sync_playwright

from app_paths import get_data_dir, resolve_credentials_path
from nsmo_data_checker import NSMODataChecker


class WebFormFiller:
    """
    Module tự động hóa Công việc 3: Tự động đọc dữ liệu từ Google Sheets / Excel (Google Drive API hoặc Thư mục máy tính)
    và điền vào 3 trang Web Form định kỳ (01:10, 07:10, 13:10, 19:10):
      - Công việc 3.1 (cv3_1): Cục KTAT & MTCN - Bộ Công Thương (https://hothuydien.atmt.gov.vn)
      - Công việc 3.2 (cv3_2): Hệ thống CSDL Thủy điện Việt Nam - Bộ Công Thương (https://thuydienvietnam.vn)
      - Công việc 3.3 (cv3_3): Hệ thống Kỹ thuật PMIS - QLKT VNPD (https://qlkt.vnpd.vn)
    """

    HOTHUYDIEN_FIELD_MAP = [
        ("B2", "level_upstream", "Mực nước hiện tại (m)"),
        ("C2", "capacity_free", "Dung tích hồ còn trống (m³)"),
        ("D2", "flow_upstream", "Lưu lượng về hồ (m³/s)"),
        ("E2", "expected_increase", "Dự kiến lưu lượng về hạ du 12h tới (m³/s)"),
        ("F2", "expected_discharge", "Dự kiến mực nước hồ 12h tới (m)"),
        ("G2", "flow_generator", "Lưu lượng qua tổ máy (m³/s)"),
        ("H2", "flow_discharge", "Lưu lượng qua cửa xả (m³/s)"),
        ("I2", "flow_downstream", "Lưu lượng về hạ du (m³/s)"),
    ]

    # Ánh xạ 12 mục (3.5.1 -> 3.5.12) trên bảng Handsontable 'Nhập liệu thủ công' của thuydienvietnam.vn
    # Cấu trúc tuple: (Ô Excel, Chỉ số cột mặc định, Từ khóa tiêu đề cột trên web, Tên hiển thị, Mặc định nếu trống)
    # Lưu ý mục 3.5.2 (C2 - Dung tích hồ chứa triệu m³): Bỏ qua nhập trực tiếp vì web tự tính theo quan hệ Z-W khi nhập B2.
    THUYDIENVIETNAM_FIELD_MAP = [
        ("B2", 4, "Mực nước hồ chứa", "Mực nước hồ chứa (m)", None),
        ("D2", 6, "Lưu lượng đến", "Lưu lượng đến (m³/s)", None),
        ("E2", 7, "Lưu lượng tràn tự do", "Lưu lượng tràn tự do (m³/s)", "0"),
        ("F2", 8, "Lưu lượng qua cửa xả", "Lưu lượng qua cửa xả (m³/s)", "0"),
        ("G2", 9, "Lưu lượng thủy điện", "Lưu lượng thủy điện (m³/s)", None),
        ("H2", 10, "dòng chảy tối thiểu", "Lưu lượng xả duy trì dòng chảy tối thiểu (m³/s)", "0"),
        ("I2", 11, "Lưu lượng về hạ du", "Lưu lượng về hạ du (m³/s)", None),
        ("J2", 12, "Mực nước hồ dự kiến", "Mực nước hồ dự kiến 12 giờ tới (m)", None),
        ("K2", 13, "về hạ du trong 12 giờ", "Dự kiến lưu lượng về hạ du trong 12 giờ tới (m³/s)", None),
        ("L2", 14, "về hồ trong 12 giờ", "Dự kiến lưu lượng về hồ trong 12 giờ tới (m³/s)", None),
        ("M2", 15, "Lượng mưa tại đập", "Lượng mưa tại đập (mm)", "0"),
    ]

    # Ánh xạ 14 mục (3.4.1 -> 3.4.14) trên bảng Thủy văn 24h của PMIS QLKT (https://qlkt.vnpd.vn)
    # Cấu trúc tuple: (Ô Excel, Chỉ số cột dữ liệu bên phải 0..13, Từ khóa tiêu đề cột trên web, Tên hiển thị, Mặc định nếu trống)
    # Lưu ý mục 3.4.11 (cột 10 - Khối lượng nước vào hồ) & 3.4.12 (cột 11 - Khối lượng nước ra): KHÔNG NHẬP.
    PMIS_FIELD_MAP = [
        ("B2", 0, "Mực nước theo quy trình", "Mực nước theo quy trình (m)", None),
        ("C2", 1, "Mực nước thượng lưu", "Mực nước thượng lưu (m)", None),
        ("D2", 2, "Lưu lượng về hồ", "Lưu lượng về hồ (m3/s)", None),
        ("E2", 3, "Mực nước hạ lưu", "Mực nước hạ lưu (m)", None),
        ("F2", 4, "Lưu lượng chạy máy", "Lưu lượng chạy máy (m3/s)", "0"),
        ("G2", 5, "Lưu lượng nước xả", "Lưu lượng nước xả (m3/s)", "0"),
        ("H2", 6, "Tổng lưu lượng ra", "Tổng lưu lượng ra (m3/s)", None),
        ("I2", 7, "Số cửa xả mặt", "Số cửa xả mặt", "0"),
        ("J2", 8, "Dung tích hữu ích (", "Dung tích hữu ích (tr.m3)", None),
        ("K2", 9, "Dung tích hữu ích theo quy trình", "Dung tích hữu ích theo quy trình (tr.m3)", None),
        ("N2", 12, "Công suất", "Công suất", "0"),
        ("O2", 13, "Dòng chảy tối thiểu", "Dòng chảy tối thiểu (m3/s)", "0"),
    ]

    def __init__(self, config: dict, base_dir: str = None):
        self.config = config
        self.wf_cfg = config.get("webform_config", {})
        self.base_dir = base_dir or str(get_data_dir())
        self.profile_dir = os.path.join(self.base_dir, "browser_profile_webform")
        self.profile_dir_cv3_2 = os.path.join(self.base_dir, "browser_profile_webform_3_2")
        self.profile_dir_cv3_3 = os.path.join(self.base_dir, "browser_profile_webform_3_3")
        self.screenshot_dir = os.path.join(self.base_dir, "logs", "screenshots")
        os.makedirs(self.profile_dir, exist_ok=True)
        os.makedirs(self.profile_dir_cv3_2, exist_ok=True)
        os.makedirs(self.profile_dir_cv3_3, exist_ok=True)
        os.makedirs(self.screenshot_dir, exist_ok=True)

        raw_creds = (
            self.wf_cfg.get("credentials_file")
            or config.get("nsmo_config", {}).get("credentials_file")
            or ""
        )
        creds_file = str(resolve_credentials_path(raw_creds))
        self.checker = NSMODataChecker(self.base_dir, creds_file)

    @staticmethod
    def format_number_for_web(val, decimals: int = 4) -> str:
        """
        Chuẩn hóa giá trị số để nhập lên Web Form (dùng dấu chấm '.' thập phân, loại bỏ sai số float).
        Ví dụ: 204.897 -> '204.897', 42436.0 -> '42436', 0.0 -> '0'.
        """
        if val is None or str(val).strip() == "":
            return ""
        if isinstance(val, (int, float)):
            num = round(float(val), decimals)
        else:
            raw = str(val).strip().replace(",", ".")
            num = round(float(raw), decimals)
        text = f"{num:.{decimals}f}".rstrip("0").rstrip(".")
        return text if text != "-0" and text != "" else "0"

    @staticmethod
    def format_number_comma_vn(val, decimals: int = 3) -> str:
        """
        Chuẩn hóa giá trị số sang định dạng dấu phẩy thập phân ',' cho hệ thống PMIS QLKT (qlkt.vnpd.vn).
        Ví dụ: 204.791 -> '204,791', 205.0 -> '205', 0.037892 -> '0,038', 0.0 -> '0'.
        """
        dot_str = WebFormFiller.format_number_for_web(val, decimals=decimals)
        return dot_str.replace(".", ",")

    @staticmethod
    def resolve_measurement_time(override_time: str = None, now: datetime = None) -> str:
        """
        Xác định 'Giờ đo' (định dạng HH:00):
        - Nếu chạy tự động lúc 01:10, 07:10, 13:10, 19:10 -> trả về tương ứng '01:00', '07:00', '13:00', '19:00'.
        - Nếu người dùng chọn giờ cụ thể khi chạy thử (ví dụ '07:00') -> dùng giờ đó.
        """
        if override_time and override_time.strip() and "tự động" not in override_time.lower() and "auto" not in override_time.lower():
            clean = override_time.strip()
            if ":" in clean:
                parts = clean.split(":")
                return f"{int(parts[0]):02d}:{int(parts[1]):02d}"
            return f"{int(clean):02d}:00"

        now = now or datetime.now()
        return f"{now.hour:02d}:00"

    @staticmethod
    def resolve_slot_time_4x(override_time: str = None, now: datetime = None) -> str:
        """
        Xác định dòng mốc giờ nhập liệu cố định trong 4 khung ('01:00', '07:00', '13:00', '19:00')
        cho bảng Nhập liệu thủ công (Công việc 3.2 - thuydienvietnam.vn):
        - Nếu chạy tự động lúc 01:10 -> '01:00', 07:10 -> '07:00', 13:10 -> '13:00', 19:10 -> '19:00'.
        - Nếu người dùng bấm chạy thủ công ở giờ bất kỳ (ví dụ 14:45), tự động khớp về mốc gần nhất đã qua ('13:00').
        - Nếu người dùng chọn tường minh 1 trong 4 mốc trên giao diện, dùng đúng mốc đó.
        """
        if override_time and override_time.strip() and "tự động" not in override_time.lower() and "auto" not in override_time.lower():
            clean = override_time.strip()
            if ":" in clean:
                parts = clean.split(":")
                formatted = f"{int(parts[0]):02d}:{int(parts[1]):02d}"
            else:
                formatted = f"{int(clean):02d}:00"
            if formatted in ("01:00", "07:00", "13:00", "19:00"):
                return formatted

        now = now or datetime.now()
        hr = now.hour
        if 1 <= hr < 7:
            return "01:00"
        elif 7 <= hr < 13:
            return "07:00"
        elif 13 <= hr < 19:
            return "13:00"
        else:
            return "19:00"

    def _save_screenshot(self, page, prefix: str):
        try:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            path = os.path.join(self.screenshot_dir, f"{prefix}_{ts}.png")
            use_full = not (prefix.startswith("cv3_2") or prefix.startswith("cv3_3"))
            page.screenshot(path=path, full_page=use_full)
            print(f" -> Đã lưu ảnh chụp màn hình: {path}")
        except Exception:
            pass

    def prepare_task_excel(self, task_key: str, task_cfg: dict, custom_creds_path: str = None) -> str:
        """
        Tải hoặc sao chép file Excel dữ liệu nguồn từ Google Drive API (ưu tiên) hoặc Thư mục máy tính (local_file).
        """
        source_mode = task_cfg.get("source_mode", "google_drive")
        default_map = {
            "cv3_1": "thuyvan_hothuydien",
            "cv3_2": "thuyvan_thuydienvietnam",
            "cv3_3": "thuyvan_pmis",
        }
        default_search = default_map.get(task_key, "thuyvan_hothuydien")
        search_name = task_cfg.get("drive_search_name", default_search).strip()
        if search_name.lower().endswith(".xlsx"):
            search_base = search_name[:-5]
        else:
            search_base = search_name
        target_filename = f"{search_base}.xlsx"

        if source_mode == "google_drive":
            folder_url = task_cfg.get("google_drive_folder_url", "").strip()
            direct_url = task_cfg.get("google_drive_url", "").strip()
            creds_to_use = custom_creds_path or self.checker.credentials_file

            # Nếu người dùng dán nhầm link file Google Sheets vào ô Folder URL, tự động nhận biết
            if "/spreadsheets/d/" in folder_url and not direct_url:
                direct_url = folder_url
                folder_url = ""

            if folder_url or os.path.exists(creds_to_use):
                try:
                    return self.checker.find_and_download_from_drive_folder(
                        folder_url=folder_url,
                        search_candidates=[search_base],
                        target_filename=target_filename,
                        custom_creds_path=creds_to_use
                    )
                except Exception as e:
                    if direct_url:
                        fid = self.checker.extract_google_file_id(direct_url)
                        out_path = os.path.join(self.checker.temp_dir, target_filename)
                        return self.checker.download_file_by_id(fid, out_path, is_google_sheet=True)
                    raise e

            if direct_url:
                fid = self.checker.extract_google_file_id(direct_url)
                out_path = os.path.join(self.checker.temp_dir, target_filename)
                return self.checker.download_file_by_id(fid, out_path, is_google_sheet=True)

            raise ValueError("Chưa cấu hình URL Google Drive cho phần việc này.")

        elif source_mode == "local_file":
            raw_local = task_cfg.get("local_file_path", "").strip()
            return self.checker.prepare_from_local_folder_or_file(
                raw_local_path=raw_local,
                search_candidates=[search_base],
                target_filename=target_filename
            )
        else:
            raise ValueError(f"Chế độ nguồn dữ liệu không hợp lệ: {source_mode}")

    def prepare_and_validate_task(
        self, task_key: str, task_cfg: dict, custom_creds_path: str = None
    ) -> tuple[bool, str, dict, dict, list]:
        """Hàm điều phối kiểm tra dữ liệu nguồn cho từng công việc con của Công việc 3."""
        if task_key == "cv3_1":
            return self.prepare_and_validate_cv3_1(task_cfg, custom_creds_path=custom_creds_path)
        elif task_key == "cv3_2":
            return self.prepare_and_validate_cv3_2(task_cfg, custom_creds_path=custom_creds_path)
        elif task_key == "cv3_3":
            return self.prepare_and_validate_cv3_3(task_cfg, custom_creds_path=custom_creds_path)
        raise NotImplementedError(f"Chưa hỗ trợ kiểm tra dữ liệu cho mã công việc: {task_key}")

    def prepare_and_validate_cv3_1(
        self, task_cfg: dict, custom_creds_path: str = None
    ) -> tuple[bool, str, dict, dict, list]:
        """
        Đọc và kiểm tra 8 ô dữ liệu (B2 -> I2) trên sheet 'hothuydien' của file 'thuyvan_hothuydien'.
        Trả về: (is_valid, file_path, field_values_by_html_id, summary_dict, errors_list)
        """
        file_path = self.prepare_task_excel("cv3_1", task_cfg, custom_creds_path=custom_creds_path)
        sheet_target = task_cfg.get("sheet_name", "hothuydien").strip()
        errors = []
        field_values = {}
        readable_metrics = {}

        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
        except Exception as e:
            return False, file_path, {}, {"Tên file": os.path.basename(file_path)}, [f"Không thể mở file Excel: {e}"]

        if sheet_target in wb.sheetnames:
            ws = wb[sheet_target]
        else:
            ws = wb[wb.sheetnames[0]]
            if sheet_target:
                errors.append(
                    f"Không tìm thấy sheet '{sheet_target}' trong file (các sheet hiện có: {wb.sheetnames})."
                )

        for cell_addr, html_id, label_vn in self.HOTHUYDIEN_FIELD_MAP:
            raw_val = ws[cell_addr].value
            if raw_val is None or str(raw_val).strip() == "":
                errors.append(f"Ô {cell_addr} ({label_vn}) đang bị trống.")
                readable_metrics[f"[{cell_addr}] {label_vn}"] = "TRỐNG (Lỗi)"
            else:
                try:
                    formatted = self.format_number_for_web(raw_val)
                    field_values[html_id] = formatted
                    readable_metrics[f"[{cell_addr}] {label_vn}"] = formatted
                except (ValueError, TypeError):
                    errors.append(f"Ô {cell_addr} ({label_vn}) không phải số hợp lệ: '{raw_val}'.")
                    readable_metrics[f"[{cell_addr}] {label_vn}"] = f"LỖI ('{raw_val}')"

        summary = {
            "File dữ liệu nguồn": os.path.basename(file_path),
            "Sheet đọc dữ liệu": ws.title,
            "Hồ chứa": task_cfg.get("reservoir_name", "Bắc Bình"),
            "8 Thông số thủy văn (B2 -> I2)": readable_metrics,
        }
        return len(errors) == 0, file_path, field_values, summary, errors

    def prepare_and_validate_cv3_2(
        self, task_cfg: dict, custom_creds_path: str = None
    ) -> tuple[bool, str, dict, dict, list]:
        """
        Đọc và kiểm tra các ô dữ liệu (B2 -> M2) trên sheet 'thuydienvietnam' của file 'thuyvan_thuydienvietnam':
        - Ô C2 (Dung tích hồ chứa): Ghi nhận để tham khảo/dự phòng, bỏ qua nhập trực tiếp vì web tự tính từ B2.
        - Ô M2 (Lượng mưa tại đập): Nếu trống trên sheet sẽ mặc định điền '0'.
        Trả về: (is_valid, file_path, field_values_by_cell, summary_dict, errors_list)
        """
        file_path = self.prepare_task_excel("cv3_2", task_cfg, custom_creds_path=custom_creds_path)
        sheet_target = task_cfg.get("sheet_name", "thuydienvietnam").strip()
        errors = []
        field_values = {}
        readable_metrics = {}

        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
        except Exception as e:
            return False, file_path, {}, {"Tên file": os.path.basename(file_path)}, [f"Không thể mở file Excel: {e}"]

        if sheet_target in wb.sheetnames:
            ws = wb[sheet_target]
        else:
            ws = wb[wb.sheetnames[0]]
            if sheet_target:
                errors.append(
                    f"Không tìm thấy sheet '{sheet_target}' trong file (các sheet hiện có: {wb.sheetnames})."
                )

        # Kiểm tra thêm C2 (tự động tính trên web, quy đổi m3 -> triệu m3 nếu cần dự phòng)
        raw_c2 = ws["C2"].value
        c2_million_fallback = ""
        if raw_c2 is not None and str(raw_c2).strip() != "":
            try:
                c2_float = float(str(raw_c2).strip().replace(",", "."))
                if c2_float > 1000:
                    c2_million_fallback = self.format_number_for_web(c2_float / 1_000_000.0, decimals=6)
                else:
                    c2_million_fallback = self.format_number_for_web(c2_float, decimals=6)
            except (ValueError, TypeError):
                pass
        field_values["_C2_fallback_million"] = c2_million_fallback

        for cell_addr, default_col, header_kw, label_vn, default_if_empty in self.THUYDIENVIETNAM_FIELD_MAP:
            if cell_addr == "D2":
                # Hiển thị dòng C2 ngay đúng thứ tự B2 -> C2 -> D2 trong bảng tóm tắt để người dùng dễ đối chiếu
                c2_note = f"Bỏ qua - Web tự động tính (~{c2_million_fallback} triệu m³)" if c2_million_fallback else "Bỏ qua - Web tự động tính"
                readable_metrics["[C2] Dung tích hồ chứa (triệu m³)"] = c2_note

            raw_val = ws[cell_addr].value
            if raw_val is None or str(raw_val).strip() == "":
                if default_if_empty is not None:
                    field_values[cell_addr] = default_if_empty
                    readable_metrics[f"[{cell_addr}] {label_vn}"] = f"{default_if_empty} (mặc định khi ô trống)"
                else:
                    errors.append(f"Ô {cell_addr} ({label_vn}) đang bị trống.")
                    readable_metrics[f"[{cell_addr}] {label_vn}"] = "TRỐNG (Lỗi)"
            else:
                try:
                    formatted = self.format_number_for_web(raw_val, decimals=4)
                    field_values[cell_addr] = formatted
                    readable_metrics[f"[{cell_addr}] {label_vn}"] = formatted
                except (ValueError, TypeError):
                    errors.append(f"Ô {cell_addr} ({label_vn}) không phải số hợp lệ: '{raw_val}'.")
                    readable_metrics[f"[{cell_addr}] {label_vn}"] = f"LỖI ('{raw_val}')"

        summary = {
            "File dữ liệu nguồn": os.path.basename(file_path),
            "Sheet đọc dữ liệu": ws.title,
            "Hồ chứa": task_cfg.get("reservoir_name", "Bắc Bình"),
            "12 Chỉ tiêu bảng Nhập liệu thủ công (B2 -> M2)": readable_metrics,
        }
        return len(errors) == 0, file_path, field_values, summary, errors

    def prepare_and_validate_cv3_3(
        self, task_cfg: dict, custom_creds_path: str = None
    ) -> tuple[bool, str, dict, dict, list]:
        """
        Đọc và kiểm tra 12 ô dữ liệu cần nhập (B2 -> K2, N2, O2) trên sheet 'pmis' của file 'thuyvan_pmis':
        - Chuẩn hóa sang dấu phẩy thập phân ',' tương thích hàm checkInputNumber() của PMIS QLKT.
        - Bỏ qua không nhập L2 (Khối lượng nước vào hồ) và M2 (Khối lượng nước ra) theo đúng quy trình.
        """
        file_path = self.prepare_task_excel("cv3_3", task_cfg, custom_creds_path=custom_creds_path)
        sheet_target = task_cfg.get("sheet_name", "pmis").strip()
        errors = []
        field_values = {}
        readable_metrics = {}

        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
        except Exception as e:
            return False, file_path, {}, {"Tên file": os.path.basename(file_path)}, [f"Không thể mở file Excel: {e}"]

        if sheet_target in wb.sheetnames:
            ws = wb[sheet_target]
        else:
            ws = wb[wb.sheetnames[0]]
            if sheet_target:
                errors.append(
                    f"Không tìm thấy sheet '{sheet_target}' trong file (các sheet hiện có: {wb.sheetnames})."
                )

        for cell_addr, default_col, header_kw, label_vn, default_if_empty in self.PMIS_FIELD_MAP:
            if cell_addr == "N2":
                readable_metrics["[L2] Khối lượng nước vào hồ (tr.m3)"] = "Không nhập (Bỏ qua)"
                readable_metrics["[M2] Khối lượng nước ra (tr.m3)"] = "Không nhập (Bỏ qua)"

            raw_val = ws[cell_addr].value
            if raw_val is None or str(raw_val).strip() == "":
                if default_if_empty is not None:
                    field_values[cell_addr] = default_if_empty
                    readable_metrics[f"[{cell_addr}] {label_vn}"] = f"{default_if_empty} (mặc định khi ô trống)"
                else:
                    errors.append(f"Ô {cell_addr} ({label_vn}) đang bị trống.")
                    readable_metrics[f"[{cell_addr}] {label_vn}"] = "TRỐNG (Lỗi)"
            else:
                try:
                    formatted = self.format_number_comma_vn(raw_val, decimals=3)
                    field_values[cell_addr] = formatted
                    readable_metrics[f"[{cell_addr}] {label_vn}"] = formatted
                except (ValueError, TypeError):
                    errors.append(f"Ô {cell_addr} ({label_vn}) không phải số hợp lệ: '{raw_val}'.")
                    readable_metrics[f"[{cell_addr}] {label_vn}"] = f"LỖI ('{raw_val}')"

        summary = {
            "File dữ liệu nguồn": os.path.basename(file_path),
            "Sheet đọc dữ liệu": ws.title,
            "Phân hệ & Hồ chứa": f"{task_cfg.get('subsystem_name', 'Quản lý sản xuất điện')} ➔ {task_cfg.get('reservoir_name', 'BẮC BÌNH')}",
            "14 Chỉ tiêu bảng Thủy văn 24h PMIS (B2 -> O2)": readable_metrics,
        }
        return len(errors) == 0, file_path, field_values, summary, errors

    # @FIXED [05-11-2026]: Đồng bộ trường Giờ đo trên hothuydien.atmt.gov.vn qua jQuery bootstrap-timepicker - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    def _set_hothuydien_time(self, page, target_time_str: str):
        """
        Thiết lập trường 'Giờ đo' (ví dụ: '01:00', '07:00', '13:00', '19:00') trên hothuydien.atmt.gov.vn:
        - Giải pháp 1 (Chính xác tuyệt đối): Gọi trực tiếp đối tượng jQuery bootstrap-timepicker gắn trên input[name='time']
          (tp.hour = HH; tp.minute = MM; tp.update()), giúp đồng bộ cả popup đồng hồ lẫn sự kiện change của form.
        - Giải pháp 2 (Dự phòng thao tác chuột theo đúng quy trình thủ công):
          Click biểu tượng đồng hồ -> điền Giờ -> điền Phút = 30 -> nhấn mũi tên giảm phút về 00.
        """
        parts = target_time_str.split(":")
        hr_int = int(parts[0])
        min_int = int(parts[1]) if len(parts) > 1 else 0
        expected_str = f"{hr_int:02d}:{min_int:02d}"

        # Giải pháp 1: Đồng bộ trực tiếp qua API nội bộ của plugin bootstrap-timepicker
        applied = page.evaluate(
            """({hr, mn}) => {
                if (window.jQuery) {
                    const $inp = window.jQuery("input[name='time']");
                    const tp = $inp.data('timepicker');
                    if (tp) {
                        tp.hour = hr;
                        tp.minute = mn;
                        tp.update();
                        return $inp.val();
                    }
                }
                return "";
            }""",
            {"hr": hr_int, "mn": min_int}
        )

        current_val = page.locator("input[name='time']").first.input_value().strip()
        if current_val == expected_str or applied == expected_str:
            print(f"[✓] Đã thiết lập 'Giờ đo' = '{current_val}' qua Bootstrap Timepicker.")
            return

        # Giải pháp 2 (Dự phòng thao tác giao diện đồng hồ: Giờ -> Phút 30 -> Giảm về 00)
        print("[*] Đang thực hiện nhập 'Giờ đo' qua biểu tượng đồng hồ (nhập 30 phút -> giảm về 00)...")
        clock_btn = page.locator("input[name='time'] ~ span button, button.btn-default").first
        clock_btn.click()
        time.sleep(0.5)

        hr_box = page.locator("input.bootstrap-timepicker-hour").first
        min_box = page.locator("input.bootstrap-timepicker-minute").first
        dec_min_btn = page.locator("a[data-action='decrementMinute']").first

        hr_box.click()
        hr_box.fill(f"{hr_int:02d}")
        hr_box.dispatch_event("change")
        time.sleep(0.2)

        min_box.click()
        min_box.fill("30")
        min_box.dispatch_event("change")
        time.sleep(0.2)

        # Nhấn nút giảm phút cho đến khi về đúng phút mục tiêu (00)
        for _ in range(6):
            val_now = page.locator("input[name='time']").first.input_value().strip()
            if val_now == expected_str:
                break
            dec_min_btn.click()
            time.sleep(0.2)

        # Đóng popup đồng hồ bằng cách click nhẹ ra nhãn tiêu đề
        page.locator("body").click(position={"x": 10, "y": 10})
        time.sleep(0.2)
        final_val = page.locator("input[name='time']").first.input_value().strip()
        print(f"[✓] Giá trị ô 'Giờ đo' sau khi thao tác đồng hồ: '{final_val}'")

    # @FIXED [05-11-2026]: Sửa lỗi dừng ở màn hình tìm kiếm cho Web Form Thủy văn 3.1 bằng direct URL &do=form và fallback Thêm mới - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    def run_cv3_1_hothuydien(
        self,
        task_cfg: dict,
        override_time: str = None,
        override_auto_submit: bool = None
    ) -> bool:
        """
        Thực thi trọn vẹn chu trình Công việc 3.1:
        1. Đọc & kiểm tra 8 ô B2 -> I2 từ sheet 'hothuydien' (file 'thuyvan_hothuydien')
        2. Đăng nhập https://hothuydien.atmt.gov.vn/admincp/default.aspx?page=login
        3. Vào Số liệu quan trắc -> Thêm mới
        4. Chọn Hồ chứa = Bắc Bình, Ngày đo = Hôm nay (ô xanh trên lịch), Giờ đo = HH:00 -> Tải dữ liệu
        5. Điền 8 thông số thủy văn (B2 -> I2) vào 8 trường tương ứng
        6. Nhấn nút 'Đồng ý' để lưu báo cáo
        """
        task_name = task_cfg.get("name", "Công việc 3.1: Hồ thủy điện Bộ Công Thương (atmt.gov.vn)")
        target_time_str = self.resolve_measurement_time(
            override_time or task_cfg.get("test_measurement_time", "Tự động (HH:00)")
        )
        today_str = datetime.now().strftime("%Y-%m-%d")

        print("=" * 68)
        print(f"BẮT ĐẦU: {task_name.upper()}")
        print(f"Thời điểm chạy: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')} | Ngày đo: {today_str} | Giờ đo: {target_time_str}")
        print("=" * 68)

        print("\n[BƯỚC 1] Đọc và kiểm tra 8 ô dữ liệu (B2 -> I2) trên sheet 'hothuydien'...")
        is_valid, file_path, field_values, summary, errors = self.prepare_and_validate_cv3_1(task_cfg)

        for k, v in summary.items():
            if isinstance(v, dict):
                print(f" -> {k}:")
                for sub_k, sub_v in v.items():
                    print(f"      + {sub_k}: {sub_v}")
            else:
                print(f" -> {k}: {v}")

        if not is_valid:
            err_msg = "\n - ".join(errors)
            raise ValueError(f"Dữ liệu nguồn Công việc 3.1 CHƯA HỢP LỆ:\n - {err_msg}")
        print("[✓] Đã đọc đủ 8/8 chỉ tiêu thủy văn hợp lệ!")

        username = task_cfg.get("username", "").strip()
        password = task_cfg.get("password", "").strip()
        if not username or not password:
            raise ValueError("Chưa nhập Tài khoản / Mật khẩu cho trang hothuydien.atmt.gov.vn!")

        login_url = task_cfg.get(
            "login_url", "https://hothuydien.atmt.gov.vn/admincp/default.aspx?page=login"
        )
        monitoring_url = task_cfg.get(
            "monitoring_url", "https://hothuydien.atmt.gov.vn/admincp/default.aspx?page=hp_monitoring"
        )
        reservoir_name = task_cfg.get("reservoir_name", "Bắc Bình").strip()

        headless = bool(task_cfg.get("headless", self.wf_cfg.get("headless", False)))
        auto_submit = (
            bool(task_cfg.get("auto_submit", self.wf_cfg.get("auto_submit", True)))
            if override_auto_submit is None
            else bool(override_auto_submit)
        )
        channel = self.wf_cfg.get("browser_channel", "chrome")

        print(f"\n[BƯỚC 2] Khởi động trình duyệt ({channel.upper()}, Headless={headless})...")
        with sync_playwright() as p:
            try:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=self.profile_dir,
                    channel=channel,
                    headless=headless,
                    viewport={"width": 1366, "height": 860},
                    args=["--start-maximized"]
                )
            except Exception:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=self.profile_dir,
                    channel="msedge",
                    headless=headless,
                    viewport={"width": 1366, "height": 860}
                )

            try:
                page = context.pages[0] if context.pages else context.new_page()

                # 1. Đăng nhập
                print(f"[*] Đang truy cập trang đăng nhập: {login_url}")
                page.goto(login_url, wait_until="domcontentloaded", timeout=60000)
                time.sleep(1.5)

                if page.locator("#username, input[name='username']").count() > 0 and page.locator(
                    "#username, input[name='username']"
                ).first.is_visible():
                    print(f"[*] Đang đăng nhập với tài khoản: {username}...")
                    page.locator("#username, input[name='username']").first.fill(username)
                    page.locator("#password, input[name='password']").first.fill(password)
                    page.locator(
                        "input[type='submit'][value='Đăng nhập'], input[type='submit'], button:has-text('Đăng nhập')"
                    ).first.click()
                    try:
                        page.wait_for_url(lambda u: "page=login" not in u.lower(), timeout=20000)
                    except Exception:
                        pass
                    time.sleep(2.0)

                    if "page=login" in page.url.lower() and page.locator("#username").count() > 0:
                        self._save_screenshot(page, "cv3_1_login_failed")
                        raise RuntimeError("Đăng nhập hothuydien.atmt.gov.vn thất bại! Vui lòng kiểm tra lại User/Pass.")
                    print("[✓] Đăng nhập thành công vào hệ thống Cục KTAT & MTCN - Bộ Công Thương!")
                else:
                    print("[✓] Phiên đăng nhập hothuydien.atmt.gov.vn vẫn còn hiệu lực.")

                # 2. Mở trực tiếp Form nhập Số liệu quan trắc (&do=form)
                form_url = f"{monitoring_url}&do=form" if "&do=" not in monitoring_url else monitoring_url
                print(f"[*] Đang mở form nhập 'Số liệu quan trắc': {form_url}")
                page.goto(form_url, wait_until="domcontentloaded", timeout=60000)
                time.sleep(2.0)

                # Nếu phiên hết hạn bị chuyển về login
                if "page=login" in page.url.lower() and page.locator("#username").count() > 0:
                    print("[*] Phiên hết hạn, đang đăng nhập lại...")
                    page.locator("#username").fill(username)
                    page.locator("#password").fill(password)
                    page.locator("input[type='submit']").first.click()
                    time.sleep(2.0)
                    page.goto(form_url, wait_until="domcontentloaded", timeout=60000)
                    time.sleep(2.0)

                # Nếu đang ở trang danh sách thay vì trang form, tìm click nút 'Thêm mới'
                proj_sel = page.locator("#project_id, select[name='project_id']")
                if proj_sel.count() == 0 or not proj_sel.first.is_visible():
                    add_btn = page.locator("a:has-text('Thêm mới'), button:has-text('Thêm mới')")
                    if add_btn.count() > 0 and add_btn.first.is_visible():
                        print("[*] Đang nhấn nút '+ Thêm mới'...")
                        add_btn.first.click()
                        time.sleep(2.0)

                # Chờ ô chọn Hồ chứa xuất hiện
                proj_sel.first.wait_for(state="visible", timeout=25000)

                # 4. Chọn Hồ chứa = Bắc Bình (ảnh 3)
                print(f"[*] Đang chọn Hồ chứa: '{reservoir_name}'...")
                page.locator("#project_id, select[name='project_id']").first.select_option(label=reservoir_name)
                time.sleep(0.5)

                # 5. Chọn Ngày đo = Ngày hiện tại (click biểu tượng lịch -> chọn ô ngày hôm nay màu xanh, ảnh 4)
                print(f"[*] Đang chọn Ngày đo trên lịch: {today_str}...")
                cal_btn = page.locator("input[name='date'] ~ span button, button.btn-danger").first
                try:
                    cal_btn.click()
                    time.sleep(0.5)
                    today_cell = page.locator("td.day.today, td.day.active")
                    if today_cell.count() > 0 and today_cell.first.is_visible():
                        today_cell.first.click()
                        time.sleep(0.4)
                except Exception:
                    pass

                date_val = page.locator("input[name='date']").first.input_value().strip()
                if date_val != today_str:
                    page.locator("input[name='date']").first.fill(today_str)
                    page.locator("input[name='date']").first.dispatch_event("change")
                    date_val = page.locator("input[name='date']").first.input_value().strip()
                print(f"[✓] Đã chọn 'Ngày đo' = '{date_val}'.")

                # 6. Thiết lập Giờ đo (ảnh 5)
                self._set_hothuydien_time(page, target_time_str)

                # 7. Nhấp nút 'Tải dữ liệu' để mở 8 trường nhập liệu thủy văn
                print("[*] Đang nhấn nút 'Tải dữ liệu' để mở bảng nhập thông số thủy văn...")
                load_btn = page.locator("button:has-text('Tải dữ liệu'), input[value*='Tải dữ liệu']").first
                load_btn.click()
                page.locator("#level_upstream").wait_for(state="visible", timeout=25000)
                time.sleep(1.0)
                print("[✓] Đã mở thành công form nhập 8 thông số thủy văn!")

                # 8. Điền lần lượt 8 ô từ B2 -> I2 lên Web Form (mục 3.3.1 -> 3.3.8)
                print("[*] Đang điền 8 chỉ tiêu thủy văn lên Web Form...")
                for cell_addr, html_id, label_vn in self.HOTHUYDIEN_FIELD_MAP:
                    val_str = field_values[html_id]
                    inp = page.locator(f"#{html_id}, input[name='{html_id}']").first
                    inp.click()
                    inp.fill("")
                    inp.fill(val_str)
                    inp.dispatch_event("change")
                    print(f"    + [{cell_addr}] {label_vn} (#{html_id}) = {val_str}")

                time.sleep(1.0)
                self._save_screenshot(page, "cv3_1_before_submit")

                # 9. Nhấp nút 'Đồng ý' (mục 3.4)
                if not auto_submit:
                    print("[!] Chế độ Xem trước (không tự bấm 'Đồng ý') đang bật. Dừng sau khi điền đủ 8 ô.")
                    if not headless:
                        print(" -> Giữ cửa sổ 8 giây để bạn quan sát các số liệu vừa điền...")
                        time.sleep(8)
                    return True

                print("[*] Đang nhấn nút 'Đồng ý' để lưu số liệu quan trắc...")
                page.on("dialog", lambda dialog: dialog.accept())
                agree_btn = page.locator(
                    "button.btn-danger:has-text('Đồng ý'), button:has-text('Đồng ý'), input[value='Đồng ý']"
                ).first
                agree_btn.click()
                time.sleep(3.0)

                self._save_screenshot(page, "cv3_1_submitted")
                print(f"[✓] HOÀN TẤT CÔNG VIỆC 3.1! Đã gửi số liệu giờ {target_time_str} ngày {today_str} lên hothuydien.atmt.gov.vn!")
                time.sleep(2)
            finally:
                context.close()

        return True

    def run_cv3_2_thuydienvietnam(
        self,
        task_cfg: dict,
        override_time: str = None,
        override_auto_submit: bool = None
    ) -> bool:
        """
        Thực thi trọn vẹn chu trình Công việc 3.2 (https://thuydienvietnam.vn):
        1. Đọc & kiểm tra các ô B2 -> M2 trên sheet 'thuydienvietnam' (file 'thuyvan_thuydienvietnam')
        2. Đăng nhập https://thuydienvietnam.vn/login.html (theo tài khoản trong config.json)
        3. Mở kết quả tìm kiếm hồ chứa Bắc Bình (#timkiemnhom/62e1baaf632062c3ac6e68) -> nhấn dấu '...' cạnh Bắc Bình
        4. Nhấn biểu tượng menu 4 ô vuông (#hcqt-group-tab) -> chọn 'Nhập liệu thủ công' (#hcqt-nhaplieu-tab)
        5. Xác định đúng dòng mốc giờ (01:00, 07:00, 13:00, 19:00) của ngày hôm nay trên bảng Handsontable:
           - Điền B2 vào cột 'Mực nước hồ chứa (m)' -> chờ hệ thống tự nội suy cột 'Dung tích hồ chứa (triệu m³)'
           - Điền tiếp D2 -> M2 vào các cột tương ứng (bỏ qua C2 vì tự động tính)
        6. Nhấn nút 'Lưu' (fnNhapLieu.saveNltcHandson()) để lưu dữ liệu lên hệ thống Bộ Công Thương
        """
        task_name = task_cfg.get("name", "Công việc 3.2: CSDL Thủy điện Việt Nam (thuydienvietnam.vn)")
        target_time_str = self.resolve_slot_time_4x(
            override_time or task_cfg.get("test_measurement_time", "Tự động (01/07/13/19h)")
        )
        today_vn = datetime.now().strftime("%d/%m/%Y")

        print("=" * 68)
        print(f"BẮT ĐẦU: {task_name.upper()}")
        print(f"Thời điểm chạy: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')} | Ngày: {today_vn} | Dòng giờ nhập: {target_time_str}")
        print("=" * 68)

        print("\n[BƯỚC 1] Đọc và kiểm tra dữ liệu (B2 -> M2) trên sheet 'thuydienvietnam'...")
        is_valid, file_path, field_values, summary, errors = self.prepare_and_validate_cv3_2(task_cfg)

        for k, v in summary.items():
            if isinstance(v, dict):
                print(f" -> {k}:")
                for sub_k, sub_v in v.items():
                    print(f"      + {sub_k}: {sub_v}")
            else:
                print(f" -> {k}: {v}")

        if not is_valid:
            err_msg = "\n - ".join(errors)
            raise ValueError(f"Dữ liệu nguồn Công việc 3.2 CHƯA HỢP LỆ:\n - {err_msg}")
        print("[✓] Đã đọc đầy đủ bộ thông số thủy văn hợp lệ cho thuydienvietnam.vn!")

        username = task_cfg.get("username", "").strip()
        password = task_cfg.get("password", "").strip()
        if not username or not password:
            raise ValueError("Chưa nhập Tài khoản / Mật khẩu cho trang thuydienvietnam.vn!")

        login_url = task_cfg.get("login_url", "https://thuydienvietnam.vn/login.html")
        search_url = task_cfg.get(
            "monitoring_url", "https://thuydienvietnam.vn/index.html#timkiemnhom/62e1baaf632062c3ac6e68"
        )
        reservoir_name = task_cfg.get("reservoir_name", "Bắc Bình").strip()

        headless = bool(task_cfg.get("headless", self.wf_cfg.get("headless", False)))
        auto_submit = (
            bool(task_cfg.get("auto_submit", self.wf_cfg.get("auto_submit", True)))
            if override_auto_submit is None
            else bool(override_auto_submit)
        )
        channel = self.wf_cfg.get("browser_channel", "chrome")

        print(f"\n[BƯỚC 2] Khởi động trình duyệt ({channel.upper()}, Headless={headless})...")
        with sync_playwright() as p:
            try:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=self.profile_dir_cv3_2,
                    channel=channel,
                    headless=headless,
                    viewport={"width": 1540, "height": 880},
                    args=["--start-maximized"]
                )
            except Exception:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=self.profile_dir_cv3_2,
                    channel="msedge",
                    headless=headless,
                    viewport={"width": 1540, "height": 880}
                )

            try:
                page = context.pages[0] if context.pages else context.new_page()

                # 1. Đăng nhập thuydienvietnam.vn
                print(f"[*] Đang truy cập trang đăng nhập: {login_url}")
                page.goto(login_url, wait_until="domcontentloaded", timeout=60000)
                time.sleep(1.5)

                if page.locator("#usName").count() > 0 and page.locator("#usName").first.is_visible():
                    print(f"[*] Đang đăng nhập với tài khoản: {username}...")
                    page.locator("#usName").first.fill(username)
                    page.locator("#paWord").first.fill(password)
                    login_btn = page.locator(
                        "button:has-text('Đăng nhập'), div.btn-login, a:has-text('Đăng nhập'), input[type='submit']"
                    )
                    if login_btn.count() > 0 and login_btn.first.is_visible():
                        login_btn.first.click()
                    else:
                        page.locator("#paWord").first.press("Enter")

                    page.wait_for_url("**/index.html**", timeout=30000)
                    time.sleep(2.5)
                    print("[✓] Đăng nhập thành công vào Hệ thống CSDL Thủy điện Việt Nam!")
                else:
                    print("[✓] Đã ở trang chính thuydienvietnam.vn.")

                # Đảm bảo đối tượng User đã đăng nhập (nếu bị đẩy lại login.html thì đăng nhập lại)
                if "login.html" in page.url.lower():
                    page.locator("#usName").first.fill(username)
                    page.locator("#paWord").first.fill(password)
                    page.locator("#paWord").first.press("Enter")
                    page.wait_for_url("**/index.html**", timeout=30000)
                    time.sleep(2.5)

                # 2. Mở kết quả tìm kiếm Bắc Bình & nhấp dấu '...' bên phải chữ Bắc Bình (ảnh 1 & ảnh 2)
                print(f"[*] Đang điều hướng đến hồ chứa '{reservoir_name}': {search_url}")
                page.goto(search_url, wait_until="domcontentloaded", timeout=60000)
                time.sleep(2.5)

                dots_btn = page.locator("i.fa-ellipsis-h")
                if dots_btn.count() > 0 and dots_btn.first.is_visible():
                    print(f"[*] Đang nhấp vào biểu tượng '...' bên phải hồ chứa '{reservoir_name}'...")
                    dots_btn.first.click()
                    time.sleep(2.5)
                else:
                    print(f"[*] Đang mở chi tiết hồ chứa '{reservoir_name}' trực tiếp...")
                    page.evaluate(
                        "fnHoChua.loadHoChuaDetail('0b92a4c6-baba-440d-9249-cfde32ff63b3', '2231', 'Bắc Bình')"
                    )
                    time.sleep(2.5)

                # 3. Nhấp vào biểu tượng cửa sổ 4 ô vuông (#hcqt-group-tab) -> chọn 'Nhập liệu thủ công' (ảnh 3)
                print("[*] Đang mở menu công cụ ➔ chọn 'Nhập liệu thủ công'...")
                grp_tab = page.locator("#hcqt-group-tab")
                if grp_tab.count() > 0 and grp_tab.first.is_visible():
                    grp_tab.first.click()
                    time.sleep(0.6)
                    nl_item = page.locator("#hcqt-nhaplieu-tab, a:has-text('Nhập liệu thủ công')")
                    if nl_item.count() > 0 and nl_item.first.is_visible():
                        nl_item.first.click()
                    else:
                        page.evaluate("fnNhapLieu.loadView()")
                else:
                    page.evaluate("fnNhapLieu.loadView()")

                # Chờ bảng Handsontable 'handsonNltcHoChua' khởi tạo xong với đầy đủ 4 dòng giờ
                page.wait_for_function(
                    "() => !!(window['handsonNltcHoChua'] && window['handsonNltcHoChua'].countRows && window['handsonNltcHoChua'].countRows() >= 3)",
                    timeout=30000
                )
                time.sleep(1.5)
                print("[✓] Đã mở thành công cửa sổ 'NHẬP LIỆU THỦ CÔNG'!")

                # 4. Đảm bảo ô chọn ngày (#nltc-fromdate) là ngày hiện tại (dd/mm/yyyy)
                current_web_date = page.evaluate(
                    """() => {
                        const el = document.querySelector('#nltc-fromdate');
                        return el ? el.value.trim() : '';
                    }"""
                )
                if current_web_date and current_web_date != today_vn:
                    print(f"[*] Đang đồng bộ ngày trên bảng từ '{current_web_date}' sang hôm nay '{today_vn}'...")
                    page.evaluate(
                        """(todayStr) => {
                            const parts = todayStr.split('/');
                            const dt = new Date(Number(parts[2]), Number(parts[1]) - 1, Number(parts[0]));
                            const picker = window.jQuery('#nltc-fromdate').data('kendoDatePicker');
                            if (picker) {
                                picker.value(dt);
                                fnNhapLieu.genHandsonHoChua();
                            }
                        }""",
                        today_vn
                    )
                    time.sleep(2.0)

                # 5. Xác định đúng dòng mốc thời gian (01:00, 07:00, 13:00, 19:00) và vị trí từng cột trên bảng
                grid_meta = page.evaluate(
                    """(targetHour) => {
                        const hot = window['handsonNltcHoChua'];
                        const rows = hot.countRows();
                        const cols = hot.countCols();
                        let targetRow = -1;
                        const availableHours = [];
                        for (let r = 2; r < rows; r++) {
                            const h = String(hot.getDataAtCell(r, 3) || '').trim();
                            availableHours.push(h);
                            if (h === targetHour) {
                                targetRow = r;
                            }
                        }
                        const headers = [];
                        for (let c = 0; c < cols; c++) {
                            headers.push(String(hot.getDataAtCell(1, c) || '').trim());
                        }
                        return { targetRow, availableHours, headers, dateCell: String(hot.getDataAtCell(2, 2) || '') };
                    }""",
                    target_time_str
                )

                target_row = grid_meta["targetRow"]
                headers = grid_meta["headers"]
                if target_row < 0:
                    self._save_screenshot(page, "cv3_2_row_not_found")
                    raise RuntimeError(
                        f"Không tìm thấy dòng mốc giờ '{target_time_str}' trên bảng Nhập liệu thủ công "
                        f"(các dòng hiện có: {grid_meta['availableHours']})."
                    )

                print(f"[✓] Đã xác định dòng nhập liệu: hàng index={target_row} (Ngày {grid_meta['dateCell']} - Giờ {target_time_str}).")

                # Hàm tìm cột theo từ khóa tiêu đề (dự phòng đúng chỉ số cột mặc định nếu tiêu đề đổi chữ)
                def resolve_col_index(default_idx: int, keyword: str) -> int:
                    kw_low = keyword.lower()
                    for idx, h_text in enumerate(headers):
                        if kw_low in h_text.lower():
                            return idx
                    return default_idx

                # 6. Điền B2 (Mực nước hồ chứa) trước tiên để kích hoạt AJAX tự tính C2 (Dung tích hồ chứa triệu m³)
                b2_val = field_values["B2"]
                col_muc_nuoc = resolve_col_index(4, "Mực nước hồ chứa")
                col_dung_tich = resolve_col_index(5, "Dung tích hồ chứa")

                print(f"[*] Đang điền [B2] Mực nước hồ chứa (m) = {b2_val} (cột {col_muc_nuoc})...")
                old_b2 = page.evaluate(
                    "({r, c}) => window['handsonNltcHoChua'].getDataAtCell(r, c)",
                    {"r": target_row, "c": col_muc_nuoc}
                )
                # Nếu giá trị cũ trùng hệt giá trị mới mà cột Dung tích đang trống, xóa nhẹ rồi đặt lại để kích hoạt tinhDungTich
                if str(old_b2 or "").strip() == b2_val:
                    cur_dt = page.evaluate(
                        "({r, c}) => window['handsonNltcHoChua'].getDataAtCell(r, c)",
                        {"r": target_row, "c": col_dung_tich}
                    )
                    if cur_dt is None or str(cur_dt).strip() == "":
                        page.evaluate(
                            "({r, c, val}) => fnNhapLieu.tinhDungTich(r, c, val)",
                            {"r": target_row, "c": col_muc_nuoc, "val": b2_val}
                        )
                else:
                    page.evaluate(
                        "({r, c, val}) => window['handsonNltcHoChua'].setDataAtCell(r, c, val)",
                        {"r": target_row, "c": col_muc_nuoc, "val": b2_val}
                    )

                # Chờ tối đa 3.5 giây để hàm fnNhapLieu.tinhDungTich điền xong cột 5 (Dung tích hồ chứa triệu m³)
                auto_dt_val = None
                for _ in range(14):
                    time.sleep(0.25)
                    auto_dt_val = page.evaluate(
                        "({r, c}) => window['handsonNltcHoChua'].getDataAtCell(r, c)",
                        {"r": target_row, "c": col_dung_tich}
                    )
                    if auto_dt_val is not None and str(auto_dt_val).strip() != "":
                        break

                if auto_dt_val is not None and str(auto_dt_val).strip() != "":
                    print(f"    + [C2 - Tự động tính] Dung tích hồ chứa (triệu m³) = {auto_dt_val}")
                elif field_values.get("_C2_fallback_million"):
                    fb = field_values["_C2_fallback_million"]
                    page.evaluate(
                        "({r, c, val}) => window['handsonNltcHoChua'].setDataAtCell(r, c, val)",
                        {"r": target_row, "c": col_dung_tich, "val": fb}
                    )
                    print(f"    + [C2 - Dự phòng quy đổi] Dung tích hồ chứa (triệu m³) = {fb}")

                # 7. Điền tiếp 10 cột còn lại từ D2 -> M2 (mục 3.5.3 -> 3.5.12)
                print("[*] Đang điền các thông số thủy văn tiếp theo (D2 -> M2)...")
                for cell_addr, default_col, header_kw, label_vn, _ in self.THUYDIENVIETNAM_FIELD_MAP:
                    if cell_addr == "B2":
                        continue
                    val_str = field_values[cell_addr]
                    col_idx = resolve_col_index(default_col, header_kw)
                    page.evaluate(
                        "({r, c, val}) => window['handsonNltcHoChua'].setDataAtCell(r, c, val)",
                        {"r": target_row, "c": col_idx, "val": val_str}
                    )
                    print(f"    + [{cell_addr}] {label_vn} (cột {col_idx}) = {val_str}")

                page.evaluate("() => window['handsonNltcHoChua'].render()")
                time.sleep(1.0)
                self._save_screenshot(page, "cv3_2_before_submit")

                change_count = page.evaluate("() => (window['dataChangeNltc'] || []).length")
                print(f"[*] Tổng số ô thay đổi đã ghi nhận vào bộ đệm lưu (dataChangeNltc): {change_count}")

                # 8. Nhấp nút 'Lưu' (mục 3.6)
                if not auto_submit:
                    print("[!] Chế độ Xem trước (không tự bấm 'Lưu') đang bật. Dừng sau khi điền đủ dòng số liệu.")
                    if not headless:
                        print(" -> Giữ cửa sổ 8 giây để bạn quan sát bảng Nhập liệu thủ công...")
                        time.sleep(8)
                    return True

                if change_count == 0:
                    print("[✓] Toàn bộ số liệu tại dòng giờ này trên web đã khớp 100% với dữ liệu nguồn (không cần ghi đè).")
                    return True

                print("[*] Đang nhấn nút 'Lưu' để cập nhật số liệu hồ chứa...")
                save_btn = page.locator(
                    "div.home-btn-blue:has-text('Lưu'), div[onclick*='saveNltcHandson'], button:has-text('Lưu')"
                )
                if save_btn.count() > 0 and save_btn.first.is_visible():
                    save_btn.first.click()
                else:
                    page.evaluate("fnNhapLieu.saveNltcHandson()")

                # Chờ thanh loading '#pat-loading-tinhtoan' ẩn đi và thông báo toastr xuất hiện
                page.wait_for_function(
                    """() => {
                        const ld = document.querySelector('#pat-loading-tinhtoan');
                        return !ld || ld.classList.contains('hide');
                    }""",
                    timeout=30000
                )
                time.sleep(2.0)

                err_toast = page.locator("#toast-container .toast-error")
                if err_toast.count() > 0 and err_toast.first.is_visible():
                    err_txt = err_toast.first.inner_text().strip()
                    self._save_screenshot(page, "cv3_2_save_error")
                    raise RuntimeError(f"Hệ thống thuydienvietnam.vn báo lỗi khi Lưu: {err_txt}")

                self._save_screenshot(page, "cv3_2_submitted")
                print(
                    f"[✓] HOÀN TẤT CÔNG VIỆC 3.2! Đã lưu số liệu khung {target_time_str} ngày {today_vn} lên thuydienvietnam.vn!"
                )
                time.sleep(2)
            finally:
                context.close()

        return True

    def run_cv3_3_pmis(
        self,
        task_cfg: dict,
        override_time: str = None,
        override_auto_submit: bool = None
    ) -> bool:
        """
        Thực thi trọn vẹn chu trình Công việc 3.3 (https://qlkt.vnpd.vn/qlkt/tmsLogin.jsf):
        1. Đọc & kiểm tra 12 ô (B2 -> K2, N2, O2) trên sheet 'pmis' (file 'thuyvan_pmis'), bỏ qua L2 & M2
        2. Đăng nhập https://qlkt.vnpd.vn/qlkt/tmsLogin.jsf (theo tài khoản trong config.json, Phân hệ: Quản lý sản xuất điện)
        3. Mở Vận hành -> Thủy văn 24h (https://qlkt.vnpd.vn/qlkt/sxd/tv_hochua_24h.jsf)
        4. Chọn Hồ chứa = BẮC BÌNH
        5. Xác định đúng dòng mốc thời gian (01:00, 07:00, 13:00, 19:00) trong bảng Thủy văn 24h:
           - Nhấp biểu tượng cây bút đầu dòng (.ui-row-editor-pencil) để bật chế độ nhập liệu trên dòng đó
           - Điền 12 thông số (B2 -> K2, bỏ qua L2 & M2, điền N2 & O2) định dạng dấu phẩy thập phân
        6. Nhấp vào biểu tượng dấu tích Lưu đầu dòng (.ui-row-editor-check) để lưu số liệu
        """
        task_name = task_cfg.get("name", "Công việc 3.3: PMIS - QLKT VNPD (qlkt.vnpd.vn)")
        target_time_str = self.resolve_slot_time_4x(
            override_time or task_cfg.get("test_measurement_time", "Tự động (01/07/13/19h)")
        )
        today_vn = datetime.now().strftime("%d/%m/%Y")

        print("=" * 68)
        print(f"BẮT ĐẦU: {task_name.upper()}")
        print(f"Thời điểm chạy: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')} | Ngày: {today_vn} | Dòng giờ nhập: {target_time_str}")
        print("=" * 68)

        print("\n[BƯỚC 1] Đọc và kiểm tra dữ liệu (B2 -> O2) trên sheet 'pmis'...")
        is_valid, file_path, field_values, summary, errors = self.prepare_and_validate_cv3_3(task_cfg)

        for k, v in summary.items():
            if isinstance(v, dict):
                print(f" -> {k}:")
                for sub_k, sub_v in v.items():
                    print(f"      + {sub_k}: {sub_v}")
            else:
                print(f" -> {k}: {v}")

        if not is_valid:
            err_msg = "\n - ".join(errors)
            raise ValueError(f"Dữ liệu nguồn Công việc 3.3 CHƯA HỢP LỆ:\n - {err_msg}")
        print("[✓] Đã đọc đầy đủ 12 chỉ tiêu thủy văn hợp lệ cho hệ thống PMIS QLKT!")

        username = task_cfg.get("username", "").strip()
        password = task_cfg.get("password", "").strip()
        if not username or not password:
            raise ValueError("Chưa nhập Tài khoản / Mật khẩu cho trang qlkt.vnpd.vn!")

        login_url = task_cfg.get("login_url", "https://qlkt.vnpd.vn/qlkt/tmsLogin.jsf")
        monitoring_url = task_cfg.get("monitoring_url", "https://qlkt.vnpd.vn/qlkt/sxd/tv_hochua_24h.jsf")
        subsystem_name = task_cfg.get("subsystem_name", "Quản lý sản xuất điện").strip()
        reservoir_name = task_cfg.get("reservoir_name", "BẮC BÌNH").strip()

        headless = bool(task_cfg.get("headless", self.wf_cfg.get("headless", False)))
        auto_submit = (
            bool(task_cfg.get("auto_submit", self.wf_cfg.get("auto_submit", True)))
            if override_auto_submit is None
            else bool(override_auto_submit)
        )
        channel = self.wf_cfg.get("browser_channel", "chrome")

        print(f"\n[BƯỚC 2] Khởi động trình duyệt ({channel.upper()}, Headless={headless})...")
        with sync_playwright() as p:
            try:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=self.profile_dir_cv3_3,
                    channel=channel,
                    headless=headless,
                    ignore_https_errors=True,
                    viewport={"width": 1600, "height": 900},
                    args=["--start-maximized", "--ignore-certificate-errors"]
                )
            except Exception:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=self.profile_dir_cv3_3,
                    channel="msedge",
                    headless=headless,
                    ignore_https_errors=True,
                    viewport={"width": 1600, "height": 900},
                    args=["--ignore-certificate-errors"]
                )

            try:
                page = context.pages[0] if context.pages else context.new_page()

                # Helper thực hiện đăng nhập nếu đang ở màn hình tmsLogin
                def perform_pmis_login_if_needed():
                    user_inp = page.locator("input[id$='userName'], input[name*='userName']")
                    if user_inp.count() > 0 and user_inp.first.is_visible():
                        print(f"[*] Đang đăng nhập qlkt.vnpd.vn với User='{username}', Phân hệ='{subsystem_name}'...")
                        user_inp.first.fill(username)
                        page.locator("input[type='password']").first.fill(password)

                        # Chọn Phân hệ = Quản lý sản xuất điện
                        sub_sel = page.locator("select")
                        if sub_sel.count() > 0:
                            try:
                                sub_sel.first.select_option(label=subsystem_name)
                            except Exception:
                                page.evaluate(
                                    """(targetSub) => {
                                        for (const s of document.querySelectorAll('select')) {
                                            for (const o of s.options) {
                                                if (o.text.trim().toLowerCase().includes(targetSub.toLowerCase())) {
                                                    s.value = o.value;
                                                    s.dispatchEvent(new Event('change', { bubbles: true }));
                                                    return;
                                                }
                                            }
                                        }
                                    }""",
                                    subsystem_name
                                )
                        time.sleep(0.4)
                        page.locator("button:has-text('Đăng nhập'), input[value='Đăng nhập']").first.click()
                        try:
                            page.wait_for_url(lambda u: "tmsLogin" not in u.lower(), timeout=20000)
                        except Exception:
                            pass
                        time.sleep(2.5)

                        if page.locator("input[id$='userName']").count() > 0 and page.locator("input[id$='userName']").first.is_visible():
                            self._save_screenshot(page, "cv3_3_login_failed")
                            raise RuntimeError("Đăng nhập qlkt.vnpd.vn thất bại! Vui lòng kiểm tra lại User/Password.")
                        print("[✓] Đăng nhập thành công vào hệ thống PMIS - QLKT VNPD!")

                # 1. Truy cập trang đăng nhập
                print(f"[*] Đang truy cập: {login_url}")
                page.goto(login_url, wait_until="domcontentloaded", timeout=60000)
                time.sleep(1.5)
                perform_pmis_login_if_needed()

                # 2. Mở mục Vận hành -> Thủy văn 24h
                print(f"[*] Đang mở trang 'Thủy văn 24h': {monitoring_url}")
                page.goto(monitoring_url, wait_until="domcontentloaded", timeout=60000)
                time.sleep(2.5)

                # Nếu phiên cũ hết hạn bị chuyển về form đăng nhập thì đăng nhập lại rồi vào Thủy văn 24h
                if page.locator("input[id$='userName']").count() > 0 and page.locator("input[id$='userName']").first.is_visible():
                    perform_pmis_login_if_needed()
                    page.goto(monitoring_url, wait_until="domcontentloaded", timeout=60000)
                    time.sleep(2.5)

                # Dự phòng: Nếu trang vẫn ở rpt_DV_day_sum.jsf, điều hướng qua menu Vận hành -> Thủy văn 24h
                if "tv_hochua_24h" not in page.url.lower():
                    print("[*] Đang điều hướng qua thanh menu 'Vận hành' -> 'Thủy văn 24h'...")
                    van_hanh_item = page.locator("a:has-text('Vận hành'), span:has-text('Vận hành')")
                    if van_hanh_item.count() > 0:
                        try:
                            van_hanh_item.first.hover()
                            time.sleep(0.5)
                            van_hanh_item.first.click()
                            time.sleep(1.0)
                            tv_item = page.locator("a:has-text('Thủy văn 24h'), a[href*='tv_hochua_24h']")
                            if tv_item.count() > 0:
                                tv_item.first.click()
                                time.sleep(2.5)
                        except Exception:
                            pass

                # 3. Chọn Hồ chứa = BẮC BÌNH (ảnh 2)
                print(f"[*] Đang chọn Hồ chứa: '{reservoir_name}'...")
                ho_sel = page.locator("select[id$='cbxHoChua']")
                ho_sel.first.wait_for(state="visible", timeout=25000)

                matched_opt = page.evaluate(
                    """(targetName) => {
                        const sel = document.querySelector("select[id$='cbxHoChua']");
                        if (!sel) return null;
                        const norm = targetName.trim().toUpperCase();
                        for (const o of sel.options) {
                            if (o.text.trim().toUpperCase().includes(norm) || norm.includes(o.text.trim().toUpperCase())) {
                                return { val: o.value, text: o.text.trim(), already: sel.value === o.value };
                            }
                        }
                        return null;
                    }""",
                    reservoir_name
                )
                if not matched_opt:
                    raise RuntimeError(f"Không tìm thấy hồ chứa '{reservoir_name}' trong danh sách thả xuống trên PMIS.")

                if not matched_opt["already"]:
                    ho_sel.first.select_option(value=matched_opt["val"])
                    # Chờ PrimeFaces AJAX nạp lại bảng formMain:timeMeter
                    try:
                        page.wait_for_function(
                            "() => !window.PrimeFaces || !window.PrimeFaces.ajax || window.PrimeFaces.ajax.Queue.isEmpty()",
                            timeout=15000
                        )
                    except Exception:
                        pass
                    time.sleep(2.0)
                print(f"[✓] Đã chọn Hồ chứa = '{matched_opt['text']}'.")

                # Đảm bảo ô Ngày (id_startDate_input) là ngày hiện tại (dd/mm/yyyy)
                start_date_inp = page.locator("input[id$='id_startDate_input']")
                if start_date_inp.count() > 0 and start_date_inp.first.is_visible():
                    cur_d = start_date_inp.first.input_value().strip()
                    if cur_d and cur_d != today_vn:
                        print(f"[*] Đang cập nhật Ngày đo từ '{cur_d}' sang hôm nay '{today_vn}'...")
                        start_date_inp.first.click()
                        start_date_inp.first.fill(today_vn)
                        start_date_inp.first.press("Enter")
                        try:
                            page.wait_for_function(
                                "() => !window.PrimeFaces || !window.PrimeFaces.ajax || window.PrimeFaces.ajax.Queue.isEmpty()",
                                timeout=15000
                            )
                        except Exception:
                            pass
                        time.sleep(2.0)

                # @FIXED [31-12-2026]: PrimeFaces updateRow() trên qlkt.vnpd.vn làm mất thuộc tính data-ri sau khi lưu -> định vị dòng dự phòng theo rowIdx/giờ đo để tránh Timeout 30000ms - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
                # 4. Tìm đúng dòng mốc thời gian (01:00, 07:00, 13:00, 19:00) trong bảng đóng băng bên trái
                row_meta = page.evaluate(
                    """(targetHour) => {
                        const frozenRows = Array.from(
                            document.querySelectorAll("tbody[id$='timeMeter_frozenTbody'] > tr")
                        );
                        let targetRi = null;
                        let targetIdx = -1;
                        let rowDate = '';
                        const available = [];
                        frozenRows.forEach((tr, idx) => {
                            const ri = tr.getAttribute('data-ri');
                            const dText = tr.children[1] ? tr.children[1].innerText.trim() : '';
                            const hText = tr.children[2] ? tr.children[2].innerText.trim() : '';
                            available.push(hText);
                            if (hText === targetHour) {
                                targetRi = ri;
                                targetIdx = idx;
                                rowDate = dText;
                            }
                        });
                        const rightThs = Array.from(
                            document.querySelectorAll(
                                "div[id$='timeMeter'] thead:not([id$='frozenThead']):not(.ui-datatable-scrollable-theadclone) th"
                            )
                        ).map(th => th.innerText.replace(/\\s+/g, ' ').trim());
                        return { targetRi, targetIdx, rowDate, available, rightThs };
                    }""",
                    target_time_str
                )

                target_ri = row_meta["targetRi"]
                target_idx = row_meta["targetIdx"]
                right_ths = row_meta["rightThs"]
                if target_idx < 0:
                    self._save_screenshot(page, "cv3_3_row_not_found")
                    raise RuntimeError(
                        f"Không tìm thấy dòng Giờ đo '{target_time_str}' trên bảng Thủy văn 24h "
                        f"(các dòng hiện có: {row_meta['available']})."
                    )

                print(f"[✓] Đã xác định dòng nhập liệu: idx={target_idx}, data-ri={target_ri} (Ngày {row_meta['rowDate']} - Giờ {target_time_str}).")

                # 5. Nhấp biểu tượng cây bút đầu dòng (.ui-row-editor-pencil) để mở các ô nhập trên dòng đó
                if target_ri is not None:
                    frozen_row_loc = page.locator(f"tbody[id$='timeMeter_frozenTbody'] > tr[data-ri='{target_ri}']").first
                else:
                    frozen_row_loc = page.locator("tbody[id$='timeMeter_frozenTbody'] > tr").nth(target_idx)
                pencil_btn = frozen_row_loc.locator("a.ui-row-editor-pencil").first
                if pencil_btn.is_visible():
                    print("[*] Đang nhấp biểu tượng chỉnh sửa đầu dòng để mở ô nhập liệu...")
                    pencil_btn.click()
                    page.wait_for_function(
                        """({ri, idx, targetHour}) => {
                            const rows = Array.from(document.querySelectorAll("tbody[id$='timeMeter_frozenTbody'] > tr"));
                            let tr = (ri !== null && ri !== undefined)
                                ? rows.find(r => r.getAttribute('data-ri') === String(ri))
                                : null;
                            if (!tr) tr = rows.find(r => r.children[2] && r.children[2].innerText.trim() === targetHour);
                            if (!tr && idx >= 0 && idx < rows.length) tr = rows[idx];
                            return !!(tr && tr.classList.contains('ui-row-editing'));
                        }""",
                        arg={"ri": target_ri, "idx": target_idx, "targetHour": target_time_str},
                        timeout=15000
                    )
                    time.sleep(0.6)

                # Hàm đối chiếu tiêu đề cột bên phải để lấy đúng chỉ số cột (dự phòng về default_col)
                def resolve_pmis_col(default_idx: int, keyword: str) -> int:
                    kw_low = keyword.lower()
                    for idx, h_txt in enumerate(right_ths):
                        if kw_low in h_txt.lower():
                            return idx
                    return default_idx

                # 6. Điền 12 thông số thủy văn (B2 -> K2, bỏ qua L2 & M2, điền N2 & O2)
                print("[*] Đang điền 12 chỉ tiêu thủy văn lên dòng tương ứng (bỏ qua Khối lượng nước vào/ra)...")
                if target_ri is not None:
                    data_row_loc = page.locator(
                        f"div[id$='timeMeter'] tbody:not([id$='frozenTbody']) > tr[data-ri='{target_ri}']"
                    ).first
                else:
                    data_row_loc = page.locator(
                        "div[id$='timeMeter'] tbody:not([id$='frozenTbody']) > tr"
                    ).nth(target_idx)

                for cell_addr, default_col, header_kw, label_vn, _ in self.PMIS_FIELD_MAP:
                    val_str = field_values[cell_addr]
                    col_idx = resolve_pmis_col(default_col, header_kw)
                    inp = data_row_loc.locator("td").nth(col_idx).locator("input[type='text']").first
                    inp.scroll_into_view_if_needed()
                    inp.fill("")
                    inp.fill(val_str)
                    inp.dispatch_event("change")
                    inp.dispatch_event("blur")
                    print(f"    + [{cell_addr}] {label_vn} (cột {col_idx}) = {val_str}")

                # Cuộn nhẹ khung bảng sang trái để chụp ảnh thấy rõ cả giờ đo lẫn các cột vừa nhập
                page.evaluate(
                    """() => {
                        const sbs = document.querySelectorAll("div[id$='timeMeter'] .ui-datatable-scrollable-body");
                        sbs.forEach(sb => { sb.scrollLeft = 0; });
                    }"""
                )
                time.sleep(0.8)
                self._save_screenshot(page, "cv3_3_before_submit")

                # 7. Nhấp biểu tượng dấu tích Lưu đầu dòng (.ui-row-editor-check, ảnh 3)
                if not auto_submit:
                    print("[!] Chế độ Xem trước (không tự bấm icon Lưu đầu dòng) đang bật. Dừng sau khi điền đủ số liệu.")
                    if not headless:
                        print(" -> Giữ cửa sổ 8 giây để bạn quan sát các ô vừa điền...")
                        time.sleep(8)
                    else:
                        # Đóng chế độ sửa dòng khi chạy kiểm thử ngầm để không giữ trạng thái nháp
                        cancel_btn = frozen_row_loc.locator("a.ui-row-editor-close")
                        if cancel_btn.count() > 0 and cancel_btn.first.is_visible():
                            cancel_btn.first.click()
                            time.sleep(0.5)
                    return True

                print("[*] Đang nhấp biểu tượng Lưu (dấu tích ✓) ở đầu dòng để lưu số liệu...")
                check_btn = frozen_row_loc.locator("a.ui-row-editor-check").first
                check_btn.click()
                # Chờ ngắn để PrimeFaces đưa request rowEdit vào AJAX Queue trước khi kiểm tra trạng thái hoàn tất
                time.sleep(0.35)

                # @FIXED [31-12-2026]: PrimeFaces updateRow() thay <tr> và xóa thuộc tính data-ri sau khi lưu -> tra lại dòng theo giờ đo / rowIdx để tránh Timeout 30000ms - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
                # Chờ PrimeFaces hoàn tất lưu AJAX (dòng thoát khỏi class 'ui-row-editing')
                page.wait_for_function(
                    """({ri, idx, targetHour}) => {
                        const qEmpty = !window.PrimeFaces || !window.PrimeFaces.ajax || window.PrimeFaces.ajax.Queue.isEmpty();
                        if (!qEmpty) return false;
                        const rows = Array.from(document.querySelectorAll("tbody[id$='timeMeter_frozenTbody'] > tr"));
                        let tr = (ri !== null && ri !== undefined)
                            ? rows.find(r => r.getAttribute('data-ri') === String(ri))
                            : null;
                        if (!tr) tr = rows.find(r => r.children[2] && r.children[2].innerText.trim() === targetHour);
                        if (!tr && idx >= 0 && idx < rows.length) tr = rows[idx];
                        return !!(tr && !tr.classList.contains('ui-row-editing'));
                    }""",
                    arg={"ri": target_ri, "idx": target_idx, "targetHour": target_time_str},
                    timeout=30000
                )
                time.sleep(1.0)

                err_msg_loc = page.locator(".ui-messages-error, .ui-growl-message-error")
                if err_msg_loc.count() > 0 and err_msg_loc.first.is_visible():
                    err_txt = err_msg_loc.first.inner_text().strip()
                    self._save_screenshot(page, "cv3_3_save_error")
                    raise RuntimeError(f"Hệ thống PMIS QLKT báo lỗi khi lưu dòng: {err_txt}")

                info_msg_loc = page.locator(".ui-growl-message")
                if info_msg_loc.count() > 0 and info_msg_loc.first.is_visible():
                    print(f"[✓] Phản hồi từ PMIS: {info_msg_loc.first.inner_text().strip()}")

                self._save_screenshot(page, "cv3_3_submitted")
                print(
                    f"[✓] HOÀN TẤT CÔNG VIỆC 3.3! Đã lưu số liệu khung {target_time_str} ngày {today_vn} lên qlkt.vnpd.vn!"
                )
                time.sleep(2)
            finally:
                context.close()

        return True

    def run_task(self, task_key: str, override_time: str = None, override_auto_submit: bool = None) -> bool:
        tasks = self.wf_cfg.get("tasks", {})
        if task_key not in tasks:
            raise ValueError(f"Không tìm thấy cấu hình cho phần việc: {task_key}")

        task_cfg = tasks[task_key]
        if not task_cfg.get("configured", True):
            raise RuntimeError(
                f"Phần việc '{task_cfg.get('name', task_key)}' đang chờ cấu hình chi tiết URL & ánh xạ ô."
            )

        if task_key == "cv3_1":
            return self.run_cv3_1_hothuydien(
                task_cfg=task_cfg,
                override_time=override_time,
                override_auto_submit=override_auto_submit
            )
        elif task_key == "cv3_2":
            return self.run_cv3_2_thuydienvietnam(
                task_cfg=task_cfg,
                override_time=override_time,
                override_auto_submit=override_auto_submit
            )
        elif task_key == "cv3_3":
            return self.run_cv3_3_pmis(
                task_cfg=task_cfg,
                override_time=override_time,
                override_auto_submit=override_auto_submit
            )

        raise NotImplementedError(f"Chưa hỗ trợ bộ điền form cho mã công việc: {task_key}")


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

    t_arg = sys.argv[1] if len(sys.argv) > 1 else "cv3_1"
    dry_flag = "--dry-run" in sys.argv
    time_arg = None
    for a in sys.argv[2:]:
        if not a.startswith("--"):
            time_arg = a

    filler = WebFormFiller(cfg, base_dir)
    filler.run_task(
        t_arg,
        override_time=time_arg,
        override_auto_submit=(False if dry_flag else None)
    )
