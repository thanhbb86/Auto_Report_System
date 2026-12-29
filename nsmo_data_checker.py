import os
import re
import io
import sys
import html
import json
import glob
import shutil
import unicodedata
import requests
import openpyxl
from datetime import datetime, timedelta
from urllib.parse import unquote

from app_paths import get_data_dir, resolve_credentials_path

for _stream in (sys.stdout, sys.stderr):
    if _stream is not None and hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


class NSMODataChecker:
    """
    Module trung tâm chuẩn bị file từ Thư mục Google Drive (qua API credentials.json hoặc Shared Folder)
    và Thư mục máy tính (local_file), đồng thời kiểm tra tính đầy đủ của dữ liệu cho cả Công việc 1 & Công việc 2.
    """

    def __init__(self, base_dir: str = None, credentials_file: str = None):
        self.base_dir = base_dir or str(get_data_dir())
        self.temp_dir = os.path.join(self.base_dir, "temp_uploads")
        os.makedirs(self.temp_dir, exist_ok=True)
        self.credentials_file = str(resolve_credentials_path(credentials_file or ""))

    @staticmethod
    def remove_vietnamese_accents(text: str) -> str:
        """Loại bỏ dấu tiếng Việt để so khớp tên file linh hoạt."""
        if not text:
            return ""
        nfkd = unicodedata.normalize("NFKD", text)
        return "".join([c for c in nfkd if not unicodedata.combining(c)]).replace("đ", "d").replace("Đ", "D")

    @classmethod
    def normalize_match_key(cls, text: str) -> str:
        """
        Chuẩn hóa tên file thành chuỗi khóa không dấu, không khoảng trắng/ký tự đặc biệt,
        đồng thời quy đổi các từ viết tắt phổ biến trong báo cáo nhà máy điện:
        - 'SL NAM' <-> 'San Luong Nam'
        - 'SL' <-> 'San Luong'
        - 'BCSX_NMD' <-> 'BCSX NMD'
        - 'BCSX_TRAM' <-> 'BCSX TRAM'
        """
        if not text:
            return ""
        s = cls.remove_vietnamese_accents(text).lower()
        s = re.sub(r"\.xlsx$", "", s)
        s = re.sub(r"\bsl[\s_]*nam\b", "sanluongnam", s)
        s = re.sub(r"\bsan[\s_]*luong[\s_]*nam\b", "sanluongnam", s)
        s = re.sub(r"\bsl\b", "sanluong", s)
        s = re.sub(r"\bbcsx[\s_]*nmd\b", "bcsxnmd", s)
        s = re.sub(r"\bbcsx[\s_]*tram\b", "bcsxtram", s)
        return re.sub(r"[^a-z0-9]", "", s)

    @staticmethod
    def format_dynamic_date_placeholders(template_str: str, now: datetime = None) -> str:
        """
        Thay thế toàn bộ các biến ngày tháng động trong tên file hoặc tiêu đề báo cáo:
        - {yyyymmdd}, {yyyy-mm-dd}, {yyyy_mm_dd}, {dd/mm/yyyy}, {mm/dd}, {mm_dd} (mặc định là ngày hôm trước cho báo cáo ngày)
        - Hỗ trợ tường minh:
          + Hôm trước (dd-1): {yyyymmdd_yesterday}, {yyyy-mm-dd_yesterday}, {yyyy_mm_dd_yesterday}, {dd-1/mm/yyyy}, {dd/mm/yyyy_yesterday}, {mm/dd_yesterday}, {mm_dd_yesterday}
          + Hôm nay (dd): {yyyymmdd_today}, {yyyy-mm-dd_today}, {yyyy_mm_dd_today}, {dd/mm/yyyy_today}, {mm/dd_today}, {mm_dd_today}
          + Ngày mai (dd+1): {yyyymmdd_tomorrow}, {yyyy-mm-dd_tomorrow}, {yyyy_mm_dd_tomorrow}, {dd+1/mm/yyyy}, {dd/mm/yyyy_tomorrow}
          + Năm hiện tại: {YYYY}, {yyyy}
        """
        if not template_str:
            return ""
        now = now or datetime.now()
        yesterday = now - timedelta(days=1)
        tomorrow = now + timedelta(days=1)

        replacements = {
            # Hôm trước (dd-1)
            "{yyyymmdd_yesterday}": yesterday.strftime("%Y%m%d"),
            "{yyyy-mm-dd_yesterday}": yesterday.strftime("%Y-%m-%d"),
            "{yyyy_mm_dd_yesterday}": yesterday.strftime("%Y_%m_%d"),
            "{dd/mm/yyyy_yesterday}": yesterday.strftime("%d/%m/%Y"),
            "{dd-1/mm/yyyy}": yesterday.strftime("%d/%m/%Y"),
            "{mm/dd_yesterday}": yesterday.strftime("%m/%d"),
            "{mm_dd_yesterday}": yesterday.strftime("%m_%d"),
            # Hôm nay (dd)
            "{yyyymmdd_today}": now.strftime("%Y%m%d"),
            "{yyyy-mm-dd_today}": now.strftime("%Y-%m-%d"),
            "{yyyy_mm_dd_today}": now.strftime("%Y_%m_%d"),
            "{dd/mm/yyyy_today}": now.strftime("%d/%m/%Y"),
            "{mm/dd_today}": now.strftime("%m/%d"),
            "{mm_dd_today}": now.strftime("%m_%d"),
            # Ngày mai (dd+1)
            "{yyyymmdd_tomorrow}": tomorrow.strftime("%Y%m%d"),
            "{yyyy-mm-dd_tomorrow}": tomorrow.strftime("%Y-%m-%d"),
            "{yyyy_mm_dd_tomorrow}": tomorrow.strftime("%Y_%m_%d"),
            "{dd/mm/yyyy_tomorrow}": tomorrow.strftime("%d/%m/%Y"),
            "{dd+1/mm/yyyy}": tomorrow.strftime("%d/%m/%Y"),
            # Mặc định ngắn gọn
            "{yyyymmdd}": yesterday.strftime("%Y%m%d"),
            "{yyyy-mm-dd}": yesterday.strftime("%Y-%m-%d"),
            "{yyyy_mm_dd}": tomorrow.strftime("%Y_%m_%d"),
            "{dd/mm/yyyy}": yesterday.strftime("%d/%m/%Y"),
            "{mm/dd}": yesterday.strftime("%m/%d"),
            "{mm_dd}": yesterday.strftime("%m_%d"),
            "{YYYY}": now.strftime("%Y"),
            "{yyyy}": now.strftime("%Y"),
        }

        result = template_str
        for k, v in replacements.items():
            result = result.replace(k, v)
        return result

    @staticmethod
    def extract_google_folder_id(url_or_id: str) -> str:
        """Trích xuất Folder ID từ URL Thư mục Google Drive"""
        if not url_or_id:
            return ""
        text = url_or_id.strip()
        match = re.search(r"/folders/([a-zA-Z0-9_-]+)", text)
        if match:
            return match.group(1)
        match = re.search(r"[?&]id=([a-zA-Z0-9_-]+)", text)
        if match:
            return match.group(1)
        if re.match(r"^[a-zA-Z0-9_-]{15,}$", text):
            return text
        return ""

    @staticmethod
    def extract_google_file_id(url: str) -> str:
        """Trích xuất File ID từ URL File Google Drive hoặc Google Sheets"""
        if not url:
            return ""
        match = re.search(r"/d/([a-zA-Z0-9_-]+)", url)
        if match:
            return match.group(1)
        match = re.search(r"[?&]id=([a-zA-Z0-9_-]+)", url)
        if match:
            return match.group(1)
        return url.strip()

    def get_drive_service(self, custom_creds_path: str = None):
        """Khởi tạo kết nối Google Drive API v3 bằng khóa bảo mật credentials.json"""
        from google.oauth2.service_account import Credentials
        from googleapiclient.discovery import build

        creds_path = custom_creds_path or self.credentials_file
        if not os.path.isabs(creds_path):
            creds_path = os.path.join(self.base_dir, creds_path)

        if not os.path.exists(creds_path):
            raise FileNotFoundError(
                f"Chưa tìm thấy file khóa bảo mật Google API tại: {creds_path}\n"
                "Vui lòng mở Bảng điều khiển (Mo_Bang_Dieu_Khien.bat) để nạp credentials.json."
            )

        scopes = [
            "https://www.googleapis.com/auth/drive.readonly",
            "https://www.googleapis.com/auth/spreadsheets.readonly"
        ]
        creds = Credentials.from_service_account_file(creds_path, scopes=scopes)
        return build("drive", "v3", credentials=creds, cache_discovery=False)

    def list_files_in_shared_folder_html(self, folder_id: str) -> list[dict]:
        """
        Quét danh sách file trong Thư mục Google Drive thông qua embeddedfolderview
        (Hoạt động ngay cả khi chưa nạp credentials.json nếu thư mục đã bật chia sẻ link).
        """
        if not folder_id:
            return []
        url = f"https://drive.google.com/embeddedfolderview?id={folder_id}#list"
        res = requests.get(url, timeout=20)
        if res.status_code != 200:
            return []

        items = []
        entry_blocks = re.findall(
            r'<div class="flip-entry" id="entry-([a-zA-Z0-9_-]+)".*?<a href="([^"]+)".*?<div class="flip-entry-title">([^<]+)</div>',
            res.text,
            re.DOTALL
        )
        for fid, href, raw_title in entry_blocks:
            title = html.unescape(raw_title).strip()
            is_folder = "/folders/" in href
            is_sheet = "/spreadsheets/" in href
            items.append({
                "id": fid,
                "name": title,
                "href": href,
                "is_folder": is_folder,
                "mimeType": "application/vnd.google-apps.spreadsheet" if is_sheet else (
                    "application/vnd.google-apps.folder" if is_folder else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            })
        return items

    def download_file_by_id(self, file_id: str, output_path: str, is_google_sheet: bool = False) -> str:
        """Tải file từ Google Drive theo File ID về đường dẫn output_path"""
        drive_url = f"https://drive.google.com/uc?export=download&id={file_id}"
        export_url = f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=xlsx"

        urls_to_try = [export_url, drive_url] if is_google_sheet else [drive_url, export_url]
        for u in urls_to_try:
            res = requests.get(u, timeout=30)
            if res.status_code == 200 and res.content.startswith(b"PK"):
                with open(output_path, "wb") as f:
                    f.write(res.content)
                print(f"[✓] Đã tải thành công file: {output_path} ({len(res.content):,} bytes)")
                return output_path

        raise RuntimeError(f"Không thể tải file ID {file_id} từ Google Drive.")

    def export_google_sheet_with_original_name(
        self,
        sheet_id_or_url: str,
        custom_creds_path: str = None,
        fallback_name: str = "SanLuongChotCongTo.xlsx",
    ) -> tuple[str, str]:
        """
        Xuất Google Sheet (theo File ID hoặc URL) thành file Excel (.xlsx) và GIỮ NGUYÊN tên file gốc trên Google Drive.
        Trả về: (output_path, original_filename)
        """
        file_id = self.extract_google_file_id(sheet_id_or_url)
        if not file_id:
            raise ValueError("Chưa cung cấp Google Sheet ID hoặc URL hợp lệ.")

        creds_path = str(resolve_credentials_path(custom_creds_path or self.credentials_file))
        if os.path.exists(creds_path):
            try:
                from googleapiclient.http import MediaIoBaseDownload
                service = self.get_drive_service(creds_path)
                meta = service.files().get(
                    fileId=file_id,
                    fields="id, name, mimeType",
                    supportsAllDrives=True,
                ).execute()
                raw_name = (meta.get("name") or fallback_name).strip()
                mtype = meta.get("mimeType", "")
                final_name = raw_name if raw_name.lower().endswith(".xlsx") else f"{raw_name}.xlsx"
                safe_name = re.sub(r'[\\/:*?"<>|]', "_", final_name).strip() or fallback_name
                output_path = os.path.join(self.temp_dir, safe_name)

                fh = io.BytesIO()
                if mtype == "application/vnd.google-apps.spreadsheet":
                    req = service.files().export_media(
                        fileId=file_id,
                        mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                else:
                    req = service.files().get_media(fileId=file_id, supportsAllDrives=True)
                downloader = MediaIoBaseDownload(fh, req)
                done = False
                while not done:
                    _, done = downloader.next_chunk()

                content = fh.getvalue()
                if not content.startswith(b"PK"):
                    raise RuntimeError("Dữ liệu tải về không phải định dạng Excel (.xlsx) hợp lệ.")
                with open(output_path, "wb") as f:
                    f.write(content)
                print(f"[✓] [Drive API] Đã xuất Google Sheet '{raw_name}' -> '{safe_name}' ({len(content):,} bytes)")
                return output_path, safe_name
            except Exception as api_err:
                print(f"[!] Chuyển sang tải trực tiếp qua HTTP export (Chi tiết Drive API: {api_err})")

        # Dự phòng qua HTTP export (khi file bật chia sẻ link)
        export_url = f"https://docs.google.com/spreadsheets/d/{file_id}/export?format=xlsx"
        res = requests.get(export_url, timeout=30)
        if res.status_code != 200 or not res.content.startswith(b"PK"):
            raise RuntimeError(
                f"Không thể xuất Google Sheet ID '{file_id}' sang Excel (HTTP {res.status_code}). "
                "Vui lòng kiểm tra quyền chia sẻ Google Drive hoặc nạp credentials.json."
            )

        cd = res.headers.get("Content-Disposition", "")
        parsed_name = ""
        m_utf8 = re.search(r"filename\*=UTF-8''([^;]+)", cd, flags=re.IGNORECASE)
        if m_utf8:
            parsed_name = unquote(m_utf8.group(1)).strip().strip('"')
        else:
            m_plain = re.search(r'filename="?([^";]+)"?', cd, flags=re.IGNORECASE)
            if m_plain:
                parsed_name = m_plain.group(1).strip()

        raw_name = parsed_name or fallback_name
        final_name = raw_name if raw_name.lower().endswith(".xlsx") else f"{raw_name}.xlsx"
        safe_name = re.sub(r'[\\/:*?"<>|]', "_", final_name).strip() or fallback_name
        output_path = os.path.join(self.temp_dir, safe_name)
        with open(output_path, "wb") as f:
            f.write(res.content)
        print(f"[✓] [HTTP Export] Đã xuất Google Sheet -> '{safe_name}' ({len(res.content):,} bytes)")
        return output_path, safe_name

    def find_and_download_from_drive_folder(
        self,
        folder_url: str,
        search_candidates: list[str],
        target_filename: str = None,
        custom_creds_path: str = None
    ) -> str:
        """
        Tìm file trong Thư mục Google Drive theo danh sách tên ứng viên `search_candidates`
        (ưu tiên từ tên cụ thể nhất đến tên chung):
        - Nếu có credentials.json: Tìm và tải qua Google Drive API v3 (orderBy modifiedTime desc).
        - Nếu chưa có credentials.json (hoặc API chưa được share): Tự động quét qua Shared Folder View.
        """
        folder_id = self.extract_google_folder_id(folder_url)
        creds_path = custom_creds_path or self.credentials_file
        if not os.path.isabs(creds_path):
            creds_path = os.path.join(self.base_dir, creds_path)

        clean_candidates = []
        for c in search_candidates:
            if not c:
                continue
            base = c.strip()
            if base.lower().endswith(".xlsx"):
                base = base[:-5]
            if base not in clean_candidates:
                clean_candidates.append(base)

        # 1. Thử qua Google Drive API nếu đã nạp credentials.json
        if os.path.exists(creds_path):
            try:
                from googleapiclient.http import MediaIoBaseDownload
                service = self.get_drive_service(creds_path)
                chosen = None

                # @FIXED [12-11-2026]: Khắc phục lỗi tìm file Báo cáo 2 (SL NAM <-> San Luong Nam) bằng cơ chế quét trực tiếp Drive Folder và so khớp từ viết tắt thông minh - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
                # Ưu tiên 1: Quét danh sách file trong chính thư mục chỉ định và so khớp thông minh (Exact -> Normalized -> Contains)
                if folder_id:
                    try:
                        q_dir = f"trashed = false and '{folder_id}' in parents and mimeType != 'application/vnd.google-apps.folder'"
                        res_dir = service.files().list(
                            q=q_dir,
                            pageSize=100,
                            fields="files(id, name, mimeType, modifiedTime)",
                            orderBy="modifiedTime desc, createdTime desc",
                            supportsAllDrives=True,
                            includeItemsFromAllDrives=True
                        ).execute()
                        folder_files = res_dir.get("files", [])

                        for cand in clean_candidates:
                            cand_low = cand.lower().strip()
                            norm_cand = self.normalize_match_key(cand)

                            # Khớp chính xác
                            for f in folder_files:
                                if f["name"].lower().strip() in (cand_low, f"{cand_low}.xlsx"):
                                    chosen = f
                                    break
                            if chosen:
                                break

                            # Khớp chuẩn hóa (bỏ dấu + giải mã viết tắt SL NAM <-> San Luong Nam)
                            for f in folder_files:
                                norm_f = self.normalize_match_key(f["name"])
                                if norm_f == norm_cand:
                                    chosen = f
                                    break
                            if chosen:
                                break

                            # Khớp chứa chuỗi (contains)
                            for f in folder_files:
                                norm_f = self.normalize_match_key(f["name"])
                                if norm_cand and (norm_cand in norm_f or norm_f in norm_cand):
                                    chosen = f
                                    break
                            if chosen:
                                break
                    except Exception:
                        chosen = None

                # Ưu tiên 2: Nếu chưa tìm thấy trong thư mục hoặc không có folder_id, tìm kiếm rộng qua Drive API
                if not chosen:
                    for cand in clean_candidates:
                        escaped = cand.replace("'", "\\'")
                        base_q = [
                            "trashed = false",
                            "mimeType != 'application/vnd.google-apps.folder'",
                            f"(name = '{escaped}' or name = '{escaped}.xlsx' or name contains '{escaped}')"
                        ]
                        # Ưu tiên tìm trong đúng Thư mục chỉ định trước, nếu chưa thấy thì tìm trên toàn bộ Drive được chia sẻ
                        queries_to_run = []
                        if folder_id:
                            queries_to_run.append(" and ".join(base_q + [f"'{folder_id}' in parents"]))
                        queries_to_run.append(" and ".join(base_q))

                        files = []
                        for q_str in queries_to_run:
                            res = service.files().list(
                                q=q_str,
                                pageSize=10,
                                fields="files(id, name, mimeType, modifiedTime)",
                                orderBy="modifiedTime desc, createdTime desc",
                                supportsAllDrives=True,
                                includeItemsFromAllDrives=True
                            ).execute()
                            files = res.get("files", [])
                            if files:
                                break
                        if files:
                            exact = [
                                f for f in files
                                if f["name"].lower() in (cand.lower(), f"{cand.lower()}.xlsx")
                            ]
                            chosen = exact[0] if exact else files[0]
                            break

                if chosen:
                    fid = chosen["id"]
                    fname = chosen["name"]
                    mtype = chosen["mimeType"]
                    final_name = target_filename or (fname if fname.lower().endswith(".xlsx") else f"{fname}.xlsx")
                    final_name = re.sub(r'[\\/:*?"<>|]', "_", final_name)
                    output_path = os.path.join(self.temp_dir, final_name)

                    print(f"[+] [Drive API] Đã tìm thấy file mới nhất: '{fname}' (ID: {fid})")
                    fh = io.BytesIO()
                    if mtype == "application/vnd.google-apps.spreadsheet":
                        req = service.files().export_media(
                            fileId=fid,
                            mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    else:
                        req = service.files().get_media(fileId=fid, supportsAllDrives=True)
                    downloader = MediaIoBaseDownload(fh, req)
                    done = False
                    while not done:
                        _, done = downloader.next_chunk()
                    with open(output_path, "wb") as f:
                        f.write(fh.getvalue())
                    print(f"[✓] Đã tải qua Google Drive API: {output_path} ({len(fh.getvalue()):,} bytes)")
                    return output_path
            except Exception as api_err:
                print(f"[!] Chuyển sang chế độ quét Thư mục trực tiếp (Chi tiết API: {api_err})")

        # 2. Quét trực tiếp Thư mục Google Drive (Shared Folder)
        if folder_id:
            items = self.list_files_in_shared_folder_html(folder_id)
            file_items = [it for it in items if not it["is_folder"]]
            for cand in clean_candidates:
                cand_low = cand.lower().strip()
                norm_cand = self.normalize_match_key(cand)
                # Khớp chính xác trước
                for it in file_items:
                    it_name_low = it["name"].lower().strip()
                    if it_name_low in (cand_low, f"{cand_low}.xlsx"):
                        final_name = target_filename or (
                            it["name"] if it["name"].lower().endswith(".xlsx") else f"{it['name']}.xlsx"
                        )
                        final_name = re.sub(r'[\\/:*?"<>|]', "_", final_name)
                        output_path = os.path.join(self.temp_dir, final_name)
                        print(f"[+] Đã tìm thấy file trong Thư mục Drive: '{it['name']}' (ID: {it['id']})")
                        return self.download_file_by_id(
                            it["id"],
                            output_path,
                            is_google_sheet=(it["mimeType"] == "application/vnd.google-apps.spreadsheet")
                        )
                # Khớp chuẩn hóa (SL NAM <-> San Luong Nam)
                for it in file_items:
                    norm_it = self.normalize_match_key(it["name"])
                    if norm_it == norm_cand:
                        final_name = target_filename or (
                            it["name"] if it["name"].lower().endswith(".xlsx") else f"{it['name']}.xlsx"
                        )
                        final_name = re.sub(r'[\\/:*?"<>|]', "_", final_name)
                        output_path = os.path.join(self.temp_dir, final_name)
                        print(f"[+] Đã tìm thấy file khớp chuẩn hóa trong Thư mục Drive: '{it['name']}' (ID: {it['id']})")
                        return self.download_file_by_id(
                            it["id"],
                            output_path,
                            is_google_sheet=(it["mimeType"] == "application/vnd.google-apps.spreadsheet")
                        )
                # Khớp gần đúng (contains)
                for it in file_items:
                    norm_it = self.normalize_match_key(it["name"])
                    if cand_low in it["name"].lower() or (norm_cand and (norm_cand in norm_it or norm_it in norm_cand)):
                        final_name = target_filename or (
                            it["name"] if it["name"].lower().endswith(".xlsx") else f"{it['name']}.xlsx"
                        )
                        final_name = re.sub(r'[\\/:*?"<>|]', "_", final_name)
                        output_path = os.path.join(self.temp_dir, final_name)
                        print(f"[+] Đã tìm thấy file khớp tên trong Thư mục Drive: '{it['name']}' (ID: {it['id']})")
                        return self.download_file_by_id(
                            it["id"],
                            output_path,
                            is_google_sheet=(it["mimeType"] == "application/vnd.google-apps.spreadsheet")
                        )

        raise FileNotFoundError(
            f"Không tìm thấy file nào khớp với {clean_candidates} trong Thư mục Google Drive (ID: {folder_id})."
        )

    def prepare_from_local_folder_or_file(
        self,
        raw_local_path: str,
        search_candidates: list[str],
        target_filename: str = None
    ) -> str:
        """
        Tìm file trong Thư mục máy tính theo danh sách tên ứng viên `search_candidates`.
        Nếu có nhiều bản, tự động chọn bản mới nhất theo thời gian cập nhật (Last Modified).
        """
        if not raw_local_path:
            raise ValueError("Chưa cấu hình đường dẫn Thư mục / File trên máy tính.")

        resolved_path = self.format_dynamic_date_placeholders(raw_local_path)
        if not os.path.isabs(resolved_path):
            resolved_path = os.path.join(self.base_dir, resolved_path)

        chosen_path = None
        if os.path.isdir(resolved_path):
            for cand in search_candidates:
                if not cand:
                    continue
                base = cand[:-5] if cand.lower().endswith(".xlsx") else cand
                base_safe = re.sub(r'[\\/:*?"<>|]', "_", base)
                exact_candidate = os.path.join(resolved_path, f"{base_safe}.xlsx")
                if os.path.exists(exact_candidate):
                    chosen_path = exact_candidate
                    break
                pattern = os.path.join(resolved_path, f"*{base_safe}*.xlsx")
                matches = [p for p in glob.glob(pattern) if not os.path.basename(p).startswith("~$")]
                if matches:
                    matches.sort(key=lambda x: os.path.getmtime(x), reverse=True)
                    chosen_path = matches[0]
                    break
        elif os.path.isfile(resolved_path):
            chosen_path = resolved_path

        if not chosen_path or not os.path.exists(chosen_path):
            raise FileNotFoundError(
                f"Không tìm thấy file khớp với {search_candidates} trong thư mục máy tính: {resolved_path}"
            )

        final_name = target_filename or os.path.basename(chosen_path)
        final_name = re.sub(r'[\\/:*?"<>|]', "_", final_name)
        output_path = os.path.join(self.temp_dir, final_name)
        shutil.copy2(chosen_path, output_path)
        mod_dt = datetime.fromtimestamp(os.path.getmtime(chosen_path)).strftime("%d/%m/%Y %H:%M:%S")
        print(f"[+] Đã lấy file từ thư mục máy tính: {chosen_path} (Cập nhật: {mod_dt})")
        return output_path

    def resolve_target_names(self, task_key: str, task_cfg: dict) -> tuple[str, str, str]:
        """Tính toán tên file cần tìm và tên file lưu chuẩn cho Công việc 2 (NSMO Upload)"""
        offset_days = int(task_cfg.get("date_offset_days", 0))
        target_date = datetime.now() + timedelta(days=offset_days)
        date_str = target_date.strftime("%Y-%m-%d")

        default_search = {
            "thuy_van": "ThongTinThuyVan",
            "nha_may_dien": "BaoCaoSanXuatNhaMayDien-{yyyy-mm-dd}",
            "tram_dien": "BaoCaoSanXuatTram-{yyyy-mm-dd}",
        }
        raw_search = task_cfg.get("drive_search_name") or default_search.get(task_key, task_key)
        search_base = raw_search.replace("{yyyy-mm-dd}", date_str)
        search_base = self.format_dynamic_date_placeholders(search_base)
        if search_base.lower().endswith(".xlsx"):
            search_base = search_base[:-5]

        target_filename = f"{search_base}.xlsx"
        return search_base, target_filename, date_str

    def prepare_file(self, task_key: str, task_cfg: dict, custom_creds_path: str = None) -> str:
        """Chuẩn bị file cho Công việc 2 (NSMO Upload)"""
        source_mode = task_cfg.get("source_mode", "google_drive")
        search_base, target_filename, _ = self.resolve_target_names(task_key, task_cfg)

        if source_mode == "google_drive":
            folder_url = task_cfg.get("google_drive_folder_url", "").strip()
            if folder_url or os.path.exists(custom_creds_path or self.credentials_file):
                try:
                    return self.find_and_download_from_drive_folder(
                        folder_url=folder_url,
                        search_candidates=[search_base],
                        target_filename=target_filename,
                        custom_creds_path=custom_creds_path
                    )
                except Exception as e:
                    direct_url = task_cfg.get("google_drive_url", "").strip()
                    if direct_url:
                        fid = self.extract_google_file_id(direct_url)
                        return self.download_file_by_id(fid, os.path.join(self.temp_dir, target_filename))
                    raise e
            else:
                direct_url = task_cfg.get("google_drive_url", "").strip()
                if direct_url:
                    fid = self.extract_google_file_id(direct_url)
                    return self.download_file_by_id(fid, os.path.join(self.temp_dir, target_filename))
                raise ValueError("Chưa cấu hình URL Thư mục Google Drive.")

        elif source_mode == "local_file":
            raw_local_path = task_cfg.get("local_file_path", "").strip()
            return self.prepare_from_local_folder_or_file(raw_local_path, [search_base], target_filename)

        else:
            raise ValueError(f"Chế độ nguồn dữ liệu không hợp lệ: {source_mode}")

    def validate_thuy_van_excel(self, file_path: str) -> tuple[bool, dict, list]:
        """Kiểm tra chi tiết file mẫu Thông tin thủy văn (ThongTinThuyVan.xlsx)."""
        errors = []
        summary = {"Tên file upload": os.path.basename(file_path)}

        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
        except Exception as e:
            return False, summary, [f"Không thể đọc file Excel: {e}"]

        sheet_name = "ThongTinThuyVan" if "ThongTinThuyVan" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet_name]

        don_vi = ws.cell(8, 2).value
        gio_chinh_diem = ws.cell(10, 2).value
        ten_ho = ws.cell(12, 3).value

        summary["Sheet"] = sheet_name
        summary["Đơn vị công bố"] = don_vi
        summary["Giờ chính điểm"] = str(gio_chinh_diem) if gio_chinh_diem is not None else ""
        summary["Tên hồ"] = ten_ho

        if gio_chinh_diem is None or str(gio_chinh_diem).strip() == "":
            errors.append("Ô B10 (Giờ chính điểm) đang bị trống.")
        else:
            m_hr = re.search(r"\d+", str(gio_chinh_diem))
            if m_hr:
                hr_val = int(m_hr.group(0))
                if hr_val < 0 or hr_val > 24:
                    errors.append(f"Ô B10 (Giờ chính điểm = '{gio_chinh_diem}') không hợp lệ (phải nằm trong khoảng 0h - 24h).")

        hydro_fields = [
            (13, "Mực nước thượng lưu (m)"),
            (14, "Mực nước hạ lưu (m)"),
            (15, "Lưu lượng nước về (m3/s)"),
            (16, "Lưu lượng xả qua chạy máy (m3/s)"),
            (17, "Lưu lượng xả không qua chạy máy (m3/s)"),
            (18, "Số cửa xả"),
            (19, "LL nước về đỉnh lũ hiện tại (m3/s)"),
            (20, "LL nước về đỉnh lũ dự báo (m3/s)"),
        ]

        metrics = {}
        for row_idx, label in hydro_fields:
            val = ws.cell(row_idx, 3).value
            metrics[label] = val
            if val is None or str(val).strip() == "":
                errors.append(f"Thiếu số liệu tại dòng {row_idx} ({label}).")
            else:
                try:
                    float(val)
                except (ValueError, TypeError):
                    errors.append(f"Số liệu tại dòng {row_idx} ({label}) không phải là số hợp lệ: '{val}'.")

        summary["8 Chỉ tiêu thủy văn"] = metrics
        return len(errors) == 0, summary, errors

    def validate_nha_may_dien_excel(self, file_path: str) -> tuple[bool, dict, list]:
        """Kiểm tra chi tiết file Báo cáo sản xuất - Nhà máy điện (48 chu kỳ + sản lượng + thủy văn ngày)."""
        errors = []
        summary = {"Tên file upload": os.path.basename(file_path)}

        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
        except Exception as e:
            return False, summary, [f"Không thể đọc file Excel: {e}"]

        sheet_name = "BCSX" if "BCSX" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet_name]

        ngay_vh = ws.cell(8, 3).value
        summary["Sheet"] = sheet_name
        summary["Ngày vận hành trong file (Ô C8)"] = str(ngay_vh) if ngay_vh is not None else "Chưa rõ"

        valid_cycles = 0
        missing_cycles = []
        for r_idx in range(11, 59):
            thoi_diem = ws.cell(r_idx, 1).value
            vals = [ws.cell(r_idx, c).value for c in range(2, 6)]
            if any(v is None or str(v).strip() == "" for v in vals):
                missing_cycles.append(str(thoi_diem or f"Dòng {r_idx}"))
            else:
                valid_cycles += 1

        summary["Số chu kỳ 30 phút hợp lệ"] = f"{valid_cycles}/48 chu kỳ (00:30 -> 23:59)"
        if missing_cycles:
            errors.append(f"Thiếu số liệu thông số vận hành tại {len(missing_cycles)} thời điểm: {', '.join(missing_cycles[:5])}...")

        extra_checks = [
            (60, "Sản lượng đầu cực 110 kV (MWh)"),
            (61, "Sản lượng thương phẩm 110 kV (MWh)"),
            (62, "Sản lượng tự dùng (MWh)"),
            (66, "Mức nước thượng lưu (m)"),
            (67, "Mức nước hạ lưu (m)"),
            (68, "Lưu lượng về TB ngày (m3/s)"),
            (69, "Lưu lượng chạy máy TB ngày (m3/s)"),
            (70, "Lưu lượng xả TB ngày (m3/s)"),
        ]
        metrics = {}
        for r_idx, label in extra_checks:
            val = ws.cell(r_idx, 3).value
            metrics[label] = round(float(val), 4) if isinstance(val, (int, float)) else val
            if val is None or str(val).strip() == "":
                errors.append(f"Thiếu số liệu tại dòng {r_idx} ({label}).")

        summary["Tổng hợp Sản lượng & Thủy văn ngày"] = metrics
        return len(errors) == 0, summary, errors

    def validate_tram_dien_excel(self, file_path: str) -> tuple[bool, dict, list]:
        """Kiểm tra chi tiết file Báo cáo sản xuất - Trạm điện (48 chu kỳ MBA 110kV, T1, T2)."""
        errors = []
        summary = {"Tên file upload": os.path.basename(file_path)}

        try:
            wb = openpyxl.load_workbook(file_path)
        except Exception as e:
            return False, summary, [f"Không thể đọc file Excel: {e}"]

        sheet_name = "BCSX" if "BCSX" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet_name]

        ngay_vh = ws.cell(8, 1).value
        if isinstance(ngay_vh, datetime):
            ngay_vh_str = ngay_vh.strftime("%d/%m/%Y")
        else:
            ngay_vh_str = str(ngay_vh) if ngay_vh is not None else "Chưa rõ"

        summary["Sheet"] = sheet_name
        summary["Đơn vị trạm (Ô A1)"] = str(ws.cell(1, 1).value or "").strip()
        summary["Ngày vận hành trong file (Ô A8)"] = ngay_vh_str

        valid_cycles = 0
        missing_cycles = []
        for r_idx in range(13, 61):
            thoi_diem = ws.cell(r_idx, 1).value
            vals = [ws.cell(r_idx, c).value for c in range(2, 11)]
            if any(v is None or str(v).strip() == "" for v in vals):
                missing_cycles.append(str(thoi_diem or f"Dòng {r_idx}"))
            else:
                valid_cycles += 1

        summary["Số chu kỳ 30 phút hợp lệ"] = f"{valid_cycles}/48 chu kỳ (00:30 -> 23:59)"
        summary["Mẫu kiểm tra chu kỳ 20:00"] = {
            "U_110kV (kV)": ws.cell(52, 3).value,
            "MBA_T1_P (MW)": ws.cell(52, 4).value,
            "MBA_T2_P (MW)": ws.cell(52, 8).value,
            "MBA_T2_Q (MVar)": ws.cell(52, 9).value,
        }

        if missing_cycles:
            errors.append(f"Thiếu số liệu thông số trạm điện tại {len(missing_cycles)} thời điểm: {', '.join(missing_cycles[:5])}...")

        # @FIXED [13-11-2026]: Kiểm tra sản lượng đường dây trạm điện tại ô M61, M62 (thay vì B61, B62) và tự động điền 0 vào B61, B62 cho web NSMO - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
        # Tự động điền 0 vào B61 và B62 (nếu trống) trong file tải về để website NSMO không báo lỗi đỏ "Điện áp MBA" khi upload
        file_modified = False
        for r_sl in (61, 62):
            cell_val = ws.cell(r_sl, 2).value
            if cell_val is None or str(cell_val).strip() == "":
                ws.cell(r_sl, 2, value=0)
                file_modified = True
        if file_modified:
            try:
                wb.save(file_path)
            except Exception:
                pass

        val_m61 = ws.cell(61, 13).value
        val_m62 = ws.cell(62, 13).value

        # Không kiểm tra ô B61, B62 (đã tự động bù 0 cho web NSMO), chỉ kiểm tra số liệu tại ô M61, M62
        if val_m61 is None or str(val_m61).strip() == "":
            errors.append("Thiếu giá trị tại A giao (Ô M61).")
        if val_m62 is None or str(val_m62).strip() == "":
            errors.append("Thiếu giá trị tại A nhận (Ô M62).")

        summary["Sản lượng giao nhận"] = {
            "A giao (Ô M61)": val_m61,
            "A nhận (Ô M62)": val_m62,
        }

        return len(errors) == 0, summary, errors

    def validate_email_attachment_excel(self, file_path: str) -> tuple[bool, dict, list]:
        """Kiểm tra tính đầy đủ của các file báo cáo đính kèm Email (Công việc 1)"""
        errors = []
        fname = os.path.basename(file_path)
        summary = {"Tên file": fname, "Dung lượng": f"{os.path.getsize(file_path):,} bytes"}

        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
        except Exception as e:
            return False, summary, [f"Không thể mở file Excel '{fname}': {e}"]

        ws = wb[wb.sheetnames[0]]
        summary["Sheet đầu tiên"] = ws.title

        non_empty_rows = 0
        for r_idx in range(1, min(ws.max_row + 1, 150)):
            row_vals = [ws.cell(r_idx, c).value for c in range(1, min(ws.max_column + 1, 20))]
            if any(v is not None and str(v).strip() != "" for v in row_vals):
                non_empty_rows += 1

        summary["Số dòng có dữ liệu"] = non_empty_rows
        if non_empty_rows < 3:
            errors.append(f"File '{fname}' có quá ít dữ liệu ({non_empty_rows} dòng).")

        return len(errors) == 0, summary, errors

    def prepare_and_validate(self, task_key: str, task_cfg: dict, custom_creds_path: str = None) -> tuple[bool, str, dict, list]:
        """Thực hiện trọn gói cho Công việc 2 (NSMO Upload)."""
        file_path = self.prepare_file(task_key, task_cfg, custom_creds_path=custom_creds_path)
        if task_key == "thuy_van":
            is_valid, summary, errors = self.validate_thuy_van_excel(file_path)
        elif task_key == "nha_may_dien":
            is_valid, summary, errors = self.validate_nha_may_dien_excel(file_path)
        elif task_key == "tram_dien":
            is_valid, summary, errors = self.validate_tram_dien_excel(file_path)
        else:
            is_valid, summary, errors = self.validate_email_attachment_excel(file_path)
        return is_valid, file_path, summary, errors
