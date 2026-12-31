import collections
import ctypes
import json
import os
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

for _stream in (sys.stdout, sys.stderr):
    if _stream is not None and hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

# @FIXED [07-11-2026]: SetCurrentProcessExplicitAppUserModelID để taskbar Windows nhận logo ứng dụng - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
try:
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("vnpd.bhpp.reportauto.app.v2")
except Exception:
    pass

try:
    import winreg
except ImportError:
    winreg = None

try:
    from PIL import Image, ImageDraw
    import pystray
    HAS_PYSTRAY = True
except ImportError:
    HAS_PYSTRAY = False

import schedule
import webview

import auth_manager
import updater
from app_paths import (
    atomic_write_json,
    ensure_runtime_layout,
    get_app_dir,
    get_asset_path,
    get_config_path,
    get_data_dir,
    get_task_status_path,
    get_ui_dir,
    is_frozen,
    read_json_safe,
    resolve_credentials_path,
)
from email_sender import EmailSender
from nsmo_data_checker import NSMODataChecker
from nsmo_uploader import NSMOUploader
from scheduler_service import (
    is_external_daemon_alive,
    record_task_status as svc_record_task_status,
    register_all_schedules,
)
from version import APP_INTERNAL_NAME, APP_NAME, APP_VERSION, DEFAULT_GITHUB_RELEASE_API, get_build_info
from webform_filler import WebFormFiller
from zalo_sender import ZaloReportSender

# Định nghĩa 4 nhóm công việc (Đã xóa CV3.4, đã thêm CV4.3, ẩn CV1.3 theo cờ hidden)
DASHBOARD_SCHEMA = [
    {
        "group_key": "cv1",
        "cfg_section": "email_config",
        "title": "CÔNG VIỆC 1: Gửi Email Báo Cáo",
        "subtasks": [
            {"sub_key": "bao_cao_1", "name": "1.1. Báo cáo 1: Vận hành sản xuất ngày"},
            {"sub_key": "bao_cao_2", "name": "1.2. Báo cáo 2: Sản lượng năm/ngày"},
            {"sub_key": "bao_cao_3", "name": "1.3. Báo cáo 3: Tình hình VH & Bản chào giá"},
        ],
    },
    {
        "group_key": "cv2",
        "cfg_section": "nsmo_config",
        "title": "CÔNG VIỆC 2: Upload Biểu Mẫu NSMO",
        "subtasks": [
            {"sub_key": "thuy_van", "name": "2.1. Thông tin thủy văn"},
            {"sub_key": "nha_may_dien", "name": "2.2. Báo cáo sản xuất - Nhà máy điện"},
            {"sub_key": "tram_dien", "name": "2.3. Báo cáo sản xuất - Trạm điện"},
        ],
    },
    {
        "group_key": "cv3",
        "cfg_section": "webform_config",
        "title": "CÔNG VIỆC 3: Điền 3 Web Form Thủy Văn",
        "subtasks": [
            {"sub_key": "cv3_1", "name": "3.1. Hồ thủy điện Bộ Công Thương"},
            {"sub_key": "cv3_2", "name": "3.2. CSDL Thủy điện Việt Nam"},
            {"sub_key": "cv3_3", "name": "3.3. PMIS - QLKT VNPD"},
        ],
    },
    {
        "group_key": "cv4",
        "cfg_section": "zalo_config",
        "title": "CÔNG VIỆC 4: Báo Cáo Zalo",
        "subtasks": [
            {"sub_key": "khung_0730", "name": "4.1. Báo cáo sáng"},
            {"sub_key": "khung_1630", "name": "4.2. Báo cáo chiều"},
            {"sub_key": "chot_cong_to", "name": "4.3. Chốt công tơ gửi Đại Ninh"},
        ],
    },
]

AUTOSTART_REG_PATH = r"Software\Microsoft\Windows\CurrentVersion\Run"
AUTOSTART_VALUE_NAME = APP_INTERNAL_NAME


def get_windows_autostart() -> bool:
    if winreg is None:
        return False
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, AUTOSTART_REG_PATH, 0, winreg.KEY_READ) as key:
            val, _ = winreg.QueryValueEx(key, AUTOSTART_VALUE_NAME)
            return bool(val)
    except Exception:
        return False


def set_windows_autostart(enable: bool) -> bool:
    """Chỉ ghi HKCU\\...\\Run khi Admin chủ động bật công tắc (opt-in, thân thiện Anti-AV)."""
    if winreg is None:
        return False
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, AUTOSTART_REG_PATH, 0, winreg.KEY_ALL_ACCESS) as key:
            if enable:
                if is_frozen():
                    cmd = f'"{sys.executable}" --minimized'
                else:
                    py_dir = Path(sys.executable).parent
                    pythonw = py_dir / "pythonw.exe"
                    exe_path = str(pythonw if pythonw.exists() else Path(sys.executable))
                    script_path = str((get_app_dir() / "app_desktop.py").resolve())
                    cmd = f'"{exe_path}" "{script_path}" --minimized'
                winreg.SetValueEx(key, AUTOSTART_VALUE_NAME, 0, winreg.REG_SZ, cmd)
            else:
                try:
                    winreg.DeleteValue(key, AUTOSTART_VALUE_NAME)
                except FileNotFoundError:
                    pass
        return True
    except Exception:
        return False


class ThreadLocalLogRouter:
    """Định tuyến print() từ các luồng worker nền vào bảng Nhật ký trên giao diện mà không làm hỏng stdout gốc."""

    def __init__(self, orig_stream):
        self._orig = orig_stream
        self._local = threading.local()

    def set_callback(self, cb):
        self._local.cb = cb

    def clear_callback(self):
        self._local.cb = None

    def write(self, data: str):
        if self._orig is not None:
            try:
                self._orig.write(data)
            except Exception:
                pass
        cb = getattr(self._local, "cb", None)
        if cb and data:
            buf = getattr(self._local, "buf", "") + data
            while "\n" in buf:
                line, buf = buf.split("\n", 1)
                if line.strip():
                    cb(line)
            self._local.buf = buf

    def flush(self):
        if self._orig is not None:
            try:
                self._orig.flush()
            except Exception:
                pass
        cb = getattr(self._local, "cb", None)
        buf = getattr(self._local, "buf", "")
        if cb and buf.strip():
            cb(buf.strip())
            self._local.buf = ""


_STDOUT_ROUTER = ThreadLocalLogRouter(sys.stdout)
sys.stdout = _STDOUT_ROUTER


# @FIXED [29-12-2026]: Toàn bộ thuộc tính nội bộ trên DesktopAPI (đặc biệt _window, _tray_icon, _config) BẮT BUỘC đặt tiền tố '_' để pywebview 6.x inject_pywebview không quét đệ quy vào webview.Window.height gây treo/deadlock lúc khởi động - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
class DesktopAPI:
    def __init__(self):
        ensure_runtime_layout()
        self._data_dir = str(get_data_dir())
        self._window: Optional[webview.Window] = None
        self._tray_icon = None
        self._stop_event = threading.Event()
        self._cfg_lock = threading.Lock()
        self._sched_lock = threading.Lock()
        self._log_lock = threading.Lock()

        self._logs: collections.deque = collections.deque(maxlen=800)
        self._log_seq = 0
        self._data_cache: Dict[str, tuple] = {}
        self._zalo_previews: Dict[str, str] = {}
        self._last_update_check: Optional[dict] = None
        self._pending_alerts: List[dict] = []
        self._alerted_today: set = set()
        self._embedded_sched = schedule.Scheduler()
        self._total_scheduled_jobs = 0

        self._config = self._load_and_normalize_config()
        app_set = self._config.setdefault("app_settings", {})
        self._current_role = app_set.get("last_role", "Admin")
        if self._current_role not in auth_manager.VALID_ROLES:
            self._current_role = "Admin"
        self._authenticated = bool(app_set.get("remember_login", False)) or ("--no-login" in sys.argv)

        self._reload_scheduler()
        self._start_background_scheduler()
        self._log(f"[✓] Khởi động {APP_NAME} v{APP_VERSION} — DATA_DIR: {self._data_dir}")

    def _load_and_normalize_config(self) -> dict:
        cfg_path = get_config_path()
        cfg = read_json_safe(cfg_path, {})
        changed = auth_manager.ensure_auth_config(cfg)

        # Xóa hoàn toàn cv3_4 nếu còn sót trong cấu hình cũ
        wf_tasks = cfg.setdefault("webform_config", {}).setdefault("tasks", {})
        if "cv3_4" in wf_tasks:
            del wf_tasks["cv3_4"]
            changed = True

        # Ẩn công việc 1.3 (bao_cao_3) mà KHÔNG xóa khỏi cấu hình để có thể hiện lại khi cần
        bc3 = cfg.setdefault("email_config", {}).setdefault("tasks", {}).get("bao_cao_3")
        if isinstance(bc3, dict) and "hidden" not in bc3:
            bc3["hidden"] = True
            bc3["enabled"] = False
            changed = True

        # Chuẩn hóa Công việc 4 chỉ dùng phương thức Zalo PC (Zalo.exe)
        zalo_cfg = cfg.setdefault("zalo_config", {})
        if zalo_cfg.get("send_method") != "zalo_pc":
            zalo_cfg["send_method"] = "zalo_pc"
            changed = True

        # Đảm bảo tồn tại công việc 4.3 (chot_cong_to) và đồng bộ tên mới
        zalo_tasks = zalo_cfg.setdefault("tasks", {})
        if "chot_cong_to" not in zalo_tasks:
            zalo_tasks["chot_cong_to"] = {
                "enabled": True,
                "task_type": "excel_file",
                "name": "4.3 Chốt công tơ gửi Đại Ninh",
                "schedule_times": ["00:05"],
                "source_mode": "google_drive",
                "google_sheet_id": ZaloReportSender.DEFAULT_CHOT_CONG_TO_SHEET_ID,
                "google_drive_url": f"https://docs.google.com/spreadsheets/d/{ZaloReportSender.DEFAULT_CHOT_CONG_TO_SHEET_ID}/edit",
                "local_file_path": "",
                "recipient_name": "My Documents",
                "recipients": ["My Documents"],
                "message_template": ZaloReportSender.DEFAULT_CHOT_CONG_TO_TEMPLATE,
            }
            changed = True
        else:
            old_name = str(zalo_tasks["chot_cong_to"].get("name", "")).strip()
            if old_name in (
                "",
                "Khung 3: Sản lượng chốt công tơ",
                "Khung 3: Sản lượng chốt công tơ (Excel)",
                "4.3 Sản lượng chốt công tơ",
                "4.3. Sản lượng chốt công tơ",
            ):
                zalo_tasks["chot_cong_to"]["name"] = "4.3 Chốt công tơ gửi Đại Ninh"
                changed = True

        app_set = cfg.setdefault("app_settings", {})
        if not app_set.get("update_source"):
            app_set["update_source"] = DEFAULT_GITHUB_RELEASE_API
            changed = True
        if "github_token" not in app_set:
            app_set["github_token"] = ""
            changed = True

        if changed and cfg_path.parent.exists():
            try:
                atomic_write_json(cfg_path, cfg)
            except Exception:
                pass
        return cfg

    def _save_config_atomic(self):
        with self._cfg_lock:
            atomic_write_json(get_config_path(), self._config)

    def _log(self, message: str):
        ts = datetime.now().strftime("%H:%M:%S")
        line = f"[{ts}] {message}"
        with self._log_lock:
            self._logs.append(line)
            self._log_seq += 1

    def _run_in_worker(self, fn):
        def _target():
            _STDOUT_ROUTER.set_callback(self._log)
            try:
                fn()
            except Exception as ex:
                self._log(f"[X] Lỗi tiến trình nền: {ex}")
            finally:
                _STDOUT_ROUTER.flush()
                _STDOUT_ROUTER.clear_callback()

        threading.Thread(target=_target, daemon=True).start()

    # @FIXED [29-12-2026]: Bọc các job lịch chạy vào luồng worker bất đồng bộ và nhả _sched_lock trước khi chạy để không khóa giao diện khi đến giờ báo cáo - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    def _reload_scheduler(self):
        with self._sched_lock:
            self._total_scheduled_jobs = register_all_schedules(
                self._embedded_sched, self._config, log_fn=lambda *_: None, verbose=False
            )
            for job in self._embedded_sched.jobs:
                orig_fn = job.job_func
                job.job_func = lambda f=orig_fn: self._run_in_worker(f)

    def _start_background_scheduler(self):
        def _loop():
            # Đợi 2s ban đầu để WebView2 khởi tạo xong hoàn toàn trước khi quét nền
            if self._stop_event.wait(2.0):
                return
            while not self._stop_event.is_set():
                try:
                    if not is_external_daemon_alive(max_age_sec=20.0):
                        with self._sched_lock:
                            # Mỗi job đã được bọc _run_in_worker nên trả về ngay trong <1ms, không khóa _sched_lock
                            self._embedded_sched.run_pending()
                    self._scan_pre_alerts()
                except Exception as ex:
                    self._log(f"[!] Lỗi bộ lập lịch ngầm: {ex}")
                self._stop_event.wait(5.0)

        threading.Thread(target=_loop, daemon=True).start()

    def _scan_pre_alerts(self):
        app_set = self._config.get("app_settings", {})
        if not app_set.get("pre_alert_enabled", True):
            return
        try:
            alert_mins = max(1, min(120, int(app_set.get("pre_alert_minutes", 5))))
        except Exception:
            alert_mins = 5

        now = datetime.now()
        today_str = now.strftime("%Y-%m-%d")
        self._alerted_today = {k for k in self._alerted_today if k.startswith(today_str)}

        for grp in DASHBOARD_SCHEMA:
            sec = self._config.get(grp["cfg_section"], {})
            if not sec.get("auto_enabled", True):
                continue
            tasks = sec.get("tasks", {})
            for sub in grp["subtasks"]:
                t_cfg = tasks.get(sub["sub_key"], {})
                if t_cfg.get("hidden", False) or not t_cfg.get("enabled", False):
                    continue
                for tm_str in t_cfg.get("schedule_times", []):
                    tm_clean = str(tm_str).strip()
                    if ":" not in tm_clean:
                        continue
                    try:
                        th, tm = map(int, tm_clean.split(":"))
                        slot_dt = now.replace(hour=th, minute=tm, second=0, microsecond=0)
                    except Exception:
                        continue
                    diff_sec = (slot_dt - now).total_seconds()
                    if 15 <= diff_sec <= alert_mins * 60:
                        aid = f"{today_str}_{grp['group_key']}_{sub['sub_key']}_{tm_clean}"
                        if aid not in self._alerted_today:
                            self._alerted_today.add(aid)
                            rem = max(1, int(round(diff_sec / 60.0)))
                            alert_obj = {
                                "group_key": grp["group_key"],
                                "sub_key": sub["sub_key"],
                                "task_name": sub["name"],
                                "schedule_time": tm_clean,
                                "remaining_mins": rem,
                            }
                            self._pending_alerts.append(alert_obj)
                            self._log(f"[⚠️] Sắp đến giờ chạy [{sub['name']}] lúc {tm_clean} (còn ~{rem} phút)!")
                            self._notify("Sắp đến giờ báo cáo", f"{sub['name']} lúc {tm_clean} (còn ~{rem} phút)")

    def _notify(self, title: str, message: str, is_error: bool = False):
        app_set = self._config.get("app_settings", {})
        if is_error and not app_set.get("notify_on_error", True):
            return
        if not is_error and not app_set.get("notify_on_success", True):
            return
        if HAS_PYSTRAY and self._tray_icon and hasattr(self._tray_icon, "notify"):
            try:
                self._tray_icon.notify(message, title)
            except Exception:
                pass

    def _get_creds_status(self) -> dict:
        raw_path = self._config.get("email_config", {}).get("credentials_file", "")
        cpath = resolve_credentials_path(raw_path)
        if cpath.exists():
            data = read_json_safe(cpath, {})
            email = data.get("client_email", "File JSON không chứa client_email")
            return {"exists": True, "email": email, "path": str(cpath)}
        return {"exists": False, "email": "Chưa nạp credentials.json", "path": str(cpath)}

    def _quick_data_status(self, group_key: str, sub_key: str) -> tuple:
        ck = f"{group_key}:{sub_key}"
        if ck in self._data_cache:
            return self._data_cache[ck]

        if group_key == "cv1":
            t = self._config.get("email_config", {}).get("tasks", {}).get(sub_key, {})
            if t.get("source_mode") == "google_drive" and t.get("google_drive_folder_url"):
                return (True, "Sẵn sàng", "Liên kết Google Drive")
            if t.get("local_file_path") and os.path.exists(t["local_file_path"]):
                return (True, "Sẵn sàng", f"Cục bộ: {os.path.basename(t['local_file_path'])}")
            return (False, "Chưa sẵn sàng", "Chưa cấu hình nguồn file")

        if group_key == "cv2":
            t = self._config.get("nsmo_config", {}).get("tasks", {}).get(sub_key, {})
            if t.get("source_mode") == "google_drive" and (t.get("google_drive_folder_url") or t.get("google_drive_url")):
                return (True, "Sẵn sàng", "Liên kết Google Drive")
            if t.get("local_file_path") and os.path.exists(t["local_file_path"]):
                return (True, "Sẵn sàng", f"Cục bộ: {os.path.basename(t['local_file_path'])}")
            return (False, "Chưa sẵn sàng", "Chưa cấu hình file mẫu")

        if group_key == "cv3":
            t = self._config.get("webform_config", {}).get("tasks", {}).get(sub_key, {})
            if t.get("source_mode") == "google_drive" and (t.get("google_drive_folder_url") or t.get("google_drive_url")):
                return (True, "Sẵn sàng", f"Google Drive ({t.get('sheet_name', '')})")
            if t.get("local_file_path") and os.path.exists(t["local_file_path"]):
                return (True, "Sẵn sàng", f"Cục bộ: {os.path.basename(t['local_file_path'])}")
            return (False, "Chưa sẵn sàng", "Chưa kết nối nguồn số liệu")

        if group_key == "cv4":
            zc = self._config.get("zalo_config", {})
            t = zc.get("tasks", {}).get(sub_key, {})
            if sub_key == "chot_cong_to":
                sid = t.get("google_sheet_id") or t.get("google_drive_url")
                if (t.get("source_mode", "google_drive") == "google_drive" and sid) or (t.get("local_file_path") and os.path.exists(t["local_file_path"])):
                    return (True, "Sẵn sàng", "Google Sheet chốt công tơ (Excel)")
                return (False, "Chưa sẵn sàng", "Chưa cấu hình Google Sheet ID")
            if zc.get("source_mode") == "google_drive" and (zc.get("google_drive_folder_url") or zc.get("google_drive_url")):
                return (True, "Sẵn sàng", f"Google Sheet: {zc.get('sheet_name', 'data')}")
            if zc.get("local_file_path") and os.path.exists(zc["local_file_path"]):
                return (True, "Sẵn sàng", f"Cục bộ: {os.path.basename(zc['local_file_path'])}")
            return (False, "Chưa sẵn sàng", "Chưa kết nối file số liệu")

        return (False, "Chưa sẵn sàng", "")

    def _build_dashboard_payload(self) -> dict:
        exec_map = read_json_safe(get_task_status_path(), {})
        today_str = datetime.now().strftime("%d/%m/%Y")

        groups_out = []
        total_subtasks = 0
        total_slots = 0
        auto_on_count = 0
        data_ready_count = 0
        success_count = 0

        for grp in DASHBOARD_SCHEMA:
            g_key = grp["group_key"]
            sec = self._config.get(grp["cfg_section"], {})
            p_on = bool(sec.get("auto_enabled", True))
            tasks = sec.get("tasks", {})
            rows = []

            visible_sub_count = 0
            for sub in grp["subtasks"]:
                s_key = sub["sub_key"]
                t_cfg = tasks.get(s_key, {})
                if t_cfg.get("hidden", False):
                    continue
                visible_sub_count += 1
                total_subtasks += 1

                is_ready, data_label, data_note = self._quick_data_status(g_key, s_key)
                if is_ready:
                    data_ready_count += 1

                s_enabled = bool(t_cfg.get("enabled", False))
                eff_auto = p_on and s_enabled
                if eff_auto:
                    auto_on_count += 1

                times = t_cfg.get("schedule_times", []) or ["Chưa cài"]
                for tm in times:
                    total_slots += 1
                    row_id = f"{g_key}:{s_key}:{tm}" if len(times) > 1 else f"{g_key}:{s_key}"
                    st = exec_map.get(f"{g_key}:{s_key}:{tm}")
                    if not st and len(times) == 1:
                        st = exec_map.get(f"{g_key}:{s_key}")
                    elif not st:
                        gen = exec_map.get(f"{g_key}:{s_key}")
                        if gen and today_str in str(gen.get("time", "")):
                            try:
                                if abs(int(gen["time"].split(":")[0]) - int(tm.split(":")[0])) <= 1:
                                    st = gen
                            except Exception:
                                pass

                    if st:
                        is_ok = bool(st.get("success", False))
                        short_t = str(st.get("time", "")).split(" ")[0]
                        send_state = "success" if is_ok else "failed"
                        send_label = f"Thành công {short_t}".strip() if is_ok else f"Lỗi {short_t}".strip()
                        detail = str(st.get("message") or data_note)
                        if is_ok:
                            success_count += 1
                    else:
                        send_state = "pending"
                        send_label = "Chờ gửi"
                        detail = data_note

                    rows.append({
                        "id": row_id,
                        "group_key": g_key,
                        "sub_key": s_key,
                        "name": f"{sub['name']} [{tm}]" if len(times) > 1 else sub["name"],
                        "time": tm,
                        "data_ready": is_ready,
                        "data_label": data_label,
                        "auto_on": eff_auto,
                        "sub_enabled": s_enabled,
                        "send_state": send_state,
                        "send_label": send_label,
                        "detail": detail,
                    })

            groups_out.append({
                "group_key": g_key,
                "title": grp["title"],
                "auto_on": p_on,
                "subtask_count": visible_sub_count,
                "rows": rows,
            })

        return {
            "kpi": {
                "total_subtasks": total_subtasks,
                "total_slots": total_slots,
                "auto_on": auto_on_count,
                "data_ready": data_ready_count,
                "success": success_count,
                "pending_or_fail": max(0, total_slots - success_count),
            },
            "groups": groups_out,
        }

    def _emit_js(self, script: str):
        win = self._window
        if win:
            def _do():
                try:
                    win.evaluate_js(script)
                except Exception:
                    pass
            threading.Thread(target=_do, daemon=True).start()

    def _restore_from_tray(self, icon=None, item=None):
        if self._window:
            try:
                self._window.show()
                self._window.restore()
            except Exception:
                pass

    def _setup_tray(self):
        if not HAS_PYSTRAY or self._tray_icon is not None:
            return

        def _make_img():
            logo = get_asset_path("app_logo.png")
            if logo.exists():
                try:
                    return Image.open(logo).resize((64, 64), Image.Resampling.LANCZOS)
                except Exception:
                    pass
            img = Image.new("RGBA", (64, 64), (15, 23, 42, 255))
            d = ImageDraw.Draw(img)
            d.rounded_rectangle([8, 8, 56, 56], radius=10, fill=(34, 197, 94, 255))
            return img

        try:
            menu = pystray.Menu(
                pystray.MenuItem("Mo BHPP Report Auto", self._restore_from_tray, default=True),
                pystray.Menu.SEPARATOR,
                pystray.MenuItem("Thoat hoan toan ung dung", self.quit_app),
            )
            self._tray_icon = pystray.Icon(APP_INTERNAL_NAME, _make_img(), f"{APP_NAME} v{APP_VERSION}", menu=menu)
            # Chạy trên luồng daemon để đảm bảo tiến trình luôn thoát sạch khi đóng ứng dụng
            threading.Thread(target=self._tray_icon.run, daemon=True).start()
        except Exception as ex:
            self._log(f"[!] Không thể khởi tạo biểu tượng khay hệ thống: {ex}")

    # ======================== JS-BRIDGE PUBLIC METHODS ========================

    def get_initial_state(self) -> dict:
        alerts = list(self._pending_alerts)
        self._pending_alerts.clear()
        return {
            "version": APP_VERSION,
            "build_info": get_build_info(),
            "data_dir": self._data_dir,
            "is_frozen": is_frozen(),
            "authenticated": self._authenticated,
            "role": self._current_role,
            "role_meta": auth_manager.ROLE_METADATA.get(self._current_role),
            "roles": auth_manager.get_roles_metadata(),
            "theme": self._config.get("app_settings", {}).get("theme", "dark"),
            "config": self._config,
            "dashboard": self._build_dashboard_payload(),
            "creds_status": self._get_creds_status(),
            "autostart_os": get_windows_autostart(),
            "pending_alerts": alerts,
        }

    def login(self, role: str, password: str, remember: bool = False) -> dict:
        ok, msg = auth_manager.verify_login(self._config, role, password)
        if not ok:
            return {"ok": False, "message": msg}
        self._current_role = role
        self._authenticated = True
        app_set = self._config.setdefault("app_settings", {})
        app_set["last_role"] = role
        app_set["remember_login"] = bool(remember)
        self._save_config_atomic()
        self._log(f"[✓] Đăng nhập thành công: {auth_manager.ROLE_METADATA[role]['title']}")
        return {
            "ok": True,
            "message": msg,
            "role": self._current_role,
            "role_meta": auth_manager.ROLE_METADATA[role],
        }

    def change_password(self, target_role: str, new_password: str, current_password: str = "") -> dict:
        ok, msg = auth_manager.change_password(
            self._config, self._current_role, target_role, new_password, current_password=current_password
        )
        if ok:
            self._save_config_atomic()
            self._log(f"[✓] Admin đã cập nhật mật khẩu tài khoản {target_role}.")
        return {"ok": ok, "message": msg}

    def save_config(self, incoming: dict) -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_tasks"):
            return {"ok": False, "message": "Bạn không có quyền lưu cấu hình!"}

        # Cưỡng chế RBAC ở phía backend: Operater chỉ được lưu phần CV1..CV4 (khóa Drive API, app_settings, auth_config)
        allowed_sections = ("email_config", "nsmo_config", "webform_config", "zalo_config")
        for sec in allowed_sections:
            if sec in incoming and isinstance(incoming[sec], dict):
                old_creds = self._config.get(sec, {}).get("credentials_file", "credentials.json")
                self._config[sec] = incoming[sec]
                if not auth_manager.has_permission(self._current_role, "manage_drive_api"):
                    self._config[sec]["credentials_file"] = old_creds

        # Xóa sạch cv3_4 phòng trường hợp payload cũ gửi lên và chuẩn hóa Zalo PC
        self._config.setdefault("webform_config", {}).setdefault("tasks", {}).pop("cv3_4", None)
        self._config.setdefault("zalo_config", {})["send_method"] = "zalo_pc"

        self._save_config_atomic()
        self._reload_scheduler()
        self._log("[✓] Đã lưu cấu hình hệ thống an toàn (Atomic Write) và đồng bộ lịch chạy.")
        return {"ok": True, "message": "Đã lưu cấu hình thành công!", "dashboard": self._build_dashboard_payload()}

    # @FIXED [31-12-2026]: Tự động lưu tức thì các ô số liệu nhập tay CV4.1/4.2 xuống config.json mà không cần bấm Đọc Sheet & Tạo tin nhắn xem trước - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
    def save_cv4_manual_cells(
        self,
        sub_key: str,
        manual_cells: dict,
        visible_manual_cells: Optional[List[str]] = None,
    ) -> dict:
        """Tự động lưu tức thì các ô số liệu nhập tay của CV4.1 & CV4.2 (atomic write, không reload scheduler, không spam log)."""
        if not auth_manager.has_permission(self._current_role, "manage_tasks"):
            return {"ok": False, "message": "Không có quyền cập nhật số liệu nhập tay."}
        if sub_key not in ("khung_0730", "khung_1630"):
            return {"ok": False, "message": "Mục công việc không hợp lệ."}

        with self._cfg_lock:
            tasks = self._config.setdefault("zalo_config", {}).setdefault("tasks", {})
            if sub_key not in tasks:
                return {"ok": False, "message": "Không tìm thấy cấu hình mục chọn."}

            t = tasks[sub_key]
            clean_mc: Dict[str, str] = {}
            if isinstance(manual_cells, dict):
                for k, v in manual_cells.items():
                    code = str(k).strip().upper()
                    val = str(v if v is not None else "").strip()
                    if code and val != "":
                        clean_mc[code] = val

            t["manual_cells"] = clean_mc
            if isinstance(visible_manual_cells, list):
                t["visible_manual_cells"] = [
                    str(x).strip().upper() for x in visible_manual_cells if str(x).strip()
                ]

            if sub_key == "khung_0730":
                t["manual_d3"] = clean_mc.get("D3", "")
                t["default_shift_staff"] = clean_mc.get("O3", "")
                t["default_equipment_status"] = clean_mc.get("P3", "bình thường")
            else:
                t["manual_b10"] = clean_mc.get("B10", "")
                t["manual_c10"] = clean_mc.get("C10", "")
                t["default_shift_staff"] = clean_mc.get("H10", "")
                t["default_equipment_status"] = clean_mc.get("I10", "Bình thường")

            atomic_write_json(get_config_path(), self._config)

        return {
            "ok": True,
            "saved_at": datetime.now().strftime("%H:%M:%S"),
            "manual_cells": clean_mc,
        }

    def toggle_group_auto(self, group_key: str, enabled: bool) -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_tasks"):
            return {"ok": False, "message": "Không có quyền thay đổi chế độ tự động."}
        sec_map = {"cv1": "email_config", "cv2": "nsmo_config", "cv3": "webform_config", "cv4": "zalo_config"}
        sec_name = sec_map.get(group_key)
        if not sec_name:
            return {"ok": False, "message": "Nhóm công việc không hợp lệ."}
        self._config.setdefault(sec_name, {})["auto_enabled"] = bool(enabled)
        self._save_config_atomic()
        self._reload_scheduler()
        st = "BẬT" if enabled else "TẮT"
        self._log(f"[✓] Đã {st} chế độ tự động cho nhóm {group_key.upper()}.")
        return {"ok": True, "message": f"Đã {st} tự động nhóm {group_key.upper()}.", "dashboard": self._build_dashboard_payload()}

    def toggle_subtask_auto(self, group_key: str, sub_key: str, enabled: bool) -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_tasks"):
            return {"ok": False, "message": "Không có quyền thay đổi chế độ tự động."}
        sec_map = {"cv1": "email_config", "cv2": "nsmo_config", "cv3": "webform_config", "cv4": "zalo_config"}
        sec_name = sec_map.get(group_key)
        if not sec_name:
            return {"ok": False, "message": "Nhóm không hợp lệ."}
        sec = self._config.setdefault(sec_name, {})
        tasks = sec.setdefault("tasks", {})
        if sub_key not in tasks:
            return {"ok": False, "message": "Công việc con không tồn tại."}
        # @FIXED [13-11-2026]: Khi bật công việc con mà nhóm cha đang tắt -> tự động bật nhóm cha
        if enabled and not sec.get("auto_enabled", True):
            sec["auto_enabled"] = True
        tasks[sub_key]["enabled"] = bool(enabled)
        self._save_config_atomic()
        self._reload_scheduler()
        st = "BẬT" if enabled else "TẮT"
        self._log(f"[✓] Đã {st} chế độ tự động cho {group_key.upper()}:{sub_key}.")
        return {"ok": True, "message": f"Đã {st} tự động cho mục chọn.", "dashboard": self._build_dashboard_payload()}

    def get_dashboard_state(self) -> dict:
        alerts = list(self._pending_alerts)
        self._pending_alerts.clear()
        return {
            "dashboard": self._build_dashboard_payload(),
            "pending_alerts": alerts,
            "scheduler_alive": True,
            "total_scheduled_jobs": self._total_scheduled_jobs,
        }

    def get_logs(self, since_index: int = 0) -> dict:
        with self._log_lock:
            total = self._log_seq
            start_seq = max(0, total - len(self._logs))
            if since_index <= start_seq:
                lines = list(self._logs)
            elif since_index >= total:
                lines = []
            else:
                offset = since_index - start_seq
                lines = list(self._logs)[offset:]
            return {"next_index": total, "lines": lines}

    def clear_logs(self) -> dict:
        with self._log_lock:
            self._logs.clear()
            self._log_seq = 0
        return {"ok": True}

    def _deep_check_single(self, group_key: str, sub_key: str) -> tuple:
        creds_path = str(resolve_credentials_path(self._config.get("email_config", {}).get("credentials_file", "")))
        if group_key == "cv1":
            sender = EmailSender(self._config, self._data_dir)
            valid, paths, subj, _, rcps, summaries, errs = sender.prepare_email_task_files(sub_key)
            self._log(f" -> [CV1:{sub_key}] Tiêu đề: {subj} | Người nhận: {', '.join(rcps)}")
            for s in summaries:
                self._log(f"    + {s}")
            if valid:
                return (True, "Sẵn sàng", f"Đủ {len(paths)} file hợp lệ")
            for e in errs:
                self._log(f"    [X] {e}")
            return (False, "Chưa sẵn sàng", errs[0] if errs else "Thiếu file")

        if group_key == "cv2":
            checker = NSMODataChecker(self._data_dir, creds_path)
            t_cfg = self._config.get("nsmo_config", {}).get("tasks", {}).get(sub_key, {})
            valid, _, summary, errs = checker.prepare_and_validate(sub_key, t_cfg, custom_creds_path=creds_path)
            self._log(f" -> [CV2:{sub_key}] Tóm tắt: {summary}")
            if valid:
                return (True, "Sẵn sàng", "Số liệu đầy đủ 100%")
            for e in errs:
                self._log(f"    [X] {e}")
            return (False, "Chưa sẵn sàng", errs[0] if errs else "Lỗi số liệu")

        if group_key == "cv3":
            filler = WebFormFiller(self._config, self._data_dir)
            t_cfg = self._config.get("webform_config", {}).get("tasks", {}).get(sub_key, {})
            valid, _, _, summary, errs = filler.prepare_and_validate_task(sub_key, t_cfg, custom_creds_path=creds_path)
            self._log(f" -> [CV3:{sub_key}] Tóm tắt: {summary}")
            if valid:
                return (True, "Sẵn sàng", "Chỉ tiêu thủy văn hợp lệ")
            for e in errs:
                self._log(f"    [X] {e}")
            return (False, "Chưa sẵn sàng", errs[0] if errs else "Lỗi số liệu")

        if group_key == "cv4":
            sender = ZaloReportSender(self._config, self._data_dir)
            t_cfg = self._config.get("zalo_config", {}).get("tasks", {}).get(sub_key, {})
            if sub_key == "chot_cong_to":
                ready, fpath, msg, summary, warns = sender.prepare_cv4_3_file_and_message(t_cfg, custom_creds_path=creds_path)
                pv = f"[File Excel đính kèm]: {os.path.basename(fpath)} ({summary.get('Dung lượng', '')})\n[Sheet]: {summary.get('Danh sách Sheet', '')}\n[Người nhận]: {summary.get('Người nhận / Nhóm Zalo', '')}\n\n[Nội dung tin nhắn]:\n{msg}"
                self._zalo_previews[sub_key] = pv
                self._emit_js(f"window.AppEvents && window.AppEvents.onZaloPreview({json.dumps(sub_key)}, {json.dumps(pv, ensure_ascii=False)})")
                self._log(f" -> [CV4:4.3] {pv}")
                if ready:
                    return (True, "Sẵn sàng", f"Excel: {os.path.basename(fpath)}")
                return (False, "Chưa sẵn sàng", warns[0] if warns else "Lỗi file Excel")
            else:
                ready, _, msg, summary, warns = sender.build_message_from_sheet(sub_key, t_cfg, custom_creds_path=creds_path)
                pv = f"[Người nhận]: {summary.get('Người nhận / Nhóm Zalo', '')}\n\n[Nội dung tin nhắn]:\n{msg}"
                if warns:
                    pv += "\n\n[Lưu ý]:\n- " + "\n- ".join(warns)
                self._zalo_previews[sub_key] = pv
                self._emit_js(f"window.AppEvents && window.AppEvents.onZaloPreview({json.dumps(sub_key)}, {json.dumps(pv, ensure_ascii=False)})")
                self._log(f" -> [CV4:{sub_key}] {msg}")
                if ready:
                    return (True, "Sẵn sàng", "Đã trích xuất đủ số liệu")
                return (False, "Chưa sẵn sàng", warns[0] if warns else "Thiếu số liệu")

        return (False, "Chưa sẵn sàng", "")

    def check_all_data(self) -> dict:
        def _job():
            self._log("=" * 60)
            self._log("[*] BẮT ĐẦU KIỂM TRA SÂU TOÀN BỘ CÔNG VIỆC HIỆN HÀNH...")
            for grp in DASHBOARD_SCHEMA:
                tasks_cfg = self._config.get(grp["cfg_section"], {}).get("tasks", {})
                for sub in grp["subtasks"]:
                    if tasks_cfg.get(sub["sub_key"], {}).get("hidden", False):
                        continue
                    ck = f"{grp['group_key']}:{sub['sub_key']}"
                    try:
                        res = self._deep_check_single(grp["group_key"], sub["sub_key"])
                        self._data_cache[ck] = res
                        self._log(f"  [{'✓' if res[0] else '!'}] {sub['name']}: {res[1]} — {res[2]}")
                    except Exception as ex:
                        self._data_cache[ck] = (False, "Chưa sẵn sàng", str(ex))
                        self._log(f"  [X] {sub['name']}: Lỗi — {ex}")
            self._log("[✓] HOÀN TẤT KIỂM TRA TOÀN BỘ SỐ LIỆU!")
            self._log("=" * 60)

        self._run_in_worker(_job)
        return {"ok": True, "message": "Đang chạy kiểm tra sâu toàn bộ công việc..."}

    def check_task(self, group_key: str, sub_key: str) -> dict:
        def _job():
            ck = f"{group_key}:{sub_key}"
            self._log(f"[*] Đang kiểm tra số liệu {group_key.upper()}:{sub_key}...")
            try:
                res = self._deep_check_single(group_key, sub_key)
                self._data_cache[ck] = res
                self._log(f"[{'✓' if res[0] else '!'}] Kết quả {group_key.upper()}:{sub_key}: {res[1]} — {res[2]}")
            except Exception as ex:
                self._data_cache[ck] = (False, "Chưa sẵn sàng", str(ex))
                self._log(f"[X] Lỗi kiểm tra {group_key.upper()}:{sub_key}: {ex}")

        self._run_in_worker(_job)
        return {"ok": True, "message": f"Đang kiểm tra số liệu {group_key.upper()}:{sub_key}..."}

    def run_task(self, group_key: str, sub_key: str) -> dict:
        def _job():
            self._log(f"[*] Bắt đầu thực thi ngay {group_key.upper()}:{sub_key}...")
            try:
                if group_key == "cv1":
                    EmailSender(self._config, self._data_dir).run_email_task(sub_key)
                    svc_record_task_status("cv1", sub_key, True, "Gửi email thành công qua OWA Chrome")
                elif group_key == "cv2":
                    NSMOUploader(self._config, self._data_dir).run_task(sub_key)
                    svc_record_task_status("cv2", sub_key, True, "Upload NSMO thành công")
                elif group_key == "cv3":
                    t_cfg = self._config.get("webform_config", {}).get("tasks", {}).get(sub_key, {})
                    WebFormFiller(self._config, self._data_dir).run_task(sub_key, override_time=t_cfg.get("test_measurement_time"))
                    svc_record_task_status("cv3", sub_key, True, "Điền Web Form thành công")
                elif group_key == "cv4":
                    ZaloReportSender(self._config, self._data_dir).run_zalo_task(sub_key)
                    svc_record_task_status("cv4", sub_key, True, "Gửi báo cáo Zalo thành công")
                self._log(f"[✓] HOÀN THÀNH {group_key.upper()}:{sub_key}!")
                self._notify("BHPP Report Auto", f"Hoàn thành thành công: {group_key.upper()} ({sub_key})")
            except Exception as ex:
                svc_record_task_status(group_key, sub_key, False, f"Lỗi: {ex}")
                self._log(f"[X] LỖI THỰC THI {group_key.upper()}:{sub_key}: {ex}")
                self._notify("BHPP Report Auto — Lỗi", f"{group_key.upper()} ({sub_key}): {ex}", is_error=True)

        self._run_in_worker(_job)
        return {"ok": True, "message": f"Đang chạy {group_key.upper()}:{sub_key} trên luồng nền..."}

    def get_zalo_preview(self, slot_key: str) -> dict:
        return {"ok": True, "preview": self._zalo_previews.get(slot_key, "")}

    def browse_path(self, kind: str = "folder") -> dict:
        if not self._window:
            return {"ok": False, "path": ""}
        try:
            if kind == "folder":
                res = self._window.create_file_dialog(webview.FileDialog.FOLDER)
            elif kind == "excel":
                res = self._window.create_file_dialog(
                    webview.FileDialog.OPEN, file_types=("Excel Files (*.xlsx;*.xls)", "All files (*.*)")
                )
            elif kind == "exe":
                res = self._window.create_file_dialog(
                    webview.FileDialog.OPEN, file_types=("Executable (*.exe)", "All files (*.*)")
                )
            else:
                res = self._window.create_file_dialog(
                    webview.FileDialog.OPEN, file_types=("JSON Files (*.json)", "All files (*.*)")
                )
            if res and len(res) > 0:
                return {"ok": True, "path": str(res[0])}
            return {"ok": False, "path": ""}
        except Exception as ex:
            return {"ok": False, "path": "", "message": str(ex)}

    def import_credentials_file(self) -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_drive_api"):
            return {"ok": False, "message": "Chỉ tài khoản Admin mới được nạp khóa Google Drive API!"}
        sel = self.browse_path("json")
        if not sel.get("ok") or not sel.get("path"):
            return {"ok": False, "message": ""}
        try:
            src = Path(sel["path"])
            data = json.loads(src.read_text(encoding="utf-8-sig"))
            if "client_email" not in data or "private_key" not in data:
                return {"ok": False, "message": "File JSON không đúng định dạng Google Service Account!"}
            dest = get_data_dir() / "credentials.json"
            atomic_write_json(dest, data)
            for sec in ("email_config", "nsmo_config", "webform_config", "zalo_config"):
                self._config.setdefault(sec, {})["credentials_file"] = "credentials.json"
            self._save_config_atomic()
            st = self._get_creds_status()
            self._log(f"[✓] Đã nạp credentials.json thành công ({st['email']}).")
            return {"ok": True, "message": "Đã nạp credentials.json thành công!", "creds_status": st}
        except Exception as ex:
            return {"ok": False, "message": f"Lỗi đọc file JSON: {ex}"}

    def save_pasted_credentials(self, json_text: str) -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_drive_api"):
            return {"ok": False, "message": "Chỉ tài khoản Admin mới được nạp khóa Google Drive API!"}
        try:
            data = json.loads(json_text)
            if "client_email" not in data or "private_key" not in data:
                return {"ok": False, "message": "Nội dung JSON thiếu client_email hoặc private_key!"}
            dest = get_data_dir() / "credentials.json"
            atomic_write_json(dest, data)
            for sec in ("email_config", "nsmo_config", "webform_config", "zalo_config"):
                self._config.setdefault(sec, {})["credentials_file"] = "credentials.json"
            self._save_config_atomic()
            st = self._get_creds_status()
            self._log(f"[✓] Đã lưu khóa Google Drive API từ nội dung dán ({st['email']}).")
            return {"ok": True, "message": "Đã lưu credentials.json thành công!", "creds_status": st}
        except Exception as ex:
            return {"ok": False, "message": f"JSON không hợp lệ: {ex}"}

    def test_drive_connection(self) -> dict:
        def _job():
            self._log("[*] Đang kiểm tra kết nối Google Drive API...")
            try:
                checker = NSMODataChecker(self._data_dir)
                svc = checker.get_drive_service()
                about = svc.about().get(fields="user(emailAddress)").execute()
                email = about.get("user", {}).get("emailAddress", "OK")
                self._log(f"[✓] Kết nối Google Drive API thành công! Service Account: {email}")
            except Exception as ex:
                self._log(f"[X] Kết nối Google Drive API thất bại: {ex}")

        self._run_in_worker(_job)
        return {"ok": True, "message": "Đang kiểm tra kết nối Google Drive API..."}

    def copy_to_clipboard(self, text: str) -> dict:
        try:
            ZaloReportSender.copy_text_to_clipboard(str(text))
            return {"ok": True}
        except Exception as ex:
            return {"ok": False, "message": str(ex)}

    def set_behavior(self, key: str, value: Any) -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_app_behavior"):
            return {"ok": False, "message": "Chỉ tài khoản Admin mới được thay đổi hành vi ứng dụng!"}
        app_set = self._config.setdefault("app_settings", {})
        if key == "autostart_windows":
            ok = set_windows_autostart(bool(value))
            app_set["autostart_windows"] = bool(value)
            app_set["autostart"] = bool(value)
            self._save_config_atomic()
            return {
                "ok": ok,
                "autostart_os": get_windows_autostart(),
                "message": f"Đã {'BẬT' if value else 'TẮT'} khởi động cùng Windows." if ok else "Không thể cập nhật Registry Windows.",
            }
        if key == "pre_alert_minutes":
            val = max(1, min(120, int(value)))
            app_set[key] = val
            self._save_config_atomic()
            return {"ok": True, "message": f"Đã đặt cảnh báo trước {val} phút."}
        app_set[key] = bool(value)
        self._save_config_atomic()
        return {"ok": True, "message": "Đã cập nhật hành vi ứng dụng."}

    def set_theme(self, theme: str) -> dict:
        t = "light" if theme == "light" else "dark"
        self._config.setdefault("app_settings", {})["theme"] = t
        self._save_config_atomic()
        return {"ok": True}

    def test_pre_alert(self) -> dict:
        mins = int(self._config.get("app_settings", {}).get("pre_alert_minutes", 5))
        return {
            "ok": True,
            "alert": {
                "group_key": "cv4",
                "sub_key": "chot_cong_to",
                "task_name": "4.3. Chốt công tơ gửi Đại Ninh",
                "schedule_time": "00:05",
                "remaining_mins": mins,
            },
        }

    def save_update_settings(self, update_source: str, github_token: str = "") -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_app_behavior"):
            return {"ok": False, "message": "Chỉ tài khoản Admin mới được lưu cấu hình nguồn cập nhật!"}
        app_set = self._config.setdefault("app_settings", {})
        app_set["update_source"] = (update_source or DEFAULT_GITHUB_RELEASE_API).strip()
        app_set["github_token"] = (github_token or "").strip()
        self._save_config_atomic()
        self._log("[✓] Đã lưu cấu hình nguồn cập nhật phiên bản (Auto-Updater).")
        return {"ok": True, "message": "Đã lưu nguồn cập nhật & token an toàn vào máy cục bộ!"}

    def check_app_update(self, source: str = "", github_token: Optional[str] = None) -> dict:
        app_set = self._config.get("app_settings", {})
        src = (source or app_set.get("update_source") or DEFAULT_GITHUB_RELEASE_API).strip()
        tok = (github_token if github_token is not None else app_set.get("github_token", "")).strip()

        def _job():
            self._log(f"[*] Đang kiểm tra phiên bản mới từ: {src}")
            res = updater.check_for_updates(src, github_token=tok)
            self._last_update_check = res
            if res.get("ok"):
                if res.get("has_update"):
                    self._log(f"[✓] Phát hiện bản mới v{res.get('remote_version')} (hiện tại: v{res.get('current_version')}).")
                else:
                    self._log(f"[✓] Đang dùng phiên bản mới nhất (v{res.get('current_version')}).")
            else:
                self._log(f"[!] Kiểm tra cập nhật chưa thành công: {res.get('error')}")
            self._emit_js(f"window.AppEvents && window.AppEvents.onUpdateCheckResult({json.dumps(res, ensure_ascii=False)})")

        self._run_in_worker(_job)
        return {"ok": True, "message": "Đang kiểm tra bản cập nhật mới..."}

    def apply_app_update(
        self,
        package_source: str,
        is_remote_url: bool = True,
        expected_sha256: str = "",
        new_version: str = "",
        use_octet_stream: bool = False,
    ) -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_app_behavior"):
            return {"ok": False, "message": "Chỉ tài khoản Admin mới được phép cài đặt bản cập nhật!"}

        tok = (self._config.get("app_settings", {}).get("github_token") or "").strip()

        def _job():
            def _progress(pct: int, msg: str):
                self._emit_js(
                    f"window.AppEvents && window.AppEvents.onUpdateProgress({int(pct)}, {json.dumps(msg, ensure_ascii=False)}, false, false)"
                )

            self._log(f"[*] Bắt đầu cập nhật tại chỗ lên v{new_version or 'mới'}...")
            res = updater.prepare_and_launch_inplace_update(
                package_source=package_source,
                is_remote_url=bool(is_remote_url),
                expected_sha256=expected_sha256 or "",
                new_version=new_version or "",
                github_token=tok,
                use_octet_stream=bool(use_octet_stream),
                progress_cb=_progress,
            )
            if res.get("ok") and res.get("restarting"):
                self._log(f"[✓] {res.get('message')}")
                self._emit_js(
                    f"window.AppEvents && window.AppEvents.onUpdateProgress(100, {json.dumps(res.get('message'), ensure_ascii=False)}, true, false)"
                )
                time.sleep(0.8)
                self.quit_app()
            else:
                err = res.get("error") or "Cập nhật thất bại."
                self._log(f"[X] {err}")
                self._emit_js(
                    f"window.AppEvents && window.AppEvents.onUpdateProgress(0, {json.dumps(err, ensure_ascii=False)}, true, true)"
                )

        self._run_in_worker(_job)
        return {"ok": True, "message": "Đang tải & xác minh gói cập nhật..."}

    def apply_manual_zip_update(self) -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_app_behavior"):
            return {"ok": False, "message": "Chỉ tài khoản Admin mới được cập nhật từ file ZIP!"}
        if not self._window:
            return {"ok": False, "message": ""}
        try:
            res = self._window.create_file_dialog(
                webview.FileDialog.OPEN,
                file_types=("ZIP Update Package (*.zip)", "All files (*.*)"),
            )
            if not res or len(res) == 0:
                return {"ok": False, "message": ""}
            zip_path = str(res[0])
            return self.apply_app_update(zip_path, is_remote_url=False, expected_sha256="", new_version="", use_octet_stream=False)
        except Exception as ex:
            return {"ok": False, "message": f"Lỗi chọn file ZIP: {ex}"}

    def export_config_backup(self) -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_accounts"):
            return {"ok": False, "message": "Chỉ Admin mới được sao lưu cấu hình!"}
        if not self._window:
            return {"ok": False, "message": ""}
        try:
            dest = self._window.create_file_dialog(
                webview.FileDialog.SAVE,
                save_filename=f"bhpp_config_backup_{datetime.now().strftime('%Y%m%d')}.json",
                file_types=("JSON Files (*.json)",),
            )
            if not dest:
                return {"ok": False, "message": ""}
            out_path = Path(dest[0] if isinstance(dest, (list, tuple)) else dest)
            atomic_write_json(out_path, self._config)
            self._log(f"[✓] Đã xuất bản sao lưu cấu hình tới: {out_path}")
            return {"ok": True, "message": f"Đã xuất sao lưu tới {out_path.name}", "path": str(out_path)}
        except Exception as ex:
            return {"ok": False, "message": f"Lỗi xuất sao lưu: {ex}"}

    def import_config_backup(self) -> dict:
        if not auth_manager.has_permission(self._current_role, "manage_accounts"):
            return {"ok": False, "message": "Chỉ Admin mới được khôi phục cấu hình!"}
        sel = self.browse_path("json")
        if not sel.get("ok") or not sel.get("path"):
            return {"ok": False, "message": ""}
        try:
            loaded = json.loads(Path(sel["path"]).read_text(encoding="utf-8-sig"))
            if not isinstance(loaded, dict) or "email_config" not in loaded:
                return {"ok": False, "message": "File JSON không đúng cấu trúc config của BHPP Report Auto!"}
            auth_manager.ensure_auth_config(loaded)
            loaded.setdefault("webform_config", {}).setdefault("tasks", {}).pop("cv3_4", None)
            self._config = loaded
            self._save_config_atomic()
            self._reload_scheduler()
            self._log(f"[✓] Đã khôi phục cấu hình từ: {sel['path']}")
            return {"ok": True, "message": "Đã khôi phục cấu hình thành công!", "config": self._config, "dashboard": self._build_dashboard_payload()}
        except Exception as ex:
            return {"ok": False, "message": f"Lỗi khôi phục: {ex}"}

    def hide_to_tray(self) -> dict:
        if self._window:
            self._window.hide()
            self._notify("BHPP Report Auto", "Ứng dụng đang chạy ẩn trên khay hệ thống và vẫn giữ lịch chạy tự động.")
        return {"ok": True}

    def quit_app(self, icon=None, item=None) -> dict:
        self._stop_event.set()
        if self._tray_icon:
            try:
                self._tray_icon.visible = False
                self._tray_icon.stop()
            except Exception:
                pass
            self._tray_icon = None
        if self._window:
            try:
                self._window.destroy()
            except Exception:
                pass
        return {"ok": True}


def _acquire_single_instance_mutex():
    try:
        mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "Global\\BHPPReportAuto_SingleInstance_Mutex")
        if ctypes.windll.kernel32.GetLastError() == 183:
            ctypes.windll.user32.MessageBoxW(
                0,
                "Ứng dụng BHPP Report Auto đang chạy sẵn trên máy tính (kiểm tra khay hệ thống gần đồng hồ).",
                "BHPP Report Auto đang chạy",
                0x30,
            )
            return None
        return mutex
    except Exception:
        return True


def main():
    mutex = _acquire_single_instance_mutex()
    if mutex is None:
        sys.exit(0)

    api = DesktopAPI()

    ui_index = get_ui_dir() / "index.html"
    if not ui_index.exists():
        raise FileNotFoundError(f"Không tìm thấy giao diện người dùng tại: {ui_index}")

    start_hidden = "--minimized" in sys.argv
    win = webview.create_window(
        title=f"{APP_NAME} v{APP_VERSION} — VNPD",
        url=str(ui_index),
        js_api=api,
        width=1340,
        height=860,
        min_size=(1024, 680),
        hidden=start_hidden,
        background_color="#0B1120",
    )
    api._window = win

    def on_closing():
        if api._stop_event.is_set():
            return True
        if api._config.get("app_settings", {}).get("minimize_to_tray", True) and HAS_PYSTRAY and api._tray_icon:
            # Gọi evaluate_js bất đồng bộ ngoài luồng WinForms UI để tránh deadlock WebView2
            api._emit_js("window.showCloseConfirmModal && window.showCloseConfirmModal()")
            return False
        api._stop_event.set()
        if api._tray_icon:
            try:
                api._tray_icon.visible = False
                api._tray_icon.stop()
            except Exception:
                pass
        return True

    win.events.closing += on_closing

    def on_webview_ready():
        # Khởi tạo System Tray sau khi WebView2 & WinForms STA đã ổn định (tránh tranh chấp COM lúc mở app)
        api._setup_tray()

    webview_cache_dir = get_data_dir() / "webview_cache"
    webview_cache_dir.mkdir(parents=True, exist_ok=True)

    icon_path = get_asset_path("app_icon.ico")
    start_kwargs = {
        "func": on_webview_ready,
        "gui": "edgechromium",
        "debug": False,
        "storage_path": str(webview_cache_dir),
    }
    if icon_path.exists():
        start_kwargs["icon"] = str(icon_path)
    webview.start(**start_kwargs)


if __name__ == "__main__":
    main()
