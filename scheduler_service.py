import os
import sys
import json
import time
import argparse
from datetime import datetime

for _stream in (sys.stdout, sys.stderr):
    if _stream is not None and hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

import schedule

from app_paths import (
    atomic_write_json,
    ensure_runtime_layout,
    get_config_path,
    get_data_dir,
    get_heartbeat_path,
    get_task_status_path,
    read_json_safe,
)
from email_sender import EmailSender
from nsmo_uploader import NSMOUploader
from webform_filler import WebFormFiller
from zalo_sender import ZaloReportSender

ensure_runtime_layout()
BASE_DIR = str(get_data_dir())
CONFIG_PATH = str(get_config_path())
HEARTBEAT_PATH = str(get_heartbeat_path())
TASK_STATUS_PATH = str(get_task_status_path())


# @FIXED [13-11-2026]: Nâng cấp record_task_status hỗ trợ lưu key khung giờ và tự động suy luận slot_time - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
def record_task_status(group_key: str, sub_key: str, success: bool, message: str = "", slot_time: str = ""):
    """Ghi nhận trạng thái thực thi của công việc con vào file để đồng bộ sang Dashboard GUI"""
    try:
        os.makedirs(os.path.dirname(TASK_STATUS_PATH), exist_ok=True)
        data = {}
        if os.path.exists(TASK_STATUS_PATH):
            try:
                with open(TASK_STATUS_PATH, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                data = {}
        key = f"{group_key}:{sub_key}"
        now = datetime.now()
        now_str = now.strftime("%H:%M:%S %d/%m/%Y")
        entry = {
            "group": group_key,
            "subtask": sub_key,
            "success": bool(success),
            "status": "Thành công" if success else "Không thành công",
            "time": now_str,
            "message": str(message)
        }
        data[key] = entry

        # Nếu chưa có slot_time, tự động suy luận từ config.json
        if not slot_time:
            try:
                cfg = load_config()
                times = []
                if group_key == "cv1":
                    t_cfg = cfg.get("email_config", {}).get("tasks", {}).get(sub_key, {})
                    t_val = t_cfg.get("schedule_time", "")
                    if t_val:
                        times = [t_val]
                elif group_key == "cv2":
                    t_cfg = cfg.get("nsmo_config", {}).get("tasks", {}).get(sub_key, {})
                    times = t_cfg.get("schedule_times", []) or ([t_cfg.get("schedule_time")] if t_cfg.get("schedule_time") else [])
                elif group_key == "cv3":
                    t_cfg = cfg.get("webform_config", {}).get("tasks", {}).get(sub_key, {})
                    times = t_cfg.get("schedule_times", []) or ([t_cfg.get("schedule_time")] if t_cfg.get("schedule_time") else [])
                elif group_key == "cv4":
                    t_cfg = cfg.get("zalo_config", {}).get("tasks", {}).get(sub_key, {})
                    t_val = t_cfg.get("schedule_time", "")
                    if t_val:
                        times = [t_val]

                if len(times) == 1:
                    slot_time = times[0]
                elif len(times) > 1:
                    cur_m = now.hour * 60 + now.minute
                    best_t = None
                    min_diff = 99999
                    for t in times:
                        try:
                            th, tm_val = map(int, str(t).split(":"))
                            diff = abs((th * 60 + tm_val) - cur_m)
                            if diff < min_diff:
                                min_diff = diff
                                best_t = t
                        except Exception:
                            pass
                    if best_t and min_diff <= 180:
                        slot_time = best_t
            except Exception:
                pass

        if slot_time:
            data[f"{group_key}:{sub_key}:{slot_time}"] = entry

        with open(TASK_STATUS_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def load_config():
    if not os.path.exists(CONFIG_PATH):
        raise FileNotFoundError(f"Không tìm thấy file cấu hình tại: {CONFIG_PATH}")
    with open(CONFIG_PATH, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def update_daemon_heartbeat():
    try:
        atomic_write_json(get_heartbeat_path(), {"pid": os.getpid(), "ts": time.time()})
    except Exception:
        pass


def is_external_daemon_alive(max_age_sec: float = 20.0) -> bool:
    try:
        data = read_json_safe(get_heartbeat_path(), {})
        if not data:
            return False
        return (time.time() - float(data.get("ts", 0))) <= max_age_sec
    except Exception:
        return False


def run_email_task_job(task_key: str, force_manual: bool = False):
    """
    Thực hiện gửi 1 trong 3 báo cáo Email hằng ngày của Công việc 1
    task_key: 'bao_cao_1', 'bao_cao_2', hoặc 'bao_cao_3'
    """
    try:
        config = load_config()
    except Exception as e:
        print(f"[X] Lỗi đọc config.json ({task_key}): {e}")
        return

    email_cfg = config.get("email_config", {})
    t_cfg = email_cfg.get("tasks", {}).get(task_key, {})
    if not force_manual:
        if not email_cfg.get("auto_enabled", True) or not t_cfg.get("enabled", True) or t_cfg.get("hidden", False):
            print(f"[⏸] Bỏ qua Email '{task_key}' do đang ẩn hoặc ở trạng thái Dừng Tự động.")
            return

    now = datetime.now()
    print(f"\n{'=' * 60}")
    print(f"[{now.strftime('%Y-%m-%d %H:%M:%S')}] BẮT ĐẦU CÔNG VIỆC 1 (GỬI EMAIL): {task_key.upper()}")
    try:
        sender = EmailSender(config, BASE_DIR)
        sender.run_email_task(task_key)
        record_task_status("cv1", task_key, True, "Gửi email thành công qua OWA Chrome")
        print(f"[{datetime.now().strftime('%H:%M:%S')}] HOÀN THÀNH GỬI EMAIL: {task_key.upper()}.")
    except Exception as e:
        record_task_status("cv1", task_key, False, f"Lỗi: {e}")
        print(f"[X] LỖI KHI GỬI EMAIL ({task_key}): {e}")
    print(f"{'=' * 60}\n")


def run_nsmo_upload_job(task_key: str, force_manual: bool = False):
    """
    Thực hiện quy trình kiểm tra dữ liệu và upload file lên cbtt.nsmo.vn (Công việc 2)
    task_key: 'thuy_van', 'nha_may_dien', hoặc 'tram_dien'
    """
    try:
        config = load_config()
    except Exception as e:
        print(f"[X] Lỗi đọc config.json ({task_key}): {e}")
        return

    nsmo_cfg = config.get("nsmo_config", {})
    t_cfg = nsmo_cfg.get("tasks", {}).get(task_key, {})
    if not force_manual:
        if not nsmo_cfg.get("auto_enabled", True) or not t_cfg.get("enabled", True):
            print(f"[⏸] Bỏ qua Upload NSMO '{task_key}' do đang ở trạng thái Dừng Tự động.")
            return

    now = datetime.now()
    print(f"\n{'=' * 60}")
    print(f"[{now.strftime('%Y-%m-%d %H:%M:%S')}] BẮT ĐẦU CÔNG VIỆC 2 (UPLOAD NSMO): {task_key.upper()}")
    try:
        uploader = NSMOUploader(config, BASE_DIR)
        uploader.run_task(task_key)
        record_task_status("cv2", task_key, True, "Upload NSMO thành công")
        print(f"[{datetime.now().strftime('%H:%M:%S')}] HOÀN THÀNH UPLOAD NSMO: {task_key.upper()}.")
    except Exception as e:
        record_task_status("cv2", task_key, False, f"Lỗi: {e}")
        print(f"[X] LỖI KHI UPLOAD NSMO ({task_key}): {e}")
    print(f"{'=' * 60}\n")


def run_webform_task_job(task_key: str, force_manual: bool = False):
    """
    Thực hiện quy trình tự động đọc dữ liệu và điền Web Form (Công việc 3)
    task_key: 'cv3_1', 'cv3_2', 'cv3_3'
    Khi chạy theo lịch tự động (01:10, 07:10, 13:10, 19:10), luôn lấy Giờ đo = HH:00 hiện tại.
    """
    try:
        config = load_config()
    except Exception as e:
        print(f"[X] Lỗi đọc config.json ({task_key}): {e}")
        return

    wf_cfg = config.get("webform_config", {})
    t_cfg = wf_cfg.get("tasks", {}).get(task_key, {})
    if not force_manual:
        if not wf_cfg.get("auto_enabled", True) or not t_cfg.get("enabled", False) or not t_cfg.get("configured", False):
            print(f"[⏸] Bỏ qua Web Form '{task_key}' do đang ở trạng thái Dừng Tự động hoặc chưa cấu hình.")
            return

    now = datetime.now()
    print(f"\n{'=' * 60}")
    print(f"[{now.strftime('%Y-%m-%d %H:%M:%S')}] BẮT ĐẦU CÔNG VIỆC 3 (ĐIỀN WEB FORM): {task_key.upper()}")
    try:
        filler = WebFormFiller(config, BASE_DIR)
        filler.run_task(task_key, override_time="Tự động (HH:00)")
        record_task_status("cv3", task_key, True, "Điền web form thành công")
        print(f"[{datetime.now().strftime('%H:%M:%S')}] HOÀN THÀNH ĐIỀN WEB FORM: {task_key.upper()}.")
    except Exception as e:
        record_task_status("cv3", task_key, False, f"Lỗi: {e}")
        print(f"[X] LỖI KHI ĐIỀN WEB FORM ({task_key}): {e}")
    print(f"{'=' * 60}\n")


def run_zalo_task_job(task_key: str, force_manual: bool = False):
    """
    Thực hiện quy trình tự động đọc số liệu hoặc xuất file Excel và gửi báo cáo Zalo (Công việc 4)
    task_key: 'khung_0730' (07:30 sáng), 'khung_1630' (16:30 chiều), hoặc 'chot_cong_to' (00:05 chốt công tơ)
    """
    try:
        config = load_config()
    except Exception as e:
        print(f"[X] Lỗi đọc config.json ({task_key}): {e}")
        return

    zalo_cfg = config.get("zalo_config", {})
    t_cfg = zalo_cfg.get("tasks", {}).get(task_key, {})
    if not force_manual:
        if not zalo_cfg.get("auto_enabled", True) or not t_cfg.get("enabled", False):
            print(f"[⏸] Bỏ qua Báo cáo Zalo '{task_key}' do đang ở trạng thái Dừng Tự động.")
            return

    now = datetime.now()
    print(f"\n{'=' * 60}")
    print(f"[{now.strftime('%Y-%m-%d %H:%M:%S')}] BẮT ĐẦU CÔNG VIỆC 4 (GỬI BÁO CÁO ZALO): {task_key.upper()}")
    try:
        sender = ZaloReportSender(config, BASE_DIR)
        sender.run_zalo_task(task_key)
        record_task_status("cv4", task_key, True, "Gửi báo cáo Zalo thành công")
        print(f"[{datetime.now().strftime('%H:%M:%S')}] HOÀN THÀNH GỬI BÁO CÁO ZALO: {task_key.upper()}.")
    except Exception as e:
        record_task_status("cv4", task_key, False, f"Lỗi: {e}")
        print(f"[X] LỖI KHI GỬI BÁO CÁO ZALO ({task_key}): {e}")
    print(f"{'=' * 60}\n")


def _normalize_hhmm(time_str: str) -> str:
    s = str(time_str).strip()
    parts = s.split(":")
    if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
        h, m = int(parts[0]), int(parts[1])
        if 0 <= h <= 23 and 0 <= m <= 59:
            return f"{h:02d}:{m:02d}"
    return ""


def register_all_schedules(sched_obj: schedule.Scheduler, config: dict, log_fn=print, verbose: bool = True) -> int:
    """
    Đăng ký toàn bộ lịch chạy cho 4 Công việc & các công việc con đang bật Tự động.
    Trả về tổng số mốc thời gian đang được kích hoạt.
    """
    sched_obj.clear()
    total_jobs = 0

    # 1. Công việc 1: Email OWA
    email_cfg = config.get("email_config", {})
    email_parent_on = bool(email_cfg.get("auto_enabled", True))
    email_tasks = email_cfg.get("tasks", {})
    if verbose:
        st1 = "ĐANG TỰ ĐỘNG" if email_parent_on else "ĐÃ DỪNG TỰ ĐỘNG"
        log_fn(f"[1] Công việc 1 (Email OWA) — [{st1}]:")
    if email_parent_on:
        for task_key, t_cfg in email_tasks.items():
            if t_cfg.get("hidden", False):
                continue
            if not t_cfg.get("enabled", True):
                if verbose:
                    log_fn(f"    - [Dừng] {t_cfg.get('name', task_key)}")
                continue
            t_times = [ _normalize_hhmm(x) for x in t_cfg.get("schedule_times", []) if _normalize_hhmm(x) ]
            if verbose:
                rcps = ", ".join(t_cfg.get("recipients", []))
                log_fn(f"    - [Tự động] {t_cfg.get('name', task_key)} ➔ [{rcps}] lúc: {t_times}")
            for tm in t_times:
                sched_obj.every().day.at(tm).do(run_email_task_job, task_key=task_key)
                total_jobs += 1

    # 2. Công việc 2: Upload NSMO
    nsmo_cfg = config.get("nsmo_config", {})
    nsmo_parent_on = bool(nsmo_cfg.get("auto_enabled", True))
    nsmo_tasks = nsmo_cfg.get("tasks", {})
    if verbose:
        st2 = "ĐANG TỰ ĐỘNG" if nsmo_parent_on else "ĐÃ DỪNG TỰ ĐỘNG"
        log_fn(f"\n[2] Công việc 2 (Upload NSMO) — [{st2}]:")
    if nsmo_parent_on:
        for task_key, t_cfg in nsmo_tasks.items():
            if not t_cfg.get("enabled", True):
                if verbose:
                    log_fn(f"    - [Dừng] {t_cfg.get('name', task_key)}")
                continue
            t_times = [ _normalize_hhmm(x) for x in t_cfg.get("schedule_times", []) if _normalize_hhmm(x) ]
            if verbose:
                log_fn(f"    - [Tự động] {t_cfg.get('name', task_key)} lúc: {t_times}")
            for tm in t_times:
                sched_obj.every().day.at(tm).do(run_nsmo_upload_job, task_key=task_key)
                total_jobs += 1

    # 3. Công việc 3: Điền 3 Web Form Thủy văn
    wf_cfg = config.get("webform_config", {})
    wf_parent_on = bool(wf_cfg.get("auto_enabled", True))
    wf_tasks = wf_cfg.get("tasks", {})
    if verbose:
        st3 = "ĐANG TỰ ĐỘNG" if wf_parent_on else "ĐÃ DỪNG TỰ ĐỘNG"
        log_fn(f"\n[3] Công việc 3 (Điền Web Form) — [{st3}]:")
    if wf_parent_on:
        for task_key, t_cfg in wf_tasks.items():
            if task_key == "cv3_4":
                continue
            if not t_cfg.get("enabled", False) or not t_cfg.get("configured", False):
                if verbose:
                    log_fn(f"    - [Dừng/Chờ cấu hình] {t_cfg.get('name', task_key)}")
                continue
            t_times = [ _normalize_hhmm(x) for x in t_cfg.get("schedule_times", []) if _normalize_hhmm(x) ]
            if verbose:
                log_fn(f"    - [Tự động] {t_cfg.get('name', task_key)} lúc: {t_times}")
            for tm in t_times:
                sched_obj.every().day.at(tm).do(run_webform_task_job, task_key=task_key)
                total_jobs += 1

    # 4. Công việc 4: Gửi Báo cáo Zalo
    zalo_cfg = config.get("zalo_config", {})
    zalo_parent_on = bool(zalo_cfg.get("auto_enabled", True))
    zalo_tasks = zalo_cfg.get("tasks", {})
    if verbose:
        st4 = "ĐANG TỰ ĐỘNG" if zalo_parent_on else "ĐÃ DỪNG TỰ ĐỘNG"
        log_fn(f"\n[4] Công việc 4 (Báo cáo Zalo) — [{st4}]:")
    if zalo_parent_on:
        for task_key, t_cfg in zalo_tasks.items():
            if not t_cfg.get("enabled", False):
                if verbose:
                    log_fn(f"    - [Dừng] {t_cfg.get('name', task_key)}")
                continue
            t_times = [ _normalize_hhmm(x) for x in t_cfg.get("schedule_times", []) if _normalize_hhmm(x) ]
            if verbose:
                rcps = "; ".join(ZaloReportSender.parse_recipients_list(t_cfg))
                log_fn(f"    - [Tự động] {t_cfg.get('name', task_key)} ➔ [{rcps}] lúc: {t_times}")
            for tm in t_times:
                sched_obj.every().day.at(tm).do(run_zalo_task_job, task_key=task_key)
                total_jobs += 1

    return total_jobs


def start_daemon():
    """Chạy vòng lặp lập lịch định kỳ cho Công việc 1, 2, 3 & 4 (Tự động nạp lại khi config.json thay đổi)."""
    config = load_config()
    last_mtime = os.path.getmtime(CONFIG_PATH) if os.path.exists(CONFIG_PATH) else 0.0

    print("=" * 72)
    print("   HỆ THỐNG LẬP LỊCH TỰ ĐỘNG HÓA BÁO CÁO VNPD (CÔNG VIỆC 1, 2, 3 & 4)")
    print("=" * 72)

    total = register_all_schedules(schedule.default_scheduler, config, log_fn=print, verbose=True)
    print(f"\n[✓] Bộ lập lịch đã sẵn sàng ({total} mốc giờ kích hoạt) và đang chạy ngầm... Nhấn Ctrl+C để dừng.\n")

    while True:
        update_daemon_heartbeat()
        try:
            cur_mtime = os.path.getmtime(CONFIG_PATH) if os.path.exists(CONFIG_PATH) else 0.0
            if cur_mtime != last_mtime:
                last_mtime = cur_mtime
                config = load_config()
                total = register_all_schedules(schedule.default_scheduler, config, log_fn=print, verbose=False)
                print(
                    f"[{datetime.now().strftime('%H:%M:%S')}] [↻] Đã tự động cập nhật lịch chạy mới từ config.json "
                    f"({total} mốc giờ đang kích hoạt)."
                )
        except Exception as e:
            print(f"[!] Lỗi khi kiểm tra thay đổi config.json: {e}")

        schedule.run_pending()
        time.sleep(5)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="VNPD Auto Report System Scheduler")
    parser.add_argument("--email", choices=["bao_cao_1", "bao_cao_2", "bao_cao_3"], help="Chạy gửi báo cáo Email ngay")
    parser.add_argument("--nsmo", choices=["thuy_van", "nha_may_dien", "tram_dien"], help="Chạy upload NSMO ngay")
    parser.add_argument("--webform", choices=["cv3_1", "cv3_2", "cv3_3"], help="Chạy điền Web Form ngay")
    parser.add_argument("--zalo", choices=["khung_0730", "khung_1630", "chot_cong_to"], help="Chạy gửi báo cáo Zalo ngay")
    args = parser.parse_args()

    if args.email:
        run_email_task_job(args.email, force_manual=True)
    elif args.nsmo:
        run_nsmo_upload_job(args.nsmo, force_manual=True)
    elif args.webform:
        run_webform_task_job(args.webform, force_manual=True)
    elif args.zalo:
        run_zalo_task_job(args.zalo, force_manual=True)
    else:
        start_daemon()
