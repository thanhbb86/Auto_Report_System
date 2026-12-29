import json
import os
import shutil
import sys
from pathlib import Path
from typing import Any, Optional

APP_FOLDER_NAME = "BHPPReportAuto"


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def get_app_dir() -> Path:
    """Thư mục chứa file thực thi (.exe) hoặc mã nguồn chính."""
    if is_frozen():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def get_resource_dir() -> Path:
    """Thư mục chứa tài nguyên đóng gói kèm (ui/, app_icon.ico, app_logo.png)."""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        p = Path(meipass)
        if p.exists():
            return p
    return get_app_dir()


def get_data_dir() -> Path:
    """
    Thư mục lưu dữ liệu runtime (config.json, credentials.json, logs, temp_uploads, browser_profile*):
    - Nếu có biến môi trường BHPP_DATA_DIR: dùng đường dẫn chỉ định (hữu ích khi kiểm thử).
    - Nếu đang chạy bản cài đặt (.exe frozen) và không truyền --portable: dùng %LOCALAPPDATA%\\BHPPReportAuto.
    - Nếu chạy trực tiếp từ mã nguồn (dev mode): dùng thư mục dự án hiện tại.
    """
    env_override = os.environ.get("BHPP_DATA_DIR", "").strip()
    if env_override:
        return Path(env_override).resolve()

    if is_frozen() and "--portable" not in sys.argv:
        local_app_data = os.environ.get("LOCALAPPDATA")
        if local_app_data:
            return Path(local_app_data) / APP_FOLDER_NAME
        return Path.home() / "AppData" / "Local" / APP_FOLDER_NAME

    return get_app_dir()


def get_config_path() -> Path:
    return get_data_dir() / "config.json"


def get_logs_dir() -> Path:
    return get_data_dir() / "logs"


def get_screenshots_dir() -> Path:
    return get_logs_dir() / "screenshots"


def get_temp_uploads_dir() -> Path:
    return get_data_dir() / "temp_uploads"


def get_task_status_path() -> Path:
    return get_logs_dir() / "task_execution_status.json"


def get_heartbeat_path() -> Path:
    return get_logs_dir() / "scheduler_heartbeat.json"


def get_browser_profile_dir(name: str = "browser_profile") -> Path:
    return get_data_dir() / name


def get_ui_dir() -> Path:
    for base in (get_resource_dir(), get_app_dir()):
        candidate = base / "ui"
        if candidate.is_dir():
            return candidate
    return get_app_dir() / "ui"


def get_asset_path(filename: str) -> Path:
    for base in (get_resource_dir(), get_app_dir()):
        candidate = base / filename
        if candidate.exists():
            return candidate
    return get_app_dir() / filename


def resolve_credentials_path(raw_path: str = "") -> Path:
    """
    Giải mã đường dẫn file credentials.json an toàn:
    1. Nếu raw_path tồn tại trực tiếp (hoặc tương đối theo DATA_DIR/APP_DIR) -> dùng ngay.
    2. Nếu raw_path trỏ về đường dẫn máy cũ không còn tồn tại -> tự động fallback về DATA_DIR/credentials.json rồi APP_DIR/credentials.json.
    """
    data_dir = get_data_dir()
    app_dir = get_app_dir()

    cleaned = (raw_path or "").strip()
    if cleaned:
        p = Path(cleaned)
        if p.is_absolute():
            if p.exists():
                return p
        else:
            for base in (data_dir, app_dir):
                cand = base / p
                if cand.exists():
                    return cand

    for cand in (data_dir / "credentials.json", app_dir / "credentials.json"):
        if cand.exists():
            return cand

    return data_dir / "credentials.json"


def read_json_safe(path: Path, default: Optional[Any] = None) -> Any:
    """Đọc file JSON với utf-8-sig và trả về giá trị mặc định an toàn nếu lỗi."""
    fallback = {} if default is None else default
    try:
        if not path.exists():
            return fallback
        with path.open("r", encoding="utf-8-sig") as f:
            return json.load(f)
    except Exception:
        return fallback


def atomic_write_json(path: Path, data: Any) -> None:
    """
    Ghi file JSON nguyên tử (Atomic File Write):
    1. Ghi vào file tạm .tmp cùng thư mục
    2. Flush + fsync xuống đĩa và kiểm tra parse JSON hợp lệ
    3. Thay thế file đích bằng os.replace() tránh corrupt data khi mất điện
    """
    path.parent.mkdir(parents=True, exist_ok=True)
    serialized = json.dumps(data, ensure_ascii=False, indent=2)
    # Kiểm tra toàn vẹn JSON trước khi ghi
    json.loads(serialized)

    tmp_path = path.with_name(f"{path.name}.tmp")
    with tmp_path.open("w", encoding="utf-8") as f:
        f.write(serialized)
        f.flush()
        os.fsync(f.fileno())

    os.replace(tmp_path, path)


def ensure_runtime_layout() -> Path:
    """
    Khởi tạo đầy đủ cấu trúc thư mục runtime tại DATA_DIR.
    Khi chạy bản cài đặt lần đầu, tự động migrate config.json / credentials.json
    từ thư mục cài đặt hoặc template mẫu sang %LOCALAPPDATA%\\BHPPReportAuto (không ghi đè dữ liệu sẵn có).
    """
    data_dir = get_data_dir()
    app_dir = get_app_dir()
    res_dir = get_resource_dir()

    data_dir.mkdir(parents=True, exist_ok=True)
    get_logs_dir().mkdir(parents=True, exist_ok=True)
    get_screenshots_dir().mkdir(parents=True, exist_ok=True)
    get_temp_uploads_dir().mkdir(parents=True, exist_ok=True)

    target_cfg = get_config_path()
    if not target_cfg.exists():
        for seed in (
            app_dir / "config.json",
            res_dir / "config.template.json",
            app_dir / "config.template.json",
        ):
            if seed.exists() and seed.resolve() != target_cfg.resolve():
                try:
                    shutil.copy2(seed, target_cfg)
                    break
                except Exception:
                    pass

    target_creds = data_dir / "credentials.json"
    if not target_creds.exists() and data_dir.resolve() != app_dir.resolve():
        seed_creds = app_dir / "credentials.json"
        if seed_creds.exists():
            try:
                shutil.copy2(seed_creds, target_creds)
            except Exception:
                pass

    return data_dir
