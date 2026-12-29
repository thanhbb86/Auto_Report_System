import hashlib
import hmac
import secrets
from datetime import datetime
from typing import Dict, List, Optional, Tuple

PBKDF2_ITERATIONS = 200_000
VALID_ROLES = ("Admin", "Operater")

# Băm mật khẩu khởi tạo mặc định (PBKDF2-HMAC-SHA256, 200k vòng) để không lưu plaintext trong mã nguồn
_BOOTSTRAP_USERS = {
    "Admin": {
        "salt": "a044c294c29b30a91e3a43e3feefcb3c",
        "hash": "4688421eb5af7dd1130f21a802b3c67542ffafd6fcf334f01019990432ecef09",
        "iterations": PBKDF2_ITERATIONS,
    },
    "Operater": {
        "salt": "c121f23e2daa0c61cecf972523eb51bc",
        "hash": "e32dfd7c65f79342fcddd5c1a3d9667fdd5953e4c5b3ff3ae147cc0c1e1f647c",
        "iterations": PBKDF2_ITERATIONS,
    },
}

ROLE_METADATA = {
    "Admin": {
        "role": "Admin",
        "title": "Quản trị viên (Admin)",
        "short_title": "Admin — Toàn quyền",
        "badge_color": "#22c55e",
        "desc": "Toàn quyền cấu hình hệ thống, khóa Google Drive API, hành vi ứng dụng, đổi mật khẩu tài khoản và điều khiển 4 công việc.",
        "permissions": [
            "full_access",
            "manage_accounts",
            "manage_drive_api",
            "manage_app_behavior",
            "manage_tasks",
            "run_tasks",
        ],
    },
    "Operater": {
        "role": "Operater",
        "title": "Vận hành viên (Operater)",
        "short_title": "Operater — Vận hành CV1–CV4",
        "badge_color": "#38bdf8",
        "desc": "Được cấu hình và vận hành đầy đủ Công việc 1 đến Công việc 4. Khóa mục Drive API, Hành vi ứng dụng và Quản lý tài khoản.",
        "permissions": [
            "manage_tasks",
            "run_tasks",
        ],
    },
}


def hash_password(password: str, salt_hex: Optional[str] = None, iterations: int = PBKDF2_ITERATIONS) -> Dict[str, object]:
    salt = salt_hex or secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        bytes.fromhex(salt),
        int(iterations),
    ).hex()
    return {
        "salt": salt,
        "hash": dk,
        "iterations": int(iterations),
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def verify_password_record(record: dict, password: str) -> bool:
    if not isinstance(record, dict):
        return False
    salt = str(record.get("salt", "")).strip()
    expected_hash = str(record.get("hash", "")).strip()
    iterations = int(record.get("iterations", PBKDF2_ITERATIONS))
    if not salt or not expected_hash:
        return False
    try:
        computed = hashlib.pbkdf2_hmac(
            "sha256",
            (password or "").encode("utf-8"),
            bytes.fromhex(salt),
            iterations,
        ).hex()
        return hmac.compare_digest(computed, expected_hash)
    except Exception:
        return False


def ensure_auth_config(config: dict) -> bool:
    """
    Đảm bảo config['auth_config'] có đủ 2 vai trò Admin & Operater (loại bỏ hoàn toàn User).
    Trả về True nếu có cập nhật cần lưu lại xuống đĩa.
    """
    changed = False
    auth_cfg = config.setdefault("auth_config", {})
    users = auth_cfg.setdefault("users", {})

    # Xóa vai trò User cũ nếu còn tồn tại
    if "User" in users:
        del users["User"]
        changed = True

    for role in VALID_ROLES:
        rec = users.get(role)
        if not isinstance(rec, dict) or not rec.get("salt") or not rec.get("hash"):
            users[role] = dict(_BOOTSTRAP_USERS[role])
            changed = True

    app_settings = config.setdefault("app_settings", {})
    if app_settings.get("last_role") not in VALID_ROLES:
        app_settings["last_role"] = "Operater"
        changed = True

    return changed


def verify_login(config: dict, role: str, password: str) -> Tuple[bool, str]:
    ensure_auth_config(config)
    if role not in VALID_ROLES:
        return False, "Vai trò không hợp lệ. Hệ thống chỉ hỗ trợ tài khoản Admin và Operater."

    record = config.get("auth_config", {}).get("users", {}).get(role)
    if verify_password_record(record, password):
        return True, f"Đăng nhập thành công với tài khoản {ROLE_METADATA[role]['title']}."
    return False, f"Mật khẩu tài khoản {role} không chính xác. Vui lòng thử lại."


def has_permission(role: str, perm: str) -> bool:
    meta = ROLE_METADATA.get(role)
    if not meta:
        return False
    return perm in meta["permissions"]


def change_password(
    config: dict,
    acting_role: str,
    target_role: str,
    new_password: str,
    current_password: Optional[str] = None,
) -> Tuple[bool, str]:
    """
    Chỉ tài khoản Admin mới được phép đổi mật khẩu cho Admin hoặc Operater.
    Khi đổi mật khẩu chính tài khoản Admin, yêu cầu xác nhận mật khẩu hiện tại.
    """
    ensure_auth_config(config)
    if not has_permission(acting_role, "manage_accounts"):
        return False, "Chỉ tài khoản Admin mới có quyền đổi mật khẩu hệ thống."

    if target_role not in VALID_ROLES:
        return False, f"Tài khoản đích '{target_role}' không hợp lệ."

    new_pw = (new_password or "").strip()
    if len(new_pw) < 6:
        return False, "Mật khẩu mới phải có tối thiểu 6 ký tự."

    if target_role == "Admin":
        if not current_password:
            return False, "Vui lòng nhập mật khẩu Admin hiện tại để xác nhận."
        ok, _ = verify_login(config, "Admin", current_password)
        if not ok:
            return False, "Mật khẩu Admin hiện tại không đúng."

    config["auth_config"]["users"][target_role] = hash_password(new_pw)
    return True, f"Đã cập nhật mật khẩu mới cho tài khoản {target_role} thành công!"


def get_roles_metadata() -> List[dict]:
    return [dict(ROLE_METADATA[r]) for r in VALID_ROLES]
