"""
Module: version.py
Quản lý thông tin phiên bản và build_id cho BHPP Report Auto.
Khi đóng gói (.exe), file build_meta.json được đặt cạnh BHPPReportAuto.exe
để Auto-Updater nhận diện chính xác phiên bản & bản build đang chạy.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Dict

APP_NAME = "BHPP Report Auto"
APP_INTERNAL_NAME = "BHPPReportAuto"
APP_PUBLISHER = "VNPD - Nha May Thuy Dien Bac Binh"
APP_DESCRIPTION = "He thong tu dong hoa bao cao van hanh Nha may Thuy dien Bac Binh (VNPD)"
APP_VERSION = "2.0.10"
DEFAULT_BUILD_ID = "dev"
GITHUB_REPO = "thanhbb86/Auto_Report_System"
DEFAULT_GITHUB_RELEASE_API = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"


def _candidate_dirs() -> list[Path]:
    dirs: list[Path] = []
    if getattr(sys, "frozen", False):
        dirs.append(Path(sys.executable).resolve().parent)
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            dirs.append(Path(meipass).resolve())
    dirs.append(Path(__file__).resolve().parent)
    return dirs


def get_build_info() -> Dict[str, str]:
    """Đọc thông tin phiên bản & build_id hiện tại (ưu tiên build_meta.json)."""
    info = {
        "app_name": APP_NAME,
        "version": APP_VERSION,
        "build_id": DEFAULT_BUILD_ID,
        "built_at": "",
        "notes": "",
        "github_repo": GITHUB_REPO,
    }
    for root in _candidate_dirs():
        meta_file = root / "build_meta.json"
        if meta_file.is_file():
            try:
                data = json.loads(meta_file.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    for k in ("version", "build_id", "built_at", "notes"):
                        if data.get(k):
                            info[k] = str(data[k])
                break
            except Exception:
                pass
    return info
