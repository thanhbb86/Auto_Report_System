# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller Spec — BHPP Report Auto v2.0
Tuân thủ chuẩn chống nhận nhầm Virus (Global Rule #6 & windows-desktop-packaging):
  - Bắt buộc --onedir (exclude_binaries=True)
  - Bắt buộc --noupx (upx=False)
  - Đầy đủ PE Version Info (VSVersionInfo) & Icon (.ico)
  - Loại bỏ hoàn toàn C-extension dư thừa (pandas, numpy, scipy, matplotlib, tkinter)
  - Không đóng gói kèm credentials.json hay config.json chứa mật khẩu sản xuất
"""

import os
import re
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

block_cipher = None
spec_dir = os.path.dirname(os.path.abspath(SPEC))
base_dir = os.path.dirname(spec_dir)

# 1. Đọc APP_VERSION từ version.py
ver_str = "2.0.0"
version_py = os.path.join(base_dir, "version.py")
if os.path.exists(version_py):
    with open(version_py, "r", encoding="utf-8") as vf:
        m = re.search(r'APP_VERSION\s*=\s*"([^"]+)"', vf.read())
        if m:
            ver_str = m.group(1)

v_nums = [int(x) for x in re.findall(r"\d+", ver_str)]
while len(v_nums) < 4:
    v_nums.append(0)
v_tuple = tuple(v_nums[:4])
v_dot = ".".join(str(x) for x in v_tuple)

# 2. Sinh tệp PE Version Info
ver_info_path = os.path.join(base_dir, "build", "version_app.txt")
os.makedirs(os.path.dirname(ver_info_path), exist_ok=True)
with open(ver_info_path, "w", encoding="utf-8") as f:
    f.write(
        f"""VSVersionInfo(
  ffi=FixedFileInfo(
    filevers={v_tuple},
    prodvers={v_tuple},
    mask=0x3f,
    flags=0x0,
    OS=0x40004,
    fileType=0x1,
    subtype=0x0,
    date=(0, 0)
  ),
  kids=[
    StringFileInfo([
      StringTable(
        '040904B0',
        [
          StringStruct('CompanyName', 'VNPD - Nha May Thuy Dien Bac Binh'),
          StringStruct('FileDescription', 'BHPP Report Auto - He thong tu dong hoa bao cao van hanh'),
          StringStruct('FileVersion', '{v_dot}'),
          StringStruct('InternalName', 'BHPPReportAuto'),
          StringStruct('LegalCopyright', 'Copyright (c) 2026 VNPD - Nha May Thuy Dien Bac Binh'),
          StringStruct('OriginalFilename', 'BHPPReportAuto.exe'),
          StringStruct('ProductName', 'BHPP Report Auto'),
          StringStruct('ProductVersion', '{v_dot}')
        ]
      )
    ]),
    VarFileInfo([VarStruct('Translation', [1033, 1200])])
  ]
)
"""
    )

# @FIXED [29-12-2026]: Không đưa 'unittest' vào EXCLUDES vì googleapiclient -> httplib2 -> pyparsing.testing yêu cầu unittest lúc runtime trong .exe - TUYỆT ĐỐI KHÔNG XÓA LOGIC NÀY
# 3. Loại bỏ thư viện C-extension nặng không cần thiết để giảm bề mặt quét AV
EXCLUDES = [
    "pandas",
    "numpy",
    "scipy",
    "matplotlib",
    "tkinter",
    "_tkinter",
    "pytest",
    "IPython",
    "jupyter",
    "PyQt5",
    "PyQt6",
    "PySide2",
    "PySide6",
]

datas = [
    (os.path.join(base_dir, "ui"), "ui"),
    (os.path.join(base_dir, "app_icon.ico"), "."),
    (os.path.join(base_dir, "app_logo.png"), "."),
    (os.path.join(base_dir, "config.template.json"), "."),
]
# Thu thập driver nội bộ của Playwright & tài nguyên pywebview (WebView2Loader)
datas += collect_data_files("playwright")
datas += collect_data_files("webview")

hiddenimports = [
    "pystray._win32",
    "win32clipboard",
    "win32con",
    "win32gui",
    "win32api",
    "googleapiclient.discovery",
    "googleapiclient.http",
    "google.oauth2.service_account",
    "google.auth.transport.requests",
    "openpyxl",
    "schedule",
    "requests",
    "playwright.sync_api",
    "unittest",
    "version",
    "updater",
] + collect_submodules("webview.platforms")

a = Analysis(
    [os.path.join(base_dir, "app_desktop.py")],
    pathex=[base_dir],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDES,
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,  # Bắt buộc --onedir (KHÔNG --onefile)
    name="BHPPReportAuto",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,              # Bắt buộc --noupx
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=os.path.join(base_dir, "app_icon.ico"),
    version=ver_info_path,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,              # Bắt buộc --noupx
    name="BHPPReportAuto",
)
