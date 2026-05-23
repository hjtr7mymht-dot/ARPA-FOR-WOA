# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for ARPA Route Finder v4.0"""

import sys
from pathlib import Path

block_cipher = None

# 数据文件
datas = [
    ("arpa_database.db", "."),
    ("ARPA_Full_Database_CN.xlsx", "."),
]

# 隐藏导入
hiddenimports = [
    "pandas",
    "sqlite3",
    "tkinter",
    "openpyxl",
    "pathlib",
]

a = Analysis(
    ["arpa_route_finder.py"],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name="ARPA_Route_Finder",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)
