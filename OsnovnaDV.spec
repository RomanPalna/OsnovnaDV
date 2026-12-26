# -*- mode: python ; coding: utf-8 -*-
"""Специфікація PyInstaller для портативної збірки «ОСНОВНА ДВ» (Windows 11).

Режими:
- За замовчуванням: один портативний файл `dist\\OsnovnaDV.exe` (--onefile).
- Якщо задано `DV_ONEDIR=1`: портативна папка `dist\\OsnovnaDV\\OsnovnaDV.exe`
  (без саморозпакування у %TEMP%, менше хибних спрацювань антивірусів).
"""

import os
from PyInstaller.utils.hooks import collect_data_files

block_cipher = None
onedir_mode = os.environ.get("DV_ONEDIR", "0") == "1"

ctk_datas = [
    (src, dst)
    for src, dst in collect_data_files("customtkinter")
    if not src.endswith(".DS_Store")
]

datas = ctk_datas + [
    ("assets/osnovna_dv.ico", "assets"),
]

excludes = [
    "oletools",
    "pcodedmp",
    "msoffcrypto",
    "cryptography",
    "cffi",
    "pycparser",
    "easygui",
    "colorclass",
    "win_unicode_console",
    "pyparsing",
    "setuptools",
    "pkg_resources",
    "pip",
    "pytest",
    "numpy",
    "pandas",
    "scipy",
    "matplotlib",
    "PIL",
]

a = Analysis(
    ["main.py"],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=[
        "customtkinter",
        "darkdetect",
        "openpyxl",
        "et_xmlfile",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

if onedir_mode:
    exe = EXE(
        pyz,
        a.scripts,
        [],
        exclude_binaries=True,
        name="OsnovnaDV",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        console=False,
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
        icon="assets/osnovna_dv.ico",
        version="version_info.txt",
    )
    coll = COLLECT(
        exe,
        a.binaries,
        a.datas,
        strip=False,
        upx=False,
        upx_exclude=[],
        name="OsnovnaDV",
    )
else:
    exe = EXE(
        pyz,
        a.scripts,
        a.binaries,
        a.datas,
        [],
        name="OsnovnaDV",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=False,
        upx_exclude=[],
        runtime_tmpdir=None,
        console=False,
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
        icon="assets/osnovna_dv.ico",
        version="version_info.txt",
    )
