# -*- mode: python ; coding: utf-8 -*-
"""Folder build: the portable zip and the installer both come from this one."""

from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

ROOT = Path(SPECPATH).resolve().parent
ASSETS = ROOT / "assets"

datas = [
    (str(ASSETS / "icon.ico"), "assets"),
    (str(ASSETS / "icon.png"), "assets"),
]
datas += collect_data_files("customtkinter")
hiddenimports = [
    "win32com.client",
    "win32com.client.dynamic",
    "pythoncom",
    "pywintypes",
    "win32process",
    "win32timezone",
] + collect_submodules("customtkinter")

a = Analysis(
    [str(ROOT / "excel_to_pdf" / "__main__.py")],
    pathex=[str(ROOT)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    runtime_hooks=[],
    excludes=["pytest", "PIL", "openpyxl", "pypdf", "numpy", "setuptools"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="ExcelToPDF",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    icon=str(ASSETS / "icon.ico"),
    version=str(ROOT / "build" / "version_info.txt"),
)
coll = COLLECT(exe, a.binaries, a.datas, strip=False, upx=False, name="ExcelToPDF")
