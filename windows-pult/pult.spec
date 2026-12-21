# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller: папка Pult с Pult.exe, без системного Python."""

from pathlib import Path

from PyInstaller.utils.hooks import collect_all

ROOT = Path(SPECPATH).resolve()

datas = [
    (str(ROOT / "version.txt"), "."),
    (str(ROOT / "parsers" / "articles.xlsx"), "parsers"),
    (str(ROOT / "parsers" / "Книга3.xlsx"), "parsers"),
]
binaries = []
hiddenimports = [
    "pult_runtime",
    "pult_gui",
    "pult_app",
    "pult_queue",
    "pult_alert",
    "parsers",
    "parsers._common",
    "parsers.gng",
    "parsers.partsagro",
    "parsers.partsmanager",
    "parsers.agriparts",
    "parsers.grenar",
    "openpyxl",
    "bs4",
    "lxml",
    "lxml.etree",
    "lxml._elementpath",
    "playwright",
    "playwright.async_api",
    "playwright.sync_api",
    "playwright._impl._driver",
]

for package in ("playwright", "lxml"):
    pkg_datas, pkg_binaries, pkg_hidden = collect_all(package)
    datas += pkg_datas
    binaries += pkg_binaries
    hiddenimports += pkg_hidden

icon = ROOT / "pult.ico"
exe_icon = str(icon) if icon.is_file() else None

a = Analysis(
    [str(ROOT / "pult_app.py")],
    pathex=[str(ROOT)],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="Pult",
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
    icon=exe_icon,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="Pult",
)
