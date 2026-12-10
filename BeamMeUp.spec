# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec for the BeamMeUp desktop app.
# Build on Windows with:  uv run build BeamMeUp.spec --noconfirm
# Result: dist/BeamMeUp/BeamMeUp.exe

from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files

ROOT = Path(SPECPATH)
ICON = ROOT / "assets" / "BeamMeUp.ico"

datas = [
    # Bundled Beamer themes (.sty files and logos) are copied next to the .tex file.
    (str(ROOT / "src" / "converter" / "themes"), "src/converter/themes"),
    # Window icon at runtime.
    (str(ICON), "assets"),
]
# python-pptx ships XML templates it loads from its package directory.
datas += collect_data_files("pptx")

a = Analysis(
    [str(ROOT / "src" / "main.py")],
    pathex=[str(ROOT)],
    binaries=[],
    datas=datas,
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["tkinter"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="BeamMeUp",
    icon=str(ICON),
    console=False,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="BeamMeUp",
)
