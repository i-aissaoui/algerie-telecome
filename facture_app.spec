# -*- mode: python ; coding: utf-8 -*-
from pathlib import Path

datas = [
    ("templates", "templates"),
    ("static", "static"),
    ("Fournisseurs_Ref.csv", "."),
]

for name in (
    "Modele_Canevas2.xlsx",
    "Mouvements_Source.xlsx",
):
    if Path(name).exists():
        datas.append((name, "."))

a = Analysis(
    ["app.py"],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=["num2words", "num2words.lang_FR", "pypdf"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="fiches_at",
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
)
