# -*- mode: python ; coding: utf-8 -*-
from pathlib import Path

datas = []

files = [
    "app.py",
    "file_tools.py",
    "invoice_engine.py",
    "fiche_generator.py",
    "partb_generator.py",
    "latex_generator.py",
    "columns.py",
    "requirements.txt",
    "facture_app.spec",
    "setup_windows.ps1",
    "SETUP_WINDOWS.bat",
    "build_windows.bat",
    "run_windows.bat",
    "BUILD_SETUP_EXE.bat",
    "BUILD_ELECTRON_SETUP.bat",
    "BUILD_SINGLE_EXE.bat",
    "setup_electron.ps1",
    "electron/main.js",
    "electron/preload.js",
    "electron/package.json",
    "setup_exe.py",
    "setup_exe.spec",
    "run.sh",
    "README.md",
    "Fournisseurs_Ref.csv",
    "Modele_Canevas2.xlsx",
    "Mouvements_Source.xlsx",
]
directories = ["templates", "static"]

for name in files:
    if Path(name).exists():
        datas.append((name, "."))

for name in directories:
    if Path(name).is_dir():
        datas.append((name, name))

for name in ("tools", "dist_windows", "electron/dist"):
    path = Path(name)
    if path.is_dir():
        datas.append((str(path), name))

a = Analysis(
    ["setup_exe.py"],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=[],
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
    name="Fiches_Alg_Telecom",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
