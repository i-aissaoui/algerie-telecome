import shutil
import subprocess
import tempfile
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SFX_URL = "https://www.7-zip.org/a/7z920_extra.7z"
FILES = [
    "app.py",
    "columns.py",
    "fiche_generator.py",
    "file_tools.py",
    "invoice_engine.py",
    "latex_generator.py",
    "partb_generator.py",
    "requirements.txt",
    "facture_app.spec",
    "setup_windows.ps1",
    "setup_electron.ps1",
    "setup_exe.py",
    "setup_exe.spec",
    "README.md",
    "Fournisseurs_Ref.csv",
    "electron/main.js",
    "electron/preload.js",
    "electron/package.json",
]
DIRS = ["templates", "static"]

INSTALL_BAT = """@echo off
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup_windows.ps1"
if errorlevel 1 goto fail
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup_electron.ps1"
if errorlevel 1 goto fail
if exist "%~dp0electron\\dist\\win-unpacked\\Fiches Alg Telecom.exe" (
  start "" "%~dp0electron\\dist\\win-unpacked\\Fiches Alg Telecom.exe"
  exit /b 0
)
if exist "%~dp0SETUP_ELECTRON.exe" start "" /wait "%~dp0SETUP_ELECTRON.exe" /S
if exist "%LOCALAPPDATA%\\Programs\\Fiches Alg Telecom\\Fiches Alg Telecom.exe" (
  start "" "%LOCALAPPDATA%\\Programs\\Fiches Alg Telecom\\Fiches Alg Telecom.exe"
  exit /b 0
)
if exist "%~dp0dist_windows\\fiches_at.exe" (
  start "" "%~dp0dist_windows\\fiches_at.exe"
  exit /b 0
)
echo Application launch failed.
pause
exit /b 1
:fail
echo Setup failed. Read the messages above.
pause
exit /b 1
"""

SFX_CONFIG = """;!@Install@!UTF-8!
Title="Fiches Alg Telecom"
BeginPrompt="Installer et lancer Fiches Alg Telecom ?"
ExecuteFile="INSTALL.BAT"
ExecuteParameters=""
;!@InstallEnd@!
"""


def sfx_module(workdir):
    cached = Path("/tmp/opencode/7z920extra/7zSD.sfx")
    if cached.exists():
        return cached
    archive = workdir / "7z920_extra.7z"
    if not archive.exists():
        urllib.request.urlretrieve(SFX_URL, archive)
    subprocess.run(["7z", "x", "-y", f"-o{workdir / 'sfx'}", str(archive)], check=True)
    module = workdir / "sfx" / "7zSD.sfx"
    if not module.exists():
        raise RuntimeError("7zSD.sfx was not found in the 7-Zip Extra package.")
    return module


def stage_payload(stage):
    stage.mkdir(parents=True, exist_ok=True)
    for name in FILES:
        source = ROOT / name
        if not source.exists():
            raise RuntimeError(f"Missing required file: {name}")
        target = stage / name
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, target)
    for name in DIRS:
        source = ROOT / name
        if not source.is_dir():
            raise RuntimeError(f"Missing required folder: {name}")
        shutil.copytree(
            source,
            stage / name,
            dirs_exist_ok=True,
            ignore=shutil.ignore_patterns("node_modules", "__pycache__", "*.pyc"),
        )
    (stage / "INSTALL.BAT").write_text(INSTALL_BAT, encoding="utf-8")


def build():
    workdir = Path(tempfile.mkdtemp(prefix="fiches_sfx_"))
    stage = workdir / "payload"
    stage_payload(stage)
    config = workdir / "config.txt"
    config.write_text(SFX_CONFIG, encoding="utf-8")
    archive = workdir / "payload.7z"
    subprocess.run(
        ["7z", "a", "-t7z", "-mx=9", "-m0=lzma", str(archive), "."],
        cwd=stage,
        check=True,
        stdout=subprocess.DEVNULL,
    )
    output = ROOT / "Fiches_Alg_Telecom.exe"
    module = sfx_module(workdir)
    with output.open("wb") as target:
        for part in (module, config, archive):
            target.write(Path(part).read_bytes())
    print(f"Built: {output}")
    print(f"Size: {output.stat().st_size / (1024 * 1024):.2f} MB")


if __name__ == "__main__":
    build()
