import ctypes
import os
import shutil
import subprocess
import sys
import traceback
from pathlib import Path

APP_FOLDER = "Fiches Alg Telecom"
SKIP_NAMES = {
    ".git",
    ".venv",
    "__pycache__",
    "build",
    "build_windows_tmp",
    "build_setup_tmp",
    "dist_setup",
    "dist_single",
    "generated",
    "historique",
    "node_modules",
}


def resource_root():
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))


def choose_install_directory():
    base = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
    target = base / APP_FOLDER
    try:
        target.mkdir(parents=True, exist_ok=True)
        return target
    except OSError:
        fallback = Path(os.environ.get("LOCALAPPDATA", Path.home())) / APP_FOLDER
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback


def copy_embedded_files(source, target):
    if source.resolve() == target.resolve():
        return
    target.mkdir(parents=True, exist_ok=True)
    skip = set(SKIP_NAMES) | {target.name}
    for item in source.iterdir():
        if item.name in skip or item.name.endswith(".pyc"):
            continue
        destination = target / item.name
        if item.is_dir():
            shutil.copytree(
                item,
                destination,
                dirs_exist_ok=True,
                ignore=shutil.ignore_patterns("node_modules", "__pycache__", "*.pyc"),
            )
        else:
            shutil.copy2(item, destination)


def run_powershell(script, cwd, log):
    if not script.exists():
        raise RuntimeError(f"Missing setup script: {script.name}")
    command = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script)]
    result = subprocess.run(command, cwd=cwd, stdout=log, stderr=subprocess.STDOUT)
    if result.returncode:
        raise RuntimeError(f"{script.name} failed with code {result.returncode}. See install.log.")


def electron_executable(target):
    candidates = [
        target / "electron" / "dist" / "win-unpacked" / "Fiches Alg Telecom.exe",
        target / "electron" / "dist" / "Fiches Alg Telecom.exe",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Fiches Alg Telecom" / "Fiches Alg Telecom.exe",
    ]
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None


def launch_app(target, log):
    executable = electron_executable(target)
    if executable is None:
        executable = target / "dist_windows" / "fiches_at.exe"
    if not executable.exists():
        raise RuntimeError("Application executable was not found after setup.")
    flags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    subprocess.Popen(
        [str(executable)],
        cwd=str(executable.parent),
        stdout=log,
        stderr=subprocess.STDOUT,
        creationflags=flags,
    )


def prepare_install(target, log):
    copy_embedded_files(resource_root(), target)
    backend = target / "dist_windows" / "fiches_at.exe"
    latex_marker = target / "tools" / "lualatex_path.txt"
    if not backend.exists() or not latex_marker.exists():
        run_powershell(target / "setup_windows.ps1", target, log)
    if electron_executable(target) is None:
        run_powershell(target / "setup_electron.ps1", target, log)
        installer = target / "SETUP_ELECTRON.exe"
        if installer.exists() and electron_executable(target) is None:
            result = subprocess.run([str(installer), "/S"], cwd=str(target), stdout=log, stderr=subprocess.STDOUT)
            if result.returncode:
                raise RuntimeError("Electron installer failed. See install.log.")
    if electron_executable(target) is None and not (target / "dist_windows" / "fiches_at.exe").exists():
        raise RuntimeError("Application was not installed. See install.log.")
    (target / ".installed").touch()


def show_error(message):
    try:
        ctypes.windll.user32.MessageBoxW(0, message, APP_FOLDER, 0x10)
    except Exception:
        print(message)


def main():
    target = choose_install_directory()
    with (target / "install.log").open("a", encoding="utf-8") as log:
        try:
            if not (target / ".installed").exists():
                prepare_install(target, log)
            launch_app(target, log)
        except Exception as error:
            log.write(traceback.format_exc() + "\n")
            log.flush()
            show_error(f"Unable to start {APP_FOLDER}: {error}\nSee install.log in {target}")


if __name__ == "__main__":
    main()
