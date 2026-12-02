import hashlib
import io
import json
import os
import re
import time
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
import shutil
import sys
import tempfile
import threading
import traceback
import uuid
import zipfile
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

from flask import Flask, abort, jsonify, redirect, render_template, request, send_file, send_from_directory, url_for
from werkzeug.exceptions import HTTPException
from pypdf import PdfReader, PdfWriter

import file_tools
import invoice_engine as engine
import fiche_generator as fg
import latex_generator as latex

ANOMALY_REPORT_ID = "rapport_anomalies"
ANOMALY_REPORT_PDF = "Rapport_Anomalies.pdf"
ANOMALY_REPORT_META = "rapport_anomalies_meta.json"

FROZEN = getattr(sys, "frozen", False)
APP_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
_executable_dir = Path(sys.executable).resolve().parent if FROZEN else APP_DIR
DATA_DIR = Path(os.environ.get("FICHES_DATA_DIR") or _executable_dir)
OUTPUT_DIR = DATA_DIR / "generated"
HISTORY_DIR = DATA_DIR / "historique"
LAST_JOB_FILE = DATA_DIR / "derniere_generation.txt"
JOBS_FILE = DATA_DIR / "jobs.json"
PDF_ERROR_LOG = DATA_DIR / "pdf_errors.log"
ERROR_LOG = DATA_DIR / "app_errors.log"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
HISTORY_DIR.mkdir(parents=True, exist_ok=True)


def find_default(name):
    candidates = [DATA_DIR / name, DATA_DIR.parent / name, APP_DIR.parent / name, APP_DIR / name]
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return candidates[-1]


DEFAULT_SOURCE = find_default("Mouvements_Source.xlsx")
DEFAULT_TEMPLATE = find_default("Modele_Canevas2.xlsx")

app = Flask(__name__, template_folder=APP_DIR / "templates", static_folder=APP_DIR / "static")
app.config["MAX_CONTENT_LENGTH"] = 256 * 1024 * 1024
# Werkzeug 3.1 limits form parts to 1000 by default; a full print queue has
# more than 1200 fiches, so allow the whole selection to be submitted at once.
app.config["MAX_FORM_PARTS"] = 20000
app.config["MAX_FORM_MEMORY_SIZE"] = 32 * 1024 * 1024


@app.errorhandler(Exception)
def handle_application_error(error):
    if isinstance(error, HTTPException):
        return error
    detail = f"{datetime.now().isoformat(timespec='seconds')} — {request.method} {request.path}\n{traceback.format_exc()}\n"
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        with ERROR_LOG.open("a", encoding="utf-8") as handle:
            handle.write(detail)
    except Exception:
        pass
    app.logger.exception("Unhandled application error")
    return render_template("error.html", error=str(error)), 500


@app.errorhandler(413)
def handle_request_too_large(error):
    if request_task_id() or request.is_json:
        return jsonify({"error": "La sélection envoyée est trop volumineuse pour le serveur."}), 413
    return error


JOBS = {}
JOBS_LOCK = threading.RLock()
TERMINAL_JOB_STATUSES = ("done", "error", "cancelled")
FINISHED_JOBS = {}
FINISHED_JOBS_LOCK = threading.Lock()
MAX_FINISHED_JOBS = 20
LAST_JOB_SAVE = 0.0
JOB_CONTROLS = {}
JOB_CONTROLS_LOCK = threading.Lock()

# Use the available cores for PDF/Excel generation. LATEX_LOCK caps concurrent
# LuaLaTeX processes at the same value and lets editor previews/saves overtake
# queued batch work, so parallelism never blocks the interactive UI.
try:
    PDF_WORKERS = max(1, min(10, int(os.environ.get("FICHES_PDF_WORKERS") or max(1, os.cpu_count() or 4))))
except ValueError:
    PDF_WORKERS = max(1, os.cpu_count() or 4)
latex.LATEX_LOCK.set_capacity(PDF_WORKERS)

TASKS = {}
TASKS_LOCK = threading.Lock()
PREVIEW_CACHE = {}
PREVIEW_CACHE_LOCK = threading.Lock()


def uploaded_path(file_storage):
    if not file_storage or not file_storage.filename:
        return str(DEFAULT_SOURCE)
    suffix = Path(file_storage.filename).suffix or ".xlsx"
    handle = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    file_storage.save(handle.name)
    handle.close()
    return handle.name


def infer_period(movements):
    return engine.infer_period(movements)


def update_job(job_id, **updates):
    """Update a live job. Terminal jobs leave the tracker immediately."""
    global LAST_JOB_SAVE
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if job is None:
            return
        previous_status = job.get("status")
        job.update(updates)
        status = job.get("status")
        terminal = status in TERMINAL_JOB_STATUSES
        if terminal:
            finished = dict(job)
            JOBS.pop(job_id, None)
        else:
            finished = None
        now = time.monotonic()
        status_changed = status != previous_status
        should_save = terminal or status_changed or (now - LAST_JOB_SAVE) >= 1.0
        if should_save:
            save_jobs()
            LAST_JOB_SAVE = now

    if terminal:
        with FINISHED_JOBS_LOCK:
            FINISHED_JOBS[job_id] = finished
            while len(FINISHED_JOBS) > MAX_FINISHED_JOBS:
                oldest = next(iter(FINISHED_JOBS))
                FINISHED_JOBS.pop(oldest, None)
        with JOB_CONTROLS_LOCK:
            control = JOB_CONTROLS.get(job_id)
        if control is not None:
            if status == "cancelled":
                control["cancel"].set()
            else:
                control["cancel"].clear()
            control["pause"].clear()


def task_start(title="Traitement…"):
    task_id = uuid.uuid4().hex
    with TASKS_LOCK:
        finished = [key for key, value in TASKS.items() if value.get("status") != "running"]
        for key in finished[: max(0, len(TASKS) - 60)]:
            TASKS.pop(key, None)
        TASKS[task_id] = {
            "id": task_id,
            "title": title,
            "status": "running",
            "progress": 0,
            "message": title,
            "detail": "",
            "updated_at": datetime.now().isoformat(timespec="seconds"),
        }
    return task_id


def task_update(task_id, progress=None, message=None, detail=None, status=None):
    if not task_id:
        return
    with TASKS_LOCK:
        task = TASKS.get(task_id)
        if task is None:
            return
        if progress is not None:
            task["progress"] = max(0, min(100, round(float(progress))))
        if message is not None:
            task["message"] = str(message)
        if detail is not None:
            task["detail"] = str(detail)
        if status is not None:
            task["status"] = status
        task["updated_at"] = datetime.now().isoformat(timespec="seconds")


def task_done(task_id, message="Terminé", detail=""):
    task_update(task_id, progress=100, message=message, detail=detail, status="done")


def task_error(task_id, message):
    task_update(task_id, message="Erreur", detail=str(message), status="error")


def request_task_id():
    header = request.headers.get("X-Task-Id") or request.headers.get("X-Progress-Id")
    if header:
        return header
    payload = request.get_json(silent=True) or {}
    return request.form.get("task_id") or payload.get("task_id")


@app.route("/task/start", methods=["POST"])
def task_start_route():
    payload = request.get_json(silent=True) or {}
    return jsonify({"id": task_start(payload.get("title") or "Traitement…")})


@app.route("/task/<task_id>")
def task_status_route(task_id):
    with TASKS_LOCK:
        task = dict(TASKS.get(task_id) or {})
    if not task:
        return jsonify({"status": "error", "error": "Suivi introuvable."}), 404
    return jsonify(task)


def job_active(job_id):
    with JOBS_LOCK:
        return job_id in JOBS


def get_job(job_id):
    with JOBS_LOCK:
        return JOBS.get(job_id)


def job_control(job_id):
    with JOB_CONTROLS_LOCK:
        control = JOB_CONTROLS.get(job_id)
        if control is None:
            control = {
                "pause": threading.Event(),
                "cancel": threading.Event(),
                "worker": False,
            }
            JOB_CONTROLS[job_id] = control
        return control


def start_worker(job_id, target, args=()):
    control = job_control(job_id)
    if control["worker"]:
        return False
    control["pause"].clear()
    control["cancel"].clear()
    control["worker"] = True

    def runner():
        try:
            target(*args)
        finally:
            control["worker"] = False

    threading.Thread(target=runner, daemon=True).start()
    return True


def job_paused(job_id):
    return job_control(job_id)["pause"].is_set()


def job_cancelled(job_id):
    return job_control(job_id)["cancel"].is_set()


def job_snapshot(job):
    """Serializable view of a job; events and file lists stay in memory."""
    return {
        key: value
        for key, value in job.items()
        if key not in ("files", "movements")
    }


def save_jobs():
    """Persist job state so pause/resume survives a browser close or restart."""
    with JOBS_LOCK:
        payload = [job_snapshot(job) for job in JOBS.values()]
    tmp = JOBS_FILE.with_suffix(".json.tmp")
    try:
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(JOBS_FILE)
    except OSError:
        pass


def delete_job(job_id, persist=True):
    """Remove a job from the tracker and cancel its worker if still running."""
    with JOB_CONTROLS_LOCK:
        control = JOB_CONTROLS.get(job_id)
    if control is not None:
        control["cancel"].set()
        control["pause"].clear()
    with JOBS_LOCK:
        removed = JOBS.pop(job_id, None)
    if persist and removed is not None:
        save_jobs()
    return removed is not None


def prune_terminal_jobs(keep=12):
    """Keep only the newest finished jobs so the tracker never piles up."""
    with JOBS_LOCK:
        terminal = [
            (job_id, job)
            for job_id, job in JOBS.items()
            if job.get("status") in ("done", "error", "cancelled")
        ]
    if len(terminal) <= keep:
        return 0
    terminal.sort(
        key=lambda item: (item[1].get("updated_at") or "", item[1].get("created_at") or ""),
        reverse=True,
    )
    removed = 0
    for job_id, _job in terminal[keep:]:
        if delete_job(job_id, persist=False):
            removed += 1
    if removed:
        save_jobs()
    return removed


def set_job_paused(job_id, paused):
    control = job_control(job_id)
    if paused:
        control["pause"].set()
    else:
        control["pause"].clear()
    job = get_job(job_id)
    if job is not None:
        update_job(
            job_id,
            status="paused" if paused else "running",
            phase=("En pause — " + str(job.get("phase") or "").removeprefix("En pause — ")) if paused else str(job.get("phase") or "").removeprefix("En pause — "),
        )
    return True


def restore_jobs():
    """Rebuild jobs after a restart. Running jobs become safely paused."""
    jobs = []
    if JOBS_FILE.is_file():
        try:
            jobs = json.loads(JOBS_FILE.read_text(encoding="utf-8") or "[]")
        except (OSError, ValueError):
            jobs = []
    with JOBS_LOCK:
        JOBS.clear()
        for raw in jobs:
            if not isinstance(raw, dict) or not raw.get("id"):
                continue
            job = dict(raw)
            if job.get("status") in TERMINAL_JOB_STATUSES:
                continue
            if job.get("status") in ("queued", "running"):
                job["status"] = "paused"
                job["phase"] = "Session redémarrée — en pause. Cliquez sur Reprendre."
            job.setdefault("type", "generate_all")
            job.setdefault("current", 0)
            job.setdefault("total", 0)
            job.setdefault("percent", 0)
            job.setdefault("entity", "")
            job.setdefault("error", "")
            JOBS[job["id"]] = job

    # Jobs are persisted in jobs.json. If the user deleted them, stay deleted;
    # do not resurrect old work from the catalog on every restart.
    save_jobs()
    prune_terminal_jobs()


def finished_job(job_id):
    with FINISHED_JOBS_LOCK:
        job = FINISHED_JOBS.get(job_id)
    if job is not None and job.get("status") == "done":
        return job
    job = get_job(job_id)
    if job is not None and job.get("status") == "done":
        return job
    if job_id and job_id == read_last_job_id() and (OUTPUT_DIR / "catalog.json").is_file():
        return {
            "status": "done",
            "phase": "complete",
            "percent": 100,
            "files": file_tools.library_files(OUTPUT_DIR),
            "movements": file_tools.read_movements(OUTPUT_DIR),
            "source_name": DEFAULT_SOURCE.name,
            "root": str(OUTPUT_DIR),
        }
    manifest = file_tools.read_manifest(HISTORY_DIR, job_id)
    if not manifest:
        return None
    directory = file_tools.generation_dir(HISTORY_DIR, job_id)
    return {
        "status": "done",
        "phase": "complete",
        "percent": 100,
        "files": file_tools.library_files(directory),
        "movements": file_tools.archive_movements(HISTORY_DIR, job_id),
        "source_name": manifest.get("source_name") or DEFAULT_SOURCE.name,
        "root": str(directory),
    }


def read_last_job_id():
    if not LAST_JOB_FILE.exists():
        return ""
    return LAST_JOB_FILE.read_text(encoding="utf-8").strip()


def write_last_job_id(job_id):
    LAST_JOB_FILE.write_text(job_id, encoding="utf-8")


def current_generation_id():
    """Resolve the generation to use for sidebar links, independent of templates."""
    generation_id = read_last_job_id()
    if generation_id and file_tools.generation_valid(generation_id):
        if job_active(generation_id) or (OUTPUT_DIR / "catalog.json").is_file():
            return generation_id
        if file_tools.read_manifest(HISTORY_DIR, generation_id):
            return generation_id
    archives = file_tools.list_archives(HISTORY_DIR)
    return archives[0].get("id", "") if archives else ""


def sync_current_archive():
    generation_id = read_last_job_id()
    if not generation_id:
        return None
    manifest = file_tools.read_manifest(HISTORY_DIR, generation_id) or {}
    return file_tools.archive_generation(
        OUTPUT_DIR,
        HISTORY_DIR,
        generation_id,
        source_name=manifest.get("source_name") or Path(DEFAULT_SOURCE).name,
        force=True,
    )


def clear_output_dir():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    for entry in list(OUTPUT_DIR.iterdir()):
        if entry.is_dir():
            shutil.rmtree(entry, ignore_errors=True)
        else:
            entry.unlink(missing_ok=True)
    for name in ("PartB_Excel", "PartB_PDF"):
        (OUTPUT_DIR / name).mkdir(parents=True, exist_ok=True)
    file_tools.clear_all_caches()


def remove_path(path):
    path = Path(path)
    if path.is_dir():
        shutil.rmtree(path, ignore_errors=True)
    else:
        path.unlink(missing_ok=True)


def clear_all_workspace_data():
    """Remove only files owned by the application, never the source code."""
    for entry in (OUTPUT_DIR, HISTORY_DIR):
        remove_path(entry)
        entry.mkdir(parents=True, exist_ok=True)
    for entry in (LAST_JOB_FILE, JOBS_FILE, PDF_ERROR_LOG, ERROR_LOG, DATA_DIR / engine.CONTROL_RULES_FILE):
        remove_path(entry)
    file_tools.clear_all_caches()
    with JOBS_LOCK:
        JOBS.clear()
    with JOB_CONTROLS_LOCK:
        JOB_CONTROLS.clear()


def prune_empty_workspace():
    archives = file_tools.list_archives(HISTORY_DIR)
    if archives or file_tools.library_files(OUTPUT_DIR):
        return
    clear_all_workspace_data()


def delete_generation(generation_id):
    current_id = read_last_job_id()
    directory = file_tools.generation_dir(HISTORY_DIR, generation_id)
    if directory is not None:
        remove_path(directory)
    with JOBS_LOCK:
        for key in [key for key, job in JOBS.items() if job.get("return_job") == generation_id or key == generation_id]:
            JOBS.pop(key, None)
    with JOB_CONTROLS_LOCK:
        for key in [key for key in JOB_CONTROLS if key == generation_id or key in JOBS]:
            JOB_CONTROLS.pop(key, None)
    save_jobs()
    if generation_id == current_id:
        clear_output_dir()
        LAST_JOB_FILE.unlink(missing_ok=True)
    file_tools.clear_all_caches()
    prune_empty_workspace()


def refresh_job_files(root=OUTPUT_DIR):
    generation_id = read_last_job_id()
    if not generation_id:
        return
    with JOBS_LOCK:
        job = JOBS.get(generation_id)
        if job is not None:
            job["files"] = file_tools.library_files(root)


def materialize_current(fiche_id, want_excel=True, want_pdf=True, force=False, sync=True, task_id=None):
    def progress(percent, message, detail=""):
        task_update(task_id, 10 + percent * 0.7, message, detail)

    with latex.interactive():
        entry = file_tools.materialize_fiche(OUTPUT_DIR, fiche_id, want_excel, want_pdf, force, progress=progress)
    if sync:
        task_update(task_id, 88, "Synchronisation de l’historique", "")
        sync_current_archive()
        refresh_job_files(OUTPUT_DIR)
    task_update(task_id, 98, "Fiche prête", entry.get("xlsx", ""))
    return entry


def materialize_archive(generation_id, fiche_id, want_excel=True, want_pdf=True, force=False, task_id=None):
    directory = file_tools.generation_dir(HISTORY_DIR, generation_id)
    if directory is None or not directory.is_dir():
        abort(404)
    task_update(task_id, 10, "Préparation de la fiche archivée", str(fiche_id))
    with latex.interactive():
        entry = file_tools.materialize_fiche(
            directory,
            fiche_id,
            want_excel,
            want_pdf,
            force,
            progress=lambda percent, message, detail="": task_update(task_id, 10 + percent * 0.8, message, detail),
        )
    task_update(task_id, 95, "Actualisation de l’historique", "")
    file_tools.refresh_archive_manifest(HISTORY_DIR, generation_id)
    task_update(task_id, 100, "Fiche prête", entry.get("xlsx", ""))
    return entry, directory


def ensure_files_for_paths(root, filenames, want_excel=True, want_pdf=True):
    refreshed = []
    for filename in filenames:
        path = file_tools.safe_path(root, filename)
        if path is not None and path.is_file():
            continue
        entry = file_tools.fiche_entry(root, filename)
        if entry is None:
            continue
        if root.resolve() == OUTPUT_DIR.resolve():
            refreshed.append(materialize_current(entry["id"], want_excel, want_pdf))
        else:
            refreshed.append(file_tools.materialize_fiche(root, entry["id"], want_excel, want_pdf))
    return refreshed


def cancel_pending_jobs():
    """Only one background job runs at a time; remove superseded work entirely."""
    with JOBS_LOCK:
        job_ids = [
            key
            for key, old in JOBS.items()
            if old.get("status") in ("queued", "running", "paused")
        ]
    for job_id in job_ids:
        delete_job(job_id, persist=False)
    if job_ids:
        save_jobs()
    prune_terminal_jobs()


def start_job(source, incremental=True, want_excel=False):
    job_id = uuid.uuid4().hex
    previous_id = read_last_job_id()
    cancel_pending_jobs()
    with JOBS_LOCK:
        JOBS[job_id] = {
            "id": job_id,
            "status": "queued",
            "phase": "Préparation de la génération…",
            "entity": "",
            "current": 0,
            "total": 0,
            "percent": 0,
            "error": "",
            "files": [],
            "movements": [],
            "type": "generate_all",
            "incremental": bool(incremental),
            "want_excel": bool(want_excel),
            "source_name": Path(source).name,
            "source_path": str(source),
        }
    save_jobs()
    start_worker(job_id, run_partb_job, (job_id, source, previous_id, bool(incremental), bool(want_excel)))
    return job_id


def wants_incremental():
    """Incremental update is the default; unchecking the dashboard box disables it."""
    if request.form.get("incremental_form"):
        value = request.form.get("incremental", "0")
    else:
        value = request.form.get("incremental", "1")
    return str(value).strip().lower() not in ("0", "false", "off", "no", "")


def wants_excel():
    """Excel output is optional; the dashboard generates PDFs by default."""
    if request.form.get("excel_form"):
        value = request.form.get("generate_excel", "0")
    else:
        value = request.form.get("generate_excel", "0")
    return str(value).strip().lower() not in ("0", "false", "off", "no", "")


def any_job_running(exclude=None):
    with JOBS_LOCK:
        return any(
            job.get("status") == "running" and job.get("id") != exclude
            for job in JOBS.values()
        )


def safe_file(filename):
    path = file_tools.safe_path(OUTPUT_DIR, filename)
    if path is None or not path.is_file():
        abort(404)
    return path


EXPORT_CATEGORIES = ("ODN", "RACCORDEMENT_ABONNE", "CMP", engine.SECTION_CATEGORY)
EXPORT_FOLDERS = ("ODN", "RACCORDEMENT_ABONNE", "CMP", engine.SECTION_CATEGORY)


def export_component(value, fallback):
    text = re.sub(r"[^A-Za-z0-9_-]+", "_", str(value or "").strip()).strip("_")
    return text or fallback


def export_category(item):
    category = str(item.get("category") or "").strip().upper()
    return engine.normalize_category(category)


def export_folder(item):
    """Storage folder used by the export tree.

    SECTION_INTERNE is a filename pattern, not a category, but generated files
    are stored in a dedicated top-level folder and exported the same way.
    """
    folder = str(item.get("storage_folder") or "").strip().upper()
    if folder in EXPORT_FOLDERS:
        return folder
    name = str(item.get("xlsx") or item.get("xlsx_path") or "")
    return file_tools.storage_folder(name, item.get("category"))


def grouped_export_items(files):
    grouped = defaultdict(lambda: defaultdict(list))
    for item in files:
        folder = export_folder(item)
        month = export_component(item.get("month"), "SANS_MOIS")
        grouped[folder][month].append(item)
    return grouped


def copy_grouped_export(folder, files, base_dir=None, progress=None):
    folder = Path(folder)
    base_dir = Path(base_dir) if base_dir is not None else OUTPUT_DIR
    for folder_name in EXPORT_FOLDERS:
        (folder / folder_name).mkdir(parents=True, exist_ok=True)
    grouped = grouped_export_items(files)
    copied = []
    total = sum(len(items) for months in grouped.values() for items in months.values()) * 2
    done = 0
    for folder_name in EXPORT_FOLDERS:
        for month in sorted(grouped[folder_name]):
            target_dir = folder / folder_name / month
            target_dir.mkdir(parents=True, exist_ok=True)
            for item in grouped[folder_name][month]:
                for key in ("pdf_path", "xlsx_path"):
                    filename = item.get(key)
                    if not filename:
                        continue
                    source = file_tools.safe_path(base_dir, filename)
                    if source is None or not source.is_file():
                        continue
                    target = target_dir / source.name
                    shutil.copy2(source, target)
                    copied.append(f"{folder_name}/{month}/{source.name}")
                    done += 1
                    if progress:
                        progress(done, total, source.name)
    return copied


def export_prefix(item, grouping):
    folder = export_folder(item)
    month = export_component(item.get("month"), "SANS_MOIS")
    if grouping == "month":
        return month
    if grouping == "category":
        return folder
    return f"{folder}/{month}"


def iter_export_sources(files, grouping, include_excel, base_dir=None):
    base_dir = Path(base_dir) if base_dir is not None else OUTPUT_DIR
    for item in files:
        keys = ["pdf_path"]
        if include_excel:
            keys.insert(0, "xlsx_path")
        prefix = export_prefix(item, grouping)
        for key in keys:
            filename = item.get(key)
            if not filename:
                continue
            source = file_tools.safe_path(base_dir, filename)
            if source is None or not source.is_file():
                continue
            yield prefix, source


def copy_export_files(folder, files, grouping, include_excel, base_dir=None, progress=None):
    folder = Path(folder)
    copied = []
    sources = list(iter_export_sources(files, grouping, include_excel, base_dir))
    for index, (prefix, source) in enumerate(sources, 1):
        target_dir = folder / prefix
        target_dir.mkdir(parents=True, exist_ok=True)
        target = target_dir / source.name
        shutil.copy2(source, target)
        copied.append(f"{prefix}/{source.name}")
        if progress:
            progress(index, len(sources), source.name)
    return copied


def write_export_zip(archive, files, grouping, include_excel, base_dir=None, progress=None):
    sources = list(iter_export_sources(files, grouping, include_excel, base_dir))
    for index, (prefix, source) in enumerate(sources, 1):
        archive.write(source, arcname=f"{prefix}/{source.name}")
        if progress:
            progress(index, len(sources), source.name)
    return len(sources)


def write_grouped_zip(archive, files, base_dir=None):
    base_dir = Path(base_dir) if base_dir is not None else OUTPUT_DIR
    for folder_name in EXPORT_FOLDERS:
        archive.writestr(folder_name + "/", b"")
    grouped = grouped_export_items(files)
    for folder_name in EXPORT_FOLDERS:
        for month in sorted(grouped[folder_name]):
            prefix = f"{folder_name}/{month}/"
            archive.writestr(prefix, b"")
            for item in grouped[folder_name][month]:
                for key in ("pdf_path", "xlsx_path"):
                    filename = item.get(key)
                    if not filename:
                        continue
                    source = file_tools.safe_path(base_dir, filename)
                    if source is not None and source.is_file():
                        archive.write(source, prefix + source.name)


def resolve_export_folder(raw_folder):
    text = str(raw_folder or "").strip()
    if not text:
        raise ValueError("Indiquez un dossier de destination.")
    folder = Path(text).expanduser()
    if folder.exists() and not folder.is_dir():
        raise ValueError("Le chemin indiqué n’est pas un dossier.")
    folder.mkdir(parents=True, exist_ok=True)
    return folder.resolve()


def job_files(job):
    files = job.get("files") or []
    if files:
        return files
    root = Path(job.get("root") or OUTPUT_DIR)
    return file_tools.library_files(root)


def request_filter_defaults():
    return {
        key: request.args.get(key, "")
        for key in ("search", "category", "month", "year", "entity", "project", "pdf")
    }


def file_filter_options(files):
    return {
        "categories": sorted({item.get("category", "") for item in files if item.get("category")}),
        "months": sorted({item.get("month", "") for item in files if item.get("month")}),
        "entities": sorted({item.get("entity", "") for item in files if item.get("entity")}),
        "projects": sorted({item.get("project", "") for item in files if item.get("project")}),
        "years": sorted({item.get("month", "")[:4] for item in files if item.get("month")}),
    }


def filter_library_files(files, category="", month="", year=""):
    result = []
    for item in files:
        item_month = item.get("month", "")
        if category and item.get("category") != category:
            continue
        if month and item_month != month:
            continue
        if year and not item_month.startswith(year):
            continue
        result.append(item)
    return result


def group_files(files):
    tree = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))
    for item in files:
        tree[item.get("category", "")][item.get("month", "")][item.get("entity", "")].append(item)
    groups = []
    for category, months in sorted(tree.items()):
        month_groups = []
        category_count = 0
        for month, entities in sorted(months.items()):
            entity_groups = []
            month_count = 0
            for entity, items in sorted(entities.items()):
                entity_groups.append({"entity": entity, "count": len(items), "files": sorted(items, key=lambda row: row.get("xlsx", ""))})
                month_count += len(items)
            month_groups.append({"month": month, "count": month_count, "entities": entity_groups})
            category_count += month_count
        groups.append({"category": category, "count": category_count, "months": month_groups})
    return groups


def file_counts(files):
    return {
        "total": len(files),
        "xlsx": sum(1 for item in files if item.get("has_xlsx")),
        "pdf": sum(1 for item in files if item.get("has_pdf")),
    }


def count_archives():
    """Count archive folders without parsing their large manifest files."""
    try:
        return sum(
            1
            for directory in HISTORY_DIR.iterdir()
            if directory.is_dir()
            and file_tools.generation_valid(directory.name)
            and (directory / "manifest.json").is_file()
        )
    except OSError:
        return 0


def dashboard_stats(files):
    categories = defaultdict(int)
    months = defaultdict(int)
    xlsx_count = 0
    pdf_count = 0
    for item in files:
        categories[item.get("category", "")] += 1
        months[item.get("month", "")] += 1
        xlsx_count += bool(item.get("has_xlsx"))
        pdf_count += bool(item.get("has_pdf"))
    missing_xlsx = len(files) - xlsx_count
    missing_pdf = len(files) - pdf_count
    return {
        "files": len(files),
        "xlsx": xlsx_count,
        "pdf": pdf_count,
        "missing_xlsx": missing_xlsx,
        "missing_pdf": missing_pdf,
        "missing": max(missing_xlsx, missing_pdf),
        "categories": sorted(categories.items(), key=lambda row: (-row[1], row[0])),
        "months": sorted(months.items(), key=lambda row: row[0])[-8:],
        "generation": read_last_job_id(),
        "archives": count_archives(),
    }


@app.context_processor
def template_context():
    # Avoid library_files() here: on 1200+ fiches it stats every Excel/PDF on
    # every rendered page. These path checks are enough for navigation state.
    current = read_last_job_id()
    current_ready = bool(current) and (OUTPUT_DIR / "catalog.json").is_file()
    active = current if current_ready else ""
    has_archive = False
    if not active:
        try:
            for directory in HISTORY_DIR.iterdir():
                if directory.is_dir() and file_tools.generation_valid(directory.name) and (directory / "catalog.json").is_file():
                    has_archive = True
                    if not active:
                        active = directory.name
        except OSError:
            pass
    with JOBS_LOCK:
        active_jobs = sum(
            1 for job in JOBS.values()
            if job.get("status") in ("queued", "running", "paused")
        )
    return {
        "has_data": bool(active or current_ready or has_archive),
        "active_generation": active,
        "active_job_count": active_jobs,
    }


PROGRESS_PHASES = {
    "prepare": "Préparation de l’index des fiches…",
    "index": "Indexation des fiches…",
    "complete": "Index terminé — création des fichiers…",
}


def progress_percent(raw_percent):
    """Reading/indexing occupies the first 15% of a generation."""
    value = max(0.0, min(100.0, float(raw_percent or 0)))
    return round(5 + value * 0.10, 1)


def file_progress_percent(current, total):
    """Excel + PDF creation occupies the remaining 85% of a generation."""
    if not total:
        return 100.0
    value = max(0, min(int(total), int(current)))
    return round(15 + value / total * 85, 1)


def fiche_label(item):
    return " | ".join(
        str(item.get(key) or "")
        for key in ("entity", "category", "project", "month")
        if item.get(key)
    )


def pause_wait(job_id):
    """Block the worker while the user has paused this job."""
    while job_paused(job_id) and not job_cancelled(job_id):
        with JOBS_LOCK:
            job = JOBS.get(job_id)
            if job is not None and job.get("status") != "paused":
                update_job(job_id, status="paused")
        time.sleep(0.1)
    return not job_cancelled(job_id)


def parallel_materialize(files, job_id, want_excel=True, want_pdf=True, phase="Création des fichiers", percent_start=0, percent_end=100, worker=None):
    """Materialize fiches concurrently with true pause/resume support."""
    todo = [
        item for item in files
        if item.get("id") and (
            (want_excel and not item.get("has_xlsx")) or (want_pdf and not item.get("has_pdf"))
        )
    ] if worker is None else [item for item in files if item.get("id")]
    total = len(todo)
    if not total:
        update_job(job_id, phase=f"{phase} 0 / 0", current=0, total=0, entity="", percent=percent_end)
        return 0, []

    def default_worker(item):
        try:
            file_tools.materialize_fiche(
                OUTPUT_DIR,
                item["id"],
                want_excel=want_excel,
                want_pdf=want_pdf,
            )
            return None
        except Exception as error:
            app.logger.exception("Fiche generation failed in parallel job: %s", item.get("id"))
            return str(error)

    work = worker or default_worker
    done = 0
    failed = []
    batch_size = PDF_WORKERS + 2

    pool = ThreadPoolExecutor(max_workers=PDF_WORKERS)
    futures = {}
    index = 0
    cancelled = False
    try:
        while index < total or futures:
            if job_cancelled(job_id):
                cancelled = True
                for future in futures:
                    future.cancel()
                break
            if not pause_wait(job_id):
                cancelled = job_cancelled(job_id)
                break
            while len(futures) < batch_size and index < total:
                if job_paused(job_id) or job_cancelled(job_id):
                    break
                item = todo[index]
                index += 1
                futures[pool.submit(work, item)] = item
            if not futures:
                continue
            finished, _ = wait(futures, return_when=FIRST_COMPLETED, timeout=0.2)
            for future in finished:
                item = futures.pop(future)
                done += 1
                try:
                    error = future.result()
                except Exception as error:
                    app.logger.exception("Fiche worker failed: %s", item.get("id"))
                    error = str(error)
                if error:
                    failed.append((item, error))
                if job_cancelled(job_id):
                    continue
                percent = round(percent_start + (percent_end - percent_start) * done / total, 1)
                update_job(
                    job_id,
                    status="running" if not job_paused(job_id) else "paused",
                    phase=f"{phase} {done} / {total}",
                    current=done,
                    total=total,
                    entity=fiche_label(item),
                    percent=percent,
                )
    finally:
        # Do not keep the UI blocked by queued work after a delete/cancel.
        pool.shutdown(wait=not cancelled, cancel_futures=cancelled)
    return done, failed


def run_partb_job(job_id, source, previous_id="", incremental=True, want_excel=False):
    movements = []
    try:
        update_job(
            job_id,
            status="running",
            phase="Lecture du fichier de mouvements…",
            entity="",
            current=0,
            total=0,
            percent=0,
        )
        incoming = engine.load_source(path=source)
        existing_movements = file_tools.read_movements(OUTPUT_DIR) if incremental else []
        merge_stats = {"added": len(incoming), "updated": 0, "unchanged": 0, "changed_ids": set()}
        if incremental and existing_movements:
            movements, merge_stats = engine.merge_movements(existing_movements, incoming)
            previous_id = ""
        else:
            movements = incoming
            if previous_id:
                previous_manifest = file_tools.read_manifest(HISTORY_DIR, previous_id) or {}
                file_tools.archive_generation(
                    OUTPUT_DIR,
                    HISTORY_DIR,
                    previous_id,
                    source_name=previous_manifest.get("source_name") or Path(source).name,
                )
        # Reference renames and Fast Fix aliases must follow the movements into
        # the surviving official ETP, whether the source was uploaded or cached.
        movements = engine.apply_control_rules(movements)
        _auto_accept_detected_entities(movements)
        generation_id = (read_last_job_id() or job_id) if (incremental and existing_movements) else job_id
        total = engine.count_partb_groups(movements)
        changed_count = len(merge_stats["changed_ids"])
        update_job(
            job_id,
            phase="Lecture terminée — indexation des fiches…",
            total=total,
            current=0,
            percent=5,
        )
        options = {
            "period": infer_period(movements),
            "number": "",
            "title": "",
            "launch_date": "",
        }

        def on_progress(info):
            update_job(
                job_id,
                status="running",
                phase=PROGRESS_PHASES.get(info.get("phase"), "Indexation des fiches…"),
                current=int(info.get("current") or 0),
                total=int(info.get("total") or total),
                entity=str(info.get("entity") or ""),
                percent=progress_percent(info.get("percent")),
            )

        files = engine.build_partb_catalog(movements, options, progress=on_progress)
        if job_cancelled(job_id):
            update_job(job_id, status="cancelled", phase="Annulé avant la création des fichiers.", current=0, total=total, percent=100, entity="")
            return

        if incremental and existing_movements:
            changed_ids = merge_stats["changed_ids"]
            grouped = engine.build_partb_groups(movements, engine.load_reference())
            changed_groups = set()
            if changed_ids:
                for group_key, selected in grouped.items():
                    if any(engine.movement_identity(movement) in changed_ids for movement in selected):
                        changed_groups.add(tuple(group_key))
            existing_by_id = {item.get("id"): item for item in file_tools.library_files(OUTPUT_DIR)}
            for entry in files:
                old = existing_by_id.get(entry.get("id"))
                if old and tuple(entry.get("group") or []) not in changed_groups:
                    entry["has_xlsx"] = bool(old.get("has_xlsx"))
                    entry["has_pdf"] = bool(old.get("has_pdf"))
                else:
                    entry["has_xlsx"] = False
                    entry["has_pdf"] = False
        else:
            clear_output_dir()

        file_tools.write_catalog(OUTPUT_DIR, files, movements)
        if incremental and existing_movements:
            file_tools.prune_orphan_files(OUTPUT_DIR, files)
        write_last_job_id(generation_id)
        todo = sum(
            1 for item in files
            if (want_excel and not item.get("has_xlsx")) or not item.get("has_pdf")
        )
        phase_label = "Création des Excel et PDF" if want_excel else "Création des PDF"
        update_job(
            job_id,
            phase=(f"{phase_label} 0 / {todo}" if todo else "Aucun fichier à créer — données à jour"),
            current=0,
            total=todo,
            entity="",
            percent=15 if todo else 100,
        )
        done, _failed = parallel_materialize(
            files,
            job_id,
            want_excel=want_excel,
            want_pdf=True,
            phase=phase_label,
            percent_start=15,
            percent_end=100,
        )
        files = file_tools.library_files(OUTPUT_DIR)
        file_tools.write_catalog(OUTPUT_DIR, files, movements)
        if job_cancelled(job_id):
            update_job(
                job_id,
                status="cancelled",
                phase="Annulé — fichiers déjà créés conservés.",
                current=done,
                total=todo,
                percent=100,
                entity="",
            )
            return
        if (not incremental or changed_count) and generation_id:
            file_tools.archive_generation(
                OUTPUT_DIR,
                HISTORY_DIR,
                generation_id,
                source_name=Path(source).name,
                movements=movements,
                force=True,
            )
        merge_detail = {
            "added": merge_stats["added"],
            "updated": merge_stats["updated"],
            "unchanged": merge_stats["unchanged"],
            "incremental": bool(incremental and existing_movements),
        }
        output_label = "Excel et PDF créés" if want_excel else "PDF créés — Excel en option"
        if incremental and existing_movements:
            phase = f"Terminé — {changed_count} ligne(s) ajoutée(s) ou modifiée(s), {len(files)} fiche(s) disponible(s), {output_label}."
        else:
            phase = f"Terminé — {len(files)} fiche(s), {output_label}."
        update_job(
            job_id,
            status="done",
            phase=phase,
            current=done,
            total=todo,
            entity="",
            percent=100,
            files=files,
            movements=movements,
            source_name=Path(source).name,
            merge=merge_detail,
        )
    except Exception as error:
        detail = f"{datetime.now().isoformat(timespec='seconds')} — {error}\n{traceback.format_exc()}\n"
        with PDF_ERROR_LOG.open("a", encoding="utf-8") as handle:
            handle.write(detail)
        if (OUTPUT_DIR / "catalog.json").is_file():
            try:
                file_tools.write_catalog(OUTPUT_DIR, file_tools.library_files(OUTPUT_DIR), movements)
            except Exception:
                pass
        update_job(job_id, status="error", phase="Erreur", error=str(error))


def start_pdf_job(source_job_id):
    job_id = uuid.uuid4().hex
    cancel_pending_jobs()
    with JOBS_LOCK:
        JOBS[job_id] = {
            "id": job_id,
            "status": "queued",
            "phase": "Préparation de la régénération des fichiers manquants…",
            "entity": "",
            "current": 0,
            "total": 0,
            "percent": 0,
            "error": "",
            "files": [],
            "movements": [],
            "type": "regenerate_missing",
            "source_name": "Régénération des fichiers manquants",
            "parent_job_id": source_job_id,
            "return_job": source_job_id,
        }
    save_jobs()
    start_worker(job_id, run_pdf_job, (job_id, source_job_id))
    return job_id


def run_pdf_job(job_id, source_job_id):
    try:
        source_job = finished_job(source_job_id)
        if source_job is None:
            raise ValueError("Génération introuvable.")
        files = job_files(source_job)
        targets = [item for item in files if not item.get("has_xlsx") or not item.get("has_pdf")]
        total = len(targets)
        update_job(
            job_id,
            status="running",
            phase="Régénération des fichiers manquants…",
            current=0,
            total=total,
            percent=0,
        )
        done, _failed = parallel_materialize(
            targets,
            job_id,
            want_excel=True,
            want_pdf=True,
            phase="Régénération des fiches",
            percent_start=0,
            percent_end=100,
        )
        files = file_tools.library_files(OUTPUT_DIR)
        if job_cancelled(job_id):
            update_job(
                job_id,
                status="cancelled",
                phase="Annulé — fichiers déjà créés conservés.",
                current=done,
                total=total,
                percent=100,
                entity="",
            )
            return

        movements = source_job.get("movements") or []
        if movements:
            file_tools.write_catalog(OUTPUT_DIR, files, movements)
        else:
            file_tools.write_catalog(OUTPUT_DIR, files)
        sync_current_archive()
        refresh_job_files(OUTPUT_DIR)
        update_job(
            job_id,
            status="done",
            phase="Terminé — fichiers manquants régénérés.",
            current=total,
            total=total,
            percent=100,
            files=files,
            movements=source_job.get("movements") or [],
            source_name=source_job.get("source_name") or DEFAULT_SOURCE.name,
            return_job=source_job_id,
        )
    except Exception as error:
        detail = f"{datetime.now().isoformat(timespec='seconds')} — {error}\n{traceback.format_exc()}\n"
        with PDF_ERROR_LOG.open("a", encoding="utf-8") as handle:
            handle.write(detail)
        update_job(job_id, status="error", phase="Erreur", error=str(error))


def start_rules_job(want_excel=None):
    """Rebuild the current fiches after a Fast Fix, Forget or reference change."""
    job_id = uuid.uuid4().hex
    previous_id = read_last_job_id()
    if want_excel is None:
        with JOBS_LOCK:
            want_excel = any(bool(job.get("want_excel")) for job in JOBS.values())
    cancel_pending_jobs()
    with JOBS_LOCK:
        JOBS[job_id] = {
            "id": job_id,
            "status": "queued",
            "phase": "Application des corrections de contrôle…",
            "entity": "",
            "current": 0,
            "total": 0,
            "percent": 0,
            "error": "",
            "files": [],
            "movements": [],
            "type": "apply_rules",
            "want_excel": bool(want_excel),
            "source_name": "Corrections Contrôle",
            "source_path": str(DEFAULT_SOURCE),
        }
    save_jobs()
    start_worker(job_id, run_rules_job, (job_id, previous_id, bool(want_excel)))
    return job_id


def run_rules_job(job_id, previous_id="", want_excel=False):
    try:
        update_job(
            job_id,
            status="running",
            phase="Lecture des mouvements corrigés…",
            entity="",
            current=0,
            total=0,
            percent=0,
        )
        movements = file_tools.read_movements(OUTPUT_DIR)
        if not movements:
            movements = engine.load_source(path=DEFAULT_SOURCE)
        movements = engine.apply_control_rules([dict(item) for item in movements])
        _auto_accept_detected_entities(movements)
        if not movements:
            raise ValueError("Aucun mouvement disponible pour la régénération.")
        total = engine.count_partb_groups(movements)
        options = {
            "period": infer_period(movements),
            "number": "",
            "title": "",
            "launch_date": "",
        }

        def on_progress(info):
            update_job(
                job_id,
                status="running",
                phase=PROGRESS_PHASES.get(info.get("phase"), "Indexation des fiches…"),
                current=int(info.get("current") or 0),
                total=int(info.get("total") or total),
                entity=str(info.get("entity") or ""),
                percent=progress_percent(info.get("percent")),
            )

        files = engine.build_partb_catalog(movements, options, progress=on_progress)
        if previous_id:
            previous_manifest = file_tools.read_manifest(HISTORY_DIR, previous_id) or {}
            file_tools.archive_generation(
                OUTPUT_DIR,
                HISTORY_DIR,
                previous_id,
                source_name=previous_manifest.get("source_name") or Path(DEFAULT_SOURCE).name,
                movements=movements,
                force=True,
            )
        clear_output_dir()
        file_tools.write_catalog(OUTPUT_DIR, files, movements)
        write_last_job_id(job_id)
        phase_label = "Création des Excel et PDF" if want_excel else "Création des PDF"
        update_job(
            job_id,
            phase=f"{phase_label} 0 / {len(files)}",
            current=0,
            total=len(files),
            entity="",
            percent=15,
        )
        done, _failed = parallel_materialize(
            files,
            job_id,
            want_excel=want_excel,
            want_pdf=True,
            phase=phase_label,
            percent_start=15,
            percent_end=100,
        )
        files = file_tools.library_files(OUTPUT_DIR)
        file_tools.write_catalog(OUTPUT_DIR, files, movements)
        if job_cancelled(job_id):
            update_job(
                job_id,
                status="cancelled",
                phase="Annulé — fichiers déjà créés conservés.",
                current=done,
                total=len(files),
                percent=100,
                entity="",
            )
            return
        file_tools.archive_generation(
            OUTPUT_DIR,
            HISTORY_DIR,
            job_id,
            source_name=Path(DEFAULT_SOURCE).name,
            movements=movements,
            force=True,
        )
        update_job(
            job_id,
            status="done",
            phase=f"Terminé — {len(files)} fiche(s) régénérée(s) avec les corrections.",
            current=len(files),
            total=len(files),
            entity="",
            percent=100,
            files=files,
            movements=movements,
            source_name=Path(DEFAULT_SOURCE).name,
        )
    except Exception as error:
        detail = f"{datetime.now().isoformat(timespec='seconds')} — {error}\n{traceback.format_exc()}\n"
        with PDF_ERROR_LOG.open("a", encoding="utf-8") as handle:
            handle.write(detail)
        update_job(job_id, status="error", phase="Erreur", error=str(error))


@app.route("/")
def index():
    files = file_tools.library_files(OUTPUT_DIR)
    return render_template(
        "dashboard.html",
        source_name=DEFAULT_SOURCE.name,
        stats=dashboard_stats(files),
        files=files,
    )


@app.route("/generate_partb", methods=["POST"])
def generate_partb():
    source = uploaded_path(request.files.get("source_file"))
    return jsonify({"job_id": start_job(source, wants_incremental(), wants_excel())}), 202


@app.route("/generer", methods=["POST"])
def generer():
    source = uploaded_path(request.files.get("source_file"))
    return redirect("/traitements?job=" + start_job(source, wants_incremental(), wants_excel()))


@app.route("/generer_pdf_tous/<job_id>", methods=["POST"])
def generate_all_pdfs(job_id):
    task_id = request_task_id()
    task_update(task_id, 5, "Lancement de la régénération", "")
    pdf_job = start_pdf_job(job_id)
    task_done(task_id, "Régénération lancée", pdf_job)
    if request.is_json or request.args.get("json") == "1":
        return jsonify({"job_id": pdf_job}), 202
    return redirect("/traitements?job=" + pdf_job)


def recover_lost_job(job_id):
    """Terminal state for an in-memory job lost after an app restart."""
    catalog = OUTPUT_DIR / "catalog.json"
    if not catalog.is_file():
        return {
            "status": "error",
            "phase": "Erreur",
            "percent": 100,
            "error": "Session redémarrée avant la génération. Relancez l’analyse.",
        }
    files = file_tools.library_files(OUTPUT_DIR)
    complete = bool(files) and all(item.get("has_xlsx") and item.get("has_pdf") for item in files)
    return {
        "status": "done",
        "phase": (
            "Terminé — session relancée, fichiers vérifiés."
            if complete
            else "Session relancée — retour aux résultats pour vérifier les fichiers manquants."
        ),
        "current": len(files),
        "total": len(files),
        "percent": 100,
        "entity": "",
        "error": "",
        "return_job": current_generation_id() or read_last_job_id() or job_id,
    }


@app.route("/progress/<job_id>")
def progress(job_id):
    job = get_job(job_id)
    if job is None:
        job = recover_lost_job(job_id)
    return jsonify({key: value for key, value in job.items() if key not in ("files", "movements")})


def sorted_jobs():
    with JOBS_LOCK:
        jobs = [job_snapshot(job) for job in JOBS.values()]
    return sorted(
        jobs,
        key=lambda item: (item.get("updated_at") or "", item.get("created_at") or ""),
        reverse=True,
    )


def launch_job_worker(job):
    """Start the correct worker for a queued/paused job, including after restart."""
    job_id = job["id"]
    job_type = job.get("type") or "generate_all"
    if job_type == "generate_all":
        source = job.get("source_path") or ""
        if not source or not Path(source).is_file() or (OUTPUT_DIR / "catalog.json").is_file():
            parent = read_last_job_id() or job_id
            job["type"] = "regenerate_missing"
            job["parent_job_id"] = parent
            job["return_job"] = parent
            save_jobs()
            return start_worker(job_id, run_pdf_job, (job_id, parent))
        return start_worker(job_id, run_partb_job, (job_id, source, read_last_job_id()))
    if job_type == "apply_rules":
        return start_worker(job_id, run_rules_job, (job_id, read_last_job_id()))
    parent = job.get("parent_job_id") or read_last_job_id() or job_id
    return start_worker(job_id, run_pdf_job, (job_id, parent))


@app.route("/traitements")
def traitements():
    jobs = sorted_jobs()
    selected = request.args.get("job") or ""
    known = {item["id"] for item in jobs}
    if selected not in known:
        selected = next(
            (item["id"] for item in jobs if item.get("status") in ("queued", "running", "paused")),
            jobs[0]["id"] if jobs else "",
        )
    return render_template(
        "traitements.html",
        jobs=jobs,
        selected_job=selected,
        generation_id=read_last_job_id(),
    )


@app.route("/api/jobs")
def api_jobs():
    jobs = sorted_jobs()
    for job in jobs:
        job["paused"] = job.get("status") == "paused"
    return jsonify({"jobs": jobs})


@app.route("/api/jobs/delete-completed", methods=["POST"])
def api_jobs_delete_completed():
    if any_job_running():
        return jsonify({"error": "Suppression indisponible pendant l’exécution d’une tâche."}), 409
    with JOBS_LOCK:
        job_ids = [
            job_id
            for job_id, job in JOBS.items()
            if job.get("status") in ("done", "error", "cancelled")
        ]
    deleted = 0
    for job_id in job_ids:
        if delete_job(job_id, persist=False):
            deleted += 1
    save_jobs()
    return jsonify({"status": "ok", "deleted": deleted})


@app.route("/api/jobs/delete-all", methods=["POST"])
def api_jobs_delete_all():
    if any_job_running():
        return jsonify({"error": "Suppression indisponible pendant l’exécution d’une tâche."}), 409
    with JOBS_LOCK:
        job_ids = list(JOBS)
    deleted = 0
    for job_id in job_ids:
        if delete_job(job_id, persist=False):
            deleted += 1
    save_jobs()
    return jsonify({"status": "ok", "deleted": deleted})


@app.route("/api/jobs/<job_id>")
def api_job(job_id):
    job = get_job(job_id)
    if job is None:
        return jsonify(recover_lost_job(job_id))
    state = job_snapshot(job)
    state["paused"] = job_paused(job_id)
    return jsonify(state)


@app.route("/api/jobs/<job_id>/pause", methods=["POST"])
def api_job_pause(job_id):
    job = get_job(job_id)
    if job is None:
        return jsonify({"error": "Tâche introuvable."}), 404
    if job.get("status") not in ("queued", "running", "paused"):
        return jsonify(job_snapshot(job))
    set_job_paused(job_id, True)
    return jsonify(job_snapshot(job))


@app.route("/api/jobs/<job_id>/resume", methods=["POST"])
def api_job_resume(job_id):
    job = get_job(job_id)
    if job is None:
        return jsonify({"error": "Tâche introuvable."}), 404
    if job.get("status") not in ("queued", "running", "paused"):
        return jsonify(job_snapshot(job))
    if any_job_running(job_id):
        return jsonify({"error": "Une autre tâche est en cours. Reprise indisponible."}), 409
    set_job_paused(job_id, False)
    launch_job_worker(job)
    return jsonify(job_snapshot(job))


@app.route("/api/jobs/<job_id>/cancel", methods=["POST"])
def api_job_cancel(job_id):
    job = get_job(job_id)
    if job is None:
        return jsonify({"error": "Tâche introuvable."}), 404
    control = job_control(job_id)
    control["cancel"].set()
    control["pause"].clear()
    if not control["worker"]:
        update_job(job_id, status="cancelled", phase="Annulé.")
    else:
        update_job(job_id, status="cancelled", phase="Annulation en cours…")
    return jsonify(job_snapshot(job))


@app.route("/api/jobs/<job_id>/retry", methods=["POST"])
def api_job_retry(job_id):
    job = get_job(job_id) or finished_job(job_id)
    if job is None:
        return jsonify({"error": "Tâche introuvable."}), 404
    if any_job_running(job_id):
        return jsonify({"error": "Une autre tâche est en cours. Relance indisponible."}), 409
    job_type = job.get("type") or "generate_all"
    if job_type == "generate_all" and (OUTPUT_DIR / "catalog.json").is_file():
        new_id = start_pdf_job(read_last_job_id() or job_id)
    elif job_type == "generate_all":
        source = job.get("source_path") or str(DEFAULT_SOURCE)
        new_id = start_job(source, job.get("incremental", True), job.get("want_excel", False))
    else:
        new_id = start_pdf_job(job.get("parent_job_id") or read_last_job_id())
    return jsonify({"id": new_id})


@app.route("/api/jobs/<job_id>/delete", methods=["POST"])
def api_job_delete(job_id):
    if any_job_running(job_id) or (get_job(job_id) or {}).get("status") == "running":
        return jsonify({"error": "Suppression indisponible pendant l’exécution d’une tâche."}), 409
    delete_job(job_id)
    return jsonify({"status": "ok", "deleted": True})


@app.route("/suivi/<job_id>")
def suivi(job_id):
    return redirect("/traitements?job=" + job_id)


@app.route("/resultats/<job_id>")
@app.route("/results_partb/<job_id>")
def results_partb(job_id):
    job = finished_job(job_id)
    if job is None:
        return redirect("/")
    files = job_files(job)
    return render_template(
        "results_summary.html",
        files=files,
        source_name=job.get("source_name") or DEFAULT_SOURCE.name,
        job_id=job_id,
        generation_id=read_last_job_id(),
        stats=dashboard_stats(files),
    )


@app.route("/bibliotheque")
def library():
    files = file_tools.library_files(OUTPUT_DIR)
    return render_template(
        "results_partb.html",
        files=files,
        source_name=DEFAULT_SOURCE.name,
        job_id="",
        standalone=True,
        archive_id="",
        groups=group_files(files),
        initial_filters=request_filter_defaults(),
        **file_filter_options(files),
    )


@app.route("/generations")
@app.route("/historique")
def generations():
    archives = file_tools.list_archives(HISTORY_DIR)
    return render_template("generations.html", archives=archives)


@app.route("/generations/supprimer-tout", methods=["POST"])
def generations_delete_all():
    clear_all_workspace_data()
    return redirect("/")


@app.route("/generations/<generation_id>")
def generation_detail(generation_id):
    directory = file_tools.generation_dir(HISTORY_DIR, generation_id)
    manifest = file_tools.read_manifest(HISTORY_DIR, generation_id)
    if directory is None or manifest is None or not directory.is_dir():
        abort(404)
    files = file_tools.library_files(directory)
    return render_template(
        "results_partb.html",
        files=files,
        source_name=manifest.get("source_name") or DEFAULT_SOURCE.name,
        job_id="",
        standalone=False,
        archive_id=generation_id,
        groups=group_files(files),
        initial_filters=request_filter_defaults(),
        **file_filter_options(files),
    )


@app.route("/generations/<generation_id>/files/<path:filename>")
def generation_file(generation_id, filename):
    directory = file_tools.generation_dir(HISTORY_DIR, generation_id)
    if directory is None or file_tools.safe_path(directory, filename) is None:
        abort(404)
    path = file_tools.safe_path(directory, filename)
    if path is None or not path.is_file():
        entry = file_tools.fiche_entry(directory, filename)
        if entry is None:
            abort(404)
        materialize_archive(
            generation_id,
            entry["id"],
            want_excel=filename.lower().endswith((".xlsx", ".xlsm")),
            want_pdf=filename.lower().endswith(".pdf"),
        )
    return send_from_directory(
        directory,
        filename,
        as_attachment=request.args.get("download") == "1",
    )


@app.route("/generations/<generation_id>/generer/<fiche_id>", methods=["POST"])
def generation_generate_fiche(generation_id, fiche_id):
    include_excel = request.args.get("excel", "1") != "0"
    task_id = request_task_id()
    try:
        entry, _ = materialize_archive(
            generation_id,
            fiche_id,
            want_excel=include_excel,
            want_pdf=True,
            force=request.args.get("force") == "1",
            task_id=task_id,
        )
        task_done(task_id, "Fiche générée", entry.get("xlsx", ""))
    except Exception as error:
        task_error(task_id, error)
        app.logger.exception("Archived fiche generation failed for %s", fiche_id)
        return jsonify({"status": "error", "error": str(error)}), 400
    if request.is_json or request.args.get("json") == "1":
        return jsonify({"status": "ok", "fiche": entry})
    return redirect("/generations/" + generation_id)


@app.route("/generations/<generation_id>/apercu/<fiche_id>")
def generation_preview_fiche(generation_id, fiche_id):
    directory = file_tools.generation_dir(HISTORY_DIR, generation_id)
    if directory is None or not directory.is_dir():
        abort(404)
    return temporary_pdf_response(
        directory,
        fiche_id,
        request.args.get("download") == "1",
        task_id=request_task_id(),
    )


@app.route("/generations/<generation_id>/imprimer_groupe", methods=["POST"])
def generation_print_group(generation_id):
    directory = file_tools.generation_dir(HISTORY_DIR, generation_id)
    if directory is None or not directory.is_dir():
        abort(404)
    selected = request.form.getlist("selected")
    if not selected:
        return redirect("/generations/" + generation_id)
    task_id = request_task_id()
    try:
        buffer = merged_group_pdf(directory, selected, task_id=task_id, order=request.form.get("order"))
        task_done(task_id, "PDF groupé prêt")
    except Exception as error:
        task_error(task_id, error)
        app.logger.exception("Archived group PDF generation failed")
        return redirect("/generations/" + generation_id)
    response = send_file(
        buffer,
        mimetype="application/pdf",
        as_attachment=request.args.get("download") == "1",
        download_name="Fiches_Alg_Telecom_groupees.pdf",
    )
    response.headers["Cache-Control"] = "no-store"
    return response


@app.route("/generations/<generation_id>/print/<path:filename>")
def generation_print(generation_id, filename):
    return redirect(url_for("generation_file", generation_id=generation_id, filename=filename))


@app.route("/generations/<generation_id>/pack")
def generation_pack(generation_id):
    directory = file_tools.generation_dir(HISTORY_DIR, generation_id)
    if directory is None or not directory.is_dir():
        abort(404)
    task_id = request_task_id()
    task_update(task_id, 5, "Préparation du pack archivé", "")
    files = file_tools.library_files(directory)
    total = max(1, len(files))
    try:
        for index, item in enumerate(files, 1):
            if not item.get("id"):
                continue
            task_update(task_id, 5 + 70 * index / total, "Génération des fichiers manquants", item.get("xlsx") or str(item["id"]))
            file_tools.materialize_fiche(directory, item["id"], want_excel=True, want_pdf=True)
        task_update(task_id, 80, "Actualisation de l’historique", "")
        file_tools.refresh_archive_manifest(HISTORY_DIR, generation_id)
        manifest = file_tools.read_manifest(HISTORY_DIR, generation_id) or {}
        task_update(task_id, 90, "Création du ZIP", "")
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_STORED) as archive:
            write_grouped_zip(archive, manifest.get("files", []), base_dir=directory)
        buffer.seek(0)
        task_update(task_id, 100, "Pack prêt", "")
        return send_file(
            buffer,
            mimetype="application/zip",
            as_attachment=True,
            download_name=f"generation_{generation_id[:8]}.zip",
        )
    except Exception as error:
        task_error(task_id, error)
        raise


@app.route("/generations/<generation_id>/supprimer", methods=["POST"])
def generation_delete(generation_id):
    delete_generation(generation_id)
    return redirect("/generations")


def editor_issues(filename, entry=None):
    """Anomalies from the source movements that apply to this fiche."""
    entry = entry or file_tools.fiche_entry(OUTPUT_DIR, filename)
    entity = str(entry.get("entity") or "") if entry else ""
    if not entity:
        stem = Path(filename or "").stem
        entity = stem.split("__")[-1] if "__" in stem else ""
    if not entity:
        return []
    try:
        rows = file_tools.anomalies(file_tools.read_movements(OUTPUT_DIR), include_amount=False)
    except Exception:
        return []
    target = engine.normalize_entity(entity)
    issues = []
    for row in rows:
        row_entity = str(row.get("entity") or "")
        if row_entity != entity and engine.normalize_entity(row_entity) != target:
            continue
        item = dict(row)
        item["cause"] = (
            "Montant supérieur à 100 000 000 dans le fichier source. "
            "À vérifier par le service comptable."
        )
        issues.append(item)
    return issues


def render_editor(path, filename=None):
    path = Path(path)
    metadata, rows, headers, custom_headers = file_tools.workbook_view(path)
    entry = file_tools.fiche_entry(OUTPUT_DIR, filename or str(path))
    pdf_filename = entry["pdf_path"] if entry else str(Path("PartB_PDF") / (path.stem + ".pdf"))
    if not file_tools.safe_path(OUTPUT_DIR, pdf_filename) or not (OUTPUT_DIR / pdf_filename).is_file():
        pdf_filename = ""
    current_id = read_last_job_id()
    if not file_tools.read_manifest(HISTORY_DIR, current_id):
        current_id = ""
    return render_template(
        "excel_editor.html",
        filename=filename or str(path.relative_to(OUTPUT_DIR)),
        pdf_filename=pdf_filename,
        metadata=metadata,
        rows=rows,
        headers=headers,
        custom_headers=custom_headers,
        archive_id=current_id,
        issues=editor_issues(filename or str(path.relative_to(OUTPUT_DIR)), entry),
    )


@app.route("/generer_fiche/<fiche_id>", methods=["POST"])
def generate_fiche(fiche_id):
    include_excel = request.args.get("excel", "1") != "0"
    task_id = request_task_id()
    task_update(task_id, 5, "Préparation de la fiche", str(fiche_id))
    try:
        entry = materialize_current(
            fiche_id,
            want_excel=include_excel,
            want_pdf=True,
            force=request.args.get("force") == "1",
            task_id=task_id,
        )
        task_done(task_id, "Fiche générée", entry.get("xlsx", ""))
    except Exception as error:
        task_error(task_id, error)
        app.logger.exception("Fiche generation failed for %s", fiche_id)
        return jsonify({"status": "error", "error": str(error)}), 400
    if request.is_json or request.args.get("json") == "1":
        return jsonify({"status": "ok", "fiche": entry})
    next_page = request.args.get("next")
    if next_page == "print_queue":
        return redirect(url_for("print_queue"))
    return redirect("/resultats/" + (read_last_job_id() or ""))


def temporary_pdf_response(root, fiche_id, download=False, task_id=None):
    entry = file_tools.fiche_entry(root, fiche_id)
    stored = file_tools.safe_path(root, entry.get("pdf_path") or "") if entry else None
    if stored is not None and stored.is_file() and stored.stat().st_size >= 100:
        task_update(task_id, 100, "Aperçu prêt", stored.name)
        response = send_file(
            stored,
            mimetype="application/pdf",
            as_attachment=download,
            download_name=stored.name,
        )
        response.headers["Cache-Control"] = "no-store"
        return response

    task_update(task_id, 5, "Lecture de la fiche", str(fiche_id))
    handle = tempfile.NamedTemporaryFile(suffix=".pdf", delete=False)
    handle.close()
    output = Path(handle.name)
    try:
        progress = lambda percent, message, detail="": task_update(task_id, 10 + percent * 0.8, message, detail)
        file_tools.render_fiche_preview(root, fiche_id, output, progress=progress)
        # On Windows send_file keeps the path open until the response is closed.
        # Read into memory and release the temp file before returning.
        data = output.read_bytes()
        task_update(task_id, 100, "Aperçu prêt", "")
    except Exception as error:
        task_error(task_id, error)
        output.unlink(missing_ok=True)
        raise
    output.unlink(missing_ok=True)

    response = send_file(
        io.BytesIO(data),
        mimetype="application/pdf",
        as_attachment=download,
        download_name="apercu_fiche.pdf",
    )
    response.headers["Cache-Control"] = "no-store"
    return response


def valid_pdf(path):
    """Reject truncated/partially written PDFs before merging them."""
    try:
        path = Path(path)
        if not path.is_file() or path.stat().st_size < 100:
            return False
        with path.open("rb") as handle:
            return len(PdfReader(handle).pages) > 0
    except Exception:
        return False


def valid_pdf_buffer(buffer):
    """Verify the final merged PDF before sending it to the browser."""
    position = buffer.tell()
    try:
        buffer.seek(0)
        data = buffer.read()
        if not data.startswith(b"%PDF-") or b"%%EOF" not in data[-2048:]:
            return False
        return len(PdfReader(io.BytesIO(data)).pages) > 0
    except Exception:
        return False
    finally:
        buffer.seek(position)


def fiche_date_key(entry, fiche_id):
    """Sort key based on the fiche month/date, with a stable label fallback."""
    label = str((entry or {}).get("xlsx") or fiche_id).casefold()
    text = " ".join(
        str((entry or {}).get(key) or "")
        for key in ("month", "xlsx", "pdf_path", "entity")
    )
    match = re.search(r"(20\d{2})[-_/]?(\d{1,2})", text)
    if match:
        return (match.group(1), int(match.group(2)), label)
    match = re.search(r"(\d{1,2})[-_/](20\d{2})", text)
    if match:
        return (match.group(2), int(match.group(1)), label)
    return ("9999", 99, label)


def merged_group_pdf(root, fiche_ids, task_id=None, order="date_asc"):
    writer = PdfWriter()
    count = 0
    total = max(1, len(fiche_ids))
    task_update(task_id, 3, "Lecture de la sélection", f"{len(fiche_ids)} fiche(s)")
    dated = []
    for fiche_id in fiche_ids:
        if str(fiche_id) == ANOMALY_REPORT_ID:
            entry = anomaly_report_entry(root, generate=True, task_id=task_id)
            dated.append((("0000", 0, "rapport anomalies"), fiche_id, entry))
            continue
        entry = file_tools.fiche_entry(root, fiche_id)
        dated.append((fiche_date_key(entry, fiche_id), fiche_id, entry))
    reverse = order == "date_desc"
    dated.sort(key=lambda item: item[0][2])
    dated.sort(key=lambda item: item[0][:2], reverse=reverse)
    task_update(task_id, 5, "Tri par date", "Du plus ancien au plus récent" if not reverse else "Du plus récent au plus ancien")
    with tempfile.TemporaryDirectory(prefix="fiches_group_") as directory:
        workdir = Path(directory)
        for index, (_key, fiche_id, entry) in enumerate(dated):
            try:
                label = (entry or {}).get("xlsx") or (ANOMALY_REPORT_PDF if (entry or {}).get("report") else str(fiche_id))
                task_update(task_id, 5 + 85 * index / total, "Fusion des fiches", label)
                if entry is None:
                    continue
                source = file_tools.safe_path(root, entry.get("pdf_path") or "")
                if source is not None and valid_pdf(source):
                    try:
                        writer.append(str(source))
                        count += 1
                        continue
                    except Exception as error:
                        app.logger.warning("PDF source illisible, régénération: %s — %s", source, error)
                output = workdir / f"fiche_{index:04d}.pdf"

                def render_progress(percent, message, detail="", index=index):
                    task_update(
                        task_id,
                        5 + 85 * (index + percent / 100.0) / total,
                        message,
                        detail or label,
                    )

                file_tools.render_fiche_preview(root, fiche_id, output, progress=render_progress)
                if not valid_pdf(output):
                    raise ValueError("PDF régénéré illisible.")
                writer.append(str(output))
                count += 1
            except Exception as error:
                app.logger.warning("PDF ignoré lors de la fusion %s: %s", fiche_id, error)
    if not count:
        raise ValueError("Aucun PDF sélectionné.")
    task_update(task_id, 95, "Assemblage du PDF", "")
    buffer = io.BytesIO()
    writer.write(buffer)
    buffer.seek(0)
    if not valid_pdf_buffer(buffer):
        raise ValueError("Le PDF groupé généré est illisible.")
    report_count = sum(1 for _key, fiche_id, _entry in dated if str(fiche_id) == ANOMALY_REPORT_ID)
    detail = f"{count - report_count} fiche(s)"
    if report_count:
        detail += f" + {report_count} rapport(s) d’anomalies"
    task_update(task_id, 100, "PDF groupé prêt", detail)
    return buffer


@app.route("/apercu_fiche/<fiche_id>")
@app.route("/imprimer_fiche/<fiche_id>")
def preview_fiche(fiche_id):
    return temporary_pdf_response(
        OUTPUT_DIR,
        fiche_id,
        request.args.get("download") == "1",
        task_id=request_task_id(),
    )


@app.route("/modifier_fiche/<fiche_id>")
def edit_fiche(fiche_id):
    entry = materialize_current(fiche_id, want_excel=True, want_pdf=False)
    return render_editor(OUTPUT_DIR / entry["xlsx_path"], entry["xlsx_path"])


@app.route("/fichiers/<path:filename>")
@app.route("/files/<path:filename>")
def download(filename):
    path = file_tools.safe_path(OUTPUT_DIR, filename)
    if path is None:
        abort(404)
    if not path.is_file():
        entry = file_tools.fiche_entry(OUTPUT_DIR, filename)
        if entry is None:
            abort(404)
        materialize_current(
            entry["id"],
            want_excel=path.suffix.lower() in (".xlsx", ".xlsm"),
            want_pdf=path.suffix.lower() == ".pdf",
        )
    return send_from_directory(OUTPUT_DIR, filename, as_attachment=True)


@app.route("/generer_pdf/<path:filename>", methods=["POST"])
def generate_pdf(filename):
    task_id = request_task_id()
    task_update(task_id, 5, "Préparation du PDF", filename)
    entry = file_tools.fiche_entry(OUTPUT_DIR, filename)
    pdf_relative = Path(entry["pdf_path"]) if entry else Path("PartB_PDF") / (Path(filename).stem + ".pdf")

    def pdf_progress(percent, message, detail=""):
        task_update(task_id, 15 + percent * 0.75, message, detail)

    try:
        if entry is not None:
            materialize_current(entry["id"], want_excel=False, want_pdf=True, force=request.args.get("force") == "1", task_id=task_id)
        else:
            excel = safe_file(filename)
            if excel.suffix.lower() != ".xlsx":
                abort(400)
            file_tools.regenerate_pdf(excel, OUTPUT_DIR / pdf_relative, progress=pdf_progress)
            task_update(task_id, 90, "Synchronisation de l’historique", "")
            sync_current_archive()
        task_done(task_id, "PDF prêt", str(pdf_relative))
    except Exception as error:
        task_error(task_id, error)
        app.logger.exception("PDF generation failed for %s", filename)
        return jsonify({"status": "error", "error": str(error)}), 400
    return jsonify({"status": "ok", "pdf": str(pdf_relative).replace("\\", "/")})


@app.route("/voir/<path:filename>")
@app.route("/view/<path:filename>")
def view_file(filename):
    path = file_tools.safe_path(OUTPUT_DIR, filename)
    if path is None:
        abort(404)
    if not path.is_file():
        entry = file_tools.fiche_entry(OUTPUT_DIR, filename)
        if entry is None:
            abort(404)
        materialize_current(entry["id"], want_excel=False, want_pdf=True)
    return send_from_directory(OUTPUT_DIR, filename, as_attachment=False)


@app.route("/modifier/<path:filename>")
@app.route("/preview_excel/<path:filename>")
def preview_excel(filename):
    path = file_tools.safe_path(OUTPUT_DIR, filename)
    if path is None:
        abort(404)
    if not path.is_file():
        entry = file_tools.fiche_entry(OUTPUT_DIR, filename)
        if entry is None:
            abort(404)
        materialize_current(entry["id"], want_excel=True, want_pdf=False)
    return render_editor(path, filename)


@app.route("/enregistrer/<path:filename>", methods=["POST"])
@app.route("/save_excel/<path:filename>", methods=["POST"])
def save_excel(filename):
    payload = request.get_json(silent=True) or {}
    task_id = request_task_id()
    task_update(task_id, 5, "Ouverture de la fiche", filename)
    entry = file_tools.fiche_entry(OUTPUT_DIR, filename)
    path = file_tools.safe_path(OUTPUT_DIR, filename)
    if path is None:
        abort(404)
    if not path.is_file():
        if entry is None:
            abort(404)
        materialize_current(entry["id"], want_excel=True, want_pdf=False, task_id=task_id)
    pdf_path = Path(entry["pdf_path"]) if entry else Path("PartB_PDF") / (path.stem + ".pdf")

    def pdf_progress(percent, message, detail=""):
        task_update(task_id, 15 + percent * 0.7, message, detail)

    try:
        if "articles" in payload:
            options, _ = file_tools.articles_from_editor(payload)
            task_update(task_id, 12, "Enregistrement du classeur", "")
            with latex.interactive():
                relative_pdf = file_tools.save_editor_payload(path, payload, output_root=OUTPUT_DIR, progress=pdf_progress)
            if entry is not None:
                file_tools.update_catalog_options(OUTPUT_DIR, entry["id"], options)
            task_update(task_id, 90, "Synchronisation de l’historique", "")
            sync_current_archive()
        else:
            file_tools.save_workbook_edits(path, payload.get("metadata") or {}, payload.get("edits") or {})
            task_update(task_id, 12, "Génération du PDF", "")
            with latex.interactive():
                file_tools.regenerate_pdf(path, OUTPUT_DIR / pdf_path, progress=pdf_progress)
            relative_pdf = str(pdf_path).replace("\\", "/")
            if entry is not None:
                options = file_tools.options_from_metadata(payload.get("metadata") or {})
                if options:
                    file_tools.update_catalog_options(OUTPUT_DIR, entry["id"], options)
            task_update(task_id, 90, "Synchronisation de l’historique", "")
            sync_current_archive()
        task_done(task_id, "Fiche enregistrée", relative_pdf)
    except Exception as error:
        task_error(task_id, error)
        app.logger.exception("Editor save failed for %s", filename)
        return jsonify({"status": "error", "error": str(error)}), 400
    return jsonify({"status": "ok", "pdf": relative_pdf})


def store_preview_pdf(data):
    """Keep a short-lived server-side copy so iframes never depend on blob URLs."""
    token = uuid.uuid4().hex
    now = time.time()
    with PREVIEW_CACHE_LOCK:
        for old_token, (_bytes, stamp) in list(PREVIEW_CACHE.items()):
            if now - stamp > 900:
                PREVIEW_CACHE.pop(old_token, None)
        while len(PREVIEW_CACHE) >= 12:
            old_token, _item = min(PREVIEW_CACHE.items(), key=lambda item: item[1][1])
            PREVIEW_CACHE.pop(old_token, None)
        PREVIEW_CACHE[token] = (bytes(data), now)
    return token


@app.route("/apercu_pdf_temp/<token>")
def apercu_pdf_temp(token):
    with PREVIEW_CACHE_LOCK:
        item = PREVIEW_CACHE.get(str(token))
    if item is None:
        abort(404)
    response = send_file(
        io.BytesIO(item[0]),
        mimetype="application/pdf",
        as_attachment=False,
        download_name="apercu_fiche.pdf",
    )
    response.headers["Cache-Control"] = "no-store"
    return response


@app.route("/apercu_pdf/<path:filename>", methods=["POST"])
def apercu_pdf(filename):
    safe_file(filename)
    payload = request.get_json(silent=True) or {}
    task_id = request_task_id()
    task_update(task_id, 5, "Lecture des modifications", filename)
    handle = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
    handle.close()
    output = Path(handle.name)
    try:
        progress = lambda percent, message, detail="": task_update(task_id, 10 + percent * 0.85, message, detail)
        with latex.interactive():
            file_tools.render_editor_preview(payload, output, progress=progress)
        data = output.read_bytes()
        if not data.startswith(b"%PDF-"):
            raise ValueError("L’aperçu PDF généré est illisible.")
        token = store_preview_pdf(data)
        task_update(task_id, 100, "Aperçu prêt", "")
    except Exception as error:
        task_error(task_id, error)
        output.unlink(missing_ok=True)
        return jsonify({"status": "error", "error": str(error)}), 400
    output.unlink(missing_ok=True)
    return jsonify({"status": "ok", "preview_url": url_for("apercu_pdf_temp", token=token)})


@app.route("/impression/<path:filename>")
@app.route("/print_view/<path:filename>")
def print_view(filename):
    safe_file(filename)
    return redirect(url_for("view_file", filename=filename))


def anomaly_report_state(root):
    """Return current anomaly rows and a signature used to cache the PDF."""
    root = Path(root)
    movements = file_tools.read_movements(root)
    if not movements:
        return None, None, None
    rows = file_tools.anomalies(movements, include_amount=False)
    try:
        reference_key = file_tools.cache_key(engine.reference_path())
    except OSError:
        reference_key = None
    try:
        rules_key = file_tools.cache_key(engine.control_rules_path())
    except OSError:
        rules_key = None
    payload = json.dumps(
        {"rows": rows, "reference": reference_key, "rules": rules_key},
        ensure_ascii=False,
        sort_keys=True,
        default=str,
    )
    signature = hashlib.sha256(payload.encode("utf-8")).hexdigest()
    return rows, signature, root / ANOMALY_REPORT_PDF


def anomaly_report_entry(root, generate=False, force=False, task_id=None):
    """Describe the anomaly report, creating it only when requested."""
    root = Path(root)
    rows, signature, pdf_path = anomaly_report_state(root)
    if rows is None:
        return None
    meta_path = root / ANOMALY_REPORT_META
    meta = file_tools.read_json(meta_path, {}) or {}
    ready = not force and meta.get("signature") == signature and valid_pdf(pdf_path)
    if generate and not ready:

        def progress(percent, message, detail=""):
            task_update(task_id, 5 + float(percent) * 0.85, message, detail)

        with latex.interactive():
            latex.render_anomaly_report(rows, pdf_path, file_tools.LOGO_PATH, progress=progress)
        file_tools.write_json(
            meta_path,
            {
                "signature": signature,
                "rows": len(rows),
                "generated_at": datetime.now().isoformat(timespec="seconds"),
            },
        )
        ready = valid_pdf(pdf_path)
    return {
        "id": ANOMALY_REPORT_ID,
        "entity": "RAPPORT ANOMALIES",
        "category": "CONTROLE",
        "storage_folder": "RAPPORTS",
        "project": f"{len(rows)} anomalie(s)",
        "month": "",
        "xlsx": "",
        "xlsx_path": "",
        "pdf_path": ANOMALY_REPORT_PDF,
        "has_xlsx": True,
        "has_pdf": bool(ready),
        "report": True,
    }


@app.route("/anomalies/rapport", methods=["POST"])
def anomaly_report():
    task_id = request_task_id()
    wants_json = bool(task_id) or request.is_json or request.args.get("json") == "1"
    try:
        force = request.form.get("force") in ("1", "true", "True") or request.args.get("force") == "1"
        entry = anomaly_report_entry(OUTPUT_DIR, generate=True, force=force, task_id=task_id)
        if entry is None:
            raise ValueError("Aucune génération courante n’est disponible.")
        task_done(task_id, "Rapport anomalies prêt", f"{entry['project']}")
    except Exception as error:
        task_error(task_id, error)
        app.logger.exception("Anomaly report generation failed")
        if wants_json:
            return jsonify({"status": "error", "error": str(error) or "Génération impossible."}), 400
        return redirect(url_for("print_queue"))
    if wants_json:
        return jsonify({"status": "ok", "report": entry})
    return redirect(url_for("print_queue"))


@app.route("/file_dattente", methods=["GET", "POST"])
def print_queue():
    all_files = file_tools.library_files(OUTPUT_DIR)
    report_entry = anomaly_report_entry(OUTPUT_DIR)
    files = ([report_entry] if report_entry else []) + list(all_files)
    category = request.args.get("category", "")
    month = request.args.get("month", "")
    year = request.args.get("year", "")
    if request.method == "POST":
        selected = request.form.getlist("selected")
        prepared = []
        for fiche_id in selected:
            if str(fiche_id) == ANOMALY_REPORT_ID:
                continue
            entry = file_tools.fiche_entry(OUTPUT_DIR, fiche_id)
            if entry is None:
                continue
            prepared.append(materialize_current(entry["id"], want_excel=True, want_pdf=True))
        if prepared:
            return redirect(url_for("preview_fiche", fiche_id=prepared[0]["id"]))
        return redirect(url_for("print_queue", category=category, month=month, year=year))
    return render_template(
        "file_attente.html",
        files=files,
        report=report_entry,
        pdf_ready=sum(1 for item in all_files if item.get("has_pdf")),
        files_ready=sum(1 for item in all_files if item.get("has_pdf") and item.get("has_xlsx")),
        missing_files=sum(1 for item in all_files if not item.get("has_pdf") or not item.get("has_xlsx")),
        active_category=category,
        active_month=month,
        active_year=year,
        active_categories=[value for value in category.split(",") if value],
        active_months=[value for value in month.split(",") if value],
        active_years=[value for value in year.split(",") if value],
        **file_filter_options(all_files),
    )


@app.route("/imprimer_pdf_groupe", methods=["POST"])
def print_group_pdf():
    selected = request.form.getlist("selected")
    task_id = request_task_id()
    wants_json = bool(task_id) or request.is_json or request.args.get("json") == "1"
    if not selected:
        if wants_json:
            return jsonify({"error": "Sélectionnez au moins une fiche."}), 400
        return redirect(url_for("print_queue"))
    try:
        buffer = merged_group_pdf(OUTPUT_DIR, selected, task_id=task_id, order=request.form.get("order"))
        task_done(task_id, "PDF groupé prêt")
    except Exception as error:
        task_error(task_id, error)
        app.logger.exception("Group PDF generation failed")
        if wants_json:
            return jsonify({"error": str(error) or "Fusion impossible."}), 400
        return redirect(url_for("print_queue"))
    response = send_file(
        buffer,
        mimetype="application/pdf",
        as_attachment=request.args.get("download") == "1",
        download_name="Fiches_Alg_Telecom_groupees.pdf",
    )
    response.headers["Cache-Control"] = "no-store"
    return response


@app.route("/choisir_dossier")
def choisir_dossier():
    # Kept for compatibility only. The browser now uses /api/dirs (no blocking OS dialog).
    return jsonify({"folder": "", "error": "Utilisez le sélecteur de dossier intégré."}), 400


@app.route("/api/dirs")
def api_dirs():
    raw = str(request.args.get("path") or "").strip()
    try:
        if not raw:
            if sys.platform == "win32":
                entries = [{"name": drive, "path": drive} for drive in (f"{letter}:\\" for letter in "ABCDEFGHIJKLMNOPQRSTUVWXYZ") if Path(drive).is_dir()]
            else:
                start = Path.home()
                entries = [{"name": start.name or str(start), "path": str(start)}]
            return jsonify({"path": "", "parent": "", "dirs": entries})

        folder = Path(raw).expanduser()
        if not folder.is_dir():
            return jsonify({"error": "Dossier introuvable."}), 400
        entries = []
        for child in folder.iterdir():
            try:
                if child.is_dir():
                    entries.append({"name": child.name, "path": str(child)})
            except OSError:
                continue
        entries.sort(key=lambda item: item["name"].lower())
        parent = str(folder.parent) if folder.parent != folder else ""
        return jsonify({"path": str(folder), "parent": parent, "dirs": entries})
    except Exception as error:
        return jsonify({"error": str(error)}), 400


@app.route("/exporter_tout", methods=["POST"])
def exporter_tout():
    payload = request.get_json(silent=True) or request.form.to_dict()
    task_id = request_task_id()
    task_update(task_id, 5, "Préparation de l’export", "")
    try:
        folder = resolve_export_folder(payload.get("folder"))
        category = str(payload.get("category") or "")
        month = str(payload.get("month") or "")
        files = file_tools.library_files(OUTPUT_DIR)
        if category or month:
            files = filter_library_files(files, category, month)
        selected_ids = {item.get("id") for item in files if item.get("id")}
        include_excel = payload.get("include_excel", True) not in (False, 0, "0", "false", "False", "off", "no")
        total = max(1, len(selected_ids))
        for index, fiche_id in enumerate(sorted(selected_ids), 1):
            task_update(task_id, 5 + 55 * index / total, "Génération des fichiers manquants", str(fiche_id))
            materialize_current(fiche_id, want_excel=include_excel, want_pdf=True, sync=False)
        task_update(task_id, 62, "Synchronisation de l’historique", "")
        sync_current_archive()
        refresh_job_files(OUTPUT_DIR)
        files = [item for item in file_tools.library_files(OUTPUT_DIR) if item.get("id") in selected_ids]
        copied = copy_grouped_export(
            folder,
            files,
            progress=lambda done, count, name: task_update(task_id, 65 + 30 * done / max(1, count), "Copie des fichiers", name),
        )
        task_done(task_id, "Export terminé", f"{len(copied)} fichier(s)")
    except Exception as error:
        task_error(task_id, error)
        return jsonify({"status": "error", "error": str(error)}), 400
    return jsonify({"status": "ok", "folder": str(folder), "copied": copied})


@app.route("/copier", methods=["POST"])
def copier_fichiers():
    payload = request.get_json(silent=True) or request.form.to_dict()
    task_id = request_task_id()
    task_update(task_id, 5, "Préparation de la copie", "")
    try:
        folder = resolve_export_folder(payload.get("folder"))
        filenames = payload.get("files") or []
        if isinstance(filenames, str):
            filenames = [filenames]
        selected_paths = {str(filename).replace("\\", "/").strip("/") for filename in filenames}
        selected_names = {Path(path).name for path in selected_paths}
        selected_entries = [
            item
            for item in file_tools.library_files(OUTPUT_DIR)
            if any(
                str(item.get(key) or "").replace("\\", "/").strip("/") in selected_paths
                or Path(item.get(key) or "").name in selected_names
                for key in ("xlsx_path", "pdf_path")
            )
        ]
        selected_ids = {item.get("id") for item in selected_entries if item.get("id")}
        total = max(1, len(selected_ids))
        for index, fiche_id in enumerate(sorted(selected_ids), 1):
            task_update(task_id, 5 + 55 * index / total, "Génération des fichiers manquants", str(fiche_id))
            materialize_current(fiche_id, want_excel=True, want_pdf=True, sync=False)
        task_update(task_id, 62, "Synchronisation de l’historique", "")
        sync_current_archive()
        refresh_job_files(OUTPUT_DIR)
        files = [item for item in file_tools.library_files(OUTPUT_DIR) if item.get("id") in selected_ids]
        copied = copy_grouped_export(
            folder,
            files,
            progress=lambda done, count, name: task_update(task_id, 65 + 30 * done / max(1, count), "Copie des fichiers", name),
        )
        task_done(task_id, "Copie terminée", f"{len(copied)} fichier(s)")
    except Exception as error:
        task_error(task_id, error)
        return jsonify({"status": "error", "error": str(error)}), 400
    return jsonify({"status": "ok", "folder": str(folder), "copied": copied})


# The enterprise audit is expensive (several thousand movements). It is warmed
# in a background thread and cached by source/reference signature so page
# navigation stays instant even on the first visit.
_ANALYSIS_CACHE = {}
_ANALYSIS_LOCK = threading.Lock()
_ANALYSIS_WARMING = False


def _analysis_signature():
    movements_path = OUTPUT_DIR / "movements.json"
    if movements_path.is_file():
        source_key = file_tools.cache_key(movements_path)
    elif DEFAULT_SOURCE.is_file():
        source_key = file_tools.cache_key(DEFAULT_SOURCE)
    else:
        source_key = (str(movements_path), None, None)
    references = tuple(
        file_tools.cache_key(path)
        for path in (engine.reference_path(), engine.editable_reference_path(), engine.control_rules_path())
    )
    return source_key, references


def _load_analysis_movements():
    movements = file_tools.read_movements(OUTPUT_DIR)
    if not movements and DEFAULT_SOURCE.is_file():
        movements = engine.load_source(path=DEFAULT_SOURCE)
    return movements or []


def _analysis_movements():
    signature = _analysis_signature()
    with _ANALYSIS_LOCK:
        cached = _ANALYSIS_CACHE.get(signature)
    if cached and cached.get("ready"):
        return cached.get("movements") or []
    return _load_analysis_movements()


def _invalidate_analysis_cache():
    with _ANALYSIS_LOCK:
        _ANALYSIS_CACHE.clear()


def _warm_analysis(signature=None):
    global _ANALYSIS_WARMING
    signature = signature or _analysis_signature()
    with _ANALYSIS_LOCK:
        if _ANALYSIS_WARMING:
            return
        _ANALYSIS_WARMING = True

    def worker():
        global _ANALYSIS_WARMING
        try:
            movements = _load_analysis_movements()
            # Every detected ETP is accepted automatically; unknown companies
            # must never appear as anomalies or similarity suggestions.
            _auto_accept_detected_entities(movements, invalidate=False)
            rows = engine.load_reference()
            analysis = engine.enterprise_analysis(movements, rows)
            payload = {"ready": True, "analysis": analysis, "movements": movements, "error": ""}
            final_signature = _analysis_signature()
        except Exception as error:
            payload = {"ready": False, "analysis": [], "movements": [], "error": str(error)}
            final_signature = signature
        with _ANALYSIS_LOCK:
            _ANALYSIS_CACHE[signature] = payload
            if final_signature != signature:
                _ANALYSIS_CACHE[final_signature] = payload
            _ANALYSIS_WARMING = False

    threading.Thread(target=worker, name="analyse-entreprises", daemon=True).start()


def _analysis_snapshot():
    signature = _analysis_signature()
    with _ANALYSIS_LOCK:
        cached = _ANALYSIS_CACHE.get(signature)
        warming = _ANALYSIS_WARMING
    if cached is not None:
        return cached
    if not warming:
        _warm_analysis(signature)
    return {"ready": False, "analysis": [], "movements": [], "error": ""}


def _auto_accept_detected_entities(movements, invalidate=True):
    """Accept every detected ETP so unknown companies never become anomalies."""
    seen = {}
    for movement in movements or []:
        if movement.get("kind") != "enterprise":
            continue
        entity = fg.as_text(movement.get("entity")).partition("||")[0].strip()
        if not entity or engine.is_internal_entity(entity):
            continue
        key = engine.normalize_entity(entity)
        if key and key not in seen:
            seen[key] = {
                "entity": entity,
                "internal": False,
                "project_labels": fg.as_text(movement.get("description")).strip()[:120],
            }
    if not seen:
        return []
    rows, added = engine.accept_all_entities(seen.values(), engine.load_reference())
    if added:
        engine.save_reference(rows)
        file_tools.clear_all_caches()
        if invalidate:
            _invalidate_analysis_cache()
    return added


def _regroup_after_reference_change():
    if not _analysis_movements() or any_job_running():
        return False
    with JOBS_LOCK:
        want_excel = any(bool(job.get("want_excel")) for job in JOBS.values())
    start_rules_job(want_excel=want_excel)
    return True


@app.route("/analyse_entreprises")
@app.route("/referentiel")
def referentiel():
    rows = engine.load_reference()
    snapshot = _analysis_snapshot()
    return render_template(
        "referentiel.html",
        rows=rows,
        fields=engine.REFERENCE_FIELDS,
        reference_path=str(engine.reference_path()),
        local_path=str(engine.editable_reference_path()),
        has_local_copy=engine.editable_reference_path().is_file(),
        analysis=snapshot["analysis"],
        analysis_ready=snapshot["ready"],
        analysis_error=snapshot["error"],
        analysis_running=any_job_running(),
    )


@app.route("/api/analyse_entreprises")
def api_analyse_entreprises():
    snapshot = _analysis_snapshot()
    return jsonify(
        {
            "ready": bool(snapshot["ready"]),
            "error": snapshot["error"],
            "count": len(snapshot["analysis"]),
        }
    )


@app.route("/referentiel/enregistrer", methods=["POST"])
def referentiel_save():
    payload = request.get_json(silent=True) or {}
    submitted = payload.get("rows")
    if not isinstance(submitted, list):
        return jsonify({"error": "Format de référentiel invalide."}), 400
    before = [
        {field: str((row or {}).get(field, "") or "").strip() for field in engine.REFERENCE_FIELDS}
        for row in engine.load_reference()
    ]
    submitted_rows = []
    for item in submitted:
        if not isinstance(item, dict):
            continue
        row = {field: str(item.get(field, "") or "").strip() for field in engine.REFERENCE_FIELDS}
        original = str(item.get("_original", "") or "").strip()
        if not any(row.values()) and not original:
            continue
        if original:
            row["_original"] = original
        submitted_rows.append(row)
    rows, aliases, merges = engine.reconcile_reference_rows(before, submitted_rows)
    rows = [{field: row.get(field, "") for field in engine.REFERENCE_FIELDS} for row in rows]
    if aliases:
        engine.add_entity_aliases(aliases)
    target = engine.save_reference(rows)
    file_tools.clear_all_caches()
    _invalidate_analysis_cache()
    changed = before != rows or bool(aliases)
    regrouped = _regroup_after_reference_change() if changed else False
    detail = f"{len(merges)} ETP fusionné(s)." if merges else "Modifications enregistrées."
    return jsonify(
        {
            "status": "ok",
            "count": len(rows),
            "path": str(target),
            "merges": merges,
            "regrouped": regrouped,
            "message": (
                f"{detail} Regroupement des ETP relancé." if regrouped else detail
            ),
        }
    )


@app.route("/referentiel/accepter", methods=["POST"])
def referentiel_accept():
    payload = request.get_json(silent=True) or {}
    entity = str(payload.get("entity") or "").strip()
    if not entity or engine.is_internal_entity(entity):
        return jsonify({"error": "Entreprise invalide."}), 400
    rows = engine.load_reference()
    normalized = engine.normalize_entity(entity)
    if any(engine.normalize_entity(row.get("Nom ETP", "")) == normalized for row in rows):
        return jsonify({"status": "ok", "existing": True, "regrouped": False})
    project = str(payload.get("project") or "").strip()[:180]
    rows.append(
        {
            "Nom ETP": entity,
            "Intitulé Projet": project,
            **{field: "" for field in engine.REFERENCE_FIELDS if field not in ("Nom ETP", "Intitulé Projet")},
        }
    )
    target = engine.save_reference(rows)
    file_tools.clear_all_caches()
    _invalidate_analysis_cache()
    regrouped = _regroup_after_reference_change()
    return jsonify(
        {
            "status": "ok",
            "existing": False,
            "regrouped": regrouped,
            "message": (
                "ETP ajouté au référentiel — regroupement des fiches relancé."
                if regrouped
                else "ETP ajouté au référentiel. Regroupement dès qu’aucune tâche n’est en cours."
            ),
        }
    )


@app.route("/referentiel/accepter-tout", methods=["POST"])
def referentiel_accept_all():
    snapshot = _analysis_snapshot()
    analysis = snapshot.get("analysis") or []
    if not analysis and snapshot.get("ready"):
        return jsonify({"status": "ok", "added": [], "message": "Aucune entreprise à accepter."})
    rows, added = engine.accept_all_entities(analysis, engine.load_reference())
    if not added:
        return jsonify({"status": "ok", "added": [], "message": "Toutes les entreprises sont déjà acceptées."})
    target = engine.save_reference(rows)
    file_tools.clear_all_caches()
    _invalidate_analysis_cache()
    regrouped = _regroup_after_reference_change()
    return jsonify(
        {
            "status": "ok",
            "added": added,
            "regrouped": regrouped,
            "message": (
                f"{len(added)} entreprise(s) acceptée(s) — regroupement relancé."
                if regrouped
                else f"{len(added)} entreprise(s) acceptée(s). Regroupement dès qu’aucune tâche n’est en cours."
            ),
        }
    )


def _movement_etp_keys(movement):
    return (
        fg.as_text(movement.get("group")).partition("||")[0],
        fg.as_text(movement.get("entity")),
        fg.as_text(movement.get("original_entity")),
    )


def _group_movements_by_etp(movements):
    grouped = defaultdict(list)
    for movement in movements or []:
        if movement.get("kind") != "enterprise":
            continue
        for value in _movement_etp_keys(movement):
            key = engine.normalize_entity(value)
            if key:
                grouped[key].append(movement)
                break
    return grouped


def _etp_details(entity, movements_by_etp, year=None, references=None, rules=None, caches=None):
    """Build the full project/month/movement drill-down for one ETP.

    ``caches`` may hold ``titles`` and ``official`` dictionaries shared by the
    all-ETP report; the expensive reference matching is then done once per
    distinct movement/ETP instead of once per report section.
    """
    normalized = engine.normalize_entity(entity)
    references = references if references is not None else engine.load_reference()
    rules = rules if rules is not None else engine.load_control_rules()
    caches = caches or {}
    title_cache = caches.setdefault("titles", {})
    official_cache = caches.setdefault("official", {})
    every = movements_by_etp.get(normalized, [])
    month_of = {id(item): engine.movement_month(item) for item in every}
    years = sorted({month[:4] for month in month_of.values() if month != "SANS_MOIS"})
    selected = [
        item for item in every
        if not year or month_of[id(item)][:4] == year
    ]
    if normalized in official_cache:
        official = official_cache[normalized]
    else:
        official = engine.match_reference(entity, references=references) or {}
        official_cache[normalized] = official
    merged_from = sorted(
        source for source, replacement in rules["aliases"].items()
        if engine.normalize_entity(replacement) == normalized and engine.normalize_entity(source) != normalized
    )
    grouped = {}
    for movement in selected:
        title_key = (
            fg.as_text(movement.get("entity")),
            fg.as_text(movement.get("group")),
            fg.as_text(movement.get("description")),
            fg.as_text(movement.get("ref")),
            fg.as_text(movement.get("type")),
        )
        if title_key not in title_cache:
            title_cache[title_key] = engine.project_title(movement, references)
        project = title_cache[title_key]
        category = engine.normalize_category(engine.classify_movement(movement))
        month = month_of[id(movement)]
        key = (project, category, month)
        group = grouped.setdefault(
            key,
            {
                "project": project,
                "category": category,
                "month": month,
                "lines": 0,
                "sorties": 0,
                "reintegrations": 0,
                "articles": set(),
                "amount": 0.0,
                "movements": [],
            },
        )
        group["lines"] += 1
        movement_type = fg.as_text(movement.get("type")).lower()
        if "sortie" in movement_type:
            group["sorties"] += 1
        if "reintegration" in movement_type or "reversement" in movement_type:
            group["reintegrations"] += 1
        article = fg.as_text(movement.get("article")).strip()
        if article:
            group["articles"].add(article)
        quantity = fg.as_float(movement.get("quantity")) or 0.0
        price = fg.as_float(movement.get("price")) or 0.0
        amount = quantity * price
        group["amount"] += amount
        group["movements"].append(
            {
                "date": fg.as_text(movement.get("date")),
                "created": fg.as_text(movement.get("created")),
                "type": fg.as_text(movement.get("type")),
                "num_bs": fg.as_text(movement.get("num_bs")),
                "ref": fg.as_text(movement.get("ref")),
                "description": fg.as_text(movement.get("description")),
                "article": article,
                "designation": fg.as_text(movement.get("designation")),
                "quantity": quantity,
                "price": price,
                "amount": amount,
                "original": fg.as_text(movement.get("original_entity")),
            }
        )
    projects = []
    for group in grouped.values():
        group["articles"] = len(group["articles"])
        group["movements"].sort(key=lambda row: (row["date"], row["num_bs"], row["article"]))
        projects.append(group)
    projects.sort(key=lambda row: (row["month"], row["project"], row["category"]))

    # Build the small summary from the groups already computed. Calling
    # enterprise_analysis once per ETP made the all-ETP report unusably slow.
    project_counts = Counter()
    category_counts = Counter()
    article_total = 0
    for group in projects:
        project_counts[group["project"]] += group["lines"]
        category_counts[group["category"]] += group["lines"]
        article_total += group["articles"]
    official_name = fg.as_text(official.get("Nom ETP")).strip()
    summary = {
        "entity": entity,
        "official_name": official_name,
        "status": "Référencé" if official_name else "Nouveau / à corriger",
        "internal": False,
        "lines": len(selected),
        "projects": len({group["project"] for group in projects}),
        "project_labels": ", ".join(name for name, _count in project_counts.most_common(3)),
        "months": len({group["month"] for group in projects}),
        "month_labels": ", ".join(sorted({group["month"] for group in projects})[-3:]),
        "categories": ", ".join(
            f"{name} ({count})" for name, count in category_counts.most_common(3)
        ),
        "sorties": sum(group["sorties"] for group in projects),
        "sortie_articles": article_total,
        "reintegrations": sum(group["reintegrations"] for group in projects),
    }
    return {
        "entity": entity,
        "official": official,
        "summary": summary,
        "merged_from": merged_from,
        "projects": projects,
        "total_lines": len(selected),
        "total_amount": sum(group["amount"] for group in projects),
        "years": years,
    }


def _available_years(movements_by_etp):
    return sorted(
        {
            month[:4]
            for rows in (movements_by_etp or {}).values()
            for month in (engine.movement_month(item) for item in rows)
            if month != "SANS_MOIS"
        }
    )


def _report_year(requested, snapshot, movements_by_etp=None):
    requested = str(requested or "").strip()
    if requested.lower() in {"all", "tous", "toutes"}:
        return ""
    if re.fullmatch(r"20\d{2}", requested):
        return requested
    movements = (snapshot or {}).get("movements") or []
    source = movements_by_etp or _group_movements_by_etp(movements)
    years = _available_years(source)
    return years[-1] if years else ""


@app.route("/analyse_entreprises/rapport")
def analyse_entreprises_rapport():
    """One printable annual report covering every ETP."""
    snapshot = _analysis_snapshot()
    movements = snapshot.get("movements") or _load_analysis_movements()
    by_etp = _group_movements_by_etp(movements)
    year = _report_year(request.args.get("year"), snapshot, by_etp)
    references = engine.load_reference()
    rules = engine.load_control_rules()
    entities = [
        item["entity"] for item in snapshot.get("analysis") or []
        if not item.get("internal")
    ]
    if not entities:
        entities = [
            name for name in by_etp
            if name and not engine.is_internal_entity(name)
        ]
    caches = {"titles": {}, "official": {}}
    reports = [
        _etp_details(entity, by_etp, year, references, rules, caches)
        for entity in entities
    ]
    reports = [item for item in reports if item["total_lines"]]
    return render_template(
        "etp_report_all.html",
        reports=reports,
        year=year or "Toutes les années",
        years=_available_years(by_etp),
        generated_at=datetime.now().strftime("%d/%m/%Y %H:%M"),
    )


@app.route("/analyse_entreprises/<path:entity_name>/rapport")
@app.route("/referentiel/etp/<path:entity_name>/rapport")
def analyse_entreprise_rapport(entity_name):
    """Printable annual report for one ETP."""
    snapshot = _analysis_snapshot()
    movements = snapshot.get("movements") or _load_analysis_movements()
    by_etp = _group_movements_by_etp(movements)
    year = _report_year(request.args.get("year"), snapshot, by_etp)
    data = _etp_details(entity_name, by_etp, year)
    return render_template(
        "etp_report.html",
        year=year or "Toutes les années",
        generated_at=datetime.now().strftime("%d/%m/%Y %H:%M"),
        **data,
    )


@app.route("/analyse_entreprises/<path:entity_name>")
@app.route("/referentiel/etp/<path:entity_name>")
def analyse_entreprise_detail(entity_name):
    """Full drill-down for one detected enterprise: projects, months and lines."""
    snapshot = _analysis_snapshot()
    movements = snapshot.get("movements") or _load_analysis_movements()
    by_etp = _group_movements_by_etp(movements)
    year = request.args.get("year") or ""
    data = _etp_details(entity_name, by_etp, year or None)
    data["analysis_ready"] = bool(snapshot.get("ready"))
    return render_template("etp_detail.html", **data)


@app.route("/referentiel/reinitialiser", methods=["POST"])
def referentiel_reset():
    target = engine.save_reference(engine.load_reference(engine.REFERENCE_PATH))
    file_tools.clear_all_caches()
    _invalidate_analysis_cache()
    _regroup_after_reference_change()
    return redirect(url_for("referentiel"))


@app.route("/referentiel/exporter")
def referentiel_export():
    path = engine.reference_path()
    if not path.is_file():
        abort(404)
    return send_file(
        io.BytesIO(path.read_bytes()),
        mimetype="text/csv; charset=utf-8",
        as_attachment=True,
        download_name="Fournisseurs_Ref.csv",
    )


@app.route("/controle")
def controle_current():
    generation_id = current_generation_id()
    if not generation_id:
        return render_template("controle_vide.html")
    return redirect(url_for("controle", job_id=generation_id))


@app.route("/controle/<job_id>")
def controle(job_id):
    job = finished_job(job_id)
    if job is None:
        return redirect("/")
    movements = job.get("movements") or []
    root = Path(job.get("root") or OUTPUT_DIR)
    is_current = root.resolve() == OUTPUT_DIR.resolve()
    files = job_files(job)
    by_entity = {}
    for item in files:
        entity = str(item.get("entity") or "")
        fiche_id = item.get("id", "")
        for key in (entity, engine.normalize_entity(entity), Path(item.get("xlsx_path") or "").stem):
            if key and key not in by_entity:
                by_entity[key] = fiche_id
    rows = file_tools.anomalies(movements)
    for row in rows:
        entity = str(row.get("entity") or "")
        fiche_id = ""
        if is_current:
            fiche_id = by_entity.get(entity) or by_entity.get(engine.normalize_entity(entity)) or ""
        row["fiche_id"] = fiche_id
        row["generation_id"] = "" if is_current else job_id
    return render_template(
        "controle.html",
        job_id=job_id,
        recap=file_tools.recap(movements, root),
        anomalies=rows,
    )


@app.route("/controle/<job_id>/anomalie/fast-fix", methods=["POST"])
def anomaly_fast_fix(job_id):
    task_id = request_task_id()
    payload = request.get_json(silent=True) or {}
    entity = str(payload.get("entity") or request.form.get("entity") or "").strip()
    replacement = str(
        payload.get("replacement")
        or payload.get("name")
        or request.form.get("replacement")
        or request.form.get("name")
        or ""
    ).strip()
    if not entity or not replacement:
        message = "Nom source et nom corrigé sont obligatoires."
        task_error(task_id, message)
        return jsonify({"status": "error", "error": message}), 400
    try:
        task_update(task_id, 5, "Application du Fast Fix", replacement)
        engine.set_entity_alias(entity, replacement)
        file_tools.clear_all_caches()
        _invalidate_analysis_cache()
        new_job = start_rules_job()
        task_done(task_id, "Correction appliquée", f"{entity} → {replacement}")
    except Exception as error:
        task_error(task_id, error)
        app.logger.exception("Fast Fix failed")
        return jsonify({"status": "error", "error": str(error)}), 400
    redirect_url = url_for("traitements", job=new_job)
    if request.is_json or request.args.get("json") == "1":
        return jsonify({"status": "ok", "job_id": new_job, "redirect": redirect_url})
    return redirect(redirect_url)


@app.route("/controle/<job_id>/anomalie/oublier", methods=["POST"])
def anomaly_forget(job_id):
    task_id = request_task_id()
    payload = request.get_json(silent=True) or {}
    key = str(payload.get("key") or request.form.get("key") or "").strip()
    if not key:
        message = "Clé d’anomalie manquante."
        task_error(task_id, message)
        return jsonify({"status": "error", "error": message}), 400
    try:
        metadata = {
            "entity": str(payload.get("entity") or request.form.get("entity") or "").strip(),
            "missing": str(payload.get("missing") or request.form.get("missing") or "").strip(),
            "details": str(payload.get("details") or request.form.get("details") or "").strip(),
            "job_id": job_id,
        }
        engine.forget_anomaly(key, metadata)
        file_tools.clear_all_caches()
        task_done(task_id, "Anomalie oubliée", metadata["entity"] or key)
    except Exception as error:
        task_error(task_id, error)
        app.logger.exception("Forget anomaly failed")
        return jsonify({"status": "error", "error": str(error)}), 400
    redirect_url = url_for("controle", job_id=job_id)
    if request.is_json or request.args.get("json") == "1":
        return jsonify({"status": "ok", "redirect": redirect_url})
    return redirect(redirect_url)


@app.route("/export")
def export_page():
    files = file_tools.library_files(OUTPUT_DIR)
    return render_template(
        "export.html",
        total=len(files),
        excel_count=sum(1 for item in files if item.get("has_xlsx")),
        pdf_count=sum(1 for item in files if item.get("has_pdf")),
    )


@app.route("/regles")
def regles():
    return render_template(
        "regles.html",
        section_display=engine.SECTION_DISPLAY,
        threshold_label=engine.HUGE_AMOUNT_LABEL,
        categories=("ODN", "RACCORDEMENT_ABONNE", "CMP", engine.SECTION_CATEGORY),
    )


@app.route("/api/export_files")
def api_export_files():
    keys = ("id", "entity", "category", "storage_folder", "month", "project", "xlsx", "xlsx_path", "pdf_path", "has_xlsx", "has_pdf")
    files = file_tools.library_files(OUTPUT_DIR)
    return jsonify({"files": [{key: item.get(key, "") for key in keys} for item in files]})


@app.route("/export/run", methods=["POST"])
def export_run():
    task_id = request_task_id()
    grouping = request.form.get("grouping", "category_month")
    if grouping not in ("month", "category", "category_month"):
        return jsonify({"status": "error", "error": "Regroupement inconnu."}), 400
    include_excel = request.form.get("include_excel", "1") not in ("0", "false", "off", "no")
    mode = request.form.get("mode", "zip")
    raw_selected = request.form.get("selected")
    selected_ids = None
    if raw_selected is not None:
        selected_ids = {part.strip() for part in raw_selected.split(",") if part.strip()}

    task_update(task_id, 5, "Lecture du catalogue", "")
    try:
        all_files = file_tools.library_files(OUTPUT_DIR)
        if selected_ids is None:
            selected = all_files
        else:
            selected = [item for item in all_files if item.get("id") in selected_ids]
        if not selected:
            raise ValueError("Sélectionnez au moins une fiche.")

        missing = [item for item in selected if not item.get("has_xlsx") or not item.get("has_pdf")]
        missing_total = max(1, len(missing))
        for index, item in enumerate(missing, 1):
            task_update(
                task_id,
                5 + 55 * index / missing_total,
                "Génération des fichiers manquants",
                item.get("xlsx") or str(item.get("id") or ""),
            )
            try:
                materialize_current(item["id"], want_excel=True, want_pdf=True, sync=False)
            except Exception as error:
                app.logger.warning("Export: fiche %s non régénérée: %s", item.get("id"), error)

        task_update(task_id, 62, "Actualisation du catalogue", "")
        all_files = file_tools.library_files(OUTPUT_DIR)
        selected = [item for item in all_files if selected_ids is None or item.get("id") in selected_ids]

        def file_progress(done, count, name):
            task_update(task_id, 65 + 30 * done / max(1, count), "Copie des fichiers" if mode == "folder" else "Création du ZIP", name)

        if mode == "folder":
            folder = resolve_export_folder(request.form.get("folder"))
            copied = copy_export_files(folder, selected, grouping, include_excel, progress=file_progress)
            if not copied:
                raise ValueError("Aucun fichier disponible pour cet export.")
            task_done(task_id, "Export terminé", f"{len(copied)} fichier(s)")
            return jsonify({"status": "ok", "folder": str(folder), "copied": len(copied)})

        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
            count = write_export_zip(archive, selected, grouping, include_excel, progress=file_progress)
        if not count:
            raise ValueError("Aucun fichier disponible pour cet export.")
        buffer.seek(0)
        task_done(task_id, "ZIP prêt", f"{count} fichier(s)")
        return send_file(
            buffer,
            mimetype="application/zip",
            as_attachment=True,
            download_name=f"fiches_export_{grouping}.zip",
        )
    except Exception as error:
        task_error(task_id, error)
        return jsonify({"status": "error", "error": str(error)}), 400


@app.route("/pack")
def pack_current():
    generation_id = current_generation_id()
    if not generation_id:
        return redirect("/")
    return redirect(url_for("pack", job_id=generation_id))


@app.route("/pack/<job_id>")
def pack(job_id):
    job = finished_job(job_id)
    if job is None:
        return redirect("/")
    task_id = request_task_id()
    task_update(task_id, 5, "Préparation du pack", "")
    files = job_files(job)
    total = max(1, len(files))
    try:
        for index, item in enumerate(files, 1):
            if not item.get("id"):
                continue
            task_update(task_id, 5 + 70 * index / total, "Génération des fichiers manquants", item.get("xlsx") or str(item["id"]))
            materialize_current(item["id"], want_excel=True, want_pdf=True, sync=False)
        task_update(task_id, 80, "Synchronisation de l’historique", "")
        sync_current_archive()
        refresh_job_files(OUTPUT_DIR)
        task_update(task_id, 90, "Création du ZIP", "")
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_STORED) as archive:
            write_grouped_zip(archive, file_tools.library_files(OUTPUT_DIR))
        buffer.seek(0)
        task_done(task_id, "Pack prêt", "")
        return send_file(
            buffer,
            mimetype="application/zip",
            as_attachment=True,
            download_name="fiches_partb.zip",
        )
    except Exception as error:
        task_error(task_id, error)
        raise


restore_jobs()
_warm_analysis()


if __name__ == "__main__":
    # Pages must remain reachable while a generation or an audit is running.
    app.run(host="127.0.0.1", port=5000, debug=False, use_reloader=False, threaded=True)
