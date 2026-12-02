import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
import threading
from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

import columns
import fiche_generator as fg
import invoice_engine as engine
import latex_generator as latex
import partb_generator as partb

METADATA_KEYS = {
    10: "dot",
    11: "period",
    12: "number",
    13: "title",
    14: "code",
    15: "launch_date",
    16: "other_note",
}
METADATA_LABELS = {
    10: "DOT",
    11: "PERIODE (MM/AAAA)",
    12: "N° (*)",
    13: "Intitulé du projet",
    14: "Code action projet",
    15: "Date de lancement du projet",
    16: "Note interne",
}
CELL_RE = re.compile(r"^([A-Z]{1,2})(\d+)$")
NUMBER_RE = re.compile(r"^-?\d+(?:[.,]\d+)?$")

CACHE_LOCK = threading.Lock()
CATALOG_CACHE = {}
MOVEMENT_CACHE = {}
GROUP_CACHE = {}
MANIFEST_CACHE = {}
ANOMALY_CACHE = {}


def cache_key(path):
    path = Path(path)
    try:
        stat = path.stat()
        return (str(path.resolve()), stat.st_mtime_ns, stat.st_size)
    except OSError:
        return (str(path.resolve()), None, None)


def clear_cache_for(path):
    name = Path(path).name
    with CACHE_LOCK:
        if name == "catalog.json":
            CATALOG_CACHE.clear()
        elif name == "movements.json":
            MOVEMENT_CACHE.clear()
            GROUP_CACHE.clear()
        elif name == "manifest.json":
            MANIFEST_CACHE.clear()
        elif name in (Path(engine.REFERENCE_PATH).name, Path(engine.CONTROL_RULES_FILE).name):
            ANOMALY_CACHE.clear()


def clear_all_caches():
    with CACHE_LOCK:
        CATALOG_CACHE.clear()
        MOVEMENT_CACHE.clear()
        GROUP_CACHE.clear()
        MANIFEST_CACHE.clear()
        ANOMALY_CACHE.clear()


def resource_dir():
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))


LOGO_PATH = resource_dir() / "static" / "algerie_telecom.png"


def safe_path(root, filename):
    root = Path(root).resolve()
    path = (root / filename).resolve()
    if root != path and root not in path.parents:
        return None
    return path


def read_json(path, default=None):
    path = Path(path)
    if not path.is_file():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return default


def write_json(path, payload):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(json.dumps(payload, ensure_ascii=False, default=str, indent=2), encoding="utf-8")
    temporary.replace(path)
    clear_cache_for(path)
    return path


def read_catalog(root):
    path = Path(root) / "catalog.json"
    key = cache_key(path)
    with CACHE_LOCK:
        cached = CATALOG_CACHE.get(key)
    if isinstance(cached, list):
        return [dict(entry) for entry in cached if isinstance(entry, dict)]
    data = read_json(path)
    if not isinstance(data, dict):
        return None
    entries = data.get("files")
    if not isinstance(entries, list):
        return None
    with CACHE_LOCK:
        CATALOG_CACHE[key] = [dict(entry) for entry in entries if isinstance(entry, dict)]
    return entries


def write_catalog(root, entries, movements=None):
    root = Path(root)
    root.mkdir(parents=True, exist_ok=True)
    write_json(root / "catalog.json", {"schema": 2, "files": entries})
    if movements is not None:
        write_json(root / "movements.json", movements)
    return root / "catalog.json"


def read_movements(root):
    path = Path(root) / "movements.json"
    key = cache_key(path)
    with CACHE_LOCK:
        cached = MOVEMENT_CACHE.get(key)
    if isinstance(cached, list):
        return [dict(item) for item in cached if isinstance(item, dict)]
    data = read_json(path)
    if not isinstance(data, list):
        return []
    entries = [dict(item) for item in data if isinstance(item, dict)]
    with CACHE_LOCK:
        MOVEMENT_CACHE[key] = [dict(item) for item in entries]
    return entries


def cached_partb_groups(root):
    source = Path(root) / "movements.json"
    key = cache_key(source)
    with CACHE_LOCK:
        cached = GROUP_CACHE.get(key)
    if isinstance(cached, dict):
        return cached
    groups = engine.build_partb_groups(read_movements(root))
    with CACHE_LOCK:
        GROUP_CACHE[key] = groups
    return groups


def generation_valid(generation_id):
    return bool(re.fullmatch(r"[0-9a-f]{32}", str(generation_id or "")))


def generation_dir(history_root, generation_id):
    if not generation_valid(generation_id):
        return None
    return Path(history_root) / generation_id


def read_manifest(history_root, generation_id):
    directory = generation_dir(history_root, generation_id)
    if directory is None:
        return None
    manifest = directory / "manifest.json"
    if not manifest.is_file():
        return None
    key = cache_key(manifest)
    with CACHE_LOCK:
        cached = MANIFEST_CACHE.get(key)
    if isinstance(cached, dict):
        return dict(cached)
    try:
        data = json.loads(manifest.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not isinstance(data, dict):
        return None
    with CACHE_LOCK:
        MANIFEST_CACHE[key] = dict(data)
    return data


def list_archives(history_root):
    root = Path(history_root)
    if not root.is_dir():
        return []
    archives = []
    for directory in root.iterdir():
        if not directory.is_dir() or not generation_valid(directory.name):
            continue
        manifest = read_manifest(root, directory.name) or {}
        entries = manifest.get("files") or []
        counts = manifest.get("counts") or {}
        archives.append(
            {
                "id": directory.name,
                "date": manifest.get("created_at", ""),
                "source_name": manifest.get("source_name", ""),
                "xlsx": int(counts.get("xlsx", 0) or 0),
                "pdf": int(counts.get("pdf", 0) or 0),
                "count": int(counts.get("groups", len(entries)) or 0),
                "first_fiche": (entries[0].get("id", "") if isinstance(entries[0], dict) else "") if entries else "",
            }
        )
    return sorted(archives, key=lambda item: item["date"], reverse=True)


def archive_generation(root, history_root, generation_id, source_name="", movements=None, force=False):
    directory = generation_dir(history_root, generation_id)
    if directory is None:
        return None
    files = library_files(root)
    if not files:
        return None
    manifest_path = directory / "manifest.json"
    previous = read_manifest(history_root, generation_id) if manifest_path.exists() else {}
    if manifest_path.exists() and not force:
        return directory
    for name in ("PartB_Excel", "PartB_PDF"):
        source_dir = Path(root) / name
        target_dir = directory / name
        if source_dir.is_dir():
            if target_dir.exists():
                shutil.rmtree(target_dir, ignore_errors=True)
            target_dir.mkdir(parents=True, exist_ok=True)
            # Copy file by file: a concurrent generation may remove a source
            # while we sync, and that must never break an editor/export action.
            for source in source_dir.rglob("*"):
                destination = target_dir / source.relative_to(source_dir)
                try:
                    if source.is_dir():
                        destination.mkdir(parents=True, exist_ok=True)
                    elif source.is_file():
                        destination.parent.mkdir(parents=True, exist_ok=True)
                        shutil.copy2(source, destination)
                except Exception:
                    continue
    for name in ("catalog.json", "movements.json"):
        source_file = Path(root) / name
        if source_file.is_file():
            try:
                shutil.copy2(source_file, directory / name)
            except Exception:
                pass
    now = datetime.now(timezone.utc).isoformat(timespec="seconds")
    manifest = {
        "schema": 2,
        "id": generation_id,
        "created_at": previous.get("created_at") or now,
        "updated_at": now,
        "source_name": source_name or previous.get("source_name", ""),
        "status": "complete",
        "counts": {
            "groups": len(files),
            "xlsx": sum(1 for item in files if item.get("has_xlsx")),
            "pdf": sum(1 for item in files if item.get("has_pdf")),
            "movements": len(movements) if movements is not None else int(previous.get("counts", {}).get("movements", 0) or 0),
        },
        "files": files,
    }
    write_json(manifest_path, manifest)
    if movements is not None:
        write_json(directory / "movements.json", movements)
    return directory


def refresh_archive_manifest(history_root, generation_id):
    directory = generation_dir(history_root, generation_id)
    manifest = read_manifest(history_root, generation_id)
    if directory is None or manifest is None or not directory.is_dir():
        return None
    write_catalog(directory, library_files(directory))
    files = library_files(directory)
    previous_counts = manifest.get("counts") or {}
    manifest["counts"] = {
        "groups": len(files),
        "xlsx": sum(1 for item in files if item.get("has_xlsx")),
        "pdf": sum(1 for item in files if item.get("has_pdf")),
        "movements": int(previous_counts.get("movements", 0) or 0),
    }
    manifest["files"] = files
    manifest["updated_at"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
    write_json(directory / "manifest.json", manifest)
    return directory


def archive_movements(history_root, generation_id):
    manifest = read_manifest(history_root, generation_id)
    if not manifest:
        return []
    path = generation_dir(history_root, generation_id) / "movements.json"
    if not path.is_file():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return []
    return data if isinstance(data, list) else []


def metadata_from_workbook(worksheet):
    result = {}
    for row in METADATA_KEYS:
        text = fg.as_text(worksheet.cell(row, 1).value).strip()
        if ":" in text:
            text = text.split(":", 1)[1].strip()
        result[row] = text
    return result


def custom_headers_from_workbook(worksheet):
    names = []
    for letter in columns.custom_letters(columns.MAX_CUSTOM_COLUMNS):
        value = fg.as_text(worksheet[f"{letter}18"].value).strip()
        if value and value not in ("Observation",):
            names.append(value)
        elif names:
            names.append(value or "Observation")
    return names


def options_from_metadata(metadata):
    values = {}
    for row, key in METADATA_KEYS.items():
        value = metadata.get(row, "")
        if value in (None, ""):
            value = metadata.get(str(row), "")
        values[key] = fg.as_text(value)
    values["dot"] = values.get("dot") or "WILAYA"
    return values


def articles_from_workbook(path):
    workbook = openpyxl.load_workbook(path, data_only=False)
    worksheet = workbook.active
    options = options_from_metadata(metadata_from_workbook(worksheet))
    options["custom_headers"] = custom_headers_from_workbook(worksheet)
    custom_count = len(options["custom_headers"])
    articles = {}
    current_code = ""
    current_designation = ""
    for row in range(19, worksheet.max_row + 1):
        marker = fg.as_text(worksheet.cell(row, 1).value)
        if marker.startswith("(*)"):
            break
        if marker:
            current_code = marker
            current_designation = fg.as_text(worksheet.cell(row, 2).value)
        if not current_code:
            continue
        entry = articles.setdefault(
            current_code,
            {
                "designation": current_designation,
                "sorties": [],
                "reintegrations": [],
                "adjustments": [],
                "customs": [],
            },
        )
        if current_designation:
            entry["designation"] = current_designation
        bon = fg.as_text(worksheet.cell(row, 3).value)
        quantity = fg.as_float(worksheet.cell(row, 5).value)
        price = fg.as_float(worksheet.cell(row, 6).value)
        if bon or quantity or price:
            entry["sorties"].append(
                {
                    "bon": fg.short_bon(bon),
                    "transaction": fg.as_text(worksheet.cell(row, 4).value),
                    "quantity": quantity,
                    "price": price,
                }
            )
        bon = fg.as_text(worksheet.cell(row, 8).value)
        quantity = fg.as_float(worksheet.cell(row, 9).value)
        price = fg.as_float(worksheet.cell(row, 10).value)
        if bon or quantity or price:
            entry["reintegrations"].append(
                {
                    "bon": fg.short_bon(bon),
                    "transaction": "",
                    "quantity": quantity,
                    "price": price,
                }
            )
        transaction = fg.as_text(worksheet.cell(row, 12).value)
        quantity = fg.as_float(worksheet.cell(row, 13).value)
        plus = fg.as_float(worksheet.cell(row, 14).value)
        minus = fg.as_float(worksheet.cell(row, 15).value)
        value = plus - minus
        if transaction or quantity or value:
            price = value / quantity if quantity else value
            entry["adjustments"].append(
                {
                    "bon": fg.short_bon(transaction),
                    "transaction": transaction,
                    "quantity": quantity,
                    "price": price,
                }
            )
        entry["customs"].append(
            [fg.as_text(worksheet.cell(row, 17 + index).value).strip() for index in range(custom_count)]
        )
    workbook.close()
    if not articles:
        raise ValueError("Aucune ligne de tableau lisible dans ce classeur")
    return options, articles


def regenerate_pdf(excel_path, pdf_path, progress=None):
    options, articles = articles_from_workbook(excel_path)
    return latex.render_pdf(options, articles, pdf_path, LOGO_PATH, progress=progress)


def normalize_entry(entry):
    result = dict(entry)
    xlsx_path = str(result.get("xlsx_path") or "")
    pdf_path = str(result.get("pdf_path") or "")
    if not result.get("xlsx") and xlsx_path:
        result["xlsx"] = Path(xlsx_path).name
    if not result.get("id"):
        result["id"] = hashlib.sha1((xlsx_path or result.get("xlsx", "")).encode("utf-8")).hexdigest()[:16]
    result.setdefault("entity", "")
    result.setdefault("category", "")
    result["category"] = engine.normalize_category(result.get("category"))
    if engine.is_internal_entity(result.get("entity")):
        result["entity"] = engine.SECTION_DISPLAY
    result.setdefault("display_entity", result["entity"])
    if engine.is_internal_entity(result.get("display_entity")):
        result["display_entity"] = engine.SECTION_DISPLAY
    result.setdefault("storage_folder", storage_folder(result.get("xlsx") or xlsx_path, result.get("category", "")))
    result.setdefault("project", "")
    result.setdefault("month", "")
    result.setdefault("group", [])
    result.setdefault("options", {})
    return result


def fiche_entry(root, fiche_id):
    needle = str(fiche_id or "").strip().replace("\\", "/").strip("/")
    if not needle:
        return None
    name = Path(needle).name
    for entry in library_files(root):
        candidates = {
            str(entry.get("id") or ""),
            str(entry.get("xlsx") or ""),
            str(entry.get("xlsx_path") or "").replace("\\", "/").strip("/"),
            str(entry.get("pdf_path") or "").replace("\\", "/").strip("/"),
        }
        if needle in candidates or name in {Path(value).name for value in candidates if value}:
            return entry
    return None


def fiche_data(root, fiche_id):
    root = Path(root)
    entry = fiche_entry(root, fiche_id)
    if entry is None:
        raise ValueError("Fiche introuvable.")
    xlsx_path = safe_path(root, entry.get("xlsx_path") or "")
    if xlsx_path is None:
        raise ValueError("Chemin de fiche invalide.")
    selected = []
    key = tuple(entry.get("group") or [])
    if key:
        selected = cached_partb_groups(root).get(key, [])
    if selected:
        options = dict(entry.get("options") or {})
        articles = fg.build_part_b(selected)
    elif xlsx_path.is_file():
        options, articles = articles_from_workbook(xlsx_path)
    else:
        raise ValueError("Données de la fiche introuvables.")
    return entry, options, articles


def render_fiche_preview(root, fiche_id, output_path, progress=None):
    """Render a PDF to a temporary path without storing it in the library."""
    _, options, articles = fiche_data(root, fiche_id)
    return latex.render_pdf(options, articles, Path(output_path), LOGO_PATH, progress=progress)


def materialize_fiche(root, fiche_id, want_excel=True, want_pdf=True, force=False, progress=None):
    """Create only the requested files for one fiche, on demand."""
    root = Path(root)
    entry, options, articles = fiche_data(root, fiche_id)
    xlsx_path = safe_path(root, entry.get("xlsx_path") or "")
    pdf_path = safe_path(root, entry.get("pdf_path") or "")
    if xlsx_path is None or pdf_path is None:
        raise ValueError("Chemin de fiche invalide.")

    if want_excel and (force or not xlsx_path.is_file()):
        xlsx_path.parent.mkdir(parents=True, exist_ok=True)
        workbook = partb.build_workbook(None, options, articles)
        workbook.save(xlsx_path)
        workbook.close()
    if want_pdf and (force or not pdf_path.is_file()):
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        latex.render_pdf(options, articles, pdf_path, LOGO_PATH, progress=progress)

    entry["has_xlsx"] = xlsx_path.is_file()
    entry["has_pdf"] = pdf_path.is_file()
    return entry


def update_catalog_options(root, fiche_id, options):
    root = Path(root)
    catalog = read_catalog(root)
    if catalog is None:
        return False
    changed = False
    for entry in catalog:
        if fiche_entry_from_entry(entry, fiche_id):
            entry["options"] = dict(options or {})
            changed = True
    if changed:
        write_catalog(root, catalog)
    return changed


def fiche_entry_from_entry(entry, fiche_id):
    needle = str(fiche_id or "").strip().replace("\\", "/").strip("/")
    candidates = {
        str(entry.get("id") or ""),
        str(entry.get("xlsx") or ""),
        str(entry.get("xlsx_path") or "").replace("\\", "/").strip("/"),
        str(entry.get("pdf_path") or "").replace("\\", "/").strip("/"),
    }
    return needle in candidates or Path(needle).name in {Path(value).name for value in candidates if value}


def footer_row(worksheet):
    for row in range(19, worksheet.max_row + 1):
        if fg.as_text(worksheet.cell(row, 1).value).startswith("(*)"):
            return row
    return worksheet.max_row + 1


def workbook_view(path):
    workbook = openpyxl.load_workbook(path, data_only=False)
    worksheet = workbook.active
    end = footer_row(worksheet) - 1
    custom_headers = custom_headers_from_workbook(worksheet)
    headers_map = columns.headers(custom_headers)
    total_columns = columns.total_columns(len(custom_headers))
    rows = []
    current_code = ""
    for row in range(19, end + 1):
        cells = []
        for column in range(1, total_columns + 1):
            cell = worksheet.cell(row, column)
            readonly = isinstance(cell, MergedCell)
            value = "" if readonly else fg.as_text(cell.value)
            cells.append(
                {
                    "coord": f"{get_column_letter(column)}{row}",
                    "col": get_column_letter(column),
                    "value": value,
                    "readonly": readonly,
                }
            )
        if cells and cells[0]["value"]:
            current_code = cells[0]["value"]
        rows.append({"row": row, "code": current_code, "cells": cells})
    metadata = metadata_from_workbook(worksheet)
    workbook.close()
    return metadata, rows, headers_map, custom_headers


def coerce_value(value):
    text = str(value).strip()
    if NUMBER_RE.fullmatch(text):
        return float(text.replace(",", "."))
    return text


def recalculate(worksheet, end):
    code_rows = [row for row in range(19, end + 1) if fg.as_text(worksheet.cell(row, 1).value)]
    for row in range(19, end + 1):
        worksheet.cell(row, 7, f"=E{row}*F{row}")
        worksheet.cell(row, 11, f"=I{row}*J{row}")
    for index, start in enumerate(code_rows):
        last = code_rows[index + 1] - 1 if index + 1 < len(code_rows) else end
        worksheet.cell(
            start,
            16,
            f"=SUM(G{start}:G{last})-SUM(K{start}:K{last})+SUM(N{start}:N{last})-SUM(O{start}:O{last})",
        )


def save_workbook_edits(path, metadata, edits):
    path = Path(path)
    workbook = openpyxl.load_workbook(path, data_only=False)
    worksheet = workbook.active
    end = footer_row(worksheet) - 1
    for row, value in metadata.items():
        try:
            row_number = int(row)
        except (TypeError, ValueError):
            continue
        if row_number not in METADATA_LABELS:
            continue
        worksheet.cell(row_number, 1, f"{METADATA_LABELS[row_number]} : {fg.as_text(value).strip()}")
    for coordinate, value in edits.items():
        match = CELL_RE.fullmatch(coordinate)
        if not match:
            continue
        row = int(match.group(2))
        if row < 19 or row > end:
            continue
        cell = worksheet[coordinate]
        if isinstance(cell, MergedCell):
            continue
        worksheet[coordinate] = coerce_value(value)
    recalculate(worksheet, end)
    workbook.save(path)
    workbook.close()
    return path


def articles_from_editor(payload):
    custom_headers = [fg.as_text(item).strip() for item in (payload.get("custom_headers") or [])]
    custom_headers = [item for item in custom_headers if item][: columns.MAX_CUSTOM_COLUMNS]
    articles = {}
    for raw_article in payload.get("articles") or []:
        code = fg.as_text(raw_article.get("code")).strip()
        if not code:
            continue
        designation = fg.as_text(raw_article.get("designation")).strip()
        entry = articles.setdefault(code, {"designation": designation, "sorties": [], "reintegrations": [], "adjustments": [], "customs": []})
        for raw_row in raw_article.get("rows") or []:
            customs = [fg.as_text(item).strip() for item in (raw_row.get("customs") or [])][: len(custom_headers)]
            entry["customs"].append(customs)
            sortie = raw_row.get("sortie") or []
            bon = fg.as_text(sortie[0] if len(sortie) > 0 else "").strip()
            quantity = fg.as_float(sortie[2] if len(sortie) > 2 else 0)
            price = fg.as_float(sortie[3] if len(sortie) > 3 else 0)
            if bon or quantity or price:
                entry["sorties"].append(
                    {
                        "bon": fg.short_bon(bon),
                        "transaction": fg.as_text(sortie[1] if len(sortie) > 1 else "").strip(),
                        "quantity": quantity,
                        "price": price,
                    }
                )
            reintegration = raw_row.get("reintegration") or []
            bon = fg.as_text(reintegration[0] if len(reintegration) > 0 else "").strip()
            quantity = fg.as_float(reintegration[1] if len(reintegration) > 1 else 0)
            price = fg.as_float(reintegration[2] if len(reintegration) > 2 else 0)
            if bon or quantity or price:
                entry["reintegrations"].append({"bon": fg.short_bon(bon), "transaction": "", "quantity": quantity, "price": price})
            adjustment = raw_row.get("adjustment") or []
            transaction = fg.as_text(adjustment[0] if len(adjustment) > 0 else "").strip()
            quantity = fg.as_float(adjustment[1] if len(adjustment) > 1 else 0)
            plus = fg.as_float(adjustment[2] if len(adjustment) > 2 else 0)
            minus = fg.as_float(adjustment[3] if len(adjustment) > 3 else 0)
            value = plus - minus
            if transaction or quantity or value:
                entry["adjustments"].append(
                    {
                        "bon": fg.short_bon(transaction),
                        "transaction": transaction,
                        "quantity": quantity,
                        "price": value / quantity if quantity else value,
                    }
                )
    return options_from_metadata(payload.get("metadata") or {}) | {"custom_headers": custom_headers}, articles


def save_editor_payload(path, payload, output_root=None, progress=None):
    path = Path(path)
    options, articles = articles_from_editor(payload)
    if not articles:
        raise ValueError("Aucune ligne de tableau lisible dans le classeur")
    workbook = partb.build_workbook(None, options, articles=articles, custom_headers=options["custom_headers"])
    workbook.save(path)
    workbook.close()
    root = Path(output_root) if output_root else path.parent.parent
    entry = fiche_entry(root, str(path.relative_to(root)))
    pdf_relative = Path(entry["pdf_path"]) if entry else Path("PartB_PDF") / (path.stem + ".pdf")
    target = root / pdf_relative
    target.parent.mkdir(parents=True, exist_ok=True)
    latex.render_pdf(options, articles, target, LOGO_PATH, progress=progress)
    return str(pdf_relative).replace("\\", "/")


def render_editor_preview(payload, output_path, progress=None):
    options, articles = articles_from_editor(payload)
    if not articles:
        raise ValueError("Aucune ligne de tableau lisible dans le classeur")
    return latex.render_pdf(options, articles, output_path, LOGO_PATH, progress=progress)


def storage_folder(filename, category=""):
    """Return the top-level folder used for a generated fiche."""
    return engine.storage_folder(filename, category)


def category_from_name(name):
    upper = name.upper()
    for prefix, label in (
        ("RACCORDEMENT_ABONNE", "RACCORDEMENT_ABONNE"),
        ("ODN__", "ODN"),
        ("CMP_SECTION_INTERNE", "CMP"),
        ("SECTION_INTERNE", engine.SECTION_CATEGORY),
        ("SECTION_INTERNE_SANS_ETP", engine.SECTION_CATEGORY),
        ("SECTION_INTERNE_AVEC_ETP", engine.SECTION_CATEGORY),
        ("AUTRES_SANS_ETP_SECTION_INTERNE", engine.SECTION_CATEGORY),
        ("AUTRES_AVEC_ETP", engine.SECTION_CATEGORY),
    ):
        if upper.startswith(prefix):
            return label
    return engine.SECTION_CATEGORY


def _existing_file_keys(directory):
    """List files once per directory instead of stat-ing every fiche path."""
    directory = Path(directory)
    keys = set()
    if not directory.is_dir():
        return keys
    for current, _, names in os.walk(directory):
        base = Path(current)
        for name in names:
            try:
                keys.add((base / name).relative_to(directory).as_posix().casefold())
            except ValueError:
                continue
    return keys


def library_files(root):
    root = Path(root)
    catalog = read_catalog(root)
    if catalog is not None:
        existing_files = _existing_file_keys(root)
        entries = []
        for raw in catalog:
            if not isinstance(raw, dict):
                continue
            entry = normalize_entry(raw)
            xlsx_key = str(entry.get("xlsx_path") or "").replace("\\", "/").strip("/").casefold()
            pdf_key = str(entry.get("pdf_path") or "").replace("\\", "/").strip("/").casefold()
            entry["has_xlsx"] = bool(xlsx_key and xlsx_key in existing_files)
            entry["has_pdf"] = bool(pdf_key and pdf_key in existing_files)
            entries.append(entry)
        return entries

    excel_dir = root / "PartB_Excel"
    pdf_dir = root / "PartB_PDF"
    if not excel_dir.exists() or not pdf_dir.exists():
        return []
    pdfs = {}
    for item in pdf_dir.rglob("*.pdf"):
        pdfs.setdefault(item.stem, item)
    entries = []
    for excel in sorted(excel_dir.rglob("*.xlsx")):
        pdf = pdfs.get(excel.stem)
        parts = excel.stem.split("__")
        category = category_from_name(excel.name)
        folder_name = storage_folder(excel.name, category)
        month = next((part.replace("_", "-") for part in parts if re.fullmatch(r"\d{4}[-_]\d{2}", part)), "")
        if excel.stem.startswith("SECTION_INTERNE__"):
            entity = engine.SECTION_DISPLAY
            project = engine.section_month_title(month) if month else engine.SECTION_DISPLAY
        elif excel.stem.startswith(("AUTRES_AVEC_ETP__", "SECTION_INTERNE_AVEC_ETP__")):
            entity = parts[-1]
            project = "__".join(parts[1:-2])
        elif excel.stem.startswith(
            (
                "CMP_SECTION_INTERNE__",
                "AUTRES_SANS_ETP_SECTION_INTERNE__",
                "SECTION_INTERNE_SANS_ETP__",
            )
        ):
            entity = engine.SECTION_DISPLAY
            project = "__".join(parts[1:-1])
        else:
            entity = parts[-1] if parts else ""
            project = "__".join(parts[2:-1])
        entries.append(
            normalize_entry(
                {
                    "entity": entity,
                    "category": category,
                    "storage_folder": folder_name,
                    "project": project,
                    "month": month,
                    "xlsx": excel.name,
                    "xlsx_path": excel.relative_to(root).as_posix(),
                    "pdf_path": pdf.relative_to(root).as_posix() if pdf else "",
                    "has_xlsx": True,
                    "has_pdf": bool(pdf),
                }
            )
        )
    return entries


def prune_orphan_files(root, entries):
    """Remove generated files that are no longer present in the current index.

    Used by incremental updates: valid fiches keep their Excel/PDF, while files
    left behind by an older grouping rule are removed so exports never show
    duplicates.
    """
    root = Path(root)
    keep = set()
    for entry in entries or []:
        if not isinstance(entry, dict):
            continue
        for key in ("xlsx_path", "pdf_path"):
            value = str(entry.get(key) or "").replace("\\", "/").strip("/").casefold()
            if value:
                keep.add(value)
    removed = 0
    for folder in ("PartB_Excel", "PartB_PDF"):
        base = root / folder
        if not base.is_dir():
            continue
        for path in list(base.rglob("*")):
            if not path.is_file():
                continue
            key = path.relative_to(root).as_posix().casefold()
            if key not in keep:
                try:
                    path.unlink()
                    removed += 1
                except OSError:
                    pass
        for directory in sorted(
            (path for path in base.rglob("*") if path.is_dir()),
            key=lambda path: len(path.parts),
            reverse=True,
        ):
            try:
                directory.rmdir()
            except OSError:
                pass
    return removed


def movement_value(movement):
    value = abs(fg.as_float(movement.get("quantity"))) * fg.as_float(movement.get("price"))
    movement_type = fg.as_text(movement.get("type")).lower()
    movement_type = movement_type.replace("é", "e").replace("è", "e").replace("ê", "e")
    if "reintegration" in movement_type or "reversement" in movement_type:
        return -value
    return value


def recap(movements, root=None):
    summary = defaultdict(lambda: {"files": 0, "movements": 0, "value": 0.0})
    for movement in movements:
        key = (engine.classify_movement(movement), engine.movement_month(movement))
        summary[key]["movements"] += 1
        summary[key]["value"] += movement_value(movement)
    for entry in library_files(root or Path("generated")):
        key = (category_from_name(entry["xlsx"]), entry["month"])
        summary[key]["files"] += 1
    return [
        {"category": key[0], "month": key[1], **values}
        for key, values in sorted(summary.items(), key=lambda item: item[0])
    ]


def anomaly_key(row):
    """Stable key used by the Forget action; forgotten keys never come back."""
    entity = engine.alias_key(row.get("original_entity") or row.get("entity") or engine.SECTION_CATEGORY)
    problems = sorted({part.strip() for part in str(row.get("missing") or "").split("|") if part.strip()})
    raw = "|".join([entity] + problems)
    return hashlib.sha1(raw.encode("utf-8", "ignore")).hexdigest()[:16]


def anomalies(movements, references=None, include_amount=True):
    """Return only the amount alert; unknown ETPs are accepted, not flagged.

    The user reviews low-activity enterprises directly in the analysis page.
    No reference-field warning and no similarity suggestion is produced here.
    """
    movements = engine.apply_control_rules(list(movements or []))
    rules = engine.load_control_rules()

    signature = repr(
        [
            (
                movement.get("kind"),
                movement.get("entity"),
                movement.get("original_entity"),
                movement.get("description"),
                movement.get("ref"),
                movement.get("num_bs"),
                movement.get("quantity"),
                movement.get("price"),
                movement.get("type"),
            )
            for movement in movements
        ]
    ).encode("utf-8", "ignore")
    try:
        rules_key = cache_key(engine.control_rules_path())
    except OSError:
        rules_key = None
    key = (
        hashlib.blake2b(signature, digest_size=16).hexdigest(),
        rules_key,
        bool(include_amount),
    )
    with CACHE_LOCK:
        cached = ANOMALY_CACHE.get(key)
    if cached is not None:
        return [dict(row) for row in cached]

    groups = defaultdict(lambda: {"entity": "", "rows": 0, "value": 0.0})
    for movement in movements:
        if movement.get("kind") != "enterprise":
            continue
        entity = fg.as_text(movement.get("entity") or engine.SECTION_CATEGORY)
        key_entity = entity or engine.SECTION_CATEGORY
        entry = groups[key_entity]
        entry["entity"] = entity
        entry.setdefault("original_entity", fg.as_text(movement.get("original_entity") or entity) or engine.SECTION_CATEGORY)
        entry["rows"] += 1
        entry["value"] += movement_value(movement)

    result = []
    for entity, entry in groups.items():
        if not include_amount or entry["value"] <= engine.HUGE_AMOUNT_THRESHOLD:
            continue
        months = sorted(
            {
                engine.movement_month(movement)
                for movement in movements
                if fg.as_text(movement.get("entity") or engine.SECTION_CATEGORY) == entity
            }
        )
        kinds = sorted(
            {
                str(movement.get("type") or movement.get("movement_type") or "")
                for movement in movements
                if fg.as_text(movement.get("entity") or engine.SECTION_CATEGORY) == entity
                and (movement.get("type") or movement.get("movement_type"))
            }
        )
        internal = engine.is_internal_entity(entity) or any(
            engine.internal_service_description(movement)
            for movement in movements
            if fg.as_text(movement.get("entity") or engine.SECTION_CATEGORY) == entity
        )
        entry["display_entity"] = engine.SECTION_DISPLAY if internal else entity
        entry["section_interne"] = internal
        entry["months"] = ", ".join(months)
        entry["movement_types"] = ", ".join(kinds)
        entry["missing"] = engine.HUGE_AMOUNT_LABEL
        entry["details"] = ""
        entry["amount_alert"] = True
        entry["closest"] = ""
        entry["fix_options"] = []
        entry["key"] = anomaly_key(entry)
        if entry["key"] not in rules["ignored"]:
            result.append(entry)
    result = sorted(result, key=lambda item: (-float(item.get("value", 0) or 0), item["entity"]))
    with CACHE_LOCK:
        ANOMALY_CACHE[key] = [dict(row) for row in result]
    return result
