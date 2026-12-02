import csv
import difflib
import hashlib
import io
import json
import os
import re
import shutil
import sys
import unicodedata
import zipfile
from collections import Counter, defaultdict
from copy import copy
from datetime import datetime
from pathlib import Path

import openpyxl
from num2words import num2words
from openpyxl.drawing.image import Image as ExcelImage

import fiche_generator as fg
import latex_generator as latex
import partb_generator as partb

RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
LOGO_PATH = RESOURCE_DIR / "static" / "algerie_telecom.png"
REFERENCE_PATH = RESOURCE_DIR / "Fournisseurs_Ref.csv"
REFERENCE_FIELDS = (
    "Nom ETP",
    "N° Contrat",
    "N° BC",
    "N° ODS",
    "Annexe",
    "Intitulé Projet",
)

HEADER_ALIASES = {
    "num bs": "num_bs",
    "n bs": "num_bs",
    "reference bs": "ref",
    "ref bs": "ref",
    "description bs": "description",
    "n mvnt": "transaction",
    "num mvnt": "transaction",
    "type mouvement": "type",
    "date": "date",
    "article": "article",
    "designation": "designation",
    "unite": "unit",
    "quantite": "quantity",
    "valeur": "price",
    "date de creation": "created",
}

ETP_RE = re.compile(r"\b(?:ETP|SARL|EURL|STE)\s+([A-Z][A-Z0-9\s\-&]{1,50})")
AGENCY_RE = re.compile(r"\b(ACTEL(?:\s+[A-Z\-]+){0,3})")
ODN_RE = re.compile(r"\b\d{7}\b")
CODE_RE = re.compile(r"\b\d{2}[A-Z]{2}\d{8}\b")
STOPWORDS = {"CMP", "ODN", "ETP", "LOT", "LOTS", "SARL", "EURL", "STE", "SOCIETE"}
FIELD_ORDER = ["num_bs", "ref", "description", "transaction", "type", "date", "article", "designation", "unit", "quantity", "price", "created"]
YEAR_MONTH_RE = re.compile(r"\b(20\d{2})[-/](0?[1-9]|1[0-2])\b")
DAY_MONTH_YEAR_RE = re.compile(r"\b(0?[1-9]|[12]\d|3[01])[-/](0?[1-9]|1[0-2])[-/](20\d{2})\b")
YEAR_RE = re.compile(r"\b20\d{2}\b")
LOT_RE = re.compile(r"\bLOT\s*(?:N°\s*)?([A-Z0-9][A-Z0-9/\-]{0,30})", re.IGNORECASE)
CONTROL_RULES_FILE = "regles_controle.json"
HUGE_AMOUNT_THRESHOLD = 100_000_000
HUGE_AMOUNT_LABEL = f"Montant anormal (> {HUGE_AMOUNT_THRESHOLD:,})".replace(",", "\u202f")

# User-facing name: AUTRES no longer exists in the application. The legacy value
# is still accepted when reading older generated data, then converted silently.
SECTION_CATEGORY = "SECTION_INTERNE"
SECTION_DISPLAY = "SECTION INTERNE"
SECTION_MONTHLY_KEY = "SECTION_INTERNE_MENSUEL"
MONTH_NAMES_FR = {
    1: "JANVIER",
    2: "FEVRIER",
    3: "MARS",
    4: "AVRIL",
    5: "MAI",
    6: "JUIN",
    7: "JUILLET",
    8: "AOUT",
    9: "SEPTEMBRE",
    10: "OCTOBRE",
    11: "NOVEMBRE",
    12: "DECEMBRE",
}
LEGACY_SECTION_VALUES = {"AUTRES", "AUTRES_SANS_ETP_SECTION_INTERNE", "AUTRES_AVEC_ETP"}
EMPTY_PROJECT_LABELS = {
    "SANS_PROJET",
    "SANS_CODE",
    "DESCRIPTION_NON_RENSEIGNEE",
    ".",
    "/",
    "-",
}
ETP_SUFFIX_RE = re.compile(r"\s*\(?\b(?:ETP|SARL|EURL|STE)\b.*$", re.IGNORECASE)
INTERNAL_HINTS = (
    "section interne",
    "interne",
    "service",
    "direction",
    "division",
    "bureau",
    "agence",
    "actel",
    "algerie telecom",
)


def infer_period(movements):
    periods = Counter()
    years = Counter()
    for movement in movements:
        for field in ("date", "created", "ref", "description"):
            text = fg.as_text(movement.get(field))
            match = YEAR_MONTH_RE.search(text) or DAY_MONTH_YEAR_RE.search(text)
            if match:
                if match.lastindex == 2:
                    year, month = match.group(1), int(match.group(2))
                else:
                    month, year = int(match.group(2)), match.group(3)
                periods[(year, month)] += 1
            years.update(YEAR_RE.findall(text))
    if periods:
        (year, month), _ = periods.most_common(1)[0]
        return f"{month:02d}/{year}"
    if years:
        return years.most_common(1)[0][0]
    return "2026"


def classify_movement(movement):
    text = normalize_key(f"{movement.get('description', '')} {movement.get('ref', '')}").replace(" ", "")
    description = normalize_key(movement.get("description", ""))
    if any(token in text for token in ("raccordement", "raccorde", "racordement", "racorde", "abonne")):
        return "RACCORDEMENT_ABONNE"
    if "odn" in text:
        return "ODN"
    if description.startswith("cmp"):
        return "CMP"
    return SECTION_CATEGORY


def movement_month(movement):
    for field in ("date", "created", "ref", "description"):
        text = fg.as_text(movement.get(field))
        match = YEAR_MONTH_RE.search(text) or DAY_MONTH_YEAR_RE.search(text)
        if match:
            if match.lastindex == 2:
                year, month = match.group(1), int(match.group(2))
            else:
                month, year = int(match.group(2)), match.group(3)
            return f"{year}-{month:02d}"
    return "SANS_MOIS"


def other_topic(movement):
    text = clean_project_text(movement.get("description")).upper()
    return text or SECTION_DISPLAY


def internal_service_description(movement):
    """True when no ETP is detected and the text clearly denotes an internal service."""
    if not is_internal_entity(movement.get("entity")):
        return False
    text = normalize_key(f"{movement.get('description', '')} {movement.get('ref', '')}")
    return any(hint in text for hint in INTERNAL_HINTS)


def has_bon_de_sortie(movement):
    """True when the source line has a filled N° Bon de Sortie."""
    for field in ("num_bs", "bon_de_sortie", "bc"):
        if fg.as_text(movement.get(field)).strip():
            return True
    return False


def project_title(movement, references=None):
    """Best user-facing project title; never returns an empty placeholder."""
    if references is None:
        references = load_reference()
    entity = fg.as_text(movement.get("entity") or movement.get("group") or SECTION_CATEGORY).partition("||")[0]
    hint = clean_project_text(movement.get("description")) or clean_project_text(movement.get("ref"))
    hit = match_reference(entity, hint, references)
    official = clean_project_text((hit or {}).get("Intitulé Projet"))
    if official:
        return official
    description = clean_project_text(movement.get("description"))
    if description:
        return description
    reference = clean_project_text(movement.get("ref"))
    if reference:
        return reference
    return section_title(movement)


def movement_project_name(movement, references=None):
    return project_title(movement, references)


def descriptive_title(movement, references=None):
    return project_title(movement, references)


def safe_component(value, max_length=40):
    text = normalize_key(value).upper().replace(" ", "_")
    text = re.sub(r"[^A-Z0-9_-]", "", text).strip("_") or "SANS"
    if len(text) <= max_length:
        return text
    digest = hashlib.sha1(fg.as_text(value).encode("utf-8")).hexdigest()[:8]
    return f"{text[:max_length - 9].rstrip('_')}_{digest}"


def normalize_key(value):
    text = fg.as_text(value).replace("\xa0", " ").lower()
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_category(value):
    """Convert legacy AUTRES values to the single SECTION_INTERNE category."""
    text = fg.as_text(value).strip().upper().replace(" ", "_")
    if text in LEGACY_SECTION_VALUES:
        return SECTION_CATEGORY
    return text or SECTION_CATEGORY


def is_internal_entity(entity):
    return normalize_category(entity) == SECTION_CATEGORY


def clean_project_text(value):
    """Clean a source project text without inventing or truncating its meaning."""
    text = re.sub(r"\s+", " ", fg.as_text(value).replace("\xa0", " ")).strip(" \t\r\n./-")
    text = ETP_SUFFIX_RE.sub("", text).strip(" \t\r\n./-")
    if text.upper() in EMPTY_PROJECT_LABELS:
        return ""
    return text


def section_title(movement):
    kind = clean_project_text(movement.get("type")) or "MOUVEMENT"
    return f"{SECTION_DISPLAY} - {kind}"


def month_label(month):
    """French month label used for the single monthly internal fiche."""
    text = fg.as_text(month).strip()
    match = re.fullmatch(r"(20\d{2})-(\d{2})", text)
    if match:
        year, number = match.group(1), int(match.group(2))
        if number in MONTH_NAMES_FR:
            return f"{MONTH_NAMES_FR[number]} {year}"
    return "MOIS NON RENSEIGNÉ"


def section_month_title(month):
    return f"{SECTION_DISPLAY} - {month_label(month)}"


def fiche_title(selected, project_name, references, category=""):
    """Normal fiches keep the reference title; the monthly section uses its month title."""
    if normalize_category(category or (selected[0].get("category") if selected else "")) == SECTION_CATEGORY:
        return project_name
    return descriptive_title(selected[0], references)


def fiche_code(selected, category="", month=""):
    """Monthly internal fiches use their month as the action code."""
    if normalize_category(category or (selected[0].get("category") if selected else "")) == SECTION_CATEGORY:
        return month_label(month)
    return group_code_label(selected)


def fiche_note(selected, category="", month=""):
    """Note written in the Excel/PDF metadata for the current group."""
    if normalize_category(category or (selected[0].get("category") if selected else "")) == SECTION_CATEGORY:
        return (
            f"{SECTION_DISPLAY} : regroupement mensuel de {len(selected)} lignes, "
            f"tous ETP et projets confondus ({month_label(month)})."
        )
    if normalize_category(category or (selected[0].get("category") if selected else "")) == "CMP":
        return selected[0].get("other_note") or f"Lot CMP : {selected[0].get('project_name', '')}"
    return ""


def project_key(movement, references=None):
    """Stable grouping key; one fiche never mixes two projects."""
    description = clean_project_text(movement.get("description"))
    reference = clean_project_text(movement.get("ref"))
    odn = fg.extract_odn(description, reference)
    if odn:
        return f"ODN-{odn}"
    if description:
        normalized = normalize_key(description)
        if normalized and normalized.upper() not in EMPTY_PROJECT_LABELS:
            return f"INT-{normalized}"
    if reference:
        normalized = normalize_key(reference)
        if normalized and normalized.upper() not in EMPTY_PROJECT_LABELS:
            return f"REF-{normalized}"
    return f"TYPE-{normalize_key(movement.get('type') or 'MOUVEMENT')}"


def has_project_fallback(movement, references=None):
    """True when a usable project identity exists anywhere in the source line."""
    if references is None:
        references = load_reference()
    entity = fg.as_text(movement.get("entity") or SECTION_CATEGORY).partition("||")[0]
    hit = match_reference(entity, fg.as_text(movement.get("description") or movement.get("ref")), references)
    official = clean_project_text((hit or {}).get("Intitulé Projet"))
    if official:
        return True
    return bool(clean_project_text(movement.get("description")) or clean_project_text(movement.get("ref")))


def normalize_entity(name):
    text = fg.as_text(name).upper().replace("\xa0", " ")
    text = re.sub(r"[^A-Z0-9\s\-&]", " ", text)
    tokens = [token for token in text.split() if token not in STOPWORDS]
    return " ".join(tokens)


def editable_reference_path():
    """Path of the local, user-editable reference CSV."""
    data_dir = Path(os.environ.get("FICHES_DATA_DIR") or Path(__file__).resolve().parent)
    return data_dir / REFERENCE_PATH.name


def reference_path():
    """Return the local reference when it exists, otherwise the bundled model."""
    candidate = editable_reference_path()
    if candidate.is_file():
        return candidate
    return REFERENCE_PATH


def load_reference(path=None):
    path = Path(path) if path is not None else reference_path()
    if not path.exists():
        return []
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle))


def save_reference(rows):
    """Write the editable reference CSV atomically with a stable header."""
    target = editable_reference_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    temporary = target.with_name(target.name + ".tmp")
    with temporary.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=REFERENCE_FIELDS, extrasaction="ignore")
        writer.writeheader()
        for row in rows or []:
            writer.writerow({field: str((row or {}).get(field, "") or "").strip() for field in REFERENCE_FIELDS})
    os.replace(temporary, target)
    return target


def control_rules_path():
    """Path of the persisted Fast Fix / Forget rules."""
    data_dir = Path(os.environ.get("FICHES_DATA_DIR") or Path(__file__).resolve().parent)
    return data_dir / CONTROL_RULES_FILE


def load_control_rules():
    path = control_rules_path()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        data = {}
    if not isinstance(data, dict):
        data = {}
    aliases = data.get("aliases")
    ignored = data.get("ignored")
    return {
        "aliases": dict(aliases) if isinstance(aliases, dict) else {},
        "ignored": dict(ignored) if isinstance(ignored, dict) else {},
    }


def save_control_rules(rules):
    target = control_rules_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    temporary = target.with_name(target.name + ".tmp")
    payload = {
        "aliases": dict((rules or {}).get("aliases") or {}),
        "ignored": dict((rules or {}).get("ignored") or {}),
    }
    temporary.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(temporary, target)
    return target


def alias_key(entity):
    return normalize_entity(entity).upper()


def corrected_entity(entity):
    rules = load_control_rules()
    source = fg.as_text(entity or SECTION_DISPLAY).strip() or SECTION_CATEGORY
    replacement = rules["aliases"].get(alias_key(source))
    return fg.as_text(replacement).strip() or source


def set_entity_alias(entity, replacement):
    replacement = fg.as_text(replacement).strip()
    if not entity or not replacement:
        raise ValueError("Nom source et nom corrigé sont obligatoires.")
    rules = load_control_rules()
    rules["aliases"][alias_key(entity)] = replacement
    save_control_rules(rules)
    return replacement


def add_entity_aliases(mapping):
    """Persist several old-name → official-name redirects at once."""
    rules = load_control_rules()
    for source, replacement in (mapping or {}).items():
        source = fg.as_text(source).strip()
        replacement = fg.as_text(replacement).strip()
        if source and replacement:
            rules["aliases"][alias_key(source)] = replacement
    save_control_rules(rules)
    return rules["aliases"]


def _clean_reference_rows(rows):
    cleaned = []
    for row in rows or []:
        if not isinstance(row, dict):
            continue
        item = {field: fg.as_text(row.get(field)).strip() for field in REFERENCE_FIELDS}
        if fg.as_text(row.get("_original")).strip():
            item["_original"] = fg.as_text(row.get("_original")).strip()
        if any(item.values()):
            cleaned.append(item)
    return cleaned


def _likely_rename(old_name, new_name):
    old_key, new_key = alias_key(old_name), alias_key(new_name)
    if not old_key or not new_key or old_key == new_key:
        return False
    if set(old_key.split()) & set(new_key.split()):
        return True
    return difflib.SequenceMatcher(None, old_key, new_key).ratio() >= 0.35


def reconcile_reference_rows(before, submitted):
    """Merge renamed/duplicate ETP rows and return redirects for their movements.

    When a row is renamed to a name that already exists, the duplicate row is
    removed and every movement previously attached to the old name is redirected
    to the surviving official ETP. No movement line is lost.
    """
    before_rows = _clean_reference_rows(before)
    rows = _clean_reference_rows(submitted)
    by_name = {}
    for row in before_rows:
        name = row.get("Nom ETP", "")
        key = normalize_entity(name)
        if key and key not in by_name:
            by_name[key] = row
    aliases = {}
    merges = []
    canonical = {}
    result = []
    for index, row in enumerate(rows):
        name = row.get("Nom ETP", "")
        key = normalize_entity(name)
        source = None
        explicit_old = row.get("_original", "")
        if explicit_old:
            # The editable table sends the name the row had before editing.
            # This makes a rename into an existing ETP deterministic.
            source = by_name.get(normalize_entity(explicit_old))
            old_name = explicit_old
            old_key = normalize_entity(old_name)
            if old_key and old_key != key and key:
                aliases[alias_key(old_name)] = name
                merges.append({"from": old_name, "to": name})
        else:
            # Fallback for API callers that do not send the original name.
            candidate = before_rows[index] if index < len(before_rows) else None
            candidate_name = candidate.get("Nom ETP", "") if candidate else ""
            candidate_key = normalize_entity(candidate_name)
            if candidate and candidate_key != key and _likely_rename(candidate_name, name):
                source = candidate
                if candidate_key in by_name:
                    by_name.pop(candidate_key)
            elif key and key not in canonical and key in by_name:
                source = by_name.pop(key)
            old_name = source.get("Nom ETP", "") if source else ""
            old_key = normalize_entity(old_name)
            if source and old_key and old_key != key and key:
                aliases[alias_key(old_name)] = name
                merges.append({"from": old_name, "to": name})
        if source is not None:
            for field in REFERENCE_FIELDS:
                if not row.get(field) and source.get(field):
                    row[field] = source[field]
        if key in canonical:
            winner = canonical[key]
            for field in REFERENCE_FIELDS:
                if not winner.get(field) and row.get(field):
                    winner[field] = row[field]
            continue
        canonical[key] = row
        result.append(row)
    return result, aliases, merges


def accept_all_entities(analysis, rows=None):
    """Add every detected non-internal enterprise to the editable reference."""
    rows = _clean_reference_rows(rows if rows is not None else load_reference())
    existing = {normalize_entity(row.get("Nom ETP", "")) for row in rows}
    added = []
    for item in analysis or []:
        if item.get("internal"):
            continue
        name = fg.as_text(item.get("entity")).strip()
        key = normalize_entity(name)
        if not key or key in existing:
            continue
        row = {field: "" for field in REFERENCE_FIELDS}
        row["Nom ETP"] = name
        labels = fg.as_text(item.get("project_labels")).split(", ")
        row["Intitulé Projet"] = labels[0] if labels and labels[0] else ""
        rows.append(row)
        existing.add(key)
        added.append(name)
    return rows, added


def forget_anomaly(key, metadata=None):
    key = fg.as_text(key).strip()
    if not key:
        raise ValueError("Clé d’anomalie manquante.")
    rules = load_control_rules()
    entry = dict(metadata or {})
    entry["forgotten_at"] = datetime.now().isoformat(timespec="seconds")
    rules["ignored"][key] = entry
    save_control_rules(rules)
    return key


def is_anomaly_forgotten(key):
    return fg.as_text(key).strip() in load_control_rules()["ignored"]


def apply_control_rules(movements):
    """Apply Fast Fix aliases and convert legacy AUTRES without editing the workbook."""
    rules = load_control_rules()
    aliases = rules["aliases"]
    for movement in movements:
        source = fg.as_text(movement.get("entity") or SECTION_CATEGORY).strip() or SECTION_CATEGORY
        replacement = fg.as_text(aliases.get(alias_key(source))).strip()
        if not replacement:
            replacement = SECTION_CATEGORY if is_internal_entity(source) else source
        if replacement == source:
            continue
        movement.setdefault("original_entity", source)
        movement["entity"] = replacement
        if fg.as_text(movement.get("group")).partition("||")[0] == source:
            movement["group"] = replacement
    return movements


def fix_candidates(entity, movements, references=None, limit=8):
    """Official names ordered by relevance, then by frequency in the source data."""
    if references is None:
        references = load_reference()
    target_tokens = set(alias_key(entity).split())
    counts = Counter(
        alias_key(movement.get("entity"))
        for movement in movements or []
        if movement.get("kind") == "enterprise"
    )
    ranked = []
    for index, row in enumerate(references or []):
        name = fg.as_text(row.get("Nom ETP")).strip()
        if not name:
            continue
        normalized = alias_key(name)
        tokens = set(normalized.split())
        overlap = len(target_tokens & tokens)
        similarity = difflib.SequenceMatcher(None, alias_key(entity), normalized).ratio()
        ranked.append((round(similarity, 3), overlap, counts.get(normalized, 0), -index, name))
    ranked.sort(reverse=True)
    return [name for _score, _overlap, _count, _order, name in ranked[:limit]]


def match_reference(entity, title_hint="", references=None):
    if references is None:
        references = load_reference()
    target = normalize_entity(entity)
    if not target:
        return None
    hint = normalize_key(title_hint)
    best = None
    best_rank = (-1.0, -1.0)
    target_tokens = set(target.split())
    for row in references:
        candidate = normalize_entity(row.get("Nom ETP", ""))
        if not candidate:
            continue
        candidate_tokens = set(candidate.split())
        overlap = len(target_tokens & candidate_tokens)
        containment = overlap / min(len(target_tokens), len(candidate_tokens)) * 100 if target_tokens and candidate_tokens else 0
        sequence = 100.0 if candidate == target else difflib.SequenceMatcher(None, target, candidate).ratio() * 100
        name_score = max(sequence, containment)
        if overlap and (target_tokens <= candidate_tokens or candidate_tokens <= target_tokens):
            name_score = 100.0
        if name_score < 80:
            continue
        title_score = 0.0
        if hint:
            reference_title = normalize_key(row.get("Intitulé Projet", ""))
            title_score = difflib.SequenceMatcher(None, hint, reference_title).ratio() * 100 if reference_title else 0.0
        rank = (title_score, name_score)
        if rank > best_rank:
            best, best_rank = row, rank
    return best


def enterprise_analysis(movements, references=None):
    """Audit detected companies/ETPs, projects, sorties and reintegrations."""
    refs = list(references) if references is not None else load_reference()
    official = {}
    for row in refs:
        name = fg.as_text(row.get("Nom ETP")).strip()
        if name:
            official.setdefault(normalize_entity(name), name)
    buckets = {}
    for movement in movements or []:
        if movement.get("kind") != "enterprise":
            continue
        entity = (
            fg.as_text(movement.get("group") or movement.get("entity") or SECTION_CATEGORY)
            .partition("||")[0]
            or SECTION_CATEGORY
        )
        internal = is_internal_entity(entity)
        key_entity = SECTION_CATEGORY if internal else entity
        bucket = buckets.setdefault(
            key_entity,
            {
                "lines": 0,
                "projects": Counter(),
                "project_keys": set(),
                "months": set(),
                "categories": Counter(),
                "sorties": 0,
                "sortie_articles": set(),
                "reintegrations": 0,
            },
        )
        bucket["lines"] += 1
        project = project_title(movement, refs)
        bucket["projects"][project] += 1
        bucket["project_keys"].add(fg.as_text(movement.get("project_key") or project_key(movement)))
        bucket["months"].add(movement_month(movement))
        bucket["categories"][normalize_category(classify_movement(movement))] += 1
        movement_type = fg.as_text(movement.get("type")).lower()
        if "sortie" in movement_type:
            bucket["sorties"] += 1
            article = fg.as_text(movement.get("article")).strip()
            if article:
                bucket["sortie_articles"].add(article)
        if "reintegration" in movement_type or "reversement" in movement_type:
            bucket["reintegrations"] += 1

    rows = []
    for entity, data in buckets.items():
        internal = entity == SECTION_CATEGORY
        official_name = SECTION_DISPLAY if internal else official.get(normalize_entity(entity), "")
        suggestion = ""
        if not internal and not official_name:
            target = alias_key(entity)
            best_name = ""
            best_score = 0.0
            for normalized, name in official.items():
                score = difflib.SequenceMatcher(None, target, alias_key(name)).ratio()
                if score > best_score:
                    best_score = score
                    best_name = name
            suggestion = best_name if best_score >= 0.6 else ""
        rows.append(
            {
                "entity": entity,
                "official_name": official_name,
                "status": "Interne" if internal else ("Référencé" if official_name else "Nouveau / à corriger"),
                "internal": internal,
                "lines": data["lines"],
                "projects": len(data["project_keys"]),
                "project_labels": ", ".join(name for name, _count in data["projects"].most_common(3)),
                "months": len(data["months"]),
                "month_labels": ", ".join(sorted(data["months"])[-3:]),
                "categories": ", ".join(
                    f"{name} ({count})" for name, count in data["categories"].most_common(3)
                ),
                "sorties": data["sorties"],
                "sortie_articles": len(data["sortie_articles"]),
                "reintegrations": data["reintegrations"],
                "suggestion": suggestion,
            }
        )
    return sorted(rows, key=lambda item: (-item["lines"], item["entity"]))


def extract_entity(*values):
    for value in values:
        text = fg.as_text(value).upper()
        match = ETP_RE.search(text)
        if match:
            name = normalize_entity(match.group(1))
            if name:
                return name
    return None


def extract_agency(*values):
    for value in values:
        match = AGENCY_RE.search(fg.as_text(value).upper())
        if match:
            return re.sub(r"\s+", " ", match.group(1).replace("\xa0", " ")).strip()
    return None


def detect_columns(rows):
    best_index = None
    best_mapping = None
    best_score = 0
    for index, row in enumerate(rows[:40]):
        mapping = {}
        for column, value in enumerate(row):
            key = HEADER_ALIASES.get(normalize_key(value))
            if key and key not in mapping:
                mapping[key] = column
        score = len(mapping)
        if score > best_score:
            best_index, best_mapping, best_score = index, mapping, score
    if best_score < 6:
        raise ValueError("Could not find the 12 expected columns (Num Bs … Date de Création)")
    return best_index, best_mapping


def parse_rows(rows):
    header_index, mapping = detect_columns(rows)
    records = []
    for row in rows[header_index + 1 :]:
        if not any(value is not None and value != "" for value in row):
            continue
        record = {key: row[column] if column < len(row) else None for key, column in mapping.items()}
        records.append(record)
    return records


def rows_from_text(text):
    lines = [line for line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n") if line.strip()]
    return [[cell.strip() for cell in line.split("\t")] for line in lines]


def rows_from_workbook(path):
    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    best = None
    for sheet in workbook.worksheets:
        rows = [list(row) for row in sheet.iter_rows(values_only=True)]
        try:
            index, mapping = detect_columns(rows)
        except ValueError:
            continue
        if best is None or len(mapping) > best[2]:
            best = (rows, index, len(mapping))
    workbook.close()
    if best is None:
        raise ValueError("No sheet in the uploaded file contains the expected columns")
    return best[0]


def movements_from_records(records):
    movements = []
    for record in records:
        description = fg.as_text(record.get("description"))
        reference = fg.as_text(record.get("ref"))
        entity = extract_entity(description, reference)
        agency = extract_agency(description, reference)
        project = fg.extract_project_code(reference, description)
        odn = fg.extract_odn(description, reference)
        canonical_entity = entity or SECTION_CATEGORY
        kind = "enterprise" if entity else ("client" if agency else "enterprise")
        movement = {
            "num_bs": fg.as_text(record.get("num_bs")),
            "ref": reference,
            "description": description,
            "transaction": fg.as_text(record.get("transaction")),
            "type": fg.as_text(record.get("type")),
            "date": fg.as_text(record.get("date")),
            "created": fg.as_text(record.get("created")),
            "article": fg.as_text(record.get("article")),
            "designation": fg.as_text(record.get("designation")),
            "unit": fg.as_text(record.get("unit")),
            "quantity": fg.as_float(record.get("quantity")),
            "price": fg.as_float(record.get("price")),
            "project": project,
            "odn": odn,
            "entity": canonical_entity,
            "agency": agency or "ACTEL",
            "kind": kind,
            "group": f"{agency or 'ACTEL'}||{odn or project or 'SANS_REFERENCE'}" if kind == "client" else canonical_entity,
        }
        movement["project_key"] = project_key(movement)
        movements.append(movement)
    return movements


MOVEMENT_IDENTITY_FIELDS = ("num_bs", "ref", "description", "transaction", "type", "date", "created", "article")
MOVEMENT_CONTENT_FIELDS = tuple(FIELD_ORDER) + (
    "entity",
    "group",
    "kind",
    "agency",
    "project",
    "odn",
    "project_key",
    "category",
    "section_interne",
)


def _movement_part(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f"{float(value):.10g}"
    if isinstance(value, bool):
        return "1" if value else "0"
    return normalize_key(value)


def movement_identity(movement):
    """Stable identity for one source line, excluding editable values."""
    parts = [_movement_part(movement.get(field)) for field in MOVEMENT_IDENTITY_FIELDS]
    return hashlib.sha1("\x1f".join(parts).encode("utf-8")).hexdigest()


def movement_content_signature(movement):
    """Full content signature used to detect an update on an existing line."""
    parts = [_movement_part(movement.get(field)) for field in MOVEMENT_CONTENT_FIELDS]
    return "\x1f".join(parts)


def merge_movements(existing, incoming):
    """Append new lines and update changed lines without dropping the old ones.

    The identity deliberately excludes quantity, price and designation: a
    corrected amount updates the existing line instead of duplicating it.
    """
    merged = []
    index = {}
    stats = {"added": 0, "updated": 0, "unchanged": 0, "changed_ids": set()}
    for movement in existing or []:
        identity = movement_identity(movement)
        item = dict(movement)
        item["movement_id"] = identity
        index[identity] = len(merged)
        merged.append(item)
    for movement in incoming or []:
        identity = movement_identity(movement)
        item = dict(movement)
        item["movement_id"] = identity
        position = index.get(identity)
        if position is None:
            index[identity] = len(merged)
            merged.append(item)
            stats["added"] += 1
            stats["changed_ids"].add(identity)
        elif movement_content_signature(merged[position]) != movement_content_signature(item):
            merged[position] = item
            stats["updated"] += 1
            stats["changed_ids"].add(identity)
        else:
            stats["unchanged"] += 1
    return merged, stats


def load_source(path=None, pasted_text=None):
    if pasted_text and pasted_text.strip():
        rows = rows_from_text(pasted_text)
    elif path:
        rows = rows_from_workbook(path)
    else:
        raise ValueError("Upload a file or paste the table")
    movements = movements_from_records(parse_rows(rows))
    return apply_control_rules(movements)


def build_groups(movements, kind):
    groups = defaultdict(list)
    for movement in movements:
        if movement["kind"] == kind:
            groups[movement["group"]].append(movement)
    return dict(sorted(groups.items()))


def build_partb_groups(movements, references=None):
    """Group fiches by ETP + stable project + month + category.

    A N° Bon de Sortie is a document number, not a project identity: projects
    are separated even when that number is filled. The SECTION INTERNE category
    is the explicit exception: all of its lines are merged into one fiche per
    month, regardless of ETP or source project.
    """
    if references is None:
        references = load_reference()
    groups = defaultdict(list)
    for movement in movements:
        if movement.get("kind") != "enterprise":
            continue
        entity = fg.as_text(movement.get("group") or movement.get("entity") or SECTION_CATEGORY).partition("||")[0] or SECTION_CATEGORY
        entity = SECTION_CATEGORY if is_internal_entity(entity) else entity
        category = normalize_category(classify_movement(movement))
        month = movement_month(movement)
        project_name = project_title(movement, references)
        key = fg.as_text(movement.get("project_key") or project_key(movement)).strip() or project_key(movement)
        internal = internal_service_description(movement) or category == SECTION_CATEGORY
        if category == SECTION_CATEGORY:
            entity = SECTION_CATEGORY
            key = SECTION_MONTHLY_KEY
            project_name = section_month_title(month)
            internal = True
            other_note = f"{SECTION_DISPLAY} : regroupement mensuel de toutes les lignes internes."
        elif category == "CMP":
            other_note = f"Lot CMP : {project_name}"
        else:
            other_note = ""
        item = dict(movement)
        item["category"] = category
        item["project_name"] = project_name
        item["project_key"] = key
        item["section_interne"] = internal
        item["has_bon_de_sortie"] = has_bon_de_sortie(movement)
        item["other_note"] = other_note
        item["month"] = month
        groups[(entity, category, key, month)].append(item)
    return dict(sorted(groups.items(), key=lambda entry: entry[0]))


def count_partb_groups(movements):
    return len(build_partb_groups(movements))


def template_examples(template_path):
    workbook = openpyxl.load_workbook(template_path, read_only=True, data_only=True)
    examples = {}
    for sheet in workbook.worksheets:
        if sheet.title.strip().upper().startswith("01"):
            continue
        rows = [list(row) for row in sheet.iter_rows(values_only=True)]
        provider_row = None
        provider_col = None
        provider_name = None
        for index, row in enumerate(rows):
            for column, value in enumerate(row[:4]):
                text = fg.as_text(value).strip()
                if not text or len(text) > 60:
                    continue
                upper = text.upper()
                if not (re.search(r"\b(ETP|SARL|EURL)\b", upper) or "EXEMPLE" in upper):
                    continue
                name = extract_entity(text) or normalize_entity(text)
                if name and "EXEMPLE" in name:
                    provider_row, provider_col, provider_name = index, column, name
                    break
            if provider_row is not None:
                break
        if provider_row is None:
            continue

        metadata = {}
        labels = ["contrat", "bc", "ods", "facture", "annexe"]
        for offset, label in zip([1, 2, 3, 4, 6], labels):
            column = provider_col + offset
            metadata[label] = fg.as_text(rows[provider_row][column]) if column < len(rows[provider_row]) else ""

        header_index = None
        columns = {}
        for index in range(max(0, provider_row - 4), min(len(rows), provider_row + 4)):
            detected = {}
            for column, value in enumerate(rows[index]):
                key = normalize_key(value)
                if "article" in key and "article" not in detected:
                    detected["article"] = column
                elif key == "designation":
                    detected["designation"] = column
                elif key == "unite":
                    detected["unit"] = column
                elif key == "quantite":
                    detected["quantity"] = column
                elif "prix unitaire" in key:
                    detected["price"] = column
            if "article" in detected and "quantity" in detected and "price" in detected:
                header_index, columns = index, detected
                break

        works = []
        if header_index is not None:
            for row in rows[header_index + 3 :]:
                first = fg.as_text(row[0] if row else "")
                if first.upper().startswith("TOTAL") and works:
                    break

                def cell(name):
                    column = columns.get(name)
                    return row[column] if column is not None and column < len(row) else None

                article = fg.as_text(cell("article"))
                quantity = fg.as_float(cell("quantity"))
                price = fg.as_float(cell("price"))
                if not article or (quantity == 0 and price == 0):
                    continue
                works.append(
                    {
                        "article": article,
                        "designation": fg.as_text(cell("designation")),
                        "unit": fg.as_text(cell("unit")),
                        "quantity": quantity,
                        "price": price,
                    }
                )
        examples[provider_name] = {"metadata": metadata, "works": works}

    workbook.close()
    return examples


def net_amount(movements):
    total = 0.0
    for movement in movements:
        movement_type = movement["type"].lower()
        value = abs(movement["quantity"]) * movement["price"]
        if "reintegration" in movement_type or "reversement" in movement_type:
            total -= value
        elif "ajustement" in movement_type:
            total += value
        elif "sortie" in movement_type:
            total += value
    return total


def equipment_works(movements):
    aggregated = {}
    for movement in movements:
        movement_type = movement["type"].lower()
        if "sortie" in movement_type:
            sign = 1
        elif "reintegration" in movement_type or "reversement" in movement_type:
            sign = -1
        else:
            continue
        entry = aggregated.setdefault(
            movement["article"],
            {"designation": movement["designation"], "unit": movement["unit"], "quantity": 0.0, "price": movement["price"]},
        )
        entry["quantity"] += sign * abs(movement["quantity"])
        if not entry["price"]:
            entry["price"] = movement["price"]
    works = []
    for article, entry in aggregated.items():
        if entry["quantity"] <= 0 or not article:
            continue
        works.append(
            {
                "article": fg.format_article(article),
                "designation": entry["designation"],
                "unit": entry["unit"],
                "quantity": round(entry["quantity"], 3),
                "price": entry["price"],
            }
        )
    return works


def amount_in_words(value):
    value = round(float(value), 2)
    integer = int(value)
    cents = int(round((value - integer) * 100))
    text = num2words(integer, lang="fr").upper()
    result = f"{text} DINARS ALGÉRIENS"
    if cents:
        result += f" ET {num2words(cents, lang='fr').upper()} CENTIMES"
    return result


def add_words_row(source, target, row, amount):
    fg.style_row(source, target, 286, row)
    target.cell(row, 1, f"Montant TTC en lettres : {amount_in_words(amount)}")
    try:
        target.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    except Exception:
        pass


def add_logo(sheet, anchor="A1", width=250, height=60):
    if LOGO_PATH.exists():
        logo = ExcelImage(str(LOGO_PATH))
        logo.width = width
        logo.height = height
        sheet.add_image(logo, anchor)


def first_date(movements):
    dates = [movement.get("date") or movement.get("created") for movement in movements]
    dates = [str(date) for date in dates if date and str(date).strip() and str(date).strip() != "/"]
    return dates[0] if dates else ""


def render_fiche(movements, options, template_path, examples, template_workbook=None, target_workbook=None, sheet_title=None):
    if not movements:
        raise ValueError("No movements to render")
    articles = fg.build_part_b(movements)
    if not articles:
        raise ValueError("No sortie/reintegration movements found")

    owns_template = template_workbook is None
    if owns_template:
        template_workbook = openpyxl.load_workbook(template_path, data_only=False)
    if target_workbook is None:
        output_workbook = openpyxl.Workbook()
        source, target = fg.prepare_sheet(template_workbook, output_workbook)
    else:
        output_workbook = target_workbook
        target = output_workbook.create_sheet(sheet_title or "Fiche")
        source, target = fg.prepare_sheet(template_workbook, output_workbook, target, set_title=False)
    add_logo(target)

    kind = options.get("kind", "enterprise")
    group = options.get("group", "")
    entity, _, code = group.partition("||")
    if not code:
        entity = group
        code = options.get("code_override", "")
    period = options.get("period", "2026")

    target["A6"] = "DOT : WILAYA"
    target["A7"] = f"PERIODE :{period}"
    target["A8"] = f"N° : {options.get('number', '')}"

    if kind == "client":
        target["A9"] = f"Client / Agence : {entity}"
        target["A10"] = f"Référence ODN : {code}"
        target["A11"] = f"Date : {options.get('date', '')}"
        target["A15"] = entity
        target["B15"] = "N° Client"
        target["C15"] = "Référence ODN"
        target["D15"] = "Date raccordement"
        target["E15"] = "Réf Bon de Sortie"
        target["F15"] = "Agence ACTEL"
        works = equipment_works(movements)
    else:
        descriptions = [movement["description"] for movement in movements if movement["description"]]
        title_hint = options.get("title") or (descriptions[0] if descriptions else entity)
        reference = match_reference(entity, title_hint)
        if reference and not options.get("title") and reference.get("Intitulé Projet"):
            title_hint = reference["Intitulé Projet"]
        target["A9"] = f"Intitulé du projet : {title_hint}"
        target["A10"] = f"code action projet : {code}"
        target["A11"] = f"date lancement du projet : {options.get('launch_date') or first_date(movements)}"
        example = examples.get(entity, {})
        metadata = dict(example.get("metadata", {}))
        if reference:
            metadata.update({
                "contrat": reference.get("N° Contrat") or metadata.get("contrat", ""),
                "bc": reference.get("N° BC") or metadata.get("bc", ""),
                "ods": reference.get("N° ODS") or metadata.get("ods", ""),
                "annexe": reference.get("Annexe") or metadata.get("annexe", ""),
            })
        target["A15"] = reference.get("Nom ETP", entity) if reference else entity
        target["B15"] = metadata.get("contrat", "")
        target["C15"] = metadata.get("bc", "")
        target["D15"] = metadata.get("ods", "")
        target["E15"] = metadata.get("facture", "")
        target["F15"] = metadata.get("annexe", "")
        works = example.get("works") or equipment_works(movements)
        if not works:
            works = [{"article": "", "designation": "", "unit": "", "quantity": 0, "price": 0} for _ in range(3)]

    part_a_total_row = fg.fill_part_a(source, target, works)
    summary = fg.fill_part_b(source, target, articles, part_a_total_row, part_a_total_row)

    part_a_ht = sum(fg.as_float(work.get("quantity")) * fg.as_float(work.get("price")) for work in works)
    invoice_ht = part_a_ht if part_a_ht > 0 else net_amount(movements)
    part_a_ttc = invoice_ht * 1.19
    add_words_row(source, target, summary["part_b_rows"] + part_a_total_row + 4, part_a_ttc)

    output = None
    if target_workbook is None:
        output = io.BytesIO()
        output_workbook.save(output)
        output.seek(0)
    if owns_template:
        template_workbook.close()

    summary.update(
        {
            "kind": kind,
            "entity": entity,
            "code": code,
            "period": period,
            "movements": len(movements),
            "net_ht": net_amount(movements),
            "part_a_ht": invoice_ht,
            "part_a_ttc": part_a_ttc,
            "words": amount_in_words(part_a_ttc),
        }
    )
    return output, summary


def summary_workbook(rows):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Synthèse"
    add_logo(sheet, "A1", 220, 53)
    sheet["A4"] = "ETAT RECAPITULATIF GLOBAL"
    sheet["A4"].font = openpyxl.styles.Font(bold=True, size=14, color="0055A5")
    sheet.append([])
    sheet.append([])
    sheet.append([])
    sheet.append([])
    headers = ["Type", "Entité / Agence", "Code / ODN", "Période", "Nb mouvements", "Fournitures HT net", "Facture HT", "TVA 19%", "Facture TTC", "Montant en lettres"]
    sheet.append(headers)
    for cell in sheet[5]:
        cell.font = openpyxl.styles.Font(bold=True)
    for item in rows:
        sheet.append(
            [
                item["kind"],
                item["entity"],
                item["code"],
                item["period"],
                item["movements"],
                round(item["net_ht"], 2),
                round(item["part_a_ht"], 2),
                round(item["part_a_ht"] * 0.19, 2),
                round(item["part_a_ttc"], 2),
                item["words"],
            ]
        )
    for column, width in enumerate([14, 28, 18, 12, 14, 20, 16, 14, 16, 60], start=1):
        sheet.column_dimensions[openpyxl.utils.get_column_letter(column)].width = width
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


def safe_sheet_name(group, used):
    base = group.replace("||", " - ")
    base = re.sub(r"[\\/*?:\[\]]", " ", base)
    base = re.sub(r"\s+", " ", base).strip()[:31] or "Fiche"
    name = base
    suffix = 2
    while name in used:
        marker = f"~{suffix}"
        name = base[: 31 - len(marker)] + marker
        suffix += 1
    used.add(name)
    return name


def generate_merged_file(movements, options, template_path, output_path, min_count=1, kind="enterprise"):
    output_path = Path(output_path)
    examples = template_examples(template_path)
    template_workbook = openpyxl.load_workbook(template_path, data_only=False)
    merged_workbook = openpyxl.Workbook()
    merged_workbook.remove(merged_workbook.active)

    counts = defaultdict(int)
    for movement in movements:
        if movement["kind"] == kind:
            counts[movement["group"]] += 1

    used_names = set()
    summary_rows = []
    for group, count in sorted(counts.items()):
        if count < min_count:
            continue
        selected = [movement for movement in movements if movement["kind"] == kind and movement["group"] == group]
        item_options = dict(options)
        item_options["kind"] = kind
        item_options["group"] = group
        if kind == "enterprise":
            codes = sorted({movement["project"] for movement in selected if movement["project"]})
            item_options["code_override"] = group_code_label(selected, codes)
        try:
            _, summary = render_fiche(
                selected,
                item_options,
                template_path,
                examples,
                template_workbook=template_workbook,
                target_workbook=merged_workbook,
                sheet_title=safe_sheet_name(group, used_names),
            )
        except ValueError:
            continue
        summary_rows.append(summary)

    template_workbook.close()
    merged_workbook.save(output_path)
    return summary_rows


def group_code_label(selected, codes=None):
    """Project code shown on a fiche, without placeholder or multi-project text."""
    codes = sorted({str(value).strip() for value in (codes or []) if str(value).strip()}) if codes is not None else sorted(
        {str(m.get("project") or "").strip() for m in selected if str(m.get("project") or "").strip()}
    )
    if len(codes) == 1:
        return codes[0]
    odn = next((m.get("odn") for m in selected if m.get("odn")), "")
    if odn:
        return str(odn)
    key = next((m.get("project_key") for m in selected if m.get("project_key")), "")
    return str(key).partition("-")[2] if key else SECTION_DISPLAY


def storage_folder(filename, category=""):
    """Top-level folder for a generated fiche (legacy names included)."""
    upper = str(filename or "").upper()
    if upper.startswith(("CMP_SECTION_INTERNE", "SECTION_INTERNE", "AUTRES_SANS_ETP_SECTION_INTERNE", "AUTRES_AVEC_ETP")):
        return SECTION_CATEGORY
    return normalize_category(category)


def _partb_catalog_filename(entity, category, project_name, month, used_names):
    category = normalize_category(category)
    if category == SECTION_CATEGORY:
        month_part = "MOIS_NON_RENSEIGNE" if month == "SANS_MOIS" else safe_component(month, 7)
        base = f"SECTION_INTERNE__{month_part}"
    elif category == "CMP":
        base = "__".join(
            (
                "CMP_SECTION_INTERNE",
                f"SECTION_{safe_component(project_name, 80)}",
                safe_component(month, 7),
            )
        )
    else:
        base = "__".join(
            (
                safe_component(category, 24),
                safe_component(month, 7),
                safe_component(project_name, 44),
                safe_component(entity, 30),
            )
        )
    filename = base + ".xlsx"
    if filename in used_names:
        digest = hashlib.sha1(base.encode("utf-8")).hexdigest()[:8]
        filename = f"{base}_{digest}.xlsx"
    used_names.add(filename)
    return filename


def build_partb_catalog(movements, options, progress=None):
    """Build the searchable fiche index without writing Excel or PDF files."""
    references = load_reference()
    groups = build_partb_groups(movements, references)
    total = len(groups)

    def report(phase, current, entity=""):
        if progress:
            progress(
                {
                    "phase": phase,
                    "current": current,
                    "total": total,
                    "entity": entity,
                    "percent": round(current / total * 100, 1) if total else 100.0,
                }
            )

    report("prepare", 0)
    used_names = set()
    entries = []
    for index, ((entity, category, project_key, month), selected) in enumerate(groups.items(), start=1):
        project_name = selected[0]["project_name"]
        label = f"{entity} | {category} | {project_name} | {month}"
        report("index", index - 1, label)
        code = fiche_code(selected, category, month)
        period = f"{month[5:]}/{month[:4]}" if month != "SANS_MOIS" else infer_period(selected)
        item_options = {
            "period": period,
            "number": options.get("number", ""),
            "title": fiche_title(selected, project_name, references, category),
            "code": code,
            "launch_date": options.get("launch_date") or first_date(selected),
            "category": category,
            "project_name": project_name,
            "month": month,
            "other_note": fiche_note(selected, category, month),
        }
        filename = _partb_catalog_filename(entity, category, project_name, month, used_names)
        pdf_name = Path(filename).stem + ".pdf"
        folder_name = storage_folder(filename, category)
        folder = f"{safe_component(folder_name, 24)}/{safe_component(month, 7)}"
        key = "|".join((entity, category, project_key, month, filename))
        entries.append(
            {
                "id": hashlib.sha1(key.encode("utf-8")).hexdigest()[:16],
                "entity": SECTION_DISPLAY if is_internal_entity(entity) else entity,
                "display_entity": SECTION_DISPLAY if is_internal_entity(entity) else entity,
                "category": category,
                "storage_folder": folder_name,
                "project": project_name,
                "project_key": project_key,
                "month": month,
                "xlsx": filename,
                "xlsx_path": f"PartB_Excel/{folder}/{filename}",
                "pdf_path": f"PartB_PDF/{folder}/{pdf_name}",
                "group": [entity, category, project_key, month],
                "options": item_options,
                "has_xlsx": False,
                "has_pdf": False,
            }
        )
    report("complete", total)
    return entries


def generate_partb_files(movements, options, output_dir, progress=None):
    output_dir = Path(output_dir)
    excel_dir = output_dir / "PartB_Excel"
    pdf_dir = output_dir / "PartB_PDF"
    output_dir.mkdir(parents=True, exist_ok=True)
    for entry in output_dir.iterdir():
        if entry.name in ("PartB_Excel", "PartB_PDF"):
            continue
        if entry.is_dir():
            shutil.rmtree(entry)
        else:
            entry.unlink()
    for directory in (excel_dir, pdf_dir):
        if directory.exists():
            shutil.rmtree(directory)
        directory.mkdir(parents=True, exist_ok=True)

    references = load_reference()
    groups = build_partb_groups(movements, references)
    total = len(groups)

    def report(phase, current, entity=""):
        if progress:
            progress(
                {
                    "phase": phase,
                    "current": current,
                    "total": total,
                    "entity": entity,
                    "percent": round(current / total * 100, 1) if total else 100.0,
                }
            )

    report("prepare", 0)
    used_names = set()
    files = []
    for index, ((entity, category, project_key, month), selected) in enumerate(groups.items(), start=1):
        project_name = selected[0]["project_name"]
        label = f"{entity} | {category} | {project_name} | {month}"
        report("excel", index - 1, label)
        code = fiche_code(selected, category, month)
        period = f"{month[5:]}/{month[:4]}" if month != "SANS_MOIS" else infer_period(selected)
        item_options = {
            "period": period,
            "number": options.get("number", ""),
            "title": fiche_title(selected, project_name, references, category),
            "code": code,
            "launch_date": options.get("launch_date") or first_date(selected),
            "category": category,
            "project_name": project_name,
            "month": month,
            "other_note": fiche_note(selected, category, month),
        }
        articles = fg.build_part_b(selected)
        workbook = partb.build_workbook(selected, item_options, articles)
        filename = _partb_catalog_filename(entity, category, project_name, month, used_names)
        folder_name = storage_folder(filename, category)
        folder = f"{safe_component(folder_name, 24)}/{safe_component(month, 7)}"
        excel_path = excel_dir / folder / filename
        excel_path.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(excel_path)
        pdf_name = Path(filename).stem + ".pdf"
        pdf_path = pdf_dir / folder / pdf_name
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        latex.render_pdf(item_options, articles, pdf_path, LOGO_PATH)
        report("done_fiche", index, label)
        files.append(
            {
                "entity": SECTION_DISPLAY if is_internal_entity(entity) else entity,
                "display_entity": SECTION_DISPLAY if is_internal_entity(entity) else entity,
                "category": category,
                "project": project_name,
                "project_key": project_key,
                "month": month,
                "xlsx": filename,
                "storage_folder": folder_name,
                "xlsx_path": f"{excel_dir.name}/{folder}/{filename}",
                "pdf_path": f"{pdf_dir.name}/{folder}/{pdf_name}",
            }
        )
    report("complete", total)
    return files


def generate_files(movements, options, template_path, output_dir, min_count=1):
    output_dir = Path(output_dir)
    enterprise_dir = output_dir / "Factures_Entreprises"
    if enterprise_dir.exists():
        shutil.rmtree(enterprise_dir)
    client_dir = output_dir / "Factures_Clients"
    if client_dir.exists():
        for old_file in client_dir.glob("*.xlsx"):
            old_file.unlink()
    else:
        client_dir.mkdir(parents=True, exist_ok=True)

    enterprise_path = output_dir / "Factures_Entreprises.xlsx"
    if enterprise_path.exists():
        enterprise_path.unlink()
    summary_rows = generate_merged_file(movements, options, template_path, enterprise_path, min_count, "enterprise")

    examples = template_examples(template_path)
    template_workbook = openpyxl.load_workbook(template_path, data_only=False)
    counts = defaultdict(int)
    for movement in movements:
        if movement["kind"] == "client":
            counts[movement["group"]] += 1

    files = [
        {
            "kind": "enterprise",
            "group": "Toutes les fiches entreprises",
            "name": enterprise_path.name,
            "path": enterprise_path.name,
            "size": enterprise_path.stat().st_size,
            "count": len(summary_rows),
        }
    ]

    for index, (group, count) in enumerate(sorted(counts.items()), start=1):
        if count < min_count:
            continue
        selected = [movement for movement in movements if movement["kind"] == "client" and movement["group"] == group]
        item_options = dict(options)
        item_options["kind"] = "client"
        item_options["group"] = group
        try:
            output, summary = render_fiche(
                selected,
                item_options,
                template_path,
                examples,
                template_workbook=template_workbook,
            )
        except ValueError:
            continue

        safe = re.sub(r"[^A-Za-z0-9_\-]+", "_", group).strip("_")[:70]
        filename = f"Fiche_{index:04d}_{safe}.xlsx"
        (client_dir / filename).write_bytes(output.getvalue())
        files.append(
            {
                "kind": "client",
                "group": group.replace("||", " — "),
                "name": filename,
                "path": f"{client_dir.name}/{filename}",
                "size": len(output.getvalue()),
                "count": count,
            }
        )
        summary_rows.append(summary)

    template_workbook.close()
    summary_path = output_dir / "Etat_Recapitulatif_Global.xlsx"
    if summary_path.exists():
        summary_path.unlink()
    summary_path.write_bytes(summary_workbook(summary_rows).getvalue())
    files.append(
        {
            "kind": "summary",
            "group": "Etat récapitulatif global",
            "name": summary_path.name,
            "path": summary_path.name,
            "size": summary_path.stat().st_size,
            "count": 1,
        }
    )
    return summary_rows, files


def generate_bundle(movements, options, template_path, min_count=1):
    examples = template_examples(template_path)
    template_workbook = openpyxl.load_workbook(template_path, data_only=False)
    archive = io.BytesIO()
    summary_rows = []
    counts = defaultdict(int)
    for movement in movements:
        counts[(movement["kind"], movement["group"])] += 1

    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as bundle:
        bundle.writestr("Factures_Entreprises/.gitkeep", "")
        bundle.writestr("Factures_Clients/.gitkeep", "")
        for index, ((kind, group), count) in enumerate(sorted(counts.items()), start=1):
            if count < min_count:
                continue
            selected = [movement for movement in movements if movement["kind"] == kind and movement["group"] == group]
            item_options = dict(options)
            item_options["kind"] = kind
            item_options["group"] = group
            try:
                output, summary = render_fiche(
                    selected,
                    item_options,
                    template_path,
                    examples,
                    template_workbook=template_workbook,
                )
            except ValueError:
                continue
            safe = re.sub(r"[^A-Za-z0-9_\-]+", "_", group).strip("_")[:70]
            folder = "Factures_Entreprises" if kind == "enterprise" else "Factures_Clients"
            bundle.writestr(f"{folder}/Fiche_{index:04d}_{safe}.xlsx", output.getvalue())
            summary_rows.append(summary)

    template_workbook.close()
    bundle_bytes = io.BytesIO()
    with zipfile.ZipFile(bundle_bytes, "w", zipfile.ZIP_DEFLATED) as final:
        with zipfile.ZipFile(archive) as source_zip:
            for name in source_zip.namelist():
                final.writestr(name, source_zip.read(name))
        final.writestr("Etat_Recapitulatif_Global.xlsx", summary_workbook(summary_rows).getvalue())
    bundle_bytes.seek(0)
    return bundle_bytes, summary_rows
