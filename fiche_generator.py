import io
import re
import zipfile
from collections import defaultdict
from copy import copy

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.utils.indexed_list import IndexedList

CODE_RE = re.compile(r"\b\d{2}[A-Z]{2}\d{8}\b")
ODN_RE = re.compile(r"\b\d{7}\b")
BON_RE = re.compile(r"\b([A-Z]+\s*\d+/\d{4})\b")
TEMPLATE_SHEET = "CANEVAS2"
MOVEMENT_SHEET = "Feuil1"


def extract_project_code(*values):
    for value in values:
        if value is None:
            continue
        match = CODE_RE.search(str(value))
        if match:
            return match.group()
    return None


def extract_odn(*values):
    for value in values:
        if value is None:
            continue
        match = ODN_RE.search(str(value))
        if match:
            return match.group()
    return None


def short_bon(value):
    text = "" if value is None else str(value).strip()
    match = BON_RE.search(text)
    if match:
        return re.sub(r"\s+", "", match.group(1))
    match = re.match(r"^([^\s(]+)", text)
    return match.group(1) if match else ""


def format_article(code):
    if code is None:
        return ""
    return str(code).strip().replace(".", ",")


def as_float(value):
    if value is None or value == "":
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        pass
    text = str(value).strip().replace("\xa0", " ").replace("’", " ")
    if text in ("", "/", "-", "#VALUE!", "N/A"):
        return 0.0
    text = text.replace(" ", "")
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return float(text)
    except (TypeError, ValueError):
        return 0.0


def as_text(value):
    if value is None:
        return ""
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    return str(value)


def load_movements(source_path, code_mode="project"):
    workbook = openpyxl.load_workbook(source_path, read_only=True, data_only=True)
    sheet = workbook[MOVEMENT_SHEET]
    movements = []
    for row in sheet.iter_rows(min_row=7, values_only=True):
        values = list(row) + [None] * 12
        if not any(value is not None for value in values[:12]):
            continue
        num_bs, ref, description, transaction, movement_type, movement_date, article, designation, unit, quantity, price, _ = values[:12]
        project = extract_project_code(ref, description)
        odn = extract_odn(description, ref)
        movements.append(
            {
                "num_bs": as_text(num_bs),
                "ref": as_text(ref),
                "description": as_text(description),
                "transaction": as_text(transaction),
                "type": as_text(movement_type),
                "date": as_text(movement_date),
                "article": as_text(article),
                "designation": as_text(designation),
                "unit": as_text(unit),
                "quantity": as_float(quantity),
                "price": as_float(price),
                "project": project,
                "odn": odn,
                "group": odn if code_mode == "odn" else project,
            }
        )
    workbook.close()
    return movements


def list_projects(source_path, code_mode="project"):
    counts = defaultdict(int)
    for movement in load_movements(source_path, code_mode):
        if movement["group"]:
            counts[movement["group"]] += 1
    return [{"code": code, "count": count} for code, count in sorted(counts.items())]


def default_works(template_path):
    workbook = openpyxl.load_workbook(template_path, read_only=True, data_only=True)
    sheet = workbook[TEMPLATE_SHEET]
    works = []
    for row in range(16, 26):
        article = sheet.cell(row, 7).value
        designation = sheet.cell(row, 8).value
        if not article and not designation:
            continue
        works.append(
            {
                "article": as_text(article),
                "designation": as_text(designation),
                "unit": as_text(sheet.cell(row, 9).value),
                "quantity": as_float(sheet.cell(row, 11).value),
                "price": as_float(sheet.cell(row, 13).value),
            }
        )
    workbook.close()
    return works


def build_part_b(movements):
    articles = {}
    for movement in movements:
        article_code = movement["article"]
        if not article_code:
            continue
        entry = articles.setdefault(
            article_code,
            {
                "designation": movement["designation"],
                "unit": movement["unit"],
                "sorties": [],
                "reintegrations": [],
                "adjustments": [],
            },
        )
        if not entry["designation"] and movement["designation"]:
            entry["designation"] = movement["designation"]
        item = {
            "bon": movement["num_bs"] or movement["ref"],
            "transaction": movement["transaction"],
            "date": movement["date"],
            "quantity": abs(movement["quantity"]),
            "price": movement["price"],
            "description": movement["description"],
        }
        movement_type = as_text(movement["type"]).lower()
        movement_type = movement_type.replace("é", "e").replace("è", "e").replace("ê", "e")
        if "reintegration" in movement_type or "reversement" in movement_type:
            item["bon"] = short_bon(item["bon"])
            entry["reintegrations"].append(item)
        elif "ajustement" in movement_type:
            entry["adjustments"].append(item)
        elif "sortie" in movement_type:
            entry["sorties"].append(item)
    return articles


def copy_cell_style(source, target):
    source_style = getattr(source, "_style", None)
    if source_style is not None:
        target._style = copy(source_style)
        return
    if source.has_style:
        target.font = copy(source.font)
        target.fill = copy(source.fill)
        target.border = copy(source.border)
        target.alignment = copy(source.alignment)
        target.protection = copy(source.protection)
    target.number_format = source.number_format


def prepare_sheet(template_workbook, target_workbook, target=None, set_title=True):
    source = template_workbook[TEMPLATE_SHEET]
    target = target if target is not None else target_workbook.active
    if set_title:
        target.title = TEMPLATE_SHEET

    for attribute in (
        "_fonts",
        "_fills",
        "_borders",
        "_alignments",
        "_protections",
        "_number_formats",
        "_cell_styles",
    ):
        setattr(target_workbook, attribute, IndexedList(list(getattr(template_workbook, attribute))))

    max_style_column = 26
    for row in range(1, 16):
        for column in range(1, max_style_column + 1):
            source_cell = source.cell(row, column)
            target_cell = target.cell(row, column)
            target_cell.value = source_cell.value
            copy_cell_style(source_cell, target_cell)

    for key, dimension in source.column_dimensions.items():
        target.column_dimensions[key].width = dimension.width
        target.column_dimensions[key].hidden = dimension.hidden
        target.column_dimensions[key].bestFit = dimension.bestFit

    for row in range(1, 16):
        if source.row_dimensions[row].height is not None:
            target.row_dimensions[row].height = source.row_dimensions[row].height

    for merged in source.merged_cells.ranges:
        if merged.min_row <= 15 and merged.max_row <= 15:
            target.merge_cells(
                start_row=merged.min_row,
                start_column=merged.min_col,
                end_row=merged.max_row,
                end_column=merged.max_col,
            )

    target.page_setup.orientation = source.page_setup.orientation
    target.page_setup.paperSize = source.page_setup.paperSize
    target.page_setup.fitToWidth = source.page_setup.fitToWidth
    target.page_setup.fitToHeight = source.page_setup.fitToHeight
    target.page_margins = copy(source.page_margins)
    if source.sheet_properties.pageSetUpPr is not None:
        target.sheet_properties.pageSetUpPr = copy(source.sheet_properties.pageSetUpPr)
    target.print_options = copy(source.print_options)
    target.sheet_view.showGridLines = source.sheet_view.showGridLines

    return source, target


def style_row(source, target, source_row, target_row, max_column=26):
    for column in range(1, max_column + 1):
        copy_cell_style(source.cell(source_row, column), target.cell(target_row, column))
    if source.row_dimensions[source_row].height is not None:
        target.row_dimensions[target_row].height = source.row_dimensions[source_row].height


def fill_header(target, options, selected_movements):
    target["A6"] = "DOT : WILAYA"
    target["A7"] = f"PERIODE :{options.get('period') or ''}"
    target["A8"] = f"N° : {options.get('number') or ''}"
    target["A9"] = f"Intitulé du projet : {options.get('title') or ''}"
    target["A10"] = f"code action projet : {options.get('code') or ''}"
    target["A11"] = f"date lancement du projet : {options.get('launch_date') or ''}"

    target["A15"] = options.get("prestataire") or ""
    target["B15"] = options.get("contrat") or ""
    target["C15"] = options.get("bc") or ""
    target["D15"] = options.get("ods") or ""
    target["E15"] = options.get("facture") or ""
    target["F15"] = options.get("annexe") or ""
    if not options.get("title"):
        descriptions = [movement["description"] for movement in selected_movements if movement["description"]]
        if descriptions:
            target["A9"] = f"Intitulé du projet : {descriptions[0]}"


def fill_part_a(source, target, works):
    start_row = 16
    for offset, work in enumerate(works):
        row = start_row + offset
        style_row(source, target, 16, row)
        target.cell(row, 7, work.get("article", ""))
        target.cell(row, 8, work.get("designation", ""))
        target.cell(row, 9, work.get("unit", ""))
        target.cell(row, 11, as_float(work.get("quantity")))
        target.cell(row, 13, as_float(work.get("price")))
        target.cell(row, 15, f"=K{row}*M{row}")
        target.cell(row, 16, f"=O{row}*0.19")
        target.cell(row, 19, f"=O{row}+P{row}")

    total_row = start_row + len(works)
    style_row(source, target, 26, total_row)
    target.cell(total_row, 1, "TOTAL")
    target.cell(total_row, 15, f"=SUM(O{start_row}:O{total_row - 1})")
    target.cell(total_row, 16, f"=O{total_row}*0.19")
    target.cell(total_row, 19, f"=O{total_row}+P{total_row}")
    target["V15"] = f"=S{total_row}"
    return total_row


def fill_part_b(source, target, articles, total_row, part_a_total_row):
    header_1 = total_row + 1
    header_2 = total_row + 2
    data_start = total_row + 3

    style_row(source, target, 27, header_1)
    style_row(source, target, 28, header_2)
    for column in range(1, 25):
        target.cell(header_1, column, source.cell(27, column).value)
        target.cell(header_2, column, source.cell(28, column).value)
    offset = header_1 - 27
    for merged in source.merged_cells.ranges:
        if merged.min_row in (27, 28) and merged.max_row in (27, 28):
            target.merge_cells(
                start_row=merged.min_row + offset,
                start_column=merged.min_col,
                end_row=merged.max_row + offset,
                end_column=merged.max_col,
            )

    row = data_start
    first_data_row = data_start
    article_totals = []
    sortie_grand_total = 0.0
    reintegration_grand_total = 0.0

    for article_code, article in articles.items():
        sorties = article["sorties"]
        reintegrations = article["reintegrations"]
        adjustments = article["adjustments"]
        line_count = max(len(sorties), len(reintegrations), len(adjustments), 1)
        start = row
        end = row + line_count - 1

        for offset in range(line_count):
            style_row(source, target, 29, row)
            copy_cell_style(source.cell(29, 1), target.cell(row, 1))
            copy_cell_style(source.cell(29, 8), target.cell(row, 8))

            if offset < len(sorties):
                item = sorties[offset]
                target.cell(row, 9, item["bon"])
                target.cell(row, 10, item["transaction"])
                target.cell(row, 11, item["quantity"])
                target.cell(row, 12, item["price"])
                target.cell(row, 13, f"=K{row}*L{row}")
                sortie_grand_total += item["quantity"] * item["price"]
            if offset < len(reintegrations):
                item = reintegrations[offset]
                target.cell(row, 14, item["bon"])
                target.cell(row, 15, item["quantity"])
                target.cell(row, 16, item["price"])
                target.cell(row, 17, f"=O{row}*P{row}")
                reintegration_grand_total += item["quantity"] * item["price"]
            if offset < len(adjustments):
                item = adjustments[offset]
                target.cell(row, 18, item["transaction"] or item["bon"])
                target.cell(row, 19, item["quantity"] if item["quantity"] else f"=K{row}-O{row}")
                value = item["quantity"] * item["price"]
                if value >= 0:
                    target.cell(row, 20, value)
                else:
                    target.cell(row, 21, abs(value))
            else:
                target.cell(row, 18, None)
                target.cell(row, 19, f"=K{row}-O{row}")
                target.cell(row, 20, f"=M{row}-Q{row}")
            for column in (15, 16, 17, 21):
                if target.cell(row, column).value is None:
                    target.cell(row, column, 0)
            row += 1

        target.cell(start, 1, format_article(article_code))
        target.cell(start, 8, article["designation"])
        if end > start:
            target.merge_cells(start_row=start, start_column=1, end_row=end, end_column=1)
            target.merge_cells(start_row=start, start_column=8, end_row=end, end_column=8)

        article_totals.append((start, end))

    total_row_b = row
    style_row(source, target, 286, total_row_b)
    target.cell(total_row_b, 1, "Total")
    target.cell(total_row_b, 13, f"=SUM(M{first_data_row}:M{total_row_b - 1})")
    target.cell(total_row_b, 17, f"=SUM(Q{first_data_row}:Q{total_row_b - 1})")
    target.cell(total_row_b, 20, f"=SUM(T{first_data_row}:T{total_row_b - 1})")

    first_start, first_end = article_totals[0] if article_totals else (first_data_row, first_data_row)
    target.cell(first_start, 22, f"=SUM(T{first_data_row}:T{total_row_b - 1})")
    target.cell(first_start, 23, f"=O{part_a_total_row}")
    target.cell(first_start, 24, f"=V{first_start}+W{first_start}")
    for column in (22, 23, 24):
        target.cell(first_start, column).number_format = "#,##0.00"

    return {
        "part_b_rows": total_row_b - first_data_row,
        "sortie_total": sortie_grand_total,
        "reintegration_total": reintegration_grand_total,
    }


def generate_fiche(source_path, template_path, options, movements=None, template_workbook=None):
    code_mode = options.get("code_mode", "project")
    if movements is None:
        movements = load_movements(source_path, code_mode)
    project = options.get("code")
    if not project:
        raise ValueError("Project code is required")

    if options.get("_preselected"):
        selected = movements
    else:
        selected = [movement for movement in movements if movement["group"] == project]
    if not selected:
        raise ValueError(f"No movements found for project {project}")

    articles = build_part_b(selected)
    if not articles:
        raise ValueError(f"No sortie/reintegration movements found for project {project}")

    owns_template = template_workbook is None
    if owns_template:
        template_workbook = openpyxl.load_workbook(template_path, data_only=False)
    output_workbook = openpyxl.Workbook()
    source, target = prepare_sheet(template_workbook, output_workbook)

    fill_header(target, options, selected)
    works = options.get("works")
    if works is None:
        works = default_works(template_path)
    part_a_total_row = fill_part_a(source, target, works)
    summary = fill_part_b(source, target, articles, part_a_total_row, part_a_total_row)

    output = io.BytesIO()
    output_workbook.save(output)
    output.seek(0)
    if owns_template:
        template_workbook.close()
    return output, summary


def generate_all(source_path, template_path, options, min_count=1):
    code_mode = options.get("code_mode", "project")
    movements = load_movements(source_path, code_mode)
    counts = defaultdict(int)
    for movement in movements:
        if movement["group"]:
            counts[movement["group"]] += 1

    template_workbook = openpyxl.load_workbook(template_path, data_only=False)
    works = options.get("works")
    if works is None:
        works = default_works(template_path)

    grouped = defaultdict(list)
    for movement in movements:
        if movement["group"]:
            grouped[movement["group"]].append(movement)

    archive = io.BytesIO()
    generated = 0
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as bundle:
        for code, count in sorted(counts.items()):
            if count < min_count:
                continue
            item_options = dict(options)
            item_options["code"] = code
            item_options["works"] = works
            item_options["_preselected"] = True
            try:
                output, _ = generate_fiche(
                    source_path,
                    template_path,
                    item_options,
                    movements=grouped[code],
                    template_workbook=template_workbook,
                )
            except ValueError:
                continue
            bundle.writestr(f"Fiche_de_projet_{code}.xlsx", output.getvalue())
            generated += 1

    template_workbook.close()
    archive.seek(0)
    return archive, generated
