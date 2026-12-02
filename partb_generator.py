import sys
from pathlib import Path

import openpyxl
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import columns
import fiche_generator as fg

LOGO_PATH = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / "static" / "algerie_telecom.png"
NUMBER_FORMAT = "# ##0,00"
QUANTITY_FORMAT = "# ##0,###"
THIN = Side(style="thin", color="808080")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
GRAY = PatternFill("solid", fgColor="D9D9D9")
WHITE = PatternFill("solid", fgColor="FFFFFF")

WIDTHS = columns.excel_widths()
HEADERS = columns.headers()


def cell(worksheet, coordinate, value=None, bold=False, size=9, fill=None, align="center", wrap=False, number_format=None):
    target = worksheet[coordinate]
    if value is not None:
        target.value = value
    target.font = Font(name="Calibri", size=size, bold=bold)
    target.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    target.border = BORDER
    if fill:
        target.fill = fill
    if number_format:
        target.number_format = number_format
    return target


def merge_block(worksheet, cell_range, value=None, fill=None, bold=False, size=9, align="center", wrap=False):
    worksheet.merge_cells(cell_range)
    start = cell_range.split(":")[0]
    target = cell(worksheet, start, value, bold=bold, size=size, fill=fill, align=align, wrap=wrap)
    return target


def write_header(worksheet, options, custom_headers=None):
    custom_names = list(custom_headers if custom_headers is not None else options.get("custom_headers") or [])
    custom_names = custom_names[: columns.MAX_CUSTOM_COLUMNS]
    headers_map = columns.headers(custom_names)
    last_column = columns.last_letter(len(custom_names))
    merge_block(worksheet, "A1:D4", fill=WHITE)
    merge_block(worksheet, "A5:D5", "Toujours plus proche", size=8, align="center")
    merge_block(
        worksheet,
        "E1:J5",
        "Procédure de suivi et de comptabilisation des projets propre à Algérie télécom",
        fill=WHITE,
        bold=True,
        size=10,
        wrap=True,
    )
    merge_block(worksheet, f"K1:{last_column}2", "Réf : AT-DG-DSPE- DOP PR N°33-2023", fill=WHITE, bold=True, size=8)
    merge_block(worksheet, f"K3:{last_column}3", "Version : 1.0", fill=WHITE, bold=True, size=8)
    merge_block(worksheet, f"K4:{last_column}4", "Date : 19/10/2023", fill=WHITE, bold=True, size=8)
    merge_block(worksheet, f"K5:{last_column}5", fill=WHITE)
    worksheet.oddHeader.right.text = "Page &P sur &N"
    worksheet.oddHeader.right.size = 8
    worksheet.oddHeader.right.font = "Calibri,Bold"

    if LOGO_PATH.exists():
        image = ExcelImage(str(LOGO_PATH))
        image.width = 150
        image.height = 71
        worksheet.add_image(image, "A1")

    merge_block(worksheet, f"A7:{last_column}7", "Annexe n°2 :", bold=True, size=10, align="left")
    merge_block(
        worksheet,
        f"A8:{last_column}8",
        "Canevas 2 : Etat des mouvements de stocks (par projet)",
        bold=True,
        size=12,
    )

    metadata = [
        f"DOT : {options.get('dot', 'WILAYA')}",
        f"PERIODE :{options.get('period', '')}",
        f"N° (*) : {options.get('number', '')}",
        f"Intitulé du projet : {options.get('title', '')}",
        f"Code action projet : {options.get('code', '')}",
        f"Date lancement du projet : {options.get('launch_date', '')}",
    ]
    if options.get("other_note"):
        metadata.append(options["other_note"])
    for row, text in enumerate(metadata, start=10):
        merge_block(worksheet, f"A{row}:{last_column}{row}", text, bold=True, size=9, align="left")

    merges = ["A17:A18", "B17:B18", "C17:G17", "H17:K17", "L17:O17", "P17:P18"]
    custom_letters = columns.custom_letters(len(custom_names))
    if custom_letters:
        merges.append(f"{custom_letters[0]}17:{custom_letters[-1]}17")
    for cell_range in merges:
        worksheet.merge_cells(cell_range)
    for coordinate, text in headers_map.items():
        cell(worksheet, coordinate, text, bold=True, size=8, fill=GRAY, wrap=True)
    worksheet["P17"].font = Font(name="Calibri", size=9, bold=True, color="000000")
    worksheet["P18"].fill = GRAY
    worksheet["P18"].border = BORDER
    worksheet["P18"].font = Font(name="Calibri", size=9, bold=True, color="000000")
    worksheet.row_dimensions[17].height = 48
    worksheet.row_dimensions[18].height = 32


def write_rows(worksheet, articles, start_row=19, custom_headers=None):
    custom_names = list(custom_headers or [])[: columns.MAX_CUSTOM_COLUMNS]
    custom_count = len(custom_names)
    total_columns = columns.total_columns(custom_count)
    row = start_row
    for code, article in articles.items():
        sorties = article["sorties"]
        reintegrations = article["reintegrations"]
        adjustments = article["adjustments"]
        customs = article.get("customs") or []
        line_count = max(len(sorties), len(reintegrations), len(adjustments), len(customs), 1)
        first = row
        last = row + line_count - 1
        for offset in range(line_count):
            for column in range(1, total_columns + 1):
                cell(worksheet, f"{get_column_letter(column)}{row}")
            for column in (5, 13):
                worksheet.cell(row, column).number_format = QUANTITY_FORMAT
            for column in (6, 7, 10, 11, 14, 15, 16):
                worksheet.cell(row, column).number_format = NUMBER_FORMAT
            if offset < len(sorties):
                item = sorties[offset]
                worksheet.cell(row, 3, item["bon"])
                worksheet.cell(row, 4, item["transaction"])
                worksheet.cell(row, 5, fg.as_float(item["quantity"]))
                worksheet.cell(row, 6, fg.as_float(item["price"]))
                worksheet.cell(row, 7, f"=E{row}*F{row}")
            else:
                worksheet.cell(row, 7, None)
            if offset < len(reintegrations):
                item = reintegrations[offset]
                worksheet.cell(row, 8, item["bon"])
                worksheet.cell(row, 9, fg.as_float(item["quantity"]))
                worksheet.cell(row, 10, fg.as_float(item["price"]))
                worksheet.cell(row, 11, f"=I{row}*J{row}")
            else:
                worksheet.cell(row, 9, None)
                worksheet.cell(row, 10, None)
                worksheet.cell(row, 11, None)
            if offset < len(adjustments):
                item = adjustments[offset]
                value = fg.as_float(item["quantity"]) * fg.as_float(item["price"])
                worksheet.cell(row, 12, item["transaction"] or item["bon"])
                worksheet.cell(row, 13, fg.as_float(item["quantity"]))
                if value >= 0:
                    worksheet.cell(row, 14, value)
                else:
                    worksheet.cell(row, 15, abs(value))
            else:
                worksheet.cell(row, 12, None)
                worksheet.cell(row, 13, None)
                worksheet.cell(row, 14, None)
                worksheet.cell(row, 15, None)
            custom_row = customs[offset] if offset < len(customs) else []
            for index, letter in enumerate(columns.custom_letters(custom_count)):
                if index < len(custom_row) and fg.as_text(custom_row[index]):
                    worksheet.cell(row, 17 + index, fg.as_text(custom_row[index]))
            row += 1

        worksheet.cell(first, 1, fg.format_article(code))
        worksheet.cell(first, 2, article["designation"])
        worksheet.cell(
            first,
            16,
            f"=SUM(G{first}:G{last})-SUM(K{first}:K{last})+SUM(N{first}:N{last})-SUM(O{first}:O{last})",
        )
        if last > first:
            for column in (1, 2, 16):
                worksheet.merge_cells(start_row=first, start_column=column, end_row=last, end_column=column)

    return row


def write_footer(worksheet, row, custom_count=0):
    last_column = columns.last_letter(custom_count)
    merge_block(
        worksheet,
        f"A{row}:{last_column}{row}",
        "(*) (Code DO + numéro du mois correspondant + numéro séquentiel).",
        bold=True,
        size=9,
        align="left",
    )
    signature_row = row + 2
    total = columns.total_columns(custom_count)
    first_end = max(1, total // 3)
    second_start = first_end + 1
    second_end = max(second_start, (2 * total) // 3)
    third_start = second_end + 1
    for cell_range, text in (
        (f"A{signature_row}:{get_column_letter(first_end)}{signature_row+2}", "Sous-directeur technique"),
        (f"{get_column_letter(second_start)}{signature_row}:{get_column_letter(second_end)}{signature_row+2}", "Directeur opérationnel des télécommunications"),
        (f"{get_column_letter(third_start)}{signature_row}:{last_column}{signature_row+2}", "Sous-directeur fonction support"),
    ):
        worksheet.merge_cells(cell_range)
        start = cell_range.split(":")[0]
        cell(worksheet, start, text, bold=True, size=9)
    worksheet.row_dimensions[signature_row + 1].height = 30
    worksheet.row_dimensions[signature_row + 2].height = 30
    return signature_row + 2


def build_workbook(movements, options, articles=None, custom_headers=None):
    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = "Fiche"
    worksheet.sheet_view.showGridLines = False
    custom_names = list(custom_headers if custom_headers is not None else options.get("custom_headers") or [])
    custom_names = custom_names[: columns.MAX_CUSTOM_COLUMNS]
    for column, width in columns.excel_widths(len(custom_names)).items():
        worksheet.column_dimensions[column].width = width

    write_header(worksheet, options, custom_names)
    data_end = write_rows(worksheet, articles if articles is not None else fg.build_part_b(movements), custom_headers=custom_names)
    last_row = write_footer(worksheet, data_end, len(custom_names))

    worksheet.page_setup.orientation = "landscape"
    worksheet.page_setup.paperSize = worksheet.PAPERSIZE_A4
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.page_margins.left = 0.25
    worksheet.page_margins.right = 0.25
    worksheet.page_margins.top = 0.25
    worksheet.page_margins.bottom = 0.25
    worksheet.print_area = f"A1:{columns.last_letter(len(custom_names))}{last_row}"
    worksheet.print_title_rows = "1:18"
    if workbook.calculation is not None:
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
    return workbook
