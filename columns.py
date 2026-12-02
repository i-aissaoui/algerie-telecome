BASE_COLUMNS = [
    {"letter": "A", "excel_width": 13, "latex_width": 2.0},
    {"letter": "B", "excel_width": 40, "latex_width": 2.6},
    {"letter": "C", "excel_width": 14, "latex_width": 1.75},
    {"letter": "D", "excel_width": 15, "latex_width": 1.8},
    {"letter": "E", "excel_width": 10, "latex_width": 0.9},
    {"letter": "F", "excel_width": 12, "latex_width": 1.25},
    {"letter": "G", "excel_width": 14, "latex_width": 1.25},
    {"letter": "H", "excel_width": 16, "latex_width": 2.4},
    {"letter": "I", "excel_width": 10, "latex_width": 0.9},
    {"letter": "J", "excel_width": 12, "latex_width": 1.25},
    {"letter": "K", "excel_width": 14, "latex_width": 1.25},
    {"letter": "L", "excel_width": 15, "latex_width": 1.8},
    {"letter": "M", "excel_width": 10, "latex_width": 0.9},
    {"letter": "N", "excel_width": 14, "latex_width": 1.25},
    {"letter": "O", "excel_width": 14, "latex_width": 1.25},
    {"letter": "P", "excel_width": 26, "latex_width": 3.1},
]

BASE_HEADERS = {
    "A17": "CODE\nARTICLE",
    "B17": "Désignation de l'article",
    "C17": "Montant de la dotation en HT (Sortie)",
    "H17": "Fourniture reversé en HT (Réintégration)",
    "L17": "Ajustement en HT (+/-)",
    "P17": "Montant global de la\nfourniture\n5=1-2+3-4",
    "C18": "N° BON DE SORTIE",
    "D18": "N°TRANSACTION",
    "E18": "Quantité",
    "F18": "P U",
    "G18": "Valeur (1)",
    "H18": "N° BON DE REINTEGRATION",
    "I18": "Quantité",
    "J18": "P U",
    "K18": "Valeur (2)",
    "L18": "N°TRANSACTION",
    "M18": "Quantité",
    "N18": "Valeur en plus (3)",
    "O18": "Valeur en moins (4)",
}

GROUPS = [("C", 5), ("H", 4), ("L", 4)]
MAX_CUSTOM_COLUMNS = 3
CUSTOM_EXCEL_WIDTH = 16
CUSTOM_LATEX_WIDTH = 1.25
LATEX_BUDGET = 26.4
BASE_LATEX_TOTAL = 25.65


def custom_letters(count):
    return [chr(ord("Q") + index) for index in range(max(0, min(count, MAX_CUSTOM_COLUMNS)))]


def all_letters(custom_count=0):
    return [column["letter"] for column in BASE_COLUMNS] + custom_letters(custom_count)


def total_columns(custom_count=0):
    return len(BASE_COLUMNS) + len(custom_letters(custom_count))


def last_letter(custom_count=0):
    letters = all_letters(custom_count)
    return letters[-1]


def headers(custom_headers=None):
    result = dict(BASE_HEADERS)
    names = list(custom_headers or [])[:MAX_CUSTOM_COLUMNS]
    letters = custom_letters(len(names))
    if names:
        start = letters[0]
        end = letters[-1]
        result[f"{start}17"] = "COLONNES SUPPLÉMENTAIRES"
        for letter, name in zip(letters, names):
            result[f"{letter}18"] = name or "Observation"
    return result


def excel_widths(custom_count=0):
    widths = {column["letter"]: column["excel_width"] for column in BASE_COLUMNS}
    for letter in custom_letters(custom_count):
        widths[letter] = CUSTOM_EXCEL_WIDTH
    return widths


def latex_widths(custom_count=0):
    count = len(custom_letters(custom_count))
    budget = LATEX_BUDGET - count * CUSTOM_LATEX_WIDTH
    factor = min(1.0, budget / BASE_LATEX_TOTAL)
    widths = [round(column["latex_width"] * factor, 2) for column in BASE_COLUMNS]
    widths[2] = max(widths[2], 1.70)
    widths.extend([CUSTOM_LATEX_WIDTH] * count)
    return widths


def width_scale(custom_count=0):
    count = len(custom_letters(custom_count))
    budget = LATEX_BUDGET - count * CUSTOM_LATEX_WIDTH
    return min(1.0, budget / BASE_LATEX_TOTAL)


def latex_column_spec(custom_count=0):
    return "|" + "".join(f"C{{{width:.2f}cm}}|" for width in latex_widths(custom_count))
