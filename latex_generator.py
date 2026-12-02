import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

import columns
import fiche_generator as fg

ROWS_PER_PAGE = 10
LAST_PAGE_ROWS = 6
LATEX_TIMEOUT = 180


class _LaTeXLock:
    """Bounded, priority-aware gate for concurrent LuaLaTeX processes.

    Batch generation may use every configured core. Editor previews/saves are
    marked interactive: they take the first free slot and no new batch process
    starts while one of them is waiting.
    """

    def __init__(self, capacity=1):
        self._condition = threading.Condition()
        self._capacity = max(1, int(capacity or 1))
        self._active = 0
        self._owners = {}
        self._interactive_waiting = 0
        self._local = threading.local()

    def set_capacity(self, value):
        with self._condition:
            self._capacity = max(1, int(value or 1))
            self._condition.notify_all()

    @contextmanager
    def interactive(self):
        previous = getattr(self._local, "interactive", False)
        self._local.interactive = True
        try:
            yield
        finally:
            self._local.interactive = previous

    def interactive_pending(self):
        with self._condition:
            return self._interactive_waiting > 0

    @contextmanager
    def guard(self):
        ident = threading.get_ident()
        interactive = bool(getattr(self._local, "interactive", False))
        with self._condition:
            depth = self._owners.get(ident, 0)
            if depth:
                self._owners[ident] = depth + 1
            else:
                if interactive:
                    self._interactive_waiting += 1
                try:
                    while self._active >= self._capacity:
                        self._condition.wait()
                    if not interactive:
                        while self._interactive_waiting:
                            self._condition.wait()
                    self._active += 1
                    self._owners[ident] = 1
                finally:
                    if interactive:
                        self._interactive_waiting -= 1
                        self._condition.notify_all()
        try:
            yield
        finally:
            with self._condition:
                depth = self._owners.get(ident, 0)
                if depth > 1:
                    self._owners[ident] = depth - 1
                elif depth == 1:
                    self._owners.pop(ident, None)
                    self._active -= 1
                    self._condition.notify_all()


LATEX_LOCK = _LaTeXLock()


def interactive():
    """Mark the current thread so its LaTeX work gets priority."""
    return LATEX_LOCK.interactive()

LATEX_SPECIAL = {
    "\\": r"\textbackslash{}",
    "&": r"\&",
    "%": r"\%",
    "$": r"\$",
    "#": r"\#",
    "_": r"\_",
    "{": r"\{",
    "}": r"\}",
    "~": r"\textasciitilde{}",
    "^": r"\textasciicircum{}",
}


def escape_latex(value):
    text = fg.as_text(value).replace("\xa0", " ").replace("¿", "'").strip()
    for character, replacement in LATEX_SPECIAL.items():
        text = text.replace(character, replacement)
    return text


def format_number(value):
    text = f"{fg.as_float(value):,.2f}"
    return text.replace(",", "~").replace(".", ",")


def format_quantity(value):
    text = f"{fg.as_float(value):,.3f}".rstrip("0").rstrip(".")
    return (text or "0").replace(",", "~").replace(".", ",")


def format_code(value):
    return escape_latex(fg.format_article(value)).replace(",", ",\\allowbreak{}")


def estimate_lines(text, capacity):
    return max(1, (len(str(text or "")) + capacity - 1) // capacity + 1)


def build_rows(articles, custom_count=0):
    groups = []
    scale = columns.width_scale(custom_count)
    for code, article in articles.items():
        sorties = article["sorties"]
        reintegrations = article["reintegrations"]
        adjustments = article["adjustments"]
        customs = article.get("customs") or []
        line_count = max(len(sorties), len(reintegrations), len(adjustments), len(customs) if custom_count else 0, 1)
        article_total = 0.0
        for group in (sorties, reintegrations, adjustments):
            for item in group:
                quantity = fg.as_float(item["quantity"])
                price = fg.as_float(item["price"])
                value = quantity * price
                article_total += value if group is sorties or group is adjustments else -value
        rows = []
        for index in range(line_count):
            cells = [""] * (16 + custom_count)
            if index == 0:
                cells[0] = format_code(code)
                cells[1] = escape_latex(article["designation"])
                cells[15] = format_number(article_total)
            if index < len(sorties):
                item = sorties[index]
                quantity = fg.as_float(item["quantity"])
                price = fg.as_float(item["price"])
                cells[2] = escape_latex(item["bon"])
                cells[3] = escape_latex(item["transaction"])
                cells[4] = format_quantity(quantity)
                cells[5] = format_number(price)
                cells[6] = format_number(quantity * price)
            if index < len(reintegrations):
                item = reintegrations[index]
                quantity = fg.as_float(item["quantity"])
                price = fg.as_float(item["price"])
                cells[7] = escape_latex(item["bon"])
                cells[8] = format_quantity(quantity)
                cells[9] = format_number(price)
                cells[10] = format_number(quantity * price)
            if index < len(adjustments):
                item = adjustments[index]
                value = fg.as_float(item["quantity"]) * fg.as_float(item["price"])
                cells[11] = escape_latex(item["transaction"] or item["bon"])
                cells[12] = format_quantity(item["quantity"])
                cells[13] = format_number(value) if value >= 0 else ""
                cells[14] = format_number(abs(value)) if value < 0 else ""
            custom_row = customs[index] if index < len(customs) else []
            for offset in range(custom_count):
                value = custom_row[offset] if offset < len(custom_row) else ""
                cells[16 + offset] = escape_latex(value)
            rows.append([f"\\strut{{}}{cell}" if cell else cell for cell in cells])
        lines = max(
            estimate_lines(code, max(6, int(14 * scale))),
            estimate_lines(article["designation"], max(7, int(16 * scale))),
            estimate_lines(format_number(article_total), max(5, int(10 * scale))),
        )
        groups.append({"rows": rows, "span": len(rows), "lines": lines})
    return groups


def page_capacities(total_rows):
    if total_rows <= LAST_PAGE_ROWS:
        return [total_rows]
    page_count = (total_rows - LAST_PAGE_ROWS + ROWS_PER_PAGE - 1) // ROWS_PER_PAGE + 1
    capacities = []
    remaining = total_rows
    for index in range(page_count - 1):
        pages_after = page_count - index - 1
        min_leave = pages_after
        max_leave = LAST_PAGE_ROWS if pages_after == 1 else pages_after * ROWS_PER_PAGE
        take = min(ROWS_PER_PAGE, remaining - min_leave)
        if remaining - take > max_leave:
            take = remaining - max_leave
        take = max(1, take)
        capacities.append(take)
        remaining -= take
    capacities.append(remaining)
    return capacities


def split_pages(groups):
    pending = [{"rows": group["rows"], "pos": 0, "lines": group["lines"]} for group in groups]
    total_rows = sum(len(group["rows"]) for group in groups)
    pages = []
    for capacity in page_capacities(total_rows):
        current = []
        used = 0
        while used < capacity:
            index = next((i for i, group in enumerate(pending) if group["pos"] < len(group["rows"])), None)
            if index is None:
                break
            group = pending[index]
            rows = group["rows"]
            start = group["pos"]
            remaining_rows = len(rows) - start
            if used > 0 and remaining_rows > capacity - used:
                break
            take = min(remaining_rows, capacity - used)
            chunk = [list(row) for row in rows[start:start + take]]
            if start > 0:
                for column in (0, 1, 15):
                    chunk[0][column] = rows[0][column]
            current.append({"rows": chunk, "span": take, "lines": group["lines"]})
            group["pos"] += take
            used += take
        if current:
            pages.append(current)
    return pages or [[]]


def tabularray_column_spec(custom_count=0):
    widths = columns.latex_widths(custom_count)
    return "|" + "|".join(f"Q[c,m,wd={width:.2f}cm]" for width in widths) + "|"


def header_cells(custom_count=0, custom_headers=None):
    specs = [
        "cell{1}{1}={r=2}{c,bg=headergray}",
        "cell{1}{2}={r=2}{c,bg=headergray}",
        "cell{1}{3}={c=5}{c,bg=headergray}",
        "cell{1}{8}={c=4}{c,bg=headergray}",
        "cell{1}{12}={c=4}{c,bg=headergray}",
        "cell{1}{16}={r=2}{c,bg=headergray}",
    ]
    first = [
        r"\textbf{CODE\\ARTICLE}",
        r"\textbf{Désignation\\de l'article}",
        r"\textbf{Montant de la dotation en HT (Sortie)}",
        r"\textbf{Fourniture reversé en HT (Réintégration)}",
        r"\textbf{Ajustement en HT (+/-)}",
        r"{\fontsize{6.5pt}{7.5pt}\selectfont\textbf{Montant\\global de la\\fourniture\\5=1-2+3-4}}",
    ]
    second = [
        "",
        "",
        r"\textbf{\shortstack{N° BON DE\\SORTIE}}",
        r"\textbf{\shortstack{N°TRANSACTION}}",
        r"\textbf{Quantité}",
        r"\textbf{P U}",
        r"\textbf{\shortstack{Valeur\\(1)}}",
        r"{\fontsize{5.2pt}{6pt}\selectfont\textbf{\shortstack{N° BON DE\\REINTEGRATION}}}",
        r"\textbf{Quantité}",
        r"\textbf{P U}",
        r"\textbf{\shortstack{Valeur\\(2)}}",
        r"\textbf{\shortstack{N°TRANSACTION}}",
        r"\textbf{Quantité}",
        r"\textbf{\shortstack{Valeur en\\plus (3)}}",
        r"\textbf{\shortstack{Valeur en\\moins (4)}}",
        "",
    ]
    if custom_count:
        specs.append(f"cell{{1}}{{17}}={{c={custom_count}}}{{c,bg=headergray}}")
        first.append(r"\textbf{COLONNES SUPPLÉMENTAIRES}")
        for name in list(custom_headers or [])[:custom_count]:
            label = escape_latex(name or "Observation").replace(" ", r"\\")
            second.append(rf"{{\fontsize{{5.2pt}}{{6pt}}\selectfont\textbf{{\shortstack{{{label}}}}}}}")
    rows = " & ".join(first) + r" \\" + "\n" + " & ".join(second) + r" \\"
    return ",\n".join(specs), rows


def render_rows(blocks, custom_count=0):
    lines = []
    specs = []
    row_number = 3
    for block in blocks:
        span = block["span"]
        if span > 1:
            for column in (0, 1, 15):
                specs.append(f"cell{{{row_number}}}{{{column + 1}}}={{r={span}}}{{c}}")
        for row_index, row in enumerate(block["rows"]):
            cells = list(row)
            if span > 1 and row_index > 0:
                for column in (0, 1, 15):
                    cells[column] = ""
            lines.append(" & ".join(cells) + r" \\")
        row_number += span
    return "\n".join(lines), ",\n".join(specs)


def build_page(blocks, options, page_no=1, page_total=1, show_signature=False, custom_headers=None):
    custom_names = list(custom_headers or [])[: columns.MAX_CUSTOM_COLUMNS]
    custom_count = len(custom_names)
    table_rows, row_specs = render_rows(blocks, custom_count)
    header_specs, header_rows = header_cells(custom_count, custom_names)
    column_spec = tabularray_column_spec(custom_count)
    table_specs = ",\n".join(part for part in (header_specs, row_specs) if part)
    signature = ""
    if show_signature:
        signature = r"""
\vfill

{\centering
\noindent\begin{tabularx}{\dimexpr\textwidth-2\fboxsep-2\fboxrule\relax}{|Y|Y|Y|}
\hline
\textbf{\small Sous-directeur technique} &
\textbf{\small Directeur opérationnel des télécommunications} &
\textbf{\small Sous-directeur fonction support} \\[1.1cm]
\hline
\end{tabularx}\par}
"""


    template = r"""\fboxsep=6pt

\fboxrule=0.8pt
\noindent\fbox{%
\begin{minipage}[t][18.25cm][t]{\dimexpr\textwidth-2\fboxsep-2\fboxrule\relax}

{\centering
\noindent\begin{tabular}{|C{5.8cm}|C{12.8cm}|L{6.8cm}|}
\hline
\multirow{4}{*}{%
  \begin{minipage}[c]{5.5cm}
    \centering
    \includegraphics[width=5.2cm,height=1.25cm,keepaspectratio]{logo.png}\\[2pt]
    {\small \textit{Toujours plus proche}}
  \end{minipage}%
} &
\multirow{4}{*}{%
  \begin{minipage}[c]{12.4cm}
    \centering
    \textcolor{black}{\textbf{\normalsize Procédure de suivi et de comptabilisation des projets propre à}}\\[3pt]
    \textcolor{black}{\textbf{\normalsize Algérie télécom}}
  \end{minipage}%
} &
\textcolor{black}{\textbf{\footnotesize Réf : AT-DG-DSPE- DOP PR N°33-2023}} \\
\cline{3-3}
 & & \textcolor{black}{\textbf{\footnotesize Version : 1.0}} \\
\cline{3-3}
 & & \textcolor{black}{\textbf{\footnotesize Date : 19/10/2023}} \\
\cline{3-3}
 & & \textcolor{black}{\textbf{\footnotesize Page __PAGE__ sur __PAGES__}} \\
\hline
\end{tabular}\par}

\vspace{0.18cm}

\textbf{\underline{Annexe n°2 :}}

\vspace{0.06cm}
\begin{center}
  \textbf{\large Canevas 2 : Etat des mouvements de stocks (par projet)}
\end{center}

\vspace{0.06cm}

{\small\bfseries
\begin{tabular}{@{}l}
DOT : __DOT__ \\
PERIODE : __PERIODE__ \\
N° (*) : __NUMBER__ \\
Intitulé du projet : __TITLE__ \\
Code action projet : __CODE__ \\
Date lancement du projet : __LAUNCH__ \\
__OTHER_NOTE__
\end{tabular}
}

\vspace{0.06cm}

{\fontsize{6pt}{7.2pt}\selectfont
\noindent\begin{tblr}{
  colspec={__COLSPEC__},
  colsep=1pt,
  hlines,
  vlines,
  vspan=even,
  row{1,2}={bg=headergray,fg=black},
  __TABLE_SPECS__
}
\arrayrulecolor{black}
__HEADER_ROWS__
__TABLE_ROWS__
\end{tblr}
}

\vspace{0.06cm}

{\small \textbf{(*) (Code DO + numéro du mois correspondant + numéro séquentiel).}}

__SIGNATURE__
\end{minipage}%
}
"""

    replacements = {
        "__DOT__": escape_latex(options.get("dot", "WILAYA")),
        "__PERIODE__": escape_latex(options.get("period", "")),
        "__NUMBER__": escape_latex(options.get("number", "")),
        "__TITLE__": escape_latex(options.get("title", "")),
        "__CODE__": escape_latex(options.get("code", "")),
        "__LAUNCH__": escape_latex(options.get("launch_date", "")),
        "__OTHER_NOTE__": escape_latex(options.get("other_note", "")),
        "__COLSPEC__": column_spec,
        "__TABLE_SPECS__": table_specs,
        "__HEADER_ROWS__": header_rows,
        "__TABLE_ROWS__": table_rows,
        "__PAGE__": str(page_no),
        "__PAGES__": str(page_total),
        "__SIGNATURE__": signature,
    }
    for placeholder, value in replacements.items():
        template = template.replace(placeholder, value)
    return template


def build_tex(options, articles):
    custom_headers = list(options.get("custom_headers") or [])[: columns.MAX_CUSTOM_COLUMNS]
    blocks = split_pages(build_rows(articles, len(custom_headers)))
    pages = [
        build_page(page, options, index, len(blocks), index == len(blocks), custom_headers)
        for index, page in enumerate(blocks, start=1)
    ]

    document = r"""\documentclass[10pt, a4paper, landscape]{article}
 \usepackage[a4paper, landscape, margin=1.1cm]{geometry}
 \usepackage{fontspec}
 \usepackage[french, bidi=default, provide=*]{babel}
 \babelprovide[import, onchar=ids fonts]{english}
 \babelfont{rm}{Noto Sans}
 \usepackage{graphicx}
 \usepackage[table]{xcolor}
\usepackage{array}
\usepackage{hhline}
\usepackage{multirow}
\usepackage{tabularray}

 \usepackage{tabularx}
 \usepackage{fancyhdr}

 \definecolor{headergray}{HTML}{D9D9D9}

 \pagestyle{empty}
 \setlength{\parindent}{0pt}
 \setlength{\tabcolsep}{1pt}
 \renewcommand{\arraystretch}{1.2}

 \newcolumntype{C}[1]{>{\centering\arraybackslash}m{#1}}
 \newcolumntype{L}[1]{>{\raggedright\arraybackslash}m{#1}}
 \newcolumntype{Y}{>{\centering\arraybackslash}X}

\begin{document}
"""
    document += "\n\\newpage\n".join(pages)
    document += "\n\n\\end{document}\n"
    return document


_LUALATEX_CACHE = None


def _candidate_tool_roots():
    app_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    roots = [
        app_dir / "tools",
        app_dir / "offline_payload" / "app-backend" / "tools",
        app_dir.parent / "tools",
        app_dir.parent / "offline_payload" / "app-backend" / "tools",
        Path(os.environ.get("FICHES_TOOLS_DIR") or "") if os.environ.get("FICHES_TOOLS_DIR") else None,
    ]
    return [root for root in roots if root and root.is_dir()]


def lualatex_executable():
    """Find the bundled LuaLaTeX even when the source app is launched outside its .bat file."""
    global _LUALATEX_CACHE
    if _LUALATEX_CACHE is not None:
        return _LUALATEX_CACHE
    explicit = os.environ.get("LUALATEX_EXE") or os.environ.get("FICHES_LUALATEX")
    if explicit and Path(explicit).is_file():
        _LUALATEX_CACHE = str(Path(explicit))
        return _LUALATEX_CACHE
    found = shutil.which("lualatex") or shutil.which("lualatex.exe")
    if found:
        _LUALATEX_CACHE = found
        return _LUALATEX_CACHE
    for root in _candidate_tool_roots():
        marker = root / "lualatex_relative.txt"
        if marker.is_file():
            try:
                relative = marker.read_text(encoding="utf-8").strip()
            except OSError:
                relative = ""
            if relative:
                candidate = Path(relative) if Path(relative).is_absolute() else root / relative
                if candidate.is_file():
                    _LUALATEX_CACHE = str(candidate)
                    return _LUALATEX_CACHE
        miktex_root = root / "miktex"
        if not miktex_root.is_dir():
            continue
        for current, _, names in os.walk(miktex_root):
            for name in names:
                if name.lower() == "lualatex.exe":
                    candidate = Path(current) / name
                    if candidate.is_file():
                        _LUALATEX_CACHE = str(candidate)
                        return _LUALATEX_CACHE
    _LUALATEX_CACHE = ""
    return _LUALATEX_CACHE


def require_lualatex():
    executable = lualatex_executable()
    if not executable:
        raise RuntimeError("LuaLaTeX portable introuvable. Relancez l’application via son raccourci ou réinstallez MiKTeX portable.")
    return executable


def latex_environment():
    """Give portable MiKTeX a guaranteed writable font/format cache."""
    env = dict(os.environ)
    executable = lualatex_executable()
    if executable:
        env["PATH"] = str(Path(executable).parent) + os.pathsep + env.get("PATH", "")
    data_dir = Path(os.environ.get("FICHES_DATA_DIR") or Path.home() / "Desktop" / "Fiches Alg Telecom")
    cache = data_dir / "miktex-cache"
    cache.mkdir(parents=True, exist_ok=True)
    env["FICHES_MIKTEX_CACHE"] = str(cache)
    env["TEXMFCACHE"] = str(cache)
    env["TEXMFVAR"] = str(cache)
    env["VARTEXMF"] = str(cache)
    env["MIKTEX_DISABLE_INSTALLER"] = "1"
    env["MIKTEX_DISABLE_MAINTENANCE"] = "1"
    return env


def _run_latex(command, cwd, env, progress=None, label="Compilation LuaLaTeX en cours"):
    """Run LuaLaTeX with heartbeat progress so the UI never freezes at 40 %."""
    process = subprocess.Popen(
        command,
        cwd=cwd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        env=env,
    )
    started = time.monotonic()
    try:
        while True:
            try:
                stdout, stderr = process.communicate(timeout=2)
                break
            except subprocess.TimeoutExpired:
                elapsed = int(time.monotonic() - started)
                if progress:
                    progress(min(80, 35 + elapsed), label, f"{elapsed}s — moteur LaTeX")
                if elapsed >= LATEX_TIMEOUT:
                    process.kill()
                    stdout, stderr = process.communicate()
                    break
    except Exception:
        process.kill()
        process.communicate()
        raise
    return subprocess.CompletedProcess(command, process.returncode, stdout, stderr)


def render_pdf(options, articles, output_path, logo_path, progress=None):
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    if progress:
        progress(15, "Préparation du document LaTeX", "")
    with tempfile.TemporaryDirectory(prefix="partb_tex_") as directory:
        workdir = Path(directory)
        shutil.copy(logo_path, workdir / "logo.png")
        (workdir / "fiche.tex").write_text(build_tex(options, articles), encoding="utf-8")
        error_log = output_path.with_suffix(".pdf.error.txt")
        if error_log.exists():
            error_log.unlink()
        command = [
            require_lualatex(),
            "--disable-installer",
            "-interaction=batchmode",
            "-halt-on-error",
            "-output-directory",
            str(workdir),
            "fiche.tex",
        ]
        if progress:
            progress(35, "Compilation LuaLaTeX en cours", "")
        with LATEX_LOCK.guard():
            result = _run_latex(command, workdir, latex_environment(), progress, "Compilation LuaLaTeX en cours")
        if progress:
            progress(85, "Compilation terminée", "")
        pdf_path = workdir / "fiche.pdf"
        if result.returncode != 0 or not pdf_path.exists():
            log = (workdir / "fiche.log").read_text(encoding="utf-8", errors="ignore") if (workdir / "fiche.log").exists() else ""
            detail = log[-6000:] or result.stderr or result.stdout or "LuaLaTeX PDF generation failed"
            error_log.write_text(detail, encoding="utf-8", errors="ignore")
            raise RuntimeError(detail[-3000:])
        shutil.copy(pdf_path, output_path)
    return output_path


def _report_text(value, fallback="—"):
    text = escape_latex(value)
    return text or escape_latex(fallback)


def _report_amount(value):
    text = f"{fg.as_float(value):,.2f}"
    return text.replace(",", "~").replace(".", ",")


def build_anomaly_tex(rows, generated_at=None):
    """Build a landscape report listing the current anomaly rows."""
    stamp = escape_latex(generated_at or datetime.now().strftime("%d/%m/%Y %H:%M"))
    table_rows = []
    for row in rows or []:
        cells = [
            _report_text(row.get("entity")),
            _report_text(row.get("months")),
            _report_text(row.get("movement_types")),
            escape_latex(row.get("rows", 0)),
            _report_amount(row.get("value", 0)),
            _report_text(row.get("missing")),
            _report_text(row.get("closest")),
        ]
        table_rows.append(" & ".join(cells) + r" \\")
    table = r"""\footnotesize
\begin{longtblr}{
  width=\linewidth,
  colspec={|X[1.45,l]|X[1.25,l]|X[1.55,l]|X[0.45,c]|X[0.95,r]|X[1.3,l]|X[1.1,l]|},
  rowhead=1,
  hlines,
  vlines,
  row{1}={bg=headergray,fg=black,font=\bfseries},
}
ETP / entité & Période(s) & Types & Lignes & Montant HT & Points à vérifier & Suggestion \\
__ROWS__
\end{longtblr}
""" if table_rows else r"""
\begin{center}
{\large Aucune anomalie détectée.}
\end{center}
"""
    document = r"""\documentclass[10pt, a4paper, landscape]{article}
\usepackage[a4paper, landscape, margin=1cm]{geometry}
\usepackage{fontspec}
\usepackage[french, bidi=default, provide=*]{babel}
\babelfont{rm}{Noto Sans}
\usepackage{graphicx}
\usepackage[table]{xcolor}
\usepackage{array}
\usepackage{tabularray}
\definecolor{headergray}{HTML}{D9D9D9}
\pagestyle{empty}
\setlength{\parindent}{0pt}
\setlength{\extrarowheight}{1pt}
\begin{document}
\noindent\begin{tabular}{|m{4cm}|m{19cm}|m{4.6cm}|}
\hline
\begin{minipage}[c]{3.7cm}
  \centering
  \includegraphics[width=3.6cm,height=1cm,keepaspectratio]{logo.png}\\[2pt]
  {\small \textit{Toujours plus proche}}
\end{minipage} &
\begin{minipage}[c]{18.6cm}
  \centering
  \textbf{\large Rapport des anomalies et contrôles}\\
  \textbf{Algérie Télécom}
\end{minipage} &
\begin{minipage}[c]{4.2cm}
  \centering
  \textbf{\footnotesize Généré le __STAMP__}\\
  \textbf{\footnotesize __COUNT__ anomalie(s)}
\end{minipage} \\
\hline
\end{tabular}

\vspace{0.3cm}

__TABLE__

\vspace{0.2cm}

{\footnotesize Rapport indicatif : vérifier les fiches et le fichier source avant toute correction.}
\end{document}
"""
    return document.replace("__STAMP__", stamp).replace("__COUNT__", str(len(rows or []))).replace("__TABLE__", table).replace("__ROWS__", "\n".join(table_rows))


def render_anomaly_report(rows, output_path, logo_path, progress=None):
    """Compile the anomaly report PDF with the same portable LaTeX engine."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    if progress:
        progress(15, "Préparation du rapport anomalies", f"{len(rows or [])} ligne(s)")
    with tempfile.TemporaryDirectory(prefix="anomalies_tex_") as directory:
        workdir = Path(directory)
        shutil.copy(logo_path, workdir / "logo.png")
        (workdir / "rapport.tex").write_text(build_anomaly_tex(rows), encoding="utf-8")
        error_log = output_path.with_suffix(".pdf.error.txt")
        if error_log.exists():
            error_log.unlink()
        command = [
            require_lualatex(),
            "--disable-installer",
            "-interaction=batchmode",
            "-halt-on-error",
            "-output-directory",
            str(workdir),
            "rapport.tex",
        ]
        if progress:
            progress(35, "Compilation du rapport en cours", "")
        with LATEX_LOCK.guard():
            result = _run_latex(command, workdir, latex_environment(), progress, "Compilation du rapport en cours")
        if progress:
            progress(85, "Compilation terminée", "")
        pdf_path = workdir / "rapport.pdf"
        if result.returncode != 0 or not pdf_path.exists():
            log = (workdir / "rapport.log").read_text(encoding="utf-8", errors="ignore") if (workdir / "rapport.log").exists() else ""
            detail = log[-6000:] or result.stderr or result.stdout or "LuaLaTeX anomaly report generation failed"
            error_log.write_text(detail, encoding="utf-8", errors="ignore")
            raise RuntimeError(detail[-3000:])
        shutil.copy(pdf_path, output_path)
        if error_log.exists():
            error_log.unlink()
    return output_path
