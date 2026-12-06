# -*- coding: utf-8 -*-
# Logica di generazione del rapporto annuale Flexsis (12 mesi impilati,
# un mese per pagina in stampa). Restituisce i byte del file .xlsx in memoria.
import datetime
import io
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.pagebreak import Break
from openpyxl.drawing.image import Image as XImage
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker
from openpyxl.worksheet.page import PageMargins

MESI_FR = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
           "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"]
GIORNI_FR = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"]

THIN, MEDIUM = Side(style="thin"), Side(style="medium")
THIN_GRID = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")

LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo.png")


def settimana_label(dt):
    """Etichetta stile Flexsis: settimana ISO + anno a 2 cifre della SETTIMANA
    (il 1 gen 2027 è nella settimana 53 del 2026 -> '5326')."""
    iso_year, week, _ = dt.isocalendar()
    return f"{week}{iso_year % 100}"


def _set(ws, coord, value=None, bold=False, size=11, align=None, border=None):
    c = ws[coord]
    if value is not None:
        c.value = value
    c.font = Font(bold=bold, size=size)
    if align:
        c.alignment = align
    if border:
        c.border = border
    return c


def _box(ws, rng, side=THIN):
    c1, r1, c2, r2 = range_boundaries(rng)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).border = Border(left=side, right=side, top=side, bottom=side)


def _build_mese(ws, r0, month, year, logo_path, entreprise="", collaborateur="", mission=None):
    label_mese = f"{MESI_FR[month - 1]} {year}"
    primo = datetime.date(year, month, 1)
    n_giorni = (datetime.date(year + month // 12, month % 12 + 1, 1) - primo).days
    r_head = r0
    r_mese = r0 + 5
    r_coll = r0 + 7
    r_miss = r0 + 9
    r_thead = r0 + 11
    r_data0 = r0 + 12
    r_data1 = r_data0 + n_giorni - 1
    r_total = r_data1 + 1
    r_firma1 = r_total + 2
    r_firma2 = r_total + 4

    # --- Intestazione azienda ---
    _box(ws, f"A{r_head}:H{r_head + 3}")
    ws.merge_cells(f"A{r_head}:D{r_head + 3}")
    _set(ws, f"A{r_head}", bold=True, size=22, align=CENTER)
    for c in "EFGH":
        ws[f"{c}{r_head}"].border = Border(left=THIN, right=THIN, top=THIN)
    ws.merge_cells(f"E{r_head}:H{r_head}")
    _set(ws, f"E{r_head}", "          Entreprise :", bold=True, size=12, align=LEFT)
    for r in range(r_head + 1, r_head + 4):
        for c in "EFGH":
            ws[f"{c}{r}"].border = Border(left=THIN, right=THIN, bottom=THIN)
    ws.merge_cells(f"E{r_head + 1}:H{r_head + 3}")
    _set(ws, f"E{r_head + 1}", f"          {entreprise}" if entreprise else None,
         bold=True, size=14, align=LEFT)

    # --- Logo ---
    if logo_path and os.path.exists(logo_path):
        img = XImage(logo_path)
        _from = AnchorMarker(col=0, colOff=457200, row=r_head - 1, rowOff=95250)
        _to = AnchorMarker(col=3, colOff=305054, row=r_head + 2, rowOff=114398)
        img.anchor = TwoCellAnchor(editAs="oneCell", _from=_from, to=_to)
        ws.add_image(img)

    for r in range(r_head, r_head + 4):
        ws.row_dimensions[r].height = 18
    for r in (r_head + 4, r_coll - 1, r_miss - 1):
        ws.row_dimensions[r].height = 12.95
    ws.row_dimensions[r_mese].height = 18.75
    ws.row_dimensions[r_thead].height = 45
    ws.row_dimensions[r_total].height = 20.1

    # --- Riga del mese ---
    ws.merge_cells(f"A{r_mese}:E{r_mese}")
    _set(ws, f"A{r_mese}", "Rapport de travail pour le mois de :", bold=True, size=14, align=LEFT)
    _box(ws, f"F{r_mese}:H{r_mese}")
    ws.merge_cells(f"F{r_mese}:H{r_mese}")
    _set(ws, f"F{r_mese}", label_mese, bold=True, size=14, align=CENTER)

    # --- Collaborateur e Mission (vuoti se non forniti) ---
    _set(ws, f"A{r_coll}", "Collaborateur :", bold=True, align=LEFT)
    _box(ws, f"D{r_coll}:F{r_coll}")
    ws.merge_cells(f"D{r_coll}:F{r_coll}")
    _set(ws, f"D{r_coll}", collaborateur or None, bold=True, align=LEFT)
    _set(ws, f"A{r_miss}", "Mission N° :", bold=True, align=LEFT)
    _set(ws, f"D{r_miss}", mission, bold=True, align=CENTER, border=THIN_GRID)

    # --- Intestazione tabella ---
    headers = ["Semaine\nN°", "", "Date",
               "Heures de travail\nsur chantier",
               "Frais de\ndéplacement",
               "Lieu\nde travail",
               "Repas\nà Fr.",
               "Voiture privée\nkilomètres\nà Fr. 0.65/km"]
    for i, h in enumerate(headers, start=1):
        _set(ws, f"{get_column_letter(i)}{r_thead}", h, bold=True, align=CENTER, border=THIN_GRID)

    # --- Giorni (altezza 14.25: i mesi da 31 giorni rientrano nella pagina) ---
    for d in range(1, n_giorni + 1):
        r = r_data0 + d - 1
        ws.row_dimensions[r].height = 14.25
        dt = datetime.date(year, month, d)
        for col in "ABCDEFGH":
            _set(ws, f"{col}{r}", align=CENTER, border=THIN_GRID)
        _set(ws, f"B{r}", GIORNI_FR[dt.isoweekday() - 1])
        c = _set(ws, f"C{r}", f"{d:02d}")
        c.number_format = "@"

    # --- Settimane ISO: unione in colonna A ---
    d = 1
    while d <= n_giorni:
        w = settimana_label(datetime.date(year, month, d))
        start = d
        while d < n_giorni and settimana_label(datetime.date(year, month, d + 1)) == w:
            d += 1
        rng = f"A{r_data0 + start - 1}:A{r_data0 + d - 1}"
        if start < d:
            ws.merge_cells(rng)
        c = _set(ws, f"A{r_data0 + start - 1}", w, bold=True, align=CENTER)
        c.number_format = "@"
        d += 1

    # --- TOTAL del blocco (zero nascosto; D con decimali, E-H interi) ---
    _box(ws, f"B{r_total}:C{r_total}")
    ws.merge_cells(f"B{r_total}:C{r_total}")
    _set(ws, f"B{r_total}", "TOTAL", bold=True, align=CENTER, border=THIN_GRID)
    for col in "DEFGH":
        c = _set(ws, f"{col}{r_total}", f"=SUM({col}{r_data0}:{col}{r_data1})",
                 bold=True, align=CENTER, border=THIN_GRID)
        c.number_format = "0.00;-0.00;;@" if col == "D" else "0;-0;;@"

    # --- Contorno regolare della tabella ---
    for r in range(r_thead, r_total + 1):
        for c in range(1, 9):
            cell = ws.cell(row=r, column=c)
            b = cell.border
            cell.border = Border(
                left=MEDIUM if c == 1 else b.left,
                right=MEDIUM if c == 8 else b.right,
                top=MEDIUM if r == r_thead else b.top,
                bottom=MEDIUM if r == r_total else b.bottom,
            )

    # --- Firme ---
    for i, lbl in enumerate(["Date et signature du collaborateur :",
                             "Date et signature de l'entreprise :"]):
        r = r_firma1 + 2 * i
        ws.row_dimensions[r].height = 15.75
        _set(ws, f"B{r}", lbl, bold=True, align=LEFT)
        ws.merge_cells(f"F{r}:H{r}")
        for c in "FGH":
            ws[f"{c}{r}"].border = Border(bottom=THIN)

    return r_firma2


def genera_xlsx(anno, entreprise="", collaborateur="", mission=None):
    """Genera il file annuale in memoria. Restituisce (bytes, nome_file)."""
    # nome: Collaborateur_Anno.xlsx, caratteri non validi Windows -> _
    nome = f"{collaborateur}_{anno}" if collaborateur else f"{anno}"
    nome = "".join("_" if ch in '\\/:*?"<>|' else ch for ch in nome).strip()
    filename = f"{nome}.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = f"Année {anno}"

    for col, w in {"A": 11.5703125, "B": 11.0, "C": 7.0, "D": 13.0,
                   "E": 13.0, "F": 14.42578125, "G": 9.42578125, "H": 15.0}.items():
        ws.column_dimensions[col].width = w
    ws.page_margins = PageMargins(left=0.3937, right=0.3937, top=0.748, bottom=0.748)
    ws.page_setup.paperSize = 9  # A4

    r = 1
    ultima_fine = None
    for month in range(1, 13):
        fine = _build_mese(ws, r, month, anno, LOGO_PATH, entreprise, collaborateur, mission)
        ultima_fine = fine
        if month < 12:
            ws.row_breaks.append(Break(id=fine))   # stampa: un mese per pagina
            r = fine + 2

    ws.print_area = f"A1:H{ultima_fine}"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), filename
