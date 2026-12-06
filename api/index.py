# -*- coding: utf-8 -*-
# API Vercel AUTOSUFFICIENTE: logica di generazione inline (nessun import di
# moduli locali, che il runtime Vercel non include sempre) e logo Flexsis
# incorporato in base64 (nessun file esterno nel bundle).
# GET /api/genera?anno=...&entreprise=...&collaborateur=...&mission=...
import base64
import datetime
import io
import traceback
from urllib.parse import quote

from fastapi import FastAPI, HTTPException, Request, Response
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.pagebreak import Break
from openpyxl.drawing.image import Image as XImage
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker
from openpyxl.worksheet.page import PageMargins

# logo Flexsis (PNG 191x74, incorporato in base64)
_LOGO_B64 = (
    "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"
)

MESI_FR = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
           "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"]

# Form servito DALLA FUNZIONE: in modalità backend framework i file statici
# non vengono serviti, quindi l'HTML vive qui e non in un index.html separato
FORM_HTML = """<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Flexsis – Rapport annuel</title>
<style>
  * { box-sizing: border-box; }
  body { margin: 0; min-height: 100vh; display: flex; align-items: center; justify-content: center;
    font-family: "Segoe UI", system-ui, sans-serif; background: #f4f5f7; color: #222; }
  .card { background: #fff; border-radius: 12px; box-shadow: 0 4px 24px rgba(0,0,0,.08);
    padding: 32px; width: 100%; max-width: 420px; margin: 24px; }
  h1 { font-size: 20px; margin: 0 0 4px; }
  .logo { color: #d32f2f; }
  p.sub { margin: 0 0 20px; color: #777; font-size: 13px; }
  label { display: block; font-size: 13px; font-weight: 600; margin: 12px 0 4px; }
  input { width: 100%; padding: 9px 10px; border: 1px solid #ccc; border-radius: 8px; font-size: 15px; }
  input:focus { outline: 2px solid #d32f2f33; border-color: #d32f2f; }
  button { width: 100%; margin-top: 20px; padding: 12px; border: 0; border-radius: 8px;
    background: #d32f2f; color: #fff; font-size: 15px; font-weight: 600; cursor: pointer; }
  button:hover { background: #b71c1c; }
  .note { margin-top: 14px; font-size: 12px; color: #888; }
</style>
</head>
<body>
  <div class="card">
    <h1><span class="logo">Flex</span>sis – Rapport annuel</h1>
    <p class="sub">Générez le rapport de travail avec les 12 mois (un mois par page à l'impression).</p>
    <form action="/api/genera" method="get">
      <label for="anno">Année *</label>
      <input id="anno" name="anno" type="number" min="1900" max="2999" required placeholder="Année">
      <label for="entreprise">Entreprise</label>
      <input id="entreprise" name="entreprise" type="text" placeholder="Entreprise">
      <label for="collaborateur">Collaborateur</label>
      <input id="collaborateur" name="collaborateur" type="text" placeholder="Collaborateur">
      <label for="mission">Mission N°</label>
      <input id="mission" name="mission" type="text" inputmode="numeric" placeholder="Mission N°">
      <button type="submit">Générer et télécharger</button>
    </form>
    <p class="note">Le fichier s'appelle <b>Collaborateur_Année.xlsx</b>. Les champs laissés vides restent vides dans la feuille.</p>
  </div>
</body>
</html>"""
GIORNI_FR = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"]

THIN, MEDIUM = Side(style="thin"), Side(style="medium")
THIN_GRID = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")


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


def _build_mese(ws, r0, month, year, entreprise="", collaborateur="", mission=None):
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
    img = XImage(io.BytesIO(base64.b64decode(_LOGO_B64)))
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
        fine = _build_mese(ws, r, month, anno, entreprise, collaborateur, mission)
        ultima_fine = fine
        if month < 12:
            ws.row_breaks.append(Break(id=fine))   # stampa: un mese per pagina
            r = fine + 2

    ws.print_area = f"A1:H{ultima_fine}"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), filename


app = FastAPI(title="Flexsis – Rapport annuel", docs_url="/api/docs", redoc_url=None)


@app.get("/")
def radice():
    # se il runtime monta l'app anche sulla root, rimanda al form statico
    # il form e' servito dalla funzione stessa: in modalita' backend framework
    # i file statici non vengono serviti, l'HTML vive nella costante FORM_HTML
    from fastapi.responses import HTMLResponse
    return HTMLResponse(FORM_HTML)


@app.exception_handler(Exception)
async def errore_generico(request: Request, exc: Exception):
    # stacktrace su stderr -> visibile nei log della funzione su Vercel
    traceback.print_exc()
    return Response(
        content='{"detail": "Erreur lors de la génération du fichier"}',
        status_code=500,
        media_type="application/json",
    )


@app.get("/api/health")
@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/api/genera")
@app.get("/genera")
def genera(anno: int = 0, entreprise: str = "", collaborateur: str = "", mission: str = ""):
    if not anno or anno < 1900 or anno > 2999:
        raise HTTPException(status_code=400, detail="Année non valide (ex. 2026)")
    mission_val = None
    if mission.strip():
        try:
            mission_val = int(mission.strip())
        except ValueError:
            raise HTTPException(status_code=400, detail="Mission N° non valide")
    data, filename = genera_xlsx(anno, entreprise.strip(), collaborateur.strip(), mission_val)
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}",
            "Cache-Control": "no-store",
        },
    )


# Route catch-all REGISTRATA PER ULTIMA: qualunque percorso passi il runtime
# (alcune versioni rimontano i path in modo imprevedibile), se c'e' un anno
# valido nei parametri genera il file, altrimenti rimanda al form.
from fastapi.responses import RedirectResponse


@app.get("/{percorso:path}")
def catch_all(percorso: str, anno: int = 0, entreprise: str = "",
              collaborateur: str = "", mission: str = ""):
    try:
        anno_val = anno
    except Exception:
        anno_val = 0
    if anno_val and 1900 <= anno_val <= 2999:
        mission_val = None
        if mission.strip():
            try:
                mission_val = int(mission.strip())
            except ValueError:
                pass
        data, filename = genera_xlsx(anno_val, entreprise.strip(),
                                     collaborateur.strip(), mission_val)
        return Response(
            content=data,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}",
                "Cache-Control": "no-store",
            },
        )
    return RedirectResponse("/")
