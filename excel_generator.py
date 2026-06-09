"""
excel_generator.py
Genera el Excel con formato igual a la imagen:
  VISA | STOCK ANTIGUO | ALTAS | TOTAL | %
Filas por código, total al pie, % resaltado en amarillo para ACEPTADOS.
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

BANK_COLORS = {
    "Banco Columbia":    "003087",
    "Banco Galicia":     "E4002B",
    "Banco Hipotecario": "00843D",
}

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
THICK_BOTTOM = Border(left=THIN, right=THIN, top=THIN,
                      bottom=Side(style="medium", color="888888"))

YELLOW  = "FFFF00"
HEADER_BG = "D9D9D9"
TOTAL_BG  = "D9E1F2"
WHITE     = "FFFFFF"
ALT_ROW   = "F2F4FB"


def _cell(ws, row, col, value, bold=False, bg=None, fg="000000",
          halign="center", fmt=None, border=BORDER, wrap=False, size=10):
    c = ws.cell(row=row, column=col, value=value)
    c.font      = Font(name="Arial", bold=bold, size=size, color=fg)
    c.alignment = Alignment(horizontal=halign, vertical="center", wrap_text=wrap)
    c.border    = border
    if bg:
        c.fill = PatternFill("solid", start_color=bg)
    if fmt:
        c.number_format = fmt
    return c


def generate_excel(result: dict, out_path: str, bank: str, subtype: str, period: str):
    wb = Workbook()
    ws = wb.active
    ws.title = f"{subtype}"

    hcolor = BANK_COLORS.get(bank, "003087")
    year   = period.split("/")[1] if "/" in period else period

    # Columnas: A=descripción, B=stock, C=altas, D=total, E=%
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 15
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 10
    ws.column_dimensions["E"].width = 10

    # ── Fila 1: año centrado sobre B:E ──
    ws.merge_cells("B1:E1")
    c = ws["B1"]
    c.value     = year
    c.font      = Font(name="Arial", bold=True, size=11, color="000000")
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border    = BORDER
    ws.row_dimensions[1].height = 20

    # ── Fila 2: período + % header ──
    ws.merge_cells("B2:D2")
    c = ws["B2"]
    c.value     = period.upper().replace("/", " ").replace("0", "").lstrip()
    # Limpiar: "MAYO 2026"
    import calendar, locale
    try:
        mes, anio = period.split("/")
        mname = calendar.month_name[int(mes)].upper()
        c.value = f"{mname} {anio}"
    except Exception:
        c.value = period

    c.font      = Font(name="Arial", bold=True, size=11)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border    = BORDER
    ws.row_dimensions[2].height = 20

    _cell(ws, 2, 5, "%", bold=True, halign="center", border=BORDER)

    # ── Fila 3: encabezados de columna ──
    headers = [subtype.upper(), "STOCK ANTIGUO", "ALTAS", "TOTAL", "%"]
    for col, h in enumerate(headers, 1):
        _cell(ws, 3, col, h, bold=True, bg=HEADER_BG,
              halign="center" if col > 1 else "left",
              border=BORDER, wrap=True)
    ws.row_dimensions[3].height = 24

    # ── Filas de datos ────────────────────────────────────────────────────────
    rows = result["rows"]
    for i, row in enumerate(rows):
        r  = i + 4
        bg = ALT_ROW if i % 2 == 0 else WHITE
        is_accepted = (row["codigo"] == "000")

        # Determinar si el % va con fondo amarillo (como en la imagen)
        pct_bg = YELLOW if is_accepted else bg

        stock = row["stock"] if row["stock"] > 0 else None
        altas = row["altas"] if row["altas"] > 0 else None
        total = row["total"] if row["total"] > 0 else None

        _cell(ws, r, 1, row["descripcion"], bold=is_accepted,
              bg=bg, halign="left", border=BORDER)
        _cell(ws, r, 2, stock or "-", bg=bg, halign="center",
              fmt="#,##0" if stock else None, border=BORDER)
        _cell(ws, r, 3, altas or "-", bg=bg, halign="center",
              fmt="#,##0" if altas else None, border=BORDER)
        _cell(ws, r, 4, total or "-", bg=bg, halign="center",
              fmt="#,##0" if total else None, border=BORDER)
        _cell(ws, r, 5, row["porcentaje"] / 100, bg=pct_bg,
              halign="center", fmt="0,00%", border=BORDER,
              bold=is_accepted)
        ws.row_dimensions[r].height = 17

    # ── Fila TOTAL PRESENTADOS ────────────────────────────────────────────────
    total_row = len(rows) + 4
    tot = result["totals"]
    _cell(ws, total_row, 1, "TOTAL PRESENTADOS", bold=True,
          bg=TOTAL_BG, halign="left", border=BORDER)
    _cell(ws, total_row, 2, tot["stock"], bold=True,
          bg=TOTAL_BG, fmt="#,##0", border=BORDER)
    _cell(ws, total_row, 3, tot["altas"], bold=True,
          bg=TOTAL_BG, fmt="#,##0", border=BORDER)
    _cell(ws, total_row, 4, tot["total"], bold=True,
          bg=TOTAL_BG, fmt="#,##0", border=BORDER)
    _cell(ws, total_row, 5, 1.0, bold=True,
          bg=TOTAL_BG, fmt="0,00%", border=BORDER)
    ws.row_dimensions[total_row].height = 20

    # ── Nota al pie ───────────────────────────────────────────────────────────
    note_row = total_row + 2
    ws.merge_cells(f"A{note_row}:E{note_row}")
    n = ws.cell(row=note_row, column=1,
                value=f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  "
                      f"STOCK ANTIGUO = Lead IDs ya registrados en meses anteriores  |  "
                      f"ALTAS = Lead IDs nuevos este período")
    n.font      = Font(name="Arial", size=8, italic=True, color="888888")
    n.alignment = Alignment(horizontal="left")

    ws.freeze_panes = "A4"
    wb.save(out_path)
