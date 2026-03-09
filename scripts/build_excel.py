import json, re
from datetime import datetime, date
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side,
    GradientFill
)
from openpyxl.styles.numbers import FORMAT_PERCENTAGE_00
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from openpyxl.chart import BarChart, Reference, LineChart
from openpyxl.chart.series import SeriesLabel

# ─── Paleta de colores ────────────────────────────────────────
C_HEADER_DARK   = "1F3864"   # azul oscuro
C_HEADER_MED    = "2E75B6"   # azul medio
C_HEADER_LIGHT  = "D6E4F0"   # azul muy claro (fila alternada)
C_ACCENT_GREEN  = "1A7F4B"
C_ACCENT_RED    = "C00000"
C_ACCENT_ORANGE = "D46B08"
C_ACCENT_YELLOW = "FFF2CC"
C_WHITE         = "FFFFFF"
C_GRAY_LIGHT    = "F2F2F2"
C_GRAY_MED      = "D9D9D9"
C_BLACK         = "000000"
C_LIME          = "E2EFDA"
C_RED_LIGHT     = "FCE4D6"

def hdr_font(bold=True, color=C_WHITE, sz=10):
    return Font(name="Arial", bold=bold, color=color, size=sz)

def body_font(bold=False, color=C_BLACK, sz=10):
    return Font(name="Arial", bold=bold, color=color, size=sz)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def center(wrap=False):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def left(wrap=False):
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap)

def right():
    return Alignment(horizontal="right", vertical="center")

def thin_border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def bottom_border():
    s = Side(style="medium", color="2E75B6")
    return Border(bottom=s)

def set_col_width(ws, col_widths: dict):
    for col, w in col_widths.items():
        ws.column_dimensions[col].width = w

def header_row(ws, row, cols, bg=C_HEADER_MED, fg=C_WHITE, sz=10):
    for col, val in cols.items():
        c = ws[f"{col}{row}"]
        c.value = val
        c.font = hdr_font(sz=sz, color=fg)
        c.fill = fill(bg)
        c.alignment = center(wrap=True)
        c.border = thin_border()

def style_data_row(ws, row, col_start, col_end, alt=False):
    bg = C_GRAY_LIGHT if alt else C_WHITE
    for col in range(col_start, col_end + 1):
        c = ws.cell(row=row, column=col)
        if not c.font or not c.font.bold:
            c.font = body_font()
        c.fill = fill(bg)
        c.border = thin_border()

# ═══════════════════════════════════════════════════════════════
# CARGA DE DATOS
# ═══════════════════════════════════════════════════════════════
with open("/sessions/gallant-stoic-ptolemy/datos_produccion.json", encoding="utf-8") as f:
    datos = json.load(f)

for d in datos:
    d["Fecha_dt"] = datetime.strptime(d["Fecha"], "%Y-%m-%d")

# Auxiliares
LINEAS_COD  = ["L1", "L2", "L3", "L4"]
LINEAS_NOMBRE = {
    "L1": "Línea Frutilla",
    "L2": "Línea Durazno",
    "L3": "Línea Frutos Rojos",
    "L4": "Línea Cítricos",
}
METAS_TURNO = {"L1": 1400, "L2": 1200, "L3": 1100, "L4": 1300}
TIPOS_PARO_LISTA = ["Mecánico", "Eléctrico", "Calidad", "Limpieza CIP", "Planificado", "Abastecimiento MP"]

wb = Workbook()
wb.remove(wb.active)  # remove default sheet

# ═══════════════════════════════════════════════════════════════
# HOJA 1: CONFIG
# ═══════════════════════════════════════════════════════════════
ws_cfg = wb.create_sheet("CONFIG")
ws_cfg.sheet_view.showGridLines = False
ws_cfg.sheet_properties.tabColor = "1F3864"

# Título
ws_cfg.merge_cells("A1:F1")
c = ws_cfg["A1"]
c.value = "⚙  CONFIGURACIÓN DEL SISTEMA — Fábrica de Alimentos"
c.font = Font(name="Arial", bold=True, size=14, color=C_WHITE)
c.fill = fill(C_HEADER_DARK)
c.alignment = center()
ws_cfg.row_dimensions[1].height = 30

ws_cfg.merge_cells("A2:F2")
ws_cfg["A2"].value = "Modificar solo las celdas en AZUL. No alterar columnas de fórmulas."
ws_cfg["A2"].font = Font(name="Arial", italic=True, size=9, color="595959")
ws_cfg["A2"].fill = fill(C_ACCENT_YELLOW)
ws_cfg["A2"].alignment = center()

# Sección Líneas
ws_cfg.merge_cells("A4:F4")
ws_cfg["A4"].value = "LÍNEAS DE PRODUCCIÓN"
ws_cfg["A4"].font = hdr_font(sz=11)
ws_cfg["A4"].fill = fill(C_HEADER_MED)
ws_cfg["A4"].alignment = center()

header_row(ws_cfg, 5,
    {"A":"Código","B":"Nombre Línea","C":"Meta por Turno (kg)","D":"Horas por Turno","E":"Turnos por Día","F":"Meta Diaria (kg)"},
    bg=C_HEADER_DARK)

lineas_data = [
    ("L1", "Línea Frutilla",     1400, 8, 2),
    ("L2", "Línea Durazno",      1200, 8, 2),
    ("L3", "Línea Frutos Rojos", 1100, 8, 2),
    ("L4", "Línea Cítricos",     1300, 8, 2),
]
for i, (cod, nom, meta, hs, turnos) in enumerate(lineas_data, start=6):
    row = i
    ws_cfg.cell(row, 1, cod).font   = body_font(bold=True, color="0070C0")
    ws_cfg.cell(row, 2, nom)
    ws_cfg.cell(row, 3, meta).font  = body_font(color="0000FF")   # azul = input
    ws_cfg.cell(row, 4, hs).font    = body_font(color="0000FF")
    ws_cfg.cell(row, 5, turnos).font= body_font(color="0000FF")
    ws_cfg.cell(row, 6, f"=C{row}*E{row}")  # fórmula → negro
    for col in range(1, 7):
        c = ws_cfg.cell(row, col)
        c.alignment = center()
        c.border = thin_border()
        c.fill = fill(C_GRAY_LIGHT if i % 2 == 0 else C_WHITE)

# Sección Tipos de Paro
ws_cfg.merge_cells("A12:F12")
ws_cfg["A12"].value = "CLASIFICACIÓN DE PAROS"
ws_cfg["A12"].font = hdr_font(sz=11)
ws_cfg["A12"].fill = fill(C_HEADER_MED)
ws_cfg["A12"].alignment = center()

header_row(ws_cfg, 13, {"A":"Tipo de Paro","B":"Categoría","C":"Impacto","D":"","E":"","F":""}, bg=C_HEADER_DARK)

paros_cfg = [
    ("Mecánico",           "No Planificado", "Alto"),
    ("Eléctrico",          "No Planificado", "Alto"),
    ("Calidad",            "No Planificado", "Medio"),
    ("Limpieza CIP",       "Planificado",    "Bajo"),
    ("Planificado",        "Planificado",    "Bajo"),
    ("Abastecimiento MP",  "Externo",        "Medio"),
]
for i, (tipo, cat, imp) in enumerate(paros_cfg, start=14):
    ws_cfg.cell(i, 1, tipo)
    ws_cfg.cell(i, 2, cat)
    ws_cfg.cell(i, 3, imp)
    for col in range(1, 7):
        c = ws_cfg.cell(i, col)
        c.font = body_font()
        c.alignment = center()
        c.border = thin_border()
        c.fill = fill(C_GRAY_LIGHT if i % 2 == 0 else C_WHITE)

# Nota Power Query
ws_cfg.merge_cells("A21:F21")
ws_cfg["A21"].value = "CONEXIÓN POWER QUERY — Pasos para conectar al JSON"
ws_cfg["A21"].font = hdr_font(sz=11)
ws_cfg["A21"].fill = fill(C_ACCENT_GREEN)
ws_cfg["A21"].alignment = center()

pq_pasos = [
    ("1.", "Datos → Obtener datos → Desde archivo → JSON"),
    ("2.", "Seleccionar datos_produccion.json (misma carpeta que este Excel)"),
    ("3.", "En Power Query: clic derecho en la tabla → 'En tabla' → Expandir columnas"),
    ("4.", "Renombrar la consulta como 'RAW_DATA' y cargar 'Solo conexión'"),
    ("5.", "Desde Administrar consultas → Cargar en → Hoja existente RAW_DATA → celda A2"),
    ("6.", "El botón 'Actualizar Todo' del DASHBOARD actualizará automáticamente"),
]
for i, (n, paso) in enumerate(pq_pasos, start=22):
    ws_cfg.cell(i, 1, n).font = body_font(bold=True, color="0070C0")
    ws_cfg.merge_cells(f"B{i}:F{i}")
    ws_cfg.cell(i, 2, paso).font = body_font()
    ws_cfg.cell(i, 2).alignment = left()
    for col in range(1, 7):
        ws_cfg.cell(i, col).border = thin_border()
        ws_cfg.cell(i, col).fill = fill(C_GRAY_LIGHT if i % 2 == 0 else C_WHITE)

set_col_width(ws_cfg, {"A":10,"B":30,"C":22,"D":16,"E":16,"F":16})

# ═══════════════════════════════════════════════════════════════
# HOJA 2: RAW_DATA
# ═══════════════════════════════════════════════════════════════
ws_raw = wb.create_sheet("RAW_DATA")
ws_raw.sheet_view.showGridLines = False
ws_raw.sheet_properties.tabColor = "2E75B6"

COLS_RAW = [
    ("Fecha","A"),("Linea","B"),("Nombre_Linea","C"),("Turno","D"),
    ("Producto","E"),("Operario","F"),("Cant_Producida_kg","G"),
    ("Meta_Turno_kg","H"),("Tiempo_Operacion_min","I"),("Tiempo_Paro_min","J"),
    ("Tiempo_Efectivo_min","K"),("Tipo_Paro","L"),("Desc_Paro","M"),
    ("Materia_Prima_kg","N"),("Merma_kg","O"),("Lotes_Completados","P"),
]

ws_raw.merge_cells("A1:P1")
c = ws_raw["A1"]
c.value = "RAW_DATA — Datos de Producción (actualizado por Power Query)"
c.font = Font(name="Arial", bold=True, size=11, color=C_WHITE)
c.fill = fill(C_HEADER_DARK)
c.alignment = center()

header_row(ws_raw, 2,
    {col: name for name, col in COLS_RAW},
    bg=C_HEADER_MED)

for i, rec in enumerate(datos, start=3):
    row = i
    ws_raw.cell(row, 1,  rec["Fecha"]).number_format = "DD/MM/YYYY"
    ws_raw.cell(row, 1).value = datetime.strptime(rec["Fecha"], "%Y-%m-%d")
    ws_raw.cell(row, 2,  rec["Linea"])
    ws_raw.cell(row, 3,  rec["Nombre_Linea"])
    ws_raw.cell(row, 4,  rec["Turno"])
    ws_raw.cell(row, 5,  rec["Producto"])
    ws_raw.cell(row, 6,  rec["Operario"])
    ws_raw.cell(row, 7,  rec["Cant_Producida_kg"])
    ws_raw.cell(row, 8,  rec["Meta_Turno_kg"])
    ws_raw.cell(row, 9,  rec["Tiempo_Operacion_min"])
    ws_raw.cell(row, 10, rec["Tiempo_Paro_min"])
    ws_raw.cell(row, 11, rec["Tiempo_Efectivo_min"])
    ws_raw.cell(row, 12, rec["Tipo_Paro"])
    ws_raw.cell(row, 13, rec["Desc_Paro"])
    ws_raw.cell(row, 14, rec["Materia_Prima_kg"])
    ws_raw.cell(row, 15, rec["Merma_kg"])
    ws_raw.cell(row, 16, rec["Lotes_Completados"])
    alt = (i % 2 == 0)
    for col in range(1, 17):
        c = ws_raw.cell(row, col)
        c.font = body_font(sz=9)
        c.fill = fill(C_GRAY_LIGHT if alt else C_WHITE)
        c.border = thin_border()
        c.alignment = center() if col in [1,2,4,9,10,11,16] else left()
    ws_raw.cell(row, 1).number_format = "DD/MM/YYYY"
    for col in [7,8,14,15]:
        ws_raw.cell(row, col).number_format = '#,##0.0'
    ws_raw.cell(row, 16).number_format = '0'

set_col_width(ws_raw, {
    "A":13,"B":8,"C":20,"D":10,"E":28,"F":16,
    "G":18,"H":16,"I":20,"J":17,"K":20,
    "L":18,"M":32,"N":18,"O":12,"P":18,
})

ws_raw.freeze_panes = "A3"

NROW = len(datos) + 2  # última fila de datos

# ═══════════════════════════════════════════════════════════════
# HOJA 3: REPORTE_DIARIO
# ═══════════════════════════════════════════════════════════════
ws_dia = wb.create_sheet("REPORTE_DIARIO")
ws_dia.sheet_view.showGridLines = False
ws_dia.sheet_properties.tabColor = "1A7F4B"

ws_dia.merge_cells("A1:J1")
c = ws_dia["A1"]
c.value = "REPORTE DIARIO DE PRODUCCIÓN"
c.font = Font(name="Arial", bold=True, size=14, color=C_WHITE)
c.fill = fill(C_HEADER_DARK)
c.alignment = center()
ws_dia.row_dimensions[1].height = 28

# Filtro de fecha
ws_dia["A3"].value = "Seleccionar Fecha:"
ws_dia["A3"].font = hdr_font(color=C_BLACK, sz=10)
ws_dia["A3"].fill = fill(C_ACCENT_YELLOW)
ws_dia["A3"].alignment = right()
ws_dia["B3"].value = datetime(2026, 3, 31)
ws_dia["B3"].number_format = "DD/MM/YYYY"
ws_dia["B3"].font = Font(name="Arial", bold=True, size=11, color="0000FF")
ws_dia["B3"].fill = fill(C_ACCENT_YELLOW)
ws_dia["B3"].alignment = center()
ws_dia["B3"].border = Border(
    bottom=Side(style="medium", color="0070C0"),
    top=Side(style="medium", color="0070C0"),
    left=Side(style="medium", color="0070C0"),
    right=Side(style="medium", color="0070C0"),
)
ws_dia["C3"].value = "← Cambiar fecha para actualizar el reporte"
ws_dia["C3"].font = Font(name="Arial", italic=True, size=9, color="595959")
ws_dia["C3"].alignment = left()

# KPIs del día (fila 5)
kpi_labels = [
    ("A5","B5","Producción Total (kg)"),
    ("D5","E5","Meta Total (kg)"),
    ("G5","H5","Cumplimiento Día"),
    ("A7","B7","Total Paros (min)"),
    ("D7","E7","Eficiencia Promedio"),
    ("G7","H7","Líneas en Meta"),
]
for lbl_col, val_col, txt in kpi_labels:
    ws_dia.merge_cells(f"{lbl_col}:{val_col}")
    c = ws_dia[lbl_col]
    c.value = txt
    c.font = hdr_font(sz=9)
    c.fill = fill(C_HEADER_MED)
    c.alignment = center()

# Fórmulas KPI
# Fecha de filtro en B3
ws_dia["A6"].value = '=SUMPRODUCT((RAW_DATA!A3:A' + str(NROW) + '=B3)*RAW_DATA!G3:G' + str(NROW) + ')'
ws_dia["B6"] = ws_dia["A6"].value
ws_dia.merge_cells("A6:B6")
ws_dia["A6"].value = f'=SUMPRODUCT((RAW_DATA!A3:A{NROW}=B3)*RAW_DATA!G3:G{NROW})'
ws_dia["A6"].number_format = '#,##0.0'

ws_dia.merge_cells("D6:E6")
ws_dia["D6"].value = f'=SUMPRODUCT((RAW_DATA!A3:A{NROW}=B3)*RAW_DATA!H3:H{NROW})'
ws_dia["D6"].number_format = '#,##0.0'

ws_dia.merge_cells("G6:H6")
ws_dia["G6"].value = '=IFERROR(A6/D6,0)'
ws_dia["G6"].number_format = '0.0%'

ws_dia.merge_cells("A8:B8")
ws_dia["A8"].value = f'=SUMPRODUCT((RAW_DATA!A3:A{NROW}=B3)*RAW_DATA!J3:J{NROW})'
ws_dia["A8"].number_format = '#,##0'

ws_dia.merge_cells("D8:E8")
ws_dia["D8"].value = '=IFERROR(A6/D6,0)'
ws_dia["D8"].number_format = '0.0%'

ws_dia.merge_cells("G8:H8")
ws_dia["G8"].value = f'=COUNTIFS(RAW_DATA!A3:A{NROW},B3,RAW_DATA!G3:G{NROW},">="&RAW_DATA!H3:H{NROW})'
ws_dia["G8"].number_format = '0'

for cell_id in ["A6","D6","G6","A8","D8","G8"]:
    c = ws_dia[cell_id]
    c.font = Font(name="Arial", bold=True, size=16, color=C_HEADER_DARK)
    c.fill = fill(C_GRAY_LIGHT)
    c.alignment = center()
    c.border = Border(
        bottom=Side(style="medium", color="2E75B6"),
        top=Side(style="thin", color="BFBFBF"),
        left=Side(style="thin", color="BFBFBF"),
        right=Side(style="thin", color="BFBFBF"),
    )

# Tabla detalle por línea
ws_dia.row_dimensions[10].height = 6

COLS_DIARIO = {
    "A":"Línea","B":"Nombre","C":"Prod. Real (kg)","D":"Meta (kg)",
    "E":"Cumplimiento","F":"Paros (min)","G":"Eficiencia","H":"Lotes","I":"Merma (kg)","J":"Merma %",
}
header_row(ws_dia, 11, COLS_DIARIO, bg=C_HEADER_DARK)

for i, cod in enumerate(LINEAS_COD, start=12):
    r = i
    ws_dia.cell(r, 1, cod).font = body_font(bold=True)
    ws_dia.cell(r, 2, LINEAS_NOMBRE[cod])

    prod  = f'=SUMPRODUCT((RAW_DATA!A3:A{NROW}=B3)*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!G3:G{NROW})'
    meta  = f'=SUMPRODUCT((RAW_DATA!A3:A{NROW}=B3)*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!H3:H{NROW})'
    paros = f'=SUMPRODUCT((RAW_DATA!A3:A{NROW}=B3)*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!J3:J{NROW})'
    lotes = f'=SUMPRODUCT((RAW_DATA!A3:A{NROW}=B3)*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!P3:P{NROW})'
    merma = f'=SUMPRODUCT((RAW_DATA!A3:A{NROW}=B3)*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!O3:O{NROW})'
    mp    = f'=SUMPRODUCT((RAW_DATA!A3:A{NROW}=B3)*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!N3:N{NROW})'

    ws_dia.cell(r, 3, prod).number_format  = '#,##0.0'
    ws_dia.cell(r, 4, meta).number_format  = '#,##0.0'
    ws_dia.cell(r, 5, f'=IFERROR(C{r}/D{r},0)').number_format = '0.0%'
    ws_dia.cell(r, 6, paros).number_format = '#,##0'
    ws_dia.cell(r, 7, f'=IFERROR(C{r}/D{r},0)').number_format = '0.0%'
    ws_dia.cell(r, 8, lotes).number_format = '0'
    ws_dia.cell(r, 9, merma).number_format = '#,##0.0'
    mp_cell = f'=SUMPRODUCT((RAW_DATA!A3:A{NROW}=B3)*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!N3:N{NROW})'
    ws_dia.cell(r, 10, f'=IFERROR(I{r}/{mp_cell},0)').number_format = '0.00%'
    style_data_row(ws_dia, r, 1, 10, alt=(i % 2 == 0))

# Fila de totales
r_tot = 16
ws_dia.merge_cells(f"A{r_tot}:B{r_tot}")
ws_dia.cell(r_tot, 1, "TOTAL DÍA").font = hdr_font()
ws_dia.cell(r_tot, 1).fill = fill(C_HEADER_DARK)
ws_dia.cell(r_tot, 1).alignment = center()
for col in range(3, 11):
    if col in [3,4,6,8,9]:
        f = f'=SUM({get_column_letter(col)}12:{get_column_letter(col)}15)'
    elif col == 5:
        f = '=IFERROR(C16/D16,0)'
    elif col == 7:
        f = '=IFERROR(C16/D16,0)'
    elif col == 10:
        f = '=IFERROR(I16/SUMPRODUCT((RAW_DATA!A3:A' + str(NROW) + '=B3)*RAW_DATA!N3:N' + str(NROW) + '),0)'
    else:
        f = ''
    c = ws_dia.cell(r_tot, col, f)
    c.font = hdr_font()
    c.fill = fill(C_HEADER_DARK)
    c.alignment = center()
    if col in [5,7,10]:
        c.number_format = '0.0%'
    elif col in [3,4,9]:
        c.number_format = '#,##0.0'
    else:
        c.number_format = '#,##0'

# Formato condicional — Cumplimiento (col E = 5)
from openpyxl.formatting.rule import ColorScaleRule
ws_dia.conditional_formatting.add(
    f"E12:E15",
    ColorScaleRule(
        start_type="num", start_value=0.7, start_color="FFC7CE",
        mid_type="num",   mid_value=0.9,   mid_color="FFEB9C",
        end_type="num",   end_value=1.0,   end_color="C6EFCE",
    )
)

set_col_width(ws_dia, {"A":8,"B":22,"C":16,"D":14,"E":14,"F":13,"G":13,"H":10,"I":13,"J":11})

# ═══════════════════════════════════════════════════════════════
# HOJA 4: EFICIENCIA_LINEAS
# ═══════════════════════════════════════════════════════════════
ws_ef = wb.create_sheet("EFICIENCIA_LINEAS")
ws_ef.sheet_view.showGridLines = False
ws_ef.sheet_properties.tabColor = "ED7D31"

ws_ef.merge_cells("A1:L1")
c = ws_ef["A1"]
c.value = "EFICIENCIA POR LÍNEA — Resumen Mensual"
c.font = Font(name="Arial", bold=True, size=14, color=C_WHITE)
c.fill = fill(C_HEADER_DARK)
c.alignment = center()
ws_ef.row_dimensions[1].height = 28

meses = [("Enero", 1), ("Febrero", 2), ("Marzo", 3)]

# Tabla resumen de eficiencia por línea/mes
COLS_EF = {"A":"Línea","B":"Nombre"}
for mes_nom, _ in meses:
    COLS_EF[get_column_letter(len(COLS_EF)+1)] = f"Prod. {mes_nom} (kg)"
    COLS_EF[get_column_letter(len(COLS_EF)+1)] = f"Meta {mes_nom} (kg)"
    COLS_EF[get_column_letter(len(COLS_EF)+1)] = f"Ef. {mes_nom}"

header_row(ws_ef, 3, COLS_EF, bg=C_HEADER_DARK)

for i, cod in enumerate(LINEAS_COD, start=4):
    r = i
    ws_ef.cell(r, 1, cod).font = body_font(bold=True)
    ws_ef.cell(r, 2, LINEAS_NOMBRE[cod])
    col_offset = 3
    for mes_nom, mes_num in meses:
        prod_f = (f'=SUMPRODUCT((MONTH(RAW_DATA!A3:A{NROW})={mes_num})'
                  f'*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!G3:G{NROW})')
        meta_f = (f'=SUMPRODUCT((MONTH(RAW_DATA!A3:A{NROW})={mes_num})'
                  f'*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!H3:H{NROW})')
        ef_f   = f'=IFERROR({get_column_letter(col_offset)}{r}/{get_column_letter(col_offset+1)}{r},0)'
        ws_ef.cell(r, col_offset,   prod_f).number_format = '#,##0'
        ws_ef.cell(r, col_offset+1, meta_f).number_format = '#,##0'
        ws_ef.cell(r, col_offset+2, ef_f).number_format   = '0.0%'
        col_offset += 3
    style_data_row(ws_ef, r, 1, 11, alt=(i % 2 == 0))

# Fila totales
r_ef_tot = 8
ws_ef.merge_cells(f"A{r_ef_tot}:B{r_ef_tot}")
ws_ef.cell(r_ef_tot, 1, "TOTAL PLANTA").font = hdr_font()
ws_ef.cell(r_ef_tot, 1).fill = fill(C_HEADER_DARK)
ws_ef.cell(r_ef_tot, 1).alignment = center()
for col in range(3, 12):
    lc = get_column_letter(col)
    if (col - 3) % 3 == 2:  # columnas de eficiencia
        c_prod = get_column_letter(col - 2)
        c_meta = get_column_letter(col - 1)
        f = f'=IFERROR(SUM({c_prod}4:{c_prod}7)/SUM({c_meta}4:{c_meta}7),0)'
        fmt = '0.0%'
    else:
        f = f'=SUM({lc}4:{lc}7)'
        fmt = '#,##0'
    c = ws_ef.cell(r_ef_tot, col, f)
    c.number_format = fmt
    c.font = hdr_font()
    c.fill = fill(C_HEADER_DARK)
    c.alignment = center()

# Formato condicional eficiencia
for col_ef in ["D","G","J"]:
    ws_ef.conditional_formatting.add(
        f"{col_ef}4:{col_ef}7",
        ColorScaleRule(
            start_type="num", start_value=0.75, start_color="FFC7CE",
            mid_type="num",   mid_value=0.90,   mid_color="FFEB9C",
            end_type="num",   end_value=1.05,   end_color="C6EFCE",
        )
    )

# Tabla OEE por línea/mes
ws_ef.merge_cells("A10:K10")
ws_ef["A10"].value = "OEE POR LÍNEA — Overall Equipment Effectiveness"
ws_ef["A10"].font = hdr_font(sz=11)
ws_ef["A10"].fill = fill(C_HEADER_MED)
ws_ef["A10"].alignment = center()

oee_cols = {"A":"Línea","B":"Nombre"}
for mes_nom, _ in meses:
    oee_cols[get_column_letter(len(oee_cols)+1)] = f"Dispon. {mes_nom}"
    oee_cols[get_column_letter(len(oee_cols)+1)] = f"Rendim. {mes_nom}"
    oee_cols[get_column_letter(len(oee_cols)+1)] = f"OEE {mes_nom}"

header_row(ws_ef, 11, oee_cols, bg=C_ACCENT_GREEN)

for i, cod in enumerate(LINEAS_COD, start=12):
    r = i
    ws_ef.cell(r, 1, cod).font = body_font(bold=True)
    ws_ef.cell(r, 2, LINEAS_NOMBRE[cod])
    col_offset = 3
    for mes_nom, mes_num in meses:
        # Disponibilidad = (Tiempo_Op - Tiempo_Paro) / Tiempo_Op
        disp = (f'=IFERROR(('
                f'SUMPRODUCT((MONTH(RAW_DATA!A3:A{NROW})={mes_num})*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!I3:I{NROW})'
                f'-SUMPRODUCT((MONTH(RAW_DATA!A3:A{NROW})={mes_num})*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!J3:J{NROW}))/'
                f'SUMPRODUCT((MONTH(RAW_DATA!A3:A{NROW})={mes_num})*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!I3:I{NROW}),0)')
        # Rendimiento = Prod_Real / Meta
        rend_prod = get_column_letter(col_offset - 3 + 3) if col_offset > 3 else "C"
        rend = (f'=IFERROR('
                f'SUMPRODUCT((MONTH(RAW_DATA!A3:A{NROW})={mes_num})*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!G3:G{NROW})/'
                f'SUMPRODUCT((MONTH(RAW_DATA!A3:A{NROW})={mes_num})*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!H3:H{NROW}),0)')
        # OEE = Disp * Rend (calidad asumida ~97% estándar industria)
        oee = f'=IFERROR({get_column_letter(col_offset)}{r}*{get_column_letter(col_offset+1)}{r}*0.97,0)'
        ws_ef.cell(r, col_offset,   disp).number_format = '0.0%'
        ws_ef.cell(r, col_offset+1, rend).number_format = '0.0%'
        ws_ef.cell(r, col_offset+2, oee).number_format  = '0.0%'
        col_offset += 3
    style_data_row(ws_ef, r, 1, 11, alt=(i % 2 == 0))

set_col_width(ws_ef, {
    "A":8,"B":22,"C":15,"D":14,"E":12,"F":15,"G":14,"H":12,"I":15,"J":14,"K":12
})

# ═══════════════════════════════════════════════════════════════
# HOJA 5: PAROS
# ═══════════════════════════════════════════════════════════════
ws_par = wb.create_sheet("PAROS")
ws_par.sheet_view.showGridLines = False
ws_par.sheet_properties.tabColor = "C00000"

ws_par.merge_cells("A1:H1")
c = ws_par["A1"]
c.value = "ANÁLISIS DE PAROS — Pareto por Tipo"
c.font = Font(name="Arial", bold=True, size=14, color=C_WHITE)
c.fill = fill("C00000")
c.alignment = center()
ws_par.row_dimensions[1].height = 28

ws_par["A3"].value = "Mes a analizar (1=Enero, 2=Febrero, 3=Marzo, 0=Todos):"
ws_par["A3"].font = hdr_font(color=C_BLACK, sz=10)
ws_par["A3"].fill = fill(C_ACCENT_YELLOW)
ws_par["A3"].alignment = right()
ws_par.merge_cells("A3:E3")
ws_par["F3"].value = 0
ws_par["F3"].font = Font(name="Arial", bold=True, size=12, color="0000FF")
ws_par["F3"].fill = fill(C_ACCENT_YELLOW)
ws_par["F3"].alignment = center()
ws_par["G3"].value = "← 0 = Todos los meses"
ws_par["G3"].font = Font(name="Arial", italic=True, size=9, color="595959")

header_row(ws_par, 5,
    {"A":"Tipo de Paro","B":"Cant. Eventos","C":"Total Minutos","D":"% del Total","E":"Acumulado %","F":"Clasificación Pareto"},
    bg="C00000")

for i, tipo in enumerate(TIPOS_PARO_LISTA, start=6):
    r = i
    ws_par.cell(r, 1, tipo)
    # Contar eventos con filtro de mes
    ws_par.cell(r, 2, (
        f'=IF(F3=0,'
        f'COUNTIF(RAW_DATA!L3:L{NROW},A{r}),'
        f'COUNTIFS(RAW_DATA!L3:L{NROW},A{r},MONTH(RAW_DATA!A3:A{NROW}),F3))'
    )).number_format = '#,##0'
    ws_par.cell(r, 3, (
        f'=IF(F3=0,'
        f'SUMIF(RAW_DATA!L3:L{NROW},A{r},RAW_DATA!J3:J{NROW}),'
        f'SUMPRODUCT((RAW_DATA!L3:L{NROW}=A{r})*(MONTH(RAW_DATA!A3:A{NROW})=F3)*RAW_DATA!J3:J{NROW}))'
    )).number_format = '#,##0'
    ws_par.cell(r, 4, f'=IFERROR(C{r}/SUM(C6:C11),0)').number_format = '0.0%'
    ws_par.cell(r, 5, f'=IFERROR(SUM(D6:D{r}),0)').number_format    = '0.0%'
    ws_par.cell(r, 6, f'=IF(E{r}<=0.8,"A - Crítico",IF(E{r}<=0.95,"B - Moderado","C - Menor"))')
    style_data_row(ws_par, r, 1, 6, alt=(i % 2 == 0))

# Total
r_par_tot = 12
ws_par.merge_cells(f"A{r_par_tot}:B{r_par_tot}")
ws_par.cell(r_par_tot, 1, "TOTAL").font = hdr_font()
ws_par.cell(r_par_tot, 1).fill = fill("C00000")
ws_par.cell(r_par_tot, 1).alignment = center()
ws_par.cell(r_par_tot, 3, "=SUM(C6:C11)").number_format = '#,##0'
ws_par.cell(r_par_tot, 3).font = hdr_font()
ws_par.cell(r_par_tot, 3).fill = fill("C00000")
ws_par.cell(r_par_tot, 3).alignment = center()

# Formato condicional clasificación Pareto
from openpyxl.formatting.rule import CellIsRule
ws_par.conditional_formatting.add(
    "F6:F11",
    CellIsRule(operator="equal", formula=['"A - Crítico"'],
               fill=fill("FFC7CE"), font=Font(name="Arial", bold=True, color="9C0006"))
)
ws_par.conditional_formatting.add(
    "F6:F11",
    CellIsRule(operator="equal", formula=['"B - Moderado"'],
               fill=fill("FFEB9C"), font=Font(name="Arial", bold=True, color="9C6500"))
)
ws_par.conditional_formatting.add(
    "F6:F11",
    CellIsRule(operator="equal", formula=['"C - Menor"'],
               fill=fill("C6EFCE"), font=Font(name="Arial", bold=True, color="276221"))
)

# Tabla paros por línea
ws_par.merge_cells("A14:H14")
ws_par["A14"].value = "PAROS POR LÍNEA"
ws_par["A14"].font = hdr_font(sz=11)
ws_par["A14"].fill = fill(C_HEADER_MED)
ws_par["A14"].alignment = center()

header_row(ws_par, 15,
    {"A":"Línea","B":"Nombre","C":"Mecánico","D":"Eléctrico","E":"Calidad","F":"Limpieza CIP","G":"Planificado","H":"Abastec. MP"},
    bg=C_HEADER_DARK)

for i, cod in enumerate(LINEAS_COD, start=16):
    r = i
    ws_par.cell(r, 1, cod).font = body_font(bold=True)
    ws_par.cell(r, 2, LINEAS_NOMBRE[cod])
    for j, tipo in enumerate(TIPOS_PARO_LISTA, start=3):
        f = (f'=IF(F3=0,'
             f'SUMPRODUCT((RAW_DATA!B3:B{NROW}=A{r})*(RAW_DATA!L3:L{NROW}="{tipo}")*RAW_DATA!J3:J{NROW}),'
             f'SUMPRODUCT((RAW_DATA!B3:B{NROW}=A{r})*(RAW_DATA!L3:L{NROW}="{tipo}")'
             f'*(MONTH(RAW_DATA!A3:A{NROW})=F3)*RAW_DATA!J3:J{NROW}))')
        ws_par.cell(r, j, f).number_format = '#,##0'
        style_data_row(ws_par, r, 1, 8, alt=(i % 2 == 0))

set_col_width(ws_par, {"A":8,"B":22,"C":17,"D":14,"E":12,"F":15,"G":15,"H":16})

# ═══════════════════════════════════════════════════════════════
# HOJA 6: DASHBOARD
# ═══════════════════════════════════════════════════════════════
ws_dash = wb.create_sheet("DASHBOARD")
ws_dash.sheet_view.showGridLines = False
ws_dash.sheet_properties.tabColor = "7030A0"

ws_dash.merge_cells("A1:N1")
c = ws_dash["A1"]
c.value = "DASHBOARD EJECUTIVO — Gerencia de Producción"
c.font = Font(name="Arial", bold=True, size=16, color=C_WHITE)
c.fill = fill("7030A0")
c.alignment = center()
ws_dash.row_dimensions[1].height = 34

ws_dash["A2"].value = '=TEXT(TODAY(),"DD/MM/YYYY")'
ws_dash["A2"].font = Font(name="Arial", italic=True, size=9, color="595959")
ws_dash.merge_cells("A2:N2")
ws_dash["A2"].alignment = center()

# KPIs principales — fila 4 y 5
kpi_items = [
    ("A","B","Prod. Total (kg)\nTrimestre",
     f'=SUMPRODUCT((YEAR(RAW_DATA!A3:A{NROW})=2026)*RAW_DATA!G3:G{NROW})',
     '#,##0'),
    ("D","E","Eficiencia\nPromedio Planta",
     f'=IFERROR(SUMPRODUCT((YEAR(RAW_DATA!A3:A{NROW})=2026)*RAW_DATA!G3:G{NROW})/SUMPRODUCT((YEAR(RAW_DATA!A3:A{NROW})=2026)*RAW_DATA!H3:H{NROW}),0)',
     '0.0%'),
    ("G","H","Total Paros\n(horas)",
     f'=ROUND(SUMPRODUCT((YEAR(RAW_DATA!A3:A{NROW})=2026)*RAW_DATA!J3:J{NROW})/60,1)',
     '#,##0.0'),
    ("J","K","Turno con Mayor\nProducción",
     f'=IF(SUMPRODUCT((RAW_DATA!D3:D{NROW}="Mañana")*RAW_DATA!G3:G{NROW})>SUMPRODUCT((RAW_DATA!D3:D{NROW}="Tarde")*RAW_DATA!G3:G{NROW}),"Mañana","Tarde")',
     None),
    ("M","N","Línea\nDestacada",
     f'=INDEX(A12:A15,MATCH(MAX(C12:C15),C12:C15,0))',
     None),
]
for lbl_c, _, txt, frm, fmt in kpi_items:
    col_idx = ws_dash.max_column
    ws_dash.merge_cells(f"{lbl_c}4:{_}4")
    c = ws_dash[f"{lbl_c}4"]
    c.value = txt
    c.font = hdr_font(sz=9, color=C_WHITE)
    c.fill = fill(C_HEADER_MED)
    c.alignment = center(wrap=True)
    ws_dash.row_dimensions[4].height = 28
    ws_dash.merge_cells(f"{lbl_c}5:{_}5")
    c2 = ws_dash[f"{lbl_c}5"]
    c2.value = frm
    c2.font = Font(name="Arial", bold=True, size=18, color=C_HEADER_DARK)
    c2.fill = fill(C_GRAY_LIGHT)
    c2.alignment = center()
    ws_dash.row_dimensions[5].height = 34
    if fmt:
        c2.number_format = fmt
    border = Border(
        bottom=Side(style="medium", color="7030A0"),
        left=Side(style="thin", color="BFBFBF"),
        right=Side(style="thin", color="BFBFBF"),
    )
    c2.border = border

# Tabla resumen mensual por línea en DASHBOARD
ws_dash.merge_cells("A7:N7")
ws_dash["A7"].value = "PRODUCCIÓN MENSUAL POR LÍNEA (kg)"
ws_dash["A7"].font = hdr_font(sz=11)
ws_dash["A7"].fill = fill(C_HEADER_MED)
ws_dash["A7"].alignment = center()

header_row(ws_dash, 8, {
    "A":"Línea","B":"Nombre",
    "C":"Ene Real","D":"Ene Meta","E":"Ene %",
    "F":"Feb Real","G":"Feb Meta","H":"Feb %",
    "I":"Mar Real","J":"Mar Meta","K":"Mar %",
    "L":"Total Real","M":"Total Meta","N":"Total %",
}, bg=C_HEADER_DARK)

for i, cod in enumerate(LINEAS_COD, start=9):
    r = i
    ws_dash.cell(r, 1, cod).font = body_font(bold=True)
    ws_dash.cell(r, 2, LINEAS_NOMBRE[cod])
    col_offset = 3
    total_prod_cols = []
    total_meta_cols = []
    for mes_num in [1,2,3]:
        prod_f = (f'=SUMPRODUCT((MONTH(RAW_DATA!A3:A{NROW})={mes_num})'
                  f'*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!G3:G{NROW})')
        meta_f = (f'=SUMPRODUCT((MONTH(RAW_DATA!A3:A{NROW})={mes_num})'
                  f'*(RAW_DATA!B3:B{NROW}=A{r})*RAW_DATA!H3:H{NROW})')
        lc_prod = get_column_letter(col_offset)
        lc_meta = get_column_letter(col_offset+1)
        ws_dash.cell(r, col_offset,   prod_f).number_format   = '#,##0'
        ws_dash.cell(r, col_offset+1, meta_f).number_format   = '#,##0'
        ws_dash.cell(r, col_offset+2, f'=IFERROR({lc_prod}{r}/{lc_meta}{r},0)').number_format = '0.0%'
        total_prod_cols.append(lc_prod)
        total_meta_cols.append(lc_meta)
        col_offset += 3
    ws_dash.cell(r, 12, f'=SUM({",".join(c+str(r) for c in total_prod_cols)})').number_format = '#,##0'
    ws_dash.cell(r, 13, f'=SUM({",".join(c+str(r) for c in total_meta_cols)})').number_format = '#,##0'
    ws_dash.cell(r, 14, f'=IFERROR(L{r}/M{r},0)').number_format = '0.0%'
    style_data_row(ws_dash, r, 1, 14, alt=(i % 2 == 0))

# Totales DASHBOARD
r_tot = 13
ws_dash.merge_cells(f"A{r_tot}:B{r_tot}")
ws_dash.cell(r_tot, 1, "TOTAL PLANTA").font = hdr_font()
ws_dash.cell(r_tot, 1).fill = fill("7030A0")
ws_dash.cell(r_tot, 1).alignment = center()
for col in range(3, 15):
    lc = get_column_letter(col)
    if (col - 3) % 3 == 2:
        lc_p = get_column_letter(col-2)
        lc_m = get_column_letter(col-1)
        f = f'=IFERROR(SUM({lc_p}9:{lc_p}12)/SUM({lc_m}9:{lc_m}12),0)'
        fmt = '0.0%'
    else:
        f = f'=SUM({lc}9:{lc}12)'
        fmt = '#,##0'
    c = ws_dash.cell(r_tot, col, f)
    c.number_format = fmt
    c.font = hdr_font()
    c.fill = fill("7030A0")
    c.alignment = center()

ws_dash.conditional_formatting.add(
    "E9:E12", ColorScaleRule(start_type="num", start_value=0.75, start_color="FFC7CE",
                              mid_type="num", mid_value=0.90, mid_color="FFEB9C",
                              end_type="num", end_value=1.05, end_color="C6EFCE"))
ws_dash.conditional_formatting.add(
    "H9:H12", ColorScaleRule(start_type="num", start_value=0.75, start_color="FFC7CE",
                              mid_type="num", mid_value=0.90, mid_color="FFEB9C",
                              end_type="num", end_value=1.05, end_color="C6EFCE"))
ws_dash.conditional_formatting.add(
    "K9:K12", ColorScaleRule(start_type="num", start_value=0.75, start_color="FFC7CE",
                              mid_type="num", mid_value=0.90, mid_color="FFEB9C",
                              end_type="num", end_value=1.05, end_color="C6EFCE"))

set_col_width(ws_dash, {
    "A":8,"B":22,"C":12,"D":11,"E":10,
    "F":12,"G":11,"H":10,"I":12,"J":11,"K":10,
    "L":13,"M":12,"N":10
})

# ═══════════════════════════════════════════════════════════════
# BOTÓN ACTUALIZAR (celda con instrucción VBA)
# ═══════════════════════════════════════════════════════════════
ws_dash.merge_cells("A15:D15")
ws_dash["A15"].value = "▶  ACTUALIZAR TODO  ◀   [Asignar macro: ActualizarTodo]"
ws_dash["A15"].font = Font(name="Arial", bold=True, size=11, color=C_WHITE)
ws_dash["A15"].fill = fill("375623")
ws_dash["A15"].alignment = center()
ws_dash["A15"].border = Border(
    top=Side(style="medium", color="C6EFCE"),
    bottom=Side(style="medium", color="C6EFCE"),
    left=Side(style="medium", color="C6EFCE"),
    right=Side(style="medium", color="C6EFCE"),
)
ws_dash.row_dimensions[15].height = 22

ws_dash["E15"].value = "← Ver hoja CONFIG para conectar Power Query al JSON"
ws_dash["E15"].font = Font(name="Arial", italic=True, size=9, color="595959")
ws_dash.merge_cells("E15:N15")
ws_dash["E15"].alignment = left()

# Orden de hojas
for idx, name in enumerate(["DASHBOARD","REPORTE_DIARIO","EFICIENCIA_LINEAS","PAROS","RAW_DATA","CONFIG"]):
    wb[name].sheet_state = "visible"

# Guardar
out_path = "/sessions/gallant-stoic-ptolemy/reporte_produccion.xlsx"
wb.save(out_path)
print(f"Excel guardado: {out_path}")
