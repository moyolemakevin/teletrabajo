from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


OUTPUT = Path(r"C:\xampp\htdocs\teletrabajo\Tablero_Toyota_PowerBI.xlsx")

VENDEDORES = ["Vendedor 1", "Vendedor 2", "Vendedor 3", "Agencia"]
TIPOS = ["Real", "Objetivo"]
INDICADORES = [
    "Citas",
    "Pruebas de Manejo",
    "Créditos",
    "Tomas",
    "Cierre",
    "Reservas",
    "Ventas",
    "Cotizaciones",
    "Tráfico",
]
KPIS = ["SSI", "NPS", "IKIGAI", "Proceso de Ventas"]


def add_table(ws, ref: str, name: str) -> None:
    table = Table(displayName=name, ref=ref)
    style = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    table.tableStyleInfo = style
    ws.add_table(table)


wb = Workbook()
ws = wb.active
ws.title = "Tablero"
ws_base = wb.create_sheet("Base_PowerBI")


# Styles
red_fill = PatternFill("solid", fgColor="FF0000")
white_font = Font(color="FFFFFF", bold=True, size=12)
title_font = Font(bold=True, size=16)
normal_font = Font(size=12)
bold_font = Font(size=12, bold=True)
thin = Side(style="thin", color="000000")
medium = Side(style="medium", color="000000")
thin_border = Border(left=thin, right=thin, top=thin, bottom=thin)
medium_border = Border(left=medium, right=medium, top=medium, bottom=medium)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center")


# Base sheet
base_headers = ["OrdenFila", "Vendedor", "Tipo", "Indicador", "Valor"]
for col_idx, header in enumerate(base_headers, start=1):
    cell = ws_base.cell(row=1, column=col_idx, value=header)
    cell.fill = red_fill
    cell.font = white_font
    cell.alignment = center
    cell.border = thin_border

row_idx = 2
for orden, vendedor in enumerate(VENDEDORES, start=1):
    for tipo in TIPOS:
        for indicador in INDICADORES:
            ws_base.cell(row=row_idx, column=1, value=orden)
            ws_base.cell(row=row_idx, column=2, value=vendedor)
            ws_base.cell(row=row_idx, column=3, value=tipo)
            ws_base.cell(row=row_idx, column=4, value=indicador)
            ws_base.cell(row=row_idx, column=5, value="")
            row_idx += 1

base_end = row_idx - 1
add_table(ws_base, f"A1:E{base_end}", "tb_tablero_base")

kpi_start = base_end + 3
kpi_headers = ["Indicador", "Valor"]
for col_idx, header in enumerate(kpi_headers, start=1):
    cell = ws_base.cell(row=kpi_start, column=col_idx, value=header)
    cell.fill = red_fill
    cell.font = white_font
    cell.alignment = center
    cell.border = thin_border

for offset, indicador in enumerate(KPIS, start=1):
    ws_base.cell(row=kpi_start + offset, column=1, value=indicador)
    ws_base.cell(row=kpi_start + offset, column=2, value="")

add_table(ws_base, f"A{kpi_start}:B{kpi_start + len(KPIS)}", "tb_kpis_base")

for row in ws_base.iter_rows(min_row=2, max_row=kpi_start + len(KPIS), min_col=1, max_col=5):
    for cell in row:
        cell.border = thin_border

ws_base.column_dimensions["A"].width = 12
ws_base.column_dimensions["B"].width = 18
ws_base.column_dimensions["C"].width = 12
ws_base.column_dimensions["D"].width = 20
ws_base.column_dimensions["E"].width = 10
ws_base.freeze_panes = "A2"


# Visual sheet layout
widths = {
    "A": 4,
    "B": 18,
    "C": 12,
    "D": 10,
    "E": 16,
    "F": 12,
    "G": 12,
    "H": 12,
    "I": 12,
    "J": 12,
    "K": 12,
    "L": 14,
    "M": 12,
    "N": 4,
    "O": 10,
    "P": 10,
    "Q": 4,
    "R": 14,
    "S": 20,
}
for col, width in widths.items():
    ws.column_dimensions[col].width = width

for r in range(1, 20):
    ws.row_dimensions[r].height = 24
ws.row_dimensions[4].height = 46
ws.row_dimensions[5].height = 46

ws.merge_cells("D2:M2")
ws["D2"] = "TABLERO DE CONTROL Y SEGUIMIENTO"
ws["D2"].font = title_font
ws["D2"].alignment = center

ws.merge_cells("R2:S2")
ws["R2"] = "TOYOTA"
ws["R2"].font = Font(color="C00000", bold=True, size=14)
ws["R2"].alignment = center

# Hidden helper row for formulas
for col_idx, indicador in enumerate(INDICADORES, start=4):
    ws.cell(row=6, column=col_idx, value=indicador)
ws.row_dimensions[6].hidden = True

# Header blocks
display_headers = [
    "Citas",
    "Pruebas de\nManejo",
    "Créditos",
    "Tomas",
    "Cierre",
    "Reservas",
    "Ventas",
    "Cotizaciones",
    "Tráfico",
]
for col_idx, header in enumerate(display_headers, start=4):
    col = get_column_letter(col_idx)
    ws.merge_cells(f"{col}4:{col}5")
    cell = ws[f"{col}4"]
    cell.value = header
    cell.fill = red_fill
    cell.font = white_font
    cell.alignment = center
    cell.border = medium_border

start_row = 7
base_visual_rows = {}
for i, vendedor in enumerate(VENDEDORES):
    top = start_row + i * 2
    bottom = top + 1
    base_visual_rows[vendedor] = (top, bottom)

    ws.merge_cells(f"B{top}:B{bottom}")
    vendor_cell = ws[f"B{top}"]
    vendor_cell.value = vendedor
    vendor_cell.font = bold_font if vendedor == "Agencia" else normal_font
    vendor_cell.alignment = center
    vendor_cell.border = medium_border if vendedor == "Agencia" else thin_border

    ws[f"C{top}"] = "Real"
    ws[f"C{bottom}"] = "Objetivo"
    ws[f"C{top}"].alignment = left
    ws[f"C{bottom}"].alignment = left
    ws[f"C{top}"].border = medium_border if vendedor == "Agencia" else thin_border
    ws[f"C{bottom}"].border = medium_border if vendedor == "Agencia" else thin_border

    for col_idx in range(4, 13):
        col = get_column_letter(col_idx)
        ws[f"{col}{top}"] = (
            f'=IFERROR(SUMIFS(Base_PowerBI!$E:$E,Base_PowerBI!$B:$B,$B{top},'
            f'Base_PowerBI!$C:$C,$C{top},Base_PowerBI!$D:$D,{col}$6),"")'
        )
        ws[f"{col}{bottom}"] = (
            f'=IFERROR(SUMIFS(Base_PowerBI!$E:$E,Base_PowerBI!$B:$B,$B{top},'
            f'Base_PowerBI!$C:$C,$C{bottom},Base_PowerBI!$D:$D,{col}$6),"")'
        )
        ws[f"{col}{top}"].alignment = center
        ws[f"{col}{bottom}"].alignment = center
        ws[f"{col}{top}"].border = medium_border if vendedor == "Agencia" else thin_border
        ws[f"{col}{bottom}"].border = medium_border if vendedor == "Agencia" else thin_border

# Small KPI boxes
small_boxes = [
    ("O12", "SSI"),
    ("P12", "NPS"),
    ("R12", "IKIGAI"),
    ("S12", "Proceso de Ventas"),
]
for cell_ref, label in small_boxes:
    cell = ws[cell_ref]
    cell.value = label
    cell.fill = red_fill
    cell.font = white_font
    cell.alignment = center
    cell.border = medium_border
    value_cell = ws.cell(row=cell.row + 1, column=cell.column)
    value_cell.alignment = center
    value_cell.border = thin_border

lookup_map = {
    "O13": "SSI",
    "P13": "NPS",
    "R13": "IKIGAI",
    "S13": "Proceso de Ventas",
}
for ref, indicador in lookup_map.items():
    ws[ref] = (
        f'=IFERROR(SUMIF('
        f'Base_PowerBI!$A${kpi_start + 1}:$A${kpi_start + len(KPIS)},'
        f'"{indicador}",'
        f'Base_PowerBI!$B${kpi_start + 1}:$B${kpi_start + len(KPIS)}),"")'
    )

# Outer border area
for row in range(1, 18):
    for col_idx in range(1, 20):
        cell = ws.cell(row=row, column=col_idx)
        if cell.value is None and cell.border == Border():
            cell.border = Border()

ws.sheet_view.showGridLines = False

wb.save(OUTPUT)
print(OUTPUT)
