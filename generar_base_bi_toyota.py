from __future__ import annotations

from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


BASE_DIR = Path(r"C:\xampp\htdocs\teletrabajo")
FILE_CITAS = BASE_DIR / "Registro de Citas TOYOTA.xlsx"
FILE_TRAFICO = BASE_DIR / "Formato registro trafico showroom.xlsx"
OUTPUT_FILE = BASE_DIR / "Toyota_Base_BI_y_Tablero.xlsx"

AGENCIA = "Automotores Carlos Larrea"
MARCA = "Toyota"

METRICS = [
    "Citas",
    "Pruebas de Manejo",
    "Creditos",
    "Tomas",
    "Cierre",
    "Reservas",
    "Ventas",
    "Cotizaciones",
    "Trafico",
]

VENDORS = [
    {"id": "V001", "name": "Fernando Ortiz"},
    {"id": "V002", "name": "Geovanny Sanchez"},
    {"id": "V003", "name": "Vanesa Solis"},
    {"id": "V004", "name": "Marcelo Arroyo"},
]

ALIAS_MAP = {
    "FERNANDO": "Fernando Ortiz",
    "MARIO FERNANDO ORTIZ PARE": "Fernando Ortiz",
    "GEOVANNY": "Geovanny Sanchez",
    "GEOVANY SANCHEZ": "Geovanny Sanchez",
    "VANESA": "Vanesa Solis",
    "VANESA SOLIS": "Vanesa Solis",
    "MARCELO": "Marcelo Arroyo",
    "MARCELO ARROYO": "Marcelo Arroyo",
}

VENDOR_ID_BY_NAME = {vendor["name"]: vendor["id"] for vendor in VENDORS}


def normalize_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def canonical_vendor(raw_name: str) -> str:
    cleaned = normalize_text(raw_name).upper()
    return ALIAS_MAP.get(cleaned, normalize_text(raw_name).title())


def excel_date(value) -> str:
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    return normalize_text(value)


def period_from_value(value) -> str:
    if isinstance(value, datetime):
        return value.strftime("%Y-%m")
    return ""


def add_excel_table(ws, start_row: int, start_col: int, end_row: int, end_col: int, table_name: str) -> None:
    ref = f"{get_column_letter(start_col)}{start_row}:{get_column_letter(end_col)}{end_row}"
    table = Table(displayName=table_name, ref=ref)
    style = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    table.tableStyleInfo = style
    ws.add_table(table)


def set_sheet_widths(ws, widths: dict[str, int]) -> None:
    for column, width in widths.items():
        ws.column_dimensions[column].width = width


def add_header_row(ws, row_idx: int, headers: list[str]) -> None:
    fill = PatternFill("solid", fgColor="C00000")
    font = Font(color="FFFFFF", bold=True)
    border = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=header)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border


def read_citas_records() -> list[dict]:
    wb = load_workbook(FILE_CITAS, read_only=True, data_only=True)
    ws = wb["Hoja3"]
    records: list[dict] = []
    for row in ws.iter_rows(min_row=4, values_only=True):
        if not any(row):
            continue
        raw_vendor = normalize_text(row[1])
        if not raw_vendor:
            continue
        vendor = canonical_vendor(raw_vendor)
        records.append(
            {
                "FechaRegistro": excel_date(row[5]),
                "Periodo": period_from_value(row[5]),
                "Marca": MARCA,
                "Agencia": AGENCIA,
                "Fuente": "Excel",
                "ArchivoOrigen": FILE_CITAS.name,
                "HojaOrigen": "Hoja3",
                "VendedorID": VENDOR_ID_BY_NAME.get(vendor, ""),
                "Vendedor": vendor,
                "AliasOrigen": raw_vendor,
                "Indicador": "Citas",
                "Valor": 1,
                "Cliente": normalize_text(row[2]),
                "Observacion": normalize_text(row[11]),
            }
        )
    return records


def read_trafico_records() -> list[dict]:
    wb = load_workbook(FILE_TRAFICO, read_only=True, data_only=True)
    ws = wb["MARZO"]
    records: list[dict] = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not any(row):
            continue
        raw_vendor = normalize_text(row[5])
        if not raw_vendor:
            continue
        vendor = canonical_vendor(raw_vendor)
        full_name = " ".join(part for part in [normalize_text(row[2]), normalize_text(row[3])] if part)
        records.append(
            {
                "FechaRegistro": excel_date(row[0]),
                "Periodo": period_from_value(row[0]),
                "Marca": MARCA,
                "Agencia": AGENCIA,
                "Fuente": "Excel",
                "ArchivoOrigen": FILE_TRAFICO.name,
                "HojaOrigen": "MARZO",
                "VendedorID": VENDOR_ID_BY_NAME.get(vendor, ""),
                "Vendedor": vendor,
                "AliasOrigen": raw_vendor,
                "Indicador": "Trafico",
                "Valor": 1,
                "Cliente": full_name,
                "Observacion": normalize_text(row[12]),
            }
        )
    return records


def build_summary(records: list[dict]) -> list[dict]:
    grouped: dict[tuple[str, str], int] = defaultdict(int)
    for record in records:
        grouped[(record["Vendedor"], record["Indicador"])] += int(record["Valor"])

    summary: list[dict] = []
    for vendor in VENDORS:
        for metric in METRICS:
            summary.append(
                {
                    "Nivel": "Vendedor",
                    "Marca": MARCA,
                    "Agencia": AGENCIA,
                    "VendedorID": vendor["id"],
                    "Vendedor": vendor["name"],
                    "Indicador": metric,
                    "ValorReal": grouped.get((vendor["name"], metric), 0),
                }
            )

    for metric in METRICS:
        total = sum(item["ValorReal"] for item in summary if item["Indicador"] == metric)
        summary.append(
            {
                "Nivel": "Agencia",
                "Marca": MARCA,
                "Agencia": AGENCIA,
                "VendedorID": "",
                "Vendedor": "Agencia",
                "Indicador": metric,
                "ValorReal": total,
            }
        )
    return summary


def create_instruction_sheet(ws) -> None:
    ws["A1"] = "Toyota - Base estructurada para BI y tablero"
    ws["A1"].font = Font(bold=True, size=16)
    ws["A3"] = "Uso recomendado"
    ws["A3"].font = Font(bold=True, size=12)

    instructions = [
        "1. Carga o actualiza objetivos en la hoja 05_Objetivos_Carga.",
        "2. Si llegan nuevos archivos, agrega los registros en 03_Reales_Detalle o regenera este archivo.",
        "3. No edites los nombres de columnas; están preparados para importación en Power BI.",
        "4. La hoja 04_Reales_Resumen ya consolida Citas y Tráfico con homologación de vendedores.",
        "5. Cotizaciones se dejó creada en la estructura, pero sin datos porque no se recibió archivo fuente.",
        "6. La hoja 07_Tablero_Visual es solo de presentación; la carga para BI debe salir de las hojas base.",
        "7. En las hojas base se usaron nombres sin tildes por compatibilidad técnica con BI.",
    ]
    for idx, text in enumerate(instructions, start=5):
        ws[f"A{idx}"] = text

    set_sheet_widths(ws, {"A": 110})


def create_vendors_sheet(ws) -> None:
    headers = ["VendedorID", "Vendedor", "Marca", "Agencia", "Activo"]
    add_header_row(ws, 1, headers)
    for row_idx, vendor in enumerate(VENDORS, start=2):
        ws.cell(row=row_idx, column=1, value=vendor["id"])
        ws.cell(row=row_idx, column=2, value=vendor["name"])
        ws.cell(row=row_idx, column=3, value=MARCA)
        ws.cell(row=row_idx, column=4, value=AGENCIA)
        ws.cell(row=row_idx, column=5, value="Si")
    add_excel_table(ws, 1, 1, 1 + len(VENDORS), len(headers), "tb_vendedores")
    set_sheet_widths(ws, {"A": 14, "B": 24, "C": 14, "D": 30, "E": 10})


def create_alias_sheet(ws) -> None:
    headers = ["Fuente", "AliasOrigen", "VendedorID", "VendedorCanonico"]
    add_header_row(ws, 1, headers)
    aliases = [
        ("Registro de Citas TOYOTA.xlsx", "FERNANDO", "V001", "Fernando Ortiz"),
        ("Formato registro trafico showroom.xlsx", "MARIO FERNANDO ORTIZ PARE", "V001", "Fernando Ortiz"),
        ("Registro de Citas TOYOTA.xlsx", "GEOVANNY", "V002", "Geovanny Sanchez"),
        ("Formato registro trafico showroom.xlsx", "GEOVANY SANCHEZ", "V002", "Geovanny Sanchez"),
        ("Formato registro trafico showroom.xlsx", "VANESA SOLIS", "V003", "Vanesa Solis"),
        ("Formato registro trafico showroom.xlsx", "MARCELO ARROYO", "V004", "Marcelo Arroyo"),
    ]
    for row_idx, row in enumerate(aliases, start=2):
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    add_excel_table(ws, 1, 1, 1 + len(aliases), len(headers), "tb_alias_vendedores")
    set_sheet_widths(ws, {"A": 40, "B": 28, "C": 14, "D": 24})


def create_reales_detalle_sheet(ws, records: list[dict]) -> None:
    headers = [
        "FechaRegistro",
        "Periodo",
        "Marca",
        "Agencia",
        "Fuente",
        "ArchivoOrigen",
        "HojaOrigen",
        "VendedorID",
        "Vendedor",
        "AliasOrigen",
        "Indicador",
        "Valor",
        "Cliente",
        "Observacion",
    ]
    add_header_row(ws, 1, headers)
    for row_idx, record in enumerate(records, start=2):
        for col_idx, key in enumerate(headers, start=1):
            ws.cell(row=row_idx, column=col_idx, value=record[key])
    if records:
        add_excel_table(ws, 1, 1, 1 + len(records), len(headers), "tb_reales_detalle")
    set_sheet_widths(
        ws,
        {
            "A": 20,
            "B": 12,
            "C": 12,
            "D": 30,
            "E": 12,
            "F": 38,
            "G": 16,
            "H": 12,
            "I": 24,
            "J": 22,
            "K": 20,
            "L": 10,
            "M": 28,
            "N": 55,
        },
    )
    ws.freeze_panes = "A2"


def create_reales_resumen_sheet(ws, summary_rows: list[dict]) -> None:
    headers = ["Nivel", "Marca", "Agencia", "VendedorID", "Vendedor", "Indicador", "ValorReal"]
    add_header_row(ws, 1, headers)
    for row_idx, record in enumerate(summary_rows, start=2):
        for col_idx, key in enumerate(headers, start=1):
            ws.cell(row=row_idx, column=col_idx, value=record[key])
    add_excel_table(ws, 1, 1, 1 + len(summary_rows), len(headers), "tb_reales_resumen")
    set_sheet_widths(ws, {"A": 12, "B": 12, "C": 30, "D": 12, "E": 24, "F": 20, "G": 12})


def create_objectives_sheet(ws) -> None:
    headers = ["Periodo", "Marca", "Agencia", "VendedorID", "Vendedor", "Indicador", "Objetivo"]
    add_header_row(ws, 1, headers)
    row_idx = 2
    for vendor in VENDORS:
        for metric in METRICS:
            ws.cell(row=row_idx, column=1, value="")
            ws.cell(row=row_idx, column=2, value=MARCA)
            ws.cell(row=row_idx, column=3, value=AGENCIA)
            ws.cell(row=row_idx, column=4, value=vendor["id"])
            ws.cell(row=row_idx, column=5, value=vendor["name"])
            ws.cell(row=row_idx, column=6, value=metric)
            ws.cell(row=row_idx, column=7, value="")
            row_idx += 1
    add_excel_table(ws, 1, 1, row_idx - 1, len(headers), "tb_objetivos")
    set_sheet_widths(ws, {"A": 12, "B": 12, "C": 30, "D": 12, "E": 24, "F": 20, "G": 12})
    ws.freeze_panes = "A2"


def create_base_tablero_sheet(ws) -> None:
    headers = ["Vendedor", "Tipo"] + METRICS
    add_header_row(ws, 1, headers)

    rows = [
        ("Fernando Ortiz", "Real"),
        ("Fernando Ortiz", "Objetivo"),
        ("Geovanny Sanchez", "Real"),
        ("Geovanny Sanchez", "Objetivo"),
        ("Vanesa Solis", "Real"),
        ("Vanesa Solis", "Objetivo"),
        ("Marcelo Arroyo", "Real"),
        ("Marcelo Arroyo", "Objetivo"),
        ("Agencia", "Real"),
        ("Agencia", "Objetivo"),
    ]

    for row_idx, (vendor, row_type) in enumerate(rows, start=2):
        ws.cell(row=row_idx, column=1, value=vendor)
        ws.cell(row=row_idx, column=2, value=row_type)
        for metric_idx, metric in enumerate(METRICS, start=3):
            metric_header_cell = f"{get_column_letter(metric_idx)}$1"
            if row_type == "Real" and vendor != "Agencia":
                formula = (
                    f'=SUMIFS(\'04_Reales_Resumen\'!$G:$G,'
                    f'\'04_Reales_Resumen\'!$E:$E,$A{row_idx},'
                    f'\'04_Reales_Resumen\'!$F:$F,{metric_header_cell})'
                )
            elif row_type == "Objetivo" and vendor != "Agencia":
                formula = (
                    f'=SUMIFS(\'05_Objetivos_Carga\'!$G:$G,'
                    f'\'05_Objetivos_Carga\'!$E:$E,$A{row_idx},'
                    f'\'05_Objetivos_Carga\'!$F:$F,{metric_header_cell})'
                )
            elif row_type == "Real" and vendor == "Agencia":
                formula = f"=SUM({get_column_letter(metric_idx)}2,{get_column_letter(metric_idx)}4,{get_column_letter(metric_idx)}6,{get_column_letter(metric_idx)}8)"
            else:
                formula = f"=SUM({get_column_letter(metric_idx)}3,{get_column_letter(metric_idx)}5,{get_column_letter(metric_idx)}7,{get_column_letter(metric_idx)}9)"
            ws.cell(row=row_idx, column=metric_idx, value=formula)

    add_excel_table(ws, 1, 1, 1 + len(rows), len(headers), "tb_tablero_base")
    set_sheet_widths(
        ws,
        {
            "A": 24,
            "B": 12,
            "C": 12,
            "D": 18,
            "E": 12,
            "F": 12,
            "G": 12,
            "H": 12,
            "I": 12,
            "J": 16,
            "K": 12,
        },
    )


def create_visual_sheet(ws) -> None:
    red_fill = PatternFill("solid", fgColor="FF0000")
    white_font = Font(color="FFFFFF", bold=True, size=12)
    title_font = Font(bold=True, size=15)
    border_thin = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )
    border_medium = Border(
        left=Side(style="medium", color="000000"),
        right=Side(style="medium", color="000000"),
        top=Side(style="medium", color="000000"),
        bottom=Side(style="medium", color="000000"),
    )
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center")

    set_sheet_widths(
        ws,
        {
            "A": 22,
            "B": 14,
            "C": 12,
            "D": 18,
            "E": 12,
            "F": 12,
            "G": 12,
            "H": 12,
            "I": 12,
            "J": 16,
            "K": 12,
            "L": 4,
            "M": 10,
            "N": 10,
            "O": 4,
            "P": 14,
            "Q": 20,
        },
    )

    ws.merge_cells("C2:K2")
    ws["C2"] = "TABLERO DE CONTROL Y SEGUIMIENTO"
    ws["C2"].font = title_font
    ws["C2"].alignment = center

    ws.merge_cells("M2:N2")
    ws["M2"] = "TOYOTA"
    ws["M2"].font = Font(color="C00000", bold=True, size=14)
    ws["M2"].alignment = center

    visual_headers = [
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
    for idx, header in enumerate(visual_headers, start=3):
        col = get_column_letter(idx)
        ws.merge_cells(f"{col}4:{col}5")
        cell = ws[f"{col}4"]
        cell.value = header
        cell.fill = red_fill
        cell.font = white_font
        cell.alignment = center
        cell.border = border_medium

    base_rows = {
        "Fernando Ortiz": (2, 3),
        "Geovanny Sanchez": (4, 5),
        "Vanesa Solis": (6, 7),
        "Marcelo Arroyo": (8, 9),
        "Agencia": (10, 11),
    }

    row_pointer = 7
    for vendor, (real_row, obj_row) in base_rows.items():
        top = row_pointer
        bottom = row_pointer + 1
        ws.merge_cells(f"A{top}:A{bottom}")
        ws[f"A{top}"] = vendor
        ws[f"A{top}"].alignment = center
        ws[f"A{top}"].font = Font(bold=(vendor == "Agencia"))
        ws[f"A{top}"].border = border_medium if vendor == "Agencia" else border_thin

        ws[f"B{top}"] = "Real"
        ws[f"B{bottom}"] = "Objetivo"
        ws[f"B{top}"].alignment = left
        ws[f"B{bottom}"].alignment = left
        ws[f"B{top}"].border = border_medium if vendor == "Agencia" else border_thin
        ws[f"B{bottom}"].border = border_medium if vendor == "Agencia" else border_thin

        for col_idx in range(3, 12):
            col = get_column_letter(col_idx)
            ws[f"{col}{top}"] = f'=IF(\'06_Tablero_Base\'!{col}{real_row}=0,"",\'06_Tablero_Base\'!{col}{real_row})'
            ws[f"{col}{bottom}"] = f'=IF(\'06_Tablero_Base\'!{col}{obj_row}=0,"",\'06_Tablero_Base\'!{col}{obj_row})'
            ws[f"{col}{top}"].alignment = center
            ws[f"{col}{bottom}"].alignment = center
            ws[f"{col}{top}"].border = border_medium if vendor == "Agencia" else border_thin
            ws[f"{col}{bottom}"].border = border_medium if vendor == "Agencia" else border_thin
        row_pointer += 2

    for cell_ref, label in [("M12", "SSI"), ("N12", "NPS"), ("P12", "IKIGAI"), ("Q12", "Proceso de Ventas")]:
        ws[cell_ref] = label
        ws[cell_ref].fill = red_fill
        ws[cell_ref].font = white_font
        ws[cell_ref].alignment = center
        ws[cell_ref].border = border_medium
        ws.cell(row=ws[cell_ref].row + 1, column=ws[cell_ref].column).border = border_thin

    ws["A18"] = "Nota: Cotizaciones se dejó en la estructura, pero está pendiente cargar su fuente."
    ws["A18"].font = Font(italic=True, size=10)
    ws.sheet_view.showGridLines = False


def main() -> None:
    records = read_citas_records() + read_trafico_records()
    summary_rows = build_summary(records)

    wb = Workbook()
    ws_instructions = wb.active
    ws_instructions.title = "00_Instrucciones"
    ws_vendors = wb.create_sheet("01_Vendedores")
    ws_alias = wb.create_sheet("02_Homologacion")
    ws_reales = wb.create_sheet("03_Reales_Detalle")
    ws_summary = wb.create_sheet("04_Reales_Resumen")
    ws_objectives = wb.create_sheet("05_Objetivos_Carga")
    ws_base = wb.create_sheet("06_Tablero_Base")
    ws_visual = wb.create_sheet("07_Tablero_Visual")

    create_instruction_sheet(ws_instructions)
    create_vendors_sheet(ws_vendors)
    create_alias_sheet(ws_alias)
    create_reales_detalle_sheet(ws_reales, records)
    create_reales_resumen_sheet(ws_summary, summary_rows)
    create_objectives_sheet(ws_objectives)
    create_base_tablero_sheet(ws_base)
    create_visual_sheet(ws_visual)

    wb.save(OUTPUT_FILE)
    print(OUTPUT_FILE)


if __name__ == "__main__":
    main()
