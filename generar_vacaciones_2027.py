"""
Generador del libro Excel 'Vacaciones_2027.xlsx' para gestión de vacaciones 2027
con soporte para calendarios de festivos de España (ES) y Colombia (CO).
"""

from datetime import date, timedelta
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo


# ---------------------------------------------------------------------------
# Configuración de estilos globales
# ---------------------------------------------------------------------------
FONT_FAMILY = "Segoe UI"

COLOR_TITLE_BG = "0F172A"
COLOR_HEADER_BG = "1E293B"
COLOR_HEADER_ALT_BG = "334155"
COLOR_SUBHEADER_BG = "E2E8F0"
COLOR_BORDER_LIGHT = "E2E8F0"
COLOR_BORDER_MONTH = "475569"
COLOR_ZEBRA_WHITE = "FFFFFF"
COLOR_ZEBRA_ALT = "F8FAFC"
COLOR_TEXT_DARK = "0F172A"
COLOR_TEXT_MUTED = "475569"
COLOR_WHITE = "FFFFFF"

COLOR_VACATION = "2563EB"
COLOR_HOLIDAY_ES = "FECACA"
COLOR_HOLIDAY_CO = "FEF08A"
COLOR_EVENT = "A7F3D0"
COLOR_EVENT_TEXT = "065F46"
COLOR_WEEKEND = "CBD5E1"
COLOR_OVERLAP = "F59E0B"

THIN_SIDE = Side(style="thin", color=COLOR_BORDER_LIGHT)
MONTH_SIDE = Side(style="medium", color=COLOR_BORDER_MONTH)

BORDER_SUBTLE = Border(
    left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE
)

FILL_TITLE = PatternFill(fill_type="solid", fgColor=COLOR_TITLE_BG)
FILL_HEADER = PatternFill(fill_type="solid", fgColor=COLOR_HEADER_BG)
FILL_HEADER_ALT = PatternFill(fill_type="solid", fgColor=COLOR_HEADER_ALT_BG)
FILL_SUBHEADER = PatternFill(fill_type="solid", fgColor=COLOR_SUBHEADER_BG)
FILL_ZEBRA_WHITE = PatternFill(fill_type="solid", fgColor=COLOR_ZEBRA_WHITE)
FILL_ZEBRA_ALT = PatternFill(fill_type="solid", fgColor=COLOR_ZEBRA_ALT)

FILL_VACATION = PatternFill(
    fill_type="solid", start_color="FF" + COLOR_VACATION, end_color="FF" + COLOR_VACATION
)
FILL_HOLIDAY_ES = PatternFill(
    fill_type="solid",
    start_color="FF" + COLOR_HOLIDAY_ES,
    end_color="FF" + COLOR_HOLIDAY_ES,
)
FILL_HOLIDAY_CO = PatternFill(
    fill_type="solid",
    start_color="FF" + COLOR_HOLIDAY_CO,
    end_color="FF" + COLOR_HOLIDAY_CO,
)
FILL_EVENT = PatternFill(
    fill_type="solid", start_color="FF" + COLOR_EVENT, end_color="FF" + COLOR_EVENT
)
FILL_WEEKEND = PatternFill(
    fill_type="solid", start_color="FF" + COLOR_WEEKEND, end_color="FF" + COLOR_WEEKEND
)
FILL_OVERLAP = PatternFill(
    fill_type="solid", start_color="FF" + COLOR_OVERLAP, end_color="FF" + COLOR_OVERLAP
)

FONT_TITLE = Font(name=FONT_FAMILY, size=12, bold=True, color=COLOR_WHITE)
FONT_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color=COLOR_WHITE)
FONT_HEADER_SMALL = Font(name=FONT_FAMILY, size=8, bold=True, color=COLOR_WHITE)
FONT_SUBHEADER = Font(name=FONT_FAMILY, size=9, bold=True, color=COLOR_TEXT_DARK)
FONT_BODY = Font(name=FONT_FAMILY, size=10, bold=False, color=COLOR_TEXT_DARK)
FONT_BODY_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color=COLOR_TEXT_DARK)
FONT_MATRIX = Font(name=FONT_FAMILY, size=9, bold=True, color=COLOR_TEXT_DARK)
FONT_LEGEND = Font(name=FONT_FAMILY, size=9, bold=False, color=COLOR_TEXT_DARK)
FONT_VACATION_CF = Font(name=FONT_FAMILY, size=9, bold=True, color="FF" + COLOR_WHITE)
FONT_OVERLAP_CF = Font(name=FONT_FAMILY, size=9, bold=True, color="FF" + COLOR_WHITE)
FONT_EVENT_CF = Font(name=FONT_FAMILY, size=10, bold=True, color="FF" + COLOR_EVENT_TEXT)


# ---------------------------------------------------------------------------
# Datos 2027 (Festivos España, Festivos Colombia y Empleados de ejemplo)
# ---------------------------------------------------------------------------
FESTIVOS_ES_2027 = [
    (date(2027, 1, 1), "Año Nuevo"),
    (date(2027, 1, 6), "Epifanía del Señor (Reyes)"),
    (date(2027, 3, 26), "Viernes Santo"),
    (date(2027, 5, 1), "Fiesta del Trabajo"),
    (date(2027, 8, 15), "Asunción de la Virgen"),
    (date(2027, 10, 12), "Fiesta Nacional de España"),
    (date(2027, 11, 1), "Todos los Santos"),
    (date(2027, 12, 6), "Día de la Constitución Española"),
    (date(2027, 12, 8), "Inmaculada Concepción"),
    (date(2027, 12, 25), "Natividad del Señor (Navidad)"),
]

FESTIVOS_CO_2027 = [
    (date(2027, 1, 1), "Año Nuevo"),
    (date(2027, 1, 11), "Día de los Reyes Magos"),
    (date(2027, 3, 22), "Día de San José"),
    (date(2027, 3, 25), "Jueves Santo"),
    (date(2027, 3, 26), "Viernes Santo"),
    (date(2027, 5, 1), "Día del Trabajo"),
    (date(2027, 5, 10), "Ascensión del Señor"),
    (date(2027, 5, 31), "Corpus Christi"),
    (date(2027, 6, 7), "Sagrado Corazón de Jesús"),
    (date(2027, 7, 5), "San Pedro y San Pablo"),
    (date(2027, 7, 20), "Día de la Independencia"),
    (date(2027, 8, 7), "Batalla de Boyacá"),
    (date(2027, 8, 16), "Asunción de la Virgen"),
    (date(2027, 10, 18), "Día de la Raza"),
    (date(2027, 11, 1), "Todos los Santos"),
    (date(2027, 11, 15), "Independencia de Cartagena"),
    (date(2027, 12, 8), "Inmaculada Concepción"),
    (date(2027, 12, 25), "Navidad"),
]

EMPLEADOS_EJEMPLO = [
    ("Sergio Rodríguez", 22, "ES"),
    ("Laura Martínez", 22, "ES"),
    ("Carlos Gómez", 22, "CO"),
    ("Ana Torres", 22, "ES"),
    ("Mateo Herrera", 22, "CO"),
]

EVENTOS_EMPRESA_2027 = [
    (date(2027, 6, 18), "Comida de verano de empresa"),
    (date(2027, 12, 17), "Cena de Navidad de empresa"),
]

MESES_ES = [
    "ENERO",
    "FEBRERO",
    "MARZO",
    "ABRIL",
    "MAYO",
    "JUNIO",
    "JULIO",
    "AGOSTO",
    "SEPTIEMBRE",
    "OCTUBRE",
    "NOVIEMBRE",
    "DICIEMBRE",
]


def autofit_columns(ws, columns, min_width=12, padding=4):
    """Autoajusta el ancho de las columnas indicadas según su contenido."""
    for col_idx in columns:
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in ws[col_letter]:
            val = cell.value
            if val is None:
                continue
            if isinstance(val, date):
                text = "00-mmm-0000"
            elif isinstance(val, str) and val.startswith("="):
                continue
            else:
                text = str(val)
            max_len = max(max_len, len(text))
        ws.column_dimensions[col_letter].width = max(min_width, max_len + padding)


def build_registrar_vacaciones(wb: openpyxl.Workbook):
    """Crea la hoja Registrar_Vacaciones: lienzo blanco con tarjeta centrada."""
    ws = wb.active
    ws.title = "Registrar_Vacaciones"
    ws.views.sheetView[0].showGridLines = False

    # Lienzo blanco limpio alrededor de la tarjeta
    card_border_color = "CBD5E1"
    input_border_color = "94A3B8"
    card_side = Side(style="medium", color=card_border_color)
    input_side = Side(style="thin", color=input_border_color)
    dashed_side = Side(style="dashed", color="94A3B8")

    fill_white = PatternFill(fill_type="solid", start_color="FFFFFFFF", end_color="FFFFFFFF")
    fill_input = PatternFill(fill_type="solid", start_color="FFF8FAFC", end_color="FFF8FAFC")
    fill_btn_slot = PatternFill(fill_type="solid", start_color="FFEFF6FF", end_color="FFEFF6FF")
    fill_preview = PatternFill(fill_type="solid", start_color="FFF1F5F9", end_color="FFF1F5F9")

    # Anchos de columna para centrar la tarjeta (D:G)
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 8
    ws.column_dimensions["D"].width = 22
    ws.column_dimensions["E"].width = 10
    ws.column_dimensions["F"].width = 22
    ws.column_dimensions["G"].width = 10
    ws.column_dimensions["H"].width = 8

    # Rellenar fondo blanco de la tarjeta D3:G20
    for r in range(3, 21):
        for c in range(4, 8):
            ws.cell(row=r, column=c).fill = fill_white

    # Alturas de fila
    ws.row_dimensions[1].height = 18
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 24
    ws.row_dimensions[4].height = 16
    ws.row_dimensions[5].height = 22
    ws.row_dimensions[6].height = 12
    ws.row_dimensions[7].height = 18
    ws.row_dimensions[8].height = 28
    ws.row_dimensions[9].height = 12
    ws.row_dimensions[10].height = 18
    ws.row_dimensions[11].height = 28
    ws.row_dimensions[12].height = 24
    ws.row_dimensions[13].height = 12
    ws.row_dimensions[14].height = 18
    ws.row_dimensions[15].height = 26
    ws.row_dimensions[16].height = 26
    ws.row_dimensions[17].height = 14
    ws.row_dimensions[18].height = 22
    ws.row_dimensions[19].height = 22
    ws.row_dimensions[20].height = 24

    # Cabecera de la tarjeta (D3:G4)
    ws.merge_cells("D3:G4")
    c_title = ws["D3"]
    c_title.value = "REGISTRAR VACACIONES 2027"
    c_title.font = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFFFF")
    c_title.alignment = Alignment(horizontal="center", vertical="center")
    for r in (3, 4):
        for c in range(4, 8):
            ws.cell(row=r, column=c).fill = FILL_TITLE

    # Subtítulo (D5:G5)
    ws.merge_cells("D5:G5")
    c_sub = ws["D5"]
    c_sub.value = "Elige empleado, haz doble clic en las fechas para abrir el calendario y pulsa Guardar"
    c_sub.font = Font(name=FONT_FAMILY, size=9, italic=True, color="FF475569")
    c_sub.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(4, 8):
        ws.cell(row=5, column=c).fill = fill_input

    # Campo 1: Empleado (D7:G7 etiqueta, D8:G8 entrada)
    ws.merge_cells("D7:G7")
    lbl_emp = ws["D7"]
    lbl_emp.value = "Empleado"
    lbl_emp.font = Font(name=FONT_FAMILY, size=10, bold=True, color="FF1E293B")
    lbl_emp.alignment = Alignment(horizontal="left", vertical="bottom")

    ws.merge_cells("D8:G8")
    in_emp = ws["D8"]
    in_emp.font = Font(name=FONT_FAMILY, size=11, color="FF0F172A")
    in_emp.alignment = Alignment(horizontal="left", vertical="center")
    for c in range(4, 8):
        cell = ws.cell(row=8, column=c)
        cell.fill = fill_input
        cell.border = Border(
            left=input_side if c == 4 else None,
            right=input_side if c == 7 else None,
            top=input_side,
            bottom=input_side,
        )

    # Campo 2 y 3: Desde y Hasta (D10:E10, F10:G10; entradas D11:E11, F11:G11)
    ws.merge_cells("D10:E10")
    ws["D10"].value = "Desde (doble clic para calendario)"
    ws["D10"].font = Font(name=FONT_FAMILY, size=9, bold=True, color="FF1E293B")
    ws["D10"].alignment = Alignment(horizontal="left", vertical="bottom")

    ws.merge_cells("F10:G10")
    ws["F10"].value = "Hasta (doble clic para calendario)"
    ws["F10"].font = Font(name=FONT_FAMILY, size=9, bold=True, color="FF1E293B")
    ws["F10"].alignment = Alignment(horizontal="left", vertical="bottom")

    ws.merge_cells("D11:E11")
    ws["D11"].value = date(2027, 1, 1)
    ws["D11"].number_format = "dd-mmm-yyyy"
    ws["D11"].font = Font(name=FONT_FAMILY, size=11, color="FF0F172A")
    ws["D11"].alignment = Alignment(horizontal="center", vertical="center")
    for c in (4, 5):
        cell = ws.cell(row=11, column=c)
        cell.fill = fill_input
        cell.border = Border(
            left=input_side if c == 4 else None,
            right=input_side if c == 5 else None,
            top=input_side,
            bottom=input_side,
        )

    ws.merge_cells("F11:G11")
    ws["F11"].value = date(2027, 1, 1)
    ws["F11"].number_format = "dd-mmm-yyyy"
    ws["F11"].font = Font(name=FONT_FAMILY, size=11, color="FF0F172A")
    ws["F11"].alignment = Alignment(horizontal="center", vertical="center")
    for c in (6, 7):
        cell = ws.cell(row=11, column=c)
        cell.fill = fill_input
        cell.border = Border(
            left=input_side if c == 6 else None,
            right=input_side if c == 7 else None,
            top=input_side,
            bottom=input_side,
        )

    # Vista previa automática de días laborables (D12:G12)
    ws.merge_cells("D12:G12")
    ws["D12"].value = (
        '=IF(OR(D8="",D11="",F11=""),"Introduce empleado y fechas de 2027 para calcular los días",'
        'IF(F11<D11,"⚠ La fecha Hasta debe ser igual o posterior a Desde",'
        '"Días laborables a descontar: "&'
        'IF(VLOOKUP(D8,Config_Festivos!$F$2:$H$30,3,FALSE)="CO",'
        '_xlfn.NETWORKDAYS.INTL(D11,F11,1,Config_Festivos!$C$2:$C$25),'
        '_xlfn.NETWORKDAYS.INTL(D11,F11,1,Config_Festivos!$A$2:$A$25))&" días"))'
    )
    ws["D12"].font = Font(name=FONT_FAMILY, size=9, bold=True, color="FF1E40AF")
    ws["D12"].alignment = Alignment(horizontal="center", vertical="center")
    for c in range(4, 8):
        ws.cell(row=12, column=c).fill = fill_preview

    # Campo 4: Nota (D14:G14 etiqueta, D15:G16 entrada)
    ws.merge_cells("D14:G14")
    ws["D14"].value = "Nota (se mostrará al pasar el ratón por cada día en Calendario_2027)"
    ws["D14"].font = Font(name=FONT_FAMILY, size=10, bold=True, color="FF1E293B")
    ws["D14"].alignment = Alignment(horizontal="left", vertical="bottom")

    ws.merge_cells("D15:G16")
    ws["D15"].font = Font(name=FONT_FAMILY, size=10, color="FF0F172A")
    ws["D15"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    for r in (15, 16):
        for c in range(4, 8):
            cell = ws.cell(row=r, column=c)
            cell.fill = fill_input
            cell.border = Border(
                left=input_side if c == 4 else None,
                right=input_side if c == 7 else None,
                top=input_side if r == 15 else None,
                bottom=input_side if r == 16 else None,
            )

    # Zona reservada para el botón del Office Script (D18:G19)
    ws.merge_cells("D18:G19")
    ws["D18"].value = "Coloca aquí el botón del Office Script (Automatizar → Guardar Vacaciones)"
    ws["D18"].font = Font(name=FONT_FAMILY, size=9, italic=True, color="FF2563EB")
    ws["D18"].alignment = Alignment(horizontal="center", vertical="center")
    for r in (18, 19):
        for c in range(4, 8):
            cell = ws.cell(row=r, column=c)
            cell.fill = fill_btn_slot
            cell.border = Border(
                left=dashed_side if c == 4 else None,
                right=dashed_side if c == 7 else None,
                top=dashed_side if r == 18 else None,
                bottom=dashed_side if r == 19 else None,
            )

    # Mensaje de estado que rellena el Office Script (D20:G20)
    ws.merge_cells("D20:G20")
    ws["D20"].font = Font(name=FONT_FAMILY, size=9, bold=True, color="FF15803D")
    ws["D20"].alignment = Alignment(horizontal="center", vertical="center")

    # Marco exterior limpio de toda la tarjeta (D3:G20)
    for r in range(3, 21):
        for c in range(4, 8):
            cell = ws.cell(row=r, column=c)
            b = cell.border
            cell.border = Border(
                left=card_side if c == 4 else b.left,
                right=card_side if c == 7 else b.right,
                top=card_side if r == 3 else b.top,
                bottom=card_side if r == 20 else b.bottom,
            )

    # Validaciones de datos en la tarjeta
    dv_emp = DataValidation(
        type="list", formula1="=Config_Festivos!$F$2:$F$30", allow_blank=True
    )
    dv_emp.showErrorMessage = True
    dv_emp.errorTitle = "Empleado no válido"
    dv_emp.error = "Selecciona un empleado de la lista definida en Config_Festivos."
    ws.add_data_validation(dv_emp)
    dv_emp.add("D8")

    serial_2027_start = str((date(2027, 1, 1) - date(1899, 12, 30)).days)
    serial_2027_end = str((date(2027, 12, 31) - date(1899, 12, 30)).days)
    dv_fecha = DataValidation(
        type="date",
        operator="between",
        formula1=serial_2027_start,
        formula2=serial_2027_end,
        allow_blank=True,
    )
    dv_fecha.showErrorMessage = True
    dv_fecha.showInputMessage = True
    dv_fecha.promptTitle = "Abrir calendario"
    dv_fecha.prompt = "Haz doble clic en esta celda para abrir el calendario de 2027."
    dv_fecha.errorTitle = "Fecha fuera de rango"
    dv_fecha.error = "Introduce una fecha comprendida entre 01-ene-2027 y 31-dic-2027."
    ws.add_data_validation(dv_fecha)
    dv_fecha.add("D11")
    dv_fecha.add("F11")


def build_config_festivos(wb: openpyxl.Workbook):
    """Crea y da formato a la hoja Config_Festivos."""
    ws = wb.create_sheet(title="Config_Festivos")

    headers = {
        1: "Festivos_ES",
        2: "Descripción_ES",
        3: "Festivos_CO",
        4: "Descripción_CO",
        6: "Empleado",
        7: "Días_Asignados",
        8: "Calendario",
        10: "Eventos_Empresa",
        11: "Descripción_Evento",
    }

    ws.row_dimensions[1].height = 24
    for col_idx, title in headers.items():
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER_SUBTLE

    # Columnas separadoras E e I
    ws.column_dimensions["E"].width = 4
    ws.column_dimensions["I"].width = 4

    # Festivos ES (filas 2..25 con margen para locales)
    for idx, (fecha, desc) in enumerate(FESTIVOS_ES_2027, start=2):
        ws.cell(row=idx, column=1, value=fecha)
        ws.cell(row=idx, column=2, value=desc)

    # Festivos CO (filas 2..25 con margen)
    for idx, (fecha, desc) in enumerate(FESTIVOS_CO_2027, start=2):
        ws.cell(row=idx, column=3, value=fecha)
        ws.cell(row=idx, column=4, value=desc)

    # Formato de celdas para festivos hasta fila 25
    for row in range(2, 26):
        ws.row_dimensions[row].height = 20
        fill = FILL_ZEBRA_WHITE if row % 2 == 0 else FILL_ZEBRA_ALT
        for col_idx in (1, 2, 3, 4):
            cell = ws.cell(row=row, column=col_idx)
            cell.font = FONT_BODY
            cell.fill = fill
            cell.border = BORDER_SUBTLE
            if col_idx in (1, 3):
                cell.number_format = "dd-mmm-yyyy"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Empleados (filas 2..30 con margen para añadir más)
    for idx, (nombre, dias, cal) in enumerate(EMPLEADOS_EJEMPLO, start=2):
        ws.cell(row=idx, column=6, value=nombre)
        ws.cell(row=idx, column=7, value=dias)
        ws.cell(row=idx, column=8, value=cal)

    for row in range(2, 31):
        if ws.row_dimensions[row].height is None:
            ws.row_dimensions[row].height = 20
        fill = FILL_ZEBRA_WHITE if row % 2 == 0 else FILL_ZEBRA_ALT
        for col_idx in (6, 7, 8):
            cell = ws.cell(row=row, column=col_idx)
            cell.font = FONT_BODY
            cell.fill = fill
            cell.border = BORDER_SUBTLE
            if col_idx == 6:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")

    # Eventos de empresa (filas 2..25 con margen para cenas, comidas, actividades)
    for idx, (fecha, desc) in enumerate(EVENTOS_EMPRESA_2027, start=2):
        ws.cell(row=idx, column=10, value=fecha)
        ws.cell(row=idx, column=11, value=desc)

    for row in range(2, 26):
        fill = FILL_ZEBRA_WHITE if row % 2 == 0 else FILL_ZEBRA_ALT
        for col_idx in (10, 11):
            cell = ws.cell(row=row, column=col_idx)
            cell.font = FONT_BODY
            cell.fill = fill
            cell.border = BORDER_SUBTLE
            if col_idx == 10:
                cell.number_format = "dd-mmm-yyyy"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Validación para columna Calendario ("ES" o "CO")
    dv_cal = DataValidation(type="list", formula1='"ES,CO"', allow_blank=True)
    ws.add_data_validation(dv_cal)
    dv_cal.add("H2:H30")

    autofit_columns(ws, [1, 2, 3, 4, 6, 7, 8, 10, 11], min_width=14, padding=4)
    ws.freeze_panes = "A2"


def build_registro_datos(wb: openpyxl.Workbook):
    """Crea la hoja Registro_Datos con la tabla oficial TablaVacaciones."""
    ws = wb.create_sheet(title="Registro_Datos")

    headers = ["Empleado", "Fecha_Inicio", "Fecha_Fin", "Días_Laborables", "Notas"]
    ws.row_dimensions[1].height = 24
    for col_idx, title in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER_SUBTLE

    # Fila de ejemplo inicial (fila 2)
    ws.cell(row=2, column=1, value="Sergio Rodríguez")
    ws.cell(row=2, column=2, value=date(2027, 8, 2))
    ws.cell(row=2, column=3, value=date(2027, 8, 6))
    ws.cell(row=2, column=5, value="Ejemplo (puedes borrar)")

    # Fórmulas en D2:D500 y formato de fechas / estilos en A2:E500
    for row in range(2, 501):
        ws.row_dimensions[row].height = 20
        formula_dias = (
            f'=IF(OR(A{row}="",B{row}="",C{row}=""),"",'
            f'IF(VLOOKUP(A{row},Config_Festivos!$F$2:$H$30,3,FALSE)="CO",'
            f'_xlfn.NETWORKDAYS.INTL(B{row},C{row},1,Config_Festivos!$C$2:$C$25),'
            f'_xlfn.NETWORKDAYS.INTL(B{row},C{row},1,Config_Festivos!$A$2:$A$25)))'
        )
        ws.cell(row=row, column=4, value=formula_dias)

        for col_idx in range(1, 6):
            cell = ws.cell(row=row, column=col_idx)
            cell.font = FONT_BODY
            cell.border = BORDER_SUBTLE
            if col_idx in (2, 3):
                cell.number_format = "dd-mmm-yyyy"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 4:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Validación de datos: lista desplegable de empleados en A2:A500
    dv_emp = DataValidation(
        type="list",
        formula1="=Config_Festivos!$F$2:$F$30",
        allow_blank=True,
    )
    dv_emp.showErrorMessage = True
    dv_emp.errorTitle = "Empleado no válido"
    dv_emp.error = "Selecciona un empleado de la lista definida en Config_Festivos."
    ws.add_data_validation(dv_emp)
    dv_emp.add("A2:A500")

    # Validación de datos: fechas dentro de 2027 en B2:C500 (números de serie de Excel)
    serial_2027_start = str((date(2027, 1, 1) - date(1899, 12, 30)).days)
    serial_2027_end = str((date(2027, 12, 31) - date(1899, 12, 30)).days)
    dv_fecha = DataValidation(
        type="date",
        operator="between",
        formula1=serial_2027_start,
        formula2=serial_2027_end,
        allow_blank=True,
    )
    dv_fecha.showErrorMessage = True
    dv_fecha.errorTitle = "Fecha fuera de rango"
    dv_fecha.error = "Introduce una fecha comprendida entre 01-ene-2027 y 31-dic-2027."
    ws.add_data_validation(dv_fecha)
    dv_fecha.add("B2:C500")

    # Tabla oficial de Excel cubriendo A1:E500 para que cualquier fila nueva
    # introducida en Registro_Datos entre automáticamente en TablaVacaciones
    tabla = Table(displayName="TablaVacaciones", ref="A1:E500")
    tabla.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tabla)

    # Anchos de columna cómodos
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 22
    ws.column_dimensions["E"].width = 34
    ws.freeze_panes = "A2"


def build_calendario_2027(wb: openpyxl.Workbook):
    """Crea la hoja visual anual Calendario_2027."""
    ws = wb.create_sheet(title="Calendario_2027")
    ws.views.sheetView[0].showGridLines = False

    # Generar los 365 días de 2027
    start_date = date(2027, 1, 1)
    days_2027 = [start_date + timedelta(days=i) for i in range(365)]
    first_day_col = 4  # Columna D
    last_day_col = first_day_col + len(days_2027) - 1  # Columna ND (368)
    last_col_letter = get_column_letter(last_day_col)

    # -----------------------------------------------------------------------
    # Fila 1: Título y Leyenda
    # -----------------------------------------------------------------------
    ws.row_dimensions[1].height = 26
    ws.merge_cells("A1:C1")
    title_cell = ws["A1"]
    title_cell.value = "VACACIONES 2027"
    title_cell.font = FONT_TITLE
    title_cell.fill = FILL_TITLE
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(1, 4):
        ws.cell(row=1, column=c).fill = FILL_TITLE

    legend_items = [
        (5, 6, 9, FILL_VACATION, "Vacaciones"),
        (11, 12, 15, FILL_HOLIDAY_ES, "Festivo ES"),
        (17, 18, 21, FILL_HOLIDAY_CO, "Festivo CO"),
        (23, 24, 27, FILL_EVENT, "Evento"),
        (29, 30, 34, FILL_WEEKEND, "Fin de semana"),
        (36, 37, 42, FILL_OVERLAP, "Solapamiento >= 2"),
    ]
    swatch_border = Border(
        left=Side(style="thin", color="94A3B8"),
        right=Side(style="thin", color="94A3B8"),
        top=Side(style="thin", color="94A3B8"),
        bottom=Side(style="thin", color="94A3B8"),
    )
    for swatch_col, label_start, label_end, swatch_fill, label_text in legend_items:
        swatch = ws.cell(row=1, column=swatch_col)
        swatch.fill = swatch_fill
        swatch.border = swatch_border

        ws.merge_cells(
            start_row=1, start_column=label_start, end_row=1, end_column=label_end
        )
        lbl = ws.cell(row=1, column=label_start, value=label_text)
        lbl.font = FONT_LEGEND
        lbl.alignment = Alignment(horizontal="left", vertical="center")

    # -----------------------------------------------------------------------
    # Fila 2: Meses combinados
    # -----------------------------------------------------------------------
    ws.row_dimensions[2].height = 22
    for c in range(1, 4):
        cell = ws.cell(row=2, column=c)
        cell.fill = FILL_HEADER
        cell.border = BORDER_SUBTLE

    # Calcular rangos de columnas por mes y columnas donde empieza cada mes (feb..dic)
    month_ranges = {}
    month_start_cols = set()
    for idx, d in enumerate(days_2027):
        col = first_day_col + idx
        if d.month not in month_ranges:
            month_ranges[d.month] = [col, col]
            if d.month >= 2:
                month_start_cols.add(col)
        else:
            month_ranges[d.month][1] = col

    for month_num in range(1, 13):
        c_start, c_end = month_ranges[month_num]
        ws.merge_cells(start_row=2, start_column=c_start, end_row=2, end_column=c_end)
        month_fill = FILL_HEADER if month_num % 2 == 1 else FILL_HEADER_ALT
        m_cell = ws.cell(row=2, column=c_start, value=MESES_ES[month_num - 1])
        m_cell.font = FONT_HEADER
        m_cell.alignment = Alignment(horizontal="center", vertical="center")
        for c in range(c_start, c_end + 1):
            cell = ws.cell(row=2, column=c)
            cell.fill = month_fill
            cell.border = Border(
                left=MONTH_SIDE if c in month_start_cols else THIN_SIDE,
                right=THIN_SIDE,
                top=THIN_SIDE,
                bottom=THIN_SIDE,
            )

    # -----------------------------------------------------------------------
    # Fila 3: Cabecera de columnas y días de 2027
    # -----------------------------------------------------------------------
    ws.row_dimensions[3].height = 52
    for col_idx, title in ((1, "Empleado"), (2, "Gastados"), (3, "Restantes")):
        cell = ws.cell(row=3, column=col_idx, value=title)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER_SUBTLE

    # Mapas de festivos y eventos para notas flotantes (hover)
    es_holiday_map = dict(FESTIVOS_ES_2027)
    co_holiday_map = dict(FESTIVOS_CO_2027)
    event_map = dict(EVENTOS_EMPRESA_2027)

    for idx, d in enumerate(days_2027):
        col = first_day_col + idx
        col_letter = get_column_letter(col)
        ws.column_dimensions[col_letter].width = 4

        cell = ws.cell(row=3, column=col, value=d)
        cell.number_format = "ddd d"
        cell.font = FONT_HEADER_SMALL
        cell.fill = FILL_HEADER if d.month % 2 == 1 else FILL_HEADER_ALT
        cell.alignment = Alignment(
            horizontal="center", vertical="center", text_rotation=90
        )
        cell.border = Border(
            left=MONTH_SIDE if col in month_start_cols else THIN_SIDE,
            right=THIN_SIDE,
            top=THIN_SIDE,
            bottom=THIN_SIDE,
        )

        # Nota flotante en cabecera de día indicando qué festivo es (ES / CO)
        header_notes = []
        if d in es_holiday_map:
            header_notes.append(f"Festivo ES: {es_holiday_map[d]}")
        if d in co_holiday_map:
            header_notes.append(f"Festivo CO: {co_holiday_map[d]}")
        if header_notes:
            c_note = Comment("\n".join(header_notes), "Calendario 2027")
            c_note.width = 230
            c_note.height = 48 if len(header_notes) == 1 else 68
            cell.comment = c_note

    # -----------------------------------------------------------------------
    # Fila 4: AUSENCIAS POR DÍA
    # -----------------------------------------------------------------------
    ws.row_dimensions[4].height = 22
    ws.cell(row=4, column=1, value="AUSENCIAS POR DÍA")
    for c in range(1, 4):
        cell = ws.cell(row=4, column=c)
        cell.font = FONT_SUBHEADER
        cell.fill = FILL_SUBHEADER
        cell.border = BORDER_SUBTLE
        cell.alignment = Alignment(
            horizontal="left" if c == 1 else "center", vertical="center"
        )

    for col in range(first_day_col, last_day_col + 1):
        col_letter = get_column_letter(col)
        cell = ws.cell(
            row=4,
            column=col,
            value=f'=COUNTIF({col_letter}6:{col_letter}25,"V")',
        )
        cell.font = FONT_SUBHEADER
        cell.fill = FILL_SUBHEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(
            left=MONTH_SIDE if col in month_start_cols else THIN_SIDE,
            right=THIN_SIDE,
            top=THIN_SIDE,
            bottom=THIN_SIDE,
        )

    # -----------------------------------------------------------------------
    # Fila 5: EVENTOS EMPRESA (cenas, comidas, actividades)
    # -----------------------------------------------------------------------
    ws.row_dimensions[5].height = 22
    ws.cell(row=5, column=1, value="EVENTOS EMPRESA")
    fill_event_row = PatternFill(
        fill_type="solid", start_color="FFECFDF5", end_color="FFECFDF5"
    )
    for c in range(1, 4):
        cell = ws.cell(row=5, column=c)
        cell.font = Font(name=FONT_FAMILY, size=9, bold=True, color="FF" + COLOR_EVENT_TEXT)
        cell.fill = fill_event_row
        cell.border = BORDER_SUBTLE
        cell.alignment = Alignment(
            horizontal="left" if c == 1 else "center", vertical="center"
        )

    for idx, d in enumerate(days_2027):
        col = first_day_col + idx
        col_letter = get_column_letter(col)
        cell = ws.cell(
            row=5,
            column=col,
            value=f'=IF(COUNTIF(Config_Festivos!$J$2:$J$25,{col_letter}$3)>0,"★","")',
        )
        cell.font = FONT_EVENT_CF
        cell.fill = fill_event_row
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(
            left=MONTH_SIDE if col in month_start_cols else THIN_SIDE,
            right=THIN_SIDE,
            top=THIN_SIDE,
            bottom=THIN_SIDE,
        )
        if d in event_map:
            ev_note = Comment(f"Evento: {event_map[d]}", "Calendario 2027")
            ev_note.width = 220
            ev_note.height = 46
            cell.comment = ev_note

    # -----------------------------------------------------------------------
    # Filas 6 a 25: 20 empleados + matriz diaria
    # -----------------------------------------------------------------------
    for row in range(6, 26):
        ws.row_dimensions[row].height = 22
        cfg_row = row - 4  # Fila 6 -> Config_Festivos!F2
        row_fill = FILL_ZEBRA_WHITE if row % 2 == 0 else FILL_ZEBRA_ALT

        # País del empleado de ejemplo (para añadir nota flotante en sus festivos)
        emp_idx = row - 6
        emp_cal = EMPLEADOS_EJEMPLO[emp_idx][2] if emp_idx < len(EMPLEADOS_EJEMPLO) else None

        # Col A: Empleado
        c_emp = ws.cell(
            row=row,
            column=1,
            value=f'=IF(Config_Festivos!F{cfg_row}="","",Config_Festivos!F{cfg_row})',
        )
        c_emp.font = FONT_BODY
        c_emp.fill = row_fill
        c_emp.alignment = Alignment(horizontal="left", vertical="center")
        c_emp.border = BORDER_SUBTLE

        # Col B: Gastados
        c_gast = ws.cell(
            row=row,
            column=2,
            value=(
                f'=IF(A{row}="","",'
                f'SUMIF(TablaVacaciones[Empleado],$A{row},TablaVacaciones[Días_Laborables]))'
            ),
        )
        c_gast.font = FONT_BODY
        c_gast.fill = row_fill
        c_gast.alignment = Alignment(horizontal="center", vertical="center")
        c_gast.border = BORDER_SUBTLE

        # Col C: Restantes
        c_rest = ws.cell(
            row=row,
            column=3,
            value=(
                f'=IF(A{row}="","",'
                f'VLOOKUP($A{row},Config_Festivos!$F$2:$H$30,2,FALSE)-B{row})'
            ),
        )
        c_rest.font = FONT_BODY_BOLD
        c_rest.fill = row_fill
        c_rest.alignment = Alignment(horizontal="center", vertical="center")
        c_rest.border = BORDER_SUBTLE

        # Matriz D6:ND25
        for idx, d in enumerate(days_2027):
            col = first_day_col + idx
            col_letter = get_column_letter(col)
            formula_v = (
                f'=IF($A{row}="","",IF(AND('
                f'WEEKDAY({col_letter}$3,2)<=5,'
                f'IF(VLOOKUP($A{row},Config_Festivos!$F$2:$H$30,3,FALSE)="CO",'
                f'COUNTIF(Config_Festivos!$C$2:$C$25,{col_letter}$3)=0,'
                f'COUNTIF(Config_Festivos!$A$2:$A$25,{col_letter}$3)=0),'
                f'COUNTIFS(TablaVacaciones[Empleado],$A{row},'
                f'TablaVacaciones[Fecha_Inicio],"<="&{col_letter}$3,'
                f'TablaVacaciones[Fecha_Fin],">="&{col_letter}$3)>0),'
                f'"V",""))'
            )
            cell = ws.cell(row=row, column=col, value=formula_v)
            cell.font = FONT_MATRIX
            cell.fill = row_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(
                left=MONTH_SIDE if col in month_start_cols else THIN_SIDE,
                right=THIN_SIDE,
                top=THIN_SIDE,
                bottom=THIN_SIDE,
            )

            # Nota flotante con el nombre del festivo en las celdas de festivos del empleado
            if emp_cal == "ES" and d in es_holiday_map:
                h_note = Comment(f"Festivo ES: {es_holiday_map[d]}", "Calendario 2027")
                h_note.width = 210
                h_note.height = 44
                cell.comment = h_note
            elif emp_cal == "CO" and d in co_holiday_map:
                h_note = Comment(f"Festivo CO: {co_holiday_map[d]}", "Calendario 2027")
                h_note.width = 210
                h_note.height = 44
                cell.comment = h_note

    # Anchos de columnas A, B, C
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 11
    ws.column_dimensions["C"].width = 11

    # -----------------------------------------------------------------------
    # Formato condicional
    # -----------------------------------------------------------------------
    matrix_range = f"D6:{last_col_letter}25"
    summary_range = f"D4:{last_col_letter}4"
    events_range = f"D5:{last_col_letter}5"

    # 1. Vacaciones ("V") -> fondo #2563EB, texto blanco en negrita
    rule_vac = CellIsRule(
        operator="equal",
        formula=['"V"'],
        stopIfTrue=True,
        fill=FILL_VACATION,
        font=FONT_VACATION_CF,
    )
    ws.conditional_formatting.add(matrix_range, rule_vac)

    # 2. Festivos España -> fondo #FECACA
    rule_hol_es = FormulaRule(
        formula=[
            'IF($A6="",FALSE,'
            'AND(VLOOKUP($A6,Config_Festivos!$F$2:$H$30,3,FALSE)="ES",'
            'COUNTIF(Config_Festivos!$A$2:$A$25,D$3)>0))'
        ],
        stopIfTrue=True,
        fill=FILL_HOLIDAY_ES,
    )
    ws.conditional_formatting.add(matrix_range, rule_hol_es)

    # 3. Festivos Colombia -> fondo #FEF08A
    rule_hol_co = FormulaRule(
        formula=[
            'IF($A6="",FALSE,'
            'AND(VLOOKUP($A6,Config_Festivos!$F$2:$H$30,3,FALSE)="CO",'
            'COUNTIF(Config_Festivos!$C$2:$C$25,D$3)>0))'
        ],
        stopIfTrue=True,
        fill=FILL_HOLIDAY_CO,
    )
    ws.conditional_formatting.add(matrix_range, rule_hol_co)

    # 4. Fines de semana -> fondo #F1F5F9
    rule_wknd = FormulaRule(
        formula=["WEEKDAY(D$3,2)>5"],
        stopIfTrue=True,
        fill=FILL_WEEKEND,
    )
    ws.conditional_formatting.add(matrix_range, rule_wknd)

    # 5. Solapamiento >= 2 en D4:ND4 -> fondo #F59E0B, texto blanco negrita
    rule_overlap = CellIsRule(
        operator="greaterThanOrEqual",
        formula=["2"],
        stopIfTrue=True,
        fill=FILL_OVERLAP,
        font=FONT_OVERLAP_CF,
    )
    ws.conditional_formatting.add(summary_range, rule_overlap)

    # 6. Eventos de empresa en D5:ND5 ("★") -> fondo #A7F3D0, texto verde oscuro negrita
    rule_event = CellIsRule(
        operator="equal",
        formula=['"★"'],
        stopIfTrue=True,
        fill=FILL_EVENT,
        font=FONT_EVENT_CF,
    )
    ws.conditional_formatting.add(events_range, rule_event)

    # Inmovilizar paneles en D6 (mantiene fijos nombres, meses, ausencias y eventos)
    ws.freeze_panes = "D6"


def main():
    wb = openpyxl.Workbook()
    wb.calculation.fullCalcOnLoad = True
    build_registrar_vacaciones(wb)
    build_calendario_2027(wb)
    build_registro_datos(wb)
    build_config_festivos(wb)

    output_path = Path(__file__).resolve().parent / "Vacaciones_2027.xlsx"
    wb.save(output_path)
    print(f"Archivo generado correctamente: {output_path}")


if __name__ == "__main__":
    main()
