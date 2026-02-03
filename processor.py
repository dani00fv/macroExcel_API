import os
import csv
from datetime import datetime

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def safe_str(v) -> str:
    if v is None:
        return ""
    return str(v).strip()


def is_numeric_like(cell_value, cell_str: str) -> bool:
    if isinstance(cell_value, (int, float)):
        return True

    s = (cell_str or "").strip()
    if s.startswith("."):
        return True

    try:
        float(s.replace(",", "."))
        return True
    except Exception:
        return False


def procesar_reporte(input_path: str, output_root: str) -> dict:
    fechaHora = datetime.now().strftime("%Y%m%d%H%M%S")
    base_name = f"consulta aulas docentes [{fechaHora}]"

    os.makedirs(output_root, exist_ok=True)
    out_dir = os.path.join(output_root, base_name)
    os.makedirs(out_dir, exist_ok=True)

    ruta_csv = os.path.join(out_dir, f"{base_name}.csv")
    ruta_xlsx = os.path.join(out_dir, f"{base_name}.xlsx")

    wb = load_workbook(input_path, data_only=False)
    ws = wb.worksheets[0]

    b2 = safe_str(ws["B2"].value)
    if "LISTADO GENERAL POR GRUPOS" not in b2.upper():
        raise ValueError(f"No es un reporte válido. Celda B2: '{b2}'")

    max_row = ws.max_row
    last_row = 1
    for r in range(max_row, 0, -1):
        v = ws.cell(row=r, column=2).value
        if safe_str(v) != "":
            last_row = r
            break

    if last_row <= 7:
        raise ValueError("El reporte no contiene datos (última fila <= 7).")

    datos = []
    turno_actual = ""
    cont = {"MANANA": 0, "MEDIO_DIA": 0, "TARDE": 0, "NOCHE": 0, "OTROS": 0, "TOTAL": 0}

    for fila in range(8, last_row + 1):
        valorB_raw = ws.cell(row=fila, column=2).value
        valorB = safe_str(valorB_raw)

        if valorB.replace(" ", "").upper() == "TURNO:":
            valorD = safe_str(ws.cell(row=fila, column=4).value)
            turno_actual = valorD.upper() if valorD else "DESCONOCIDO"
            continue

        if valorB == "" or valorB == "0":
            continue
        if "TOTALES" in valorB.upper():
            continue
        if valorB == "Nro":
            continue

        checkL = safe_str(ws.cell(row=fila, column=12).value)
        if "SUB TOTAL" in checkL.upper():
            continue

        if not is_numeric_like(valorB_raw, valorB):
            continue
        if turno_actual == "":
            continue

        materia = safe_str(ws.cell(row=fila, column=7).value)
        if materia == "" or materia == "0":
            continue

        nro = safe_str(valorB_raw)
        docente = safe_str(ws.cell(row=fila, column=11).value)
        aula = safe_str(ws.cell(row=fila, column=16).value)
        horario = safe_str(ws.cell(row=fila, column=18).value)

        datos.append([nro, turno_actual, materia, docente, aula, horario])

        t = turno_actual
        if t == "MAÑANA":
            cont["MANANA"] += 1
        elif t in ("MEDIO DÍA", "MEDIO DIA"):
            cont["MEDIO_DIA"] += 1
        elif t == "TARDE":
            cont["TARDE"] += 1
        elif t == "NOCHE":
            cont["NOCHE"] += 1
        else:
            cont["OTROS"] += 1

    cont["TOTAL"] = len(datos)
    if cont["TOTAL"] == 0:
        raise ValueError("No se encontraron registros válidos.")

    with open(ruta_csv, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f, quoting=csv.QUOTE_ALL)
        writer.writerow(["NRO", "TURNO", "MATERIA", "DOCENTE", "AULA", "HORARIO"])
        writer.writerows(datos)

    wb_out = Workbook()
    ws_out = wb_out.active
    nombre_hoja = os.path.splitext(os.path.basename(input_path))[0]
    try:
        ws_out.title = nombre_hoja[:31]
    except Exception:
        ws_out.title = "Datos_Extraidos"

    headers = ["NRO", "TURNO", "MATERIA", "DOCENTE", "AULA", "HORARIO"]
    ws_out.append(headers)

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_align = Alignment(horizontal="center")

    for col in range(1, 7):
        c = ws_out.cell(row=1, column=col)
        c.font = header_font
        c.fill = header_fill
        c.alignment = header_align

    for row in datos:
        ws_out.append(row)

    ws_out.auto_filter.ref = "A1:F1"
    ws_out.freeze_panes = "A2"

    for col in range(1, 7):
        max_len = 0
        for r in range(1, ws_out.max_row + 1):
            v = ws_out.cell(row=r, column=col).value
            if v is None:
                continue
            max_len = max(max_len, len(str(v)))
        ws_out.column_dimensions[get_column_letter(col)].width = min(max(10, max_len + 2), 60)

    wb_out.save(ruta_xlsx)

    return {
        "out_dir": out_dir,
        "xlsx_path": ruta_xlsx,
        "csv_path": ruta_csv,
        "counts": cont,
        "base_name": base_name,
    }
