# -*- coding: utf-8 -*-
"""
Genera / actualiza la matriz documental en Excel a partir de la base de
datos. La matriz siempre se reconstruye completa desde la base (fuente de
verdad = base de datos) para evitar inconsistencias entre archivo y BD.

Incluye:
- Encabezado institucional (título + subtítulo) combinado en la fila 1 y 2.
- Encabezados de columna en la fila 3, con relleno azul y texto blanco.
- Una Tabla nativa de Excel (openpyxl.worksheet.table.Table) sobre los
  encabezados y los datos, lo que activa automáticamente los filtros
  desplegables por columna y las filas con bandas alternadas, igual que
  en el ejemplo de referencia.
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from config import COLUMNAS_MATRIZ, EXCEL_PATH, TITULO_MATRIZ, SUBTITULO_MATRIZ
from db import listar_documentos

# =========================
# ESTILOS
# =========================
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TITLE_FONT = Font(color="FFFFFF", bold=True, size=12)
SUBTITLE_FONT = Font(color="FFFFFF", bold=True, size=11)
THIN = Side(style="thin", color="B7B7B7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FILA_ENCABEZADOS = 3  # fila donde van los nombres de columna (después de título y subtítulo)


def exportar_matriz(path=None):
    path = path or EXCEL_PATH
    documentos = listar_documentos()

    wb = Workbook()
    ws = wb.active
    ws.title = "Matriz Documental"

    n_columnas = len(COLUMNAS_MATRIZ)
    ultima_col_letra = get_column_letter(n_columnas)

    # ==========================================================
    # ENCABEZADO INSTITUCIONAL
    # ==========================================================
    ws.merge_cells(f"A1:{ultima_col_letra}1")
    ws["A1"] = TITULO_MATRIZ
    ws["A1"].fill = HEADER_FILL
    ws["A1"].font = TITLE_FONT
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 25

    ws.merge_cells(f"A2:{ultima_col_letra}2")
    ws["A2"] = SUBTITULO_MATRIZ
    ws["A2"].fill = HEADER_FILL
    ws["A2"].font = SUBTITLE_FONT
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # ==========================================================
    # ENCABEZADOS DE LA MATRIZ (fila 3)
    # ==========================================================
    for col_idx, nombre_columna in enumerate(COLUMNAS_MATRIZ, start=1):
        celda = ws.cell(row=FILA_ENCABEZADOS, column=col_idx, value=nombre_columna)
        celda.fill = HEADER_FILL
        celda.font = HEADER_FONT
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = BORDER
    ws.row_dimensions[FILA_ENCABEZADOS].height = 35

    # ==========================================================
    # DATOS
    # ==========================================================
    fila_actual = FILA_ENCABEZADOS
    for i, doc in enumerate(documentos, start=1):
        fila_actual = FILA_ENCABEZADOS + i
        fila = [
            i, doc["unidad"], doc["area"], doc["departamento"], doc["tipo_proyecto"],
            doc["proyecto"], doc["fase"], doc["disciplina"], doc["tipo_documento"],
            doc["anio"], doc["mes"], doc["secuencial"], doc["estado"], doc["cod"],
            doc["clasificacion"], doc["tipo_ai"], doc["solicitante"], doc["fecha"],
            doc.get("observacion", ""),
        ]
        for col_idx, valor in enumerate(fila, start=1):
            celda = ws.cell(row=fila_actual, column=col_idx, value=valor)
            celda.border = BORDER
            celda.alignment = Alignment(vertical="center", wrap_text=True)

    # ==========================================================
    # TABLA NATIVA DE EXCEL: filtros desplegables + bandas alternadas
    # ==========================================================
    # El rango de la tabla cubre desde los encabezados (fila 3) hasta la
    # última fila con datos. Si no hay documentos aún, la tabla solo cubre
    # la fila de encabezados.
    rango_tabla = f"A{FILA_ENCABEZADOS}:{ultima_col_letra}{fila_actual}"
    tabla = Table(displayName="MatrizDocumental", ref=rango_tabla)
    tabla.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tabla)

    # ==========================================================
    # ANCHO DE COLUMNAS
    # ==========================================================
    anchos_por_nombre = {
        "N.º": 5, "UNIDAD": 8, "ÁREA": 8, "DEPARTAMENTO": 12,
        "TIPO DE PROYECTO": 14, "PROYECTO": 10, "FASE": 8, "DISCIPLINA": 10,
        "TIPO DOCUMENTO": 14, "AÑO": 6, "MES": 6, "SECUENCIAL": 10, "ESTADO": 8,
        "COD": 40, "CLASIFICACIÓN": 12, "TIPO AI": 9, "SOLICITANTE": 20,
        "FECHA": 12, "OBSERVACIÓN": 40,
    }
    for idx, nombre_columna in enumerate(COLUMNAS_MATRIZ, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = anchos_por_nombre.get(nombre_columna, 12)

    # ==========================================================
    # CONFIGURACIÓN FINAL
    # ==========================================================
    ws.freeze_panes = f"A{FILA_ENCABEZADOS + 1}"
    ws.sheet_view.showGridLines = True

    wb.save(path)
    return path
