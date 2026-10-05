#!/usr/bin/env python3
"""
Generador de la "Matriz de Levantamiento de Activos de Información y
Evaluación de Riesgos" (M23.P02.IG03-IO01-MAT-01-F01, versión 3.0).

Crea un libro de Excel con dos hojas:
  1. Activos de Información          -> matriz de levantamiento (celdas vacías, sin fórmulas ni validaciones)
  2. Análisis Evaluación Tratamiento -> análisis, evaluación y tratamiento del riesgo

Archivo opcional en la misma carpeta que este script:
  - logo.png         (si falta, el libro se genera sin logo)

Uso:
  python generar_matriz_activos.py
  python generar_matriz_activos.py -o MiMatriz.xlsx --filas 300
  python generar_matriz_activos.py --ejemplo        # agrega una fila de ejemplo

Requiere: pip install openpyxl pillow
"""
import argparse
import io
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
PRIMERA_FILA = 18          # primera fila de datos en la hoja 1
FILAS_POR_DEFECTO = 141    # filas 18..158, igual que la plantilla original

HOJA_1 = "Activos de Información"
HOJA_3 = "Análisis Evaluación Tratamiento"

# ----------------------------------------------------------------- estilos --
FINO, MEDIO = Side(style="thin"), Side(style="medium")
BORDE_FINO = Border(left=FINO, right=FINO, top=FINO, bottom=FINO)
BORDE_MEDIO = Border(left=MEDIO, right=MEDIO, top=MEDIO, bottom=MEDIO)
BLANCO, NEGRO = "FFFFFF", "000000"


def relleno(hex_color):
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def fuente(nombre="Calibri", tam=10, negrita=False, color=NEGRO):
    return Font(name=nombre, size=tam, bold=negrita, color=color)


def alinear(h="center", v="center", ajustar=True, rotacion=0):
    return Alignment(horizontal=h, vertical=v, wrap_text=ajustar, textRotation=rotacion)


def escribir(ws, rango, valor=None, fnt=None, rel=None, ali=None, bor=None, combinar=True):
    """Escribe `valor` en la esquina del rango, aplica estilo y combina las celdas."""
    celdas = ws[rango]                          # un rango siempre devuelve filas de celdas
    if not isinstance(celdas, tuple):           # una sola celda
        celdas = ((celdas,),)
    ancla = celdas[0][0]
    if valor is not None:
        ancla.value = valor
    for fila in celdas:
        for c in fila:
            if fnt:
                c.font = fnt
            if rel:
                c.fill = rel
            if ali:
                c.alignment = ali
            if bor:
                c.border = bor
    if combinar and ":" in rango and ancla.coordinate != celdas[-1][-1].coordinate:
        ws.merge_cells(rango)
    return ancla


def anchos(ws, mapa, defecto=None):
    for col, ancho in mapa.items():
        ws.column_dimensions[col].width = ancho


def alturas(ws, mapa):
    for fila, alto in mapa.items():
        ws.row_dimensions[fila].height = alto


def logo_para_hoja(ancho_px):
    """Devuelve el logo recortado (se quita la franja inferior, como en la plantilla)."""
    ruta = AQUI / "logo.png"
    if not ruta.exists():
        print("Aviso: no se encontró logo.png; el libro se genera sin logo.")
        return None
    from PIL import Image
    img = Image.open(ruta).convert("RGBA")
    w, h = img.size
    img = img.crop((0, 0, w, int(h * (1 - 0.1346))))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    xl = XLImage(buf)
    xl.width = ancho_px
    xl.height = round(ancho_px * img.size[1] / img.size[0])
    return xl


def encabezado_institucional(ws, ultima_col_titulo, col_pagina, texto_version, texto_pagina,
                             fuente_tam, relleno_titulo, ancho_logo, celda_logo, rango_logo=None):
    """Filas 1-6: códigos del formato, versión y página."""
    titulos = [
        "M23.P02.IG03-IO01-MAT-01-F01 Formato de Matriz de Levantamiento de activos "
        "de información y evaluación de riesgos",
        "M23 Gestionar Control Interno y Riesgos",
        "P02 Gestión de Seguridad de la Información",
        "IG03 Instructivo para Operación de la Gestión de la Seguridad de la Información",
        "IO01-MAT-01 Instrucción para Gestión de Activos de Seguridad y de riesgos",
    ]
    for i, t in enumerate(titulos, start=1):
        if i == 1:
            escribir(ws, f"A1:{ultima_col_titulo}1", t,
                     fuente("Arial Unicode MS", fuente_tam, True, BLANCO),
                     relleno(relleno_titulo), alinear(), BORDE_FINO)
        else:
            escribir(ws, f"A{i}:{ultima_col_titulo}{i}", t,
                     fuente("Arial Unicode MS", fuente_tam, True),
                     None, alinear(), BORDE_FINO)
    f6 = fuente("Arial Unicode MS", fuente_tam, True)
    escribir(ws, f"A6:{col_pagina[0]}6", texto_version, f6, None, alinear(), BORDE_FINO)
    escribir(ws, f"{col_pagina[1]}6:{ultima_col_titulo}6", texto_pagina, f6, None, alinear(), BORDE_FINO)
    if rango_logo:
        escribir(ws, rango_logo, None, None, relleno(BLANCO), alinear(), BORDE_FINO)
    logo = logo_para_hoja(ancho_logo)
    if logo is not None:
        ws.add_image(logo, celda_logo)


def bloque_datos_generales(ws, ultima_col, color_rotulo, combinar_fila7=True):
    """Filas 7-11: fecha, operador, responsable y revisor."""
    if combinar_fila7:
        ws.merge_cells(f"A7:{ultima_col}7")
    rotulos = [
        (8, "FECHA LEVANTAMIENTO INVENTARIO"),
        (9, "OPERADOR DE SEGURIDAD UNIDAD DE NEGOCIO"),
        (10, "RESPONSABLE LEVANTAMIENTO"),
        (11, "REVISADO POR"),
    ]
    for fila, texto in rotulos:
        escribir(ws, f"A{fila}:B{fila}", texto, fuente("Calibri", 10, True, BLANCO),
                 relleno(color_rotulo), alinear())
        escribir(ws, f"C{fila}:{ultima_col}{fila}", "dd/mm/aaaa" if fila == 8 else None,
                 fuente("Calibri", 14), None, alinear("left"), BORDE_FINO)


# ============================================================ HOJA 1 ========
def construir_hoja_activos(wb, n_filas, con_ejemplo):
    ws = wb.active
    ws.title = HOJA_1
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 60
    ultima = PRIMERA_FILA + n_filas - 1

    # --- anchos y altos ---
    ancho = {"A": 15.62, "B": 20.75, "C": 15.62, "D": 18.5, "E": 14.62, "F": 46.25,
             "G": 18.38, "H": 19.75, "I": 20.62, "J": 17.62, "W": 9.75, "X": 6.5,
             "Y": 8.38, "Z": 6.5, "AA": 9.5, "AB": 10.12, "AC": 10.12, "AD": 10.12,
             "AE": 14.12, "AF": 15.12, "AG": 18.25, "AH": 17.75, "AI": 20.5,
             "AJ": 20.5, "AK": 30.5}
    for i in range(11, 23):                       # K..V (preguntas Sí/No)
        ancho[get_column_letter(i)] = 8.25
    anchos(ws, ancho)
    alturas(ws, {1: 37.9, 2: 28.15, 3: 28.15, 4: 28.15, 5: 28.15, 6: 30.6, 7: 7.9,
                 8: 31.9, 9: 31.9, 10: 31.9, 11: 31.9, 12: 15.6, 13: 14.45,
                 14: 34.9, 15: 119.45, 16: 119.45, 17: 40.15})

    # --- encabezado institucional ---
    encabezado_institucional(ws, "AF", ("I", "J"), "Versión: 3.0", "PÁGINA 1/2", 14,
                             "001958", 340, "AH2", rango_logo="AG1:AJ6")
    bloque_datos_generales(ws, "AJ", "002C74")
    escribir(ws, "A12:AJ13", "ACTIVOS DE INFORMACIÓN", fuente("Calibri", 24, True),
             relleno(BLANCO), alinear(), None)

    # --- fila 14: grupos ---
    tnr14 = fuente("Times New Roman", 14, True, BLANCO)
    grupos = [("A14:G14", "IDENTIFICACIÓN", "366092"), ("H14:J14", "PROPIEDAD", "004091"),
              ("K14:Z14", "VALORACIÓN", "2859AD"), ("AA14:AD14", "CONTINUIDAD", "137FD9"),
              ("AE14:AF14", "ACCESO", "4D82BC"), ("AG14:AH14", "UBICACIÓN", "84B6F4")]
    for rango, texto, color in grupos:
        escribir(ws, rango, texto, tnr14, relleno(color), alinear(), BORDE_MEDIO)
    escribir(ws, "AI14:AI17", "Clasificación Final", fuente("Times New Roman", 16, True, BLANCO),
             relleno("2196F3"), alinear(), BORDE_MEDIO)
    escribir(ws, "AJ14:AJ17", "Importancia del  Activo ", fuente("Times New Roman", 16, True, BLANCO),
             relleno("137FD9"), alinear(), BORDE_MEDIO)

    # --- filas 15-17: columnas A..J (identificación y propiedad) ---
    tnr12 = fuente("Times New Roman", 12, True, BLANCO)
    cols_ident = [("A", "UNIDAD DE NEGOCIO"), ("B", "DIRECCIÓN\nDEPARTAMENTO\nÁREA"),
                  ("C", "PROCESO ASOCIADO"), ("D", "CÓDIGO DE ACTIVO"), ("E", "NOMBRE ACTIVO"),
                  ("F", "DESCRIPCIÓN"), ("G", "TIPO DE ACTIVO"),
                  ("H", "PROPIETARIO DE ACTIVO \n(dueño del activo)"),
                  ("I", "CUSTODIO \n(administra el activo)"),
                  ("J", "RESPONSABLE (utiliza o gestiona)")]
    for col, texto in cols_ident:
        color = "366092" if col <= "G" else "004091"
        escribir(ws, f"{col}15:{col}17", texto, tnr12, relleno(color), alinear(), BORDE_MEDIO)

    # --- K..V: preguntas (rotadas) ---
    preguntas = ["¿La divulgación afecta obligaciones legales?", "¿La divulgación afecta operación?",
                 "¿Contiene información sensible?", "¿Contiene datos personales?",
                 "¿La alteración afecta decisiones operativas?",
                 "¿La alteración afecta generación/transmisión?",
                 "¿La alteración afecta cumplimiento regulatorio?",
                 "¿La alteración afecta procesos críticos?",
                 "¿Tiempo máximo tolerable de interrupción?", "¿Existe dependencia operacional?",
                 "¿Existe proceso alterno?", "¿La indisponibilidad afecta continuidad?"]
    for i, texto in enumerate(preguntas):
        col = get_column_letter(11 + i)
        escribir(ws, f"{col}15:{col}16", texto, fuente("Times New Roman", 14),
                 relleno("8DB4E2"), alinear(rotacion=90), BORDE_MEDIO)
    for rango, texto in [("K17:N17", "CONFIDENCIALIDAD"), ("O17:R17", "INTEGRIDAD "),
                         ("S17:V17", "DISPONIBILIDAD"), ("W17:Z17", "VALORACIÓN")]:
        escribir(ws, rango, texto, fuente("Times New Roman", 14), relleno("8DB4E2"),
                 alinear(), BORDE_MEDIO)

    # --- W..Z: valoración (rotadas) ---
    for col, texto in [("W", "Confidencialidad "), ("X", "Integridad "), ("Y", "Disponibilidad"),
                       ("Z", "Total Propiedades del Activo")]:
        escribir(ws, f"{col}15:{col}16", texto, fuente("Times New Roman", 14, True),
                 relleno("FAC090"), alinear(rotacion=90), BORDE_MEDIO)

    # --- AA..AH: continuidad, acceso, ubicación ---
    cols_resto = [("AA", "Impacto por divulgación, alteración o uso no autorizado", "137FD9", BLANCO),
                  ("AB", "Dependencia Operacional", "137FD9", BLANCO),
                  ("AC", "Entorno", "137FD9", BLANCO), ("AD", "Activo Crítico", "137FD9", BLANCO),
                  ("AE", "Usuarios con acceso", "4D82BC", BLANCO),
                  ("AF", "Permisos de Acceso", "4D82BC", BLANCO),
                  ("AG", "Físico", "84B6F4", NEGRO), ("AH", "Electrónico", "84B6F4", NEGRO)]
    for col, texto, color, txt in cols_resto:
        escribir(ws, f"{col}15:{col}17", texto, fuente("Times New Roman", 12, True, txt),
                 relleno(color), alinear(), BORDE_MEDIO)

    # --- comentarios (notas) de los encabezados ---
    notas = {
        "AF15": "Nivel de permiso: lectura (L), escritura (E), modificación (M).\n\nEn caso de servicio\n"
                "Solicitar (S)\nAutorizar(A)\nAprobar (AP)\nModificar (M)\nNegar (N)\nSuspender (SU)\nHabilitar (H)\n",
        "AG15": "• Detallar la información del sitio físico en donde se encuentra el activo, esto puede ser "
                "el nombre de una oficina, el nombre de un archivo, caja fuerte, escritorio, A-Z, etc. \n",
        "AH15": "• Detallar el recurso en donde se encuentra el activo disponible, esto puede ser el nombre de "
                "un servidor de archivos, base de datos, sistema de gestión de documentos, medio, cinta, etc.\n\n"
                "Especificar dirección ip (fija)",
    }
    for celda, texto in notas.items():
        c = Comment(texto, "Matriz de activos")
        c.width, c.height = 320, 180
        ws[celda].comment = c

    # --- filas de datos ---
    for r in range(PRIMERA_FILA, ultima + 1):
        for c in range(1, 37):                                  # A..AJ
            celda = ws.cell(row=r, column=c)
            celda.font = fuente("Calibri", 10)
            celda.border = BORDE_FINO
            celda.fill = relleno(BLANCO)
        for c in range(23, 37):                                 # W..AJ centradas
            ws.cell(row=r, column=c).alignment = alinear(ajustar=True)
        for c in range(11, 23):                                 # K..V centradas
            ws.cell(row=r, column=c).alignment = alinear(ajustar=False)

        ws[f"AK{r}"].font = fuente("Calibri", 12)
        ws[f"AK{r}"].alignment = alinear(ajustar=False)

    if con_ejemplo:
        ejemplo = {"A": "CORPORATIVO", "B": "Departamento de Control Interno, Riesgos y Seguridad de la Información",
                   "C": "M23.P02 Gestión de la seguridad de la información", "E": "Matriz de activos (EJEMPLO)",
                   "F": "Fila de ejemplo: borrar antes de usar.", "G": "Datos e información",
                   "S": "4-24 horas", "W": 2, "X": 2, "Y": 3}
        for col, valor in ejemplo.items():
            ws[f"{col}{PRIMERA_FILA}"] = valor
        for col in "KLMNOPQRTUV":
            ws[f"{col}{PRIMERA_FILA}"] = "No"
    return ws


# ============================================================ HOJA 2 ========
def construir_hoja_riesgos(wb):
    ws = wb.create_sheet(HOJA_3)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 70
    ancho = {"A": 15, "B": 20.25, "C": 30.12, "D": 27, "E": 28.25, "F": 34.12, "G": 37.62,
             "H": 12.25, "I": 11.5, "J": 12.5, "K": 14.12, "L": 17.12, "M": 25.75,
             "N": 24.25, "O": 15.5, "P": 10.88, "Q": 8.25, "R": 12.38}
    anchos(ws, ancho)
    alturas(ws, {1: 15, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15, 7: 7.9, 8: 31.9, 9: 31.9,
                 10: 31.9, 11: 31.9, 12: 25.9, 13: 14.45, 14: 14.1, 15: 67.5, 16: 60,
                 18: 60, 20: 60, 22: 60})

    encabezado_institucional(ws, "N", ("F", "G"), "Versión: 2.0", "Página 2", 10,
                             "0054A4", 265, "O1", rango_logo="O1:R6")
    ws["A2"] = "M23 Gestionar control interno y riesgos"      # tal como figura en la plantilla original
    bloque_datos_generales(ws, "R", "0054A4", combinar_fila7=False)
    escribir(ws, "A12:R12", "GESTIÓN DE RIESGOS", fuente("Calibri", 24, True),
             relleno(BLANCO), alinear(), BORDE_MEDIO)

    azul_oscuro = relleno("538DD5")
    cb = fuente("Calibri", 10, True)
    escribir(ws, "A13:G13", "Análisis del Riesgo", cb, azul_oscuro, alinear(), BORDE_MEDIO)
    escribir(ws, "H13:J13", "Evaluación del Riesgo", cb, azul_oscuro, alinear(), BORDE_MEDIO)
    escribir(ws, "K13:O14", "Tratamiento del Riesgo de la Seguridad de la Información", cb,
             azul_oscuro, alinear(), BORDE_MEDIO)
    escribir(ws, "P13:R14", "Riesgo Residual", cb, azul_oscuro, alinear(), BORDE_MEDIO)
    escribir(ws, "A14:C14", "Información Activo Identificado", cb, azul_oscuro, alinear(), BORDE_MEDIO)
    escribir(ws, "D14:G14", "Identificación de Amenazas/Vulnerabilidades/Consecuencias/Controles Existentes",
             cb, azul_oscuro, alinear(), BORDE_MEDIO)
    escribir(ws, "H14:J14", "Riesgo Actual", cb, azul_oscuro, alinear(), BORDE_MEDIO)

    encabezados = [
        ("A", "No ACTIVO", "DCE6F1"), ("B", "Activo de Información", "DCE6F1"),
        ("C", "PROCESO", "DCE6F1"), ("D", "Amenaza", "95B3D7"), ("E", "Vulnerabilidad", "95B3D7"),
        ("F", "Consecuencias", "95B3D7"), ("G", "Controles Existentes", "95B3D7"),
        ("H", "Probabilidad", "C6D9F1"), ("I", "Impacto", "C6D9F1"), ("J", "Nivel de Riesgo ", "C6D9F1"),
        ("K", "Opciones de Tratamiento", "95B3D7"), ("L", "Tipo de control", "95B3D7"),
        ("M", "Acciones de Tratamiento\n(Controles a implementar)", "95B3D7"),
        ("N", "Responsable", "95B3D7"), ("O", "Áreas que participan", "95B3D7"),
        ("P", "Probabilidad", "C6D9F1"), ("Q", "Impacto", "C6D9F1"),
        ("R", "Nivel Riesgo Residual", "C6D9F1"),
    ]
    for col, texto, color in encabezados:
        escribir(ws, f"{col}15", texto, cb, relleno(color), alinear(), BORDE_MEDIO)

    # Una fila por activo (un código = una fila). La fila 16 es la fila modelo.
    for c in range(1, 19):
        celda = ws.cell(row=16, column=c)
        celda.font = fuente("Calibri", 10)
        celda.fill = relleno(BLANCO)
        celda.border = BORDE_FINO
        celda.alignment = alinear("left" if 4 <= c <= 7 or c in (13, 14, 15) else "center")

    # Firmas
    for fila, titulo, cargo in [(17, "ELABORADO POR", "Operador de Seguridad de Información"),
                                (19, "REVISADO POR", "Especialista de Seguridad de Información"),
                                (21, "APROBADO POR", "Oficial de Seguridad de la Información")]:
        escribir(ws, f"A{fila}:F{fila}", titulo, fuente("Arial", 10, True), relleno("95B3D7"),
                 alinear("center", None, False), BORDE_FINO)
        escribir(ws, f"A{fila + 1}", "Nombre:", fuente("Arial", 10, True), relleno(BLANCO),
                 alinear("left", "center", False), BORDE_FINO)
        escribir(ws, f"B{fila + 1}:D{fila + 1}", cargo, fuente("Arial", 10), relleno(BLANCO),
                 alinear("left", "center", False), BORDE_FINO)
        escribir(ws, f"E{fila + 1}:F{fila + 1}", None, fuente("Arial", 10, True), relleno(BLANCO),
                 alinear("left", "center", False), BORDE_FINO)
    return ws


# ============================================================== main ========
def generar(salida, n_filas=FILAS_POR_DEFECTO, con_ejemplo=False):
    wb = Workbook()
    construir_hoja_activos(wb, n_filas, con_ejemplo)
    construir_hoja_riesgos(wb)
    wb.active = 0
    wb.save(salida)
    return Path(salida).resolve()


if __name__ == "__main__":
    p = argparse.ArgumentParser(description="Genera la matriz de activos de información (.xlsx).")
    p.add_argument("-o", "--salida", default=str(AQUI / "Matriz_Activos_Informacion.xlsx"), help="archivo de salida")
    p.add_argument("--filas", type=int, default=FILAS_POR_DEFECTO,
                   help=f"filas de datos con formato y fórmulas (por defecto {FILAS_POR_DEFECTO})")
    p.add_argument("--ejemplo", action="store_true", help="agregar una fila de ejemplo")
    args = p.parse_args()
    print("Generado:", generar(args.salida, args.filas, args.ejemplo))
