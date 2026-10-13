#!/usr/bin/env python3
"""
Lógica de la hoja "Análisis Evaluación Tratamiento" (Gestión de riesgos).

Estructura: UNA FILA POR CÓDIGO DE ACTIVO, desde la fila 16.
Al agregar activos nuevos, el bloque de firmas se desplaza hacia abajo.

Los libros creados con la versión anterior (bloques de 3 filas por activo) se
convierten automáticamente la primera vez que se abren; antes se guarda un respaldo.
"""
import json
import shutil
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
HOJA_2 = "Análisis Evaluación Tratamiento"
FILA_INICIO = 16
ALTO_FILA = 60
ULTIMA_COL = 19                      # S
FILAS_FIRMAS = 6                     # 3 títulos + 3 filas "Nombre:"
CELDAS_GENERALES = ("C8", "C9", "C10", "C11")

# Hoja 2: A = código del activo, B = COD del documento, C = nombre, D = proceso, E.. = análisis
CAMPOS_RIESGO = {
    "amenaza": "E", "vulnerabilidad": "F", "consecuencias": "G", "controles": "H",
    "prob": "I", "impacto": "J", "nivel": "K",
    "tratamiento": "L", "tipo_control": "M", "acciones": "N", "responsable": "O", "areas": "P",
    "prob_res": "Q", "imp_res": "R", "nivel_res": "S",
}
# Distribución anterior (sin la columna COD): A = código, B = nombre, C = proceso, D.. = análisis
CAMPOS_RIESGO_ANTIGUOS = {
    "amenaza": "D", "vulnerabilidad": "E", "consecuencias": "F", "controles": "G",
    "prob": "H", "impacto": "I", "nivel": "J",
    "tratamiento": "K", "tipo_control": "L", "acciones": "M", "responsable": "N", "areas": "O",
    "prob_res": "P", "imp_res": "Q", "nivel_res": "R",
}
CALCULADOS_R = ("nivel", "nivel_res")

DEFECTO = {
    "probabilidad": [["Baja", 1], ["Media", 2], ["Alta", 3]],
    "impacto": [["Bajo", 1], ["Medio", 2], ["Alto", 3]],
    "niveles": [{"hasta": 2, "nombre": "Bajo"}, {"hasta": 4, "nombre": "Medio"},
                {"hasta": 9, "nombre": "Alto"}],
    "tratamiento": ["Mitigar", "Transferir", "Aceptar", "Evitar"],
    "tipo_control": ["Preventivo", "Detectivo", "Correctivo"],
}


class CatalogoRiesgos:
    def __init__(self, ruta=None):
        ruta = Path(ruta) if ruta else AQUI / "catalogos_riesgos.json"
        d = dict(DEFECTO)
        if ruta.exists():
            with open(ruta, encoding="utf-8") as f:
                d.update({k: v for k, v in json.load(f).items() if k in DEFECTO})
        self.probabilidad = d["probabilidad"]
        self.impacto = d["impacto"]
        self.niveles = d["niveles"]
        self.tratamiento = d["tratamiento"]
        self.tipo_control = d["tipo_control"]

    @staticmethod
    def _valor(escala, etiqueta):
        for e, v in escala:
            if e == etiqueta:
                return v
        return None

    def etiquetas(self, escala):
        return [e for e, _ in escala]

    def nivel(self, prob, imp):
        p = self._valor(self.probabilidad, prob)
        i = self._valor(self.impacto, imp)
        if p is None or i is None:
            return None
        prod = p * i
        for n in self.niveles:
            if prod <= n["hasta"]:
                return n["nombre"]
        return self.niveles[-1]["nombre"]


def riesgo_vacio(r):
    return not any(str(v or "").strip() for k, v in (r or {}).items() if k not in CALCULADOS_R)


def _texto(v):
    return "" if v is None else str(v).strip()


class RiesgosExcel:
    def __init__(self, ruta, catalogo):
        self.ruta = Path(ruta)
        self.cat = catalogo
        self.aviso = ""              # mensaje de la última conversión (lo muestra la interfaz)

    # ------------------------------------------------------------ apertura --
    def _abrir(self):
        wb = load_workbook(self.ruta)
        if HOJA_2 not in wb.sheetnames:          # libro sin la hoja 2: se crea
            from generar_matriz_activos import construir_hoja_riesgos
            construir_hoja_riesgos(wb)
        ws = wb[HOJA_2]
        if self._formato_antiguo(ws):
            ws = self._convertir(wb, ws)
        return wb, ws

    # ---------------------------------------------------------- estructura --
    @staticmethod
    def _fila_firmas(ws):
        for r in range(FILA_INICIO, ws.max_row + 1):
            if _texto(ws.cell(row=r, column=1).value).upper() == "ELABORADO POR":
                return r
        return FILA_INICIO + 1

    def _filas(self, ws):
        return range(FILA_INICIO, self._fila_firmas(ws))

    def _buscar(self, ws, codigo):
        for r in self._filas(ws):
            if _texto(ws.cell(row=r, column=1).value) == codigo:
                return r
        return None

    def _fila_libre(self, ws):
        for r in self._filas(ws):
            if all(ws.cell(row=r, column=c).value in (None, "") for c in range(1, ULTIMA_COL + 1)):
                return r
        return None

    def _agregar_fila(self, ws):
        """Desplaza las firmas una fila hacia abajo y da formato a la fila nueva."""
        firma = self._fila_firmas(ws)
        fin = firma + FILAS_FIRMAS - 1
        merges = [(m.min_col, m.min_row, m.max_col, m.max_row)
                  for m in list(ws.merged_cells.ranges) if m.min_row >= firma]
        for c1, r1, c2, r2 in merges:
            ws.unmerge_cells(start_column=c1, start_row=r1, end_column=c2, end_row=r2)
        alturas = {r: ws.row_dimensions[r].height for r in range(firma, fin + 1)}
        ws.move_range(f"A{firma}:{get_column_letter(ULTIMA_COL)}{fin}", rows=1)
        for r, h in sorted(alturas.items(), reverse=True):
            ws.row_dimensions[r + 1].height = h
        for c1, r1, c2, r2 in merges:
            ws.merge_cells(start_column=c1, start_row=r1 + 1, end_column=c2, end_row=r2 + 1)
        for c in range(1, ULTIMA_COL + 1):
            ws.cell(row=firma, column=c)._style = copy(ws.cell(row=FILA_INICIO, column=c)._style)
        ws.row_dimensions[firma].height = ALTO_FILA
        return firma

    def _escribir(self, ws, codigo, descripcion, proceso, riesgo, cod_doc=""):
        r = self._buscar(ws, codigo) or self._fila_libre(ws) or self._agregar_fila(ws)
        ws[f"A{r}"].value = codigo
        if cod_doc:
            ws[f"B{r}"].value = cod_doc
        ws[f"C{r}"].value = descripcion or None
        ws[f"D{r}"].value = proceso or None
        d = dict(riesgo or {})
        if riesgo_vacio(d):
            d = {}
        else:
            d["nivel"] = self.cat.nivel(d.get("prob"), d.get("impacto")) or ""
            d["nivel_res"] = self.cat.nivel(d.get("prob_res"), d.get("imp_res")) or ""
        for campo, col in CAMPOS_RIESGO.items():
            ws[f"{col}{r}"].value = _texto(d.get(campo)) or None
        ws.row_dimensions[r].height = ALTO_FILA
        return r

    # --------------------------------------------- conversión formato viejo --
    @staticmethod
    def _en_bloques(ws):
        """Bloques de 3 filas: la columna A tiene celdas combinadas en vertical."""
        return any(m.min_col == m.max_col == 1 and m.max_row > m.min_row and m.min_row >= FILA_INICIO
                   for m in ws.merged_cells.ranges)

    @classmethod
    def _formato_antiguo(cls, ws):
        """Bloques de 3 filas, o una fila por código pero sin la columna COD (B15)."""
        return cls._en_bloques(ws) or _texto(ws["B15"].value).upper().split("\n")[0] != "COD"

    def _convertir(self, wb, ws):
        # 1) respaldo del archivo tal como está en disco
        respaldo = self.ruta.with_name(f"{self.ruta.stem}_respaldo_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        shutil.copy2(self.ruta, respaldo)

        # 2) leer los datos con la estructura vieja (bloques de 3 filas, o una fila sin COD)
        firma = self._fila_firmas(ws)
        datos, perdidos = [], []
        por_fila = 3 if self._en_bloques(ws) else 1
        for base in range(FILA_INICIO, firma, por_fila):
            cod = _texto(ws.cell(row=base, column=1).value)
            filas = []
            for k in range(por_fila):
                fila = {c: _texto(ws[f"{col}{base + k}"].value) for c, col in CAMPOS_RIESGO_ANTIGUOS.items()}
                if not riesgo_vacio(fila):
                    filas.append(fila)
            if not cod and not filas:
                continue
            if cod and len(filas) > 1:
                perdidos.append(f"{cod} ({len(filas) - 1} riesgo(s) extra)")
            datos.append((cod, _texto(ws[f"B{base}"].value), _texto(ws[f"C{base}"].value),
                          filas[0] if filas else {}))
        generales = [ws[c].value for c in CELDAS_GENERALES]
        firmas = [[ws.cell(row=firma + k, column=c).value for c in range(1, ULTIMA_COL + 1)]
                  for k in range(FILAS_FIRMAS)]

        # 3) reconstruir la hoja con el formato nuevo (una fila por código)
        from generar_matriz_activos import construir_hoja_riesgos
        idx = wb.sheetnames.index(HOJA_2)
        wb.remove(ws)
        ws = construir_hoja_riesgos(wb)
        wb.move_sheet(ws, offset=idx - wb.sheetnames.index(HOJA_2))
        for celda, v in zip(CELDAS_GENERALES, generales):
            ws[celda].value = v
        vistos = set()
        for cod, desc, proc, riesgo in datos:
            if not cod:
                perdidos.append("una fila con riesgos pero sin código")
                continue
            if cod in vistos:
                perdidos.append(f"{cod} (código repetido)")
                continue
            vistos.add(cod)
            self._escribir(ws, cod, desc, proc, riesgo)
        nueva = self._fila_firmas(ws)                 # se conservan los nombres de las firmas
        for k, fila in enumerate(firmas):
            for c, v in enumerate(fila, start=1):
                celda = ws.cell(row=nueva + k, column=c)
                if v not in (None, "") and not isinstance(celda, MergedCell):
                    celda.value = v
        wb.save(self.ruta)

        self.aviso = (f"La hoja 2 se actualizó: una fila por código y con la columna COD.\n"
                      f"Respaldo del archivo original:\n{respaldo.name}")
        if perdidos:
            self.aviso += ("\n\nSolo se conservó el primer riesgo de cada código. "
                           "Revise el respaldo para recuperar:\n• " + "\n• ".join(perdidos))
        return ws

    # ------------------------------------------------------------- lectura --
    def codigos_con_riesgos(self):
        """{código: True si la fila tiene un riesgo registrado}"""
        wb, ws = self._abrir()
        out = {}
        for r in self._filas(ws):
            cod = _texto(ws.cell(row=r, column=1).value)
            if cod:
                out[cod] = any(ws.cell(row=r, column=c).value not in (None, "")
                               for c in range(5, ULTIMA_COL + 1))
        wb.close()
        return out

    def leer(self, codigo):
        """Devuelve el dict del riesgo del activo (vacío si no hay datos)."""
        wb, ws = self._abrir()
        r = self._buscar(ws, codigo)
        d = {k: (_texto(ws[f"{col}{r}"].value) if r else "") for k, col in CAMPOS_RIESGO.items()}
        wb.close()
        return d

    # ----------------------------------------------------------- escritura --
    def guardar(self, codigo, descripcion, proceso, riesgo, cod_doc=""):
        """Escribe el riesgo del activo `codigo` en su única fila. Devuelve la fila."""
        if not codigo:
            raise ValueError("El activo no tiene código.")
        wb, ws = self._abrir()
        r = self._escribir(ws, codigo, descripcion, proceso, riesgo, cod_doc)
        wb.save(self.ruta)
        return r

    def sincronizar_cod(self, mapa):
        """Pone en la columna COD (B) el documento de cada activo. mapa = {código: COD}.
        Devuelve True si cambió algo."""
        wb, ws = self._abrir()
        cambio = False
        for r in self._filas(ws):
            cod = _texto(ws.cell(row=r, column=1).value)
            nuevo = mapa.get(cod) if cod else None
            if nuevo and _texto(ws[f"B{r}"].value) != nuevo:
                ws[f"B{r}"].value = nuevo
                cambio = True
        if cambio:
            wb.save(self.ruta)
        else:
            wb.close()
        return cambio

    def actualizar_activo(self, codigo_viejo, codigo, descripcion, proceso, cod_doc=None):
        """Si el activo cambió de código/nombre/proceso en la hoja 1, lo refleja en la hoja 2."""
        if not codigo_viejo:
            return False
        wb, ws = self._abrir()
        r = self._buscar(ws, codigo_viejo)
        if r is None:
            wb.close()
            return False
        if codigo != codigo_viejo and self._buscar(ws, codigo) is not None:
            wb.close()
            raise ValueError(f"El código {codigo} ya tiene una fila en la hoja 2.")
        ws[f"A{r}"].value = codigo or None
        if cod_doc:
            ws[f"B{r}"].value = cod_doc
        ws[f"C{r}"].value = descripcion or None
        ws[f"D{r}"].value = proceso or None
        wb.save(self.ruta)
        return True

    def borrar(self, codigo):
        """Vacía la fila del activo (la fila queda libre para otro código)."""
        wb, ws = self._abrir()
        r = self._buscar(ws, codigo)
        if r is not None:
            for c in range(1, ULTIMA_COL + 1):
                ws.cell(row=r, column=c).value = None
            wb.save(self.ruta)
        else:
            wb.close()
