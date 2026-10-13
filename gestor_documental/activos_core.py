#!/usr/bin/env python3
"""
Lógica de la matriz de activos de información (sin interfaz gráfica).

- Carga catalogos.json
- Calcula valoración (C/I/D), total, clasificación e importancia
- Lee y escribe filas en la hoja "Activos de Información" del Excel
"""
import json
import re
import shutil
from datetime import datetime
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).resolve().parent
PRIMERA_FILA = 18
ULTIMA_COL_DATOS = 37          # AK
PREFIJO_CODIGO = "MATDPEPRECDI"   # código de activo: PREFIJO + secuencial de 3 dígitos (…001, …002)
HOJA_1 = "Activos de Información"
HOJA_2 = "Análisis Evaluación Tratamiento"

# --------------------------------------------------------------- columnas ----
# "codigo" (D) = código del activo (MATDPEPRECDI001…); "cod_doc" (E, columna COD) = COD del documento.
CAMPOS = {
    "unidad": "A", "area": "B", "proceso": "C", "codigo": "D", "cod_doc": "E", "nombre": "F",
    "descripcion": "G", "tipo": "H", "propietario": "I", "custodio": "J",
    "responsable": "K",
    "val_c": "X", "val_i": "Y", "val_d": "Z", "total": "AA",
    "aa": "AB", "ab": "AC", "ac": "AD", "ad": "AE",
    "usuarios": "AF", "permisos": "AG", "fisico": "AH", "electronico": "AI",
    "clasificacion": "AJ", "importancia": "AK",
}
for _i in range(1, 13):                     # q1..q12 -> L..W
    CAMPOS[f"q{_i}"] = get_column_letter(11 + _i)

# Distribución anterior (sin la columna COD), solo para convertir libros viejos.
CAMPOS_ANTIGUOS = {
    "unidad": "A", "area": "B", "proceso": "C", "codigo": "D", "nombre": "E",
    "descripcion": "F", "tipo": "G", "propietario": "H", "custodio": "I", "responsable": "J",
    "val_c": "W", "val_i": "X", "val_d": "Y", "total": "Z",
    "aa": "AA", "ab": "AB", "ac": "AC", "ad": "AD",
    "usuarios": "AE", "permisos": "AF", "fisico": "AG", "electronico": "AH",
    "clasificacion": "AI", "importancia": "AJ",
    "cod_doc": "AK",                         # columna oculta de la versión intermedia
}
for _i in range(1, 13):
    CAMPOS_ANTIGUOS[f"q{_i}"] = get_column_letter(10 + _i)

# Campos que se calculan solos (no se digitan)
CALCULADOS = ("val_c", "val_i", "val_d", "total", "clasificacion", "importancia")

PREGUNTAS = [
    "¿La divulgación afecta obligaciones legales?",
    "¿La divulgación afecta operación?",
    "¿Contiene información sensible?",
    "¿Contiene datos personales?",
    "¿La alteración afecta decisiones operativas?",
    "¿La alteración afecta generación/transmisión?",
    "¿La alteración afecta cumplimiento regulatorio?",
    "¿La alteración afecta procesos críticos?",
    "¿Tiempo máximo tolerable de interrupción?",
    "¿Existe dependencia operacional?",
    "¿Existe proceso alterno?",
    "¿La indisponibilidad afecta continuidad?",
]


# --------------------------------------------------------------- catálogos ---
class Catalogos:
    def __init__(self, ruta=None):
        ruta = Path(ruta) if ruta else AQUI / "catalogos.json"
        with open(ruta, encoding="utf-8") as f:
            d = json.load(f)
        self.tipos = d["tipos"]                      # [nombre, código, descripción]
        self.unidades = d["unidades"]                # [nombre, código]
        self.procesos = d["procesos"]
        self.areas = d["areas"]                      # [nombre, unidad, código]
        self.rto = [r[0] for r in d["rto"]]
        self._conf = {tuple(r[:4]): r[4] for r in d["comb_confidencialidad"]}
        self._integ = {tuple(r[:4]): r[4] for r in d["comb_integridad"]}
        self._disp = {tuple(r[:4]): r[5] for r in d["comb_disponibilidad"]}
        self._clas = {tuple(r[:3]): (r[3], r[4]) for r in d["comb_clasificacion"]}

    # ---- listas y códigos
    def nombres_unidades(self):
        return [u[0] for u in self.unidades]

    def nombres_tipos(self):
        return [t[0] for t in self.tipos]

    def codigo_unidad(self, nombre):
        for n, c in self.unidades:
            if n == nombre:
                return c
        return ""

    def areas_de(self, unidad):
        u = (unidad or "").casefold()
        return [a[0] for a in self.areas if a[1].casefold() == u]

    def codigo_area(self, unidad, area):
        u = (unidad or "").casefold()
        for n, uni, c in self.areas:
            if n == area and uni.casefold() == u:
                return c
        return ""

    def tipo_info(self, nombre):
        for n, c, desc in self.tipos:
            if n == nombre:
                return c, desc
        return "", ""

    # ---- cálculos
    def calcular(self, d):
        """Devuelve (resultados, avisos). Un resultado en None = no calculable."""
        r = {k: None for k in CALCULADOS}
        avisos = []
        q = [d.get(f"q{i}") or None for i in range(1, 13)]

        if all(q[0:4]):
            r["val_c"] = self._conf.get(tuple(q[0:4]))
            if r["val_c"] is None:
                avisos.append("Confidencialidad: esa combinación de respuestas no está en el catálogo.")
        if all(q[4:8]):
            r["val_i"] = self._integ.get(tuple(q[4:8]))
            if r["val_i"] is None:
                avisos.append("Integridad: esa combinación de respuestas no está en el catálogo.")
        if all(q[8:12]):
            r["val_d"] = self._disp.get(tuple(q[8:12]))
            if r["val_d"] is None:
                avisos.append("Disponibilidad: esa combinación de respuestas no está en el catálogo.")

        c, i, dd = r["val_c"], r["val_i"], r["val_d"]
        if None not in (c, i, dd):
            r["total"] = c + i + dd
            clas = self._clas.get((c, i, dd))
            if clas:
                r["clasificacion"], r["importancia"] = clas
        return r, avisos


# ------------------------------------------------------------------ Excel ----
class MatrizExcel:
    def __init__(self, ruta, catalogos):
        self.ruta = Path(ruta)
        self.cat = catalogos
        self.aviso = ""              # mensaje de la última conversión de formato (lo muestra la interfaz)

    def existe(self):
        return self.ruta.exists()

    def crear_si_falta(self, filas=141):
        """Crea el libro vacío usando generar_matriz_activos.py (misma carpeta)."""
        if self.ruta.exists():
            return
        from generar_matriz_activos import generar
        generar(str(self.ruta), filas, False)

    def _abrir(self):
        wb = load_workbook(self.ruta)
        ws = wb[HOJA_1]
        if self._formato_antiguo(ws):
            ws = self._convertir(wb, ws)
        return wb, ws

    @staticmethod
    def _formato_antiguo(ws):
        """Libro sin la columna COD: en E15 todavía está «NOMBRE ACTIVO»."""
        return str(ws["E15"].value or "").strip().upper().startswith("NOMBRE")

    def _convertir(self, wb, ws):
        """Inserta la columna COD (E) reconstruyendo la hoja 1 con el formato nuevo.
        Los datos se conservan; antes se guarda un respaldo del archivo."""
        from generar_matriz_activos import construir_hoja_activos, FILAS_POR_DEFECTO
        respaldo = self.ruta.with_name(f"{self.ruta.stem}_respaldo_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        shutil.copy2(self.ruta, respaldo)
        filas = []
        for r in range(PRIMERA_FILA, ws.max_row + 1):
            if self._fila_usada(ws, r):
                d = {k: ws[f"{col}{r}"].value for k, col in CAMPOS_ANTIGUOS.items()}
                cod = str(d["codigo"] or "").strip()
                if cod and not d["cod_doc"] and not self.codigo_valido(cod):
                    d["cod_doc"] = cod          # el código antiguo era el COD del documento
                filas.append((r, d))
        generales = [ws[f"C{r}"].value for r in (8, 9, 10, 11)]
        n_filas = max(FILAS_POR_DEFECTO, ws.max_row - PRIMERA_FILA + 1)
        wb.remove(ws)
        ws = construir_hoja_activos(wb, n_filas, False)
        for r, v in zip((8, 9, 10, 11), generales):
            if v not in (None, ""):
                ws[f"C{r}"].value = v
        for r, d in filas:
            for k, col in CAMPOS.items():
                v = d.get(k)
                ws[f"{col}{r}"].value = None if v in ("", None) else v
        wb.active = 0
        wb.save(self.ruta)
        self.aviso = ("La hoja 1 se actualizó: se agregó la columna COD (a la derecha de «Código de "
                      f"activo»).\nRespaldo del archivo original:\n{respaldo.name}")
        return ws

    # ---- datos generales (filas 8-11, columna C; se copian a la hoja 2)
    def leer_generales(self):
        wb, ws = self._abrir()
        vals = [ws[f"C{r}"].value for r in (8, 9, 10, 11)]
        wb.close()
        return {k: ("" if v is None else str(v))
                for k, v in zip(("fecha", "operador", "responsable", "revisado"), vals)}

    def guardar_generales(self, g):
        wb, ws = self._abrir()
        hojas = [ws] + ([wb[HOJA_2]] if HOJA_2 in wb.sheetnames else [])
        for h in hojas:
            for fila, k in zip((8, 9, 10, 11), ("fecha", "operador", "responsable", "revisado")):
                if g.get(k):
                    h[f"C{fila}"] = g[k]
        wb.save(self.ruta)

    # ---- filas
    @staticmethod
    def _fila_usada(ws, r):
        return any(ws.cell(row=r, column=c).value not in (None, "") for c in range(1, 11))

    def siguiente_fila(self, ws=None):
        cerrar = ws is None
        if cerrar:
            wb, ws = self._abrir()
        r = PRIMERA_FILA
        while self._fila_usada(ws, r):
            r += 1
        if cerrar:
            wb.close()
        return r

    def listar(self):
        """[(fila, {campo: valor_str})] de todas las filas con datos."""
        wb, ws = self._abrir()
        filas = []
        for r in range(PRIMERA_FILA, ws.max_row + 1):
            if self._fila_usada(ws, r):
                filas.append((r, self._leer_fila(ws, r)))
        wb.close()
        return filas

    @staticmethod
    def _leer_fila(ws, r):
        d = {}
        for k, col in CAMPOS.items():
            v = ws[f"{col}{r}"].value
            d[k] = "" if v is None else str(v)
        if d["codigo"] and not d["cod_doc"] and not MatrizExcel.codigo_valido(d["codigo"]):
            d["cod_doc"] = d["codigo"]        # fila antigua: el código era el COD del documento
        return d

    @staticmethod
    def codigo_valido(codigo):
        """True si el código tiene el formato nuevo MATDPEPRECDI + número."""
        return bool(re.fullmatch(re.escape(PREFIJO_CODIGO) + r"\d{3,}", (codigo or "").strip()))

    def leer(self, fila):
        wb, ws = self._abrir()
        d = self._leer_fila(ws, fila)
        wb.close()
        return d

    def escribir(self, datos, fila=None):
        """Escribe/actualiza un activo. Devuelve la fila usada."""
        codigo = str(datos.get("codigo") or "").strip()
        if not self.codigo_valido(codigo) or self.codigo_existe(codigo, fila):
            codigo = self.proximo_codigo()          # secuencial nuevo
        datos = dict(datos, codigo=codigo)
        wb, ws = self._abrir()
        if fila is None:
            fila = self.siguiente_fila(ws)
        # si la fila queda fuera del rango con formato, copiar el estilo de la fila modelo
        if not ws.cell(row=fila, column=1).border.left.style:
            for c in range(1, ULTIMA_COL_DATOS + 1):
                ws.cell(row=fila, column=c)._style = copy(ws.cell(row=PRIMERA_FILA, column=c)._style)

        calc, _ = self.cat.calcular(datos)
        todo = dict(datos)
        todo.update({k: v for k, v in calc.items()})
        for k, col in CAMPOS.items():
            v = todo.get(k)
            if v in ("", None):
                ws[f"{col}{fila}"].value = None
            elif k in ("val_c", "val_i", "val_d", "total"):
                ws[f"{col}{fila}"].value = int(v)
            else:
                ws[f"{col}{fila}"].value = v
        wb.save(self.ruta)
        return fila

    def borrar(self, fila):
        wb, ws = self._abrir()
        for c in range(1, ULTIMA_COL_DATOS + 1):
            ws.cell(row=fila, column=c).value = None
        wb.save(self.ruta)

    def actualizar_campos(self, cambios):
        """Cambia solo algunos campos de varias filas, abriendo y guardando el
        libro una sola vez. cambios = {fila: {campo: valor}} (campos no calculados)."""
        if not cambios:
            return
        wb, ws = self._abrir()
        for fila, campos in cambios.items():
            for k, v in campos.items():
                if k in CAMPOS and k not in CALCULADOS:
                    ws[f"{CAMPOS[k]}{fila}"].value = v if v not in ("", None) else None
        wb.save(self.ruta)

    def codigo_existe(self, codigo, excluir_fila=None):
        """True si el código ya está en otra fila (los códigos enlazan la hoja 1 con la hoja 2)."""
        if not codigo or not self.ruta.exists():
            return False
        wb, ws = self._abrir()
        try:
            for r in range(PRIMERA_FILA, ws.max_row + 1):
                if r != excluir_fila and str(ws[f"D{r}"].value or "").strip() == codigo:
                    return True
            return False
        finally:
            wb.close()

    # ---- código de activo: MATDPEPRECDI001, 002, 003…
    def proximo_codigo(self):
        """Siguiente código libre: el mayor número usado en la columna D + 1."""
        mayor = 0
        if self.ruta.exists():
            wb, ws = self._abrir()
            patron = re.compile(re.escape(PREFIJO_CODIGO) + r"(\d+)$")
            for r in range(PRIMERA_FILA, ws.max_row + 1):
                m = patron.match(str(ws[f"D{r}"].value or "").strip())
                if m:
                    mayor = max(mayor, int(m.group(1)))
            wb.close()
        return f"{PREFIJO_CODIGO}{mayor + 1:03d}"

    def migrar_codigos(self):
        """Filas con código antiguo (el COD del documento): les da un código nuevo y
        guarda el COD en la columna de vínculo. Devuelve [(codigo_viejo, codigo_nuevo, fila)]."""
        wb, ws = self._abrir()
        patron = re.compile(re.escape(PREFIJO_CODIGO) + r"(\d+)$")
        mayor = max([int(m.group(1)) for r in range(PRIMERA_FILA, ws.max_row + 1)
                     if (m := patron.match(str(ws[f"D{r}"].value or "").strip()))] or [0])
        hechos = []
        for r in range(PRIMERA_FILA, ws.max_row + 1):
            viejo = str(ws[f"D{r}"].value or "").strip()
            if viejo and self._fila_usada(ws, r) and not self.codigo_valido(viejo):
                mayor += 1
                nuevo = f"{PREFIJO_CODIGO}{mayor:03d}"
                if not ws[f"{CAMPOS['cod_doc']}{r}"].value:
                    ws[f"{CAMPOS['cod_doc']}{r}"].value = viejo
                ws[f"D{r}"].value = nuevo
                hechos.append((viejo, nuevo, r))
        if hechos:
            wb.save(self.ruta)
        wb.close()
        return hechos

    # ---- código antiguo: UNIDAD-ÁREA-TIPO-NNNN (ya no se usa)
    def siguiente_codigo(self, unidad, area, tipo):
        cu = self.cat.codigo_unidad(unidad)
        ca = self.cat.codigo_area(unidad, area)
        ct, _ = self.cat.tipo_info(tipo)
        if not (cu and ca and ct):
            return ""
        prefijo = f"{cu}-{ca}-{ct}-"
        mayor = 0
        if self.ruta.exists():
            wb, ws = self._abrir()
            patron = re.compile(re.escape(prefijo) + r"(\d+)$")
            for r in range(PRIMERA_FILA, ws.max_row + 1):
                m = patron.match(str(ws[f"D{r}"].value or ""))
                if m:
                    mayor = max(mayor, int(m.group(1)))
            wb.close()
        return f"{prefijo}{mayor + 1:04d}"
