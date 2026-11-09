# -*- coding: utf-8 -*-
"""
Puente entre el Sistema de Gestión Documental (base de datos SQLite) y la
Matriz de Activos de Información (Excel).

Cada documento registrado en la base es un ACTIVO DE INFORMACIÓN. Al elegirlo
en la matriz de activos, estos campos se toman de la base de datos:

    Unidad de negocio                  <- nombre del catálogo 'unidad'
    Dirección / Departamento / Área    <- nombres de 'area' y 'departamento'
    COD (código del documento)         <- COD del documento (columna E)
    (el "Código de activo", columna D, lo asigna la matriz: MATDPEPRECDI001…)
    Descripción                        <- observación del documento

Versiones: un documento cambia de COD con cada versión (…-B1, …-A1, y al
aprobarse otra versión el anterior pasa de A1 a O1). Por eso el documento se
identifica por su "COD base" (el COD sin el ESTADO) y en la matriz se usa el
COD de su versión más reciente. sincronizar() detecta las filas cuyo código o
datos quedaron desactualizados.

Tolerancia al leer un COD escrito en una celda de Excel: se ignoran espacios,
saltos de línea y espacios no separables, y los guiones "raros" (–, —, −, ‑)
se tratan como el guion normal "-". Un COD con 12 partes lleva ESTADO; con 11
partes es un COD base (sin ESTADO). En ambos casos la 8.ª parte es el tipo de
documento.
"""
import os
import re
import unicodedata

import db

# Tipo AI de la base (catálogo 'tipo_ai') -> nombre del tipo de activo en
# catalogos.json, cuando el código no coincide directamente.
ALIAS_TIPO_AI = {"IT": "Activos intangibles"}

# Separador de las etiquetas del combo: "COD — observación"
SEPARADOR_ETIQUETA = " — "

# Guiones tipográficos que Excel/Word suelen colar al copiar y pegar.
_GUIONES_RAROS = "\u2010\u2011\u2012\u2013\u2014\u2015\u2212\ufe58\ufe63\uff0d"

# Nombres del catálogo 'estado' que permiten usar un documento como activo
# (se comparan sin tildes ni mayúsculas).
NOMBRES_ESTADO_SELECCIONABLE = {"aprobado", "aprobado para ejecucion"}

PARTES_COD = 12        # 11 partes del documento + ESTADO
PARTES_COD_BASE = 11   # sin ESTADO
INDICE_TIPO_DOCUMENTO = 7


def _sin_tildes(txt):
    t = unicodedata.normalize("NFD", txt or "")
    return "".join(c for c in t if unicodedata.category(c) != "Mn").strip().casefold()


def _letra_estado(estado):
    """'A2' -> 'A'."""
    m = re.match(r"[A-Za-z]+", (estado or "").strip())
    return m.group(0).upper() if m else ""


def normalizar_cod(texto):
    """Deja un COD en forma canónica: sin etiqueta del combo, sin espacios ni
    saltos de línea, con guiones normales y en mayúsculas."""
    t = (texto or "")
    t = t.split(SEPARADOR_ETIQUETA)[0]          # quita la observación de la etiqueta
    t = t.replace("\u00a0", " ")
    for g in _GUIONES_RAROS:
        t = t.replace(g, "-")
    t = "".join(t.split())                      # elimina TODO espacio en blanco
    return t.upper()


def partes_cod(texto):
    """Partes del COD ya normalizado (lista vacía si no hay texto)."""
    cod = normalizar_cod(texto)
    return cod.split("-") if cod else []


def cod_base(cod):
    """COD sin la última parte (ESTADO). 'MAT-…-001-A1' -> 'MAT-…-001'.
    Si el COD ya viene sin ESTADO (11 partes) se devuelve tal cual."""
    cod = normalizar_cod(cod)
    partes = cod.split("-") if cod else []
    if len(partes) == PARTES_COD_BASE:
        return cod
    return cod.rsplit("-", 1)[0] if "-" in cod else cod


class FuenteDocumentos:
    """Fotografía de la base de datos para llenar la matriz de activos.
    Se vuelve a crear (recargar) cada vez que se necesitan datos frescos."""

    def __init__(self):
        db.init_db()
        self._nom = {t: dict(db.listar_catalogo(t))
                     for t in ("unidad", "area", "departamento", "tipo_documento",
                               "proyecto", "tipo_ai", "estado")}
        # Letras del catálogo 'estado' cuyo nombre es Aprobado / Aprobado para ejecución
        self.letras_seleccionables = {
            c.strip().upper() for c, n in db.listar_catalogo("estado")
            if _sin_tildes(n) in NOMBRES_ESTADO_SELECCIONABLE
        } or {"A"}                                   # respaldo si el catálogo no los tiene

        todos = db.listar_documentos()               # ordenados por id (el último gana)
        ultimo, ultimo_ok = {}, {}
        for d in todos:
            base = normalizar_cod(cod_base(d["cod"]))
            d["cod_base"] = base
            ultimo[base] = d
            if self.es_seleccionable(d):
                ultimo_ok[base] = d

        # Combo: solo documentos con una versión aprobada (la más reciente de ellas)
        self.docs = sorted(ultimo_ok.values(), key=lambda d: d["id"], reverse=True)
        # Sincronización: versión aprobada si existe; si no, el último registro
        self.por_base = {b: ultimo_ok.get(b, d) for b, d in ultimo.items()}
        self.cods = {normalizar_cod(d["cod"]) for d in todos}

    def es_seleccionable(self, doc):
        """True si el documento está Aprobado o Aprobado para ejecución."""
        return _letra_estado(doc.get("estado")) in self.letras_seleccionables

    def buscar_seleccionable(self, texto):
        """Como buscar(), pero None si el documento no está aprobado."""
        doc = self.buscar(texto)
        return doc if doc and self.es_seleccionable(doc) else None

    # ---------------------------------------------------------- etiquetas --
    @staticmethod
    def etiqueta(doc):
        obs = " ".join((doc.get("observacion") or "").split())
        if len(obs) > 70:
            obs = obs[:67] + "…"
        return f"{doc['cod']}{SEPARADOR_ETIQUETA}{obs}" if obs else doc["cod"]

    def etiquetas(self):
        return [self.etiqueta(d) for d in self.docs]

    def buscar(self, texto):
        """Documento a partir de una etiqueta del combo, un COD completo o un COD base."""
        cod = normalizar_cod(texto)
        if not cod:
            return None
        return self.por_base.get(cod) or self.por_base.get(cod_base(cod))

    # -------------------------------------------------------------- datos --
    def _n(self, tipo, codigo):
        return self._nom.get(tipo, {}).get(codigo) or codigo or ""

    def datos_activo(self, doc):
        """Campos de la hoja 1 que salen de la base de datos."""
        area = self._n("area", doc["area"])
        depto = self._n("departamento", doc["departamento"])
        # OJO: el COD del documento va en "cod_doc" (columna E). "codigo" (columna D)
        # es el código del ACTIVO (MATDPEPRECDI001…) y lo asigna la matriz al guardar.
        return {
            "unidad": self._n("unidad", doc["unidad"]),
            "area": " / ".join(x for x in (area, depto) if x),
            "cod_doc": doc["cod"],
            "descripcion": (doc.get("observacion") or "").strip(),
        }

    def nombre_sugerido(self, doc):
        """Nombre del activo propuesto (el usuario puede cambiarlo)."""
        original = os.path.splitext(doc.get("nombre_original") or "")[0].strip()
        if original and cod_base(doc["cod"]) not in original.upper():
            return original.replace("_", " ")
        tipo = self._n("tipo_documento", doc["tipo_documento"])
        proy = self._n("proyecto", doc["proyecto"]) if doc["proyecto"] != "000" else ""
        return " - ".join(x for x in (tipo, proy) if x)

    def tipo_ai(self, codigo):
        """(código, nombre) del Tipo AI del documento con este COD (cualquier
        versión), o ("", "") si no está en la base o no lo tiene."""
        doc = self.buscar(codigo)
        cod = ((doc or {}).get("tipo_ai") or "").strip().upper()
        return (cod, self._n("tipo_ai", cod)) if cod else ("", "")

    @staticmethod
    def _tipo_desde_cod(codigo):
        """8.ª parte del COD (tipo de documento), con o sin ESTADO.
        Devuelve "" si el texto no tiene 11 o 12 partes."""
        partes = partes_cod(codigo)
        if len(partes) in (PARTES_COD_BASE, PARTES_COD):
            return partes[INDICE_TIPO_DOCUMENTO]
        return ""

    def tipo_documento(self, codigo):
        """(código, nombre) del tipo de documento del activo.

        Orden de búsqueda:
          1. El documento en la base de datos (por COD completo o COD base).
          2. El COD guardado de ese documento (por si la columna quedó vacía).
          3. El propio texto recibido (8.ª parte del COD, con 11 o 12 partes).
        Devuelve ("", "") solo si ninguna de las tres sirve; en ese caso
        diagnosticar() explica el motivo."""
        doc = self.buscar(codigo)
        cod = ((doc or {}).get("tipo_documento") or "").strip().upper()
        if not cod and doc:
            cod = self._tipo_desde_cod(doc.get("cod"))
        if not cod:
            cod = self._tipo_desde_cod(codigo)
        return (cod, self._n("tipo_documento", cod)) if cod else ("", "")

    def diagnosticar(self, codigo):
        """Texto que explica por qué no se pudo determinar el tipo de documento
        de este COD (útil para mostrarlo en el aviso de error)."""
        original = codigo
        cod = normalizar_cod(codigo)
        if not cod:
            return "La celda del COD está vacía."
        partes = cod.split("-")
        if self.buscar(codigo) is None and len(partes) not in (PARTES_COD_BASE, PARTES_COD):
            return (f"El COD «{cod}» tiene {len(partes)} partes (debe tener {PARTES_COD} con ESTADO "
                    f"o {PARTES_COD_BASE} sin él) y no existe en la base de datos.")
        if self.buscar(codigo) is None:
            return (f"El COD «{cod}» no está registrado en la base de datos que usa el programa "
                    "(¿se eliminó el documento o el Excel viene de otra base?).")
        return f"No se encontró el tipo de documento en el COD «{original}»."

    @staticmethod
    def tipo_activo_sugerido(doc, catalogos):
        """Tipo de activo de catalogos.json equivalente al 'Tipo AI' del documento."""
        codigo = (doc.get("tipo_ai") or "").strip().upper()
        if not codigo:
            return ""
        for nombre, cod, _desc in catalogos.tipos:
            if cod.upper() == codigo:
                return nombre
        alias = ALIAS_TIPO_AI.get(codigo, "")
        return alias if alias in catalogos.nombres_tipos() else ""

    # --------------------------------------------------- estado del vínculo --
    def estado_codigo(self, cod):
        """'Sí' (vigente en la base), 'Actualizar' (hay una versión más nueva
        o cambiaron sus datos) o 'No' (ya no existe en la base)."""
        cod = normalizar_cod(cod)
        if not cod:
            return "—"
        doc = self.por_base.get(cod_base(cod))
        if doc is None:
            return "No" if cod not in self.cods else "Sí"
        return "Sí" if normalizar_cod(doc["cod"]) == cod else "Actualizar"

    def cambios_pendientes(self, filas):
        """Compara las filas de la hoja 1 con la base de datos.
        Devuelve (cambios, huerfanos):
          cambios   = [(fila, codigo_anterior, {campo: valor_nuevo})]
          huerfanos = [(fila, codigo)] con códigos que ya no están en la base."""
        cambios, huerfanos = [], []
        for fila, d in filas:
            cod = (d.get("cod_doc") or "").strip()      # COD del documento (columna E)
            if not cod:
                continue
            doc = self.por_base.get(cod_base(cod))
            if doc is None:
                if normalizar_cod(cod) not in self.cods:
                    huerfanos.append((fila, cod))
                continue
            nuevos = self.datos_activo(doc)
            dif = {k: v for k, v in nuevos.items() if (d.get(k) or "").strip() != v}
            if dif:
                cambios.append((fila, cod, dif))
        return cambios, huerfanos
