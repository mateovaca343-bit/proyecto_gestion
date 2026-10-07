# -*- coding: utf-8 -*-
"""
Puente entre el Sistema de Gestión Documental (base de datos SQLite) y la
Matriz de Activos de Información (Excel).

Cada documento registrado en la base es un ACTIVO DE INFORMACIÓN. Al elegirlo
en la matriz de activos, estos campos se toman de la base de datos:

    Unidad de negocio                  <- nombre del catálogo 'unidad'
    Dirección / Departamento / Área    <- nombres de 'area' y 'departamento'
    Código de activo                   <- COD del documento
    Descripción                        <- observación del documento

Versiones: un documento cambia de COD con cada versión (…-B1, …-A1, y al
aprobarse otra versión el anterior pasa de A1 a O1). Por eso el documento se
identifica por su "COD base" (el COD sin el ESTADO) y en la matriz se usa el
COD de su versión más reciente. sincronizar() detecta las filas cuyo código o
datos quedaron desactualizados.
"""
import os

import db

# Tipo AI de la base (catálogo 'tipo_ai') -> nombre del tipo de activo en
# catalogos.json, cuando el código no coincide directamente.
ALIAS_TIPO_AI = {"IT": "Activos intangibles"}


def cod_base(cod):
    """COD sin la última parte (ESTADO). 'MAT-…-001-A1' -> 'MAT-…-001'."""
    cod = (cod or "").strip().upper()
    return cod.rsplit("-", 1)[0] if "-" in cod else cod


class FuenteDocumentos:
    """Fotografía de la base de datos para llenar la matriz de activos.
    Se vuelve a crear (recargar) cada vez que se necesitan datos frescos."""
    def __init__(self):
        db.init_db()
        todos = db.listar_documentos()                       # todas las versiones, ordenadas por id
        self.cods = {d["cod"].upper() for d in todos}

        # Letras de estado permitidas: Aprobado (A) y Aprobado para ejecución (E)
        letras = {db._letra_aprobado(),
                  db._letra_estado_por_nombre("Aprobado para ejecución") or "E"}

        ultimo = {}                                          # cod_base -> versión aprobada más reciente
        for d in todos:
            if db._descomponer_estado(d["estado"])[0] in letras:
                d["cod_base"] = "-".join(d[k] for k in db._CAMPOS_IDENTIDAD)
                ultimo[d["cod_base"].upper()] = d

        self.docs = sorted(ultimo.values(), key=lambda d: d["id"], reverse=True)
        self.por_base = ultimo
        self._nom = {t: dict(db.listar_catalogo(t))
                     for t in ("unidad", "area", "departamento", "tipo_documento", "proyecto")}  
    # ---------------------------------------------------------- etiquetas --
    @staticmethod
    def etiqueta(doc):
        obs = " ".join((doc.get("observacion") or "").split())
        if len(obs) > 70:
            obs = obs[:67] + "…"
        return f"{doc['cod']} — {obs}" if obs else doc["cod"]

    def etiquetas(self):
        return [self.etiqueta(d) for d in self.docs]

    def buscar(self, texto):
        """Documento a partir de una etiqueta del combo, un COD completo o un COD base."""
        cod = (texto or "").split(" — ")[0].strip().upper()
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
        return {
            "unidad": self._n("unidad", doc["unidad"]),
            "area": " / ".join(x for x in (area, depto) if x),
            "codigo": doc["cod"],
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

    def tipo_documento_de(self, cod):
        """Código de tipo de documento (INF, ACT...) de un COD, de cualquier versión."""
        doc = self.por_base.get(cod_base(cod)) or db.obtener_documento_por_cod((cod or "").strip())
        return doc["tipo_documento"] if doc else ""
    # --------------------------------------------------- estado del vínculo --
    def estado_codigo(self, cod):
        """'Sí' (vigente en la base), 'Actualizar' (hay una versión más nueva
        o cambiaron sus datos) o 'No' (ya no existe en la base)."""
        cod = (cod or "").strip().upper()
        if not cod:
            return "—"
        doc = self.por_base.get(cod_base(cod))
        if doc is None:
            return "No" if cod not in self.cods else "Sí"
        return "Sí" if doc["cod"].upper() == cod else "Actualizar"

    def cambios_pendientes(self, filas):
        """Compara las filas de la hoja 1 con la base de datos.
        Devuelve (cambios, huerfanos):
          cambios   = [(fila, codigo_anterior, {campo: valor_nuevo})]
          huerfanos = [(fila, codigo)] con códigos que ya no están en la base."""
        cambios, huerfanos = [], []
        for fila, d in filas:
            cod = (d.get("codigo") or "").strip()
            if not cod:
                continue
            doc = self.por_base.get(cod_base(cod))
            if doc is None:
                if cod.upper() not in self.cods:
                    huerfanos.append((fila, cod))
                continue
            nuevos = self.datos_activo(doc)
            dif = {k: v for k, v in nuevos.items() if (d.get(k) or "").strip() != v}
            if dif:
                cambios.append((fila, cod, dif))
        return cambios, huerfanos
