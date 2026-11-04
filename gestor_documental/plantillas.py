# -*- coding: utf-8 -*-
"""
Plantillas por Tipo AI para la matriz de activos.

El botón "Llenar según Tipo AI" de las pestañas 3 (continuidad, acceso y
ubicación) y 4 (riesgos) toma de plantillas_tipo_ai.json los valores que
corresponden al Tipo AI del activo:

  1. Tipo AI del documento vinculado en la base de datos (DI, IT, PE…).
  2. Si no hay documento, el código del 'Tipo de activo' (catalogos.json),
     convertido con la tabla "_equivalencias" del JSON.

Los textos pueden llevar marcadores ({nombre}, {area}, {propietario}…) que se
reemplazan con los datos del activo. Este módulo no usa Tkinter.
"""
import json
from pathlib import Path

AQUI = Path(__file__).resolve().parent

CAMPOS_CONTINUIDAD = ("aa", "ab", "ac", "ad", "usuarios", "permisos", "fisico", "electronico")
CAMPOS_PLANTILLA_RIESGO = ("amenaza", "vulnerabilidad", "consecuencias", "controles", "prob", "impacto",
                           "tratamiento", "tipo_control", "acciones", "responsable", "areas",
                           "prob_res", "imp_res")
MARCADORES = ("nombre", "unidad", "area", "proceso", "propietario", "custodio", "responsable")


class _SinFaltantes(dict):
    def __missing__(self, clave):          # un marcador desconocido queda tal cual
        return "{" + clave + "}"


def _rellenar(texto, datos):
    if not isinstance(texto, str):
        return "" if texto is None else str(texto)
    valores = _SinFaltantes({k: (datos.get(k) or "").strip() for k in MARCADORES})
    try:
        t = texto.format_map(valores)
    except (ValueError, IndexError):        # llaves sueltas en el texto: se deja sin reemplazar
        t = texto
    # limpiar separadores sobrantes cuando un marcador quedó vacío ("TIC; " -> "TIC")
    return t.strip().strip(";,").strip()


class PlantillasTipoAI:
    def __init__(self, ruta=None):
        self.ruta = Path(ruta) if ruta else AQUI / "plantillas_tipo_ai.json"
        self.datos = {}
        self.equivalencias = {}
        self.error = ""
        if not self.ruta.exists():
            self.error = f"No se encontró {self.ruta.name}."
            return
        try:
            with open(self.ruta, encoding="utf-8") as f:
                d = json.load(f)
        except (OSError, json.JSONDecodeError) as e:
            self.error = f"No se pudo leer {self.ruta.name}: {e}"
            return
        self.equivalencias = {k.upper(): str(v).upper()
                              for k, v in (d.get("_equivalencias") or {}).items() if not k.startswith("_")}
        self.datos = {k.upper(): v for k, v in d.items() if not k.startswith("_") and isinstance(v, dict)}

    def codigos(self):
        return sorted(self.datos)

    def resolver(self, tipo_ai_doc=None, codigo_tipo_activo=None):
        """Código de plantilla a usar, o None si no hay ninguna aplicable."""
        for c in (tipo_ai_doc, codigo_tipo_activo):
            c = (c or "").strip().upper()
            if not c:
                continue
            if c in self.datos:
                return c
            if self.equivalencias.get(c) in self.datos:
                return self.equivalencias[c]
        return None

    def nombre(self, codigo):
        return (self.datos.get(codigo) or {}).get("nombre") or codigo

    def continuidad(self, codigo, activo):
        p = (self.datos.get(codigo) or {}).get("continuidad") or {}
        return {k: _rellenar(p[k], activo) for k in CAMPOS_CONTINUIDAD if k in p}

    def riesgo(self, codigo, activo, cat_riesgos):
        """Devuelve (valores, avisos). Los valores de listas cerradas que no
        existen en catalogos_riesgos.json se descartan y se informan."""
        p = (self.datos.get(codigo) or {}).get("riesgo") or {}
        listas = {
            "prob": cat_riesgos.etiquetas(cat_riesgos.probabilidad),
            "prob_res": cat_riesgos.etiquetas(cat_riesgos.probabilidad),
            "impacto": cat_riesgos.etiquetas(cat_riesgos.impacto),
            "imp_res": cat_riesgos.etiquetas(cat_riesgos.impacto),
            "tratamiento": list(cat_riesgos.tratamiento),
            "tipo_control": list(cat_riesgos.tipo_control),
        }
        valores, avisos = {}, []
        for k in CAMPOS_PLANTILLA_RIESGO:
            if k not in p:
                continue
            v = _rellenar(p[k], activo)
            if k in listas and v and v not in listas[k]:
                avisos.append(f"{k} = '{v}' no está en catalogos_riesgos.json (se omitió)")
                continue
            valores[k] = v
        return valores, avisos


# ------------------------------------------------- valoración por tipo de documento --
GRUPOS_VALORACION = (("confidencialidad", 1), ("integridad", 5), ("disponibilidad", 9))
SI_NO = ("Sí", "No")


class PlantillasTipoDocumento:
    """Respuestas de la pestaña Valoración (q1..q12) según el tipo de documento
    (ACT, INF, OFI…), leídas de plantillas_tipo_documento.json."""

    def __init__(self, ruta=None):
        self.ruta = Path(ruta) if ruta else AQUI / "plantillas_tipo_documento.json"
        self.datos = {}
        self.defecto = None
        self.error = ""
        if not self.ruta.exists():
            self.error = f"No se encontró {self.ruta.name}."
            return
        try:
            with open(self.ruta, encoding="utf-8") as f:
                d = json.load(f)
        except (OSError, json.JSONDecodeError) as e:
            self.error = f"No se pudo leer {self.ruta.name}: {e}"
            return
        self.datos = {k.upper(): v for k, v in d.items() if not k.startswith("_") and isinstance(v, dict)}
        if isinstance(d.get("_defecto"), dict):
            self.defecto = d["_defecto"]

    def codigos(self):
        return sorted(self.datos)

    def resolver(self, tipo_documento):
        """(plantilla, es_defecto) para el código, o (None, False) si no hay ninguna."""
        c = (tipo_documento or "").strip().upper()
        if c in self.datos:
            return self.datos[c], False
        if self.defecto is not None:
            return self.defecto, True
        return None, False

    @staticmethod
    def respuestas(plantilla, catalogos):
        """Devuelve (respuestas {q1..q12}, avisos). Valida cada respuesta y que
        cada grupo sea una combinación existente en catalogos.json."""
        q, avisos = {}, []
        for grupo, inicio in GRUPOS_VALORACION:
            valores = plantilla.get(grupo)
            if not isinstance(valores, list) or len(valores) != 4:
                avisos.append(f"{grupo}: la plantilla debe tener 4 respuestas (se omitió).")
                continue
            ok = True
            for j, v in enumerate(valores):
                v = str(v).strip()
                n = inicio + j
                permitidos = catalogos.rto if n == 9 else SI_NO
                if v not in permitidos:
                    avisos.append(f"{grupo}: '{v}' no es una respuesta válida para la pregunta {j + 1}.")
                    ok = False
                q[f"q{n}"] = v
            if not ok:
                for j in range(4):
                    q.pop(f"q{inicio + j}", None)
        # combinaciones: se usan los mismos avisos del cálculo de la matriz
        if q:
            completo = {f"q{i}": q.get(f"q{i}", "") for i in range(1, 13)}
            _, av = catalogos.calcular(completo)
            avisos.extend(av)
        return q, avisos
