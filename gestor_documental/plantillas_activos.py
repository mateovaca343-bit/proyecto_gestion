# -*- coding: utf-8 -*-
"""
Plantillas de llenado automático (pestañas 3 y 4) según el TIPO DE DOCUMENTO.

Cómo funciona (sin repetir texto):
    base común  ->  + ajustes del grupo (administrativo / gestión / técnico)
                ->  + ajustes propios del tipo (ACT, CTR, ...)

Para agregar un tipo nuevo basta una línea en TIPOS. Para cambiar un texto de
todos los tipos de un grupo, se edita en GRUPOS. Para cambiar algo de un solo
tipo, se usa "resto" / "riesgo" dentro de su entrada en TIPOS.

API (compatible con la anterior):
    obtener_plantilla(tipo_documento, seccion)   seccion = "resto" | "riesgo"
    ("continuidad" se acepta como alias de "resto")

Los valores marcados como EJEMPLO deben ajustarse a los criterios oficiales.
Los valores de listas cerradas (prob, impacto, tratamiento, tipo_control) deben
existir en catalogos_riesgos.json; si no, la pantalla los omite y avisa.
"""
from copy import deepcopy

# ----------------------------------------------------------------- base común --
_BASE_RESTO = {
    "aa": "Media",
    "ab": "Alta",
    "ac": "Gestión documental corporativa y proceso que usa {doc}",
    "ad": "Sí",
    "usuarios": "Autor, responsable del proceso, revisores/aprobadores y custodio autorizado; "
                "terceros si corresponde.",
    "permisos": "Lectura por necesidad de conocer; edición solo por responsables; "
                "aprobación/versionado y publicación por autorizados.",
    "fisico": "Archivo/oficina del área custodio",
    "electronico": "Sistema de gestión documental o repositorio corporativo autorizado",
}

_BASE_RIESGO = {
    "amenaza": "Acceso, divulgación o modificación no autorizada; pérdida o extravío del documento.",
    "vulnerabilidad": "Permisos excesivos, archivos sin versionar, envío por canales no "
                      "autorizados, ausencia de respaldo.",
    "consecuencias": "Decisiones erróneas, incumplimientos o demoras asociados a decisiones, "
                     "compromisos y firmas.",
    "controles": "Suscripción de Convenios de Confidencialidad",
    "prob": "Media", "impacto": "Medio",
    "prob_res": "Media", "imp_res": "Medio",
    "tratamiento": "Mitigar",
    "tipo_control": "Preventivo",
    "responsable": "Responsable del proceso",
    "areas": "Área custodio; Gestión documental",
    "acciones": "Implementar control de versiones y respaldo periódico.",
}

# ---------------------------------------------------------- ajustes por grupo --
GRUPOS = {
    "administrativo": {            # documentos que formalizan decisiones o comunicaciones
        "resto": {},
        "riesgo": {
            "amenaza": "Divulgación o alteración no autorizada de comunicaciones y decisiones; "
                       "pérdida o extravío del documento físico.",
            "acciones": "Registrar la custodia y el envío; restringir permisos de edición; "
                        "respaldo periódico.",
        },
    },
    "gestion": {                   # informes, procedimientos, presentaciones, guías
        "resto": {},
        "riesgo": {
            "amenaza": "Uso o difusión indebida de información de gestión; "
                       "versiones desactualizadas en circulación.",
        },
    },
    "tecnico": {                   # estudios, planos, especificaciones, presupuestos...
        "resto": {
            "permisos": "Lectura por necesidad de conocer; edición solo por el equipo técnico "
                        "responsable; aprobación/versionado y publicación por autorizados.",
        },
        "riesgo": {
            "amenaza": "Fuga de información técnica o económica; alteración de datos de diseño, "
                       "cálculos o cantidades.",
            "vulnerabilidad": "Permisos excesivos, archivos sin versionar, copias locales sin "
                              "control, envío por canales no autorizados, ausencia de respaldo.",
            "consecuencias": "Errores de diseño o de ejecución, sobrecostos, reprocesos o "
                             "ventaja indebida para terceros.",
            "acciones": "Control de versiones, respaldo periódico y revisión técnica antes de "
                        "cada publicación.",
        },
    },
}

# ------------------------------------------------------------- tipos (1 línea) --
# doc    = cómo se nombra el documento dentro de los textos
# grupo  = clave de GRUPOS
# resto / riesgo = (opcional) solo lo que cambia para ese tipo
TIPOS = {
    # Administrativos
    "ACT": {"grupo": "administrativo", "doc": "el acta"},
    "OFI": {"grupo": "administrativo", "doc": "el oficio"},
    "MEM": {"grupo": "administrativo", "doc": "el memorando"},
    "AYM": {"grupo": "administrativo", "doc": "la ayuda de memoria",
            "resto": {"aa": "Baja"},                                        # EJEMPLO
            "riesgo": {"impacto": "Bajo", "imp_res": "Bajo"}},              # EJEMPLO
    "COR": {"grupo": "administrativo", "doc": "la correspondencia externa"},
    "CTR": {"grupo": "administrativo", "doc": "el contrato",
            "resto": {"aa": "Alta"},                                        # EJEMPLO
            "riesgo": {"impacto": "Alto", "imp_res": "Medio",               # EJEMPLO
                       "consecuencias": "Incumplimientos contractuales, sanciones, pérdidas "
                                        "económicas o conflictos legales."}},
    # Gestión
    "INF": {"grupo": "gestion", "doc": "el informe"},
    "PRO": {"grupo": "gestion", "doc": "el procedimiento"},
    "PPT": {"grupo": "gestion", "doc": "la presentación"},
    "GUI": {"grupo": "gestion", "doc": "la guía"},
    # Técnicos
    "EST": {"grupo": "tecnico", "doc": "el estudio"},
    "PLA": {"grupo": "tecnico", "doc": "el plano"},
    "ETP": {"grupo": "tecnico", "doc": "la especificación técnica"},
    "TDR": {"grupo": "tecnico", "doc": "los términos de referencia"},
    "MAP": {"grupo": "tecnico", "doc": "el mapa",
            "riesgo": {"impacto": "Bajo", "imp_res": "Bajo"}},              # EJEMPLO
    "MCA": {"grupo": "tecnico", "doc": "la memoria de cálculo"},
    "PRE": {"grupo": "tecnico", "doc": "el presupuesto",
            "riesgo": {"impacto": "Alto", "imp_res": "Medio"}},             # EJEMPLO
    "CRO": {"grupo": "tecnico", "doc": "el cronograma"},
    "MTZ": {"grupo": "tecnico", "doc": "la matriz"},
}

_DOC_GENERICO = "el documento"


def _construir():
    plantillas = {
        # Tipos sin plantilla propia: texto neutro (ya no se rellena con Lorem ipsum)
        "DEFAULT": {
            "resto": {**_BASE_RESTO, "ac": _BASE_RESTO["ac"].format(doc=_DOC_GENERICO)},
            "riesgo": dict(_BASE_RIESGO),
        }
    }
    for cod, t in TIPOS.items():
        grupo = GRUPOS[t["grupo"]]
        resto = {**_BASE_RESTO, **grupo["resto"], **t.get("resto", {})}
        resto["ac"] = resto["ac"].format(doc=t["doc"])
        riesgo = {**_BASE_RIESGO, **grupo["riesgo"], **t.get("riesgo", {})}
        plantillas[cod] = {"resto": resto, "riesgo": riesgo}
    return plantillas


PLANTILLAS = _construir()

_ALIAS_SECCION = {"continuidad": "resto"}


def codigos():
    """Códigos de tipo de documento con plantilla propia."""
    return sorted(c for c in PLANTILLAS if c != "DEFAULT")


def tiene_plantilla(tipo_documento):
    return (tipo_documento or "").strip().upper() in PLANTILLAS and \
        (tipo_documento or "").strip().upper() != "DEFAULT"


def obtener_plantilla(tipo_documento, seccion):
    """Copia de la plantilla de `seccion` ("resto" o "riesgo") para el tipo de
    documento dado; si el tipo no tiene plantilla se usa DEFAULT."""
    seccion = _ALIAS_SECCION.get(seccion, seccion)
    codigo = (tipo_documento or "").strip().upper()
    if codigo not in PLANTILLAS:
        codigo = "DEFAULT"
    return deepcopy(PLANTILLAS[codigo][seccion])


def riesgo_validado(tipo_documento, cat_riesgos):
    """Plantilla de riesgo lista para la pantalla: (valores, avisos).
    Los valores de listas cerradas que no existen en catalogos_riesgos.json
    se descartan y se informan en `avisos`."""
    valores = obtener_plantilla(tipo_documento, "riesgo")
    listas = {
        "prob": cat_riesgos.etiquetas(cat_riesgos.probabilidad),
        "prob_res": cat_riesgos.etiquetas(cat_riesgos.probabilidad),
        "impacto": cat_riesgos.etiquetas(cat_riesgos.impacto),
        "imp_res": cat_riesgos.etiquetas(cat_riesgos.impacto),
        "tratamiento": list(cat_riesgos.tratamiento),
        "tipo_control": list(cat_riesgos.tipo_control),
    }
    avisos = []
    for k, permitidos in listas.items():
        v = valores.get(k)
        if v and v not in permitidos:
            avisos.append(f"{k} = '{v}' no está en catalogos_riesgos.json (se omitió)")
            del valores[k]
    return valores, avisos
