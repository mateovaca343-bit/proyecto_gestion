# -*- coding: utf-8 -*-
"""Plantillas de llenado automático (pestañas 3 y 4) según el tipo de documento."""
LOREM = "Lorem ipsum dolor sit amet, consectetur adipiscing elit."

PLANTILLAS = {
    "DEFAULT": {
        "resto": {"aa": LOREM, "ab": LOREM, "ac": LOREM, "ad": LOREM,
                  "usuarios": LOREM, "permisos": LOREM,
                  "fisico": LOREM, "electronico": LOREM},
        "riesgo": {"amenaza": LOREM, "vulnerabilidad": LOREM, "consecuencias": LOREM,
                   "controles": LOREM, "acciones": LOREM,
                   "responsable": LOREM, "areas": LOREM},
    },
    # Ejemplo: "INF": {"resto": {...}, "riesgo": {...}}  (solo lo que cambia)
}


def obtener_plantilla(tipo_documento, seccion):
    datos = dict(PLANTILLAS["DEFAULT"][seccion])
    especifica = PLANTILLAS.get((tipo_documento or "").strip().upper(), {})
    datos.update(especifica.get(seccion, {}))
    return datos
