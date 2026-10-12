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
    # Acta (código ACT). Lo no indicado aquí (responsable, áreas, acciones) queda con el valor DEFAULT.
    "ACT": {
        "resto": {
            "aa": "Media",
            "ab": "Alta",
            "ac": "Gestión documental corporativa y proceso que usa acta",
            "ad": "Sí",
            "usuarios": "Autor, responsable del proceso, revisores/aprobadores y custodio autorizado; "
                        "terceros si corresponde.",
            "permisos": "Lectura por necesidad de conocer; edición solo por responsables; "
                        "aprobación/versionado y publicación por autorizados.",
            "fisico": "Archivo/oficina del área custodio",
            "electronico": "Sistema de gestión documental o repositorio corporativo autorizado",
        },
        "riesgo": {
            "amenaza": "Archivo/oficina del área custodio",
            "vulnerabilidad": "Permisos excesivos, archivos sin versionar, envío por canales no "
                              "autorizados, ausencia de respaldo.",
            "consecuencias": "Decisiones erróneas, incumplimientos o demoras asociados a decisiones, "
                             "compromisos y firmas.",
            "controles": "Suscripción de Convenios de Confidencialidad",
            "prob": "Media", "impacto": "Medio",
            "prob_res": "Media", "imp_res": "Medio",
            "tratamiento": "Mitigar",
            "tipo_control": "Preventivo",
        },
    },

    "INF": {
        "resto": {
            "aa": "Media",
            "ab": "Alta",
            "ac": "Gestión documental corporativa y proceso que usa informe",
            "ad": "Sí",
            "usuarios": "Autor, responsable del proceso, revisores/aprobadores y custodio autorizado; "
                        "terceros si corresponde.",
            "permisos": "Lectura por necesidad de conocer; edición solo por responsables; "
                        "aprobación/versionado y publicación por autorizados.",
            "fisico": "Archivo/oficina del área custodio",
            "electronico": "Sistema de gestión documental o repositorio corporativo autorizado",
        },
        "riesgo": {
            "amenaza": "Archivo/oficina del área custodio",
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
        },
    },

    
    # Ejemplo: "INF": {"resto": {...}, "riesgo": {...}}  (solo lo que cambia)
}


def obtener_plantilla(tipo_documento, seccion):
    datos = dict(PLANTILLAS["DEFAULT"][seccion])
    especifica = PLANTILLAS.get((tipo_documento or "").strip().upper(), {})
    datos.update(especifica.get(seccion, {}))
    return datos
