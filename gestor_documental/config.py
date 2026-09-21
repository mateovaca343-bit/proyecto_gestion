# -*- coding: utf-8 -*-
"""
Configuración general del Sistema de Gestión Documental.
Aquí se definen rutas y los catálogos iniciales (semilla).
Los catálogos son editables en caliente desde el programa (opción de menú
"Gestionar catálogos"), pero se seleccionan siempre de una lista cerrada,
nunca se digitan libremente.
"""

import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "gestor_documental.db")
STORAGE_DIR = os.path.join(BASE_DIR, "storage")
EXCEL_PATH = os.path.join(BASE_DIR, "matriz_documental.xlsx")

os.makedirs(STORAGE_DIR, exist_ok=True)

TITULO_MATRIZ = "CODIFICACIÓN DE ACTIVOS DE INFORMACIÓN"
SUBTITULO_MATRIZ = "DIRECCIÓN DE PLANIFICACIÓN Y DESARROLLO DE PROYECTOS DE EXPANSIÓN"

# Columnas oficiales de la matriz documental, en este orden exacto.
COLUMNAS_MATRIZ = [
    "N.º", "UNIDAD", "ÁREA", "DEPARTAMENTO", "TIPO DE PROYECTO", "PROYECTO",
    "FASE", "DISCIPLINA", "TIPO DOCUMENTO", "AÑO", "MES", "SECUENCIAL",
    "ESTADO", "COD", "CLASIFICACIÓN", "TIPO AI", "SOLICITANTE", "FECHA",
    "OBSERVACIÓN",
]

# Campos que se concatenan (en este orden) para construir el COD.
# Ejemplo: MAT-DPE-PRE-MUL-000-CI-GEN-INF-26-08-001-A1
CAMPOS_CODIGO = [
    "unidad", "area", "departamento", "tipo_proyecto", "proyecto", "fase",
    "disciplina", "tipo_documento", "anio", "mes", "secuencial", "estado",
]

# Campos que, junto con AÑO y MES, definen el grupo sobre el cual se calcula
# el siguiente secuencial de un documento NUEVO (se reinicia a 001 cada mes y
# para cada tipo de documento; ver db.generar_secuencial).
CAMPOS_AGRUPACION_SECUENCIAL = [
    "unidad", "area", "departamento", "tipo_proyecto", "proyecto", "fase",
    "disciplina", "tipo_documento",
]

# Catálogos semilla. Cada catálogo es una lista de tuplas (codigo, nombre).
# "codigo" es lo que se usa para construir el COD; "nombre" es la etiqueta
# legible que se muestra en los menús. AJUSTAR a los valores oficiales
# definitivos de la institución antes de producción.
CATALOGOS_SEMILLA = {
    "unidad": [
        ("CEL", "CELECEP"),
        ("MAT", "CELEC MATRIZ"),
        ("EGU", "ELECTROGUAYAS"),
        ("HPA", "HIDROPAUTE"),
        ("TPI", "TERMOPICHINCHA"),
        ("TES", "TERMOESMERALDAS"),
        ("HNA", "HIDRONACIÓN"),
        ("TRA", "TRANSELECTRIC"),
        ("HAG", "HIDROAGOYAN"),
        ("HTP", "HIDROTOAPÍ (TOACHI PILATON)"),
        ("ENT", "ENERNORTE"),
        ("GSR", "GENSUR"),
        ("ENJ", "ENERJUBONES"),
        ("HAZ", "HIDROAZOGUES"),
        ("TGM", "TERMOGAS MACHALA"),
    ],
    "area": [
        ("DPE", "Dirección de Planificación de la Expansión"),
        ("DGE", "Dirección de Generación"),
        ("DDI", "Dirección de Distribución"),
        ("DAF", "Dirección Administrativa Financiera"),
        ("DJU", "Dirección Jurídica"),
    ],
    "departamento": [
        ("EEE", "Estudios Energéticos"),
        ("PEX", "Proyectos de Expansión"),
        ("PRE", "Prospección de Recursos"),
    ],
    "tipo_proyecto": [
        ("MUL", "Multipropósito"),
        ("HID", "Hidroeléctrico"),
        ("TER", "Termoeléctrico"),
        ("TRA", "Transmisión"),
        ("DIS", "Distribución"),
        ("GEO", "Geotérmica"),
        ("EOL", "Eólica"),
        ("FVT", "Fotovoltaica"),
        ("BIO", "Biomasa"),
        ("NCL", "Nuclear"),
        ("OTR", "Otro"),
    ],
    "proyecto": [
        ("000", "General"),
        ("001", "P hidroeléctrico"),
        ("002", "P geotérmico"),
        ("003", "P eólico"),
        ("004", "P fotovoltaico"),
        ("005", "P biomasa"),
        ("006", "P nuclear"),
        ("007", "Mazar Flotante"),
        ("008", "Chachimbiro"),
        ("009", "Chacana"),
        ("010", "Tufiño – Chiles Cerro Negro"),
        ("012", "Pimo"),
        ("013", "Villonaco I"),
        ("014", "Villonaco II"),
        ("015", "Abitagua"),
        ("016", "Chontal"),
        ("017", "Angamarca Sinde"),
        ("018", "Cardenillo"),
        ("019", "Merced de Jondachi"),
        ("020", "Juval Púlpito"),
        ("021", "La Unión"),
        ("022", "Santiago"),
    ],
    "fase": [
        ("PR", "Prospecto"),
        ("PE", "Perfil"),
        ("PF", "Prefactibilidad"),
        ("FA", "Factibilidad"),
        ("DD", "Diseño definitivo"),
        ("CT", "Contratación"),
        ("EJ", "Ejecución"),
        ("PM", "Puesta en marcha"),
        ("CI", "Cierre"),
        ("OP", "Operación"),
        ("XE", "General"),
    ],
    "disciplina": [
        ("GPO", "Gestión de proyecto"),
        ("CIV", "Civil"),
        ("ELE", "Eléctrica"),
        ("MEC", "Mecánica"),
        ("INC", "Instrumentación y control"),
        ("PRC", "Procesos"),
        ("GTC", "Geología"),
        ("AMB", "Ambiental"),
        ("SOC", "Social"),
        ("LEG", "Legal"),
        ("FIN", "Financiero"),
        ("COM", "Comercial"),
        ("SSO", "Seguridad"),
        ("CAL", "Calidad"),
        ("GEN", "General"),
    ],
    "tipo_documento": [
        ("ACT", "Acta"),
        ("INF", "Informe"),
        ("OFI", "Oficio"),
        ("MEM", "Memorando"),
        ("EST", "Estudio"),
        ("PLA", "Plano"),
        ("AYM", "Ayuda de memoria"),
        ("MCA", "Memoria de cálculo"),
        ("ETP", "Especificación técnica"),
        ("TDR", "Términos de referencia"),
        ("MAP", "Mapas"),
        ("CTR", "Contrato"),
        ("PRE", "Presupuesto"),
        ("CRO", "Cronograma"),
        ("MTZ", "Matriz"),
        ("PRO", "Procedimiento"),
        ("PPT", "Presentación"),
        ("GUI", "Guía"),
        ("COR", "Correspondencia externa"),
    ],
    "estado": [
        ("B", "Borrador"),
        ("R", "Revisión"),
        ("A", "Aprobado"),
        ("E", "Aprobado para ejecución"),
        ("O", "Obsoleto"),
        ("X", "Anulado"),
    ],
    "clasificacion": [
        ("C", "Confidencial"),
        ("P", "Pública"),
        ("R", "Restringida"),
        ("I", "Interno"),
    ],
    "tipo_ai": [
        ("DI", "Datos Información"),
        ("IT", "Intangible"),
        ("PE", "Personal"),

    ],
}

MESES = [
    ("01", "Enero"), ("02", "Febrero"), ("03", "Marzo"), ("04", "Abril"),
    ("05", "Mayo"), ("06", "Junio"), ("07", "Julio"), ("08", "Agosto"),
    ("09", "Septiembre"), ("10", "Octubre"), ("11", "Noviembre"), ("12", "Diciembre"),
]

# Palabras clave para sugerir automáticamente el TIPO DOCUMENTO a partir del
# nombre, título, asunto, palabras clave y texto inicial del archivo
# (heurística de apoyo: el usuario siempre puede corregir la sugerencia).
# - Cada palabra se busca al INICIO de una palabra del texto ("acta" no
#   coincide con "impacta", pero sí con "actas" o "acta_reunion").
# - Se recorre en este orden y gana la primera coincidencia: por eso las
#   expresiones más específicas van primero ("memoria de cálculo" antes que
#   "memo", que también coincidiría).
# - Solo se sugiere un código que EXISTA en el catálogo tipo_documento
#   (codigo_parser.sugerir_tipo_documento); PRU, MAN e INS no vienen en el
#   catálogo semilla, pero si se agregan desde "Catálogos" empiezan a
#   sugerirse solos.
PALABRAS_CLAVE_TIPO_DOCUMENTO = {
    "MCA": ["memoria de cálculo", "memoria de calculo", "memoria calculo"],
    "AYM": ["ayuda de memoria", "ayuda memoria"],
    "ETP": ["especificación técnica", "especificacion tecnica", "espec_tec"],
    "TDR": ["términos de referencia", "terminos de referencia", "tdr"],
    "ACT": ["acta"],
    "INF": ["informe", "report"],
    "OFI": ["oficio"],
    "MEM": ["memo", "memorando"],
    "PRU": ["prueba", "test"],
    "EST": ["estudio", "study"],
    "MAN": ["manual"],
    "PLA": ["plano", "layout"],
    "INS": ["instructivo"],
    "MAP": ["mapa"],
    "CTR": ["contrato"],
    "PRE": ["presupuesto"],
    "CRO": ["cronograma"],
    "MTZ": ["matriz"],
    "PRO": ["procedimiento"],
    "PPT": ["presentación", "presentacion"],
    "GUI": ["guía", "guia"],
    "COR": ["correspondencia"],
}
