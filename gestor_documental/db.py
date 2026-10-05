# -*- coding: utf-8 -*-
"""
Capa de datos del Sistema de Gestión Documental.

Contiene:
- Inicialización y siembra de la base SQLite (catálogos + documentos).
- Funciones de catálogo (listar / agregar valores permitidos).
- Cálculo del secuencial automático.
- Construcción del código documental (COD).
- Registro, búsqueda y listado de documentos.

Identidad de un documento
-------------------------
Un DOCUMENTO se identifica por las 11 primeras partes de su COD (todo menos
el ESTADO): UNIDAD-ÁREA-DEPARTAMENTO-TIPO_PROYECTO-PROYECTO-FASE-DISCIPLINA-
TIPO_DOCUMENTO-AÑO-MES-SECUENCIAL. Sus revisiones (R1, R2, A1, O1...) comparten
esas 11 partes y solo cambian en el ESTADO.

Regla de secuencial (confirmada por el usuario):
- Documento NUEVO: el secuencial es el mayor ya usado con la misma combinación
  UNIDAD+ÁREA+DEPARTAMENTO+TIPO DE PROYECTO+PROYECTO+FASE+DISCIPLINA+AÑO+MES
  (SIN el tipo de documento), más 1 (001 si es el primero). Por lo tanto
  aumenta con cada documento distinto, también cuando es de otro tipo de
  documento, y se reinicia a 001 solo cada mes.
- NUEVA VERSIÓN de un documento existente (dato 'version_de' = COD de
  cualquiera de sus registros): hereda las 11 partes del original (incluidos
  AÑO, MES y SECUENCIAL); solo se calcula el nuevo ESTADO.
El programa no puede deducir por sí solo si un archivo es un documento nuevo
o una versión de otro (dos informes distintos del mismo mes tienen los mismos
campos): lo indica quien registra, o lo sugiere el COD que el archivo ya traiga.

Número del ESTADO (ciclo de aprobación): el número que acompaña a la letra
NO sube con cada versión; solo sube después de un "Aprobado". Todas las
versiones previas a la aprobación comparten el mismo número (B1, R1, A1) y,
una vez aprobado el documento, la siguiente versión abre un nuevo ciclo con el
número siguiente (B2, R2, A2) que se mantiene hasta la próxima aprobación.
Ejemplo (mismo documento, mismo secuencial 001):
    ...-001-B1  ->  ...-001-R1  ->  ...-001-A1  ->  ...-001-B2  ->  ...-001-R2  ->  ...-001-A2

Regla de obsolescencia automática (confirmada por el usuario):
Al registrar una versión con ESTADO "Aprobado", la versión anterior del MISMO
documento (mismas 11 partes) que también esté "Aprobada" cambia
automáticamente a ESTADO "Obsoleto", conservando su propio número de versión
(p. ej. de "A1" a "O1", o de "A3" a "O3"), y su COD se regenera para
reflejarlo. Un documento distinto (otro secuencial) nunca se ve afectado.
"""

import os
import re
import shutil
import sqlite3
import warnings
from datetime import datetime

import pdf_metadata
from config import DB_PATH, CATALOGOS_SEMILLA, CAMPOS_CODIGO, CAMPOS_AGRUPACION_SECUENCIAL, MESES


def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db():
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS catalogos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tipo TEXT NOT NULL,
            codigo TEXT NOT NULL,
            nombre TEXT NOT NULL,
            UNIQUE(tipo, codigo)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS documentos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            unidad TEXT NOT NULL,
            area TEXT NOT NULL,
            departamento TEXT NOT NULL,
            tipo_proyecto TEXT NOT NULL,
            proyecto TEXT NOT NULL,
            fase TEXT NOT NULL,
            disciplina TEXT NOT NULL,
            tipo_documento TEXT NOT NULL,
            anio TEXT NOT NULL,
            mes TEXT NOT NULL,
            secuencial TEXT NOT NULL,
            estado TEXT NOT NULL,
            cod TEXT NOT NULL UNIQUE,
            clasificacion TEXT NOT NULL,
            tipo_ai TEXT NOT NULL,
            solicitante TEXT NOT NULL,
            fecha TEXT NOT NULL,
            observacion TEXT,
            ruta_archivo TEXT NOT NULL,
            nombre_original TEXT,
            fecha_registro TEXT NOT NULL
        )
    """)
    conn.commit()

    # Siembra de catálogos solo si están vacíos (no sobrescribe ediciones previas)
    for tipo, valores in CATALOGOS_SEMILLA.items():
        cur.execute("SELECT COUNT(*) AS n FROM catalogos WHERE tipo = ?", (tipo,))
        if cur.fetchone()["n"] == 0:
            cur.executemany(
                "INSERT OR IGNORE INTO catalogos (tipo, codigo, nombre) VALUES (?, ?, ?)",
                [(tipo, c.strip(), n.strip()) for c, n in valores],
            )
    # Limpia espacios sobrantes en nombres de catálogo ya guardados (idempotente).
    cur.execute("UPDATE catalogos SET nombre = TRIM(nombre) WHERE nombre != TRIM(nombre)")
    conn.commit()
    conn.close()

# Catálogos
def listar_catalogo(tipo):
    conn = get_conn()
    filas = conn.execute(
        "SELECT codigo, nombre FROM catalogos WHERE tipo = ? ORDER BY codigo", (tipo,)
    ).fetchall()
    conn.close()
    return [(f["codigo"], f["nombre"]) for f in filas]


def codigo_valido(tipo, codigo):
    conn = get_conn()
    fila = conn.execute(
        "SELECT 1 FROM catalogos WHERE tipo = ? AND codigo = ?", (tipo, codigo)
    ).fetchone()
    conn.close()
    return fila is not None


# Catálogos cuyo código forma parte del COD (los demás, como clasificación
# o tipo AI, no viajan en el COD y admiten cualquier texto).
_CATALOGOS_EN_COD = {
    "unidad", "area", "departamento", "tipo_proyecto", "proyecto", "fase",
    "disciplina", "tipo_documento", "estado",
}


def agregar_valor_catalogo(tipo, codigo, nombre):
    """
    Agrega un valor al catálogo. Devuelve True si se agregó y False si el
    código ya existía. Lanza ValueError si los datos no son válidos.

    Los códigos que forman parte del COD solo pueden llevar letras (A-Z) y
    dígitos: un guion o un espacio rompería la estructura de 12 partes del
    COD y haría imposible detectarlo después (codigo_parser). Para
    "estado" el código es solo LETRAS, porque el número de versión se
    agrega automáticamente (A1, A2...).
    """
    codigo = (codigo or "").strip().upper()
    nombre = (nombre or "").strip()
    if not codigo or not nombre:
        raise ValueError("Ingrese código y nombre.")
    if tipo in _CATALOGOS_EN_COD:
        if tipo == "estado":
            if not re.fullmatch(r"[A-Z]+", codigo):
                raise ValueError("El código de ESTADO solo puede llevar letras (sin números, "
                                 "guiones ni espacios); el número de versión se agrega solo.")
        elif not re.fullmatch(r"[A-Z0-9]+", codigo):
            raise ValueError("El código solo puede llevar letras (A-Z) y números; no se permiten "
                             "guiones, espacios ni tildes, porque forman parte del COD.")
    conn = get_conn()
    try:
        conn.execute(
            "INSERT INTO catalogos (tipo, codigo, nombre) VALUES (?, ?, ?)",
            (tipo, codigo, nombre),
        )
        conn.commit()
        return True
    except sqlite3.IntegrityError:
        return False
    finally:
        conn.close()


def eliminar_valor_catalogo(tipo, codigo):
    """
    Elimina un valor de un catálogo. Esto NO afecta a los documentos ya
    registrados con ese código: su COD ya generado no cambia (queda tal
    cual quedó guardado en la base y en el nombre del archivo); el valor
    simplemente deja de estar disponible para elegir en registros nuevos.
    Devuelve True si algo se eliminó, False si no existía.
    """
    conn = get_conn()
    cur = conn.execute("DELETE FROM catalogos WHERE tipo = ? AND codigo = ?", (tipo, codigo))
    conn.commit()
    conn.close()
    return cur.rowcount > 0


# Catálogos cuyo tipo coincide 1 a 1 con una columna real de la tabla
# 'documentos', y por lo tanto se puede consultar cuántos documentos ya
# registrados usan un valor determinado antes de borrarlo del catálogo.
_CAMPOS_DOCUMENTO_VALIDOS = {
    "unidad", "area", "departamento", "tipo_proyecto", "proyecto", "fase",
    "disciplina", "tipo_documento", "estado", "clasificacion", "tipo_ai",
}


def contar_documentos_con_valor_catalogo(tipo, codigo):
    """
    Cuenta cuántos documentos ya registrados usan 'codigo' en el campo
    'tipo' (para avisar antes de eliminarlo del catálogo). Para 'estado'
    el valor guardado es LETRA+VERSIÓN (p. ej. "A2"), así que se cuenta
    por coincidencia de la letra al inicio.
    """
    if tipo not in _CAMPOS_DOCUMENTO_VALIDOS:
        return 0
    conn = get_conn()
    try:
        if tipo == "estado":
            # Se compara la letra exacta ("A" no debe contar "AB1"), por eso
            # no se usa LIKE 'A%'.
            letra = (codigo or "").strip().upper()
            filas = conn.execute("SELECT estado FROM documentos").fetchall()
            return sum(1 for f in filas if _descomponer_estado(f["estado"])[0] == letra)
        fila = conn.execute(
            f"SELECT COUNT(*) AS n FROM documentos WHERE {tipo} = ?", (codigo,)
        ).fetchone()
        return fila["n"]
    finally:
        conn.close()


# Secuencial y código
_CAMPOS_GRUPO = [
    "unidad", "area", "departamento", "tipo_proyecto", "proyecto", "fase",
    "disciplina", "tipo_documento",
]
# Las 11 partes del COD que identifican a un documento (todo menos ESTADO).
_CAMPOS_IDENTIDAD = _CAMPOS_GRUPO + ["anio", "mes", "secuencial"]
_SQL_IDENTIDAD = " AND ".join(f"{c}=?" for c in _CAMPOS_IDENTIDAD)


def generar_secuencial(unidad, area, departamento, tipo_proyecto, proyecto, fase,
                        disciplina, tipo_documento, anio, mes):
    """
    Secuencial (3 dígitos: 001, 002, ...) para un documento NUEVO: el mayor
    secuencial ya usado con la misma combinación UNIDAD+ÁREA+DEPARTAMENTO+
    TIPO DE PROYECTO+PROYECTO+FASE+DISCIPLINA+AÑO+MES, más 1. El tipo de
    documento NO forma parte del grupo: un documento de otro tipo recibe el
    siguiente número. Empieza en 001 y se reinicia solo cada mes.
    ('tipo_documento' se sigue recibiendo para no cambiar la firma, pero ya
    no interviene en el cálculo.)

    Una NUEVA VERSIÓN de un documento existente no llama a esta función:
    conserva el secuencial del original (ver registrar_documento).

    Se usa MAX+1 y no COUNT+1 para no repetir un número si se eliminó algún
    documento intermedio. Lanza ValueError si el grupo ya llegó a 999.
    """
    conn = get_conn()
    try:
        fila = conn.execute(
            """
            SELECT MAX(CAST(secuencial AS INTEGER)) AS max_sec
            FROM documentos
            WHERE unidad=? AND area=? AND departamento=? AND tipo_proyecto=? AND proyecto=?
              AND fase=? AND disciplina=? AND anio=? AND mes=?
            """,
            (unidad, area, departamento, tipo_proyecto, proyecto, fase, disciplina,
             anio, mes),
        ).fetchone()
    finally:
        conn.close()
    siguiente = (fila["max_sec"] or 0) + 1
    if siguiente > 999:
        raise ValueError("Se alcanzó el secuencial máximo (999) para esta combinación de "
                         "UNIDAD…DISCIPLINA, AÑO y MES.")
    return f"{siguiente:03d}"


def _descomponer_estado(estado_valor):
    """Separa un ESTADO guardado (p. ej. 'A2') en (letra, número).
    Si no trae número (o el valor está vacío/no reconocido), el número
    se considera 0."""
    m = re.fullmatch(r"([A-Za-z]+)(\d+)", (estado_valor or "").strip())
    if not m:
        return (estado_valor or "").strip().upper(), 0
    return m.group(1).upper(), int(m.group(2))


def generar_version_estado(unidad, area, departamento, tipo_proyecto, proyecto, fase,
                            disciplina, tipo_documento, anio, mes, secuencial, estado_letra):
    """
    Calcula el ESTADO final (letra + número) para un registro dentro de su
    DOCUMENTO (las 11 partes: ver la identidad en el docstring del módulo).

    El número NO aumenta con cada versión: es el número del ciclo de
    aprobación en curso y solo sube cuando el documento ya fue aprobado.
        número = (mayor número entre las versiones ya aprobadas del
                  documento) + 1
    Una versión "ya aprobada" es la que tiene hoy la letra de Aprobado o la
    de Obsoleto (al aparecer una nueva aprobación, la anterior pasa de "A"
    a "O" conservando su número; ver '_marcar_documento_como_obsoleto').

    Ejemplo: B1, R1, A1 (aprobado) -> B2, R2, A2 (aprobado) -> B3 ...
    Un documento sin ninguna aprobación todavía siempre usa el número 1.

    Si una nueva versión "Aprobado" llega justo después de otra aprobada
    (sin pasos intermedios) también abre un ciclo nuevo (A1 -> A2) y la
    anterior pasa a "Obsoleto" (O1) al registrar.
    """
    estado_letra = (estado_letra or "").strip().upper()
    letras_aprobadas = {_letra_aprobado(), _letra_obsoleto()}

    conn = get_conn()
    try:
        filas = conn.execute(
            f"SELECT estado FROM documentos WHERE {_SQL_IDENTIDAD}",
            (unidad, area, departamento, tipo_proyecto, proyecto, fase, disciplina,
             tipo_documento, anio, mes, secuencial),
        ).fetchall()
    finally:
        conn.close()

    ultimo_aprobado = 0
    for f in filas:
        letra, numero = _descomponer_estado(f["estado"])
        if letra in letras_aprobadas:
            ultimo_aprobado = max(ultimo_aprobado, numero)
    return f"{estado_letra}{ultimo_aprobado + 1}"


def _letra_estado_por_nombre(nombre_objetivo):
    """
    Busca en el catálogo 'estado' la letra (código) cuyo nombre coincide
    con 'nombre_objetivo' (sin distinguir mayúsculas/minúsculas ni
    espacios). Devuelve la letra en mayúsculas, o None si ningún valor
    del catálogo tiene ese nombre.
    """
    conn = get_conn()
    filas = conn.execute("SELECT codigo, nombre FROM catalogos WHERE tipo = 'estado'").fetchall()
    conn.close()
    objetivo = (nombre_objetivo or "").strip().casefold()
    for f in filas:
        if (f["nombre"] or "").strip().casefold() == objetivo:
            return f["codigo"].strip().upper()
    return None


def _letra_aprobado():
    """Letra de catálogo para el ESTADO 'Aprobado' (por defecto 'A')."""
    return _letra_estado_por_nombre("Aprobado") or "A"


def _letra_obsoleto():
    """Letra de catálogo para el ESTADO 'Obsoleto' (por defecto 'O')."""
    return _letra_estado_por_nombre("Obsoleto") or "O"


def _buscar_aprobados_mismo_documento(unidad, area, departamento, tipo_proyecto, proyecto,
                                       fase, disciplina, tipo_documento, anio, mes, secuencial,
                                       letra_aprobado, excluir_id=None):
    """
    Busca las versiones ya registradas del MISMO documento (las 11 partes:
    UNIDAD…TIPO DOCUMENTO+AÑO+MES+SECUENCIAL) cuyo ESTADO actual corresponde
    a la letra de "Aprobado". Se usa para ubicar la versión vigente que debe
    pasar a "Obsoleto" al registrar una nueva versión aprobada. 'excluir_id'
    permite dejar fuera de la búsqueda el propio documento recién insertado.
    Devuelve una lista de dicts (filas de 'documentos').
    """
    conn = get_conn()
    filas = conn.execute(
        f"SELECT * FROM documentos WHERE {_SQL_IDENTIDAD}",
        (unidad, area, departamento, tipo_proyecto, proyecto, fase, disciplina,
         tipo_documento, anio, mes, secuencial),
    ).fetchall()
    conn.close()

    resultado = []
    for f in filas:
        if excluir_id is not None and f["id"] == excluir_id:
            continue
        letra_actual, _ = _descomponer_estado(f["estado"])
        if letra_actual == letra_aprobado:
            resultado.append(dict(f))
    return resultado


def _renombrar_archivo_a_nuevo_cod(ruta_actual, cod_nuevo):
    """
    Renombra el archivo del repositorio para que su nombre coincida con
    'cod_nuevo' (misma carpeta y extensión de siempre). Si el archivo es
    un PDF, además reescribe su metadato interno /Title con el nuevo COD
    (igual que se hace al registrar por primera vez).

    Es tolerante a fallos: si el archivo no existe en disco, o si algo
    falla al renombrarlo/reescribirlo (permisos, archivo abierto en otro
    programa, etc.), NO lanza excepción — solo avisa con warnings.warn y
    devuelve la ruta original sin tocar, para no perder la referencia al
    archivo real. Devuelve la ruta final (la nueva si tuvo éxito, o la
    de siempre si no se pudo cambiar).
    """
    if not ruta_actual or not os.path.isfile(ruta_actual):
        return ruta_actual

    carpeta = os.path.dirname(ruta_actual)
    extension = os.path.splitext(ruta_actual)[1]
    ruta_nueva = os.path.join(carpeta, f"{cod_nuevo}{extension}")

    if ruta_nueva == ruta_actual:
        return ruta_actual

    try:
        if pdf_metadata.es_pdf(ruta_actual):
            try:
                pdf_metadata.escribir_pdf_con_titulo(ruta_actual, ruta_nueva, cod_nuevo)
            except pdf_metadata.PdfMetadataError:
                pass  # no se pudo reescribir el título: se intenta renombrar tal cual, más abajo
            else:
                try:
                    os.remove(ruta_actual)
                except OSError:
                    pass  # el archivo nuevo con el título correcto ya quedó creado igual
                return ruta_nueva

        shutil.move(ruta_actual, ruta_nueva)
        return ruta_nueva
    except OSError as e:
        warnings.warn(
            f"No se pudo renombrar el archivo del repositorio a '{ruta_nueva}' "
            f"(se mantiene '{ruta_actual}'): {e}"
        )
        return ruta_actual


def _marcar_documento_como_obsoleto(doc):
    """
    Cambia el ESTADO de un documento ya registrado (dict de una fila de
    'documentos') a la letra de "Obsoleto", y actualiza su COD para
    reflejar el nuevo ESTADO. El SECUENCIAL, AÑO y MES del documento no
    cambian. También renombra su archivo físico en el repositorio (y, si
    es PDF, reescribe su título interno) para que coincida con el nuevo
    COD; ver '_renombrar_archivo_a_nuevo_cod'. Devuelve el nuevo COD.

    Como el número de versión es una sola secuencia por documento (ver
    generar_version_estado), este documento conserva SU PROPIO número:
    solo cambia la letra (p. ej. "A2" -> "O2"), nunca se le asigna un
    número nuevo. Aun así, por seguridad, si ese COD ya estuviera en uso
    por otro registro (no debería ocurrir con la numeración unificada) se
    prueba con el siguiente número libre para no romper la restricción
    UNIQUE de 'documentos.cod'.

    Además, la conexión se cierra siempre (éxito o error) y se revierte
    ante cualquier fallo, para no dejar la base de datos bloqueada.
    """
    letra_obsoleto = _letra_obsoleto()
    _letra_actual, numero_propio = _descomponer_estado(doc["estado"])
    conn = get_conn()
    try:
        numero = numero_propio or 1
        while True:
            estado_obsoleto = f"{letra_obsoleto}{numero}"
            cod_obsoleto = construir_codigo(
                doc["unidad"], doc["area"], doc["departamento"], doc["tipo_proyecto"],
                doc["proyecto"], doc["fase"], doc["disciplina"], doc["tipo_documento"],
                doc["anio"], doc["mes"], doc["secuencial"], estado_obsoleto,
            )
            choque = conn.execute(
                "SELECT 1 FROM documentos WHERE cod = ? AND id != ?",
                (cod_obsoleto, doc["id"]),
            ).fetchone()
            if choque is None:
                break
            numero += 1

        ruta_final = _renombrar_archivo_a_nuevo_cod(doc["ruta_archivo"], cod_obsoleto)

        conn.execute(
            "UPDATE documentos SET estado = ?, cod = ?, ruta_archivo = ? WHERE id = ?",
            (estado_obsoleto, cod_obsoleto, ruta_final, doc["id"]),
        )
        conn.commit()
        return cod_obsoleto
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def construir_codigo(unidad, area, departamento, tipo_proyecto, proyecto, fase,
                      disciplina, tipo_documento, anio, mes, secuencial, estado):
    """
    COD = UNIDAD-ÁREA-DEPARTAMENTO-TIPO_PROYECTO-PROYECTO-FASE-DISCIPLINA-
          TIPO_DOCUMENTO-AÑO-MES-SECUENCIAL-ESTADO
    Ejemplo: MAT-DPE-PRE-MUL-000-CI-GEN-INF-26-08-001-A1
    """
    return "-".join([
        unidad, area, departamento, tipo_proyecto, proyecto, fase, disciplina,
        tipo_documento, anio, mes, secuencial, estado,
    ])

# Documentos
def _validar_anio_mes(datos):
    """AÑO = 2 dígitos y MES = uno de los códigos de config.MESES. Sin esto
    un valor como "abc" o "13" terminaba dentro del COD sin ningún aviso."""
    anio = str(datos.get("anio", "")).strip()
    if not re.fullmatch(r"\d{2}", anio):
        raise ValueError(f"El AÑO debe tener exactamente 2 dígitos (ej. 26); se recibió '{anio}'.")
    mes = str(datos.get("mes", "")).strip()
    if mes not in {cod for cod, _nombre in MESES}:
        raise ValueError(f"MES no válido: '{mes}'.")
    datos["anio"], datos["mes"] = anio, mes


def _resolver_identidad(datos):
    """
    Devuelve las 11 partes que identifican al documento (8 campos + anio +
    mes + secuencial):
    - Si datos["version_de"] trae el COD de un documento ya registrado, son
      las de ese documento (nueva VERSIÓN: nada cambia salvo el ESTADO).
    - Si no, son las de un documento NUEVO: los datos dados y un secuencial
      nuevo (ver generar_secuencial).
    """
    version_de = (datos.get("version_de") or "").strip()
    if version_de:
        base = obtener_documento_por_cod(version_de)
        if base is None:
            raise ValueError(f"No existe el documento '{version_de}' para registrar una nueva versión.")
        return {k: base[k] for k in _CAMPOS_IDENTIDAD}

    datos = dict(datos)
    faltan = [k for k in _CAMPOS_GRUPO + ["anio", "mes"] if not str(datos.get(k, "")).strip()]
    if faltan:
        raise ValueError("Faltan datos: " + ", ".join(faltan) + ".")
    _validar_anio_mes(datos)
    ident = {k: datos[k] for k in _CAMPOS_GRUPO + ["anio", "mes"]}
    ident["secuencial"] = generar_secuencial(
        *[ident[k] for k in _CAMPOS_GRUPO], ident["anio"], ident["mes"])
    return ident


def _calcular_codigo(datos):
    """Devuelve (identidad, estado_final, cod) para los datos dados, sin
    escribir nada en la base."""
    if not str(datos.get("estado", "")).strip():
        raise ValueError("Falta el ESTADO.")
    ident = _resolver_identidad(datos)
    estado_final = generar_version_estado(
        *[ident[k] for k in _CAMPOS_IDENTIDAD], datos["estado"])
    cod = construir_codigo(*[ident[k] for k in _CAMPOS_IDENTIDAD], estado_final)
    # Con el número ligado al ciclo de aprobación, repetir una letra antes de
    # que llegue el aprobado (p. ej. dos "R" seguidas) produciría un COD ya usado.
    if obtener_documento_por_cod(cod) is not None:
        raise ValueError(
            f"El código {cod} ya existe: este documento ya tiene una versión con ese "
            f"ESTADO en el ciclo actual (el número solo cambia después de un Aprobado)."
        )
    return ident, estado_final, cod


def previsualizar_codigo(datos):
    """
    Lo que se generaría al registrar, sin escribir nada. Sirve a las
    interfaces para mostrar el COD antes de confirmar. 'datos' necesita solo
    los 8 campos, anio, mes y estado (letra), o bien 'version_de' + estado.
    Devuelve {"secuencial", "estado", "cod", "es_nueva_version"}; lanza
    ValueError si faltan datos o son inválidos.
    """
    ident, estado_final, cod = _calcular_codigo(datos)
    return {"secuencial": ident["secuencial"], "estado": estado_final, "cod": cod,
            "es_nueva_version": bool((datos.get("version_de") or "").strip())}


def registrar_documento(datos, requiere_metadatos=True):
    """
    datos: dict con las llaves unidad, area, departamento, tipo_proyecto,
    proyecto, fase, disciplina, tipo_documento, anio, mes, estado,
    clasificacion, tipo_ai, solicitante, fecha, observacion, ruta_archivo,
    nombre_original.
    'estado' debe venir como la LETRA elegida del catálogo (p. ej. "A"),
    sin número: el número del ciclo de aprobación se calcula aquí mismo (ver
    generar_version_estado) y NUNCA lo decide quien llama a esta función,
    igual que ocurre con el secuencial.
    Documento NUEVO (sin 'version_de'): asigna un secuencial nuevo (ver
    generar_secuencial). NUEVA VERSIÓN: poner en datos["version_de"] el COD
    de cualquier registro del documento; entonces se heredan sus 11 partes
    (8 campos, año, mes y secuencial) y lo que venga en datos para esos
    campos se ignora. En ambos casos se calcula la versión de ESTADO y se
    construye el COD. Lanza ValueError si los datos no son válidos o el COD
    ya existe.

    'requiere_metadatos' controla si clasificación, tipo AI, solicitante y
    fecha son obligatorios. Con False (usado por registrar_solo_codigo) no
    forman parte del COD, así que se guardan vacíos si no vienen: solo se
    exigen los campos que sí componen el código.

    Además, si el registro queda con ESTADO "Aprobado", la versión anterior
    del MISMO documento (mismas 11 partes) que también esté "Aprobada" pasa
    automáticamente a "Obsoleto" (se actualiza su ESTADO y su COD).
    """
    datos = dict(datos)
    if requiere_metadatos:
        for llave in ("clasificacion", "tipo_ai", "solicitante", "fecha"):
            if not str(datos.get(llave, "")).strip():
                raise ValueError(f"Falta el dato '{llave}'.")
    else:
        for llave in ("clasificacion", "tipo_ai", "solicitante", "fecha", "observacion"):
            datos.setdefault(llave, "")
    datos.setdefault("ruta_archivo", "")
    ident, estado_final, cod = _calcular_codigo(datos)
    datos.update(ident)
    secuencial = ident["secuencial"]

    # Documentos "Aprobados" previos del mismo documento (a obsoletar).
    letra_nueva, _ = _descomponer_estado(estado_final)
    letra_aprobado = _letra_aprobado()
    anteriores_aprobados = []
    if letra_nueva == letra_aprobado:
        anteriores_aprobados = _buscar_aprobados_mismo_documento(
            datos["unidad"], datos["area"], datos["departamento"], datos["tipo_proyecto"],
            datos["proyecto"], datos["fase"], datos["disciplina"], datos["tipo_documento"],
            datos["anio"], datos["mes"], secuencial, letra_aprobado,
        )

    # Si el aprobado anterior tiene EXACTAMENTE el mismo COD que el nuevo
    # (mismo grupo, año y mes: ambos serían "...-001-A1"), hay que
    # obsoletarlo ANTES de insertar; si no, el INSERT falla por
    # 'UNIQUE constraint failed: documentos.cod'.
    for doc_previo in [d for d in anteriores_aprobados if d["cod"] == cod]:
        try:
            _marcar_documento_como_obsoleto(doc_previo)
        except Exception as e:
            raise ValueError(
                f"No se pudo marcar como obsoleto el documento anterior con el mismo "
                f"código ({doc_previo['cod']}): {e}"
            ) from e

    conn = get_conn()
    try:
        cur = conn.execute(
            """
            INSERT INTO documentos (
                unidad, area, departamento, tipo_proyecto, proyecto, fase, disciplina,
                tipo_documento, anio, mes, secuencial, estado, cod, clasificacion,
                tipo_ai, solicitante, fecha, observacion, ruta_archivo, nombre_original,
                fecha_registro
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                datos["unidad"], datos["area"], datos["departamento"], datos["tipo_proyecto"],
                datos["proyecto"], datos["fase"], datos["disciplina"], datos["tipo_documento"],
                datos["anio"], datos["mes"], secuencial, estado_final, cod,
                datos["clasificacion"], datos["tipo_ai"], datos["solicitante"], datos["fecha"],
                datos.get("observacion", ""), datos["ruta_archivo"], datos.get("nombre_original", ""),
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ),
        )
        conn.commit()
    except sqlite3.IntegrityError as e:
        raise ValueError(f"No se pudo registrar (código duplicado: {cod}). Detalle: {e}") from e
    finally:
        conn.close()

    # Resto de aprobados anteriores (los de otro AÑO/MES, cuyo COD no chocaba).
    for doc_previo in [d for d in anteriores_aprobados if d["cod"] != cod]:
        try:
            _marcar_documento_como_obsoleto(doc_previo)
        except Exception as e:
            # El documento nuevo ya se registró correctamente; un
            # problema al marcar como obsoleto una versión anterior
            # no debe hacer fallar todo el registro.
            warnings.warn(
                f"No se pudo marcar como obsoleto el documento anterior "
                f"(id={doc_previo.get('id')}, cod={doc_previo.get('cod')}): {e}"
            )

    return cod


def _borrar_silencioso(ruta):
    try:
        if ruta and os.path.isfile(ruta):
            os.remove(ruta)
    except OSError:
        pass


def _actualizar_ruta_archivo(cod, ruta):
    conn = get_conn()
    try:
        conn.execute("UPDATE documentos SET ruta_archivo = ? WHERE cod = ?", (ruta, cod))
        conn.commit()
    finally:
        conn.close()


def registrar_documento_con_archivo(datos, ruta_origen, carpeta_destino):
    """
    Incorpora el archivo al repositorio Y lo registra en la base, de forma
    segura. 'datos' es el mismo dict de registrar_documento pero SIN
    'ruta_archivo' (se calcula aquí a partir del COD).

    Por qué existe (en vez de copiar el archivo y luego llamar a
    registrar_documento, como se hacía antes en main.py y gui.py):
    - Copiar directo al nombre final podía SOBRESCRIBIR el archivo de otro
      documento ya registrado con el mismo COD (p. ej. dos "Aprobado" del
      mismo documento en el mismo mes) y, si el registro fallaba, el
      código llamaba a os.remove() sobre esa ruta, borrando el archivo del
      documento anterior mientras la base seguía apuntando a él.
    - Ahora el archivo se escribe primero en un nombre TEMPORAL; solo tras
      registrar en la base (y tras renombrar, si corresponde, el archivo del
      aprobado anterior a su nuevo COD obsoleto) se mueve al nombre final.
      Si algo falla, solo se borra el temporal.

    Devuelve un dict: {"cod", "ruta_archivo", "titulo_pdf_actualizado"
    (True/False, o None si no es PDF), "aviso" (str o None)}.
    Lanza ValueError (datos inválidos / COD duplicado / archivo ajeno en
    el destino) u OSError (no se pudo escribir el archivo).
    """
    _ident, _est, cod = _calcular_codigo(datos)

    extension = os.path.splitext(ruta_origen)[1]
    os.makedirs(carpeta_destino, exist_ok=True)
    destino = os.path.join(carpeta_destino, f"{cod}{extension}")
    temporal = os.path.join(carpeta_destino, f"{cod}.tmp{extension}")

    # Un archivo en el destino que NO pertenece a ningún documento
    # registrado con ese COD no se debe pisar.
    if os.path.exists(destino):
        previo = obtener_documento_por_cod(cod)
        if previo is None or os.path.abspath(previo["ruta_archivo"]) != os.path.abspath(destino):
            raise ValueError(
                f"Ya existe en la carpeta destino un archivo llamado '{os.path.basename(destino)}' "
                f"que no corresponde a ningún documento registrado. Muévalo o elija otra carpeta destino."
            )

    titulo_actualizado = None
    try:
        if pdf_metadata.es_pdf(ruta_origen):
            try:
                pdf_metadata.escribir_pdf_con_titulo(ruta_origen, temporal, cod)
                titulo_actualizado = True
            except pdf_metadata.PdfMetadataError:
                titulo_actualizado = False
                shutil.copy2(ruta_origen, temporal)
        else:
            shutil.copy2(ruta_origen, temporal)
    except OSError:
        _borrar_silencioso(temporal)
        raise

    try:
        cod_final = registrar_documento(dict(datos, ruta_archivo=destino))
    except Exception:
        _borrar_silencioso(temporal)
        raise

    aviso = None
    ruta_final = destino
    try:
        if os.path.exists(destino):
            # No debería pasar (el aprobado anterior ya se renombró); si pasa
            # (p. ej. no se pudo renombrar por permisos), NO se pisa nada.
            raise FileExistsError(f"'{destino}' sigue ocupado")
        os.replace(temporal, destino)
    except OSError as e:
        ruta_final = temporal
        _actualizar_ruta_archivo(cod_final, temporal)
        aviso = (f"El documento se registró, pero el archivo quedó guardado como "
                 f"'{os.path.basename(temporal)}' porque no se pudo usar el nombre definitivo ({e}).")

    return {"cod": cod_final, "ruta_archivo": ruta_final,
            "titulo_pdf_actualizado": titulo_actualizado, "aviso": aviso}


def registrar_solo_codigo(datos):
    """
    Genera y registra el COD en la base SIN incorporar ningún archivo al
    repositorio (no copia ni mueve nada). Sirve para reservar/generar un
    código de forma manual, por ejemplo para un documento físico o uno
    que se incorporará más adelante. 'ruta_archivo' queda vacío ("") en
    el registro; se puede completar después llamando a
    _actualizar_ruta_archivo si el archivo se agrega más tarde.

    'datos' solo necesita los campos que componen el código: unidad,
    area, departamento, tipo_proyecto, proyecto, fase, disciplina,
    tipo_documento, anio, mes, estado (o 'version_de'). Clasificación,
    tipo AI, solicitante y fecha no son obligatorios aquí porque no
    forman parte del COD; si no vienen, se guardan vacíos.

    Devuelve el COD generado (str). Lanza ValueError si los datos no son
    válidos o el COD ya existe.
    """
    return registrar_documento(dict(datos, ruta_archivo="", nombre_original=""), requiere_metadatos=False)


def listar_documentos(filtro_texto=None):
    conn = get_conn()
    if filtro_texto:
        like = f"%{filtro_texto}%"
        filas = conn.execute(
            """
            SELECT * FROM documentos
            WHERE cod LIKE ? OR observacion LIKE ? OR solicitante LIKE ?
            ORDER BY id
            """,
            (like, like, like),
        ).fetchall()
    else:
        filas = conn.execute("SELECT * FROM documentos ORDER BY id").fetchall()
    conn.close()
    return [dict(f) for f in filas]


def obtener_documento_por_cod(cod):
    conn = get_conn()
    fila = conn.execute("SELECT * FROM documentos WHERE cod = ?", (cod,)).fetchone()
    conn.close()
    return dict(fila) if fila else None


def listar_documentos_base(filtro_texto=None):
    """
    Un registro por DOCUMENTO (identidad = las 11 partes del COD, sin
    ESTADO): el último registrado de cada uno, con la llave extra
    'cod_base'. Sirve para elegir "de qué documento es esta nueva versión".
    Los más recientes primero. 'filtro_texto' busca (sin distinguir
    mayúsculas) en el COD base, la observación y el solicitante.
    """
    ultimo = {}
    for doc in listar_documentos():  # ordenados por id: el último de cada clave gana
        ultimo[tuple(doc[k] for k in _CAMPOS_IDENTIDAD)] = doc
    docs = list(ultimo.values())
    for doc in docs:
        doc["cod_base"] = "-".join(doc[k] for k in _CAMPOS_IDENTIDAD)
    if filtro_texto:
        f = filtro_texto.strip().casefold()
        docs = [d for d in docs if f in " ".join(
            (d["cod_base"], d.get("observacion") or "", d.get("solicitante") or "")).casefold()]
    docs.sort(key=lambda d: d["id"], reverse=True)
    return docs


def obtener_documento_base(cod_base):
    """Último registro del documento cuyo COD sin ESTADO es 'cod_base'
    (11 partes unidas por guion), o None si no existe."""
    cod_base = (cod_base or "").strip().upper()
    if not cod_base:
        return None
    for doc in listar_documentos_base():
        if doc["cod_base"].upper() == cod_base:
            return doc
    return None


def eliminar_documento(cod):
    """
    Elimina el registro del documento con este COD de la base de datos.
    Devuelve la 'ruta_archivo' que tenía guardada (o None si el COD no
    existía), para que el llamador decida si también borra el archivo
    físico del repositorio y regenera la matriz Excel (esta función solo
    toca la base de datos, nunca el disco).
    """
    conn = get_conn()
    fila = conn.execute("SELECT ruta_archivo FROM documentos WHERE cod = ?", (cod,)).fetchone()
    if fila is None:
        conn.close()
        return None
    conn.execute("DELETE FROM documentos WHERE cod = ?", (cod,))
    conn.commit()
    conn.close()
    return fila["ruta_archivo"]
