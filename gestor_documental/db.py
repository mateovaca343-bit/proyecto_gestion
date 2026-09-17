# -*- coding: utf-8 -*-
"""
Capa de datos del Sistema de Gestión Documental.

Contiene:
- Inicialización y siembra de la base SQLite (catálogos + documentos).
- Funciones de catálogo (listar / agregar valores permitidos).
- Cálculo del secuencial automático.
- Construcción del código documental (COD).
- Registro, búsqueda y listado de documentos.

Regla de secuencial (confirmada por el usuario):
El secuencial identifica al grupo documental (UNIDAD+ÁREA+DEPARTAMENTO+
TIPO DE PROYECTO+PROYECTO+FASE+DISCIPLINA+TIPO DOCUMENTO+AÑO), no a cada
registro. Si el grupo ya existe en la base de datos, el secuencial se
reutiliza tal cual (no cambia); solo se asigna un secuencial nuevo cuando
la combinación de datos del grupo es distinta a cualquiera ya registrada.
Cada nueva revisión/ESTADO (A1, A2, B1...) de un mismo grupo comparte,
por lo tanto, el mismo secuencial y solo cambia el ESTADO en el COD.
"""

import re
import sqlite3
from datetime import datetime

from config import DB_PATH, CATALOGOS_SEMILLA, CAMPOS_CODIGO, CAMPOS_AGRUPACION_SECUENCIAL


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
                [(tipo, c, n) for c, n in valores],
            )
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


def agregar_valor_catalogo(tipo, codigo, nombre):
    codigo = codigo.strip().upper()
    conn = get_conn()
    try:
        conn.execute(
            "INSERT INTO catalogos (tipo, codigo, nombre) VALUES (?, ?, ?)",
            (tipo, codigo, nombre.strip()),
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
    if tipo == "estado":
        fila = conn.execute(
            "SELECT COUNT(*) AS n FROM documentos WHERE estado LIKE ?", (f"{codigo}%",)
        ).fetchone()
    else:
        fila = conn.execute(
            f"SELECT COUNT(*) AS n FROM documentos WHERE {tipo} = ?", (codigo,)
        ).fetchone()
    conn.close()
    return fila["n"]


# Secuencial y código
def generar_secuencial(unidad, area, departamento, tipo_proyecto, proyecto, fase,
                        disciplina, tipo_documento, anio):
    """
    Secuencial (3 dígitos: 001, 002, ...) del grupo UNIDAD+ÁREA+
    DEPARTAMENTO+TIPO DE PROYECTO+PROYECTO+FASE+DISCIPLINA+TIPO DOCUMENTO+
    AÑO.

    El secuencial identifica al GRUPO, no a cada registro individual:
    - Si ya existe algún documento registrado con exactamente esta misma
      combinación de los 9 campos, se reutiliza su mismo secuencial (no
      cambia aunque se registre una nueva revisión/ESTADO del mismo
      documento).
    - Si es la primera vez que se registra esta combinación, se asigna
      el siguiente secuencial disponible para ese grupo.

    En otras palabras: el secuencial solo cambia cuando cambian los
    datos del grupo (combinación distinta a cualquier grupo ya
    registrado); si los datos son los mismos, se mantiene.
    """
    conn = get_conn()
    fila_existente = conn.execute(
        """
        SELECT secuencial
        FROM documentos
        WHERE unidad=? AND area=? AND departamento=? AND tipo_proyecto=? AND proyecto=?
          AND fase=? AND disciplina=? AND tipo_documento=? AND anio=?
        ORDER BY id ASC LIMIT 1
        """,
        (unidad, area, departamento, tipo_proyecto, proyecto, fase, disciplina,
         tipo_documento, anio),
    ).fetchone()

    if fila_existente is not None:
        conn.close()
        return fila_existente["secuencial"]

    fila_max = conn.execute(
        """
        SELECT MAX(CAST(secuencial AS INTEGER)) AS max_sec
        FROM documentos
        WHERE unidad=? AND area=? AND departamento=? AND tipo_proyecto=? AND proyecto=?
          AND fase=? AND disciplina=? AND tipo_documento=? AND anio=?
        """,
        (unidad, area, departamento, tipo_proyecto, proyecto, fase, disciplina,
         tipo_documento, anio),
    ).fetchone()
    conn.close()
    actual = fila_max["max_sec"] or 0
    return f"{actual + 1:03d}"


def _descomponer_estado(estado_valor):
    """Separa un ESTADO guardado (p. ej. 'A2') en (letra, número).
    Si no trae número (o el valor está vacío/no reconocido), el número
    se considera 0."""
    m = re.fullmatch(r"([A-Za-z]+)(\d+)", (estado_valor or "").strip())
    if not m:
        return (estado_valor or "").strip().upper(), 0
    return m.group(1).upper(), int(m.group(2))


def generar_version_estado(unidad, area, departamento, tipo_proyecto, proyecto, fase,
                            disciplina, tipo_documento, anio, estado_letra):
    """
    Calcula el ESTADO final (letra + número de versión) para un nuevo
    registro dentro de su grupo documental (mismo grupo que usa el
    secuencial: UNIDAD+ÁREA+DEPARTAMENTO+TIPO DE PROYECTO+PROYECTO+FASE+
    DISCIPLINA+TIPO DOCUMENTO+AÑO).

    El número de versión es independiente del SECUENCIAL:
    - Se compara la letra de ESTADO del último documento registrado en
      ese grupo con la letra nueva.
    - Si es la MISMA letra, el número continúa (se incrementa en 1).
    - Si es una letra DISTINTA (o no hay documentos previos en el
      grupo), el número se reinicia a 1.

    Ejemplo: A1 -> A2 -> A3 (mismo estado, se acumula) ; luego si cambia
    a "R" -> R1 (nueva letra, reinicia); si vuelve a "A" -> A1 (para esa
    letra también se reinicia, porque lo último registrado no era "A").
    """
    estado_letra = (estado_letra or "").strip().upper()

    conn = get_conn()
    fila = conn.execute(
        """
        SELECT estado FROM documentos
        WHERE unidad=? AND area=? AND departamento=? AND tipo_proyecto=? AND proyecto=?
          AND fase=? AND disciplina=? AND tipo_documento=? AND anio=?
        ORDER BY id DESC LIMIT 1
        """,
        (unidad, area, departamento, tipo_proyecto, proyecto, fase, disciplina,
         tipo_documento, anio),
    ).fetchone()
    conn.close()

    if fila is None:
        return f"{estado_letra}1"

    letra_anterior, numero_anterior = _descomponer_estado(fila["estado"])
    numero = numero_anterior + 1 if letra_anterior == estado_letra else 1
    return f"{estado_letra}{numero}"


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
def registrar_documento(datos):
    """
    datos: dict con las llaves unidad, area, departamento, tipo_proyecto,
    proyecto, fase, disciplina, tipo_documento, anio, mes, estado,
    clasificacion, tipo_ai, solicitante, fecha, observacion, ruta_archivo,
    nombre_original.
    'estado' debe venir como la LETRA elegida del catálogo (p. ej. "A"),
    sin número: el número de versión se calcula aquí mismo (ver
    generar_version_estado) y NUNCA lo decide quien llama a esta función,
    igual que ocurre con el secuencial.
    Genera el secuencial (siempre nuevo), calcula la versión de ESTADO y
    construye el COD automáticamente.
    """
    secuencial = generar_secuencial(
        datos["unidad"], datos["area"], datos["departamento"], datos["tipo_proyecto"],
        datos["proyecto"], datos["fase"], datos["disciplina"], datos["tipo_documento"],
        datos["anio"],
    )

    estado_final = generar_version_estado(
        datos["unidad"], datos["area"], datos["departamento"], datos["tipo_proyecto"],
        datos["proyecto"], datos["fase"], datos["disciplina"], datos["tipo_documento"],
        datos["anio"], datos["estado"],
    )

    cod = construir_codigo(
        datos["unidad"], datos["area"], datos["departamento"], datos["tipo_proyecto"],
        datos["proyecto"], datos["fase"], datos["disciplina"], datos["tipo_documento"],
        datos["anio"], datos["mes"], secuencial, estado_final,
    )

    conn = get_conn()
    try:
        conn.execute(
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
        return cod
    except sqlite3.IntegrityError as e:
        raise ValueError(f"No se pudo registrar (código duplicado: {cod}). Detalle: {e}")
    finally:
        conn.close()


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
