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

Regla de obsolescencia automática (confirmada por el usuario):
Un "mismo documento" se identifica por UNIDAD+ÁREA+DEPARTAMENTO+TIPO DE
PROYECTO+PROYECTO+FASE+DISCIPLINA+TIPO DOCUMENTO, SIN importar el AÑO ni
el MES (a diferencia del grupo del secuencial, que sí incluye el AÑO).
Al registrar un nuevo documento con ESTADO "Aprobado", si ya existe otro
documento distinto con esos mismos campos y también en ESTADO
"Aprobado" (sin importar su AÑO/MES/SECUENCIAL), ese documento anterior
cambia automáticamente a ESTADO "Obsoleto" (p. ej. de "A1" a "O1"), y su
COD se regenera para reflejarlo. El documento nuevo conserva su propio
ESTADO "Aprobado" sin cambios.
"""

import os
import re
import shutil
import sqlite3
import warnings
from datetime import datetime

import pdf_metadata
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
                        disciplina, tipo_documento, anio, mes=None):
    """
    Secuencial (3 dígitos: 001, 002, ...) del grupo UNIDAD+ÁREA+
    DEPARTAMENTO+TIPO DE PROYECTO+PROYECTO+FASE+DISCIPLINA+TIPO DOCUMENTO+
    AÑO.

    'mes' se acepta como parámetro opcional solo por compatibilidad con
    llamadas que lo incluyan (p. ej. desde la vista previa del COD en la
    interfaz); no participa en el cálculo, ya que el grupo del secuencial
    no incluye el mes.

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

    Caso especial — "Aprobado": este ESTADO nunca acumula número de
    versión, siempre es "<letra>1" (p. ej. "A1"), sin importar cuántas
    veces se haya usado antes en este grupo. La versión anterior que
    estuviera "Aprobada" pasa a "Obsoleta" automáticamente (ver
    'registrar_documento' / '_marcar_documento_como_obsoleto'), así que
    nunca debería coexistir con la nueva bajo el mismo número de letra.

    Para cualquier otra letra de ESTADO, el número de versión es
    independiente del SECUENCIAL:
    - Se compara la letra de ESTADO del último documento registrado en
      ese grupo con la letra nueva.
    - Si es la MISMA letra, el número continúa (se incrementa en 1).
    - Si es una letra DISTINTA (o no hay documentos previos en el
      grupo), el número se reinicia a 1.

    Ejemplo: R1 -> R2 -> R3 (mismo estado, se acumula) ; luego si cambia
    a "A" -> siempre A1 (nunca A2, A3...); si vuelve a "R" -> R1 (para
    esa letra también se reinicia, porque lo último registrado no era
    "R").
    """
    estado_letra = (estado_letra or "").strip().upper()

    if estado_letra == _letra_aprobado():
        return f"{estado_letra}1"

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
                                       fase, disciplina, tipo_documento, letra_aprobado,
                                       excluir_id=None):
    """
    Busca documentos ya registrados que representan el MISMO documento
    (misma combinación de UNIDAD+ÁREA+DEPARTAMENTO+TIPO DE PROYECTO+
    PROYECTO+FASE+DISCIPLINA+TIPO DOCUMENTO, sin importar AÑO ni MES) y
    cuyo ESTADO actual corresponde a la letra de "Aprobado". Se usa para
    ubicar la(s) versión(es) vigente(s) que deben pasar a "Obsoleto" al
    registrar una nueva versión aprobada. 'excluir_id' permite dejar
    fuera de la búsqueda el propio documento recién insertado.
    Devuelve una lista de dicts (filas de 'documentos').
    """
    conn = get_conn()
    filas = conn.execute(
        """
        SELECT * FROM documentos
        WHERE unidad=? AND area=? AND departamento=? AND tipo_proyecto=? AND proyecto=?
          AND fase=? AND disciplina=? AND tipo_documento=?
        """,
        (unidad, area, departamento, tipo_proyecto, proyecto, fase, disciplina, tipo_documento),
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

    El número de versión de "Obsoleto" (O1, O2, ...) se calcula
    probando secuencialmente hasta encontrar uno cuyo COD resultante no
    choque con ningún COD ya existente en la base (en vez de basarse
    solo en el último registro del grupo, que puede repetirse si ya
    hay más de un documento pasando a obsoleto). Esto evita el error
    'UNIQUE constraint failed: documentos.cod'.

    Además, la conexión se cierra siempre (éxito o error) y se revierte
    ante cualquier fallo, para no dejar la base de datos bloqueada.
    """
    letra_obsoleto = _letra_obsoleto()
    conn = get_conn()
    try:
        numero = 1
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

    Además, si el nuevo documento queda con ESTADO "Aprobado", cualquier
    otro documento ya registrado que sea el MISMO documento (mismos
    UNIDAD+ÁREA+DEPARTAMENTO+TIPO DE PROYECTO+PROYECTO+FASE+DISCIPLINA+
    TIPO DOCUMENTO, sin importar AÑO ni MES) y que también esté
    "Aprobado" pasa automáticamente a "Obsoleto" (se actualiza su ESTADO
    y su COD en la base de datos).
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
        nuevo_id = cur.lastrowid
    except sqlite3.IntegrityError as e:
        raise ValueError(f"No se pudo registrar (código duplicado: {cod}). Detalle: {e}")
    finally:
        conn.close()

    # Si el nuevo documento quedó "Aprobado", cualquier versión previa del
    # MISMO documento (mismos campos, sin importar AÑO/MES) que también
    # esté "Aprobada" pasa automáticamente a "Obsoleto".
    letra_nueva, _ = _descomponer_estado(estado_final)
    letra_aprobado = _letra_aprobado()
    if letra_nueva == letra_aprobado:
        anteriores_aprobados = _buscar_aprobados_mismo_documento(
            datos["unidad"], datos["area"], datos["departamento"], datos["tipo_proyecto"],
            datos["proyecto"], datos["fase"], datos["disciplina"], datos["tipo_documento"],
            letra_aprobado, excluir_id=nuevo_id,
        )
        for doc_previo in anteriores_aprobados:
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
