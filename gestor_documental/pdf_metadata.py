# -*- coding: utf-8 -*-
"""
Extracción automática de metadatos de archivos PDF.

Se usa para pre-llenar (sugerir) campos del formulario de registro a
partir de la información que el propio archivo ya trae en sus
propiedades: título, autor, asunto, palabras clave y fecha de creación.
El usuario SIEMPRE puede aceptar la sugerencia o corregirla; el sistema
nunca completa un campo del catálogo sin que el usuario confirme.
"""

from datetime import datetime

try:
    from pypdf import PdfReader, PdfWriter
    PYPDF_DISPONIBLE = True
except ImportError:
    PYPDF_DISPONIBLE = False


class PdfMetadataError(Exception):
    """Se lanza cuando no fue posible leer/escribir metadatos de un PDF
    (archivo cifrado, corrupto, o pypdf no disponible)."""
    pass


def es_pdf(ruta_archivo):
    return ruta_archivo.lower().endswith(".pdf")


def extraer_metadatos_pdf(ruta_archivo):
    """
    Devuelve un dict con lo que se pudo leer del PDF. Cualquier campo no
    disponible en el archivo queda como None; nunca lanza excepción hacia
    afuera (un PDF dañado, cifrado o sin metadatos simplemente da valores
    vacíos, para no interrumpir el registro manual).

    Claves devueltas:
        titulo, autor, asunto, palabras_clave  (texto o None)
        fecha_creacion                          (datetime o None)
        num_paginas                             (int o None)
        texto_muestra                           (primeros ~500 caracteres
                                                   de la página 1, o "")
    """
    resultado = {
        "titulo": None, "autor": None, "asunto": None, "palabras_clave": None,
        "fecha_creacion": None, "num_paginas": None, "texto_muestra": "",
    }

    if not PYPDF_DISPONIBLE or not es_pdf(ruta_archivo):
        return resultado

    try:
        reader = PdfReader(ruta_archivo)

        if reader.is_encrypted and not _desencriptar_sin_clave(reader):
            return resultado  # cifrado con contraseña: no se puede leer

        resultado["num_paginas"] = len(reader.pages)

        meta = reader.metadata
        if meta:
            resultado["titulo"] = _limpiar(meta.title)
            resultado["autor"] = _limpiar(meta.author)
            resultado["asunto"] = _limpiar(meta.subject)
            resultado["palabras_clave"] = _limpiar(meta.get("/Keywords"))
            try:
                if meta.creation_date:
                    # normalizar a datetime "naive" (sin zona horaria) para
                    # poder compararlo/formatearlo igual que el resto del sistema
                    resultado["fecha_creacion"] = meta.creation_date.replace(tzinfo=None)
            except Exception:
                pass  # fecha mal formada en el PDF: se ignora solo ese dato

        if reader.pages:
            try:
                texto = reader.pages[0].extract_text() or ""
                resultado["texto_muestra"] = texto.strip()[:500]
            except Exception:
                pass

    except Exception:
        # PDF corrupto, cifrado sin poder abrirse, u otro problema de
        # lectura: se devuelve lo que se haya podido recuperar hasta aquí.
        pass

    return resultado


def _desencriptar_sin_clave(reader):
    """Intenta abrir un PDF cifrado con contraseña vacía (los que solo tienen
    restricciones de permisos, sin contraseña real de apertura). Devuelve
    True si quedó legible. pypdf NO lanza excepción con una clave incorrecta:
    devuelve 0 (NOT_DECRYPTED); por eso hay que revisar el resultado (antes
    se continuaba y fallaba después con "File has not been decrypted")."""
    try:
        return bool(reader.decrypt(""))
    except Exception:
        return False


def _limpiar(valor):
    if valor is None:
        return None
    valor = str(valor).strip()
    return valor or None


def texto_para_busqueda_de_tipo(metadatos, nombre_archivo):
    """
    Concatena todas las fuentes de texto disponibles (nombre de archivo +
    título + asunto + palabras clave + muestra del contenido) en minúsculas,
    para usarlas en la heurística que sugiere el TIPO DOCUMENTO.
    """
    partes = [
        nombre_archivo or "",
        metadatos.get("titulo") or "",
        metadatos.get("asunto") or "",
        metadatos.get("palabras_clave") or "",
        metadatos.get("texto_muestra") or "",
    ]
    return " ".join(partes).lower()


def escribir_pdf_con_titulo(ruta_origen, ruta_destino, codigo):
    """
    Genera una copia del PDF en 'ruta_destino' con la propiedad interna
    "Título" (metadato /Title, visible en "Propiedades del documento" de
    cualquier lector de PDF) reemplazada por el COD generado.

    El título original (si lo tenía) se descarta por completo: el
    metadato /Title queda únicamente como el COD, sin concatenar nada.
    El resto de los metadatos originales (Autor, Asunto, Palabras clave,
    Fecha de creación, etc.) se conservan sin cambios.

    Lanza PdfMetadataError si el archivo no se puede procesar (cifrado
    sin poder abrirse, corrupto, o pypdf no está instalado) — en ese
    caso el llamador debe decidir un respaldo (p. ej. copiar el archivo
    tal cual, sin modificar metadatos).
    """
    if not PYPDF_DISPONIBLE:
        raise PdfMetadataError("La librería 'pypdf' no está instalada.")

    try:
        reader = PdfReader(ruta_origen)

        if reader.is_encrypted and not _desencriptar_sin_clave(reader):
            raise PdfMetadataError("El PDF está protegido con contraseña y no se puede modificar.")

        # Se clona el documento completo (no solo las páginas) para conservar
        # marcadores/índice, campos de formulario, adjuntos y destinos con
        # nombre. Copiar página por página los descartaba.
        try:
            writer = PdfWriter(clone_from=reader)
        except TypeError:  # versiones antiguas de pypdf sin 'clone_from'
            writer = PdfWriter()
            for pagina in reader.pages:
                writer.add_page(pagina)

        metadatos_nuevos = dict(reader.metadata or {})
        # El título anterior se descarta por completo: el metadato /Title
        # queda únicamente con el COD nuevo.
        metadatos_nuevos["/Title"] = codigo

        writer.add_metadata(metadatos_nuevos)

        with open(ruta_destino, "wb") as f:
            writer.write(f)

    except PdfMetadataError:
        raise
    except Exception as e:
        raise PdfMetadataError(f"No se pudo reescribir el PDF: {e}")


def es_docx(ruta_archivo):
    return ruta_archivo.lower().endswith(".docx")
