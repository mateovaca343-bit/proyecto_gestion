# -*- coding: utf-8 -*-
"""
Guarda/recupera preferencias del usuario que deben recordarse entre
sesiones (consola o interfaz gráfica), persistidas en un pequeño archivo
JSON junto al programa:

- 'carpeta_destino': dónde se guardan los archivos ya codificados (los
  que se renombran con su COD).
- 'carpeta_excel': en qué carpeta se guarda/actualiza la matriz Excel
  (matriz_documental.xlsx). Si no se ha elegido ninguna, o la elegida ya
  no existe (se movió/borró el disco externo, etc.), se usa la carpeta
  por defecto del proyecto (junto a config.EXCEL_PATH).

Si no hay ninguna carpeta guardada para alguna de las dos preferencias,
o la que estaba guardada ya no existe, se usa el valor por defecto
correspondiente (STORAGE_DIR / carpeta de config.EXCEL_PATH).
"""

import json
import os

from config import BASE_DIR, STORAGE_DIR, EXCEL_PATH

RUTA_AJUSTES = os.path.join(BASE_DIR, "ajustes_usuario.json")
NOMBRE_ARCHIVO_EXCEL = os.path.basename(EXCEL_PATH)

def _cargar_datos():
    if os.path.isfile(RUTA_AJUSTES):
        try:
            with open(RUTA_AJUSTES, "r", encoding="utf-8") as f:
                datos = json.load(f)
            # Un JSON válido que no sea un objeto (p. ej. una lista) hacía
            # fallar después con AttributeError en '.get'.
            if isinstance(datos, dict):
                return datos
        except (json.JSONDecodeError, OSError):
            pass
    return {}

def _guardar_dato(clave, valor):
    datos = _cargar_datos()
    datos[clave] = valor
    try:
        with open(RUTA_AJUSTES, "w", encoding="utf-8") as f:
            json.dump(datos, f, ensure_ascii=False, indent=2)
        return True
    except OSError:
        return False

# Carpeta destino de los archivos codificados
def cargar_carpeta_destino():
    carpeta = _cargar_datos().get("carpeta_destino")
    if carpeta and os.path.isdir(carpeta):
        return carpeta
    return STORAGE_DIR

def guardar_carpeta_destino(carpeta):
    return _guardar_dato("carpeta_destino", carpeta)

# Carpeta donde se guarda la matriz Excel
def cargar_ruta_excel():
    """Devuelve la ruta completa (carpeta + 'matriz_documental.xlsx')
    donde debe guardarse/actualizarse la matriz. Si el usuario eligió una
    carpeta y esta sigue existiendo, se usa esa; si no, se usa la carpeta
    por defecto del proyecto (config.EXCEL_PATH)."""
    carpeta = _cargar_datos().get("carpeta_excel")
    if carpeta and os.path.isdir(carpeta):
        return os.path.join(carpeta, NOMBRE_ARCHIVO_EXCEL)
    return EXCEL_PATH

def cargar_carpeta_excel():
    """Igual que cargar_ruta_excel() pero devuelve solo la carpeta (útil
    para mostrarla en la interfaz o como initialdir de un selector)."""
    return os.path.dirname(cargar_ruta_excel())

def guardar_carpeta_excel(carpeta):
    return _guardar_dato("carpeta_excel", carpeta)

# Archivo de la matriz de activos de información (Excel de 2 hojas)
NOMBRE_MATRIZ_ACTIVOS = "Matriz_Activos_Informacion.xlsx"


def cargar_ruta_activos():
    """Ruta del Excel de la matriz de activos. Si el usuario eligió uno y su
    carpeta sigue existiendo se usa ese; si no, el archivo por defecto junto
    al programa."""
    ruta = _cargar_datos().get("ruta_matriz_activos")
    if ruta and os.path.isdir(os.path.dirname(ruta)):
        return ruta
    return os.path.join(BASE_DIR, NOMBRE_MATRIZ_ACTIVOS)


def guardar_ruta_activos(ruta):
    return _guardar_dato("ruta_matriz_activos", ruta)
