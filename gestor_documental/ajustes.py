# -*- coding: utf-8 -*-
"""
Guarda/recupera la última carpeta de destino que el usuario eligió para
almacenar los archivos ya codificados (los que se guardan con su COD
como nombre). Se persiste en un pequeño archivo JSON junto al programa,
para que la próxima vez que se abra (consola o interfaz gráfica) se
recuerde la última carpeta usada.

Si no hay ninguna carpeta guardada, o la que estaba guardada ya no
existe (se movió/borró el disco externo, etc.), se usa STORAGE_DIR
(la carpeta storage/ del proyecto) como valor por defecto.
"""

import json
import os

from config import BASE_DIR, STORAGE_DIR

RUTA_AJUSTES = os.path.join(BASE_DIR, "ajustes_usuario.json")


def cargar_carpeta_destino():
    if os.path.isfile(RUTA_AJUSTES):
        try:
            with open(RUTA_AJUSTES, "r", encoding="utf-8") as f:
                datos = json.load(f)
            carpeta = datos.get("carpeta_destino")
            if carpeta and os.path.isdir(carpeta):
                return carpeta
        except (json.JSONDecodeError, OSError):
            pass
    return STORAGE_DIR


def guardar_carpeta_destino(carpeta):
    try:
        with open(RUTA_AJUSTES, "w", encoding="utf-8") as f:
            json.dump({"carpeta_destino": carpeta}, f, ensure_ascii=False, indent=2)
        return True
    except OSError:
        return False
