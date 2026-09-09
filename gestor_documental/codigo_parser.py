# -*- coding: utf-8 -*-
"""
Detección de un COD ya existente dentro del nombre de archivo o de sus
metadatos (título, asunto, palabras clave, texto de la primera página).

Caso de uso: el usuario incorpora un archivo que ya fue codificado antes
por este mismo sistema (por ejemplo el nombre ya es
"MAT-DPE-PRE-MUL-000-CI-GEN-INF-26-08-001-A1.pdf", o el Título interno
del PDF quedó como "MAT-DPE-PRE-MUL-000-CI-GEN-INF-26-08-001-A1 - Informe
de avance"). En ese caso no tiene sentido pedirle que vuelva a elegir
Unidad, Área, Departamento, etc. desde cero: se detecta el código, se
valida cada parte contra su catálogo correspondiente, y se devuelven
listos los valores que sí son válidos para pre-seleccionarlos.

El SECUENCIAL nunca se auto-completa: cada documento nuevo registrado
siempre obtiene su propio secuencial (ver db.generar_secuencial), aunque
se esté reincorporando un archivo que ya tenía código. Lo mismo aplica
al número de versión dentro del ESTADO (p. ej. "A2"): solo se rescata y
valida la letra ("A") contra el catálogo; el número se vuelve a calcular
siempre al registrar (ver db.generar_version_estado).
"""

import re

import db
from config import CAMPOS_CODIGO, MESES

N_CAMPOS = len(CAMPOS_CODIGO)  # 12: unidad..estado, ver config.CAMPOS_CODIGO

# Campos del código que se validan contra un catálogo en la base de datos
# comparando el token completo. "estado" queda fuera de esta lista porque
# ahora es LETRA+NÚMERO DE VERSIÓN (p. ej. "A2") y se valida aparte, solo
# por la letra (ver _validar_partes).
_CAMPOS_CATALOGO = [
    "unidad", "area", "departamento", "tipo_proyecto", "proyecto", "fase",
    "disciplina", "tipo_documento",
]

# Un ESTADO detectado en un código existente: letra(s) + número de versión.
_PATRON_ESTADO = re.compile(r"^([A-Za-z]+)(\d*)$")

# Un token de código: letras y/o dígitos, sin espacios ni guiones internos.
_TOKEN = r"[A-Za-z0-9]+"
_PATRON_CODIGO = re.compile(
    r"(?<![A-Za-z0-9])" + r"-".join([_TOKEN] * N_CAMPOS) + r"(?![A-Za-z0-9])"
)

# Para aceptar una detección como "código genuino" (y no una coincidencia
# casual de 12 palabras separadas por guiones) exigimos que casi todos los
# campos de catálogo sean válidos; toleramos como máximo 1 inválido, por si
# algún valor fue borrado del catálogo después de generarse el código.
_MAX_CAMPOS_CATALOGO_INVALIDOS = 1


def _buscar_codigo_en_texto(*textos):
    """Devuelve el primer texto con forma de COD encontrado entre los
    textos dados (nombre de archivo, título, asunto, etc.), o None."""
    for texto in textos:
        if not texto:
            continue
        match = _PATRON_CODIGO.search(str(texto))
        if match:
            return match.group(0)
    return None


def _descomponer_codigo(codigo):
    """Divide un COD en sus partes, en el mismo orden que CAMPOS_CODIGO."""
    partes = codigo.split("-")
    if len(partes) != N_CAMPOS:
        return None
    return dict(zip(CAMPOS_CODIGO, partes))


def _validar_partes(partes):
    """
    Valida cada parte del código contra su catálogo (o su formato, para
    año/mes/secuencial). Devuelve (validos, advertencias, n_catalogo_invalidos).
    """
    meses_validos = {cod for cod, _nombre in MESES}
    validos = {}
    advertencias = []
    n_catalogo_invalidos = 0

    for campo, valor_crudo in partes.items():
        valor = valor_crudo.strip()

        if campo in _CAMPOS_CATALOGO:
            valor_norm = valor.upper()
            if db.codigo_valido(campo, valor_norm):
                validos[campo] = valor_norm
            else:
                n_catalogo_invalidos += 1
                advertencias.append(f"{campo} = '{valor}' (no existe en el catálogo)")

        elif campo == "anio":
            if re.fullmatch(r"\d{2}", valor):
                validos[campo] = valor
            else:
                advertencias.append(f"año = '{valor}' (formato inválido)")

        elif campo == "mes":
            if valor.upper() in meses_validos:
                validos[campo] = valor.upper()
            else:
                advertencias.append(f"mes = '{valor}' (no reconocido)")

        elif campo == "secuencial":
            # Se detecta y se informa, pero nunca se auto-completa: cada
            # registro nuevo siempre genera su propio secuencial.
            if not re.fullmatch(r"\d{1,3}", valor):
                advertencias.append(f"secuencial = '{valor}' (formato inválido, se ignora)")

        elif campo == "estado":
            # El número de versión tampoco se auto-completa nunca (se
            # recalcula siempre al registrar, igual que el secuencial):
            # solo se rescata y valida la letra contra el catálogo.
            m = _PATRON_ESTADO.match(valor)
            if not m:
                advertencias.append(f"estado = '{valor}' (formato inválido)")
                continue
            letra = m.group(1).upper()
            if db.codigo_valido("estado", letra):
                validos["estado"] = letra
            else:
                n_catalogo_invalidos += 1
                advertencias.append(f"estado = '{valor}' (letra '{letra}' no existe en el catálogo)")

    return validos, advertencias, n_catalogo_invalidos


def detectar_codigo_existente(*textos):
    """
    Busca un COD dentro de los textos dados (nombre de archivo, título,
    asunto, palabras clave, texto de muestra, etc.) y, si encuentra uno
    que valide razonablemente bien contra los catálogos actuales,
    devuelve un dict:

        {
            "codigo_detectado": "MAT-DPE-PRE-MUL-000-CI-GEN-INF-26-08-001-A1",
            "campos": {"unidad": "MAT", "area": "DPE", ..., "anio": "26",
                       "mes": "08", "estado": "A"},   # sin 'secuencial'
            "advertencias": ["disciplina = 'XXX' (no existe en el catálogo)"],
        }

    Devuelve None si no se encontró ningún patrón de código, o si lo que
    se encontró no valida lo suficiente como para confiar en que sea un
    COD real generado por este sistema (evita falsos positivos).
    """
    codigo = _buscar_codigo_en_texto(*textos)
    if not codigo:
        return None

    partes = _descomponer_codigo(codigo)
    if not partes:
        return None

    validos, advertencias, n_catalogo_invalidos = _validar_partes(partes)

    if n_catalogo_invalidos > _MAX_CAMPOS_CATALOGO_INVALIDOS:
        # Demasiadas partes no coinciden con ningún catálogo: probablemente
        # no es un código de este sistema, sino una coincidencia casual.
        return None

    validos.pop("secuencial", None)

    return {
        "codigo_detectado": codigo,
        "campos": validos,
        "advertencias": advertencias,
    }
