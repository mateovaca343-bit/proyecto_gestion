# -*- coding: utf-8 -*-
"""
Sistema de Gestión Documental - CELEC EP
=========================================
Aplicación de consola que centraliza la información de archivos en una
base de datos, genera automáticamente el código único de identificación
(COD) y mantiene sincronizada la matriz documental en Excel.

Código:
UNIDAD-ÁREA-DEPARTAMENTO-TIPO_PROYECTO-PROYECTO-FASE-DISCIPLINA-
TIPO_DOCUMENTO-AÑO-MES-SECUENCIAL-ESTADO
Ejemplo: MAT-DPE-PRE-MUL-000-CI-GEN-INF-26-08-001-A1

Flujo principal:
Seleccionar archivo -> ¿Documento nuevo o nueva versión de uno existente?
-> Seleccionar datos documentales (una nueva versión los hereda del original)
-> Secuencial (nuevo, o el del documento original si es una nueva versión)
-> Construir código -> Registrar documento
"""

import os
from datetime import datetime

import db
import excel_matriz
import pdf_metadata
import codigo_parser
import ajustes
from config import MESES


# --------------------------------------------------------------------------
# Utilidades de interfaz de consola
# --------------------------------------------------------------------------
def limpiar_pantalla():
    os.system("cls" if os.name == "nt" else "clear")


def titulo(texto):
    print("\n" + "=" * 70)
    print(texto)
    print("=" * 70)


def elegir_de_catalogo(tipo, etiqueta, sugerencia=None, permitir_salir=False):
    """
    Muestra el catálogo disponible para 'tipo' y obliga a elegir un código
    válido (nunca texto libre). Permite agregar un valor nuevo si aún no
    existe en el catálogo. Con permitir_salir=True, ENTER vacío devuelve
    None (se usa al solo revisar/editar catálogos, donde no hay nada que
    elegir y antes no había forma de salir sin escoger un valor).
    """
    while True:
        opciones = db.listar_catalogo(tipo)
        sugerencia_valida = sugerencia if (sugerencia and any(cod == sugerencia for cod, _ in opciones)) else None
        print(f"\n-- {etiqueta} --")
        for i, (cod, nombre) in enumerate(opciones, start=1):
            marca = "  <-- sugerido" if sugerencia_valida and cod == sugerencia_valida else ""
            print(f"  {i}. {cod:<6} {nombre}{marca}")
        print("  0. Agregar nuevo valor al catálogo")

        if sugerencia_valida:
            prefijo = f" (ENTER = {sugerencia_valida})"
        elif permitir_salir:
            prefijo = " (ENTER para volver)"
        else:
            prefijo = ""
        entrada = input(f"Seleccione {etiqueta} (número){prefijo}: ").strip()
        if entrada == "" and sugerencia_valida:
            return sugerencia_valida
        if entrada == "" and permitir_salir:
            return None
        if entrada == "0":
            nuevo_cod = input("  Código nuevo (ej. XYZ): ").strip().upper()
            nuevo_nombre = input("  Nombre / descripción: ").strip()
            try:
                if db.agregar_valor_catalogo(tipo, nuevo_cod, nuevo_nombre):
                    print(f"  Valor '{nuevo_cod}' agregado al catálogo de {etiqueta}.")
                else:
                    print("  Ese código ya existe en el catálogo.")
            except ValueError as e:
                print(f"  [ERROR] {e}")
            continue
        if entrada.isdigit() and 1 <= int(entrada) <= len(opciones):
            return opciones[int(entrada) - 1][0]
        print("  Opción inválida, intente de nuevo.")


def elegir_mes(sugerencia=None):
    sugerencia_valida = sugerencia if any(cod == sugerencia for cod, _ in MESES) else None
    print("\n-- MES --")
    for i, (cod, nombre) in enumerate(MESES, start=1):
        marca = "  <-- sugerido" if sugerencia_valida and cod == sugerencia_valida else ""
        print(f"  {i}. {cod} {nombre}{marca}")
    prefijo = f" (ENTER = {sugerencia_valida})" if sugerencia_valida else ""
    while True:
        entrada = input(f"Seleccione MES (número){prefijo}: ").strip()
        if entrada == "" and sugerencia_valida:
            return sugerencia_valida
        if entrada.isdigit() and 1 <= int(entrada) <= len(MESES):
            return MESES[int(entrada) - 1][0]
        print("  Opción inválida.")


def pedir_con_sugerencia(etiqueta, sugerencia):
    """
    input() que muestra una sugerencia entre corchetes (tomada de los
    metadatos del archivo o de la fecha del sistema) y la usa como valor
    por defecto si el usuario solo presiona ENTER. El usuario siempre
    puede escribir un valor distinto para corregirla.
    """
    if sugerencia:
        entrada = input(f"{etiqueta} [{sugerencia}]: ").strip()
        return entrada or sugerencia
    return input(f"{etiqueta}: ").strip()


def pedir_obligatorio(etiqueta, sugerencia=None):
    """Como pedir_con_sugerencia, pero no acepta un valor vacío."""
    while True:
        valor = pedir_con_sugerencia(etiqueta, sugerencia)
        if valor:
            return valor
        print(f"  {etiqueta} es obligatorio.")


def pedir_anio(sugerencia):
    """Pide el AÑO (exactamente 2 dígitos). Antes aceptaba cualquier texto
    (p. ej. "abc") y lo metía tal cual en el COD."""
    while True:
        entrada = input(f"\nAÑO (2 dígitos) [{sugerencia}]: ").strip() or sugerencia
        if entrada.isdigit() and len(entrada) <= 2:
            return entrada.zfill(2)
        print("  Año inválido: escriba solo números, 2 dígitos (ej. 26).")


def elegir_documento_base(doc_sugerido=None):
    """
    Pregunta si el archivo es un documento NUEVO (recibe un secuencial nuevo)
    o una NUEVA VERSIÓN de un documento ya registrado (mantiene su secuencial,
    año y mes; solo cambia el ESTADO). El programa no puede deducirlo solo:
    dos informes distintos del mismo mes tienen los mismos campos.
    'doc_sugerido' es el documento cuyo COD ya trae el archivo (si existe en
    la base). Devuelve el dict del documento base (de db.listar_documentos_base)
    o None si es un documento nuevo.
    """
    print("\n-- ¿DOCUMENTO NUEVO O NUEVA VERSIÓN? --")
    if doc_sugerido:
        print("  El código que ya trae el archivo corresponde a un documento registrado:")
        print(f"    {doc_sugerido['cod_base']}   (último estado: {doc_sugerido['estado']})")
        resp = input("  ¿Registrar como nueva versión de ese documento? (S/N) [S]: ").strip().lower()
        if resp in ("", "s"):
            return doc_sugerido

    print("  1. Documento nuevo (recibe un secuencial nuevo)")
    print("  2. Nueva versión de un documento ya registrado (mantiene su secuencial)")
    while True:
        opcion = input("Seleccione (número) [1]: ").strip() or "1"
        if opcion == "1":
            return None
        if opcion == "2":
            break
        print("  Opción inválida.")

    while True:
        filtro = input("Buscar documento (parte del COD, observación o solicitante; ENTER = todos): ").strip()
        docs = db.listar_documentos_base(filtro or None)
        mostrar = docs[:20]
        if not docs:
            print("  No se encontraron documentos.")
        for i, d in enumerate(mostrar, start=1):
            print(f"  {i}. {d['cod_base']}  [{d['estado']}]  {(d['observacion'] or '')[:40]}")
        if len(docs) > len(mostrar):
            print(f"  ... y {len(docs) - len(mostrar)} más; refine la búsqueda.")
        entrada = input("Número del documento (ENTER = buscar de nuevo, 0 = registrar como documento nuevo): ").strip()
        if entrada == "0":
            return None
        if entrada.isdigit() and 1 <= int(entrada) <= len(mostrar):
            return mostrar[int(entrada) - 1]
        if entrada:
            print("  Opción inválida.")


def exportar_matriz_seguro():
    """Exporta la matriz Excel sin tumbar el programa si falla (p. ej. el
    archivo está abierto en Excel). Devuelve la ruta, o None si falló."""
    try:
        return excel_matriz.exportar_matriz()
    except Exception as e:
        print(f"[AVISO] No se pudo actualizar la matriz Excel ({e}). "
              "Si está abierta en Excel, ciérrela y use la opción 4 del menú.")
        return None


# --------------------------------------------------------------------------
# Flujo: registrar nuevo documento
# --------------------------------------------------------------------------
def registrar_nuevo_documento():
    titulo("REGISTRAR NUEVO DOCUMENTO")

    ruta_origen = input(
        "Ruta completa del archivo a incorporar "
        "(ej. /home/usuario/Documentos/acta_reunion.pdf): "
    ).strip().strip('"')

    if not os.path.isfile(ruta_origen):
        print(f"\n[ERROR] No se encontró el archivo en: {ruta_origen}")
        return

    nombre_original = os.path.basename(ruta_origen)
    extension = os.path.splitext(nombre_original)[1]

    # --- Análisis automático inicial del archivo ---
    stat = os.stat(ruta_origen)
    fecha_mod = datetime.fromtimestamp(stat.st_mtime)

    print(f"\nArchivo detectado : {nombre_original}")
    print(f"Tamaño             : {stat.st_size / 1024:.1f} KB")
    print(f"Fecha modificación : {fecha_mod.strftime('%Y-%m-%d')}")

    # --- Lectura automática de metadatos del PDF (si aplica) ---
    metadatos = pdf_metadata.extraer_metadatos_pdf(ruta_origen)
    if pdf_metadata.es_pdf(ruta_origen):
        if any(metadatos[k] for k in ("titulo", "autor", "asunto", "palabras_clave", "fecha_creacion")):
            print("\nMetadatos leídos automáticamente del PDF:")
            if metadatos["titulo"]:
                print(f"  Título          : {metadatos['titulo']}")
            if metadatos["autor"]:
                print(f"  Autor           : {metadatos['autor']}")
            if metadatos["asunto"]:
                print(f"  Asunto          : {metadatos['asunto']}")
            if metadatos["palabras_clave"]:
                print(f"  Palabras clave  : {metadatos['palabras_clave']}")
            if metadatos["fecha_creacion"]:
                print(f"  Fecha creación  : {metadatos['fecha_creacion'].strftime('%Y-%m-%d')}")
            if metadatos["num_paginas"]:
                print(f"  Páginas         : {metadatos['num_paginas']}")
        else:
            print("\n(No se encontraron metadatos legibles en este PDF; se usará solo el nombre/fecha del archivo.)")

    # Fecha "de referencia" para AÑO/MES/FECHA: se prioriza la fecha de
    # creación embebida en el PDF sobre la fecha de modificación del
    # archivo en disco, por ser más confiable.
    fecha_referencia = metadatos["fecha_creacion"] or fecha_mod
    anio_sugerido = f"{fecha_referencia.year % 100:02d}"   # 2 dígitos, ej. 26
    mes_sugerido = f"{fecha_referencia.month:02d}"

    tipo_documento_sugerido = codigo_parser.sugerir_tipo_documento(
        nombre_original, metadatos["titulo"], metadatos["asunto"],
        metadatos["palabras_clave"], metadatos["texto_muestra"],
    )
    if tipo_documento_sugerido:
        print(f"\nTipo de documento sugerido: {tipo_documento_sugerido}")

    # --- Detección de un COD ya existente en el nombre o metadatos ---
    # Si el archivo ya fue codificado antes por este sistema (su nombre
    # o el Título interno del PDF ya trae el código completo), se usan
    # esos valores como sugerencia prioritaria en cada campo. Si además ese
    # código (sin ESTADO) corresponde a un documento ya registrado, se
    # sugiere registrar el archivo como NUEVA VERSIÓN de ese documento. El
    # secuencial y el número de versión del estado NUNCA se copian del código
    # detectado: los decide db.py.
    deteccion = codigo_parser.detectar_codigo_existente(
        nombre_original, metadatos["titulo"], metadatos["asunto"],
        metadatos["palabras_clave"], metadatos["texto_muestra"],
    )
    campos_detectados = {}
    doc_sugerido = None
    if deteccion:
        campos_detectados = deteccion["campos"]
        doc_sugerido = db.obtener_documento_base(deteccion["cod_base"])
        print(f"\n✔ Se detectó un código ya existente en el archivo: {deteccion['codigo_detectado']}")
        if deteccion["advertencias"]:
            print("  Aviso: algunas partes del código no se pudieron validar y se ignoran:")
            for adv in deteccion["advertencias"]:
                print(f"    - {adv}")

    # --- ¿Documento nuevo o nueva versión de uno existente? ---
    doc_base = elegir_documento_base(doc_sugerido)

    if doc_base:
        # Nueva versión: la identidad del documento (8 campos, año, mes y
        # secuencial) se hereda tal cual del original y no se puede cambiar.
        unidad, area, departamento = doc_base["unidad"], doc_base["area"], doc_base["departamento"]
        tipo_proyecto, proyecto, fase = doc_base["tipo_proyecto"], doc_base["proyecto"], doc_base["fase"]
        disciplina, tipo_documento = doc_base["disciplina"], doc_base["tipo_documento"]
        anio, mes = doc_base["anio"], doc_base["mes"]
        print(f"\nSe heredan del documento {doc_base['cod_base']}: unidad, área, departamento, "
              "tipo de proyecto, proyecto, fase, disciplina, tipo de documento, año y mes.")
    else:
        if deteccion:
            print("  Se usarán los valores del código detectado como sugerencia en los campos")
            print("  (presione ENTER para aceptar cada sugerencia, o elija otro número para corregirla).")

        # --- Selección de atributos documentales (siempre desde catálogo) ---
        unidad = elegir_de_catalogo("unidad", "UNIDAD", sugerencia=campos_detectados.get("unidad"))
        area = elegir_de_catalogo("area", "ÁREA", sugerencia=campos_detectados.get("area"))
        departamento = elegir_de_catalogo("departamento", "DEPARTAMENTO",
                                           sugerencia=campos_detectados.get("departamento"))
        tipo_proyecto = elegir_de_catalogo("tipo_proyecto", "TIPO DE PROYECTO",
                                            sugerencia=campos_detectados.get("tipo_proyecto"))
        proyecto = elegir_de_catalogo("proyecto", "PROYECTO", sugerencia=campos_detectados.get("proyecto"))
        fase = elegir_de_catalogo("fase", "FASE", sugerencia=campos_detectados.get("fase"))
        disciplina = elegir_de_catalogo("disciplina", "DISCIPLINA", sugerencia=campos_detectados.get("disciplina"))
        tipo_documento = elegir_de_catalogo(
            "tipo_documento", "TIPO DOCUMENTO",
            sugerencia=campos_detectados.get("tipo_documento") or tipo_documento_sugerido,
        )

        anio_sugerido = campos_detectados.get("anio") or anio_sugerido
        anio = pedir_anio(anio_sugerido)
        mes = elegir_mes(sugerencia=campos_detectados.get("mes") or mes_sugerido)

    estado = elegir_de_catalogo("estado", "ESTADO", sugerencia=campos_detectados.get("estado"))
    clasificacion = elegir_de_catalogo("clasificacion", "CLASIFICACIÓN",
                                        sugerencia=doc_base["clasificacion"] if doc_base else None)
    tipo_ai = elegir_de_catalogo("tipo_ai", "TIPO AI",
                                  sugerencia=doc_base["tipo_ai"] if doc_base else None)

    print()
    solicitante = pedir_obligatorio("SOLICITANTE", metadatos["autor"])

    if metadatos["fecha_creacion"]:
        fecha_sugerida = metadatos["fecha_creacion"].strftime("%-d/%-m/%Y") if os.name != "nt" \
            else metadatos["fecha_creacion"].strftime("%d/%m/%Y")
    else:
        fecha_sugerida = datetime.now().strftime("%-d/%-m/%Y") if os.name != "nt" \
            else datetime.now().strftime("%d/%m/%Y")
    fecha = pedir_obligatorio("FECHA (D/M/AAAA)", fecha_sugerida)

    observacion_sugerida = metadatos["titulo"] or metadatos["asunto"]
    observacion = pedir_con_sugerencia("OBSERVACIÓN", observacion_sugerida)

    # --- Previsualización del secuencial / código antes de confirmar ---
    try:
        preview = db.previsualizar_codigo(dict(
            unidad=unidad, area=area, departamento=departamento, tipo_proyecto=tipo_proyecto,
            proyecto=proyecto, fase=fase, disciplina=disciplina, tipo_documento=tipo_documento,
            anio=anio, mes=mes, estado=estado,
            version_de=doc_base["cod"] if doc_base else None,
        ))
    except ValueError as e:
        print(f"\n[ERROR] {e}")
        return
    cod_preview = preview["cod"]
    origen_sec = "se mantiene (nueva versión)" if preview["es_nueva_version"] else "documento nuevo"
    print(f"\nSecuencial: {preview['secuencial']} ({origen_sec})")
    print(f"Estado (versión) a generar: {preview['estado']}")
    print(f"Código a generar: {cod_preview}")

    # --- Carpeta destino (recuerda la última usada) ---
    carpeta_destino = ajustes.cargar_carpeta_destino()
    nueva_carpeta = input(f"Carpeta destino [{carpeta_destino}]: ").strip().strip('"')
    if nueva_carpeta:
        carpeta_destino = nueva_carpeta
        os.makedirs(carpeta_destino, exist_ok=True)
        ajustes.guardar_carpeta_destino(carpeta_destino)

    destino_nombre = f"{cod_preview}{extension}"
    destino_ruta = os.path.join(carpeta_destino, destino_nombre)
    print(f"Se guardará en: {destino_ruta}")

    confirmar = input("\n¿Confirmar registro? (S/N): ").strip().lower()
    if confirmar != "s":
        print("Registro cancelado.")
        return

    # --- Guardar el archivo y registrar en la base (todo en db.py) ---
    # Si es un PDF, además se reescribe su Título interno para que quede
    # igual al COD. El archivo se escribe con nombre temporal y solo se
    # mueve al nombre final cuando el registro en la base fue exitoso, así
    # nunca se pisa ni se borra el archivo de otro documento.
    datos = dict(
        unidad=unidad, area=area, departamento=departamento, tipo_proyecto=tipo_proyecto,
        proyecto=proyecto, fase=fase, disciplina=disciplina, tipo_documento=tipo_documento,
        anio=anio, mes=mes, estado=estado, clasificacion=clasificacion, tipo_ai=tipo_ai,
        solicitante=solicitante, fecha=fecha, observacion=observacion,
        nombre_original=nombre_original,
        version_de=doc_base["cod"] if doc_base else None,
    )

    try:
        resultado = db.registrar_documento_con_archivo(datos, ruta_origen, carpeta_destino)
    except (ValueError, OSError) as e:
        print(f"\n[ERROR] {e}")
        return

    if resultado["titulo_pdf_actualizado"] is True:
        print("✔ Título interno del PDF actualizado al COD.")
    elif resultado["titulo_pdf_actualizado"] is False:
        print("[AVISO] No se pudo actualizar el título del PDF; se copió sin modificar.")

    print(f"\n✔ Documento registrado con código: {resultado['cod']}")
    print(f"✔ Archivo almacenado en: {resultado['ruta_archivo']}")
    if resultado["aviso"]:
        print(f"[AVISO] {resultado['aviso']}")
    if exportar_matriz_seguro():
        print("✔ Matriz Excel actualizada.")


# --------------------------------------------------------------------------
# Flujo: generar únicamente el código (sin incorporar ningún archivo)
# --------------------------------------------------------------------------
def generar_solo_codigo():
    """
    Genera y registra un código (COD) sin incorporar ningún archivo al
    repositorio. Útil para reservar/generar un código, por ejemplo para
    un documento físico o uno que se incorporará más adelante.
    """
    titulo("GENERAR ÚNICAMENTE EL CÓDIGO (SIN ARCHIVO)")

    doc_base = elegir_documento_base()

    if doc_base:
        unidad, area, departamento = doc_base["unidad"], doc_base["area"], doc_base["departamento"]
        tipo_proyecto, proyecto, fase = doc_base["tipo_proyecto"], doc_base["proyecto"], doc_base["fase"]
        disciplina, tipo_documento = doc_base["disciplina"], doc_base["tipo_documento"]
        anio, mes = doc_base["anio"], doc_base["mes"]
        print(f"\nSe heredan del documento {doc_base['cod_base']}: unidad, área, departamento, "
              "tipo de proyecto, proyecto, fase, disciplina, tipo de documento, año y mes.")
    else:
        unidad = elegir_de_catalogo("unidad", "UNIDAD")
        area = elegir_de_catalogo("area", "ÁREA")
        departamento = elegir_de_catalogo("departamento", "DEPARTAMENTO")
        tipo_proyecto = elegir_de_catalogo("tipo_proyecto", "TIPO DE PROYECTO")
        proyecto = elegir_de_catalogo("proyecto", "PROYECTO")
        fase = elegir_de_catalogo("fase", "FASE")
        disciplina = elegir_de_catalogo("disciplina", "DISCIPLINA")
        tipo_documento = elegir_de_catalogo("tipo_documento", "TIPO DOCUMENTO")

        hoy = datetime.now()
        anio = pedir_anio(f"{hoy.year % 100:02d}")
        mes = elegir_mes(sugerencia=f"{hoy.month:02d}")

    estado = elegir_de_catalogo("estado", "ESTADO")

    datos = dict(
        unidad=unidad, area=area, departamento=departamento, tipo_proyecto=tipo_proyecto,
        proyecto=proyecto, fase=fase, disciplina=disciplina, tipo_documento=tipo_documento,
        anio=anio, mes=mes, estado=estado,
        version_de=doc_base["cod"] if doc_base else None,
    )

    try:
        preview = db.previsualizar_codigo(datos)
    except ValueError as e:
        print(f"\n[ERROR] {e}")
        return
    print(f"\nSecuencial: {preview['secuencial']}")
    print(f"Estado (versión) a generar: {preview['estado']}")
    print(f"Código a generar: {preview['cod']}")

    confirmar = input("\n¿Confirmar? Se registrará el código SIN incorporar ningún archivo (S/N): ").strip().lower()
    if confirmar != "s":
        print("Cancelado.")
        return

    try:
        cod = db.registrar_solo_codigo(datos)
    except ValueError as e:
        print(f"\n[ERROR] {e}")
        return

    print(f"\n✔ Código generado y registrado: {cod}")
    print("  (no se incorporó ningún archivo; copie el código de esta línea)")
    if exportar_matriz_seguro():
        print("✔ Matriz Excel actualizada.")


# --------------------------------------------------------------------------
# Flujo: listar / buscar documentos
# --------------------------------------------------------------------------
def listar_o_buscar_documentos():
    titulo("LISTADO DE DOCUMENTOS")
    filtro = input("Filtrar por texto (COD, solicitante u observación) - vacío para ver todos: ").strip()
    documentos = db.listar_documentos(filtro or None)

    if not documentos:
        print("\nNo se encontraron documentos.")
        return

    print(f"\n{'COD':45} {'SOLICITANTE':20} {'ESTADO':8} {'FECHA':12}")
    print("-" * 90)
    for d in documentos:
        print(f"{d['cod']:45} {d['solicitante']:20} {d['estado']:8} {d['fecha']:12}")
    print(f"\nTotal: {len(documentos)} documento(s).")


# --------------------------------------------------------------------------
# Flujo: gestionar catálogos
# --------------------------------------------------------------------------
def gestionar_catalogos():
    titulo("GESTIÓN DE CATÁLOGOS")
    tipos = ["unidad", "area", "departamento", "tipo_proyecto", "proyecto", "fase",
              "disciplina", "tipo_documento", "estado", "clasificacion", "tipo_ai"]
    for i, t in enumerate(tipos, start=1):
        print(f"  {i}. {t}")
    entrada = input("Seleccione catálogo a revisar/editar (número): ").strip()
    if not (entrada.isdigit() and 1 <= int(entrada) <= len(tipos)):
        print("Opción inválida.")
        return
    tipo = tipos[int(entrada) - 1]

    print("\n  1. Ver / agregar valores")
    print("  2. Eliminar un valor")
    sub = input("Seleccione una opción: ").strip()
    if sub == "2":
        eliminar_valor_catalogo_flujo(tipo)
    else:
        elegir_de_catalogo(tipo, tipo.upper(), permitir_salir=True)


def eliminar_valor_catalogo_flujo(tipo):
    opciones = db.listar_catalogo(tipo)
    if not opciones:
        print("  Este catálogo no tiene valores.")
        return

    print(f"\n-- Eliminar valor de {tipo.upper()} --")
    for i, (cod, nombre) in enumerate(opciones, start=1):
        print(f"  {i}. {cod:<6} {nombre}")
    entrada = input("Seleccione el valor a eliminar (número, ENTER para cancelar): ").strip()
    if not entrada:
        print("  Cancelado.")
        return
    if not (entrada.isdigit() and 1 <= int(entrada) <= len(opciones)):
        print("  Opción inválida.")
        return

    codigo = opciones[int(entrada) - 1][0]
    n_en_uso = db.contar_documentos_con_valor_catalogo(tipo, codigo)
    if n_en_uso:
        print(f"  Aviso: {n_en_uso} documento(s) ya registrado(s) usan este valor. "
              "Su COD ya generado no cambiará; el valor solo dejará de estar disponible "
              "para elegir en registros nuevos.")

    confirmar = input(f"  ¿Eliminar '{codigo}' del catálogo? (S/N): ").strip().lower()
    if confirmar != "s":
        print("  Cancelado.")
        return

    if db.eliminar_valor_catalogo(tipo, codigo):
        print(f"  Valor '{codigo}' eliminado del catálogo.")
    else:
        print("  Ese valor ya no existe en el catálogo.")


# --------------------------------------------------------------------------
# Flujo: exportar / actualizar la matriz Excel (con opción de cambiar carpeta)
# --------------------------------------------------------------------------
def exportar_matriz_flujo():
    titulo("EXPORTAR / ACTUALIZAR MATRIZ EXCEL")
    carpeta_actual = ajustes.cargar_carpeta_excel()
    print(f"Carpeta actual: {carpeta_actual}")
    nueva_carpeta = input("Nueva carpeta (ENTER para mantener la actual): ").strip().strip('"')
    if nueva_carpeta:
        try:
            os.makedirs(nueva_carpeta, exist_ok=True)
            ajustes.guardar_carpeta_excel(nueva_carpeta)
        except OSError as e:
            print(f"[ERROR] No se pudo usar esa carpeta: {e}")
            return

    ruta = exportar_matriz_seguro()
    if ruta:
        print(f"\n✔ Matriz exportada en: {ruta}")


# --------------------------------------------------------------------------
# Flujo: eliminar un documento (registro + archivo)
# --------------------------------------------------------------------------
def eliminar_documento_flujo():
    titulo("ELIMINAR DOCUMENTO")
    cod = input("COD del documento a eliminar (o parte de él para buscar): ").strip()
    if not cod:
        print("Cancelado.")
        return

    doc = db.obtener_documento_por_cod(cod)
    if not doc:
        coincidencias = db.listar_documentos(cod)
        if not coincidencias:
            print(f"\n[ERROR] No se encontró ningún documento que coincida con '{cod}'.")
            return
        if len(coincidencias) > 1:
            print(f"\nSe encontraron {len(coincidencias)} coincidencias, sea más específico:")
            for d in coincidencias[:20]:
                print(f"  - {d['cod']}")
            return
        doc = coincidencias[0]

    print(f"\nCOD         : {doc['cod']}")
    print(f"Solicitante : {doc['solicitante']}")
    print(f"Fecha       : {doc['fecha']}")
    print(f"Archivo     : {doc['ruta_archivo']}")

    confirmar = input("\n¿Eliminar definitivamente este documento (registro + archivo)? (S/N): ").strip().lower()
    if confirmar != "s":
        print("Cancelado.")
        return

    ruta_archivo = db.eliminar_documento(doc["cod"])
    if ruta_archivo and os.path.isfile(ruta_archivo):
        try:
            os.remove(ruta_archivo)
            print("✔ Archivo eliminado del repositorio.")
        except OSError as e:
            print(f"[AVISO] El registro se borró de la base de datos, pero no se pudo eliminar "
                  f"el archivo ({e}).")

    if exportar_matriz_seguro():
        print(f"✔ Documento {doc['cod']} eliminado y matriz Excel actualizada.")
    else:
        print(f"✔ Documento {doc['cod']} eliminado.")


# --------------------------------------------------------------------------
# Menú principal
# --------------------------------------------------------------------------
def menu_principal():
    db.init_db()
    while True:
        titulo("SISTEMA DE GESTIÓN DOCUMENTAL")
        print("1. Registrar nuevo documento")
        print("2. Generar únicamente el código (sin archivo)")
        print("3. Listar / buscar documentos")
        print("4. Gestionar catálogos")
        print("5. Exportar / actualizar matriz Excel")
        print("6. Eliminar documento")
        print("7. Salir")
        opcion = input("\nSeleccione una opción: ").strip()

        if opcion == "1":
            registrar_nuevo_documento()
        elif opcion == "2":
            generar_solo_codigo()
        elif opcion == "3":
            listar_o_buscar_documentos()
        elif opcion == "4":
            gestionar_catalogos()
        elif opcion == "5":
            exportar_matriz_flujo()
        elif opcion == "6":
            eliminar_documento_flujo()
        elif opcion == "7":
            print("Hasta luego.")
            break
        else:
            print("Opción inválida.")

        input("\nPresione ENTER para continuar...")
        limpiar_pantalla()


if __name__ == "__main__":
    menu_principal()
