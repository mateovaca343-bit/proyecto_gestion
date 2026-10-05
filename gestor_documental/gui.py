# -*- coding: utf-8 -*-
"""
Sistema de Gestión Documental - Interfaz Gráfica (Tkinter)
=============================================================
Interfaz de escritorio para el mismo sistema que ya funciona por consola
(main.py). Reutiliza exactamente la misma lógica de negocio (db.py,
excel_matriz.py, pdf_metadata.py, config.py); esta ventana es solo una
capa visual sobre ella.

Incluye además la pestaña "Activos de información" (app_activos.PanelActivos):
la matriz de levantamiento de activos y evaluación de riesgos, cuyos activos se
eligen de los documentos registrados en la base de datos (unidad, área, código
y descripción salen de la base; ver integracion.py).

Ejecutar con:
    python3 gui.py

Requiere Tkinter, que viene incluido con Python en Windows y macOS.
En Linux puede requerir instalar el paquete del sistema:
    sudo apt install python3-tk        (Debian/Ubuntu)
    sudo dnf install python3-tkinter   (Fedora)
"""

import os
import subprocess
import sys
import tkinter as tk
from datetime import datetime
from tkinter import ttk, filedialog, messagebox

import db
import excel_matriz
import pdf_metadata
import codigo_parser
import ajustes
from app_activos import PanelActivos
from config import MESES, STORAGE_DIR

COLOR_HEADER = "#1F4E78"
COLOR_HEADER_TEXTO = "#FFFFFF"

# (tipo_catalogo, etiqueta visible)
CATALOGOS_FORM = [
    ("unidad", "Unidad"),
    ("area", "Área"),
    ("departamento", "Departamento"),
    ("tipo_proyecto", "Tipo de Proyecto"),
    ("proyecto", "Proyecto"),
    ("fase", "Fase"),
    ("disciplina", "Disciplina"),
    ("tipo_documento", "Tipo Documento"),
    ("estado", "Estado"),
    ("clasificacion", "Clasificación"),
    ("tipo_ai", "Tipo AI"),
]

TODOS_LOS_CATALOGOS = CATALOGOS_FORM  # mismo listado se usa en la pestaña de catálogos


def abrir_en_explorador(ruta):
    """Abre un archivo o carpeta con la aplicación por defecto del sistema operativo."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(ruta)  # noqa: E501  (solo existe en Windows)
        elif sys.platform == "darwin":
            subprocess.run(["open", ruta], check=False)
        else:
            subprocess.run(["xdg-open", ruta], check=False)
    except Exception as e:
        messagebox.showwarning("No se pudo abrir", f"No se pudo abrir automáticamente:\n{ruta}\n\n{e}")


# Combobox de catálogo con botón "+" para agregar valores nuevos al vuelo
class CatalogoCombo:
    """
    Encapsula un ttk.Combobox de solo-lectura ligado a un catálogo de la
    base de datos, más un botón "+" para agregar un valor nuevo sin salir
    del formulario. Los valores se muestran como "CODIGO - Nombre" pero
    obtener_codigo() siempre devuelve solo el código.
    """

    def __init__(self, parent, tipo, etiqueta, on_change=None):
        self.tipo = tipo
        self.etiqueta_texto = etiqueta
        self.on_change = on_change

        self.frame = ttk.Frame(parent)
        ttk.Label(self.frame, text=etiqueta + ":").pack(anchor="w")

        subframe = ttk.Frame(self.frame)
        subframe.pack(fill="x")

        self.var = tk.StringVar()
        self.combo = ttk.Combobox(subframe, textvariable=self.var, state="readonly", width=30)
        self.combo.pack(side="left", fill="x", expand=True)
        self.combo.bind("<<ComboboxSelected>>", self._on_select)

        self.boton_agregar = ttk.Button(subframe, text="+", width=3, command=self._agregar_valor)
        self.boton_agregar.pack(side="left", padx=(4, 0))

        self.refrescar()

    def grid(self, **kwargs):
        self.frame.grid(**kwargs)

    def refrescar(self, seleccionar_codigo=None):
        opciones = db.listar_catalogo(self.tipo)
        self._opciones = opciones
        self.combo["values"] = [f"{cod} - {nombre}" for cod, nombre in opciones]
        if seleccionar_codigo:
            self.seleccionar_codigo(seleccionar_codigo)
        elif self.var.get() and self.obtener_codigo() not in {cod for cod, _ in opciones}:
            # El valor elegido fue eliminado del catálogo: no dejarlo
            # seleccionado, o entraría al COD un código que ya no existe.
            self.limpiar()
            if self.on_change:
                self.on_change()

    def _on_select(self, _evento=None):
        if self.on_change:
            self.on_change()

    def obtener_codigo(self):
        valor = self.var.get()
        if not valor:
            return None
        return valor.split(" - ", 1)[0]

    def seleccionar_codigo(self, codigo):
        for cod, nombre in getattr(self, "_opciones", []):
            if cod == codigo:
                self.var.set(f"{cod} - {nombre}")
                return True
        return False

    def limpiar(self):
        self.var.set("")

    def set_habilitado(self, habilitado):
        """Bloquea/desbloquea el campo (se bloquea al registrar una nueva
        versión, cuyos datos se heredan del documento original)."""
        self.combo.configure(state="readonly" if habilitado else "disabled")
        self.boton_agregar.configure(state="normal" if habilitado else "disabled")

    def _agregar_valor(self):
        dialogo = tk.Toplevel(self.frame)
        dialogo.title(f"Agregar valor - {self.etiqueta_texto}")
        dialogo.resizable(False, False)
        dialogo.transient(self.frame.winfo_toplevel())
        try:
            dialogo.wait_visibility()  # en Linux, grab_set() sobre una ventana aún no visible falla
            dialogo.grab_set()
        except tk.TclError:
            pass

        ttk.Label(dialogo, text="Código (ej. XYZ):").grid(row=0, column=0, sticky="w", padx=8, pady=(10, 2))
        entrada_codigo = ttk.Entry(dialogo, width=25)
        entrada_codigo.grid(row=1, column=0, padx=8, pady=(0, 8))
        entrada_codigo.focus_set()

        ttk.Label(dialogo, text="Nombre / descripción:").grid(row=2, column=0, sticky="w", padx=8, pady=(0, 2))
        entrada_nombre = ttk.Entry(dialogo, width=35)
        entrada_nombre.grid(row=3, column=0, padx=8, pady=(0, 8))

        def confirmar():
            codigo = entrada_codigo.get().strip().upper()
            nombre = entrada_nombre.get().strip()
            if not codigo or not nombre:
                messagebox.showwarning("Datos incompletos", "Ingrese código y nombre.", parent=dialogo)
                return
            try:
                agregado = db.agregar_valor_catalogo(self.tipo, codigo, nombre)
            except ValueError as e:
                messagebox.showwarning("Código no válido", str(e), parent=dialogo)
                return
            if agregado:
                self.refrescar(seleccionar_codigo=codigo)
                if self.on_change:
                    self.on_change()
                dialogo.destroy()
            else:
                messagebox.showwarning("Código repetido", f"El código '{codigo}' ya existe en este catálogo.",
                                        parent=dialogo)

        botones = ttk.Frame(dialogo)
        botones.grid(row=4, column=0, pady=(0, 10))
        ttk.Button(botones, text="Agregar", command=confirmar).pack(side="left", padx=4)
        ttk.Button(botones, text="Cancelar", command=dialogo.destroy).pack(side="left", padx=4)

        dialogo.bind("<Return>", lambda _e: confirmar())

# Aplicación principal
class GestorDocumentalApp(tk.Tk):

    def __init__(self):
        super().__init__()
        db.init_db()

        self.title("Sistema de Gestión Documental y Activos de Información")
        # tamaño adaptado a la pantalla (en portátiles la ventana no debe salirse)
        ancho = min(1180, self.winfo_screenwidth() - 40)
        alto = min(860, self.winfo_screenheight() - 90)
        self.geometry(f"{ancho}x{alto}+10+10")
        self.minsize(760, 480)

        estilo = ttk.Style(self)
        try:
            estilo.theme_use("clam")
        except tk.TclError:
            pass
        estilo.configure("Header.TLabel", background=COLOR_HEADER, foreground=COLOR_HEADER_TEXTO,
                          font=("Segoe UI", 13, "bold"), padding=10)
        estilo.configure("Cod.TLabel", font=("Consolas", 11, "bold"))

        encabezado = ttk.Label(self, text="Sistema de Gestión Documental y Activos de Información",
                               style="Header.TLabel", anchor="center")
        encabezado.pack(fill="x")

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=8)

        self.tab_registrar = ttk.Frame(self.notebook)
        self.tab_documentos = ttk.Frame(self.notebook)
        self.tab_catalogos = ttk.Frame(self.notebook)
        self.tab_activos = PanelActivos(self.notebook)

        self.notebook.add(self.tab_registrar, text="Registrar documento")
        self.notebook.add(self.tab_documentos, text="Documentos")
        self.notebook.add(self.tab_activos, text="Activos de información")
        self.notebook.add(self.tab_catalogos, text="Catálogos")
        # La matriz de activos se prepara al abrir su pestaña, y cada vez que
        # se vuelve a ella recarga los documentos de la base (pudieron
        # registrarse o eliminarse en las otras pestañas).
        self.notebook.bind("<<NotebookTabChanged>>", self._al_cambiar_pestana)

        self.ruta_archivo = None
        self.metadatos_pdf = None

        self._construir_tab_registrar()
        self._construir_tab_documentos()
        self._construir_tab_catalogos()

        self._refrescar_documentos()

    def _al_cambiar_pestana(self, _evento=None):
        if self.notebook.select() == str(self.tab_activos):
            self.tab_activos.activar()

    def report_callback_exception(self, exc, val, tb):
        """Tkinter, por defecto, solo imprime en consola los errores dentro
        de un botón/evento; con la app abierta desde un acceso directo el
        usuario no veía nada. Ahora se muestra un aviso."""
        import traceback
        traceback.print_exception(exc, val, tb)
        messagebox.showerror("Error inesperado", f"{exc.__name__}: {val}")

    def _exportar_matriz_seguro(self):
        """Exporta la matriz Excel; si falla (p. ej. está abierta en Excel)
        avisa en vez de dejar el error sin mostrar. Devuelve la ruta o None."""
        try:
            return excel_matriz.exportar_matriz()
        except Exception as e:
            messagebox.showwarning(
                "Matriz Excel no actualizada",
                f"No se pudo actualizar la matriz Excel:\n{e}\n\n"
                "Si está abierta en Excel, ciérrela y use \"Exportar / Actualizar matriz Excel\".")
            return None

    # ----------------------------------------------------------------
    # TAB 1: Registrar documento
    # ----------------------------------------------------------------
    def _construir_tab_registrar(self):
        # ------------------------------------------------------------
        # Barra inferior FIJA (siempre visible, no se desplaza con el
        # scroll): código previsto + botones de acción.
        # ------------------------------------------------------------
        ttk.Separator(self.tab_registrar, orient="horizontal").pack(side="bottom", fill="x")
        barra_inferior = ttk.Frame(self.tab_registrar, padding=10)
        barra_inferior.pack(side="bottom", fill="x")

        frame_codigo = ttk.Frame(barra_inferior)
        frame_codigo.pack(fill="x", pady=(0, 8))
        ttk.Label(frame_codigo, text="Código a generar:").pack(side="left")
        self.var_codigo_preview = tk.StringVar(value="(complete los campos)")
        ttk.Label(frame_codigo, textvariable=self.var_codigo_preview, style="Cod.TLabel").pack(
            side="left", padx=(6, 0))
        ttk.Button(frame_codigo, text="Copiar código", command=self._copiar_codigo_preview).pack(
            side="left", padx=(10, 0))

        frame_botones = ttk.Frame(barra_inferior)
        frame_botones.pack(fill="x")
        ttk.Button(frame_botones, text="Registrar documento", command=self._registrar_documento).pack(
            side="left")
        ttk.Button(frame_botones, text="Limpiar formulario", command=self._limpiar_formulario).pack(
            side="left", padx=6)

        # ------------------------------------------------------------
        # Área CON SCROLL para el resto del formulario (secciones 1-3).
        # Se usa un Canvas + Scrollbar porque un Frame normal no puede
        # desplazarse; así el formulario completo es alcanzable aunque
        # la ventana quede más chica que su contenido.
        # ------------------------------------------------------------
        area_scroll = ttk.Frame(self.tab_registrar)
        area_scroll.pack(side="top", fill="both", expand=True)

        canvas = tk.Canvas(area_scroll, highlightthickness=0)
        scrollbar = ttk.Scrollbar(area_scroll, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        contenedor = ttk.Frame(canvas, padding=10)
        id_ventana = canvas.create_window((0, 0), window=contenedor, anchor="nw")

        def _actualizar_scrollregion(_evento=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
        contenedor.bind("<Configure>", _actualizar_scrollregion)

        def _ajustar_ancho_contenido(evento):
            canvas.itemconfig(id_ventana, width=evento.width)
        canvas.bind("<Configure>", _ajustar_ancho_contenido)

        # Scroll con la rueda del mouse, solo si el cursor está sobre este
        # formulario (para no interferir con otras pestañas). Antes se
        # activaba con <Enter>/<Leave> del canvas, pero como el formulario
        # (contenedor) cubre todo el canvas, en cuanto el cursor entraba a
        # un campo el canvas recibía <Leave> y la rueda dejaba de funcionar.
        def _cursor_sobre_formulario(evento):
            try:
                widget = self.winfo_containing(evento.x_root, evento.y_root)
            except (KeyError, tk.TclError):  # p. ej. lista desplegable de un Combobox
                return False
            while widget is not None:
                if widget is area_scroll:
                    return True
                widget = widget.master
            return False

        def _en_rueda_mouse(evento):
            if not _cursor_sobre_formulario(evento):
                return
            if getattr(evento, "num", None) == 5 or getattr(evento, "delta", 0) < 0:
                canvas.yview_scroll(1, "units")
            else:
                canvas.yview_scroll(-1, "units")

        self.bind_all("<MouseWheel>", _en_rueda_mouse, add="+")
        self.bind_all("<Button-4>", _en_rueda_mouse, add="+")
        self.bind_all("<Button-5>", _en_rueda_mouse, add="+")

        # --- Selección de archivo y carpeta destino ---
        frame_archivo = ttk.LabelFrame(contenedor, text="1. Archivo a incorporar y carpeta destino", padding=8)
        frame_archivo.pack(fill="x", pady=(0, 8))

        # Modo "solo código": genera y registra el COD sin incorporar
        # ningún archivo al repositorio (p. ej. para un documento físico
        # o uno que se agregará más adelante).
        self.var_solo_codigo = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            frame_archivo, text="Generar únicamente el código (sin agregar ningún archivo)",
            variable=self.var_solo_codigo, command=self._al_cambiar_solo_codigo,
        ).pack(anchor="w", pady=(0, 6))

        fila_origen = ttk.Frame(frame_archivo)
        fila_origen.pack(fill="x", pady=(0, 6))
        ttk.Label(fila_origen, text="Archivo:", width=14).pack(side="left")
        self.var_ruta = tk.StringVar()
        self.entrada_ruta = ttk.Entry(fila_origen, textvariable=self.var_ruta, state="readonly")
        self.entrada_ruta.pack(side="left", fill="x", expand=True)
        self.boton_examinar = ttk.Button(fila_origen, text="Examinar...", command=self._elegir_archivo)
        self.boton_examinar.pack(side="left", padx=(6, 0))

        fila_destino = ttk.Frame(frame_archivo)
        fila_destino.pack(fill="x")
        ttk.Label(fila_destino, text="Guardar en:", width=14).pack(side="left")
        self.var_carpeta_destino = tk.StringVar(value=ajustes.cargar_carpeta_destino())
        self.entrada_carpeta_destino = ttk.Entry(fila_destino, textvariable=self.var_carpeta_destino,
                                                  state="readonly")
        self.entrada_carpeta_destino.pack(side="left", fill="x", expand=True)
        self.boton_carpeta_destino = ttk.Button(fila_destino, text="Cambiar carpeta...",
                                                 command=self._elegir_carpeta_destino)
        self.boton_carpeta_destino.pack(side="left", padx=(6, 0))

        self.texto_analisis = tk.Text(contenedor, height=6, wrap="word", state="disabled",
                                       background="#F4F6F8", relief="flat")
        self.texto_analisis.pack(fill="x", pady=(0, 8))

        # --- Campos documentales (catálogos) ---
        frame_catalogos = ttk.LabelFrame(contenedor, text="2. Datos documentales", padding=8)
        frame_catalogos.pack(fill="x", pady=(0, 8))

        # --- ¿Documento nuevo o nueva versión de uno existente? ---
        # Un documento nuevo recibe un secuencial nuevo; una nueva versión
        # hereda del original (unidad…tipo documento, año, mes y secuencial)
        # y solo cambia el ESTADO. El programa no puede deducirlo solo.
        self.var_modo = tk.StringVar(value="nuevo")
        self.var_filtro_version = tk.StringVar()
        self.var_version_sel = tk.StringVar()
        self._versiones = []
        self._ultimo_filtro = ""

        columnas = 4
        frame_modo = ttk.Frame(frame_catalogos)
        frame_modo.grid(row=0, column=0, columnspan=columnas, sticky="ew", padx=6, pady=(0, 8))
        ttk.Radiobutton(frame_modo, text="Documento nuevo (recibe un secuencial nuevo)",
                        variable=self.var_modo, value="nuevo", command=self._al_cambiar_modo).pack(anchor="w")
        ttk.Radiobutton(frame_modo, text="Nueva versión de un documento existente (mantiene su secuencial)",
                        variable=self.var_modo, value="version", command=self._al_cambiar_modo).pack(anchor="w")
        fila_version = ttk.Frame(frame_modo)
        fila_version.pack(fill="x", padx=(24, 0), pady=(2, 0))
        ttk.Label(fila_version, text="Buscar:").pack(side="left")
        self.entrada_filtro_version = ttk.Entry(fila_version, textvariable=self.var_filtro_version,
                                                width=18, state="disabled")
        self.entrada_filtro_version.pack(side="left", padx=(4, 8))
        self.entrada_filtro_version.bind("<KeyRelease>", lambda _e: self._al_teclear_filtro_version())
        self.combo_version = ttk.Combobox(fila_version, textvariable=self.var_version_sel,
                                          state="disabled", width=60)
        self.combo_version.pack(side="left", fill="x", expand=True)
        self.combo_version.bind("<<ComboboxSelected>>", lambda _e: self._cambiar_modo())

        self.combos = {}
        for i, (tipo, etiqueta) in enumerate(CATALOGOS_FORM):
            fila, col = divmod(i, columnas)
            combo = CatalogoCombo(frame_catalogos, tipo, etiqueta, on_change=self._actualizar_preview_codigo)
            combo.grid(row=fila + 1, column=col, sticky="ew", padx=6, pady=4)
            self.combos[tipo] = combo
        for c in range(columnas):
            frame_catalogos.columnconfigure(c, weight=1)

        # --- Año / Mes / secuencial (informativo) ---
        frame_fecha = ttk.Frame(contenedor)
        frame_fecha.pack(fill="x", pady=(0, 8))

        ttk.Label(frame_fecha, text="Año (2 dígitos):").grid(row=0, column=0, sticky="w")
        self.var_anio = tk.StringVar()
        entrada_anio = ttk.Entry(frame_fecha, textvariable=self.var_anio, width=8)
        entrada_anio.grid(row=1, column=0, sticky="w", padx=(0, 12))
        entrada_anio.bind("<KeyRelease>", lambda _e: self._actualizar_preview_codigo())
        self.entrada_anio = entrada_anio

        ttk.Label(frame_fecha, text="Mes:").grid(row=0, column=1, sticky="w")
        self.var_mes = tk.StringVar()
        combo_mes = ttk.Combobox(frame_fecha, textvariable=self.var_mes, state="readonly", width=14,
                                  values=[f"{cod} - {nombre}" for cod, nombre in MESES])
        combo_mes.grid(row=1, column=1, sticky="w", padx=(0, 12))
        combo_mes.bind("<<ComboboxSelected>>", lambda _e: self._actualizar_preview_codigo())
        self.combo_mes = combo_mes

        ttk.Label(frame_fecha, text="Secuencial (automático):").grid(row=0, column=2, sticky="w")
        self.var_secuencial_preview = tk.StringVar(value="---")
        ttk.Label(frame_fecha, textvariable=self.var_secuencial_preview).grid(row=1, column=2, sticky="w")

        ttk.Label(frame_fecha, text="Estado (versión automática):").grid(row=0, column=3, sticky="w")
        self.var_estado_preview = tk.StringVar(value="---")
        ttk.Label(frame_fecha, textvariable=self.var_estado_preview).grid(row=1, column=3, sticky="w")

        # --- Solicitante / Fecha / Observación ---
        frame_meta = ttk.LabelFrame(contenedor, text="3. Información adicional", padding=8)
        frame_meta.pack(fill="x", pady=(0, 8))

        ttk.Label(frame_meta, text="Solicitante:").grid(row=0, column=0, sticky="w")
        self.var_solicitante = tk.StringVar()
        self.entrada_solicitante = ttk.Entry(frame_meta, textvariable=self.var_solicitante, width=30)
        self.entrada_solicitante.grid(row=1, column=0, sticky="ew", padx=(0, 12))

        ttk.Label(frame_meta, text="Fecha (D/M/AAAA):").grid(row=0, column=1, sticky="w")
        self.var_fecha = tk.StringVar()
        self.entrada_fecha = ttk.Entry(frame_meta, textvariable=self.var_fecha, width=15)
        self.entrada_fecha.grid(row=1, column=1, sticky="w", padx=(0, 12))

        ttk.Label(frame_meta, text="Observación:").grid(row=2, column=0, sticky="w", pady=(8, 0))
        self.texto_observacion = tk.Text(frame_meta, height=2, wrap="word")
        self.texto_observacion.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        frame_meta.columnconfigure(0, weight=1)
        frame_meta.columnconfigure(1, weight=1)

    # ----------------------------------------------------------------
    # Documento nuevo / nueva versión
    # ----------------------------------------------------------------
    def _doc_base_seleccionado(self):
        """Documento elegido para la nueva versión (dict de
        db.listar_documentos_base), o None si el modo es 'nuevo' o aún no
        se eligió ninguno."""
        if self.var_modo.get() != "version":
            return None
        i = self.combo_version.current()
        if 0 <= i < len(self._versiones):
            return self._versiones[i]
        return None

    def _mes_actual(self):
        doc = self._doc_base_seleccionado()
        if doc:
            return doc["mes"]
        return self.var_mes.get().split(" - ", 1)[0] if self.var_mes.get() else ""

    def _refrescar_lista_versiones(self, seleccionar_cod_base=None):
        filtro = self.var_filtro_version.get().strip()
        self._ultimo_filtro = filtro
        docs = db.listar_documentos_base(filtro or None)
        self._versiones = docs
        self.combo_version["values"] = [
            f"{d['cod_base']}  [{d['estado']}]  {(d['observacion'] or '')[:40]}" for d in docs]
        self.var_version_sel.set("")
        if seleccionar_cod_base:
            for i, d in enumerate(docs):
                if d["cod_base"].upper() == seleccionar_cod_base.upper():
                    self.combo_version.current(i)
                    break
        self._cambiar_modo()

    def _al_teclear_filtro_version(self):
        if self.var_filtro_version.get().strip() != self._ultimo_filtro:
            self._refrescar_lista_versiones()

    def _al_cambiar_modo(self):
        if self.var_modo.get() == "version":
            self._refrescar_lista_versiones()  # (llama a _cambiar_modo)
        else:
            self._cambiar_modo()

    def _cambiar_modo(self):
        """Habilita o bloquea los campos según el modo. En una nueva versión,
        unidad…tipo documento, año y mes se toman del documento elegido y no
        se pueden modificar."""
        version = self.var_modo.get() == "version"
        self.combo_version.configure(state="readonly" if version else "disabled")
        self.entrada_filtro_version.configure(state="normal" if version else "disabled")

        doc = self._doc_base_seleccionado()
        if doc:
            for tipo in ("unidad", "area", "departamento", "tipo_proyecto", "proyecto", "fase",
                         "disciplina", "tipo_documento"):
                self.combos[tipo].seleccionar_codigo(doc[tipo])
            # clasificación y tipo AI no son parte del COD: solo se sugieren
            self.combos["clasificacion"].seleccionar_codigo(doc["clasificacion"])
            self.combos["tipo_ai"].seleccionar_codigo(doc["tipo_ai"])
            self.var_anio.set(doc["anio"])
            for cod, nombre in MESES:
                if cod == doc["mes"]:
                    self.var_mes.set(f"{cod} - {nombre}")
                    break

        bloquear = doc is not None
        for tipo in ("unidad", "area", "departamento", "tipo_proyecto", "proyecto", "fase",
                     "disciplina", "tipo_documento"):
            self.combos[tipo].set_habilitado(not bloquear)
        self.entrada_anio.configure(state="disabled" if bloquear else "normal")
        self.combo_mes.configure(state="disabled" if bloquear else "readonly")

        self._actualizar_preview_codigo()

    def _elegir_archivo(self):
        ruta = filedialog.askopenfilename(title="Seleccionar archivo a incorporar")
        if not ruta:
            return
        self.ruta_archivo = ruta
        self.var_ruta.set(ruta)
        self._analizar_archivo()

    def _elegir_carpeta_destino(self):
        carpeta_inicial = self.var_carpeta_destino.get() or STORAGE_DIR
        carpeta = filedialog.askdirectory(title="Elegir carpeta donde guardar los archivos codificados",
                                           initialdir=carpeta_inicial)
        if not carpeta:
            return
        self.var_carpeta_destino.set(carpeta)
        ajustes.guardar_carpeta_destino(carpeta)

    def _copiar_codigo_preview(self):
        cod = self.var_codigo_preview.get()
        if not cod or cod.startswith("("):
            messagebox.showinfo("Nada que copiar", "Complete primero los campos del código.")
            return
        self.clipboard_clear()
        self.clipboard_append(cod)
        self.update()

    def _al_cambiar_solo_codigo(self):
        """Al activar 'solo código' se limpia y bloquea la selección de
        archivo/carpeta destino y los campos que NO forman parte del
        código (clasificación, tipo AI, solicitante, fecha, observación),
        porque no se piden en este modo."""
        if self.var_solo_codigo.get():
            self.ruta_archivo = None
            self.metadatos_pdf = None
            self.var_ruta.set("")
            self.texto_analisis.configure(state="normal")
            self.texto_analisis.delete("1.0", "end")
            self.texto_analisis.configure(state="disabled")
            self.boton_examinar.configure(state="disabled")
            self.boton_carpeta_destino.configure(state="disabled")

            self.combos["clasificacion"].set_habilitado(False)
            self.combos["tipo_ai"].set_habilitado(False)
            self.entrada_solicitante.configure(state="disabled")
            self.entrada_fecha.configure(state="disabled")
            self.texto_observacion.configure(state="disabled")
        else:
            self.boton_examinar.configure(state="normal")
            self.boton_carpeta_destino.configure(state="normal")

            self.combos["clasificacion"].set_habilitado(True)
            self.combos["tipo_ai"].set_habilitado(True)
            self.entrada_solicitante.configure(state="normal")
            self.entrada_fecha.configure(state="normal")
            self.texto_observacion.configure(state="normal")

    def _analizar_archivo(self):
        if not self.ruta_archivo or not os.path.isfile(self.ruta_archivo):
            return

        nombre_original = os.path.basename(self.ruta_archivo)
        stat = os.stat(self.ruta_archivo)
        fecha_mod = datetime.fromtimestamp(stat.st_mtime)

        lineas = [
            f"Archivo: {nombre_original}",
            f"Tamaño: {stat.st_size / 1024:.1f} KB",
            f"Fecha de modificación: {fecha_mod.strftime('%Y-%m-%d')}",
        ]

        metadatos = pdf_metadata.extraer_metadatos_pdf(self.ruta_archivo)
        self.metadatos_pdf = metadatos

        if pdf_metadata.es_pdf(self.ruta_archivo):
            if any(metadatos[k] for k in ("titulo", "autor", "asunto", "palabras_clave", "fecha_creacion")):
                lineas.append("")
                lineas.append("Metadatos leídos automáticamente del PDF:")
                if metadatos["titulo"]:
                    lineas.append(f"  Título: {metadatos['titulo']}")
                if metadatos["autor"]:
                    lineas.append(f"  Autor: {metadatos['autor']}")
                if metadatos["asunto"]:
                    lineas.append(f"  Asunto: {metadatos['asunto']}")
                if metadatos["palabras_clave"]:
                    lineas.append(f"  Palabras clave: {metadatos['palabras_clave']}")
                if metadatos["fecha_creacion"]:
                    lineas.append(f"  Fecha de creación: {metadatos['fecha_creacion'].strftime('%Y-%m-%d')}")
            else:
                lineas.append("")
                lineas.append("(Este PDF no trae metadatos legibles; se usará solo el nombre/fecha del archivo.)")

        # --- Detección de un COD ya existente en el nombre o metadatos ---
        # Si el archivo ya fue codificado antes por este sistema (su
        # nombre o el Título interno del PDF ya trae el código
        # completo), se usan esos valores para pre-seleccionar los
        # campos directamente, con prioridad sobre cualquier heurística.
        # El secuencial y la versión del estado NUNCA se toman del código
        # detectado: los calcula siempre db.py según sus reglas.
        deteccion = codigo_parser.detectar_codigo_existente(
            nombre_original, metadatos["titulo"], metadatos["asunto"],
            metadatos["palabras_clave"], metadatos["texto_muestra"],
        )
        campos_detectados = deteccion["campos"] if deteccion else {}
        # ¿Ese código (sin ESTADO) es de un documento ya registrado?
        doc_sugerido = db.obtener_documento_base(deteccion["cod_base"]) if deteccion else None

        if deteccion:
            lineas.append("")
            lineas.append(f"✔ Código ya existente detectado: {deteccion['codigo_detectado']}")
            lineas.append("  Se pre-seleccionaron los campos que coinciden con los catálogos.")
            if doc_sugerido:
                lineas.append("  Corresponde a un documento ya registrado: se preseleccionó "
                              "\"Nueva versión\" de ese documento (puede cambiarlo).")
            else:
                lineas.append("  No hay un documento registrado con ese código: se registrará "
                              "como documento nuevo.")
            if deteccion["advertencias"]:
                lineas.append("  Aviso: no se pudieron validar (se ignoran):")
                for adv in deteccion["advertencias"]:
                    lineas.append(f"    - {adv}")

        self.texto_analisis.configure(state="normal")
        self.texto_analisis.delete("1.0", "end")
        self.texto_analisis.insert("1.0", "\n".join(lineas))
        self.texto_analisis.configure(state="disabled")

        # --- Aplicar sugerencias (el usuario siempre puede corregirlas) ---
        # Año y mes: el detectado en el código tiene prioridad sobre la
        # fecha de creación/modificación del archivo.
        fecha_referencia = metadatos["fecha_creacion"] or fecha_mod
        self.var_anio.set(campos_detectados.get("anio") or f"{fecha_referencia.year % 100:02d}")
        mes_sugerido = campos_detectados.get("mes") or f"{fecha_referencia.month:02d}"
        for cod, nombre in MESES:
            if cod == mes_sugerido:
                self.var_mes.set(f"{cod} - {nombre}")
                break

        # Campos de catálogo detectados directamente desde el código
        # (unidad, área, departamento, tipo de proyecto, proyecto, fase,
        # disciplina, tipo de documento y estado).
        for campo, valor in campos_detectados.items():
            if campo in self.combos:
                self.combos[campo].seleccionar_codigo(valor)

        # Si NO se detectó tipo de documento desde un código, se usa la
        # heurística por palabras clave del nombre/contenido del archivo.
        if "tipo_documento" not in campos_detectados:
            tipo_sugerido = codigo_parser.sugerir_tipo_documento(
                nombre_original, metadatos["titulo"], metadatos["asunto"],
                metadatos["palabras_clave"], metadatos["texto_muestra"],
            )
            if tipo_sugerido:
                self.combos["tipo_documento"].seleccionar_codigo(tipo_sugerido)

        if metadatos["autor"]:
            self.var_solicitante.set(metadatos["autor"])

        if metadatos["fecha_creacion"]:
            fmt = "%-d/%-m/%Y" if os.name != "nt" else "%d/%m/%Y"
            self.var_fecha.set(metadatos["fecha_creacion"].strftime(fmt))
        elif not self.var_fecha.get():
            fmt = "%-d/%-m/%Y" if os.name != "nt" else "%d/%m/%Y"
            self.var_fecha.set(datetime.now().strftime(fmt))

        observacion_sugerida = metadatos["titulo"] or metadatos["asunto"]
        if observacion_sugerida:
            self.texto_observacion.delete("1.0", "end")
            self.texto_observacion.insert("1.0", observacion_sugerida)

        # Modo: si el archivo trae el código de un documento ya registrado se
        # sugiere "nueva versión" de ese documento; si no, documento nuevo.
        if doc_sugerido:
            self.var_modo.set("version")
            self.var_filtro_version.set("")
            self._refrescar_lista_versiones(seleccionar_cod_base=doc_sugerido["cod_base"])
        else:
            self.var_modo.set("nuevo")
            self._cambiar_modo()

    def _campos_grupo_completos(self):
        """Códigos de los campos que definen el grupo/secuencial, o None si falta alguno."""
        claves = ["unidad", "area", "departamento", "tipo_proyecto", "proyecto", "fase", "disciplina",
                  "tipo_documento"]
        doc = self._doc_base_seleccionado()
        if doc:  # nueva versión: los datos salen del documento original
            return {k: doc[k] for k in claves + ["anio"]}
        valores = {}
        for clave in claves:
            codigo = self.combos[clave].obtener_codigo()
            if not codigo:
                return None
            valores[clave] = codigo
        anio = self.var_anio.get().strip()
        if not (anio.isdigit() and len(anio) <= 2):
            return None
        valores["anio"] = anio.zfill(2)
        return valores

    def _actualizar_preview_codigo(self):
        doc = self._doc_base_seleccionado()
        if self.var_modo.get() == "version" and doc is None:
            self.var_secuencial_preview.set("---")
            self.var_estado_preview.set("---")
            self.var_codigo_preview.set("(seleccione el documento)")
            return

        valores = self._campos_grupo_completos()
        mes = self._mes_actual()
        estado = self.combos["estado"].obtener_codigo()

        if not valores or not mes or not estado:
            self.var_secuencial_preview.set("---")
            self.var_estado_preview.set("---")
            self.var_codigo_preview.set("(complete los campos)")
            return

        datos = dict(valores, mes=mes, estado=estado)
        if doc:
            datos["version_de"] = doc["cod"]
        try:
            preview = db.previsualizar_codigo(datos)
        except ValueError as e:
            self.var_secuencial_preview.set("---")
            self.var_estado_preview.set("---")
            self.var_codigo_preview.set(f"({e})")
            return
        self.var_secuencial_preview.set(preview["secuencial"])
        self.var_estado_preview.set(preview["estado"])
        self.var_codigo_preview.set(preview["cod"])

    def _registrar_documento(self):
        solo_codigo = self.var_solo_codigo.get()
        if not solo_codigo and (not self.ruta_archivo or not os.path.isfile(self.ruta_archivo)):
            messagebox.showwarning("Falta el archivo", "Seleccione primero el archivo a incorporar, "
                                    "o marque \"Generar únicamente el código\".")
            return

        doc_base = self._doc_base_seleccionado()
        if self.var_modo.get() == "version" and doc_base is None:
            messagebox.showwarning("Falta el documento",
                                    "Elija el documento del que esta es una nueva versión, "
                                    "o cambie a \"Documento nuevo\".")
            return

        valores = self._campos_grupo_completos()
        if not valores:
            messagebox.showwarning("Datos incompletos",
                                    "Complete Unidad, Área, Departamento, Tipo de Proyecto, Proyecto, "
                                    "Fase, Disciplina, Tipo Documento y Año (solo números, 2 dígitos).")
            return

        mes = self._mes_actual()
        estado = self.combos["estado"].obtener_codigo()
        clasificacion = self.combos["clasificacion"].obtener_codigo()
        tipo_ai = self.combos["tipo_ai"].obtener_codigo()
        solicitante = self.var_solicitante.get().strip()
        fecha = self.var_fecha.get().strip()
        observacion = self.texto_observacion.get("1.0", "end").strip()

        if solo_codigo:
            if not (mes and estado):
                messagebox.showwarning("Datos incompletos", "Complete Mes y Estado.")
                return
        elif not (mes and estado and clasificacion and tipo_ai and solicitante and fecha):
            messagebox.showwarning("Datos incompletos",
                                    "Complete Mes, Estado, Clasificación, Tipo AI, Solicitante y Fecha.")
            return

        self._actualizar_preview_codigo()
        cod_preview = self.var_codigo_preview.get()
        pregunta = (f"¿Generar y registrar únicamente el código:\n\n{cod_preview}\n\n"
                    "(no se incorporará ningún archivo)?" if solo_codigo else
                    f"¿Registrar el documento con el código:\n\n{cod_preview}?")
        if not messagebox.askyesno("Confirmar registro", pregunta):
            return

        datos = dict(
            unidad=valores["unidad"], area=valores["area"], departamento=valores["departamento"],
            tipo_proyecto=valores["tipo_proyecto"], proyecto=valores["proyecto"], fase=valores["fase"],
            disciplina=valores["disciplina"], tipo_documento=valores["tipo_documento"], anio=valores["anio"],
            mes=mes, estado=estado, clasificacion=clasificacion, tipo_ai=tipo_ai, solicitante=solicitante,
            fecha=fecha, observacion=observacion,
            version_de=doc_base["cod"] if doc_base else None,
        )

        if solo_codigo:
            try:
                cod_generado = db.registrar_solo_codigo(datos)
            except ValueError as e:
                messagebox.showerror("No se pudo registrar", str(e))
                return

            self.clipboard_clear()
            self.clipboard_append(cod_generado)
            self.update()

            matriz_ok = self._exportar_matriz_seguro() is not None
            self._refrescar_documentos()
            mensaje = (f"Código generado y registrado: {cod_generado}\n\n"
                       "(no se incorporó ningún archivo; el código se copió al portapapeles)\n\n")
            mensaje += "La matriz Excel fue actualizada." if matriz_ok else "La matriz Excel NO se pudo actualizar."
            messagebox.showinfo("Código generado", mensaje)
            self._limpiar_formulario()
            return

        nombre_original = os.path.basename(self.ruta_archivo)
        carpeta_destino = self.var_carpeta_destino.get() or STORAGE_DIR
        datos["nombre_original"] = nombre_original

        # El archivo (y, si es PDF, su Título interno = COD) se guarda desde
        # db.py con nombre temporal y solo pasa al nombre final cuando el
        # registro en la base fue exitoso; así nunca se pisa ni se borra el
        # archivo de otro documento ya registrado.
        try:
            resultado = db.registrar_documento_con_archivo(datos, self.ruta_archivo, carpeta_destino)
        except ValueError as e:
            messagebox.showerror("No se pudo registrar", str(e))
            return
        except OSError as e:
            messagebox.showerror("Error al guardar el archivo", str(e))
            return

        matriz_ok = self._exportar_matriz_seguro() is not None
        self._refrescar_documentos()

        self.clipboard_clear()
        self.clipboard_append(resultado["cod"])
        self.update()

        mensaje = (f"Código generado: {resultado['cod']}  (copiado al portapapeles)\n\n"
                   f"Archivo guardado en:\n{resultado['ruta_archivo']}\n\n")
        if resultado["titulo_pdf_actualizado"] is False:
            mensaje += "Aviso: no se pudo actualizar el título interno del PDF; se copió sin modificar.\n\n"
        if resultado["aviso"]:
            mensaje += f"Aviso: {resultado['aviso']}\n\n"
        mensaje += "La matriz Excel fue actualizada." if matriz_ok else "La matriz Excel NO se pudo actualizar."
        messagebox.showinfo("Documento registrado", mensaje)
        self._limpiar_formulario()

    def _limpiar_formulario(self):
        self.ruta_archivo = None
        self.metadatos_pdf = None
        self.var_ruta.set("")
        self.var_solo_codigo.set(False)
        self.boton_examinar.configure(state="normal")
        self.boton_carpeta_destino.configure(state="normal")
        self.entrada_solicitante.configure(state="normal")
        self.entrada_fecha.configure(state="normal")
        self.texto_observacion.configure(state="normal")
        self.combos["clasificacion"].set_habilitado(True)
        self.combos["tipo_ai"].set_habilitado(True)
        self.texto_analisis.configure(state="normal")
        self.texto_analisis.delete("1.0", "end")
        self.texto_analisis.configure(state="disabled")
        for combo in self.combos.values():
            combo.limpiar()
        self.var_anio.set("")
        self.var_mes.set("")
        self.var_solicitante.set("")
        self.var_fecha.set("")
        self.texto_observacion.delete("1.0", "end")
        self.var_modo.set("nuevo")
        self.var_filtro_version.set("")
        self.var_version_sel.set("")
        self._versiones = []
        self._ultimo_filtro = ""
        self._cambiar_modo()  # desbloquea los campos y vuelve a calcular la vista previa
        self.var_secuencial_preview.set("---")
        self.var_estado_preview.set("---")
        self.var_codigo_preview.set("(complete los campos)")

    # TAB 2: Documentos
    def _construir_tab_documentos(self):
        contenedor = ttk.Frame(self.tab_documentos, padding=10)
        contenedor.pack(fill="both", expand=True)

        barra = ttk.Frame(contenedor)
        barra.pack(fill="x", pady=(0, 8))

        self.var_busqueda = tk.StringVar()
        entrada_busqueda = ttk.Entry(barra, textvariable=self.var_busqueda, width=40)
        entrada_busqueda.pack(side="left", fill="x", expand=True)
        entrada_busqueda.bind("<Return>", lambda _e: self._refrescar_documentos())

        ttk.Button(barra, text="Buscar", command=self._refrescar_documentos).pack(side="left", padx=4)
        ttk.Button(barra, text="Ver todos", command=self._limpiar_busqueda).pack(side="left")
        ttk.Button(barra, text="Exportar / Actualizar matriz Excel",
                   command=self._exportar_matriz_y_abrir).pack(side="right")
        ttk.Button(barra, text="Eliminar documento seleccionado",
                   command=self._eliminar_documento_seleccionado).pack(side="right", padx=(0, 6))

        fila_carpeta_excel = ttk.Frame(contenedor)
        fila_carpeta_excel.pack(fill="x", pady=(0, 8))
        ttk.Label(fila_carpeta_excel, text="Matriz Excel en:", width=14).pack(side="left")
        self.var_carpeta_excel = tk.StringVar(value=ajustes.cargar_carpeta_excel())
        ttk.Entry(fila_carpeta_excel, textvariable=self.var_carpeta_excel, state="readonly").pack(
            side="left", fill="x", expand=True)
        ttk.Button(fila_carpeta_excel, text="Cambiar carpeta...",
                   command=self._elegir_carpeta_excel).pack(side="left", padx=(6, 0))

        columnas = ("cod", "departamento", "tipo_documento", "estado", "solicitante", "fecha")
        self.tabla = ttk.Treeview(contenedor, columns=columnas, show="headings", height=18)
        encabezados = {
            "cod": "COD", "departamento": "Departamento", "tipo_documento": "Tipo Documento",
            "estado": "Estado", "solicitante": "Solicitante", "fecha": "Fecha",
        }
        anchos = {"cod": 340, "departamento": 100, "tipo_documento": 110, "estado": 70,
                  "solicitante": 150, "fecha": 90}
        for col in columnas:
            self.tabla.heading(col, text=encabezados[col])
            self.tabla.column(col, width=anchos[col], anchor="w")

        scroll = ttk.Scrollbar(contenedor, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=scroll.set)
        self.tabla.pack(side="left", fill="both", expand=True)
        scroll.pack(side="left", fill="y")

        self.tabla.bind("<Double-1>", self._abrir_archivo_seleccionado)

        pie = ttk.Label(contenedor, text="Doble clic sobre un documento para abrir su archivo. "
                                          "Seleccione una fila y use \"Eliminar documento seleccionado\" "
                                          "para borrarlo (registro + archivo).")
        pie.pack(anchor="w", pady=(4, 0))

    def _limpiar_busqueda(self):
        self.var_busqueda.set("")
        self._refrescar_documentos()

    def _refrescar_documentos(self):
        for item in self.tabla.get_children():
            self.tabla.delete(item)
        filtro = self.var_busqueda.get().strip() or None
        for doc in db.listar_documentos(filtro):
            self.tabla.insert("", "end", iid=doc["cod"], values=(
                doc["cod"], doc["departamento"], doc["tipo_documento"], doc["estado"],
                doc["solicitante"], doc["fecha"],
            ))

    def _abrir_archivo_seleccionado(self, _evento=None):
        seleccion = self.tabla.selection()
        if not seleccion:
            return
        cod = seleccion[0]
        doc = db.obtener_documento_por_cod(cod)
        if doc and os.path.isfile(doc["ruta_archivo"]):
            abrir_en_explorador(doc["ruta_archivo"])
        else:
            messagebox.showwarning("Archivo no encontrado", "No se encontró el archivo en el repositorio.")

    def _elegir_carpeta_excel(self):
        carpeta_inicial = self.var_carpeta_excel.get() or ajustes.cargar_carpeta_excel()
        carpeta = filedialog.askdirectory(title="Elegir carpeta donde guardar la matriz Excel",
                                           initialdir=carpeta_inicial)
        if not carpeta:
            return
        self.var_carpeta_excel.set(carpeta)
        ajustes.guardar_carpeta_excel(carpeta)
        # si ya existía una matriz en la carpeta anterior, se conserva ahí; se
        # genera (o actualiza) una nueva en la carpeta recién elegida
        self._exportar_matriz_seguro()

    def _exportar_matriz_y_abrir(self):
        ruta = self._exportar_matriz_seguro()
        if ruta and messagebox.askyesno("Matriz actualizada", f"Matriz exportada en:\n{ruta}\n\n¿Abrirla ahora?"):
            abrir_en_explorador(ruta)

    def _eliminar_documento_seleccionado(self):
        seleccion = self.tabla.selection()
        if not seleccion:
            messagebox.showinfo("Nada seleccionado", "Seleccione primero un documento de la lista.")
            return
        cod = seleccion[0]
        doc = db.obtener_documento_por_cod(cod)
        detalle = f"\nSolicitante: {doc['solicitante']}\nFecha: {doc['fecha']}" if doc else ""

        if not messagebox.askyesno(
                "Eliminar documento",
                f"¿Eliminar definitivamente este documento?\n\n{cod}{detalle}\n\n"
                "Se borrará el registro de la base de datos, el archivo del repositorio "
                "y desaparecerá de la matriz Excel. Esta acción no se puede deshacer.\n\n"
                "Si el documento está en la matriz de activos, su fila se conserva y se "
                "marcará como «No está en la base de datos»."):
            return

        ruta_archivo = db.eliminar_documento(cod)

        if ruta_archivo and os.path.isfile(ruta_archivo):
            try:
                os.remove(ruta_archivo)
            except OSError as e:
                messagebox.showwarning(
                    "Archivo no eliminado",
                    f"El registro se borró de la base de datos, pero no se pudo eliminar "
                    f"el archivo del repositorio:\n{ruta_archivo}\n\n{e}")

        self._exportar_matriz_seguro()
        self._refrescar_documentos()
        messagebox.showinfo("Documento eliminado", f"Se eliminó el documento {cod}.")

    # TAB 3: Catálogos
    def _construir_tab_catalogos(self):
        contenedor = ttk.Frame(self.tab_catalogos, padding=10)
        contenedor.pack(fill="both", expand=True)

        izquierda = ttk.Frame(contenedor)
        izquierda.pack(side="left", fill="both", expand=True, padx=(0, 12))

        ttk.Label(izquierda, text="Catálogo:").pack(anchor="w")
        self.var_catalogo_actual = tk.StringVar()
        combo_catalogo = ttk.Combobox(izquierda, textvariable=self.var_catalogo_actual, state="readonly",
                                       values=[etiqueta for _tipo, etiqueta in TODOS_LOS_CATALOGOS], width=30)
        combo_catalogo.pack(anchor="w", pady=(0, 8))
        combo_catalogo.bind("<<ComboboxSelected>>", lambda _e: self._refrescar_lista_catalogo())
        combo_catalogo.current(0)

        marco_lista = ttk.Frame(izquierda)
        marco_lista.pack(fill="both", expand=True)

        scroll_lista = ttk.Scrollbar(marco_lista, orient="vertical")
        self.lista_catalogo = tk.Listbox(marco_lista, height=20, yscrollcommand=scroll_lista.set)
        scroll_lista.configure(command=self.lista_catalogo.yview)
        self.lista_catalogo.pack(side="left", fill="both", expand=True)
        scroll_lista.pack(side="left", fill="y")

        ttk.Button(izquierda, text="Eliminar valor seleccionado",
                   command=self._eliminar_valor_catalogo).pack(anchor="w", pady=(8, 0))

        derecha = ttk.LabelFrame(contenedor, text="Agregar valor nuevo", padding=10)
        derecha.pack(side="left", fill="y")

        ttk.Label(derecha, text="Código (ej. XYZ):").pack(anchor="w")
        self.var_nuevo_codigo = tk.StringVar()
        ttk.Entry(derecha, textvariable=self.var_nuevo_codigo, width=25).pack(pady=(0, 8))

        ttk.Label(derecha, text="Nombre / descripción:").pack(anchor="w")
        self.var_nuevo_nombre = tk.StringVar()
        ttk.Entry(derecha, textvariable=self.var_nuevo_nombre, width=25).pack(pady=(0, 8))

        ttk.Button(derecha, text="Agregar al catálogo", command=self._agregar_valor_catalogo).pack(anchor="w")

        self._refrescar_lista_catalogo()

    def _tipo_catalogo_actual(self):
        etiqueta = self.var_catalogo_actual.get()
        for tipo, et in TODOS_LOS_CATALOGOS:
            if et == etiqueta:
                return tipo
        return None

    def _refrescar_lista_catalogo(self):
        tipo = self._tipo_catalogo_actual()
        self.lista_catalogo.delete(0, "end")
        if not tipo:
            return
        for codigo, nombre in db.listar_catalogo(tipo):
            self.lista_catalogo.insert("end", f"{codigo}   -   {nombre}")

    def _agregar_valor_catalogo(self):
        tipo = self._tipo_catalogo_actual()
        codigo = self.var_nuevo_codigo.get().strip().upper()
        nombre = self.var_nuevo_nombre.get().strip()
        if not tipo:
            return
        if not codigo or not nombre:
            messagebox.showwarning("Datos incompletos", "Ingrese código y nombre.")
            return
        try:
            agregado = db.agregar_valor_catalogo(tipo, codigo, nombre)
        except ValueError as e:
            messagebox.showwarning("Código no válido", str(e))
            return
        if agregado:
            self.var_nuevo_codigo.set("")
            self.var_nuevo_nombre.set("")
            self._refrescar_lista_catalogo()
            # si el catálogo editado también se usa en el formulario de registro, refrescarlo también
            if tipo in self.combos:
                self.combos[tipo].refrescar()
        else:
            messagebox.showwarning("Código repetido", f"El código '{codigo}' ya existe en este catálogo.")

    def _eliminar_valor_catalogo(self):
        tipo = self._tipo_catalogo_actual()
        if not tipo:
            return
        seleccion = self.lista_catalogo.curselection()
        if not seleccion:
            messagebox.showinfo("Nada seleccionado", "Seleccione primero un valor de la lista.")
            return

        texto = self.lista_catalogo.get(seleccion[0])
        codigo = texto.split("   -   ", 1)[0].strip()

        n_en_uso = db.contar_documentos_con_valor_catalogo(tipo, codigo)
        aviso_uso = (
            f"\n\nAviso: {n_en_uso} documento(s) ya registrado(s) usan este valor. "
            "Su COD ya generado no cambiará; el valor solo dejará de estar disponible "
            "para elegir en registros nuevos." if n_en_uso else ""
        )
        if not messagebox.askyesno(
                "Eliminar valor de catálogo",
                f"¿Eliminar '{codigo}' del catálogo?{aviso_uso}"):
            return

        if db.eliminar_valor_catalogo(tipo, codigo):
            self._refrescar_lista_catalogo()
            if tipo in self.combos:
                self.combos[tipo].refrescar()
        else:
            messagebox.showwarning("No encontrado", "Ese valor ya no existe en el catálogo.")

def main():
    app = GestorDocumentalApp()
    app.mainloop()

if __name__ == "__main__":
    main()
