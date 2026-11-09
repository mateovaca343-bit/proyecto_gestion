#!/usr/bin/env python3
"""
Matriz de Levantamiento de Activos de Información, integrada con el
Sistema de Gestión Documental.

  Hoja 1 "Activos de Información"          -> pestañas 1, 2 y 3
  Hoja 2 "Análisis Evaluación Tratamiento"  -> pestaña 4 (riesgos del activo)

Cada activo se elige de los documentos registrados en la base de datos
(gestor_documental.db). De la base se toman, sin digitarse:
  - Unidad de negocio
  - Dirección / Departamento / Área
  - Código de activo (COD del documento)
  - Descripción (observación del documento)
Ver integracion.py.

PanelActivos es un ttk.Frame: gui.py lo muestra como una pestaña más de la
ventana principal. Este archivo también puede ejecutarse solo:
    python app_activos.py
Requiere: pip install openpyxl pillow
"""
import os
import subprocess
import sys
import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import ajustes
from activos_core import CAMPOS, CALCULADOS, PREGUNTAS, Catalogos, MatrizExcel
from integracion import FuenteDocumentos, cod_base
import plantillas_activos
from plantillas import CAMPOS_CONTINUIDAD, PlantillasTipoDocumento
from riesgos_core import (CAMPOS_RIESGO, CatalogoRiesgos, RiesgosExcel,
                          riesgo_vacio)

SI_NO = ["Sí", "No"]
TEXTOS_RIESGO = ("amenaza", "vulnerabilidad", "consecuencias", "controles", "acciones")
COLOR_NIVEL = {"bajo": "#c8e6c9", "medio": "#fff59d", "alto": "#ef9a9a"}
TAB_RIESGOS = 3
CAMPOS_BD = ("unidad", "area", "cod_doc")     # se llenan desde la base de datos (solo lectura)
# "codigo" (columna D) es el código del ACTIVO (MATDPEPRECDI001…): lo asigna la matriz al guardar.


class ComboFiltro(ttk.Combobox):
    """Combobox que filtra la lista mientras se escribe."""

    def __init__(self, master, valores=(), **kw):
        super().__init__(master, **kw)
        self.set_valores(valores)
        self.bind("<KeyRelease>", self._filtrar)

    def set_valores(self, valores):
        self._todos = list(valores)
        self["values"] = self._todos

    def _filtrar(self, ev):
        if ev.keysym in ("Up", "Down", "Return", "Escape", "Tab", "Left", "Right", "Shift_L", "Shift_R"):
            return
        t = self.get().casefold()
        self["values"] = [v for v in self._todos if t in v.casefold()] if t else self._todos


class ScrollFrame(ttk.Frame):
    """Marco con barras de desplazamiento vertical y horizontal. Coloque los widgets en `.inner`.

    La rueda del ratón se registra con bind_all(add="+") y cada marco solo
    reacciona si el cursor está sobre él. (Antes se activaba/desactivaba con
    <Enter>/<Leave> y unbind_all, lo que borraba también el scroll de la
    pestaña "Registrar documento" al estar todo en la misma ventana.)"""

    def __init__(self, master, padding=12):
        super().__init__(master)
        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0)
        vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        hsb = ttk.Scrollbar(self, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)

        self.inner = ttk.Frame(self.canvas, padding=padding)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", self._ajustar)
        self.canvas.bind("<Configure>", self._ajustar)
        self.bind_all("<MouseWheel>", self._rueda, add="+")                 # Windows / macOS
        self.bind_all("<Shift-MouseWheel>", lambda e: self._rueda(e, True), add="+")
        self.bind_all("<Button-4>", self._rueda, add="+")                   # Linux
        self.bind_all("<Button-5>", self._rueda, add="+")

    def _ajustar(self, _e=None):
        # el contenido ocupa todo el ancho/alto disponible, pero nunca menos de lo que necesita
        ancho = max(self.canvas.winfo_width(), self.inner.winfo_reqwidth())
        alto = max(self.canvas.winfo_height(), self.inner.winfo_reqheight())
        self.canvas.itemconfigure(self._win, width=ancho, height=alto)
        self.canvas.configure(scrollregion=(0, 0, self.inner.winfo_reqwidth(), self.inner.winfo_reqheight()))

    def _cursor_encima(self, e):
        try:
            w = self.winfo_containing(e.x_root, e.y_root)
        except (KeyError, tk.TclError):          # p. ej. lista desplegable de un Combobox
            return False
        while w is not None:
            if w is self:
                return True
            w = w.master
        return False

    def _rueda(self, e, horizontal=False):
        if not self.winfo_exists() or not self._cursor_encima(e):
            return
        num = getattr(e, "num", None)
        if num == 4:
            paso = -1
        elif num == 5:
            paso = 1
        elif sys.platform == "darwin":
            paso = -e.delta
        else:
            paso = -int(e.delta / 120) or (-1 if e.delta > 0 else 1)
        (self.canvas.xview_scroll if horizontal else self.canvas.yview_scroll)(paso, "units")


class PanelActivos(ttk.Frame):
    def __init__(self, master, ruta_excel=None):
        super().__init__(master)
        self.cat = Catalogos()
        ruta = ruta_excel or ajustes.cargar_ruta_activos()
        self.matriz = MatrizExcel(ruta, self.cat)
        self.cat_r = CatalogoRiesgos()
        self.riesgos = RiesgosExcel(ruta, self.cat_r)
        self.plantillas_doc = PlantillasTipoDocumento()
        self.fuente = None           # FuenteDocumentos: documentos de la base de datos
        self._filas = []             # última lectura de la hoja 1: [(fila, datos)]
        self._iniciado = False
        self._nombre_auto = ""       # último nombre / tipo propuestos desde la base
        self._tipo_auto = ""
        self.activos_r = {}          # etiqueta del combo -> datos del activo (hoja 1)
        self.r_sel = tk.StringVar()
        self.doc_sel = tk.StringVar()
        self.rw = None               # widgets del formulario de riesgo (una fila por código)
        self.fila_edicion = None
        self.v = {k: tk.StringVar() for k in CAMPOS if k not in CALCULADOS}
        self.g = {k: tk.StringVar() for k in ("fecha", "operador", "responsable", "revisado")}
        self.g["fecha"].set(date.today().strftime("%d/%m/%Y"))
        self.res = {k: tk.StringVar(value="—") for k in CALCULADOS}
        self.ruta_var = tk.StringVar(value=str(ruta))
        self.estado = tk.StringVar()

        self._construir()
        self._reset_respuestas()

    # ------------------------------------------------------------ arranque --
    def activar(self):
        """Se llama cada vez que se muestra la pestaña: la primera vez prepara
        el archivo; las siguientes recarga los documentos de la base (pudieron
        registrarse o eliminarse desde la pestaña de documentos)."""
        if self._iniciado:
            self._refrescar_lista()
            return
        self._iniciado = True
        self._arrancar()

    def _arrancar(self):
        self._cargar_fuente()
        if not self.matriz.existe() and not self._crear_matriz():
            return
        self._cargar_generales()
        self._refrescar_lista()

    def _crear_matriz(self):
        if not messagebox.askyesno("Matriz de activos no encontrada",
                                   f"No existe:\n{self.matriz.ruta}\n\n¿Crear una matriz nueva en esa ruta?"):
            return False
        try:
            self.matriz.crear_si_falta()
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo crear el archivo:\n{e}")
            return False
        return True

    def _cargar_fuente(self):
        try:
            self.fuente = FuenteDocumentos()
        except Exception as e:
            self.fuente = None
            self.estado.set(f"No se pudo leer la base de datos: {e}")
            self.cb_doc.set_valores([])
            return
        self.cb_doc.set_valores(self.fuente.etiquetas())

    # ---------------------------------------------------------- construcción --
    def _construir(self):
        # --- barra inferior: se empaqueta primero (abajo) para que los botones
        #     siempre queden visibles aunque la ventana sea pequeña
        bar = ttk.Frame(self, padding=10)
        bar.pack(side="bottom", fill="x")
        ttk.Separator(self).pack(side="bottom", fill="x")
        self.btn_guardar = ttk.Button(bar, text="Guardar activo en Excel", command=self._guardar)
        self.btn_guardar.pack(side="left")
        self.btn_limpiar = ttk.Button(bar, text="Nuevo / limpiar", command=lambda: self._limpiar(total=True))
        self.btn_limpiar.pack(side="left", padx=6)
        ttk.Label(bar, textvariable=self.estado, foreground="#1b5e20").pack(side="left", padx=12)

        top = ttk.Frame(self, padding=(10, 8, 10, 0))
        top.pack(fill="x")
        ttk.Label(top, text="Matriz de activos:").pack(side="left")
        ttk.Entry(top, textvariable=self.ruta_var, state="readonly").pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(top, text="Examinar…", command=self._elegir_archivo).pack(side="left")
        ttk.Button(top, text="Nueva…", command=self._nueva_matriz).pack(side="left", padx=(6, 0))
        ttk.Button(top, text="Abrir en Excel", command=self._abrir_excel).pack(side="left", padx=(6, 0))

        # --- datos generales
        gen = ttk.LabelFrame(self, text="Datos generales del levantamiento", padding=8)
        gen.pack(fill="x", padx=10, pady=8)
        for i, (k, txt) in enumerate([("fecha", "Fecha (dd/mm/aaaa)"),
                                      ("operador", "Operador de seguridad (unidad de negocio)"),
                                      ("responsable", "Responsable del levantamiento"),
                                      ("revisado", "Revisado por")]):
            ttk.Label(gen, text=txt).grid(row=0, column=i, sticky="w", padx=4)
            ttk.Entry(gen, textvariable=self.g[k]).grid(row=1, column=i, sticky="ew", padx=4)
            gen.columnconfigure(i, weight=1)

        # --- pestañas
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=10)
        tabs = []
        for titulo in ("1. Identificación y propiedad", "2. Valoración",
                       "3. Continuidad, acceso y ubicación", "4. Riesgos (Hoja 2)"):
            sf = ScrollFrame(self.nb)
            self.nb.add(sf, text=titulo)
            tabs.append(sf.inner)
        t5 = ttk.Frame(self.nb, padding=12)          # la lista ya tiene su propio scroll
        self.nb.add(t5, text="Activos registrados")
        self._tab_identificacion(tabs[0])
        self._tab_valoracion(tabs[1])
        self._tab_resto(tabs[2])
        self._tab_riesgos(tabs[3])
        self._tab_lista(t5)
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self._actualizar_barra())

    def _fila(self, parent, r, texto, widget, colspan=1):
        ttk.Label(parent, text=texto).grid(row=r, column=0, sticky="nw", pady=4, padx=(0, 10))
        widget.grid(row=r, column=1, sticky="ew", pady=4, columnspan=colspan)

    def _tab_identificacion(self, p):
        p.columnconfigure(1, weight=1)
        v = self.v

        # --- documento de la base de datos (de él salen unidad, área, código y descripción)
        docf = ttk.Frame(p)
        docf.columnconfigure(0, weight=1)
        self.cb_doc = ComboFiltro(docf, [], textvariable=self.doc_sel)
        self.cb_doc.grid(row=0, column=0, sticky="ew")
        self.cb_doc.bind("<<ComboboxSelected>>", lambda e: self._al_elegir_documento())
        self.cb_doc.bind("<Return>", lambda e: self._al_elegir_documento())
        ttk.Button(docf, text="↻", width=3, command=self._recargar_documentos).grid(row=0, column=1, padx=(6, 0))
        self.lbl_doc = ttk.Label(p, text="Escriba parte del código u observación para filtrar y elija el documento.",
                                 foreground="#555", wraplength=760, justify="left")

        self.cb_proceso = ComboFiltro(p, self.cat.procesos, textvariable=v["proceso"])
        self.cb_tipo = ttk.Combobox(p, textvariable=v["tipo"], values=self.cat.nombres_tipos(), state="readonly")
        self.cb_tipo.bind("<<ComboboxSelected>>", self._al_cambiar_tipo)
        self.lbl_tipo = ttk.Label(p, text="", foreground="#555", wraplength=760, justify="left")
        self.txt_desc = tk.Text(p, height=4, wrap="word", font=("TkDefaultFont", 10))

        self._fila(p, 0, "Documento (base de datos) *", docf)
        self.lbl_doc.grid(row=1, column=1, sticky="w")
        self._fila(p, 2, "Unidad de negocio", ttk.Entry(p, textvariable=v["unidad"], state="readonly"))
        self._fila(p, 3, "Dirección / Departamento / Área", ttk.Entry(p, textvariable=v["area"], state="readonly"))
        self._fila(p, 4, "COD (código del documento)", ttk.Entry(p, textvariable=v["cod_doc"], state="readonly"))
        self._fila(p, 5, "Código de activo\n(se asigna al guardar)", ttk.Entry(p, textvariable=v["codigo"], state="readonly"))
        self._fila(p, 6, "Descripción\n(observación del documento)", self.txt_desc)
        ttk.Separator(p).grid(row=7, column=0, columnspan=2, sticky="ew", pady=8)
        self._fila(p, 8, "Proceso asociado", self.cb_proceso)
        self._fila(p, 9, "Tipo de activo *", self.cb_tipo)
        self.lbl_tipo.grid(row=10, column=1, sticky="w")
        self._fila(p, 11, "Nombre del activo *", ttk.Entry(p, textvariable=v["nombre"]))
        ttk.Separator(p).grid(row=12, column=0, columnspan=2, sticky="ew", pady=8)
        self._fila(p, 13, "Propietario (dueño)", ttk.Entry(p, textvariable=v["propietario"]))
        self._fila(p, 14, "Custodio (administra)", ttk.Entry(p, textvariable=v["custodio"]))
        self._fila(p, 15, "Responsable (utiliza/gestiona)", ttk.Entry(p, textvariable=v["responsable"]))

    def _tab_valoracion(self, p):
        for i in range(3):
            p.columnconfigure(i, weight=1, uniform="v")
        auto = ttk.Frame(p)
        auto.grid(row=0, column=0, columnspan=3, sticky="ew", padx=5, pady=(0, 8))
        ttk.Button(auto, text="Autorrellenar según tipo de documento",
                   command=self._autorrellenar_valoracion).pack(side="left")
        ttk.Label(auto, text="Propone las 12 respuestas según el tipo de documento (Acta, Informe, Oficio…). "
                             "Editables en plantillas_tipo_documento.json.", foreground="#555",
                  wraplength=650, justify="left").pack(side="left", padx=8)
        grupos = [("Confidencialidad", 0, 4), ("Integridad", 4, 8), ("Disponibilidad", 8, 12)]
        for col, (titulo, a, b) in enumerate(grupos):
            lf = ttk.LabelFrame(p, text=titulo, padding=8)
            lf.grid(row=1, column=col, sticky="nsew", padx=5)
            lf.columnconfigure(0, weight=1)
            for j, idx in enumerate(range(a, b)):
                ttk.Label(lf, text=PREGUNTAS[idx], wraplength=250, justify="left").grid(row=j, column=0, sticky="w", pady=6)
                valores = self.cat.rto if idx == 8 else SI_NO
                cb = ttk.Combobox(lf, textvariable=self.v[f"q{idx + 1}"], values=valores, state="readonly", width=11)
                cb.grid(row=j, column=1, padx=(8, 0))
                cb.bind("<<ComboboxSelected>>", lambda e: self._recalcular())

        r = ttk.LabelFrame(p, text="Resultado (se calcula solo)", padding=10)
        r.grid(row=2, column=0, columnspan=3, sticky="ew", pady=14, padx=5)
        etiquetas = [("val_c", "Confidencialidad"), ("val_i", "Integridad"), ("val_d", "Disponibilidad"),
                     ("total", "Total propiedades"), ("clasificacion", "Clasificación final"),
                     ("importancia", "Importancia del activo")]
        for i, (k, txt) in enumerate(etiquetas):
            r.columnconfigure(i, weight=1)
            ttk.Label(r, text=txt).grid(row=0, column=i)
            ttk.Label(r, textvariable=self.res[k], font=("TkDefaultFont", 13, "bold")).grid(row=1, column=i, pady=4)
        self.lbl_aviso = ttk.Label(p, text="", foreground="#b71c1c", wraplength=900, justify="left")
        self.lbl_aviso.grid(row=3, column=0, columnspan=3, sticky="w", padx=5)

    def _tab_resto(self, p):
        p.columnconfigure(1, weight=1)
        v = self.v
        auto = ttk.Frame(p)
        auto.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Button(auto, text="Llenar según tipo de documento", command=self._llenar_continuidad).pack(side="left")
        ttk.Label(auto, text="Propone los valores de esta pestaña según el tipo de documento "
                             "(Acta, Informe, Oficio…). Editables en plantillas_activos.py.",
                  foreground="#555").pack(side="left", padx=8)
        campos = [
            ("CONTINUIDAD", None),
            ("Impacto por divulgación, alteración o uso no autorizado", "aa"),
            ("Dependencia operacional", "ab"),
            ("Entorno", "ac"),
            ("Activo crítico", "ad"),
            ("ACCESO", None),
            ("Usuarios con acceso", "usuarios"),
            ("Permisos de acceso (L, E, M; servicio: S, A, AP, M, N, SU, H)", "permisos"),
            ("UBICACIÓN", None),
            ("Físico (oficina, archivo, caja fuerte…)", "fisico"),
            ("Electrónico (servidor, BD, sistema… / IP fija)", "electronico"),
        ]
        for r, (txt, k) in enumerate(campos, start=1):
            if k is None:
                ttk.Label(p, text=txt, font=("TkDefaultFont", 10, "bold"), foreground="#1f4e79"
                          ).grid(row=r, column=0, columnspan=2, sticky="w", pady=(12, 2))
            else:
                self._fila(p, r, txt, ttk.Entry(p, textvariable=v[k]))

    # ------------------------------------------------ pestaña 4: riesgos ------
    def _tab_riesgos(self, p):
        p.columnconfigure(1, weight=1)
        p.rowconfigure(2, weight=1)
        ttk.Label(p, text="Activo (código — nombre) *").grid(row=0, column=0, sticky="w", padx=(0, 10))
        self.cb_activo_r = ComboFiltro(p, [], textvariable=self.r_sel)
        self.cb_activo_r.grid(row=0, column=1, sticky="ew")
        self.cb_activo_r.bind("<<ComboboxSelected>>", lambda e: self._al_elegir_activo_r())
        self.cb_activo_r.bind("<Return>", lambda e: self._al_elegir_activo_r())
        ttk.Button(p, text="Llenar según tipo de documento", command=self._llenar_riesgo).grid(
            row=0, column=2, padx=(6, 0))
        self.lbl_activo_r = ttk.Label(p, text="Elija un activo guardado en la hoja 1 (debe tener código).",
                                      foreground="#555")
        self.lbl_activo_r.grid(row=1, column=0, columnspan=3, sticky="w", pady=(4, 6))
        f = ttk.Frame(p)
        f.grid(row=2, column=0, columnspan=3, sticky="nsew")
        self.rw = self._form_riesgo(f)

    def _form_riesgo(self, f):
        w = {}
        f.columnconfigure(0, weight=1)
        f.columnconfigure(1, weight=1)

        an = ttk.LabelFrame(f, text="Análisis del riesgo", padding=6)
        an.grid(row=0, column=0, columnspan=2, sticky="ew")
        for i, (k, t) in enumerate([("amenaza", "Amenaza *"), ("vulnerabilidad", "Vulnerabilidad"),
                                    ("consecuencias", "Consecuencias"), ("controles", "Controles existentes")]):
            fila, col = divmod(i, 2)
            an.columnconfigure(col, weight=1)
            ttk.Label(an, text=t).grid(row=fila * 2, column=col, sticky="w", padx=4)
            w[k] = tk.Text(an, height=3, wrap="word", font=("TkDefaultFont", 10))
            w[k].grid(row=fila * 2 + 1, column=col, sticky="ew", padx=4, pady=(0, 6))

        def bloque_nivel(titulo, col, kp, ki, kn):
            lf = ttk.LabelFrame(f, text=titulo, padding=6)
            lf.grid(row=1, column=col, sticky="nsew", pady=6, padx=(0, 4) if col == 0 else (4, 0))
            for j, (k, t, esc) in enumerate([(kp, "Probabilidad", self.cat_r.probabilidad),
                                             (ki, "Impacto", self.cat_r.impacto)]):
                ttk.Label(lf, text=t).grid(row=0, column=j * 2, padx=4)
                w[k] = tk.StringVar()
                cb = ttk.Combobox(lf, textvariable=w[k], values=[""] + self.cat_r.etiquetas(esc),
                                  state="readonly", width=10)
                cb.grid(row=0, column=j * 2 + 1, padx=4)
                cb.bind("<<ComboboxSelected>>", lambda e, ww=w: self._recalcular_riesgo(ww))
            ttk.Label(lf, text="Nivel").grid(row=0, column=4, padx=(12, 4))
            w[kn] = tk.StringVar()
            w[f"lbl_{kn}"] = tk.Label(lf, textvariable=w[kn], width=10, relief="groove",
                                      font=("TkDefaultFont", 10, "bold"))
            w[f"lbl_{kn}"].grid(row=0, column=5)

        bloque_nivel("Evaluación (riesgo actual)", 0, "prob", "impacto", "nivel")
        bloque_nivel("Riesgo residual (después del tratamiento)", 1, "prob_res", "imp_res", "nivel_res")

        tr = ttk.LabelFrame(f, text="Tratamiento del riesgo", padding=6)
        tr.grid(row=2, column=0, columnspan=2, sticky="ew")
        for c in (1, 3):
            tr.columnconfigure(c, weight=1)
        w["tratamiento"], w["tipo_control"] = tk.StringVar(), tk.StringVar()
        w["responsable"], w["areas"] = tk.StringVar(), tk.StringVar()
        ttk.Label(tr, text="Opción de tratamiento").grid(row=0, column=0, sticky="w", padx=4)
        ttk.Combobox(tr, textvariable=w["tratamiento"], values=[""] + self.cat_r.tratamiento,
                     state="readonly").grid(row=0, column=1, sticky="ew", padx=4, pady=3)
        ttk.Label(tr, text="Tipo de control").grid(row=0, column=2, sticky="w", padx=4)
        ttk.Combobox(tr, textvariable=w["tipo_control"], values=[""] + self.cat_r.tipo_control,
                     state="readonly").grid(row=0, column=3, sticky="ew", padx=4, pady=3)
        ttk.Label(tr, text="Responsable").grid(row=1, column=0, sticky="w", padx=4)
        ttk.Entry(tr, textvariable=w["responsable"]).grid(row=1, column=1, sticky="ew", padx=4, pady=3)
        ttk.Label(tr, text="Áreas que participan").grid(row=1, column=2, sticky="w", padx=4)
        ttk.Entry(tr, textvariable=w["areas"]).grid(row=1, column=3, sticky="ew", padx=4, pady=3)
        ttk.Label(tr, text="Acciones de tratamiento\n(controles a implementar)").grid(row=2, column=0, sticky="nw", padx=4)
        w["acciones"] = tk.Text(tr, height=3, wrap="word", font=("TkDefaultFont", 10))
        w["acciones"].grid(row=2, column=1, columnspan=3, sticky="ew", padx=4, pady=3)
        return w

    def _tab_lista(self, p):
        p.rowconfigure(0, weight=1)
        p.columnconfigure(0, weight=1)
        cols = ("fila", "codigo", "cod_doc", "nombre", "tipo", "unidad", "clasificacion", "riesgos", "bd")
        self.tree = ttk.Treeview(p, columns=cols, show="headings", selectmode="browse")
        for c, t, w in [("fila", "Fila", 50), ("codigo", "Código activo", 120), ("cod_doc", "COD documento", 300),
                        ("nombre", "Nombre", 220),
                        ("tipo", "Tipo", 150), ("unidad", "Unidad", 130), ("clasificacion", "Clasificación", 100),
                        ("riesgos", "Riesgo", 60), ("bd", "En base de datos", 110)]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="w")
        self.tree.tag_configure("actualizar", background="#fff8e1")
        self.tree.tag_configure("huerfano", background="#ffebee")
        sb = ttk.Scrollbar(p, orient="vertical", command=self.tree.yview)
        hb = ttk.Scrollbar(p, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb.set, xscrollcommand=hb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")
        hb.grid(row=1, column=0, sticky="ew")
        self.tree.bind("<Double-1>", lambda e: self._cargar_seleccion())
        b = ttk.Frame(p)
        b.grid(row=2, column=0, columnspan=2, sticky="w", pady=8)
        ttk.Button(b, text="Cargar para editar (doble clic)", command=self._cargar_seleccion).pack(side="left")
        ttk.Button(b, text="Registrar riesgos (Hoja 2)", command=self._ir_a_riesgos).pack(side="left", padx=6)
        ttk.Button(b, text="Eliminar fila", command=self._eliminar_seleccion).pack(side="left", padx=6)
        ttk.Button(b, text="Sincronizar con base de datos", command=self._sincronizar).pack(side="left", padx=6)
        ttk.Button(b, text="Refrescar", command=self._refrescar_lista).pack(side="left")
        ttk.Label(p, text="«Actualizar»: el documento tiene una versión más reciente o cambió su observación/"
                          "catálogos en la base. «No»: el documento ya no existe en la base.",
                  foreground="#555").grid(row=3, column=0, columnspan=2, sticky="w")

    def _actualizar_barra(self):
        """La barra inferior guarda el activo (hoja 1) o los riesgos (hoja 2) según la pestaña."""
        if self.nb.index("current") == TAB_RIESGOS:
            self.btn_guardar.config(text="Guardar riesgos en Excel (Hoja 2)", command=self._guardar_riesgos)
            self.btn_limpiar.config(text="Limpiar riesgos", command=self._limpiar_riesgos)
        else:
            txt = (f"Actualizar fila {self.fila_edicion}" if self.fila_edicion is not None
                   else "Guardar activo en Excel")
            self.btn_guardar.config(text=txt, command=self._guardar)
            self.btn_limpiar.config(text="Nuevo / limpiar", command=lambda: self._limpiar(total=True))

    # ------------------------------------------------------------- riesgos --
    @staticmethod
    def _r_get(w):
        d = {}
        for k in CAMPOS_RIESGO:
            x = w[k]
            d[k] = x.get("1.0", "end").strip() if isinstance(x, tk.Text) else x.get().strip()
        return d

    def _r_set(self, w, d):
        for k in CAMPOS_RIESGO:
            x, val = w[k], d.get(k, "") or ""
            if isinstance(x, tk.Text):
                x.delete("1.0", "end")
                x.insert("1.0", val)
            else:
                x.set(val)
        self._recalcular_riesgo(w)

    def _recalcular_riesgo(self, w):
        for kp, ki, kn in (("prob", "impacto", "nivel"), ("prob_res", "imp_res", "nivel_res")):
            n = self.cat_r.nivel(w[kp].get(), w[ki].get()) or ""
            w[kn].set(n)
            color = next((c for clave, c in COLOR_NIVEL.items() if clave in n.casefold()), "#f0f0f0")
            w[f"lbl_{kn}"].config(bg=color)

    def _limpiar_riesgos(self):
        self._r_set(self.rw, {})

    def _refrescar_activos_r(self, filas):
        self.activos_r = {f"{d['codigo']} — {d['nombre']}": d for _, d in filas if d["codigo"]}
        self.cb_activo_r.set_valores(sorted(self.activos_r))
        if self.r_sel.get() and self.r_sel.get() not in self.activos_r:
            self.r_sel.set("")
            self._limpiar_riesgos()

    def _activo_r(self):
        d = self.activos_r.get(self.r_sel.get().strip())
        if d is None:                                   # permite escribir solo el código
            t = self.r_sel.get().strip().split(" — ")[0]
            d = next((x for x in self.activos_r.values() if x["codigo"] == t), None)
        return d

    def _al_elegir_activo_r(self):
        d = self._activo_r()
        if d is None:
            self.lbl_activo_r.config(text="Ese activo no existe en la hoja 1 (o no tiene código).")
            return
        self.r_sel.set(f"{d['codigo']} — {d['nombre']}")
        try:
            r = self.riesgos.leer(d["codigo"])
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer la hoja 2:\n{e}")
            return
        self._mostrar_aviso_riesgos()
        self._r_set(self.rw, r)
        estado = "registrado" if not riesgo_vacio(r) else "sin registrar"
        self.lbl_activo_r.config(text=f"Proceso: {d['proceso'] or '—'}   |   Clasificación: "
                                      f"{d['clasificacion'] or '—'}   |   Riesgo: {estado}")

    def _mostrar_aviso_riesgos(self):
        """Muestra (una vez) el aviso de conversión del formato antiguo de la hoja 2."""
        if self.riesgos.aviso:
            messagebox.showinfo("Hoja 2 actualizada", self.riesgos.aviso)
            self.riesgos.aviso = ""

    def _ir_a_riesgos(self):
        sel = self.tree.selection()
        if not sel:
            return
        d = self.matriz.leer(int(sel[0]))
        if not d["codigo"]:
            messagebox.showwarning("Sin código", "El activo no tiene código. Edítelo y genere uno primero.")
            return
        self.r_sel.set(f"{d['codigo']} — {d['nombre']}")
        self._al_elegir_activo_r()
        self.nb.select(TAB_RIESGOS)

    def _guardar_riesgos(self):
        d = self._activo_r()
        if d is None:
            messagebox.showwarning("Falta activo", "Elija de la lista el activo al que pertenecen los riesgos.")
            return
        r = self._r_get(self.rw)
        if not riesgo_vacio(r) and not r["amenaza"]:
            messagebox.showwarning("Falta dato", "Escriba la amenaza.")
            return
        try:
            if riesgo_vacio(r):
                if not messagebox.askyesno("Sin riesgo", "El formulario está vacío. "
                                           "¿Borrar la fila de este activo en la hoja 2?"):
                    return
                self.riesgos.borrar(d["codigo"])
                self.estado.set(f"✔ Fila de {d['codigo']} eliminada de la hoja 2")
            else:
                self.matriz.guardar_generales({k: var.get().strip() for k, var in self.g.items()})
                fila = self.riesgos.guardar(d["codigo"], d["nombre"], d["proceso"], r, d.get("cod_doc", ""))
                self.estado.set(f"✔ Riesgo de {d['codigo']} guardado en la hoja 2 (fila {fila})")
        except PermissionError:
            messagebox.showerror("Archivo en uso", "Cierre el Excel (está abierto) e intente de nuevo.")
            return
        except Exception as e:
            messagebox.showerror("Error al guardar", str(e))
            return
        self._refrescar_lista()
        self._al_elegir_activo_r()

    # ------------------------------------------- documentos (base de datos) --
    def _recargar_documentos(self):
        actual = self.doc_sel.get()
        self._cargar_fuente()
        self.doc_sel.set(actual)
        n = len(self.fuente.docs) if self.fuente else 0
        self.estado.set(f"{n} documento(s) disponibles en la base de datos")

    def _fila_de_documento(self, codigo):
        """Fila de la hoja 1 que ya tiene este documento (cualquier versión), o None."""
        base = cod_base(codigo)
        for fila, d in self._filas:
            if d["cod_doc"] and cod_base(d["cod_doc"]) == base:
                return fila
        return None

    def _al_elegir_documento(self):
        doc = self.fuente.buscar(self.doc_sel.get()) if self.fuente else None
        if doc is None:
            self.lbl_doc.config(text="Ese documento no existe en la base de datos. Elíjalo de la lista "
                                     "(use ↻ si lo acaba de registrar).")
            return
        if not self.fuente.es_seleccionable(doc):
            self.lbl_doc.config(text="⚠ Ese documento no está Aprobado ni Aprobado para ejecución, "
                                     "por lo que no puede registrarse como activo. Elija otro de la lista.")
            return
        fila = self._fila_de_documento(doc["cod"])
        if fila is not None and fila != self.fila_edicion:
            if messagebox.askyesno("Activo ya registrado",
                                   f"El documento {doc['cod']} ya está en la matriz (fila {fila}).\n"
                                   "Cada código solo puede tener una fila.\n\n¿Cargar esa fila para editarla?"):
                self._cargar_fila(fila)
            else:
                actual = self.fuente.buscar(self.v["cod_doc"].get())     # volver al documento que estaba
                self.doc_sel.set(self.fuente.etiqueta(actual) if actual else self.v["cod_doc"].get())
            return
        self._aplicar_documento(doc)

    def _aplicar_documento(self, doc):
        """Llena unidad, área, código y descripción con los datos de la base;
        propone nombre y tipo de activo si el usuario no los cambió."""
        datos = self.fuente.datos_activo(doc)
        for k in CAMPOS_BD:
            self.v[k].set(datos[k])
        self._poner_descripcion(datos["descripcion"])
        self.doc_sel.set(self.fuente.etiqueta(doc))

        nombre = self.fuente.nombre_sugerido(doc)
        if not self.v["nombre"].get().strip() or self.v["nombre"].get() == self._nombre_auto:
            self.v["nombre"].set(nombre)
            self._nombre_auto = nombre
        tipo = self.fuente.tipo_activo_sugerido(doc, self.cat)
        if tipo and (not self.v["tipo"].get() or self.v["tipo"].get() == self._tipo_auto):
            self.v["tipo"].set(tipo)
            self._tipo_auto = tipo
            self._mostrar_desc_tipo()

        extra = [f"Estado: {doc['estado']}"]
        if doc.get("clasificacion"):
            extra.append(f"Clasificación documental: {doc['clasificacion']}")
        if doc.get("solicitante"):
            extra.append(f"Solicitante: {doc['solicitante']}")
        if doc.get("fecha"):
            extra.append(f"Fecha: {doc['fecha']}")
        self.lbl_doc.config(text="   |   ".join(extra))

    def _poner_descripcion(self, texto):
        self.txt_desc.delete("1.0", "end")
        self.txt_desc.insert("1.0", texto or "")

    def _sincronizar(self):
        """Actualiza en la hoja 1 (y en la hoja 2) los activos cuyo documento
        cambió en la base: nueva versión (otro COD), observación o nombres de
        unidad/área/departamento."""
        if not self.matriz.existe():
            return
        self._cargar_fuente()
        if self.fuente is None:
            return
        try:
            filas = self.matriz.listar()
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el Excel:\n{e}")
            return
        cambios, huerfanos = self.fuente.cambios_pendientes(filas)
        nota = ""
        if huerfanos:
            nota = ("\n\nNo están en la base de datos (no se modifican):\n• " +
                    "\n• ".join(f"fila {f}: {c}" for f, c in huerfanos[:10]) +
                    ("\n• …" if len(huerfanos) > 10 else ""))
        if not cambios:
            messagebox.showinfo("Sincronizar", "Todos los activos coinciden con la base de datos." + nota)
            return
        nombres = {"unidad": "unidad", "area": "área", "cod_doc": "COD documento", "descripcion": "descripción"}
        lineas = [f"fila {f}: {viejo}" + (f" → {dif['cod_doc']}" if "cod_doc" in dif else "") +
                  f"  ({', '.join(nombres[k] for k in dif)})" for f, viejo, dif in cambios[:15]]
        if len(cambios) > 15:
            lineas.append(f"… y {len(cambios) - 15} más")
        if not messagebox.askyesno("Sincronizar con base de datos",
                                   f"Se actualizarán {len(cambios)} activo(s):\n• " + "\n• ".join(lineas) + nota +
                                   "\n\n¿Continuar?"):
            return
        errores = []
        datos_fila = dict(filas)
        try:
            self.matriz.actualizar_campos({f: dif for f, _viejo, dif in cambios})
            # La hoja 2 se enlaza por el código del ACTIVO (columna D); lo que cambia es el
            # COD del documento (columna B de la hoja 2).
            mapa = {datos_fila[f]["codigo"]: dif["cod_doc"] for f, _viejo, dif in cambios
                    if "cod_doc" in dif and datos_fila[f]["codigo"]}
            if mapa:
                self.riesgos.sincronizar_cod(mapa)
        except PermissionError:
            messagebox.showerror("Archivo en uso", "Cierre el Excel (está abierto) e intente de nuevo.")
            return
        except Exception as e:
            messagebox.showerror("Error al sincronizar", str(e))
            return
        if errores:
            messagebox.showwarning("Hoja 2", "Algunos códigos no se pudieron cambiar en la hoja 2:\n• " +
                                   "\n• ".join(errores))
        self.estado.set(f"✔ {len(cambios)} activo(s) sincronizado(s) con la base de datos")
        self._refrescar_lista()

    # ------------------------------------ plantillas por tipo de documento --
    def _tipo_documento_de(self, codigo):
        """(cod_tipo, nom_tipo, motivo). Si falla, recarga la base una vez y reintenta."""
        for intento in range(2):
            if self.fuente is None or intento == 1:
                self._cargar_fuente()
            if self.fuente is None:
                return "", "", "No se pudo leer la base de datos de documentos."
            cod, nom = self.fuente.tipo_documento(codigo)
            if cod:
                return cod, nom, ""
        return "", "", self.fuente.diagnosticar(codigo)

    def _plantilla_para(self, activo):
        """(código del tipo de documento, descripción del origen) para el
        activo, o (None, motivo) si no se puede determinar el tipo."""
        codigo_activo = (activo.get("cod_doc") or "").strip()     # COD del documento (columna E)
        if not codigo_activo:
            return None, ("Este activo no tiene COD de documento (columna E). Cárguelo para editar, "
                          "vuelva a elegir el documento en la pestaña 1 y guarde.")
        cod_tipo, nom_tipo, motivo = self._tipo_documento_de(codigo_activo)
        if not cod_tipo:
            return None, "No se pudo determinar el tipo de documento de este activo.\n\n" + motivo
        if plantillas_activos.tiene_plantilla(cod_tipo):
            origen = f"tipo de documento {cod_tipo} - {nom_tipo}"
        else:
            origen = f"tipo de documento {cod_tipo} - {nom_tipo} (plantilla por defecto)"
        return cod_tipo, origen

    @staticmethod
    def _preguntar_reemplazo(ocupados):
        """True = reemplazar todo, False = solo vacíos, None = cancelar."""
        if not ocupados:
            return True
        return messagebox.askyesnocancel(
            "Campos con datos",
            f"{len(ocupados)} campo(s) ya tienen datos: {', '.join(ocupados)}.\n\n"
            "Sí = reemplazarlos con la plantilla\nNo = llenar solo los campos vacíos\nCancelar = no hacer nada")

    def _llenar_continuidad(self):
        activo = self._datos()
        codigo, origen = self._plantilla_para(activo)
        if codigo is None:
            messagebox.showinfo("Sin plantilla", origen)
            return
        plantilla = plantillas_activos.obtener_plantilla(codigo, "resto")
        valores = {k: plantilla[k] for k in CAMPOS_CONTINUIDAD if plantilla.get(k)}
        if not valores:
            messagebox.showinfo("Sin plantilla", f"La plantilla {codigo} no define valores de continuidad.")
            return
        ocupados = [k for k in valores if self.v[k].get().strip() and self.v[k].get().strip() != valores[k]]
        reemplazar = self._preguntar_reemplazo(ocupados)
        if reemplazar is None:
            return
        n = 0
        for k, val in valores.items():
            if k in CAMPOS_CONTINUIDAD and (reemplazar or not self.v[k].get().strip()):
                self.v[k].set(val)
                n += 1
        self.estado.set(f"✔ {n} campo(s) de continuidad/acceso/ubicación llenados ({origen}). "
                        "Revíselos y guarde el activo.")

    def _autorrellenar_valoracion(self):
        """Pone las respuestas de la pestaña Valoración según el tipo de documento."""
        if self.plantillas_doc.error:
            messagebox.showinfo("Sin plantillas", self.plantillas_doc.error)
            return
        codigo_activo = self.v["cod_doc"].get().strip()
        if not codigo_activo:
            messagebox.showinfo("Falta el documento", "Primero elija el documento en la pestaña 1.")
            self.nb.select(0)
            return
        cod_tipo, nom_tipo, motivo = self._tipo_documento_de(codigo_activo)
        if not cod_tipo:
            messagebox.showinfo("Sin tipo de documento",
                                "No se pudo determinar el tipo de documento de este activo.\n\n" + motivo)
            return
        plantilla, es_defecto = self.plantillas_doc.resolver(cod_tipo)
        if plantilla is None:
            messagebox.showinfo("Sin plantilla",
                                f"No hay plantilla para el tipo de documento «{cod_tipo} - {nom_tipo}».\n"
                                f"Plantillas disponibles: {', '.join(self.plantillas_doc.codigos()) or 'ninguna'}.")
            return
        respuestas, avisos = self.plantillas_doc.respuestas(plantilla, self.cat)
        if not respuestas:
            messagebox.showwarning("Plantilla no válida", "\n".join(avisos))
            return
        # ¿el usuario ya respondió algo distinto a los valores iniciales y a la plantilla?
        cambiadas = [f"pregunta {k[1:]}" for k, val in respuestas.items()
                     if self.v[k].get() not in ("", "No", val)]
        if cambiadas and not messagebox.askyesno(
                "Valoración con respuestas",
                f"Ya hay respuestas marcadas ({', '.join(cambiadas)}).\n\n"
                "¿Reemplazar todas las respuestas con la plantilla del tipo de documento?"):
            return
        for k, val in respuestas.items():
            self.v[k].set(val)
        self._recalcular()
        origen = f"{cod_tipo} - {nom_tipo}" + (" (plantilla por defecto)" if es_defecto else "")
        if avisos:
            messagebox.showwarning("Revise la plantilla", "\n".join(avisos))
        self.estado.set(f"✔ Valoración propuesta según el tipo de documento {origen}. "
                        "Revísela y guarde el activo.")

    def _llenar_riesgo(self):
        activo = self._activo_r()
        if activo is None:
            messagebox.showwarning("Falta activo", "Elija primero el activo al que pertenece el riesgo.")
            return
        codigo, origen = self._plantilla_para(activo)
        if codigo is None:
            messagebox.showinfo("Sin plantilla", origen)
            return
        valores, avisos = plantillas_activos.riesgo_validado(codigo, self.cat_r)
        if not valores:
            messagebox.showinfo("Sin plantilla", f"La plantilla {codigo} no define valores de riesgo.")
            return
        actual = self._r_get(self.rw)
        ocupados = [k for k in valores if actual.get(k) and actual[k] != valores[k]]
        reemplazar = self._preguntar_reemplazo(ocupados)
        if reemplazar is None:
            return
        for k, val in valores.items():
            if reemplazar or not actual.get(k):
                actual[k] = val
        self._r_set(self.rw, actual)
        if avisos:
            messagebox.showwarning("Plantilla incompleta", "\n".join(avisos))
        self.estado.set(f"✔ Riesgo propuesto ({origen}). Revíselo y pulse «Guardar riesgos».")

    # --------------------------------------------------------------- eventos --
    def _al_cambiar_tipo(self, _e=None):
        self._mostrar_desc_tipo()

    def _mostrar_desc_tipo(self):
        _, desc = self.cat.tipo_info(self.v["tipo"].get())
        self.lbl_tipo.config(text=desc)

    def _reset_respuestas(self):
        for i in range(1, 13):
            self.v[f"q{i}"].set("" if i == 9 else "No")
        self._recalcular()

    def _recalcular(self):
        r, avisos = self.cat.calcular(self._datos())
        for k in CALCULADOS:
            self.res[k].set("—" if r[k] is None else str(r[k]))
        self.lbl_aviso.config(text="\n".join(avisos))
        return r, avisos

    # ----------------------------------------------------------------- datos --
    def _datos(self):
        d = {k: var.get().strip() for k, var in self.v.items()}
        d["descripcion"] = self.txt_desc.get("1.0", "end").strip()
        return d

    def _poner_datos(self, d):
        for k, var in self.v.items():
            var.set(d.get(k, ""))
        self._poner_descripcion(d.get("descripcion", ""))
        self._mostrar_desc_tipo()
        self._recalcular()

    def _validar(self, d):
        if not d["cod_doc"]:
            messagebox.showwarning("Falta el documento",
                                   "Elija el documento de la base de datos (pestaña 1). De él se toman la "
                                   "unidad, el área, el código y la descripción.")
            self.nb.select(0)
            return False
        faltan = [n for k, n in [("tipo", "Tipo de activo"), ("nombre", "Nombre del activo")] if not d[k]]
        if faltan:
            messagebox.showwarning("Faltan datos", "Complete: " + ", ".join(faltan))
            self.nb.select(0)
            return False
        if d["proceso"] and d["proceso"] not in self.cat.procesos:
            messagebox.showwarning("Proceso no válido", "Elija el proceso de la lista.")
            return False
        if not d["q9"]:
            messagebox.showwarning("Falta dato", "Seleccione el tiempo máximo tolerable de interrupción (pestaña Valoración).")
            self.nb.select(1)
            return False
        if self.fuente is not None and d["cod_doc"]:
            doc_v = self.fuente.buscar(d["cod_doc"])
            if doc_v is not None and not self.fuente.es_seleccionable(doc_v):
                # Una fila ya guardada con el mismo documento se puede seguir editando
                # aunque el documento haya cambiado de estado; un documento NUEVO no.
                previo = ""
                if self.fila_edicion is not None:
                    previo = (self.matriz.leer(self.fila_edicion).get("cod_doc") or "").strip()
                if not previo or cod_base(previo) != cod_base(d["cod_doc"]):
                    messagebox.showwarning(
                        "Documento no aprobado",
                        f"El documento {d['cod_doc']} no está Aprobado ni Aprobado para ejecución.\n\n"
                        "Solo se pueden registrar como activos documentos aprobados.")
                    self.nb.select(0)
                    return False
        if self.fuente is not None and self.fuente.buscar(d["cod_doc"]) is None and not messagebox.askyesno(
                "Documento no encontrado",
                f"El código {d['cod_doc']} ya no corresponde a ningún documento de la base de datos.\n\n"
                "¿Guardar de todos modos?"):
            return False
        return True

    # ------------------------------------------------------------- acciones --
    def _guardar(self):
        d = self._datos()
        if not self._validar(d):
            return
        if not self.matriz.existe() and not self._crear_matriz():
            return
        _, avisos = self._recalcular()
        if avisos and not messagebox.askyesno(
                "Valoración incompleta", "\n".join(avisos) + "\n\nSe guardará sin ese valor. ¿Continuar?"):
            return
        try:
            self._filas = self.matriz.listar()
        except Exception:
            pass
        otra = self._fila_de_documento(d["cod_doc"])
        if otra is not None and otra != self.fila_edicion:
            messagebox.showwarning("Documento repetido",
                                   f"El documento {d['cod_doc']} ya está en la matriz (fila {otra}). "
                                   "Cada código solo puede tener una fila: edite esa fila.")
            return
        try:
            anterior = self.matriz.leer(self.fila_edicion) if self.fila_edicion is not None else None
            self.matriz.guardar_generales({k: var.get().strip() for k, var in self.g.items()})
            fila = self.matriz.escribir(d, self.fila_edicion)
            if anterior:            # mantener sincronizada la hoja 2 si cambió código/nombre/proceso/COD
                guardado = self.matriz.leer(fila)        # el código de activo puede haberse regenerado
                self.riesgos.actualizar_activo(anterior["codigo"], guardado["codigo"], d["nombre"],
                                               d["proceso"], d["cod_doc"])
        except PermissionError:
            messagebox.showerror("Archivo en uso", "Cierre el Excel (está abierto) e intente de nuevo.")
            return
        except Exception as e:
            messagebox.showerror("Error al guardar", str(e))
            return
        self.estado.set(f"✔ Guardado en la fila {fila} ({d['cod_doc']})")
        self._limpiar(total=False)
        self._refrescar_lista()

    def _limpiar(self, total):
        conservar = {} if total else {k: self.v[k].get() for k in
                                      ("proceso", "propietario", "custodio", "responsable")}
        self.fila_edicion = None
        self._nombre_auto = self._tipo_auto = ""
        for var in self.v.values():
            var.set("")
        self.doc_sel.set("")
        self.lbl_doc.config(text="Escriba parte del código u observación para filtrar y elija el documento.")
        self._poner_descripcion("")
        for k, val in conservar.items():
            self.v[k].set(val)
        self.lbl_tipo.config(text="")
        self._reset_respuestas()
        self.nb.select(0)
        self._actualizar_barra()
        if total:
            self.estado.set("")

    def _refrescar_lista(self):
        self._cargar_fuente()
        self.tree.delete(*self.tree.get_children())
        if not self.matriz.existe():
            self._filas = []
            return
        try:
            filas = self.matriz.listar()
        except Exception as e:
            self.estado.set(f"No se pudo leer la hoja 1 del Excel: {e}")
            return
        self._filas = filas
        # La hoja 2 nunca debe impedir que se vea la lista de activos: si falla, se avisa
        # en la barra de estado y la lista se muestra igual.
        errores_h2 = []
        con_riesgo = {}
        try:
            con_riesgo = self.riesgos.codigos_con_riesgos()
        except Exception as e:
            errores_h2.append(f"leer riesgos: {e}")
        try:        # mantiene la columna COD de la hoja 2 igual que la de la hoja 1
            self.riesgos.sincronizar_cod({d["codigo"]: d["cod_doc"] for _, d in filas
                                          if d["codigo"] and d["cod_doc"]})
        except PermissionError:
            pass    # Excel abierto: se reintenta en la próxima actualización
        except Exception as e:
            errores_h2.append(f"sincronizar COD: {e}")
        try:
            self._mostrar_aviso_riesgos()
        except Exception:
            pass
        try:
            for fila, d in filas:
                en_bd = self.fuente.estado_codigo(d["cod_doc"]) if self.fuente else "?"
                if en_bd == "Sí" and self.fuente:              # mismo COD, pero ¿cambió la observación…?
                    cambios, _ = self.fuente.cambios_pendientes([(fila, d)])
                    if cambios:
                        en_bd = "Actualizar"
                tag = {"Actualizar": "actualizar", "No": "huerfano"}.get(en_bd, "")
                self.tree.insert("", "end", iid=str(fila), tags=(tag,) if tag else (),
                                 values=(fila, d["codigo"], d["cod_doc"], d["nombre"], d["tipo"], d["unidad"],
                                         d["clasificacion"], "Sí" if con_riesgo.get(d["codigo"]) else "—", en_bd))
        except Exception as e:
            self.estado.set(f"No se pudo mostrar la lista de activos: {e}")
        try:
            self._refrescar_activos_r(filas)
        except Exception as e:
            errores_h2.append(f"lista de riesgos: {e}")
        if errores_h2:
            self.estado.set("Aviso hoja 2 → " + " | ".join(errores_h2))

    def _cargar_seleccion(self):
        sel = self.tree.selection()
        if sel:
            self._cargar_fila(int(sel[0]))

    def _cargar_fila(self, fila):
        d = self.matriz.leer(fila)
        self.fila_edicion = fila
        self._nombre_auto = self._tipo_auto = ""
        self._poner_datos(d)
        doc = self.fuente.buscar(d["cod_doc"]) if (self.fuente and d["cod_doc"]) else None
        self.doc_sel.set(self.fuente.etiqueta(doc) if doc else d["cod_doc"])
        if not d["cod_doc"]:
            self.lbl_doc.config(text="⚠ Esta fila no tiene COD de documento: elija el documento en la lista "
                                     "y guarde para vincularla.")
        elif doc is None:
            self.lbl_doc.config(text="⚠ Este código ya no existe en la base de datos.")
        elif doc["cod"] != d["cod_doc"] or self.fuente.cambios_pendientes([(fila, d)])[0]:
            self.lbl_doc.config(text=f"⚠ El documento cambió en la base (versión actual: {doc['cod']}). "
                                     "Elíjalo de nuevo en la lista para tomar sus datos, o use "
                                     "«Sincronizar con base de datos».")
        elif not self.fuente.es_seleccionable(doc):
            self.lbl_doc.config(text="⚠ Este documento ya no está Aprobado ni Aprobado para ejecución "
                                     f"(versión actual: {doc['cod']}).")
        else:
            self.lbl_doc.config(text="Datos tomados de la base de datos.")
        self.nb.select(0)
        self._actualizar_barra()
        self.estado.set(f"Editando la fila {fila}")

    def _eliminar_seleccion(self):
        sel = self.tree.selection()
        if not sel:
            return
        fila = int(sel[0])
        if messagebox.askyesno("Eliminar", f"¿Vaciar los datos de la fila {fila} en el Excel?\n"
                                           "(El documento NO se borra de la base de datos.)"):
            try:
                cod = self.matriz.leer(fila)["codigo"]
                self.matriz.borrar(fila)
                if cod and self.riesgos.codigos_con_riesgos().get(cod) is not None and messagebox.askyesno(
                        "Riesgos", f"El activo {cod} tiene una fila en la hoja 2. ¿Borrarla también?"):
                    self.riesgos.borrar(cod)
            except PermissionError:
                messagebox.showerror("Archivo en uso", "Cierre el Excel e intente de nuevo.")
                return
            if self.fila_edicion == fila:
                self._limpiar(total=True)
            self._refrescar_lista()

    def _cargar_generales(self):
        try:
            g = self.matriz.leer_generales()
        except Exception:
            return
        for k, var in self.g.items():
            if g.get(k) and g[k] != "dd/mm/aaaa":
                var.set(g[k])

    def _usar_archivo(self, ruta):
        self.matriz = MatrizExcel(ruta, self.cat)
        self.riesgos = RiesgosExcel(ruta, self.cat_r)
        ajustes.guardar_ruta_activos(str(ruta))
        self._limpiar(total=True)
        self._limpiar_riesgos()
        self.r_sel.set("")
        self.ruta_var.set(str(ruta))
        self._cargar_generales()
        self._refrescar_lista()

    def _elegir_archivo(self):
        ruta = filedialog.askopenfilename(title="Seleccione la matriz de activos",
                                          filetypes=[("Excel", "*.xlsx")],
                                          initialdir=str(Path(self.matriz.ruta).parent))
        if ruta:
            self._usar_archivo(ruta)

    def _nueva_matriz(self):
        ruta = filedialog.asksaveasfilename(title="Crear una matriz de activos nueva",
                                            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
                                            initialdir=str(Path(self.matriz.ruta).parent),
                                            initialfile=ajustes.NOMBRE_MATRIZ_ACTIVOS)
        if not ruta:
            return
        if Path(ruta).exists():
            messagebox.showwarning("Ya existe", "Ese archivo ya existe; se abrirá tal cual (no se sobrescribe).")
        else:
            try:
                MatrizExcel(ruta, self.cat).crear_si_falta()
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo crear el archivo:\n{e}")
                return
        self._usar_archivo(ruta)

    def _abrir_excel(self):
        ruta = str(self.matriz.ruta)
        if not Path(ruta).exists():
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(ruta)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", ruta])
            else:
                subprocess.Popen(["xdg-open", ruta])
        except Exception as e:
            messagebox.showerror("Error", str(e))


class App(tk.Tk):
    """Ventana independiente solo con la matriz de activos (la ventana
    completa, con el registro de documentos, es gui.py)."""

    def __init__(self):
        super().__init__()
        self.title("Matriz de Activos de Información")
        ancho = min(1150, self.winfo_screenwidth() - 40)
        alto = min(840, self.winfo_screenheight() - 90)
        self.geometry(f"{ancho}x{alto}+10+10")
        self.minsize(700, 450)
        ttk.Style(self).theme_use("clam")
        self.panel = PanelActivos(self)
        self.panel.pack(fill="both", expand=True)
        self.after(100, self.panel.activar)


if __name__ == "__main__":
    App().mainloop()
