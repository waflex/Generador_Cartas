#!/usr/bin/env python3
"""
interfaz_cartas.py
Interfaz grafica para generar cartas de practica a partir de:
  - Listado de alumnos (.xlsx)
  - Grilla de rotaciones (.xlsx)
  - Template de carta (.doc o .docx)

Ejecutar:
    python interfaz_cartas.py
    pythonw interfaz_cartas.py   (sin ventana de terminal)
"""

import os
import queue
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import config as app_config
import catalogo_tutores as ct
import generar_cartas as g
import planilla_correos as pc
from datos.repositorio import Repositorio

COLOR_FONDO = "#F4F6FA"
COLOR_TARJETA = "#FFFFFF"
COLOR_BORDE = "#E2E8F0"
COLOR_TEXTO = "#0F172A"
COLOR_TEXTO_SUAVE = "#64748B"
COLOR_ACENTO = "#2563EB"
COLOR_ACENTO_OSCURO = "#1D4ED8"
COLOR_ACENTO_CLARO = "#DBEAFE"
COLOR_SIDEBAR = "#0F172A"
COLOR_SIDEBAR_TARJETA = "#1E293B"
FUENTE = "Segoe UI"

VISTAS_DATOS = (
    "Alumnos", "Rotaciones", "Carreras", "Campos clinicos",
    "Centros clinicos", "Tutores", "Catalogo",
)
COLUMNAS_DATOS = {
    "Alumnos": (
        ("rut", "RUT", 110),
        ("nombre", "Nombre", 260),
        ("correo", "Correo", 230),
        ("carrera", "Carrera", 150),
        ("area", "Area", 130),
        ("tipo", "Tipo", 130),
        ("asignaciones", "Asignaciones", 90),
        ("periodos", "Periodos", 110),
    ),
    "Rotaciones": (
        ("periodo", "Periodo", 100),
        ("carrera", "Carrera", 150),
        ("codigo", "Rotacion", 90),
        ("fecha_inicio", "Inicio", 100),
        ("fecha_fin", "Termino", 100),
        ("fecha_texto", "Texto de fechas", 240),
        ("asignaciones", "Alumnos", 80),
    ),
    "Campos clinicos": (
        ("carrera", "Carrera", 150),
        ("nombre", "Campo clinico", 300),
        ("nombre_corto", "Nombre corto", 150),
        ("centros", "Centros", 75),
        ("tutores", "Tutores", 75),
        ("asignaciones", "Asignaciones", 90),
        ("catalogo", "Catalogo", 80),
    ),
    "Carreras": (
        ("nombre", "Carrera", 240),
        ("activa", "Activa", 70),
        ("alumnos", "Alumnos", 80),
        ("rotaciones", "Rotaciones", 85),
        ("campos", "Campos", 75),
        ("centros", "Centros", 75),
        ("tutores", "Tutores", 75),
        ("catalogo", "Registros", 80),
    ),
    "Centros clinicos": (
        ("nombre", "Centro clinico", 230),
        ("direccion", "Direccion", 260),
        ("contacto", "Contacto", 200),
        ("hora_ingreso", "Hora ingreso", 95),
        ("carreras", "Carreras", 80),
        ("carreras_nombres", "Carreras vinculadas", 220),
        ("tutores", "Tutores", 75),
        ("registros", "Registros", 80),
    ),
    "Tutores": (
        ("nombre", "Tutor", 210),
        ("correo", "Correo", 250),
        ("correo_origen", "Origen", 110),
        ("carreras", "Carreras", 80),
        ("carreras_nombres", "Carreras vinculadas", 220),
        ("centros", "Centros", 80),
        ("campos", "Campos", 75),
    ),
    "Catalogo": (
        ("carrera", "Carrera", 150),
        ("campo", "Campo clinico", 200),
        ("centro", "Centro clinico", 200),
        ("tutor", "Tutor", 180),
        ("correo_tutor", "Correo tutor", 230),
        ("correo_tutor_origen", "Origen correo", 100),
        ("contacto", "Contacto", 180),
        ("direccion", "Direccion", 230),
        ("hora_ingreso", "Hora", 80),
        ("nombre_residencia", "Residencia", 160),
        ("tipo_practica", "Tipo practica", 150),
        ("area", "Area", 140),
    ),
}


class Aplicacion:
    def __init__(self, root):
        self.root = root
        self.root.title("Cruce de Correos | Generador de Cartas")
        ancho = min(1180, max(1100, self.root.winfo_screenwidth() - 80))
        alto = min(820, max(620, self.root.winfo_screenheight() - 100))
        self.root.geometry(f"{ancho}x{alto}")
        self.root.minsize(1100, 620)
        self.root.configure(bg=COLOR_FONDO)

        self.cola = queue.Queue()
        self.ejecutando = False
        self.grilla = {}
        self.grilla_fuente = None
        self.codigos_rot = []
        self.ultimos_generados = []
        self.rutas_comunes = []
        self.pasos = []
        self.ventana_config = None
        self.ventana_dic = None
        self.ventana_bd = None
        self.ventana_datos = None
        self.arbol_datos = None
        self.var_datos_vista = tk.StringVar(value="Alumnos")
        self.var_datos_carrera = tk.StringVar(value="Todas")
        self.var_datos_centro = tk.StringVar(value="Todos")
        self.var_datos_busqueda = tk.StringVar()
        self.lbl_datos_conteo = None
        self.columnas_datos = []
        self.filas_datos = []
        self.mapa_centros_datos = {"Todos": None}
        self.datos_after = None
        self.arbol_dic = None
        self.var_busqueda_dic = None
        self.lbl_dic_conteo = None
        self.var_dic_campo = tk.StringVar()
        self.var_dic_abrev = tk.StringVar()
        self.dic_seleccionado = None
        self.lbl_dic_estado = None
        app_config.asegurar_config()
        self.config = app_config.cargar_config()
        self.var_fuente = tk.StringVar(
            value=str(self.config.get("data_source", "excel")).lower()
        )
        self.var_periodo = tk.StringVar()
        self.var_bd_info = tk.StringVar(value="")
        self.var_bd_usar = tk.BooleanVar(value=self.var_fuente.get() == "db")
        self.repo = None
        self.repo_error = ""
        try:
            self.repo = Repositorio(self.config)
        except Exception as e:
            self.repo_error = str(e)

        base = g.BASE_DIR
        self.var_lista = tk.StringVar()
        self.var_grilla = tk.StringVar()
        self.var_plantilla = tk.StringVar()
        self.var_correo_template = tk.StringVar()
        self.var_correo_recordatorio = tk.StringVar()
        self.var_catalogo = tk.StringVar()
        self.var_comunes = tk.StringVar()
        self.var_salida = tk.StringVar(value=str(base / "cartas_output"))
        self.var_hoja_lista = tk.StringVar()
        self.var_hoja_grilla = tk.StringVar()
        self.var_hoja_catalogo = tk.StringVar()
        self.var_carrera = tk.StringVar(value=g.CARRERA)
        self.var_tipo = tk.StringVar(value=g.TIPO)
        self.var_area = tk.StringVar(value=g.AREA)
        self.var_hora_ingreso = tk.StringVar(
            value=g.CONFIG.get("recordatorio", {}).get("hora_ingreso", "09:00")
        )
        self.var_pdf = tk.BooleanVar(value=True)
        self.var_modo_borrador = tk.StringVar(
            value="Por grupo: presentacion + recordatorio"
        )
        self.var_cco = tk.BooleanVar(value=False)
        self.var_cc_tutor = tk.BooleanVar(value=True)
        self.var_mostrar = tk.BooleanVar(value=True)
        self.var_estado = tk.StringVar(value="Listo para comenzar")
        self.var_resumen = tk.StringVar(value="")

        if g.MAESTRO_XLSX.exists():
            self.var_lista.set(str(g.MAESTRO_XLSX))
        if g.GRILLA_XLSX.exists():
            self.var_grilla.set(str(g.GRILLA_XLSX))
        for candidato in (g.TEMPLATE_DOCX, g.TEMPLATE_DOC):
            if candidato.exists():
                self.var_plantilla.set(str(candidato))
                break
        for candidato in (
            app_config.ruta_recurso("Correo_Template.docx"),
            app_config.ruta_recurso("Correo_template.docx"),
        ):
            if candidato.exists():
                self.var_correo_template.set(str(candidato))
                break
        recordatorio = app_config.ruta_recurso(
            "Estimada Estudiante recordatorio.docx"
        )
        if recordatorio.exists():
            self.var_correo_recordatorio.set(str(recordatorio))

        for var in (
            self.var_lista, self.var_hoja_lista,
            self.var_grilla, self.var_hoja_grilla,
            self.var_plantilla, self.var_correo_template,
            self.var_correo_recordatorio, self.var_catalogo,
            self.var_hoja_catalogo, self.var_comunes, self.var_salida,
        ):
            var.trace_add("write", self._resumen_cambiado)

        self._configurar_estilo()
        self._construir()
        self._crear_ventana_config()
        self._cargar_hojas_iniciales()
        self.root.protocol("WM_DELETE_WINDOW", self._cerrar)
        self.root.after(100, self._procesar_cola)

    # ------------------------------------------------------------------
    # ESTILO Y ESTRUCTURA
    # ------------------------------------------------------------------
    def _configurar_estilo(self):
        estilo = ttk.Style(self.root)
        try:
            estilo.theme_use("clam")
        except tk.TclError:
            pass

        estilo.configure(
            ".", font=(FUENTE, 10), background=COLOR_FONDO,
            foreground=COLOR_TEXTO,
        )
        estilo.configure("TFrame", background=COLOR_FONDO)
        estilo.configure("TLabel", background=COLOR_FONDO, foreground=COLOR_TEXTO)
        estilo.configure(
            "Card.TLabel", background=COLOR_TARJETA, foreground=COLOR_TEXTO
        )
        estilo.configure(
            "CardMuted.TLabel", background=COLOR_TARJETA,
            foreground=COLOR_TEXTO_SUAVE, font=(FUENTE, 9),
        )
        estilo.configure(
            "Count.TLabel", background=COLOR_TARJETA,
            foreground=COLOR_ACENTO, font=(FUENTE, 10, "bold"),
        )
        estilo.configure(
            "Title.TLabel", background=COLOR_FONDO, foreground=COLOR_TEXTO,
            font=(FUENTE, 20, "bold"),
        )
        estilo.configure(
            "Subtitle.TLabel", background=COLOR_FONDO,
            foreground=COLOR_TEXTO_SUAVE, font=(FUENTE, 10),
        )

        estilo.configure(
            "Accent.TButton", background=COLOR_ACENTO, foreground="#FFFFFF",
            borderwidth=0, focusthickness=0, padding=(18, 10),
            font=(FUENTE, 10, "bold"),
        )
        estilo.map(
            "Accent.TButton",
            background=[
                ("pressed", COLOR_ACENTO_OSCURO),
                ("active", COLOR_ACENTO_OSCURO),
                ("disabled", "#93C5FD"),
            ],
            foreground=[("disabled", "#F8FAFC")],
        )
        estilo.configure(
            "Secondary.TButton", background=COLOR_ACENTO_CLARO,
            foreground=COLOR_ACENTO, borderwidth=0, focusthickness=0,
            padding=(14, 9), font=(FUENTE, 10, "bold"),
        )
        estilo.map(
            "Secondary.TButton",
            background=[
                ("pressed", "#93C5FD"),
                ("active", "#BFDBFE"),
                ("disabled", "#EFF6FF"),
            ],
            foreground=[("disabled", "#93C5FD")],
        )
        estilo.configure(
            "Ghost.TButton", background=COLOR_FONDO,
            foreground=COLOR_TEXTO_SUAVE, borderwidth=0, focusthickness=0,
            padding=(10, 8), font=(FUENTE, 10),
        )
        estilo.map(
            "Ghost.TButton",
            background=[("active", "#E2E8F0")],
            foreground=[("active", COLOR_TEXTO)],
        )
        estilo.configure(
            "Small.TButton", background="#F1F5F9", foreground=COLOR_TEXTO,
            borderwidth=0, focusthickness=0, padding=(10, 5),
            font=(FUENTE, 9, "bold"),
        )
        estilo.map(
            "Small.TButton", background=[("active", "#E2E8F0")]
        )

        estilo.configure(
            "TEntry", fieldbackground=COLOR_TARJETA, foreground=COLOR_TEXTO,
            bordercolor=COLOR_BORDE, lightcolor=COLOR_BORDE,
            darkcolor=COLOR_BORDE, padding=(8, 6),
        )
        estilo.map(
            "TEntry",
            bordercolor=[("focus", COLOR_ACENTO)],
            lightcolor=[("focus", COLOR_ACENTO)],
            darkcolor=[("focus", COLOR_ACENTO)],
        )
        estilo.configure(
            "Path.TEntry", font=(FUENTE, 9), padding=(6, 5)
        )
        estilo.configure(
            "TCombobox", fieldbackground=COLOR_TARJETA,
            background=COLOR_TARJETA, foreground=COLOR_TEXTO,
            arrowcolor=COLOR_TEXTO, bordercolor=COLOR_BORDE,
            padding=(8, 5), font=(FUENTE, 9),
        )
        estilo.map(
            "TCombobox",
            fieldbackground=[("readonly", COLOR_TARJETA)],
            selectbackground=[("readonly", COLOR_TARJETA)],
            selectforeground=[("readonly", COLOR_TEXTO)],
        )
        estilo.configure(
            "TCheckbutton", background=COLOR_TARJETA,
            foreground=COLOR_TEXTO, font=(FUENTE, 10),
        )
        estilo.map(
            "TCheckbutton",
            background=[("active", COLOR_TARJETA)],
            foreground=[("active", COLOR_TEXTO)],
        )
        estilo.configure("Vertical.TScrollbar", background="#CBD5E1",
                         troughcolor=COLOR_TARJETA, bordercolor=COLOR_TARJETA,
                         arrowcolor=COLOR_TEXTO_SUAVE)
        estilo.configure(
            "Log.Vertical.TScrollbar", background="#334155",
            troughcolor="#0F172A", bordercolor="#0F172A",
            arrowcolor="#94A3B8",
        )
        estilo.configure(
            "TNotebook", background=COLOR_FONDO, borderwidth=0,
            tabmargins=(0, 0, 0, 0),
        )
        estilo.configure(
            "TNotebook.Tab", background=COLOR_FONDO,
            foreground=COLOR_TEXTO_SUAVE, padding=(20, 10),
            font=(FUENTE, 10, "bold"), borderwidth=0,
        )
        estilo.map(
            "TNotebook.Tab",
            background=[("selected", COLOR_TARJETA)],
            foreground=[("selected", COLOR_ACENTO)],
        )
        estilo.configure(
            "Horizontal.TProgressbar", troughcolor="#E2E8F0",
            background=COLOR_ACENTO, borderwidth=0, thickness=10,
        )

    def _card(
        self, padre, titulo, subtitulo=None, fila=0, columna=0,
        padx=0, pady=0,
    ):
        tarjeta = tk.Frame(
            padre, bg=COLOR_TARJETA, highlightbackground=COLOR_BORDE,
            highlightthickness=1,
        )
        tarjeta.grid(
            row=fila, column=columna, sticky="nsew", padx=padx, pady=pady
        )
        cabecera = tk.Frame(tarjeta, bg=COLOR_TARJETA)
        cabecera.pack(fill="x", padx=20, pady=(16, 0))
        tk.Label(
            cabecera, text=titulo, bg=COLOR_TARJETA, fg=COLOR_TEXTO,
            font=(FUENTE, 11, "bold"),
        ).pack(anchor="w")
        if subtitulo:
            tk.Label(
                cabecera, text=subtitulo, bg=COLOR_TARJETA,
                fg=COLOR_TEXTO_SUAVE, font=(FUENTE, 9),
            ).pack(anchor="w", pady=(3, 0))
        cuerpo = tk.Frame(tarjeta, bg=COLOR_TARJETA)
        cuerpo.pack(fill="both", expand=True, padx=20, pady=(12, 18))
        return cuerpo

    def _tip(self, padre, texto, wraplength=220):
        caja = tk.Frame(
            padre, bg="#EFF6FF", highlightbackground="#BFDBFE",
            highlightthickness=1,
        )
        tk.Frame(caja, bg=COLOR_ACENTO, width=3).pack(side="left", fill="y")
        tk.Label(
            caja, text=texto, bg="#EFF6FF", fg="#1E3A8A",
            font=(FUENTE, 9), wraplength=wraplength, justify="left",
            anchor="w", padx=10, pady=8,
        ).pack(side="left", fill="x", expand=True)
        return caja

    def _crear_paso(self, padre, numero, texto):
        fila = tk.Frame(padre, bg=COLOR_SIDEBAR)
        fila.pack(fill="x", pady=4)
        etiqueta_numero = tk.Label(
            fila, text=numero, bg=COLOR_SIDEBAR_TARJETA, fg="#93C5FD",
            font=(FUENTE, 8, "bold"), width=3, pady=4,
        )
        etiqueta_numero.pack(side="left")
        etiqueta_texto = tk.Label(
            fila, text=texto, bg=COLOR_SIDEBAR, fg="#94A3B8",
            font=(FUENTE, 10),
        )
        etiqueta_texto.pack(side="left", padx=10)
        self.pasos.append((etiqueta_numero, etiqueta_texto))

    def _marcar_pasos(self, activos):
        for indice, (numero, texto) in enumerate(self.pasos):
            if indice in activos:
                numero.configure(bg=COLOR_ACENTO, fg="#FFFFFF")
                texto.configure(fg="#FFFFFF")
            else:
                numero.configure(bg=COLOR_SIDEBAR_TARJETA, fg="#93C5FD")
                texto.configure(fg="#94A3B8")

    def _cambiar_paso(self, _evento=None):
        if (
            self.ventana_config is not None
            and self.ventana_config.winfo_exists()
            and self.ventana_config.winfo_viewable()
        ):
            self._marcar_pasos({0})
            return
        try:
            actual = self.notebook.index("current")
        except tk.TclError:
            return
        activos = {0: {1}, 1: {2}}.get(actual, set())
        self._marcar_pasos(activos)

    def _construir(self):
        self.root.columnconfigure(0, weight=0)
        self.root.columnconfigure(1, weight=1)
        self.root.rowconfigure(0, weight=1)

        self._construir_sidebar()

        principal = tk.Frame(self.root, bg=COLOR_FONDO)
        principal.grid(row=0, column=1, sticky="nsew")
        principal.columnconfigure(0, weight=1)
        principal.rowconfigure(1, weight=1)

        self._construir_cabecera(principal)
        self._construir_notebook(principal)
        tk.Frame(principal, bg=COLOR_BORDE, height=1).grid(
            row=2, column=0, sticky="ew", padx=28
        )
        self._construir_botones(principal)

    def _construir_sidebar(self):
        sidebar = tk.Frame(self.root, bg=COLOR_SIDEBAR, width=262)
        sidebar.grid(row=0, column=0, sticky="ns")
        sidebar.grid_propagate(False)
        sidebar.columnconfigure(0, weight=1)
        sidebar.rowconfigure(4, weight=1)

        marca = tk.Frame(sidebar, bg=COLOR_SIDEBAR)
        marca.grid(row=0, column=0, sticky="ew", padx=24, pady=(28, 22))
        tk.Label(
            marca, text="IPCHILE", bg=COLOR_SIDEBAR, fg="#60A5FA",
            font=(FUENTE, 9, "bold"),
        ).pack(anchor="w")
        tk.Label(
            marca, text="Cruce de Correos", bg=COLOR_SIDEBAR, fg="#FFFFFF",
            font=(FUENTE, 18, "bold"),
        ).pack(anchor="w", pady=(6, 0))
        tk.Label(
            marca, text="Generador de cartas", bg=COLOR_SIDEBAR,
            fg="#94A3B8", font=(FUENTE, 9),
        ).pack(anchor="w", pady=(4, 0))

        tk.Frame(sidebar, bg="#1E293B", height=1).grid(
            row=1, column=0, sticky="ew", padx=24
        )
        tk.Label(
            sidebar, text="FLUJO DE TRABAJO", bg=COLOR_SIDEBAR,
            fg="#64748B", font=(FUENTE, 8, "bold"),
        ).grid(row=2, column=0, sticky="w", padx=24, pady=(22, 10))

        pasos = tk.Frame(sidebar, bg=COLOR_SIDEBAR)
        pasos.grid(row=3, column=0, sticky="ew", padx=24)
        for numero, texto in (
            ("01", "Configurar"), ("02", "Rotaciones"),
            ("03", "Proceso"),
        ):
            self._crear_paso(pasos, numero, texto)

        estado = tk.Frame(sidebar, bg=COLOR_SIDEBAR_TARJETA)
        estado.grid(row=5, column=0, sticky="ew", padx=20, pady=(0, 16))
        tk.Label(
            estado, text="ESTADO", bg=COLOR_SIDEBAR_TARJETA,
            fg="#94A3B8", font=(FUENTE, 8, "bold"),
        ).pack(anchor="w", padx=14, pady=(12, 2))
        tk.Label(
            estado, textvariable=self.var_estado, bg=COLOR_SIDEBAR_TARJETA,
            fg="#FFFFFF", font=(FUENTE, 9), wraplength=198, justify="left",
        ).pack(anchor="w", padx=14, pady=(0, 12))

        tk.Label(
            sidebar, text="Prototipo v1.0", bg=COLOR_SIDEBAR, fg="#475569",
            font=(FUENTE, 8),
        ).grid(row=6, column=0, sticky="w", padx=24, pady=(0, 18))

    def _construir_cabecera(self, padre):
        cabecera = tk.Frame(padre, bg=COLOR_FONDO)
        cabecera.grid(row=0, column=0, sticky="ew", padx=28, pady=(22, 12))
        cabecera.columnconfigure(0, weight=1)
        tk.Label(
            cabecera, text="Panel de generacion", bg=COLOR_FONDO,
            fg=COLOR_TEXTO, font=(FUENTE, 20, "bold"),
        ).grid(row=0, column=0, sticky="w")
        tk.Label(
            cabecera,
            text="Selecciona las rotaciones y genera las cartas.",
            bg=COLOR_FONDO, fg=COLOR_TEXTO_SUAVE, font=(FUENTE, 10),
        ).grid(row=1, column=0, sticky="w", pady=(4, 0))

        acciones = tk.Frame(cabecera, bg=COLOR_FONDO)
        acciones.grid(row=0, column=1, rowspan=2, sticky="e")
        ttk.Button(
            acciones, text="Base de datos", style="Small.TButton",
            command=self._abrir_base_datos,
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            acciones, text="Explorar datos", style="Small.TButton",
            command=self._abrir_explorador_datos,
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            acciones, text="Diccionario", style="Small.TButton",
            command=self._abrir_diccionario,
        ).pack(side="left", padx=(0, 8))
        ttk.Button(
            acciones, text="Configuracion", style="Secondary.TButton",
            command=self._abrir_configuracion,
        ).pack(side="left")

        resumen = tk.Frame(
            cabecera, bg=COLOR_TARJETA, highlightbackground=COLOR_BORDE,
            highlightthickness=1,
        )
        resumen.grid(
            row=2, column=0, columnspan=2, sticky="ew", pady=(14, 0)
        )
        self.lbl_resumen = tk.Label(
            resumen, textvariable=self.var_resumen, bg=COLOR_TARJETA,
            fg=COLOR_TEXTO_SUAVE, font=(FUENTE, 9), anchor="w",
            justify="left", wraplength=790, padx=12, pady=8,
        )
        self.lbl_resumen.pack(side="left", fill="x", expand=True)
        ttk.Button(
            resumen, text="Editar", style="Small.TButton",
            command=self._abrir_configuracion,
        ).pack(side="right", padx=8, pady=6)

    def _construir_notebook(self, padre):
        self.notebook = ttk.Notebook(padre)
        self.notebook.grid(row=1, column=0, sticky="nsew", padx=28)
        self.tab_rotaciones = tk.Frame(
            self.notebook, bg=COLOR_FONDO, padx=2, pady=14
        )
        self.tab_proceso = tk.Frame(
            self.notebook, bg=COLOR_FONDO, padx=2, pady=14
        )
        self.notebook.add(self.tab_rotaciones, text="Rotaciones")
        self.notebook.add(self.tab_proceso, text="Proceso")

        self.tab_rotaciones.columnconfigure(0, weight=4)
        self.tab_rotaciones.columnconfigure(1, weight=2)
        self.tab_rotaciones.rowconfigure(0, weight=1)
        self.tab_proceso.columnconfigure(0, weight=1)
        self.tab_proceso.rowconfigure(0, weight=1)

        self._construir_rotaciones(self.tab_rotaciones)
        self._construir_opciones_outlook(self.tab_rotaciones)
        self._construir_progreso(self.tab_proceso)

        self.notebook.bind("<<NotebookTabChanged>>", self._cambiar_paso)
        self._cambiar_paso()

    def _usar_bd(self):
        return self.var_fuente.get() == "db" and self.repo is not None

    def _resumen_cambiado(self, *_args):
        self._actualizar_resumen()

    def _actualizar_resumen(self):
        if not hasattr(self, "lbl_resumen"):
            return
        if self._usar_bd():
            partes = ["Fuente: Base de datos"]
            if self.repo is not None:
                partes.append(f"BD: {Path(self.repo.path).name}")
                periodo = self.var_periodo.get().strip()
                if periodo:
                    partes.append(f"Periodo: {periodo}")
            elif self.repo_error:
                partes.append(f"Error BD: {self.repo_error}")
            plantilla = self.var_plantilla.get().strip()
            partes.append(
                "Cartas: " + (Path(plantilla).name if plantilla else "sin definir")
            )
            salida = self.var_salida.get().strip()
            partes.append("Salida: " + (salida if salida else "sin definir"))
            if self.rutas_comunes:
                partes.append(f"Adjuntos: {len(self.rutas_comunes)}")
            self.var_resumen.set("   |   ".join(partes))
            return
        partes = []
        for etiqueta, var_ruta, var_hoja in (
            ("Listado", self.var_lista, self.var_hoja_lista),
            ("Planilla", self.var_grilla, self.var_hoja_grilla),
            ("Catalogo", self.var_catalogo, self.var_hoja_catalogo),
        ):
            ruta = var_ruta.get().strip()
            if not ruta:
                partes.append(f"{etiqueta}: sin definir")
                continue
            hoja = var_hoja.get().strip()
            nombre = Path(ruta).name
            partes.append(
                f"{etiqueta}: {nombre}" + (f" [{hoja}]" if hoja else "")
            )
        plantilla = self.var_plantilla.get().strip()
        partes.append(
            "Cartas: "
            + (Path(plantilla).name if plantilla else "sin definir")
        )
        salida = self.var_salida.get().strip()
        partes.append("Salida: " + (salida if salida else "sin definir"))
        if self.rutas_comunes:
            partes.append(f"Adjuntos: {len(self.rutas_comunes)}")
        self.var_resumen.set("   |   ".join(partes))

    def _crear_ventana_config(self):
        if (
            self.ventana_config is not None
            and self.ventana_config.winfo_exists()
        ):
            return
        ventana = tk.Toplevel(self.root)
        ventana.title("Configuracion general")
        ventana.geometry("1020x640")
        ventana.minsize(900, 560)
        ventana.configure(bg=COLOR_FONDO)
        ventana.transient(self.root)
        ventana.protocol("WM_DELETE_WINDOW", self._cerrar_config)
        ventana.withdraw()
        self.ventana_config = ventana

        cabecera = tk.Frame(ventana, bg=COLOR_FONDO)
        cabecera.pack(fill="x", padx=20, pady=(18, 10))
        tk.Label(
            cabecera, text="Configuracion general", bg=COLOR_FONDO,
            fg=COLOR_TEXTO, font=(FUENTE, 16, "bold"),
        ).pack(side="left")
        ttk.Button(
            cabecera, text="Cerrar", style="Small.TButton",
            command=self._cerrar_config,
        ).pack(side="right")

        contenedor = tk.Frame(ventana, bg=COLOR_FONDO)
        contenedor.pack(fill="both", expand=True, padx=20, pady=(0, 16))
        contenedor.columnconfigure(0, weight=3)
        contenedor.columnconfigure(1, weight=2)
        contenedor.rowconfigure(0, weight=1)

        self._construir_archivos(contenedor)
        self._construir_datos(contenedor)
        self._actualizar_resumen()

    def _abrir_configuracion(self):
        if (
            self.ventana_config is None
            or not self.ventana_config.winfo_exists()
        ):
            self._crear_ventana_config()
        self._marcar_pasos({0})
        self.ventana_config.deiconify()
        self.ventana_config.lift()
        self.ventana_config.focus_force()

    def _cerrar_config(self):
        if (
            self.ventana_config is not None
            and self.ventana_config.winfo_exists()
        ):
            self.ventana_config.withdraw()
        self._actualizar_resumen()
        self._cambiar_paso()

    # ------------------------------------------------------------------
    # BASE DE DATOS
    # ------------------------------------------------------------------
    def _abrir_base_datos(self):
        if self.ventana_bd is not None and self.ventana_bd.winfo_exists():
            self._refrescar_bd()
            self.ventana_bd.deiconify()
            self.ventana_bd.lift()
            self.ventana_bd.focus_force()
            return

        ventana = tk.Toplevel(self.root)
        ventana.title("Base de datos")
        ventana.geometry("860x560")
        ventana.minsize(760, 480)
        ventana.configure(bg=COLOR_FONDO)
        ventana.transient(self.root)
        ventana.protocol("WM_DELETE_WINDOW", self._cerrar_bd)
        self.ventana_bd = ventana

        cabecera = tk.Frame(ventana, bg=COLOR_FONDO)
        cabecera.pack(fill="x", padx=20, pady=(18, 8))
        tk.Label(
            cabecera, text="Base de datos", bg=COLOR_FONDO, fg=COLOR_TEXTO,
            font=(FUENTE, 16, "bold"),
        ).pack(side="left")
        ttk.Button(
            cabecera, text="Cerrar", style="Small.TButton",
            command=self._cerrar_bd,
        ).pack(side="right")

        estado = tk.Frame(
            ventana, bg=COLOR_TARJETA, highlightbackground=COLOR_BORDE,
            highlightthickness=1,
        )
        estado.pack(fill="x", padx=20, pady=(0, 12))
        tk.Label(
            estado, textvariable=self.var_bd_info, bg=COLOR_TARJETA,
            fg=COLOR_TEXTO, font=(FUENTE, 9), justify="left", anchor="w",
            wraplength=780, padx=12, pady=10,
        ).pack(fill="x")
        ttk.Checkbutton(
            estado, text="Usar la base de datos como fuente de datos",
            variable=self.var_bd_usar, command=self._cambiar_fuente,
        ).pack(anchor="w", padx=12, pady=(0, 10))

        acciones = tk.Frame(ventana, bg=COLOR_FONDO)
        acciones.pack(fill="x", padx=20, pady=(0, 12))
        botones = (
            ("Importar todo", lambda: self._importar_bd("todo"), "Accent.TButton"),
            ("Importar alumnos", lambda: self._importar_bd("alumnos"), "Secondary.TButton"),
            ("Importar rotaciones", lambda: self._importar_bd("rotaciones"), "Secondary.TButton"),
            ("Importar centros/tutores", lambda: self._importar_bd("catalogo"), "Secondary.TButton"),
        )
        for indice, (texto, comando, estilo) in enumerate(botones):
            ttk.Button(
                acciones, text=texto, style=estilo, command=comando
            ).grid(row=indice // 2, column=indice % 2, sticky="ew", padx=(0, 8), pady=4)
        acciones.columnconfigure(0, weight=1)
        acciones.columnconfigure(1, weight=1)

        utilidades = tk.Frame(ventana, bg=COLOR_FONDO)
        utilidades.pack(fill="x", padx=20, pady=(0, 12))
        for indice, (texto, comando) in enumerate((
            ("Explorar datos", self._abrir_explorador_datos),
            ("Respaldar BD", self._respaldar_bd),
            ("Exportar tablas", self._exportar_bd),
            ("Ver historial", self._historial_bd),
        )):
            ttk.Button(
                utilidades, text=texto, style="Small.TButton", command=comando
            ).grid(row=0, column=indice, sticky="ew", padx=(0, 8))
            utilidades.columnconfigure(indice, weight=1)

        self._tip(
            ventana,
            "Importar todo usa los archivos ya seleccionados en Configuracion. "
            "La base queda en data/cruce_correos.db y se respalda antes de "
            "cada importacion.",
            wraplength=760,
        ).pack(fill="x", padx=20)

        self._refrescar_bd()

    def _cerrar_bd(self):
        if self.ventana_bd is not None and self.ventana_bd.winfo_exists():
            self.ventana_bd.withdraw()
        self._actualizar_resumen()
        self._cambiar_paso()

    def _refrescar_bd(self):
        if self.repo is None:
            self.var_bd_info.set(
                "No se pudo abrir la base de datos: " + (self.repo_error or "error")
            )
            self.var_bd_usar.set(False)
            return
        try:
            datos = self.repo.resumen()
        except Exception as e:
            self.var_bd_info.set(f"No se pudo leer la base de datos: {e}")
            return
        ultima = datos.get("ultima_importacion")
        texto = (
            f"Archivo: {datos['archivo']}\n"
            f"Alumnos: {datos['alumnos']}   |   Rotaciones: {datos['rotaciones']}   |   "
            f"Asignaciones: {datos['asignaciones']}\n"
            f"Campos: {datos['campos_clinicos']}   |   Centros: {datos['centros_clinicos']}   |   "
            f"Tutores: {datos['tutores']}   |   Registros de catalogo: {datos['catalogo_registros']}"
        )
        if ultima:
            texto += (
                f"\nUltima importacion: {ultima.get('tipo')} "
                f"({ultima.get('fecha')}) - {ultima.get('estado')}"
            )
        self.var_bd_info.set(texto)

    def _cambiar_fuente(self):
        fuente = "db" if self.var_bd_usar.get() else "excel"
        self.var_fuente.set(fuente)
        try:
            cfg = app_config.cargar_config()
            cfg["data_source"] = fuente
            app_config.guardar_config(cfg)
            self.config = cfg
        except Exception as e:
            self._agregar_log(f"No se pudo guardar la preferencia de fuente: {e}")
        self._recargar_rotaciones()
        self._actualizar_resumen()

    def _ruta_importacion(self, tipo):
        if tipo == "alumnos":
            var, hoja = self.var_lista, self.var_hoja_lista
            titulo = "Seleccionar listado de alumnos"
        elif tipo == "rotaciones":
            var, hoja = self.var_grilla, self.var_hoja_grilla
            titulo = "Seleccionar planilla de rotaciones"
        else:
            var, hoja = self.var_catalogo, self.var_hoja_catalogo
            titulo = "Seleccionar catalogo de tutores"

        ruta = var.get().strip()
        if not ruta or not Path(ruta).exists():
            ruta = filedialog.askopenfilename(
                title=titulo,
                filetypes=[("Archivos Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")],
            )
            if not ruta:
                return None, None, None
            var.set(ruta)
            hoja.set("")
        return Path(ruta), hoja.get() or None, var

    def _periodo_para_importar(self, path, hoja):
        try:
            sugerido = self.repo.sugerir_periodo_archivo(path, hoja)
        except Exception:
            sugerido = ""
        periodo = simpledialog.askstring(
            "Periodo academico",
            "Indica el periodo para las rotaciones:",
            initialvalue=sugerido,
            parent=self.ventana_bd or self.root,
        )
        if periodo is None:
            return None
        return periodo.strip() or sugerido

    def _importar_bd(self, tipo):
        if self.repo is None:
            messagebox.showerror(
                "Base de datos no disponible",
                self.repo_error or "No se pudo abrir la base de datos.",
            )
            return

        carrera = self.var_carrera.get().strip() or g.CARRERA
        necesidades = ["alumnos", "rotaciones", "catalogo"] if tipo == "todo" else [tipo]
        archivos = {}
        for item in necesidades:
            path, hoja, _ = self._ruta_importacion(item)
            if path is None:
                return
            archivos[item] = (path, hoja)

        if "alumnos" in archivos:
            try:
                analisis = self.repo.analizar_alumnos(
                    *archivos["alumnos"], carrera
                )
            except Exception as e:
                self._agregar_log(f"No se pudo analizar el listado de alumnos: {e}")
                analisis = {"carreras": [], "origen": ""}
            detectadas = analisis.get("carreras", [])
            if len(detectadas) == 1:
                detectada = detectadas[0]["nombre"]
                if g.normalizar(detectada) != g.normalizar(carrera):
                    usar = messagebox.askyesno(
                        "Carrera detectada",
                        "El listado de alumnos parece corresponder a:\n\n"
                        f"{detectada}\n\n"
                        f"La carrera seleccionada es: {carrera}\n\n"
                        "¿Usar la carrera detectada?",
                        parent=self.ventana_bd or self.root,
                    )
                    if usar:
                        carrera = detectada
                else:
                    carrera = detectada
            elif len(detectadas) > 1:
                detalle = ", ".join(
                    f"{item['nombre']} ({item['alumnos']})"
                    for item in detectadas
                )
                self._agregar_log(
                    f"Alumnos con varias carreras detectadas: {detalle}"
                )

        periodo = None
        if "rotaciones" in archivos:
            periodo = self._periodo_para_importar(*archivos["rotaciones"])
            if periodo is None:
                return

        try:
            self.repo.respaldar()
        except Exception:
            pass

        resultados = []
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        try:
            if "catalogo" in archivos:
                resultados.append(
                    self.repo.importar_catalogo(*archivos["catalogo"], carrera)
                )
            if "alumnos" in archivos:
                resultados.append(
                    self.repo.importar_alumnos(*archivos["alumnos"], carrera)
                )
            if "rotaciones" in archivos:
                resultados.append(
                    self.repo.importar_rotaciones(
                        *archivos["rotaciones"], carrera, periodo
                    )
                )
        except Exception as e:
            self._agregar_log(f"ERROR importando a la base de datos: {e}")
            messagebox.showerror("No se pudo importar", str(e))
            return
        finally:
            self.root.config(cursor="")

        self._refrescar_bd()
        self._recargar_rotaciones()
        self._actualizar_resumen()
        self._refrescar_datos_si_abierto()
        lineas = []
        carreras_resultado = set()
        for item in resultados:
            lineas.append(
                f"{item['tipo']}: {item['filas']} filas, "
                f"{item['insertados']} nuevos, {item['actualizados']} actualizados, "
                f"{item['errores']} errores"
            )
            for carrera_item in item.get("carreras", []):
                nombre = carrera_item["nombre"]
                carreras_resultado.add(nombre)
                lineas.append(
                    f"  {nombre}: {carrera_item.get('filas', 0)} filas"
                )
        if len(carreras_resultado) == 1:
            self.var_carrera.set(next(iter(carreras_resultado)))
        self._agregar_log("Importacion a base de datos terminada:")
        for linea in lineas:
            self._agregar_log("  " + linea)
        messagebox.showinfo(
            "Importacion terminada",
            "\n".join(lineas) + "\n\nLa base de datos esta lista.",
        )

    def _respaldar_bd(self):
        if self.repo is None:
            messagebox.showerror("Base de datos no disponible", self.repo_error)
            return
        try:
            destino = self.repo.respaldar()
        except Exception as e:
            messagebox.showerror("No se pudo respaldar", str(e))
            return
        messagebox.showinfo("Respaldo creado", str(destino))

    def _exportar_bd(self):
        if self.repo is None:
            messagebox.showerror("Base de datos no disponible", self.repo_error)
            return
        destino = filedialog.asksaveasfilename(
            title="Exportar tablas a Excel",
            initialfile="Respaldo_Cruce_Correos.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Archivo Excel", "*.xlsx")],
        )
        if not destino:
            return
        try:
            ruta = self.repo.exportar_excel(destino)
        except Exception as e:
            messagebox.showerror("No se pudo exportar", str(e))
            return
        messagebox.showinfo("Respaldo exportado", str(ruta))

    def _historial_bd(self):
        if self.repo is None:
            messagebox.showerror("Base de datos no disponible", self.repo_error)
            return
        try:
            filas = self.repo.historial(80)
        except Exception as e:
            messagebox.showerror("No se pudo leer el historial", str(e))
            return
        ventana = tk.Toplevel(self.root)
        ventana.title("Historial de importaciones")
        ventana.geometry("920x420")
        ventana.configure(bg=COLOR_FONDO)
        texto = tk.Text(
            ventana, wrap="none", bg="#FFFFFF", fg=COLOR_TEXTO,
            font=("Consolas", 9), padx=10, pady=10,
        )
        texto.pack(fill="both", expand=True, padx=14, pady=14)
        for fila in filas:
            texto.insert(
                tk.END,
                f"{fila['id']:>3}  {fila['fecha']}  {fila['tipo']:<12} "
                f"{fila['estado']:<16} filas={fila['filas']} "
                f"nuevos={fila['insertados']} act={fila['actualizados']} "
                f"err={fila['errores']}  {fila.get('archivo', '')}\n",
            )
        texto.config(state="disabled")

    # ------------------------------------------------------------------
    # EXPLORADOR DE DATOS
    # ------------------------------------------------------------------
    def _abrir_explorador_datos(self):
        if self.repo is None:
            messagebox.showerror(
                "Base de datos no disponible",
                self.repo_error or "No se pudo abrir la base de datos.",
            )
            return
        if self.ventana_datos is not None and self.ventana_datos.winfo_exists():
            self._refrescar_opciones_datos()
            self._refrescar_datos()
            self.ventana_datos.deiconify()
            self.ventana_datos.lift()
            self.ventana_datos.focus_force()
            return

        ventana = tk.Toplevel(self.root)
        ventana.title("Explorador de datos")
        ventana.geometry("1120x700")
        ventana.minsize(980, 560)
        ventana.configure(bg=COLOR_FONDO)
        ventana.transient(self.root)
        ventana.protocol("WM_DELETE_WINDOW", self._cerrar_explorador_datos)
        self.ventana_datos = ventana

        cabecera = tk.Frame(ventana, bg=COLOR_FONDO)
        cabecera.pack(fill="x", padx=20, pady=(18, 8))
        tk.Label(
            cabecera, text="Explorador de datos", bg=COLOR_FONDO,
            fg=COLOR_TEXTO, font=(FUENTE, 16, "bold"),
        ).pack(side="left")
        ttk.Button(
            cabecera, text="Cerrar", style="Small.TButton",
            command=self._cerrar_explorador_datos,
        ).pack(side="right")

        filtros = tk.Frame(
            ventana, bg=COLOR_TARJETA, highlightbackground=COLOR_BORDE,
            highlightthickness=1,
        )
        filtros.pack(fill="x", padx=20, pady=(0, 12))
        filtros.columnconfigure(5, weight=1)

        tk.Label(
            filtros, text="Vista", bg=COLOR_TARJETA, fg=COLOR_TEXTO,
            font=(FUENTE, 9, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=(14, 6), pady=(12, 6))
        combo_vista = ttk.Combobox(
            filtros, textvariable=self.var_datos_vista,
            values=VISTAS_DATOS, state="readonly", width=18,
        )
        combo_vista.grid(row=0, column=1, sticky="w", padx=(0, 16), pady=(12, 6))
        combo_vista.bind("<<ComboboxSelected>>", self._cambiar_vista_datos)

        tk.Label(
            filtros, text="Carrera", bg=COLOR_TARJETA, fg=COLOR_TEXTO,
            font=(FUENTE, 9, "bold"),
        ).grid(row=0, column=2, sticky="w", padx=(0, 6), pady=(12, 6))
        self.combo_datos_carrera = ttk.Combobox(
            filtros, textvariable=self.var_datos_carrera,
            state="readonly", width=20,
        )
        self.combo_datos_carrera.grid(
            row=0, column=3, sticky="w", padx=(0, 16), pady=(12, 6)
        )
        self.combo_datos_carrera.bind(
            "<<ComboboxSelected>>", self._cambiar_carrera_datos
        )

        tk.Label(
            filtros, text="Centro clinico", bg=COLOR_TARJETA, fg=COLOR_TEXTO,
            font=(FUENTE, 9, "bold"),
        ).grid(row=0, column=4, sticky="w", padx=(0, 6), pady=(12, 6))
        self.combo_datos_centro = ttk.Combobox(
            filtros, textvariable=self.var_datos_centro,
            state="readonly", width=26,
        )
        self.combo_datos_centro.grid(
            row=0, column=5, sticky="w", padx=(0, 16), pady=(12, 6)
        )
        self.combo_datos_centro.bind(
            "<<ComboboxSelected>>", lambda _e: self._refrescar_datos()
        )
        self.lbl_datos_conteo = tk.Label(
            filtros, text="", bg=COLOR_TARJETA, fg=COLOR_TEXTO_SUAVE,
            font=(FUENTE, 9, "bold"),
        )
        self.lbl_datos_conteo.grid(
            row=0, column=6, sticky="e", padx=(0, 14), pady=(12, 6)
        )

        tk.Label(
            filtros, text="Buscar", bg=COLOR_TARJETA, fg=COLOR_TEXTO,
            font=(FUENTE, 9, "bold"),
        ).grid(row=1, column=0, sticky="w", padx=(14, 6), pady=(0, 12))
        entrada = ttk.Entry(filtros, textvariable=self.var_datos_busqueda)
        entrada.grid(
            row=1, column=1, columnspan=5, sticky="ew", padx=(0, 10),
            pady=(0, 12),
        )
        entrada.bind("<KeyRelease>", self._programar_filtro_datos)
        ttk.Button(
            filtros, text="Limpiar", style="Small.TButton",
            command=self._limpiar_filtros_datos,
        ).grid(row=1, column=6, sticky="e", padx=(0, 14), pady=(0, 12))

        cuerpo = tk.Frame(ventana, bg=COLOR_FONDO)
        cuerpo.pack(fill="both", expand=True, padx=20, pady=(0, 8))
        cuerpo.columnconfigure(0, weight=1)
        cuerpo.rowconfigure(0, weight=1)

        self.arbol_datos = ttk.Treeview(
            cuerpo, show="headings", selectmode="browse"
        )
        self.arbol_datos.grid(row=0, column=0, sticky="nsew")
        barra_v = ttk.Scrollbar(
            cuerpo, orient="vertical", command=self.arbol_datos.yview
        )
        barra_v.grid(row=0, column=1, sticky="ns")
        barra_h = ttk.Scrollbar(
            cuerpo, orient="horizontal", command=self.arbol_datos.xview
        )
        barra_h.grid(row=1, column=0, sticky="ew")
        self.arbol_datos.configure(
            yscrollcommand=barra_v.set, xscrollcommand=barra_h.set
        )
        self.arbol_datos.bind(
            "<Double-1>", self._editar_dato_seleccionado
        )

        pie = tk.Frame(ventana, bg=COLOR_FONDO)
        pie.pack(fill="x", padx=20, pady=(0, 14))
        ttk.Button(
            pie, text="Exportar vista", style="Accent.TButton",
            command=self._exportar_datos,
        ).pack(side="right")
        ttk.Button(
            pie, text="Actualizar", style="Small.TButton",
            command=self._refrescar_datos_si_abierto,
        ).pack(side="right", padx=(0, 8))
        ttk.Button(
            pie, text="Eliminar", style="Small.TButton",
            command=self._eliminar_dato_seleccionado,
        ).pack(side="right", padx=(0, 8))
        ttk.Button(
            pie, text="Editar", style="Small.TButton",
            command=self._editar_dato_seleccionado,
        ).pack(side="right", padx=(0, 8))
        ttk.Button(
            pie, text="Nuevo", style="Small.TButton",
            command=self._nuevo_dato,
        ).pack(side="right", padx=(0, 8))
        self._tip(
            pie,
            "Doble clic o Editar para modificar una fila. Carreras y Catalogo "
            "son de solo lectura; los alumnos se relacionan con un centro "
            "mediante su campo clinico en el catalogo.",
            wraplength=680,
        ).pack(side="left", fill="x", expand=True, padx=(0, 12))

        self._refrescar_opciones_datos()
        self._refrescar_datos()

    def _cerrar_explorador_datos(self):
        if self.datos_after is not None:
            try:
                self.root.after_cancel(self.datos_after)
            except Exception:
                pass
            self.datos_after = None
        if self.ventana_datos is not None and self.ventana_datos.winfo_exists():
            self.ventana_datos.destroy()
        self.ventana_datos = None
        self.arbol_datos = None
        self.lbl_datos_conteo = None
        self.columnas_datos = []
        self.filas_datos = []

    def _vista_usa_centro(self):
        return self.var_datos_vista.get() != "Rotaciones"

    def _cambiar_vista_datos(self, _evento=None):
        if not self._vista_usa_centro():
            self.var_datos_centro.set("Todos")
        self._refrescar_opciones_datos()
        self._refrescar_datos()

    def _cambiar_carrera_datos(self, _evento=None):
        self._refrescar_opciones_datos()
        self._refrescar_datos()

    def _refrescar_opciones_datos(self):
        if self.ventana_datos is None or not self.ventana_datos.winfo_exists():
            return
        try:
            carreras = [
                fila["nombre"] for fila in self.repo.listar_carreras()
            ]
        except Exception as e:
            self._agregar_log(f"No se pudieron leer las carreras: {e}")
            carreras = []
        valores = ["Todas"] + carreras
        self.combo_datos_carrera["values"] = valores
        if self.var_datos_carrera.get() not in valores:
            self.var_datos_carrera.set("Todas")

        carrera = (
            "" if self.var_datos_carrera.get() == "Todas"
            else self.var_datos_carrera.get()
        )
        try:
            centros = self.repo.listar_centros(carrera)
        except Exception as e:
            self._agregar_log(f"No se pudieron leer los centros: {e}")
            centros = []
        mapa = {"Todos": None}
        for centro in centros:
            display = centro["nombre"]
            if display in mapa:
                display = f"{display} - {centro['direccion']}"
            base = display
            numero = 2
            while display in mapa:
                display = f"{base} #{numero}"
                numero += 1
            mapa[display] = centro["id"]
        try:
            sin_centro = bool(self.repo.listar_alumnos(carrera, -1)) or bool(
                self.repo.listar_catalogo(carrera, -1)
            )
        except Exception:
            sin_centro = False
        if sin_centro:
            mapa["Sin centro (campo no catalogado)"] = -1
        self.mapa_centros_datos = mapa
        valores_centro = list(mapa)
        self.combo_datos_centro["values"] = valores_centro
        if self.var_datos_centro.get() not in valores_centro:
            self.var_datos_centro.set("Todos")
        self.combo_datos_centro.configure(
            state="readonly" if self._vista_usa_centro() else "disabled"
        )

    def _programar_filtro_datos(self, _evento=None):
        if self.datos_after is not None:
            try:
                self.root.after_cancel(self.datos_after)
            except Exception:
                pass
        self.datos_after = self.root.after(250, self._refrescar_datos)

    def _limpiar_filtros_datos(self):
        self.var_datos_carrera.set("Todas")
        self.var_datos_centro.set("Todos")
        self.var_datos_busqueda.set("")
        self._refrescar_opciones_datos()
        self._refrescar_datos()

    def _valor_dato(self, fila, clave):
        valor = fila.get(clave, "")
        if clave == "activa":
            return "Si" if valor else "No"
        return "" if valor is None else valor

    def _refrescar_datos(self):
        if self.arbol_datos is None or not self.arbol_datos.winfo_exists():
            return
        self.datos_after = None
        vista = self.var_datos_vista.get()
        carrera = (
            "" if self.var_datos_carrera.get() == "Todas"
            else self.var_datos_carrera.get()
        )
        centro_id = self.mapa_centros_datos.get(self.var_datos_centro.get())
        texto = self.var_datos_busqueda.get().strip()
        try:
            if vista == "Alumnos":
                filas = self.repo.listar_alumnos(carrera, centro_id, texto)
            elif vista == "Rotaciones":
                filas = self.repo.listar_rotaciones_admin(carrera, texto)
            elif vista == "Carreras":
                filas = self.repo.listar_carreras(centro_id, texto)
            elif vista == "Campos clinicos":
                filas = self.repo.listar_campos_admin(
                    carrera, centro_id, texto
                )
            elif vista == "Centros clinicos":
                filas = self.repo.listar_centros(carrera, centro_id, texto)
            elif vista == "Tutores":
                filas = self.repo.listar_tutores(carrera, centro_id, texto)
            else:
                filas = self.repo.listar_catalogo(carrera, centro_id, texto)
        except Exception as e:
            self._agregar_log(f"No se pudo consultar el explorador: {e}")
            messagebox.showerror("No se pudo consultar", str(e))
            return

        if vista == "Carreras" and carrera:
            objetivo = g.normalizar(carrera)
            filas = [
                fila for fila in filas
                if g.normalizar(fila.get("nombre", "")) == objetivo
            ]

        columnas = COLUMNAS_DATOS[vista]
        self.columnas_datos = columnas
        self.filas_datos = filas
        claves = [clave for clave, _titulo, _ancho in columnas]
        self.arbol_datos["columns"] = claves
        for clave, titulo, ancho in columnas:
            self.arbol_datos.heading(clave, text=titulo, anchor="w")
            self.arbol_datos.column(
                clave, width=ancho, minwidth=60, stretch=True, anchor="w"
            )
        self.arbol_datos.delete(*self.arbol_datos.get_children())
        for fila in filas:
            valores = [self._valor_dato(fila, clave) for clave in claves]
            if fila.get("id") is not None:
                self.arbol_datos.insert(
                    "", "end", iid=str(fila["id"]), values=valores
                )
            else:
                self.arbol_datos.insert("", "end", values=valores)
        if self.lbl_datos_conteo is not None:
            self.lbl_datos_conteo.config(text=f"{len(filas)} resultados")

    def _refrescar_datos_si_abierto(self):
        if self.ventana_datos is not None and self.ventana_datos.winfo_exists():
            self._refrescar_opciones_datos()
            self._refrescar_datos()

    def _exportar_datos(self):
        if not self.filas_datos:
            messagebox.showwarning(
                "Sin datos", "La vista actual no tiene resultados para exportar."
            )
            return
        vista = self.var_datos_vista.get()
        destino = filedialog.asksaveasfilename(
            title="Exportar vista",
            initialfile=f"Datos_{g.safe_filename(vista)}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Archivo Excel", "*.xlsx")],
        )
        if not destino:
            return
        try:
            ruta = self.repo.exportar_vista(
                destino, self.columnas_datos, self.filas_datos
            )
        except Exception as e:
            messagebox.showerror("No se pudo exportar", str(e))
            return
        messagebox.showinfo("Vista exportada", str(ruta))

    # ------------------------------------------------------------------
    # EDICION DE DATOS DEL EXPLORADOR
    # ------------------------------------------------------------------
    def _ventana_formulario(self, titulo, ancho=680, alto=560):
        ventana = tk.Toplevel(self.ventana_datos or self.root)
        ventana.title(titulo)
        ventana.geometry(f"{ancho}x{alto}")
        ventana.minsize(520, 360)
        ventana.configure(bg=COLOR_FONDO)
        ventana.transient(self.ventana_datos or self.root)
        ventana.grab_set()
        cuerpo = tk.Frame(
            ventana, bg=COLOR_TARJETA, highlightbackground=COLOR_BORDE,
            highlightthickness=1,
        )
        cuerpo.pack(fill="both", expand=True, padx=18, pady=(18, 8))
        cuerpo.columnconfigure(1, weight=1)
        pie = tk.Frame(ventana, bg=COLOR_FONDO)
        pie.pack(fill="x", padx=18, pady=(0, 16))
        return ventana, cuerpo, pie

    def _form_campo_texto(self, padre, fila, texto, variable):
        tk.Label(
            padre, text=texto, bg=COLOR_TARJETA, fg=COLOR_TEXTO,
            font=(FUENTE, 9, "bold"),
        ).grid(row=fila, column=0, sticky="w", padx=(14, 10), pady=6)
        entrada = ttk.Entry(padre, textvariable=variable)
        entrada.grid(row=fila, column=1, sticky="ew", padx=(0, 14), pady=6)
        return entrada

    def _form_combo(self, padre, fila, texto, variable, valores, estado="readonly"):
        tk.Label(
            padre, text=texto, bg=COLOR_TARJETA, fg=COLOR_TEXTO,
            font=(FUENTE, 9, "bold"),
        ).grid(row=fila, column=0, sticky="w", padx=(14, 10), pady=6)
        combo = ttk.Combobox(
            padre, textvariable=variable, values=valores, state=estado
        )
        combo.grid(row=fila, column=1, sticky="ew", padx=(0, 14), pady=6)
        return combo

    def _carreras_formulario(self):
        return self.repo.listar_carreras()

    def _mapa_carreras(self):
        return {
            g.normalizar(fila["nombre"]): fila["id"]
            for fila in self.repo.listar_carreras()
        }

    def _despues_cambio_datos(self):
        self._refrescar_datos_si_abierto()
        try:
            self._refrescar_bd()
        except Exception:
            pass
        if self._usar_bd():
            self._recargar_rotaciones()
        self._actualizar_resumen()

    def _dato_seleccionado(self):
        if self.arbol_datos is None or not self.arbol_datos.winfo_exists():
            return None, None
        seleccion = self.arbol_datos.selection()
        if not seleccion:
            messagebox.showinfo(
                "Sin seleccion", "Selecciona una fila de la vista actual."
            )
            return None, None
        return self.var_datos_vista.get(), int(seleccion[0])

    def _editar_dato_seleccionado(self, evento=None):
        if evento is not None and self.arbol_datos is not None:
            fila = self.arbol_datos.identify_row(evento.y)
            if not fila:
                return
            self.arbol_datos.selection_set(fila)
        vista, dato_id = self._dato_seleccionado()
        if dato_id is None:
            return
        if vista == "Alumnos":
            self._form_alumno(dato_id)
        elif vista == "Rotaciones":
            self._form_rotacion(dato_id)
        elif vista == "Campos clinicos":
            self._form_campo(dato_id)
        elif vista == "Centros clinicos":
            self._form_centro(dato_id)
        elif vista == "Tutores":
            self._form_tutor(dato_id)
        else:
            messagebox.showinfo(
                "Vista de solo lectura",
                "Esta vista se actualiza mediante importacion o desde "
                "Centros, Tutores y Campos clinicos.",
            )

    def _nuevo_dato(self):
        if self.arbol_datos is None:
            return
        vista = self.var_datos_vista.get()
        if vista == "Alumnos":
            self._form_alumno()
        elif vista == "Rotaciones":
            self._form_rotacion()
        elif vista == "Campos clinicos":
            self._form_campo()
        elif vista == "Centros clinicos":
            self._form_centro()
        elif vista == "Tutores":
            self._form_tutor()
        else:
            messagebox.showinfo(
                "Vista de solo lectura",
                "Para agregar datos usa Alumnos, Rotaciones, Campos, "
                "Centros o Tutores.",
            )

    def _eliminar_dato_seleccionado(self):
        vista, dato_id = self._dato_seleccionado()
        if dato_id is None:
            return
        try:
            if vista == "Alumnos":
                alumno = self.repo.obtener_alumno(dato_id)
                asignaciones = self.repo.contar_asignaciones_alumno(dato_id)
                detalle = (
                    f"\n\nTambien se eliminaran {asignaciones} asignaciones."
                    if asignaciones else ""
                )
                if not messagebox.askyesno(
                    "Eliminar alumno",
                    f"Eliminar a {alumno['nombre']}?{detalle}",
                ):
                    return
                self.repo.eliminar_alumno(dato_id)
            elif vista == "Rotaciones":
                rotacion = self.repo.obtener_rotacion(dato_id)
                if not messagebox.askyesno(
                    "Eliminar rotacion",
                    f"Eliminar {rotacion['codigo']} de "
                    f"{rotacion['periodo']}?\n\n"
                    f"Se eliminaran {len(rotacion['asignaciones'])} asignaciones.",
                ):
                    return
                self.repo.eliminar_rotacion(dato_id)
            elif vista == "Campos clinicos":
                campo = self.repo.obtener_campo(dato_id)
                if not messagebox.askyesno(
                    "Eliminar campo",
                    f"Eliminar el campo {campo['nombre']}?",
                ):
                    return
                self.repo.eliminar_campo(dato_id)
            elif vista == "Centros clinicos":
                centro = self.repo.obtener_centro(dato_id)
                if not messagebox.askyesno(
                    "Eliminar centro",
                    f"Eliminar el centro {centro['nombre']}?",
                ):
                    return
                self.repo.eliminar_centro(dato_id)
            elif vista == "Tutores":
                tutor = self.repo.obtener_tutor(dato_id)
                if not messagebox.askyesno(
                    "Eliminar tutor",
                    f"Eliminar a {tutor['nombre']}?",
                ):
                    return
                self.repo.eliminar_tutor(dato_id)
            else:
                messagebox.showinfo(
                    "Vista de solo lectura",
                    "Esta vista no permite eliminacion directa.",
                )
                return
        except Exception as e:
            messagebox.showerror("No se pudo eliminar", str(e))
            return
        self._agregar_log(f"Registro eliminado desde el explorador: {vista} {dato_id}")
        self._despues_cambio_datos()

    def _form_alumno(self, alumno_id=None):
        alumno = (
            self.repo.obtener_alumno(alumno_id) if alumno_id is not None
            else None
        )
        carreras = self._carreras_formulario()
        if not carreras:
            messagebox.showwarning(
                "Sin carreras", "Primero importa o crea una carrera."
            )
            return
        nombres = [fila["nombre"] for fila in carreras]
        mapa = {g.normalizar(fila["nombre"]): fila["id"] for fila in carreras}
        carrera_actual = (
            alumno["carrera"] if alumno
            else (
                self.var_datos_carrera.get()
                if self.var_datos_carrera.get() != "Todas"
                else nombres[0]
            )
        )
        var_carrera = tk.StringVar(value=carrera_actual)
        var_rut = tk.StringVar(value=alumno["rut"] if alumno else "")
        var_nombre = tk.StringVar(value=alumno["nombre"] if alumno else "")
        var_correo = tk.StringVar(value=alumno["correo"] if alumno else "")
        var_area = tk.StringVar(value=alumno["area"] if alumno else "")
        var_tipo = tk.StringVar(value=alumno["tipo"] if alumno else "")

        ventana, cuerpo, pie = self._ventana_formulario(
            "Editar alumno" if alumno else "Nuevo alumno", alto=440
        )
        combo_carrera = self._form_combo(
            cuerpo, 0, "Carrera", var_carrera, nombres
        )
        if alumno:
            combo_carrera.configure(state="disabled")
        self._form_campo_texto(cuerpo, 1, "RUT", var_rut)
        self._form_campo_texto(cuerpo, 2, "Nombre", var_nombre)
        self._form_campo_texto(cuerpo, 3, "Correo", var_correo)
        self._form_campo_texto(cuerpo, 4, "Area", var_area)
        self._form_campo_texto(cuerpo, 5, "Tipo", var_tipo)

        def guardar():
            try:
                carrera_id = mapa.get(g.normalizar(var_carrera.get()))
                if not carrera_id:
                    raise ValueError("Selecciona una carrera valida.")
                if alumno:
                    self.repo.actualizar_alumno(
                        alumno_id, var_rut.get(), var_nombre.get(),
                        var_correo.get(), var_area.get(), var_tipo.get(),
                    )
                else:
                    self.repo.crear_alumno(
                        carrera_id, var_rut.get(), var_nombre.get(),
                        var_correo.get(), var_area.get(), var_tipo.get(),
                    )
            except Exception as e:
                messagebox.showerror("No se pudo guardar", str(e), parent=ventana)
                return
            ventana.destroy()
            self._despues_cambio_datos()

        ttk.Button(
            pie, text="Cancelar", style="Small.TButton",
            command=ventana.destroy,
        ).pack(side="right", padx=(0, 8))
        ttk.Button(
            pie, text="Guardar", style="Accent.TButton", command=guardar
        ).pack(side="right")

    def _form_tutor(self, tutor_id=None):
        tutor = self.repo.obtener_tutor(tutor_id) if tutor_id else None
        var_nombre = tk.StringVar(value=tutor["nombre"] if tutor else "")
        var_correo = tk.StringVar(value=tutor["correo"] if tutor else "")
        var_origen = tk.StringVar(
            value=tutor["correo_origen"] if tutor else ""
        )
        ventana, cuerpo, pie = self._ventana_formulario(
            "Editar tutor" if tutor else "Nuevo tutor", alto=300
        )
        self._form_campo_texto(cuerpo, 0, "Nombre", var_nombre)
        self._form_campo_texto(cuerpo, 1, "Correo", var_correo)
        self._form_combo(
            cuerpo, 2, "Origen", var_origen,
            ("", "Correo_Tutor", "Tutor", "Contacto", "Manual"), "normal",
        )

        def guardar():
            try:
                if tutor:
                    self.repo.actualizar_tutor(
                        tutor_id, var_nombre.get(), var_correo.get(),
                        var_origen.get(),
                    )
                else:
                    self.repo.crear_tutor(
                        var_nombre.get(), var_correo.get(), var_origen.get()
                    )
            except Exception as e:
                messagebox.showerror("No se pudo guardar", str(e), parent=ventana)
                return
            ventana.destroy()
            self._despues_cambio_datos()

        ttk.Button(
            pie, text="Cancelar", style="Small.TButton",
            command=ventana.destroy,
        ).pack(side="right", padx=(0, 8))
        ttk.Button(
            pie, text="Guardar", style="Accent.TButton", command=guardar
        ).pack(side="right")

    def _form_centro(self, centro_id=None):
        centro = self.repo.obtener_centro(centro_id) if centro_id else None
        var_nombre = tk.StringVar(value=centro["nombre"] if centro else "")
        var_direccion = tk.StringVar(
            value=centro["direccion"] if centro else ""
        )
        var_contacto = tk.StringVar(value=centro["contacto"] if centro else "")
        var_hora = tk.StringVar(
            value=centro["hora_ingreso"] if centro else ""
        )
        ventana, cuerpo, pie = self._ventana_formulario(
            "Editar centro" if centro else "Nuevo centro", alto=340
        )
        self._form_campo_texto(cuerpo, 0, "Nombre", var_nombre)
        self._form_campo_texto(cuerpo, 1, "Direccion", var_direccion)
        self._form_campo_texto(cuerpo, 2, "Contacto", var_contacto)
        self._form_campo_texto(cuerpo, 3, "Hora ingreso", var_hora)

        def guardar():
            try:
                if centro:
                    self.repo.actualizar_centro(
                        centro_id, var_nombre.get(), var_direccion.get(),
                        var_contacto.get(), var_hora.get(),
                    )
                else:
                    self.repo.crear_centro(
                        var_nombre.get(), var_direccion.get(),
                        var_contacto.get(), var_hora.get(),
                    )
            except Exception as e:
                messagebox.showerror("No se pudo guardar", str(e), parent=ventana)
                return
            ventana.destroy()
            self._despues_cambio_datos()

        ttk.Button(
            pie, text="Cancelar", style="Small.TButton",
            command=ventana.destroy,
        ).pack(side="right", padx=(0, 8))
        ttk.Button(
            pie, text="Guardar", style="Accent.TButton", command=guardar
        ).pack(side="right")

    def _form_campo(self, campo_id=None):
        campo = self.repo.obtener_campo(campo_id) if campo_id else None
        carreras = self._carreras_formulario()
        if not carreras:
            messagebox.showwarning(
                "Sin carreras", "Primero importa o crea una carrera."
            )
            return
        nombres = [fila["nombre"] for fila in carreras]
        mapa = {g.normalizar(fila["nombre"]): fila["id"] for fila in carreras}
        carrera_actual = (
            campo["carrera"] if campo
            else (
                self.var_datos_carrera.get()
                if self.var_datos_carrera.get() != "Todas"
                else nombres[0]
            )
        )
        var_carrera = tk.StringVar(value=carrera_actual)
        var_nombre = tk.StringVar(value=campo["nombre"] if campo else "")
        var_corto = tk.StringVar(value=campo["nombre_corto"] if campo else "")
        ventana, cuerpo, pie = self._ventana_formulario(
            "Editar campo" if campo else "Nuevo campo", alto=320
        )
        combo_carrera = self._form_combo(
            cuerpo, 0, "Carrera", var_carrera, nombres
        )
        if campo:
            combo_carrera.configure(state="disabled")
        self._form_campo_texto(cuerpo, 1, "Campo clinico", var_nombre)
        self._form_campo_texto(cuerpo, 2, "Nombre corto", var_corto)

        def guardar():
            try:
                carrera_id = mapa.get(g.normalizar(var_carrera.get()))
                if not carrera_id:
                    raise ValueError("Selecciona una carrera valida.")
                if campo:
                    self.repo.actualizar_campo(
                        campo_id, var_nombre.get(), var_corto.get()
                    )
                else:
                    self.repo.crear_campo(
                        carrera_id, var_nombre.get(), var_corto.get()
                    )
            except Exception as e:
                messagebox.showerror("No se pudo guardar", str(e), parent=ventana)
                return
            ventana.destroy()
            self._despues_cambio_datos()

        ttk.Button(
            pie, text="Cancelar", style="Small.TButton",
            command=ventana.destroy,
        ).pack(side="right", padx=(0, 8))
        ttk.Button(
            pie, text="Guardar", style="Accent.TButton", command=guardar
        ).pack(side="right")

    def _form_rotacion(self, rotacion_id=None):
        rotacion = (
            self.repo.obtener_rotacion(rotacion_id) if rotacion_id else None
        )
        carreras = self._carreras_formulario()
        if not carreras:
            messagebox.showwarning(
                "Sin carreras", "Primero importa o crea una carrera."
            )
            return
        nombres = [fila["nombre"] for fila in carreras]
        mapa_carreras = {
            g.normalizar(fila["nombre"]): fila["id"] for fila in carreras
        }
        carrera_actual = (
            rotacion["carrera"] if rotacion
            else (
                self.var_datos_carrera.get()
                if self.var_datos_carrera.get() != "Todas"
                else nombres[0]
            )
        )
        periodos = [fila["nombre"] for fila in self.repo.listar_periodos()]
        var_carrera = tk.StringVar(value=carrera_actual)
        var_periodo = tk.StringVar(
            value=rotacion["periodo"] if rotacion else self.var_periodo.get()
        )
        var_codigo = tk.StringVar(value=rotacion["codigo"] if rotacion else "")
        var_inicio = tk.StringVar(
            value=rotacion["fecha_inicio"] if rotacion else ""
        )
        var_fin = tk.StringVar(value=rotacion["fecha_fin"] if rotacion else "")
        var_texto = tk.StringVar(
            value=rotacion["fecha_texto"] if rotacion else ""
        )
        asignaciones = []
        if rotacion:
            asignaciones = [
                {
                    "alumno_id": item["alumno_id"],
                    "campo_id": item["campo_id"],
                    "alumno": item["alumno"],
                    "rut": item["rut"],
                    "campo": item["campo"],
                    "orden": item.get("orden", 0),
                }
                for item in rotacion["asignaciones"]
            ]

        ventana, cuerpo, pie = self._ventana_formulario(
            "Editar rotacion" if rotacion else "Nueva rotacion",
            ancho=780, alto=680,
        )
        cuerpo.rowconfigure(7, weight=1)
        combo_carrera = self._form_combo(
            cuerpo, 0, "Carrera", var_carrera, nombres
        )
        if rotacion:
            combo_carrera.configure(state="disabled")
        self._form_combo(
            cuerpo, 1, "Periodo", var_periodo, periodos, "normal"
        )
        self._form_campo_texto(cuerpo, 2, "Codigo", var_codigo)
        self._form_campo_texto(cuerpo, 3, "Inicio (YYYY-MM-DD)", var_inicio)
        self._form_campo_texto(cuerpo, 4, "Termino (YYYY-MM-DD)", var_fin)
        self._form_campo_texto(cuerpo, 5, "Texto de fechas", var_texto)

        tk.Label(
            cuerpo, text="Alumnos y campos asignados", bg=COLOR_TARJETA,
            fg=COLOR_TEXTO, font=(FUENTE, 10, "bold"),
        ).grid(row=6, column=0, columnspan=2, sticky="w", padx=14, pady=(10, 4))

        marco = tk.Frame(cuerpo, bg=COLOR_TARJETA)
        marco.grid(row=7, column=0, columnspan=2, sticky="nsew", padx=14, pady=(0, 10))
        marco.columnconfigure(0, weight=1)
        marco.rowconfigure(0, weight=1)
        arbol = ttk.Treeview(
            marco, columns=("alumno", "rut", "campo"),
            show="headings", height=7, selectmode="browse",
        )
        for clave, titulo, ancho in (
            ("alumno", "Alumno", 250),
            ("rut", "RUT", 120),
            ("campo", "Campo clinico", 260),
        ):
            arbol.heading(clave, text=titulo, anchor="w")
            arbol.column(clave, width=ancho, stretch=True, anchor="w")
        arbol.grid(row=0, column=0, sticky="nsew")
        barra = ttk.Scrollbar(
            marco, orient="vertical", command=arbol.yview
        )
        barra.grid(row=0, column=1, sticky="ns")
        arbol.configure(yscrollcommand=barra.set)

        controles = tk.Frame(cuerpo, bg=COLOR_TARJETA)
        controles.grid(row=8, column=0, columnspan=2, sticky="ew", padx=14)
        controles.columnconfigure(1, weight=1)
        controles.columnconfigure(3, weight=1)
        tk.Label(
            controles, text="Alumno", bg=COLOR_TARJETA, fg=COLOR_TEXTO,
            font=(FUENTE, 9, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=(0, 6))
        var_alumno = tk.StringVar()
        combo_alumno = ttk.Combobox(
            controles, textvariable=var_alumno, state="readonly"
        )
        combo_alumno.grid(row=0, column=1, sticky="ew", padx=(0, 10))
        tk.Label(
            controles, text="Campo", bg=COLOR_TARJETA, fg=COLOR_TEXTO,
            font=(FUENTE, 9, "bold"),
        ).grid(row=0, column=2, sticky="w", padx=(0, 6))
        var_campo = tk.StringVar()
        combo_campo = ttk.Combobox(
            controles, textvariable=var_campo, state="readonly"
        )
        combo_campo.grid(row=0, column=3, sticky="ew", padx=(0, 10))
        botones_asig = tk.Frame(controles, bg=COLOR_TARJETA)
        botones_asig.grid(row=0, column=4, sticky="e")

        mapa_alumnos = {}
        mapa_campos = {}

        def render_asignaciones():
            arbol.delete(*arbol.get_children())
            for indice, item in enumerate(asignaciones):
                arbol.insert(
                    "", "end", iid=str(indice),
                    values=(item["alumno"], item.get("rut", ""), item["campo"]),
                )

        def refrescar_selectores(_evento=None):
            mapa_alumnos.clear()
            mapa_campos.clear()
            carrera_id = mapa_carreras.get(g.normalizar(var_carrera.get()))
            alumnos = (
                self.repo.listar_alumnos_selector(carrera_id)
                if carrera_id else []
            )
            campos = (
                self.repo.listar_campos_selector(carrera_id)
                if carrera_id else []
            )
            valores_alumnos = []
            for alumno in alumnos:
                display = alumno["nombre"]
                if alumno.get("rut"):
                    display = f"{display} ({alumno['rut']})"
                base = display
                numero = 2
                while display in mapa_alumnos:
                    display = f"{base} #{numero}"
                    numero += 1
                mapa_alumnos[display] = alumno
                valores_alumnos.append(display)
            valores_campos = []
            for campo in campos:
                display = campo["nombre"]
                base = display
                numero = 2
                while display in mapa_campos:
                    display = f"{base} #{numero}"
                    numero += 1
                mapa_campos[display] = campo
                valores_campos.append(display)
            combo_alumno["values"] = valores_alumnos
            combo_campo["values"] = valores_campos
            var_alumno.set(valores_alumnos[0] if valores_alumnos else "")
            var_campo.set(valores_campos[0] if valores_campos else "")

        def agregar_asignacion():
            alumno = mapa_alumnos.get(var_alumno.get())
            campo = mapa_campos.get(var_campo.get())
            if not alumno or not campo:
                messagebox.showwarning(
                    "Datos incompletos",
                    "Selecciona un alumno y un campo clinico.",
                    parent=ventana,
                )
                return
            if any(
                item["alumno_id"] == alumno["id"]
                and item["campo_id"] == campo["id"]
                for item in asignaciones
            ):
                messagebox.showinfo(
                    "Asignacion repetida",
                    "Ese alumno ya esta asignado a ese campo.",
                    parent=ventana,
                )
                return
            asignaciones.append(
                {
                    "alumno_id": alumno["id"],
                    "campo_id": campo["id"],
                    "alumno": alumno["nombre"],
                    "rut": alumno.get("rut", ""),
                    "campo": campo["nombre"],
                    "orden": len(asignaciones),
                }
            )
            render_asignaciones()

        def quitar_asignacion():
            seleccion = arbol.selection()
            if not seleccion:
                return
            indice = int(seleccion[0])
            if 0 <= indice < len(asignaciones):
                asignaciones.pop(indice)
                render_asignaciones()

        ttk.Button(
            botones_asig, text="Agregar", style="Small.TButton",
            command=agregar_asignacion,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            botones_asig, text="Quitar", style="Small.TButton",
            command=quitar_asignacion,
        ).pack(side="left")

        def cambiar_carrera(_evento=None):
            if rotacion:
                return
            asignaciones.clear()
            render_asignaciones()
            refrescar_selectores()

        combo_carrera.bind("<<ComboboxSelected>>", cambiar_carrera)

        def guardar():
            carrera_id = mapa_carreras.get(g.normalizar(var_carrera.get()))
            if not carrera_id:
                messagebox.showerror(
                    "Carrera invalida", "Selecciona una carrera valida.",
                    parent=ventana,
                )
                return
            try:
                if rotacion:
                    self.repo.actualizar_rotacion(
                        rotacion_id, var_periodo.get(), var_codigo.get(),
                        var_inicio.get(), var_fin.get(), var_texto.get(),
                        asignaciones,
                    )
                else:
                    self.repo.crear_rotacion(
                        carrera_id, var_periodo.get(), var_codigo.get(),
                        var_inicio.get(), var_fin.get(), var_texto.get(),
                        asignaciones,
                    )
            except Exception as e:
                messagebox.showerror("No se pudo guardar", str(e), parent=ventana)
                return
            ventana.destroy()
            self._despues_cambio_datos()

        ttk.Button(
            pie, text="Cancelar", style="Small.TButton",
            command=ventana.destroy,
        ).pack(side="right", padx=(0, 8))
        ttk.Button(
            pie, text="Guardar", style="Accent.TButton", command=guardar
        ).pack(side="right")

        render_asignaciones()
        refrescar_selectores()

    def _abrir_diccionario(self):
        if self.ventana_dic is not None and self.ventana_dic.winfo_exists():
            self.ventana_dic.deiconify()
            self.ventana_dic.lift()
            self._filtrar_diccionario()
            return

        ventana = tk.Toplevel(self.root)
        ventana.title("Diccionario de campos clinicos")
        ventana.geometry("980x600")
        ventana.minsize(860, 520)
        ventana.configure(bg=COLOR_FONDO)
        ventana.transient(self.root)
        ventana.protocol("WM_DELETE_WINDOW", self._cerrar_diccionario)
        self.ventana_dic = ventana

        cabecera = tk.Frame(ventana, bg=COLOR_FONDO)
        cabecera.pack(fill="x", padx=18, pady=(16, 8))
        tk.Label(
            cabecera, text="Diccionario de campos clinicos",
            bg=COLOR_FONDO, fg=COLOR_TEXTO, font=(FUENTE, 15, "bold"),
        ).pack(anchor="w")
        tk.Label(
            cabecera,
            text="Nombres completos y abreviaturas usadas en cartas y correos.",
            bg=COLOR_FONDO, fg=COLOR_TEXTO_SUAVE, font=(FUENTE, 9),
        ).pack(anchor="w", pady=(3, 0))

        filtro = tk.Frame(ventana, bg=COLOR_FONDO)
        filtro.pack(fill="x", padx=18, pady=(4, 10))
        tk.Label(
            filtro, text="Buscar", bg=COLOR_FONDO, fg=COLOR_TEXTO_SUAVE,
            font=(FUENTE, 9),
        ).pack(side="left", padx=(0, 8))
        self.var_busqueda_dic = tk.StringVar()
        entrada = ttk.Entry(
            filtro, textvariable=self.var_busqueda_dic,
        )
        entrada.pack(side="left", fill="x", expand=True)
        entrada.bind(
            "<KeyRelease>", lambda _e: self._filtrar_diccionario()
        )
        entrada.focus_set()
        self.lbl_dic_conteo = tk.Label(
            filtro, text="", bg=COLOR_FONDO, fg=COLOR_TEXTO_SUAVE,
            font=(FUENTE, 9),
        )
        self.lbl_dic_conteo.pack(side="right", padx=(10, 0))

        cuerpo = tk.Frame(ventana, bg=COLOR_FONDO)
        cuerpo.pack(fill="both", expand=True, padx=18, pady=(0, 8))
        cuerpo.columnconfigure(0, weight=3)
        cuerpo.columnconfigure(1, weight=2)
        cuerpo.rowconfigure(0, weight=1)

        lista = tk.Frame(
            cuerpo, bg=COLOR_TARJETA, highlightbackground=COLOR_BORDE,
            highlightthickness=1,
        )
        lista.grid(row=0, column=0, sticky="nsew", padx=(0, 7))
        lista.columnconfigure(0, weight=1)
        lista.rowconfigure(1, weight=1)
        tk.Label(
            lista, text="Campos configurados", bg=COLOR_TARJETA,
            fg=COLOR_TEXTO, font=(FUENTE, 11, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(12, 6))

        self.arbol_dic = ttk.Treeview(
            lista, columns=("Campo", "Abreviatura"), show="headings",
            selectmode="browse",
        )
        self.arbol_dic.heading(
            "Campo", text="Campo clinico", anchor="w"
        )
        self.arbol_dic.heading(
            "Abreviatura", text="Abreviatura", anchor="w"
        )
        self.arbol_dic.column("Campo", width=420, anchor="w")
        self.arbol_dic.column("Abreviatura", width=140, anchor="w")
        self.arbol_dic.grid(
            row=1, column=0, sticky="nsew", padx=(14, 0), pady=(0, 14)
        )
        barra = ttk.Scrollbar(
            lista, orient="vertical", command=self.arbol_dic.yview
        )
        barra.grid(row=1, column=1, sticky="ns", pady=(0, 14))
        self.arbol_dic.configure(yscrollcommand=barra.set)
        self.arbol_dic.bind(
            "<<TreeviewSelect>>", self._seleccionar_campo_dic
        )

        formulario = self._card(
            cuerpo, "Editar campo", "Los cambios se guardan en config.json.",
            fila=0, columna=1, padx=(7, 0),
        )
        formulario.columnconfigure(0, weight=1)
        tk.Label(
            formulario, text="Nombre del campo", bg=COLOR_TARJETA,
            fg=COLOR_TEXTO, font=(FUENTE, 9, "bold"),
        ).grid(row=0, column=0, sticky="w")
        ttk.Entry(
            formulario, textvariable=self.var_dic_campo,
        ).grid(row=1, column=0, sticky="ew", pady=(4, 10))
        tk.Label(
            formulario, text="Abreviatura", bg=COLOR_TARJETA,
            fg=COLOR_TEXTO, font=(FUENTE, 9, "bold"),
        ).grid(row=2, column=0, sticky="w")
        ttk.Entry(
            formulario, textvariable=self.var_dic_abrev,
        ).grid(row=3, column=0, sticky="ew", pady=(4, 10))

        ttk.Button(
            formulario, text="Agregar", style="Secondary.TButton",
            command=self._agregar_campo_dic,
        ).grid(row=4, column=0, sticky="ew", pady=(0, 4))
        ttk.Button(
            formulario, text="Guardar cambios", style="Accent.TButton",
            command=self._actualizar_campo_dic,
        ).grid(row=5, column=0, sticky="ew", pady=4)
        ttk.Button(
            formulario, text="Eliminar", style="Small.TButton",
            command=self._eliminar_campo_dic,
        ).grid(row=6, column=0, sticky="ew", pady=4)
        ttk.Button(
            formulario, text="Limpiar", style="Ghost.TButton",
            command=self._limpiar_formulario_dic,
        ).grid(row=7, column=0, sticky="ew")

        self.lbl_dic_estado = tk.Label(
            formulario, text="Selecciona un campo o crea uno nuevo.",
            bg=COLOR_TARJETA, fg=COLOR_TEXTO_SUAVE, font=(FUENTE, 9),
            wraplength=280, justify="left", anchor="w",
        )
        self.lbl_dic_estado.grid(row=8, column=0, sticky="ew", pady=(10, 0))

        pie = tk.Frame(ventana, bg=COLOR_FONDO)
        pie.pack(fill="x", padx=18, pady=(0, 14))
        ttk.Button(
            pie, text="Recargar config.json", style="Small.TButton",
            command=self._recargar_diccionario,
        ).pack(side="left")
        ttk.Button(
            pie, text="Cerrar", style="Small.TButton",
            command=self._cerrar_diccionario,
        ).pack(side="right")

        self._limpiar_formulario_dic()
        self._filtrar_diccionario()

    def _cerrar_diccionario(self):
        if self.ventana_dic is not None:
            self.ventana_dic.destroy()
            self.ventana_dic = None
            self.arbol_dic = None
            self.lbl_dic_estado = None
            self.dic_seleccionado = None

    def _seleccionar_campo_dic(self, _evento=None):
        if self.arbol_dic is None:
            return
        seleccion = self.arbol_dic.selection()
        if not seleccion:
            return
        valores = self.arbol_dic.item(seleccion[0], "values")
        if len(valores) < 2:
            return
        self.dic_seleccionado = valores[0]
        self.var_dic_campo.set(valores[0])
        self.var_dic_abrev.set(valores[1])
        if self.lbl_dic_estado is not None:
            self.lbl_dic_estado.config(text=f"Editando: {valores[1]}")

    def _limpiar_formulario_dic(self):
        self.dic_seleccionado = None
        self.var_dic_campo.set("")
        self.var_dic_abrev.set("")
        if self.arbol_dic is not None and self.arbol_dic.winfo_exists():
            self.arbol_dic.selection_remove(self.arbol_dic.selection())
        if self.lbl_dic_estado is not None:
            self.lbl_dic_estado.config(
                text="Nuevo campo. Completa nombre y abreviatura."
            )

    def _datos_formulario_dic(self):
        campo = self.var_dic_campo.get().strip()
        abreviatura = self.var_dic_abrev.get().strip()
        if not campo or not abreviatura:
            messagebox.showwarning(
                "Datos incompletos",
                "Completa el nombre del campo y su abreviatura.",
            )
            return None
        return campo, abreviatura

    def _agregar_campo_dic(self):
        datos = self._datos_formulario_dic()
        if not datos:
            return
        campo, abreviatura = datos
        campos = g.CONFIG.setdefault("campos_clinicos", {})
        for existente in campos:
            if g.normalizar(existente) == g.normalizar(campo):
                messagebox.showwarning(
                    "Campo existente",
                    "Ya existe un campo con ese nombre. Edita el existente.",
                )
                return
        campos[campo] = abreviatura
        self.dic_seleccionado = campo
        if self._guardar_diccionario():
            if self.lbl_dic_estado is not None:
                self.lbl_dic_estado.config(text=f"Agregado: {abreviatura}")

    def _actualizar_campo_dic(self):
        original = self.dic_seleccionado
        if not original:
            messagebox.showwarning(
                "Sin seleccion",
                "Selecciona un campo de la lista para editarlo.",
            )
            return
        datos = self._datos_formulario_dic()
        if not datos:
            return
        campo, abreviatura = datos
        campos = g.CONFIG.setdefault("campos_clinicos", {})
        if g.normalizar(campo) != g.normalizar(original):
            for existente in campos:
                if g.normalizar(existente) == g.normalizar(campo):
                    messagebox.showwarning(
                        "Campo existente",
                        "Ya existe un campo con ese nombre.",
                    )
                    return
        if original in campos:
            del campos[original]
        campos[campo] = abreviatura
        self._renombrar_alias_dic(original, campo)
        self.dic_seleccionado = campo
        if self._guardar_diccionario():
            if self.lbl_dic_estado is not None:
                self.lbl_dic_estado.config(text=f"Guardado: {abreviatura}")

    def _renombrar_alias_dic(self, original, nuevo):
        alias = g.CONFIG.setdefault("alias_campos", {})
        for clave in list(alias):
            if g.normalizar(clave) == g.normalizar(original):
                valor = alias.pop(clave)
                if g.normalizar(str(valor)) == g.normalizar(original):
                    valor = nuevo
                alias[nuevo] = valor
        for clave, valor in list(alias.items()):
            if g.normalizar(str(valor)) == g.normalizar(original):
                alias[clave] = nuevo

    def _eliminar_campo_dic(self):
        campo = self.dic_seleccionado
        if not campo:
            messagebox.showwarning(
                "Sin seleccion",
                "Selecciona un campo de la lista para eliminarlo.",
            )
            return
        if not messagebox.askyesno(
            "Eliminar campo",
            f"Se eliminara '{campo}' del diccionario.\n\nDeseas continuar?",
        ):
            return
        campos = g.CONFIG.setdefault("campos_clinicos", {})
        campos.pop(campo, None)
        alias = g.CONFIG.setdefault("alias_campos", {})
        for clave, valor in list(alias.items()):
            if (
                g.normalizar(str(valor)) == g.normalizar(campo)
                or g.normalizar(clave) == g.normalizar(campo)
            ):
                del alias[clave]
        self.dic_seleccionado = None
        if self._guardar_diccionario():
            self._limpiar_formulario_dic()
            if self.lbl_dic_estado is not None:
                self.lbl_dic_estado.config(text="Campo eliminado.")

    def _guardar_diccionario(self):
        try:
            ruta = app_config.guardar_config(g.CONFIG)
        except Exception as e:
            messagebox.showerror(
                "No se pudo guardar el diccionario", str(e)
            )
            return False
        g.recargar_config()
        self._filtrar_diccionario()
        self._actualizar_resumen()
        self.var_estado.set(f"Diccionario guardado en {ruta.name}")
        return True

    def _filtrar_diccionario(self):
        if self.arbol_dic is None or not self.arbol_dic.winfo_exists():
            return
        consulta = g.normalizar(
            self.var_busqueda_dic.get() if self.var_busqueda_dic else ""
        )
        objetivo = self.dic_seleccionado
        for item in self.arbol_dic.get_children():
            self.arbol_dic.delete(item)
        filas = sorted(
            g.CAMPOS_CLINICOS.items(),
            key=lambda item: g.normalizar(item[1]),
        )
        mostrados = 0
        for campo, abreviatura in filas:
            if consulta and (
                consulta not in g.normalizar(campo)
                and consulta not in g.normalizar(abreviatura)
            ):
                continue
            item = self.arbol_dic.insert(
                "", "end", values=(campo, abreviatura)
            )
            if objetivo and g.normalizar(campo) == g.normalizar(objetivo):
                self.arbol_dic.selection_set(item)
                self.arbol_dic.see(item)
            mostrados += 1
        if self.lbl_dic_conteo is not None:
            self.lbl_dic_conteo.config(text=f"{mostrados} campos")

    def _recargar_diccionario(self):
        g.recargar_config()
        self.dic_seleccionado = None
        self._filtrar_diccionario()
        self._limpiar_formulario_dic()
        self._actualizar_resumen()
        self.var_estado.set("Diccionario recargado desde config.json")


    def _construir_archivos(self, padre):
        marco = self._card(
            padre,
            "Archivos de entrada",
            "Selecciona el listado, la planilla y las plantillas.",
            fila=0, columna=0, padx=(0, 7),
        )
        marco.columnconfigure(1, weight=1)

        self._fila_archivo(
            marco, 0, "Listado de alumnos",
            self.var_lista, self.var_hoja_lista,
            lambda: self._elegir_excel(
                self.var_lista, self.combo_hoja_lista, g.HOJA_MAESTRO, True
            ),
        )
        self.combo_hoja_lista = self._combo_hoja
        self._fila_archivo(
            marco, 1, "Planilla de rotaciones",
            self.var_grilla, self.var_hoja_grilla,
            lambda: self._elegir_excel(
                self.var_grilla, self.combo_hoja_grilla, None, True
            ),
        )
        self.combo_hoja_grilla = self._combo_hoja
        self.combo_hoja_grilla.bind(
            "<<ComboboxSelected>>", lambda _e: self._recargar_rotaciones()
        )

        self._fila_archivo(
            marco, 2, "Catalogo de tutores",
            self.var_catalogo, self.var_hoja_catalogo,
            lambda: self._elegir_excel(
                self.var_catalogo, self.combo_hoja_catalogo, None, False
            ),
        )
        self.combo_hoja_catalogo = self._combo_hoja

        self._fila_simple(
            marco, 3, "Plantilla de carta", self.var_plantilla,
            self._elegir_template,
        )
        self._fila_simple(
            marco, 4, "Carpeta de salida", self.var_salida,
            self._elegir_salida, "Elegir",
        )
        self._fila_simple(
            marco, 5, "Plantilla de correo",
            self.var_correo_template, self._elegir_correo_template,
        )
        self._fila_simple(
            marco, 6, "Plantilla de recordatorio",
            self.var_correo_recordatorio, self._elegir_correo_recordatorio,
        )

        ttk.Label(
            marco, text="Adjuntos comunes", style="Card.TLabel"
        ).grid(row=7, column=0, sticky="w", pady=5)
        ttk.Entry(
            marco, textvariable=self.var_comunes, state="readonly",
            width=26, style="Path.TEntry",
        ).grid(row=7, column=1, sticky="ew", padx=(0, 8), pady=5)
        acciones = tk.Frame(marco, bg=COLOR_TARJETA)
        acciones.grid(row=7, column=2, columnspan=2, sticky="w", pady=5)
        ttk.Button(
            acciones, text="Elegir archivos", style="Small.TButton",
            command=self._elegir_comunes,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            acciones, text="Quitar", style="Small.TButton",
            command=self._quitar_comunes,
        ).pack(side="left")

        self._tip(
            marco,
            "El catalogo de tutores es opcional. Los nombres cortos se "
            "configuran en config.json.",
            wraplength=500,
        ).grid(row=8, column=0, columnspan=4, sticky="ew", pady=(16, 0))

    def _fila_archivo(self, marco, fila, etiqueta, var_ruta, var_hoja, comando):
        ttk.Label(
            marco, text=etiqueta, style="Card.TLabel"
        ).grid(row=fila, column=0, sticky="w", pady=5)
        ttk.Entry(
            marco, textvariable=var_ruta, width=26, style="Path.TEntry"
        ).grid(row=fila, column=1, sticky="ew", padx=(0, 8), pady=5)
        ttk.Button(
            marco, text="Examinar", style="Small.TButton", command=comando
        ).grid(row=fila, column=2, sticky="w", pady=5)
        self._combo_hoja = ttk.Combobox(
            marco, textvariable=var_hoja, state="readonly", width=16
        )
        self._combo_hoja.grid(row=fila, column=3, padx=(8, 0), pady=5)

    def _fila_simple(
        self, marco, fila, etiqueta, var_ruta, comando, texto_boton="Examinar"
    ):
        ttk.Label(
            marco, text=etiqueta, style="Card.TLabel"
        ).grid(row=fila, column=0, sticky="w", pady=5)
        ttk.Entry(
            marco, textvariable=var_ruta, width=26, style="Path.TEntry"
        ).grid(row=fila, column=1, sticky="ew", padx=(0, 8), pady=5)
        ttk.Button(
            marco, text=texto_boton, style="Small.TButton", command=comando
        ).grid(row=fila, column=2, sticky="w", pady=5)

    def _construir_datos(self, padre):
        marco = self._card(
            padre,
            "Parametros de la carrera",
            "AREA y TIPO se leen del listado.",
            fila=0, columna=1, padx=(7, 0),
        )
        marco.columnconfigure(1, weight=1)

        ttk.Label(
            marco, text="Carrera", style="Card.TLabel"
        ).grid(row=0, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(marco, textvariable=self.var_carrera).grid(
            row=0, column=1, sticky="ew", pady=(0, 6)
        )
        ttk.Label(
            marco, text="Area", style="Card.TLabel"
        ).grid(row=1, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(marco, textvariable=self.var_area).grid(
            row=1, column=1, sticky="ew", pady=(0, 6)
        )
        ttk.Label(
            marco, text="Tipo", style="Card.TLabel"
        ).grid(row=2, column=0, sticky="w", pady=(0, 6))
        ttk.Entry(marco, textvariable=self.var_tipo).grid(
            row=2, column=1, sticky="ew", pady=(0, 6)
        )

        ttk.Checkbutton(
            marco,
            text="Generar PDF con Word",
            variable=self.var_pdf,
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(10, 0))

        self._tip(
            marco,
            "Si el listado no trae AREA o TIPO, se usan estos valores.",
        ).grid(row=4, column=0, columnspan=2, sticky="ew", pady=(16, 0))

    def _construir_rotaciones(self, padre):
        marco = self._card(
            padre,
            "Rotaciones a generar",
            "Usa Ctrl o Shift para seleccionar varias.",
            fila=0, columna=0, padx=(0, 7),
        )
        marco.columnconfigure(0, weight=1)
        marco.rowconfigure(1, weight=1)

        filtro = tk.Frame(marco, bg=COLOR_TARJETA)
        filtro.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ttk.Label(
            filtro, text="Periodo", style="Card.TLabel"
        ).pack(side="left")
        self.combo_periodo = ttk.Combobox(
            filtro, textvariable=self.var_periodo, state="disabled", width=18
        )
        self.combo_periodo.pack(side="left", padx=(8, 0))
        self.combo_periodo.bind(
            "<<ComboboxSelected>>", lambda _e: self._recargar_rotaciones()
        )

        contenedor = tk.Frame(marco, bg=COLOR_TARJETA)
        contenedor.grid(row=1, column=0, sticky="nsew")
        contenedor.columnconfigure(0, weight=1)
        contenedor.rowconfigure(0, weight=1)

        self.lista_rot = tk.Listbox(
            contenedor, selectmode=tk.EXTENDED, height=12,
            exportselection=False, bg="#F8FAFC", fg=COLOR_TEXTO,
            selectbackground=COLOR_ACENTO_CLARO,
            selectforeground="#1E3A8A",
            relief="flat", borderwidth=0, highlightthickness=1,
            highlightbackground=COLOR_BORDE, highlightcolor=COLOR_ACENTO,
            font=(FUENTE, 10), activestyle="none",
        )
        self.lista_rot.grid(row=0, column=0, sticky="nsew")
        barra = ttk.Scrollbar(
            contenedor, orient="vertical", command=self.lista_rot.yview,
            style="Vertical.TScrollbar",
        )
        barra.grid(row=0, column=1, sticky="ns")
        self.lista_rot.configure(yscrollcommand=barra.set)
        self.lista_rot.bind(
            "<<ListboxSelect>>", lambda _e: self._actualizar_conteo()
        )

        botones = tk.Frame(contenedor, bg=COLOR_TARJETA)
        botones.grid(row=0, column=2, sticky="ns", padx=(12, 0))
        ttk.Button(
            botones, text="Todas", style="Small.TButton", width=10,
            command=self._seleccionar_todas,
        ).grid(row=0, column=0, pady=(0, 6))
        ttk.Button(
            botones, text="Ninguna", style="Small.TButton", width=10,
            command=self._seleccionar_ninguna,
        ).grid(row=1, column=0)

        pie = tk.Frame(marco, bg=COLOR_TARJETA)
        pie.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        self.lbl_conteo = ttk.Label(
            pie, text="0 rotaciones seleccionadas", style="Count.TLabel"
        )
        self.lbl_conteo.pack(side="left")

    def _construir_opciones_outlook(self, padre):
        marco = self._card(
            padre,
            "Opciones de envio",
            "Alumnos en Para, tutor en CC. Sin envio automatico.",
            fila=0, columna=1, padx=(7, 0),
        )
        ttk.Label(
            marco, text="Modo de borrador", style="Card.TLabel"
        ).pack(anchor="w")
        self.combo_modo = ttk.Combobox(
            marco, textvariable=self.var_modo_borrador, state="readonly",
            values=[
                "Por grupo: presentacion + recordatorio",
                "Por grupo: solo presentacion",
                "Por grupo: solo recordatorio",
                "Por alumno: solo presentacion",
            ],
        )
        self.combo_modo.pack(fill="x", pady=(3, 8))
        ttk.Checkbutton(
            marco, text="Agregar al tutor en CC",
            variable=self.var_cc_tutor,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            marco, text="Ocultar alumnos usando CCO",
            variable=self.var_cco,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            marco, text="Mostrar el primer borrador al terminar",
            variable=self.var_mostrar,
        ).pack(anchor="w", pady=2)

        hora = tk.Frame(marco, bg=COLOR_TARJETA)
        hora.pack(fill="x", pady=(8, 4))
        ttk.Label(
            hora, text="Hora de ingreso", style="Card.TLabel"
        ).pack(side="left")
        ttk.Entry(
            hora, textvariable=self.var_hora_ingreso, width=8,
        ).pack(side="left", padx=(8, 0))

        ttk.Button(
            marco, text="Revisar grupos y tutores", style="Small.TButton",
            command=self._revisar_grupos,
        ).pack(anchor="w", pady=(10, 0))
        ttk.Label(
            marco,
            text="El correo del tutor se edita en el tercer Excel.",
            style="CardMuted.TLabel", wraplength=300, justify="left",
        ).pack(fill="x", pady=(8, 0))

    def _construir_progreso(self, padre):
        marco = self._card(
            padre,
            "Progreso y registro",
            "Sigue el avance y revisa el detalle.",
            fila=0, columna=0,
        )
        marco.columnconfigure(0, weight=1)
        marco.rowconfigure(2, weight=1)

        self.barra = ttk.Progressbar(
            marco, mode="determinate", maximum=1, value=0,
            style="Horizontal.TProgressbar",
        )
        self.barra.grid(row=0, column=0, sticky="ew")

        ttk.Label(
            marco, textvariable=self.var_estado, style="Card.TLabel"
        ).grid(row=1, column=0, sticky="w", pady=(10, 10))

        log_marco = tk.Frame(
            marco, bg="#0F172A", highlightbackground="#1E293B",
            highlightthickness=1,
        )
        log_marco.grid(row=2, column=0, sticky="nsew")
        log_marco.columnconfigure(0, weight=1)
        log_marco.rowconfigure(0, weight=1)

        self.registro = tk.Text(
            log_marco, height=14, state="disabled", wrap="word",
            bg="#0F172A", fg="#E2E8F0", insertbackground="#FFFFFF",
            relief="flat", borderwidth=0, highlightthickness=0,
            font=("Consolas", 9), padx=12, pady=10,
        )
        self.registro.grid(row=0, column=0, sticky="nsew")
        barra = ttk.Scrollbar(
            log_marco, orient="vertical", command=self.registro.yview,
            style="Log.Vertical.TScrollbar",
        )
        barra.grid(row=0, column=1, sticky="ns")
        self.registro.configure(yscrollcommand=barra.set)

    def _construir_botones(self, padre):
        pie = tk.Frame(padre, bg=COLOR_FONDO)
        pie.grid(row=3, column=0, sticky="ew", padx=28, pady=(14, 18))
        pie.columnconfigure(0, weight=1)

        tk.Label(
            pie,
            text="Borradores sin envio automatico.",
            bg=COLOR_FONDO, fg=COLOR_TEXTO_SUAVE, font=(FUENTE, 9),
        ).grid(row=0, column=0, sticky="w")

        acciones = tk.Frame(pie, bg=COLOR_FONDO)
        acciones.grid(row=0, column=1, sticky="e")
        ttk.Button(
            acciones, text="Salir", style="Ghost.TButton",
            command=self._cerrar,
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            acciones, text="Abrir carpeta", style="Ghost.TButton",
            command=self._abrir_carpeta,
        ).pack(side="left", padx=(0, 10))
        self.btn_outlook = ttk.Button(
            acciones, text="Borradores en Outlook",
            style="Secondary.TButton", command=self._crear_borradores,
        )
        self.btn_outlook.pack(side="left", padx=(0, 8))
        self.btn_planilla = ttk.Button(
            acciones, text="Planilla de correos",
            style="Secondary.TButton", command=self._generar_planilla,
        )
        self.btn_planilla.pack(side="left", padx=(0, 8))
        self.btn_generar = ttk.Button(
            acciones, text="Generar cartas", style="Accent.TButton",
            command=self._generar,
        )
        self.btn_generar.pack(side="left")

    # ------------------------------------------------------------------
    # SELECCION DE ARCHIVOS
    # ------------------------------------------------------------------
    def _elegir_excel(self, var_ruta, combo, preferencia, recargar):
        ruta = filedialog.askopenfilename(
            title="Seleccionar archivo Excel",
            filetypes=[("Archivos Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")],
        )
        if not ruta:
            return
        var_ruta.set(ruta)
        try:
            hojas = g.listar_hojas(Path(ruta))
        except Exception as e:
            messagebox.showerror("No se pudo abrir el archivo", str(e))
            return

        combo["values"] = hojas
        elegida = hojas[0] if hojas else ""
        if preferencia:
            for hoja in hojas:
                if g.normalizar(preferencia) in g.normalizar(hoja):
                    elegida = hoja
                    break
        combo.set(elegida)

        if recargar:
            self._recargar_rotaciones()

    def _elegir_template(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar template de carta",
            filetypes=[("Documentos Word", "*.docx *.doc"), ("Todos", "*.*")],
        )
        if ruta:
            self.var_plantilla.set(ruta)

    def _elegir_salida(self):
        ruta = filedialog.askdirectory(title="Seleccionar carpeta de salida")
        if ruta:
            self.var_salida.set(ruta)

    def _elegir_correo_template(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar plantilla de correo",
            filetypes=[("Documentos Word", "*.docx *.doc"), ("Todos", "*.*")],
        )
        if ruta:
            self.var_correo_template.set(ruta)

    def _elegir_correo_recordatorio(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar plantilla de recordatorio",
            filetypes=[("Documentos Word", "*.docx *.doc"), ("Todos", "*.*")],
        )
        if ruta:
            self.var_correo_recordatorio.set(ruta)

    def _elegir_comunes(self):
        rutas = filedialog.askopenfilenames(
            title="Seleccionar archivos comunes para adjuntar"
        )
        if not rutas:
            return
        for ruta in rutas:
            if ruta not in self.rutas_comunes:
                self.rutas_comunes.append(ruta)
        self.var_comunes.set("; ".join(Path(r).name for r in self.rutas_comunes))

    def _quitar_comunes(self):
        self.rutas_comunes = []
        self.var_comunes.set("")

    def _revisar_grupos(self):
        rotaciones = self._seleccionadas()
        if not rotaciones:
            messagebox.showwarning(
                "Sin rotaciones", "Selecciona al menos una rotacion."
            )
            return
        try:
            maestro = self._cargar_maestro_actual()
            self._asegurar_grilla_actual()
            catalogo = self._cargar_catalogo_actual()
        except Exception as e:
            messagebox.showerror("No se pudo preparar la revision", str(e))
            return
        salida = self.var_salida.get().strip()
        if salida:
            base_salida = Path(salida)
        elif self._usar_bd():
            base_salida = g.BASE_DIR
        else:
            base_salida = Path(self.var_lista.get().strip()).parent
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        try:
            _, grupos, _, _, _ = pc.construir_datos(
                self.grilla,
                maestro,
                rotaciones,
                base_salida,
                self.var_carrera.get().strip() or g.CARRERA,
                self.rutas_comunes,
                self.ultimos_generados,
                catalogo=catalogo,
                tipo=self.var_tipo.get().strip() or g.TIPO,
                area=self.var_area.get().strip() or g.AREA,
                hora_ingreso=self.var_hora_ingreso.get().strip() or "09:00",
            )
        except Exception as e:
            messagebox.showerror("No se pudieron revisar los grupos", str(e))
            return
        finally:
            self.root.config(cursor="")

        ventana = tk.Toplevel(self.root)
        ventana.title("Revision de grupos y tutores")
        ventana.geometry("1180x520")
        ventana.minsize(900, 360)
        ventana.configure(bg=COLOR_FONDO)

        con_correo = sum(1 for grupo in grupos if grupo.get("Correo_Tutor"))
        aviso = (
            "Alumnos en Para y tutor en CC. Corrige el correo del tutor "
            "en el tercer Excel y vuelve a revisar."
        )
        if catalogo:
            aviso += (
                f" Catalogo: {len(catalogo)} tutores. Correo cargado en "
                f"{con_correo} de {len(grupos)} grupos."
            )
            if con_correo < len(grupos):
                aviso += (
                    " Los grupos sin coincidencia muestran "
                    "Origen = Sin coincidencia."
                )
        else:
            aviso += (
                " No hay catalogo de tutores seleccionado: los correos de "
                "tutor no se pueden cargar."
            )
        ttk.Label(
            ventana, text=aviso, style="Card.TLabel",
            wraplength=1000, justify="left",
        ).pack(anchor="w", padx=16, pady=(14, 8))

        marco = tk.Frame(ventana, bg=COLOR_FONDO)
        marco.pack(fill="both", expand=True, padx=16, pady=(0, 12))
        marco.columnconfigure(0, weight=1)
        marco.rowconfigure(0, weight=1)

        columnas = (
            "Rotacion", "Campo", "Alumnos", "Tutor", "Correo_Tutor",
            "Origen", "Cartas", "Revisar",
        )
        arbol = ttk.Treeview(
            marco, columns=columnas, show="headings", selectmode="browse"
        )
        anchos = {
            "Rotacion": 65, "Campo": 150, "Alumnos": 190, "Tutor": 150,
            "Correo_Tutor": 330, "Origen": 130, "Cartas": 55,
            "Revisar": 65,
        }
        for columna in columnas:
            arbol.heading(columna, text=columna)
            arbol.column(columna, width=anchos[columna], anchor="w")
        arbol.grid(row=0, column=0, sticky="nsew")
        barra = ttk.Scrollbar(
            marco, orient="vertical", command=arbol.yview
        )
        barra.grid(row=0, column=1, sticky="ns")
        barra_h = ttk.Scrollbar(
            marco, orient="horizontal", command=arbol.xview
        )
        barra_h.grid(row=1, column=0, sticky="ew")
        arbol.configure(yscrollcommand=barra.set, xscrollcommand=barra_h.set)

        etiquetas_origen = {
            "columna": "Correo_Tutor",
            "tutor": "Tutor",
            "contacto": "Contacto",
            "tutor+contacto": "Tutor + Contacto",
        }
        arbol.tag_configure("sin_correo", foreground="#B91C1C")
        for grupo in grupos:
            origen = grupo.get("Correo_Tutor_Origen", "")
            etiqueta_origen = etiquetas_origen.get(origen) or "Sin coincidencia"
            etiquetas = () if grupo.get("Correo_Tutor") else ("sin_correo",)
            arbol.insert("", "end", tags=etiquetas, values=(
                grupo.get("Rotacion", ""),
                grupo.get("Campo_clinico", ""),
                grupo.get("Alumnos", ""),
                grupo.get("Tutor", ""),
                grupo.get("Correo_Tutor", ""),
                etiqueta_origen,
                "SI" if grupo.get("Adjuntos_Cartas") else "NO",
                "SI" if grupo.get("Revisar_Tutor") else "NO",
            ))

        ttk.Button(
            ventana, text="Cerrar", style="Ghost.TButton",
            command=ventana.destroy,
        ).pack(anchor="e", padx=16, pady=(0, 14))

    def _cargar_hojas_iniciales(self):
        for var_ruta, combo, preferencia in (
            (self.var_lista, self.combo_hoja_lista, g.HOJA_MAESTRO),
            (self.var_grilla, self.combo_hoja_grilla, None),
            (self.var_catalogo, self.combo_hoja_catalogo, None),
        ):
            ruta = var_ruta.get().strip()
            if not ruta or not Path(ruta).exists():
                continue
            try:
                hojas = g.listar_hojas(Path(ruta))
            except Exception:
                continue
            combo["values"] = hojas
            elegida = hojas[0] if hojas else ""
            if preferencia:
                for hoja in hojas:
                    if g.normalizar(preferencia) in g.normalizar(hoja):
                        elegida = hoja
                        break
            combo.set(elegida)
        self._recargar_rotaciones()

    # ------------------------------------------------------------------
    # ROTACIONES
    # ------------------------------------------------------------------
    def _actualizar_periodos(self):
        if not hasattr(self, "combo_periodo"):
            return
        if self._usar_bd():
            carrera = self.var_carrera.get().strip() or g.CARRERA
            try:
                periodos = [p["nombre"] for p in self.repo.listar_periodos(carrera)]
            except Exception as e:
                self._agregar_log(f"No se pudieron leer los periodos: {e}")
                periodos = []
            self.combo_periodo.config(state="readonly")
            self.combo_periodo["values"] = periodos
            if self.var_periodo.get().strip() not in periodos:
                self.var_periodo.set(periodos[0] if periodos else "")
        else:
            self.combo_periodo.config(state="disabled")
            self.combo_periodo["values"] = []
            self.var_periodo.set("")

    def _recargar_rotaciones(self):
        self.lista_rot.delete(0, tk.END)
        self.codigos_rot = []
        self.grilla = {}

        if self._usar_bd():
            self._actualizar_periodos()
            carrera = self.var_carrera.get().strip() or g.CARRERA
            periodo = self.var_periodo.get().strip()
            if not periodo:
                self.grilla_fuente = None
                self._actualizar_conteo()
                self._agregar_log(
                    "La base de datos no tiene rotaciones para la carrera seleccionada."
                )
                return
            try:
                self.grilla = self.repo.obtener_grilla(carrera, periodo)
                self.grilla_fuente = ("db", carrera, periodo)
            except Exception as e:
                self._agregar_log(f"No se pudo leer la base de datos: {e}")
                self.grilla_fuente = None
                self._actualizar_conteo()
                return
        else:
            self._actualizar_periodos()
            ruta = self.var_grilla.get().strip()
            if not ruta or not Path(ruta).exists():
                self.grilla_fuente = None
                self._actualizar_conteo()
                return

            hoja = self.var_hoja_grilla.get() or None
            try:
                self.grilla = g.parsear_grilla(Path(ruta), hoja)
                self.grilla_fuente = (ruta, hoja)
            except Exception as e:
                self._agregar_log(f"No se pudo leer la planilla de rotaciones: {e}")
                self.grilla_fuente = None
                self._actualizar_conteo()
                return

        for rot in g.ordenar_rotaciones(self.grilla):
            info = self.grilla[rot]
            total_alumnos = sum(len(v) for v in info["campos"].values())
            texto = f"{rot}    {info['fecha_str'] or 'sin fecha'}    ({total_alumnos} alumnos)"
            self.lista_rot.insert(tk.END, texto)
            self.codigos_rot.append(rot)

        self._seleccionar_todas()
        fuente = "base de datos" if self._usar_bd() else "planilla de rotaciones"
        self._agregar_log(
            f"{fuente.capitalize()} cargada: {len(self.codigos_rot)} rotaciones disponibles."
        )
        self._actualizar_resumen()

    def _seleccionadas(self):
        return [self.codigos_rot[i] for i in self.lista_rot.curselection()]

    def _seleccionar_todas(self):
        if self.codigos_rot:
            self.lista_rot.selection_set(0, tk.END)
        self._actualizar_conteo()

    def _seleccionar_ninguna(self):
        self.lista_rot.selection_clear(0, tk.END)
        self._actualizar_conteo()

    def _actualizar_conteo(self):
        n = len(self._seleccionadas())
        self.lbl_conteo.config(text=f"{n} rotaciones seleccionadas")

    # ------------------------------------------------------------------
    # GENERACION
    # ------------------------------------------------------------------
    def _generar(self):
        if self.ejecutando:
            return

        template = self.var_plantilla.get().strip()
        salida = self.var_salida.get().strip()

        if not template or not Path(template).exists():
            messagebox.showwarning(
                "Falta un archivo",
                "Selecciona el template de carta antes de continuar.",
            )
            return

        if not salida:
            messagebox.showwarning("Falta la salida", "Selecciona una carpeta de salida.")
            return

        rotaciones = self._seleccionadas()
        if not rotaciones:
            messagebox.showwarning(
                "Sin rotaciones", "Selecciona al menos una rotacion."
            )
            return

        try:
            maestro = self._cargar_maestro_actual()
            self._asegurar_grilla_actual()
        except Exception as e:
            messagebox.showerror("No se pudo preparar la generacion", str(e))
            return

        total, _ = g.planificar(self.grilla, maestro, rotaciones)
        if total == 0:
            messagebox.showwarning(
                "Sin cartas por generar",
                "No se encontraron alumnos del listado en las rotaciones seleccionadas.",
            )
            return

        if not messagebox.askyesno(
            "Confirmar generacion",
            f"Se generaran {total} cartas en:\n{salida}\n\nDeseas continuar?",
        ):
            return

        self._preparar_ejecucion(total)

        parametros = {
            "lista": self.var_lista.get().strip(),
            "hoja_lista": self.var_hoja_lista.get() or None,
            "maestro": maestro,
            "usar_bd": self._usar_bd(),
            "grilla": self.grilla,
            "rotaciones": list(rotaciones),
            "template": template,
            "salida": salida,
            "carrera": self.var_carrera.get().strip() or g.CARRERA,
            "tipo": self.var_tipo.get().strip() or g.TIPO,
            "area": self.var_area.get().strip() or g.AREA,
            "pdf": self.var_pdf.get(),
        }

        hilo = threading.Thread(target=self._trabajar, args=(parametros,), daemon=True)
        hilo.start()

    def _generar_planilla(self):
        lista = self.var_lista.get().strip()
        salida = self.var_salida.get().strip()

        rotaciones = self._seleccionadas()
        if not rotaciones:
            messagebox.showwarning(
                "Sin rotaciones", "Selecciona al menos una rotacion."
            )
            return

        try:
            maestro = self._cargar_maestro_actual()
            self._asegurar_grilla_actual()
        except Exception as e:
            messagebox.showerror("No se pudo preparar la planilla", str(e))
            return

        if salida:
            base_salida = Path(salida)
        elif self._usar_bd():
            base_salida = g.BASE_DIR
        else:
            base_salida = Path(lista).parent
        inicial = base_salida if base_salida.exists() else g.BASE_DIR
        destino = filedialog.asksaveasfilename(
            title="Guardar planilla de correos",
            initialdir=str(inicial),
            initialfile="Planilla_Correos.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Archivo Excel", "*.xlsx")],
        )
        if not destino:
            return

        correo_template = self.var_correo_template.get().strip()
        if correo_template and not Path(correo_template).exists():
            messagebox.showwarning(
                "Plantilla no encontrada",
                "La plantilla de correo no existe. Se generara la planilla sin validarla.",
            )
            correo_template = ""
        correo_recordatorio = self.var_correo_recordatorio.get().strip()
        if correo_recordatorio and not Path(correo_recordatorio).exists():
            messagebox.showwarning(
                "Recordatorio no encontrado",
                "La plantilla de recordatorio no existe. Se usara una plantilla simple.",
            )
            correo_recordatorio = ""
        try:
            catalogo = self._cargar_catalogo_actual()
        except Exception as e:
            messagebox.showerror("No se pudo leer el catalogo de tutores", str(e))
            return

        self.root.config(cursor="watch")
        self.root.update_idletasks()
        self._agregar_log("")
        self._agregar_log("Generando planilla de correos...")

        try:
            resultado = pc.exportar_planilla(
                self.grilla,
                maestro,
                rotaciones,
                base_salida,
                Path(destino),
                self.var_carrera.get().strip() or g.CARRERA,
                self.rutas_comunes,
                self.ultimos_generados,
                Path(correo_template) if correo_template else None,
                Path(correo_recordatorio) if correo_recordatorio else None,
                catalogo=catalogo,
                tipo=self.var_tipo.get().strip() or g.TIPO,
                area=self.var_area.get().strip() or g.AREA,
                hora_ingreso=self.var_hora_ingreso.get().strip() or "09:00",
            )
        except Exception as e:
            messagebox.showerror("No se pudo generar la planilla", str(e))
            self._agregar_log(f"ERROR: {e}")
            return
        finally:
            self.root.config(cursor="")

        self._agregar_log(f"Planilla generada: {resultado['archivo']}")
        self._agregar_log(
            f"Rotaciones: {resultado['rotaciones']} | "
            f"Grupos: {resultado['grupos']} | "
            f"Registros de alumnos: {resultado['alumnos']}"
        )
        if resultado["rotaciones_sin_adjuntos"]:
            self._agregar_log(
                f"Rotaciones sin cartas detectadas: "
                f"{resultado['rotaciones_sin_adjuntos']}"
            )
        if resultado["grupos_sin_tutor"]:
            self._agregar_log(
                f"Grupos con tutor por revisar: {resultado['grupos_sin_tutor']}"
            )
        if resultado["campos_faltantes_template"]:
            self._agregar_log(
                "Campos del template sin columna (revise los alias): "
                + ", ".join(resultado["campos_faltantes_template"])
            )

        mensaje = (
            f"Planilla generada con {resultado['rotaciones']} rotaciones, "
            f"{resultado['grupos']} grupos y "
            f"{resultado['alumnos']} registros de alumnos.\n\n"
            f"Archivo:\n{resultado['archivo']}"
        )
        if resultado["rotaciones_sin_adjuntos"]:
            mensaje += (
                f"\n\nAviso: {resultado['rotaciones_sin_adjuntos']} rotaciones "
                "no tienen cartas detectadas en la carpeta de salida."
            )
        if resultado["grupos_sin_tutor"]:
            mensaje += (
                f"\n\nAviso: {resultado['grupos_sin_tutor']} grupos no tienen "
                "correo de tutor confirmado. Revise la hoja "
                "Correspondencia_Grupos."
            )
        if resultado["campos_faltantes_template"]:
            mensaje += (
                "\n\nCampos del template sin columna: "
                + ", ".join(resultado["campos_faltantes_template"])
            )

        if messagebox.askyesno(
            "Planilla generada", mensaje + "\n\nDeseas abrir la planilla?"
        ):
            try:
                os.startfile(str(resultado["archivo"]))
            except Exception as e:
                messagebox.showinfo("No se pudo abrir", str(e))

    def _catalogo_seleccionado(self):
        ruta = self.var_catalogo.get().strip()
        if not ruta:
            return []
        if not Path(ruta).exists():
            raise FileNotFoundError(
                "El catalogo de tutores seleccionado no existe."
            )
        registros = ct.leer_catalogo(
            Path(ruta), self.var_hoja_catalogo.get() or None
        )
        if not registros:
            raise ValueError(
                "No se encontraron tutores en la hoja del catalogo."
            )
        return registros

    def _cargar_maestro_actual(self):
        if self._usar_bd():
            carrera = self.var_carrera.get().strip() or g.CARRERA
            maestro = self.repo.obtener_maestro(carrera)
            if not maestro:
                raise ValueError(
                    "La base de datos no tiene alumnos importados para la carrera "
                    f"{carrera}."
                )
            return maestro
        lista = self.var_lista.get().strip()
        if not lista or not Path(lista).exists():
            raise ValueError("Selecciona el listado de alumnos.")
        maestro = g.cargar_maestro(Path(lista), self.var_hoja_lista.get() or None)
        if not maestro:
            raise ValueError("No se encontraron alumnos en la hoja seleccionada.")
        return maestro

    def _cargar_catalogo_actual(self):
        if self._usar_bd():
            carrera = self.var_carrera.get().strip() or g.CARRERA
            return self.repo.obtener_catalogo(carrera)
        return self._catalogo_seleccionado()

    def _asegurar_grilla_actual(self):
        if self._usar_bd():
            carrera = self.var_carrera.get().strip() or g.CARRERA
            periodo = self.var_periodo.get().strip()
            fuente_actual = ("db", carrera, periodo)
            if self.grilla_fuente != fuente_actual or not self.grilla:
                self._recargar_rotaciones()
        else:
            grilla = self.var_grilla.get().strip()
            fuente_actual = (grilla, self.var_hoja_grilla.get() or None)
            if self.grilla_fuente != fuente_actual or not self.grilla:
                self._recargar_rotaciones()
        if not self.grilla:
            raise ValueError(
                "No hay rotaciones cargadas para la carrera y periodo seleccionados."
            )
        return self.grilla

    def _crear_borradores(self):
        if self.ejecutando:
            return

        lista = self.var_lista.get().strip()

        rotaciones = self._seleccionadas()
        if not rotaciones:
            messagebox.showwarning(
                "Sin rotaciones", "Selecciona al menos una rotacion."
            )
            return

        try:
            maestro = self._cargar_maestro_actual()
            self._asegurar_grilla_actual()
        except Exception as e:
            messagebox.showerror("No se pudo preparar el envio", str(e))
            return

        correo_template = self.var_correo_template.get().strip()
        if correo_template and not Path(correo_template).exists():
            messagebox.showwarning(
                "Plantilla no encontrada",
                "La plantilla de correo no existe. Se usara un cuerpo simple.",
            )
            correo_template = ""
        correo_recordatorio = self.var_correo_recordatorio.get().strip()
        if correo_recordatorio and not Path(correo_recordatorio).exists():
            messagebox.showwarning(
                "Recordatorio no encontrado",
                "La plantilla de recordatorio no existe. Se usara un cuerpo simple.",
            )
            correo_recordatorio = ""
        try:
            catalogo = self._cargar_catalogo_actual()
        except Exception as e:
            messagebox.showerror("No se pudo leer el catalogo de tutores", str(e))
            return

        salida = self.var_salida.get().strip()
        if salida:
            base_salida = Path(salida)
        elif self._usar_bd():
            base_salida = g.BASE_DIR
        else:
            base_salida = Path(lista).parent
        modos = {
            "Por grupo: presentacion + recordatorio":
                "grupo_presentacion_recordatorio",
            "Por grupo: solo presentacion": "grupo_presentacion",
            "Por grupo: solo recordatorio": "grupo_recordatorio",
            "Por alumno: solo presentacion": "alumno_presentacion",
        }
        modo = modos.get(
            self.var_modo_borrador.get(),
            "grupo_presentacion_recordatorio",
        )

        total_grupos, _ = g.planificar(self.grilla, maestro, rotaciones)
        if modo == "grupo_presentacion_recordatorio":
            detalle = (
                f"{total_grupos} grupos y {total_grupos * 2} borradores "
                "(presentacion + recordatorio)"
            )
        elif modo.startswith("grupo"):
            detalle = f"{total_grupos} grupos y {total_grupos} borradores"
        else:
            detalle = "un borrador por alumno"

        if not messagebox.askyesno(
            "Crear borradores en Outlook",
            f"Se crearan {detalle} para {len(rotaciones)} rotaciones.\n"
            "Los correos quedaran en Borradores y NO se enviaran.\n\n"
            "Deseas continuar?",
        ):
            return

        self.notebook.select(self.tab_proceso)
        self.root.config(cursor="watch")
        self.root.update_idletasks()
        self._agregar_log("")
        self._agregar_log("Creando borradores en Outlook...")

        try:
            resultado = pc.crear_borradores_outlook(
                self.grilla,
                maestro,
                rotaciones,
                base_salida,
                self.var_carrera.get().strip() or g.CARRERA,
                self.rutas_comunes,
                self.ultimos_generados,
                Path(correo_template) if correo_template else None,
                Path(correo_recordatorio) if correo_recordatorio else None,
                catalogo=catalogo,
                modo=modo,
                usar_cco=self.var_cco.get(),
                cc_tutor=self.var_cc_tutor.get(),
                mostrar=self.var_mostrar.get(),
                tipo=self.var_tipo.get().strip() or g.TIPO,
                area=self.var_area.get().strip() or g.AREA,
                hora_ingreso=self.var_hora_ingreso.get().strip() or "09:00",
                log=self._agregar_log,
            )
        except Exception as e:
            messagebox.showerror(
                "No se pudieron crear los borradores", str(e)
            )
            self._agregar_log(f"ERROR: {e}")
            return
        finally:
            self.root.config(cursor="")

        self._agregar_log(
            f"Borradores creados: {resultado['creados']} "
            f"para {resultado['grupos']} grupos"
        )
        if resultado["sin_correo"]:
            self._agregar_log(
                "Sin correo: " + ", ".join(resultado["sin_correo"])
            )
        if resultado["sin_adjuntos"]:
            self._agregar_log(
                "Sin adjuntos: " + ", ".join(resultado["sin_adjuntos"])
            )
        if resultado["sin_tutor"]:
            self._agregar_log(
                "Grupos sin correo de tutor: "
                + ", ".join(resultado["sin_tutor"])
            )
        for etiqueta, error in resultado["errores"]:
            self._agregar_log(f"ERROR {etiqueta}: {error}")

        mensaje = (
            f"Se crearon {resultado['creados']} borradores en Outlook "
            f"para {resultado['grupos']} grupos.\n"
            "No se envio ningun correo."
        )
        if resultado["sin_correo"]:
            mensaje += "\n\nSin correo: " + ", ".join(resultado["sin_correo"])
        if resultado["sin_adjuntos"]:
            mensaje += (
                "\n\nSin adjuntos: " + ", ".join(resultado["sin_adjuntos"])
            )
        if resultado["sin_tutor"]:
            mensaje += (
                "\n\nSin correo de tutor: "
                + ", ".join(resultado["sin_tutor"])
            )
        if resultado["errores"]:
            mensaje += (
                "\n\nErrores: "
                + ", ".join(etiqueta for etiqueta, _ in resultado["errores"])
            )
        messagebox.showinfo("Borradores creados", mensaje)

    def _preparar_ejecucion(self, total):
        self.ejecutando = True
        self.notebook.select(self.tab_proceso)
        self.btn_generar.config(state="disabled")
        self.registro.config(state="normal")
        self.registro.delete("1.0", tk.END)
        self.registro.config(state="disabled")
        self.barra["maximum"] = max(total, 1)
        self.barra["value"] = 0
        self.var_estado.set(f"Generando 0 de {total} cartas...")
        self._agregar_log(f"Iniciando generacion de {total} cartas.")

    def _trabajar(self, parametros):
        try:
            import pythoncom
        except ImportError:
            pythoncom = None
        if pythoncom:
            try:
                pythoncom.CoInitialize()
            except Exception:
                pythoncom = None

        try:
            self._log("Preparando template...")
            template_path = g.asegurar_template_docx(
                Path(parametros["template"]), log=self._log
            )

            maestro = parametros.get("maestro")
            if maestro is None:
                self._log("Cargando listado de alumnos...")
                maestro = g.cargar_maestro(
                    Path(parametros["lista"]), parametros["hoja_lista"]
                )
            self._log(f"{len(maestro)} alumnos cargados.")

            Path(parametros["salida"]).mkdir(parents=True, exist_ok=True)

            total_generadas = 0
            faltantes = []
            todas_generadas = []
            for rotacion in parametros["rotaciones"]:
                generadas, no_encontradas = g.procesar_rotacion(
                    rotacion,
                    parametros["grilla"],
                    maestro,
                    Path(parametros["salida"]),
                    not parametros["pdf"],
                    template_path,
                    parametros["carrera"],
                    parametros["tipo"],
                    parametros["area"],
                    log=self._log,
                    on_carta=self._una_carta,
                    silenciar_pdf=True,
                )
                total_generadas += len(generadas)
                faltantes.extend(no_encontradas)
                todas_generadas.extend(generadas)

            self.cola.put((
                "fin",
                {
                    "generadas": total_generadas,
                    "faltantes": faltantes,
                    "salida": parametros["salida"],
                    "generados": todas_generadas,
                },
            ))
        except Exception as e:
            self.cola.put(("error", str(e)))
        finally:
            if pythoncom:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    # ------------------------------------------------------------------
    # COLA DE MENSAJES Y REGISTRO
    # ------------------------------------------------------------------
    def _log(self, mensaje):
        self.cola.put(("log", mensaje))

    def _una_carta(self):
        self.cola.put(("progreso", 1))

    def _procesar_cola(self):
        try:
            while True:
                tipo, dato = self.cola.get_nowait()
                if tipo == "log":
                    self._agregar_log(dato)
                elif tipo == "progreso":
                    self.barra["value"] = self.barra["value"] + dato
                    self.var_estado.set(
                        f"Generando {int(self.barra['value'])} de "
                        f"{int(self.barra['maximum'])} cartas..."
                    )
                elif tipo == "fin":
                    self._terminar(dato)
                elif tipo == "error":
                    self._fallar(dato)
        except queue.Empty:
            pass
        self.root.after(100, self._procesar_cola)

    def _agregar_log(self, mensaje):
        self.registro.config(state="normal")
        self.registro.insert(tk.END, str(mensaje) + "\n")
        self.registro.see(tk.END)
        self.registro.config(state="disabled")

    def _terminar(self, resultado):
        self.ejecutando = False
        self.btn_generar.config(state="normal")
        self.barra["value"] = self.barra["maximum"]
        self.ultimos_generados = resultado.get("generados", [])

        generadas = resultado["generadas"]
        faltantes = resultado["faltantes"]
        self.var_estado.set(f"Proceso terminado. Cartas generadas: {generadas}")

        self._agregar_log("")
        self._agregar_log("=" * 50)
        self._agregar_log(f"Proceso terminado. Cartas generadas: {generadas}")
        self._agregar_log(
            "Puedes generar la planilla de correos con el boton "
            "'Generar planilla de correos'."
        )
        if faltantes:
            self._agregar_log(f"Alumnos no encontrados: {len(faltantes)}")
            for rot, campo, nombre in faltantes:
                self._agregar_log(f"  [{rot}] {campo}: {nombre}")

        mensaje = (
            f"Se generaron {generadas} cartas.\n\n"
            f"Carpeta de salida:\n{resultado['salida']}"
        )
        if faltantes:
            mensaje += f"\n\nAlumnos no encontrados: {len(faltantes)} (ver registro)."

        if messagebox.askyesno(
            "Proceso terminado", mensaje + "\n\nDeseas abrir la carpeta de salida?"
        ):
            self._abrir_carpeta()

    def _fallar(self, mensaje):
        self.ejecutando = False
        self.btn_generar.config(state="normal")
        self.var_estado.set("Ocurrio un error. Revisa el registro.")
        self._agregar_log("")
        self._agregar_log(f"ERROR: {mensaje}")
        messagebox.showerror("No se pudieron generar las cartas", mensaje)

    # ------------------------------------------------------------------
    # ACCIONES FINALES
    # ------------------------------------------------------------------
    def _abrir_carpeta(self):
        ruta = self.var_salida.get().strip()
        if ruta and Path(ruta).exists():
            os.startfile(ruta)
        else:
            messagebox.showinfo("Carpeta no disponible", "La carpeta de salida aun no existe.")

    def _cerrar(self):
        if self.ejecutando:
            if not messagebox.askyesno(
                "Proceso en curso",
                "Todavia se estan generando cartas. Deseas salir de todas formas?",
            ):
                return
        if self.repo is not None:
            self.repo.cerrar()
        self.root.destroy()


def _activar_dpi():
    try:
        from ctypes import windll

        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


def main():
    _activar_dpi()
    root = tk.Tk()
    Aplicacion(root)
    root.mainloop()


if __name__ == "__main__":
    main()
