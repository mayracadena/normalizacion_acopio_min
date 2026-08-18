# -*- coding: utf-8 -*-
"""
===============================================================================
MONITOREO DE INCENDIOS Y AFECTACION A LA CADENA LACTEA
Descarga de puntos de calor NASA FIRMS y cruce con censo bovino y catastro
===============================================================================

Unidad de Seguimiento de Precios de la Leche (USPL)
Direccion de Cadenas Pecuarias, Pesqueras y Acuicolas
Ministerio de Agricultura y Desarrollo Rural

Flujo:
    1. Descarga los puntos de calor de Colombia desde la API de NASA FIRMS.
    2. Construye poligonos de "area incendiada" por uno de tres metodos.
    3. Cruza contra los puntos del censo bovino y los terrenos catastrales.
    4. Exporta shapefiles, un libro de Excel y un archivo de metadatos.

Ejecucion:  python deteccion_incendios.py
"""

import os
import sys
import json
import queue
import threading
import traceback
import webbrowser
from datetime import date, timedelta

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# Asegurar que los modulos se encuentren aunque se ejecute desde otra carpeta
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from modulos.utils import crear_logger, LoggerGUI, CRS_GEO, CRS_METRICO, timestamp
from modulos.descarga_firms import DescargadorFIRMS, SENSORES
from modulos import construccion_areas as ca
from modulos import analisis_espacial as ae
from modulos.exportacion import Exportador, construir_resumen


RUTA_BASE = os.path.dirname(os.path.abspath(__file__))
RUTA_CONFIG = os.path.join(RUTA_BASE, "config", "parametros.json")
URL_MAPKEY = "https://firms.modaps.eosdis.nasa.gov/api/map_key/"

DEPARTAMENTOS = {
    "05": "Antioquia", "08": "Atlantico", "11": "Bogota D.C.", "13": "Bolivar",
    "15": "Boyaca", "17": "Caldas", "18": "Caqueta", "19": "Cauca",
    "20": "Cesar", "23": "Cordoba", "25": "Cundinamarca", "27": "Choco",
    "41": "Huila", "44": "La Guajira", "47": "Magdalena", "50": "Meta",
    "52": "Narino", "54": "Norte de Santander", "63": "Quindio",
    "66": "Risaralda", "68": "Santander", "70": "Sucre", "73": "Tolima",
    "76": "Valle del Cauca", "81": "Arauca", "85": "Casanare", "86": "Putumayo",
    "88": "San Andres", "91": "Amazonas", "94": "Guainia", "95": "Guaviare",
    "97": "Vaupes", "99": "Vichada",
}

COLOR_PRIM = "#1B4F72"
COLOR_ACENTO = "#2E86C1"
COLOR_FONDO = "#F4F6F7"


# ===========================================================================
class AppIncendios:

    def __init__(self, root):
        self.root = root
        self.root.title("Monitoreo de Incendios - Puntos de Calor FIRMS | USPL - MADR")
        self.root.geometry("980x780")
        self.root.configure(bg=COLOR_FONDO)

        self.cola = queue.Queue()
        self.ejecutando = False
        self.vars = {}

        self._construir_estilos()
        self._construir_encabezado()
        self._construir_pestanas()
        self._construir_panel_inferior()

        self.cargar_config()
        self.root.after(120, self._revisar_cola)

    # ------------------------------------------------------------------
    def _construir_estilos(self):
        estilo = ttk.Style()
        try:
            estilo.theme_use("clam")
        except tk.TclError:
            pass
        estilo.configure("TFrame", background=COLOR_FONDO)
        estilo.configure("TLabel", background=COLOR_FONDO, font=("Segoe UI", 9))
        estilo.configure("TLabelframe", background=COLOR_FONDO)
        estilo.configure("TLabelframe.Label", background=COLOR_FONDO,
                         foreground=COLOR_PRIM, font=("Segoe UI", 9, "bold"))
        estilo.configure("TCheckbutton", background=COLOR_FONDO, font=("Segoe UI", 9))
        estilo.configure("TRadiobutton", background=COLOR_FONDO, font=("Segoe UI", 9))
        estilo.configure("Ejecutar.TButton", font=("Segoe UI", 10, "bold"))
        estilo.configure("Titulo.TLabel", font=("Segoe UI", 13, "bold"),
                         foreground="white", background=COLOR_PRIM)
        estilo.configure("Sub.TLabel", font=("Segoe UI", 8),
                         foreground="#D6EAF8", background=COLOR_PRIM)

    def _construir_encabezado(self):
        cab = tk.Frame(self.root, bg=COLOR_PRIM, height=62)
        cab.pack(fill="x")
        cab.pack_propagate(False)
        ttk.Label(cab, text="Monitoreo de Incendios y Afectacion a la Cadena Lactea",
                  style="Titulo.TLabel").pack(anchor="w", padx=16, pady=(11, 0))
        ttk.Label(cab, text="Puntos de calor NASA FIRMS  |  Unidad de Seguimiento de "
                            "Precios de la Leche  |  MADR",
                  style="Sub.TLabel").pack(anchor="w", padx=16)

    # ------------------------------------------------------------------
    def _construir_pestanas(self):
        self.nb = ttk.Notebook(self.root)
        self.nb.pack(fill="both", expand=True, padx=10, pady=(8, 4))

        self.tab1 = ttk.Frame(self.nb, padding=12)
        self.tab2 = ttk.Frame(self.nb, padding=12)
        self.tab3 = ttk.Frame(self.nb, padding=12)
        self.tab4 = ttk.Frame(self.nb, padding=12)

        self.nb.add(self.tab1, text="  1. Descarga FIRMS  ")
        self.nb.add(self.tab2, text="  2. Areas incendiadas  ")
        self.nb.add(self.tab3, text="  3. Cruce con predios  ")
        self.nb.add(self.tab4, text="  4. Salida  ")

        self._tab_descarga()
        self._tab_areas()
        self._tab_cruce()
        self._tab_salida()

    # ---------------------------- TAB 1 -------------------------------
    def _tab_descarga(self):
        f = self.tab1

        g1 = ttk.LabelFrame(f, text=" Credencial de acceso ", padding=10)
        g1.pack(fill="x", pady=(0, 8))

        ttk.Label(g1, text="MAP_KEY de NASA FIRMS:").grid(row=0, column=0, sticky="w")
        self.vars["map_key"] = tk.StringVar()
        ttk.Entry(g1, textvariable=self.vars["map_key"], width=48,
                  show="*").grid(row=0, column=1, padx=6, sticky="w")
        ttk.Button(g1, text="Obtener MAP_KEY gratis",
                   command=lambda: webbrowser.open(URL_MAPKEY)).grid(row=0, column=2, padx=4)
        ttk.Button(g1, text="Verificar",
                   command=self.verificar_key).grid(row=0, column=3, padx=4)
        ttk.Label(g1, text="Se registra una sola vez con el correo institucional. "
                           "Queda guardado en config/parametros.json.",
                  foreground="#555").grid(row=1, column=0, columnspan=4, sticky="w", pady=(6, 0))

        g2 = ttk.LabelFrame(f, text=" Sensores satelitales ", padding=10)
        g2.pack(fill="x", pady=8)

        self.vars["sensores"] = {}
        por_defecto = {"VIIRS_NOAA20_NRT": True, "VIIRS_NOAA21_NRT": True,
                       "VIIRS_SNPP_NRT": True, "MODIS_NRT": False}
        for i, (clave, info) in enumerate(SENSORES.items()):
            v = tk.BooleanVar(value=por_defecto.get(clave, False))
            self.vars["sensores"][clave] = v
            ttk.Checkbutton(g2, text=info["etiqueta"], variable=v).grid(
                row=i // 2, column=i % 2, sticky="w", padx=(0, 30), pady=2)
        ttk.Label(g2, text="VIIRS (375 m) detecta fuegos mucho mas pequenos que MODIS (1 km). "
                           "MODIS aporta continuidad historica desde el ano 2000.",
                  foreground="#555", wraplength=880).grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))

        g3 = ttk.LabelFrame(f, text=" Periodo de consulta ", padding=10)
        g3.pack(fill="x", pady=8)

        hoy = date.today()
        self.vars["fecha_ini"] = tk.StringVar(value=(hoy - timedelta(days=7)).isoformat())
        self.vars["fecha_fin"] = tk.StringVar(value=hoy.isoformat())

        ttk.Label(g3, text="Fecha inicial (AAAA-MM-DD):").grid(row=0, column=0, sticky="w")
        ttk.Entry(g3, textvariable=self.vars["fecha_ini"], width=14).grid(
            row=0, column=1, padx=6, sticky="w")
        ttk.Label(g3, text="Fecha final:").grid(row=0, column=2, sticky="w", padx=(20, 0))
        ttk.Entry(g3, textvariable=self.vars["fecha_fin"], width=14).grid(
            row=0, column=3, padx=6, sticky="w")

        for i, (etiqueta, dias) in enumerate([("Ultimas 24 h", 1), ("Ultimos 7 dias", 7),
                                              ("Ultimos 30 dias", 30)]):
            ttk.Button(g3, text=etiqueta, width=15,
                       command=lambda d=dias: self._set_rango(d)).grid(
                row=1, column=i, pady=(8, 0), sticky="w")

        g4 = ttk.LabelFrame(f, text=" Filtros de calidad ", padding=10)
        g4.pack(fill="x", pady=8)

        self.vars["confianza"] = tk.StringVar(value="n")
        ttk.Label(g4, text="Confianza minima (VIIRS):").grid(row=0, column=0, sticky="w")
        combo = ttk.Combobox(g4, textvariable=self.vars["confianza"], width=12,
                             state="readonly",
                             values=["l", "n", "h"])
        combo.grid(row=0, column=1, padx=6, sticky="w")
        ttk.Label(g4, text="l = baja | n = nominal | h = alta",
                  foreground="#555").grid(row=0, column=2, sticky="w", padx=6)

        self.vars["conf_modis"] = tk.IntVar(value=50)
        ttk.Label(g4, text="Confianza minima MODIS (0-100):").grid(
            row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Spinbox(g4, from_=0, to=100, increment=5, width=10,
                    textvariable=self.vars["conf_modis"]).grid(
            row=1, column=1, padx=6, sticky="w", pady=(6, 0))

        self.vars["solo_vegetacion"] = tk.BooleanVar(value=True)
        ttk.Checkbutton(g4, text="Conservar unicamente anomalias tipo 0 (fuego de vegetacion): "
                                 "excluye volcanes, antorchas de gas y fuentes estaticas",
                        variable=self.vars["solo_vegetacion"]).grid(
            row=2, column=0, columnspan=3, sticky="w", pady=(8, 0))

    def _set_rango(self, dias):
        hoy = date.today()
        self.vars["fecha_fin"].set(hoy.isoformat())
        self.vars["fecha_ini"].set((hoy - timedelta(days=dias - 1)).isoformat())

    # ---------------------------- TAB 2 -------------------------------
    def _tab_areas(self):
        f = self.tab2

        g = ttk.LabelFrame(f, text=" Metodo de construccion del area incendiada ", padding=10)
        g.pack(fill="x")

        self.vars["metodo"] = tk.StringVar(value="huella")

        ttk.Radiobutton(g, text="A.  Huella del pixel observado  (recomendado para reportar)",
                        variable=self.vars["metodo"], value="huella").pack(anchor="w")
        ttk.Label(g, text="Convierte cada deteccion en el rectangulo real que vio el sensor, "
                          "usando los campos scan y track del producto, y disuelve los "
                          "traslapes. No inventa superficie.",
                  foreground="#555", wraplength=860).pack(anchor="w", padx=24, pady=(0, 10))

        ttk.Radiobutton(g, text="B.  Agrupacion de detecciones cercanas (eventos)",
                        variable=self.vars["metodo"], value="cluster").pack(anchor="w")
        ttk.Label(g, text="Agrupa los puntos separados por menos de la distancia indicada y "
                          "genera la envolvente del grupo. Util para contar y nombrar "
                          "incendios como eventos. SOBREESTIMA las hectareas.",
                  foreground="#555", wraplength=860).pack(anchor="w", padx=24, pady=(0, 4))

        sub = ttk.Frame(g)
        sub.pack(anchor="w", padx=24, pady=(0, 10))
        self.vars["dist_cluster"] = tk.IntVar(value=1000)
        self.vars["min_puntos"] = tk.IntVar(value=2)
        self.vars["envolvente"] = tk.BooleanVar(value=True)
        ttk.Label(sub, text="Distancia de agrupacion (m):").grid(row=0, column=0, sticky="w")
        ttk.Spinbox(sub, from_=200, to=10000, increment=100, width=8,
                    textvariable=self.vars["dist_cluster"]).grid(row=0, column=1, padx=6)
        ttk.Label(sub, text="Minimo de detecciones:").grid(row=0, column=2, sticky="w", padx=(16, 0))
        ttk.Spinbox(sub, from_=1, to=50, width=6,
                    textvariable=self.vars["min_puntos"]).grid(row=0, column=3, padx=6)
        ttk.Checkbutton(sub, text="Usar envolvente convexa",
                        variable=self.vars["envolvente"]).grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))

        ttk.Radiobutton(g, text="C.  Producto de area quemada ya descargado "
                                "(MCD64A1 / FireCCI)",
                        variable=self.vars["metodo"], value="producto").pack(anchor="w")
        ttk.Label(g, text="Unico metodo que mide superficie realmente quemada. Requiere "
                          "descargar antes el producto desde Google Earth Engine o Earthdata "
                          "(no hay API abierta). Acepta GeoTIFF o shapefile.",
                  foreground="#555", wraplength=860).pack(anchor="w", padx=24, pady=(0, 4))

        sub2 = ttk.Frame(g)
        sub2.pack(anchor="w", padx=24, fill="x", pady=(0, 6))
        self.vars["ruta_producto"] = tk.StringVar()
        ttk.Entry(sub2, textvariable=self.vars["ruta_producto"], width=72).pack(
            side="left")
        ttk.Button(sub2, text="Examinar...",
                   command=lambda: self._elegir_archivo(
                       "ruta_producto",
                       [("Raster o vector", "*.tif *.tiff *.shp *.gpkg *.geojson")])
                   ).pack(side="left", padx=6)

        g2 = ttk.LabelFrame(f, text=" Nota metodologica ", padding=10)
        g2.pack(fill="x", pady=12)
        ttk.Label(g2, text=(
            "Un punto de calor es una anomalia termica, no un incendio confirmado. En la "
            "Orinoquia y el Caribe una parte importante de las detecciones corresponde a "
            "quemas agricolas controladas. Al reportar, conviene aclararlo: de lo contrario "
            "las cifras de 'incendios' quedan infladas y el dato pierde credibilidad tecnica."),
            foreground="#7B3F00", wraplength=880, justify="left").pack(anchor="w")

    # ---------------------------- TAB 3 -------------------------------
    def _tab_cruce(self):
        f = self.tab3

        g1 = ttk.LabelFrame(f, text=" Censo bovino (puntos levantados en campo) ", padding=10)
        g1.pack(fill="x")
        self.vars["ruta_censo"] = tk.StringVar()
        self._fila_archivo(g1, "Archivo:", "ruta_censo",
                           [("Capas y tablas", "*.shp *.gpkg *.geojson *.xlsx *.csv")], 0)
        self.vars["campo_cabezas"] = tk.StringVar()
        ttk.Label(g1, text="Campo de numero de bovinos:").grid(row=1, column=0, sticky="w",
                                                               pady=(6, 0))
        self.combo_cabezas = ttk.Combobox(g1, textvariable=self.vars["campo_cabezas"],
                                          width=32)
        self.combo_cabezas.grid(row=1, column=1, sticky="w", padx=6, pady=(6, 0))
        ttk.Label(g1, text="(dejar vacio para deteccion automatica)",
                  foreground="#555").grid(row=1, column=2, sticky="w")

        g2 = ttk.LabelFrame(f, text=" Terrenos catastrales ", padding=10)
        g2.pack(fill="x", pady=10)
        self.vars["ruta_terrenos"] = tk.StringVar()
        self._fila_archivo(g2, "Archivo:", "ruta_terrenos",
                           [("Capas vectoriales", "*.shp *.gpkg *.geojson")], 0)
        self.vars["campo_predial"] = tk.StringVar(value="NUMERO_PREDIAL")
        ttk.Label(g2, text="Campo del numero predial (30 digitos):").grid(
            row=1, column=0, sticky="w", pady=(6, 0))
        self.combo_predial = ttk.Combobox(g2, textvariable=self.vars["campo_predial"],
                                          width=32)
        self.combo_predial.grid(row=1, column=1, sticky="w", padx=6, pady=(6, 0))

        g3 = ttk.LabelFrame(f, text=" Marco geoestadistico MGN-DANE (opcional) ", padding=10)
        g3.pack(fill="x", pady=10)
        self.vars["ruta_mgn"] = tk.StringVar()
        self._fila_archivo(g3, "Municipios:", "ruta_mgn",
                           [("Capas vectoriales", "*.shp *.gpkg *.geojson")], 0)

        self.vars["filtrar_dpto"] = tk.BooleanVar(value=False)
        ttk.Checkbutton(g3, text="Restringir el analisis a departamentos especificos",
                        variable=self.vars["filtrar_dpto"],
                        command=self._toggle_dptos).grid(row=1, column=0, columnspan=3,
                                                         sticky="w", pady=(8, 4))

        marco = ttk.Frame(g3)
        marco.grid(row=2, column=0, columnspan=3, sticky="w")
        self.lista_dptos = tk.Listbox(marco, selectmode="multiple", height=6, width=34,
                                      exportselection=False, state="disabled")
        for cod, nombre in DEPARTAMENTOS.items():
            self.lista_dptos.insert("end", f"{cod} - {nombre}")
        self.lista_dptos.pack(side="left")
        scroll = ttk.Scrollbar(marco, orient="vertical", command=self.lista_dptos.yview)
        scroll.pack(side="left", fill="y")
        self.lista_dptos.config(yscrollcommand=scroll.set)
        ttk.Label(marco, text="Si no se marca nada, el analisis es nacional.\n"
                              "El filtro requiere cargar la capa de municipios.",
                  foreground="#555").pack(side="left", padx=12, anchor="n")

        g4 = ttk.LabelFrame(f, text=" Umbrales de afectacion ", padding=10)
        g4.pack(fill="x", pady=10)

        self.vars["error_gps"] = tk.IntVar(value=50)
        self.vars["buffer_medio"] = tk.IntVar(value=500)
        self.vars["buffer_bajo"] = tk.IntVar(value=1000)
        self.vars["buffer_terrenos"] = tk.IntVar(value=500)
        self.vars["area_minima"] = tk.DoubleVar(value=0.0)

        campos = [
            ("Buffer por error de GPS (m):", "error_gps", 0, 500, 10),
            ("Umbral nivel MEDIO (m):", "buffer_medio", 0, 5000, 50),
            ("Umbral nivel BAJO (m):", "buffer_bajo", 0, 10000, 100),
            ("Cercania para terrenos (m):", "buffer_terrenos", 0, 5000, 50),
            ("Area minima afectada por predio (ha):", "area_minima", 0, 1000, 0.5),
        ]
        for i, (etiqueta, clave, mn, mx, paso) in enumerate(campos):
            ttk.Label(g4, text=etiqueta).grid(row=i, column=0, sticky="w", pady=2)
            ttk.Spinbox(g4, from_=mn, to=mx, increment=paso, width=10,
                        textvariable=self.vars[clave]).grid(row=i, column=1,
                                                            padx=8, sticky="w")

        ttk.Label(g4, text=(
            "El buffer por error de GPS reconoce que el censo se levanto con receptores de "
            "telefono celular: sin el, un cruce estricto punto-en-poligono dejaria por fuera "
            "predios realmente afectados."),
            foreground="#555", wraplength=560, justify="left").grid(
            row=0, column=2, rowspan=5, sticky="nw", padx=16)

    def _toggle_dptos(self):
        estado = "normal" if self.vars["filtrar_dpto"].get() else "disabled"
        self.lista_dptos.config(state=estado)

    # ---------------------------- TAB 4 -------------------------------
    def _tab_salida(self):
        f = self.tab4

        g1 = ttk.LabelFrame(f, text=" Carpeta de resultados ", padding=10)
        g1.pack(fill="x")
        self.vars["carpeta_salida"] = tk.StringVar(
            value=os.path.join(RUTA_BASE, "resultados"))
        ttk.Entry(g1, textvariable=self.vars["carpeta_salida"], width=78).pack(side="left")
        ttk.Button(g1, text="Examinar...", command=self._elegir_carpeta).pack(
            side="left", padx=6)

        g2 = ttk.LabelFrame(f, text=" Productos a generar ", padding=10)
        g2.pack(fill="x", pady=10)

        self.vars["exp_puntos"] = tk.BooleanVar(value=True)
        self.vars["exp_areas"] = tk.BooleanVar(value=True)
        self.vars["exp_bovinos"] = tk.BooleanVar(value=True)
        self.vars["exp_terrenos"] = tk.BooleanVar(value=True)
        self.vars["exp_excel"] = tk.BooleanVar(value=True)

        opciones = [
            ("exp_puntos", "Shapefile de puntos de calor"),
            ("exp_areas", "Shapefile de areas incendiadas"),
            ("exp_bovinos", "Shapefile de puntos del censo bovino afectados"),
            ("exp_terrenos", "Shapefile de terrenos catastrales afectados"),
            ("exp_excel", "Libro de Excel con estadisticas y listados"),
        ]
        for i, (clave, etiqueta) in enumerate(opciones):
            ttk.Checkbutton(g2, text=etiqueta, variable=self.vars[clave]).grid(
                row=i, column=0, sticky="w", pady=1)

        g3 = ttk.LabelFrame(f, text=" Sistema de referencia de salida ", padding=10)
        g3.pack(fill="x", pady=10)
        self.vars["crs_salida"] = tk.StringVar(value=CRS_METRICO)
        ttk.Radiobutton(g3, text=f"{CRS_METRICO} - Origen Nacional MAGNA-SIRGAS "
                                 f"(medidas en metros, recomendado)",
                        variable=self.vars["crs_salida"], value=CRS_METRICO).pack(anchor="w")
        ttk.Radiobutton(g3, text=f"{CRS_GEO} - WGS 84 geograficas "
                                 f"(para visores web y Power BI)",
                        variable=self.vars["crs_salida"], value=CRS_GEO).pack(anchor="w")

        marco = ttk.Frame(f)
        marco.pack(fill="x", pady=8)
        ttk.Button(marco, text="Guardar configuracion",
                   command=self.guardar_config).pack(side="left")
        ttk.Button(marco, text="Abrir carpeta de resultados",
                   command=self._abrir_carpeta).pack(side="left", padx=8)

    # ------------------------------------------------------------------
    def _construir_panel_inferior(self):
        marco = ttk.Frame(self.root, padding=(10, 0, 10, 10))
        marco.pack(fill="both", expand=False)

        barra = ttk.Frame(marco)
        barra.pack(fill="x", pady=(0, 6))

        self.btn_ejecutar = ttk.Button(barra, text="EJECUTAR ANALISIS",
                                       style="Ejecutar.TButton",
                                       command=self.ejecutar)
        self.btn_ejecutar.pack(side="left", ipadx=12, ipady=3)

        self.progreso = ttk.Progressbar(barra, mode="determinate", length=520)
        self.progreso.pack(side="left", padx=12)

        self.lbl_estado = ttk.Label(barra, text="Listo.")
        self.lbl_estado.pack(side="left")

        self.txt_log = tk.Text(marco, height=11, bg="#1C2833", fg="#EAECEE",
                               font=("Consolas", 8), wrap="word", relief="flat")
        self.txt_log.pack(fill="both", expand=True)
        sb = ttk.Scrollbar(self.txt_log, command=self.txt_log.yview)
        sb.pack(side="right", fill="y")
        self.txt_log.config(yscrollcommand=sb.set, state="disabled")

    # ------------------------------------------------------------------
    # Utilidades de interfaz
    # ------------------------------------------------------------------
    def _fila_archivo(self, contenedor, etiqueta, clave, tipos, fila):
        ttk.Label(contenedor, text=etiqueta).grid(row=fila, column=0, sticky="w")
        ttk.Entry(contenedor, textvariable=self.vars[clave], width=62).grid(
            row=fila, column=1, padx=6, sticky="w")
        ttk.Button(contenedor, text="Examinar...",
                   command=lambda: self._elegir_archivo(clave, tipos)).grid(
            row=fila, column=2, padx=4)

    def _elegir_archivo(self, clave, tipos):
        ruta = filedialog.askopenfilename(filetypes=tipos + [("Todos", "*.*")])
        if not ruta:
            return
        self.vars[clave].set(ruta)
        # Poblar los combos de campos segun la capa elegida
        if clave in ("ruta_censo", "ruta_terrenos"):
            campos = ae.listar_campos(ruta)
            if clave == "ruta_censo":
                self.combo_cabezas["values"] = campos
            else:
                self.combo_predial["values"] = campos
                sugerido = next((c for c in campos
                                 if "PREDIAL" in str(c).upper()), None)
                if sugerido:
                    self.vars["campo_predial"].set(sugerido)

    def _elegir_carpeta(self):
        ruta = filedialog.askdirectory()
        if ruta:
            self.vars["carpeta_salida"].set(ruta)

    def _abrir_carpeta(self):
        ruta = self.vars["carpeta_salida"].get()
        os.makedirs(ruta, exist_ok=True)
        try:
            os.startfile(ruta)
        except AttributeError:
            webbrowser.open("file://" + ruta)

    def log(self, texto):
        self.txt_log.config(state="normal")
        self.txt_log.insert("end", texto + "\n")
        self.txt_log.see("end")
        self.txt_log.config(state="disabled")

    def _revisar_cola(self):
        try:
            while True:
                tipo, dato = self.cola.get_nowait()
                if tipo == "log":
                    self.log(dato)
                elif tipo == "progreso":
                    valor, texto = dato
                    self.progreso["value"] = valor
                    if texto:
                        self.lbl_estado.config(text=texto)
                elif tipo == "fin":
                    self._finalizar(dato)
        except queue.Empty:
            pass
        self.root.after(120, self._revisar_cola)

    # ------------------------------------------------------------------
    def verificar_key(self):
        logger = LoggerGUI(crear_logger(os.path.join(RUTA_BASE, "logs")), self.cola)
        ok, mensaje = DescargadorFIRMS(self.vars["map_key"].get(), logger).verificar_map_key()
        (messagebox.showinfo if ok else messagebox.showerror)("MAP_KEY", mensaje)

    # ------------------------------------------------------------------
    # Configuracion persistente
    # ------------------------------------------------------------------
    def guardar_config(self, avisar=True):
        datos = {}
        for clave, var in self.vars.items():
            if clave == "sensores":
                datos["sensores"] = {k: v.get() for k, v in var.items()}
            else:
                datos[clave] = var.get()
        datos["dptos"] = [self.lista_dptos.get(i).split(" - ")[0]
                          for i in self.lista_dptos.curselection()]
        os.makedirs(os.path.dirname(RUTA_CONFIG), exist_ok=True)
        with open(RUTA_CONFIG, "w", encoding="utf-8") as f:
            json.dump(datos, f, indent=2, ensure_ascii=False)
        if avisar:
            messagebox.showinfo("Configuracion",
                                "Parametros guardados en config/parametros.json")

    def cargar_config(self):
        if not os.path.exists(RUTA_CONFIG):
            return
        try:
            with open(RUTA_CONFIG, encoding="utf-8") as f:
                datos = json.load(f)
            for clave, valor in datos.items():
                if clave == "sensores":
                    for k, v in valor.items():
                        if k in self.vars["sensores"]:
                            self.vars["sensores"][k].set(v)
                elif clave == "dptos":
                    continue
                elif clave in self.vars:
                    self.vars[clave].set(valor)
            self._toggle_dptos()
            self.log("Configuracion previa cargada desde config/parametros.json")
        except Exception as e:
            self.log(f"[!] No se pudo cargar la configuracion previa: {e}")

    # ------------------------------------------------------------------
    # Ejecucion
    # ------------------------------------------------------------------
    def _validar(self):
        if not self.vars["map_key"].get().strip():
            return "Falta el MAP_KEY de NASA FIRMS."
        if not any(v.get() for v in self.vars["sensores"].values()):
            return "Debe seleccionar al menos un sensor."
        try:
            date.fromisoformat(self.vars["fecha_ini"].get())
            date.fromisoformat(self.vars["fecha_fin"].get())
        except ValueError:
            return "Las fechas deben tener el formato AAAA-MM-DD."
        if self.vars["metodo"].get() == "producto" and not self.vars["ruta_producto"].get():
            return "Selecciono el metodo de area quemada pero no indico el archivo."
        if self.vars["filtrar_dpto"].get() and not self.vars["ruta_mgn"].get():
            return "El filtro por departamento requiere cargar la capa de municipios MGN."
        if not self.vars["ruta_censo"].get() and not self.vars["ruta_terrenos"].get():
            return ("No cargo censo bovino ni terrenos catastrales. Se descargaran los "
                    "puntos de calor pero no habra analisis de afectacion. "
                    "Puede continuar si solo quiere el shapefile de incendios.")
        return None

    def ejecutar(self):
        if self.ejecutando:
            return
        problema = self._validar()
        if problema:
            if problema.startswith("No cargo censo"):
                if not messagebox.askyesno("Advertencia", problema + "\n\n¿Continuar?"):
                    return
            else:
                messagebox.showerror("Datos incompletos", problema)
                return

        self.ejecutando = True
        self.btn_ejecutar.config(state="disabled", text="PROCESANDO...")
        self.progreso["value"] = 0
        self.txt_log.config(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.config(state="disabled")
        self.guardar_config(avisar=False)

        hilo = threading.Thread(target=self._proceso, daemon=True)
        hilo.start()

    def _finalizar(self, exito):
        self.ejecutando = False
        self.btn_ejecutar.config(state="normal", text="EJECUTAR ANALISIS")
        if exito:
            self.progreso["value"] = 100
            self.lbl_estado.config(text="Proceso terminado.")
            if messagebox.askyesno("Proceso terminado",
                                   "El analisis termino correctamente.\n\n"
                                   "¿Abrir la carpeta de resultados?"):
                self._abrir_carpeta()
        else:
            self.lbl_estado.config(text="El proceso termino con errores.")
            messagebox.showerror("Error",
                                 "El proceso no pudo completarse. Revise el log.")

    # ------------------------------------------------------------------
    def _proceso(self):
        """Corre en un hilo aparte para no congelar la ventana."""
        logger = LoggerGUI(crear_logger(os.path.join(RUTA_BASE, "logs")), self.cola)
        try:
            import geopandas as gpd  # import tardio: acelera el arranque de la GUI

            v = self.vars
            etiqueta = timestamp()
            carpeta = v["carpeta_salida"].get()
            crs_salida = v["crs_salida"].get()

            sensores = [k for k, var in v["sensores"].items() if var.get()]
            f_ini = date.fromisoformat(v["fecha_ini"].get())
            f_fin = date.fromisoformat(v["fecha_fin"].get())

            logger.info("=" * 70)
            logger.info("INICIO DEL PROCESO")
            logger.info("=" * 70)

            # ---------------- 1. Descarga -----------------------------
            logger.info("PASO 1/5 | Descarga de puntos de calor desde NASA FIRMS")
            logger.progreso(3, "Descargando puntos de calor...")

            descargador = DescargadorFIRMS(v["map_key"].get(), logger)
            ok, mensaje = descargador.verificar_map_key()
            logger.info(f"  {mensaje}")
            if not ok:
                raise RuntimeError(mensaje)

            puntos = descargador.descargar(
                sensores, f_ini, f_fin,
                confianza_min=v["confianza"].get(),
                conf_modis_min=v["conf_modis"].get(),
                solo_vegetacion=v["solo_vegetacion"].get())

            if puntos.empty and v["metodo"].get() != "producto":
                raise RuntimeError(
                    "No se obtuvieron puntos de calor con los filtros indicados. "
                    "Pruebe ampliando el periodo o bajando la confianza minima.")

            # ---------------- 2. Filtro territorial -------------------
            mgn = None
            if v["ruta_mgn"].get():
                logger.info("PASO 2/5 | Carga del marco geoestadistico MGN-DANE")
                logger.progreso(38, "Cargando MGN...")
                mgn = ae.cargar_capa(v["ruta_mgn"].get(), logger, "MGN municipios")

                if v["filtrar_dpto"].get():
                    codigos = [self.lista_dptos.get(i).split(" - ")[0]
                               for i in self.lista_dptos.curselection()]
                    if codigos and not puntos.empty:
                        puntos = ae.filtrar_por_dpto(puntos, mgn, codigos, logger)
            else:
                logger.info("PASO 2/5 | Sin capa MGN: analisis nacional sin agregacion "
                            "por municipio.")

            # ---------------- 3. Areas incendiadas --------------------
            logger.info("PASO 3/5 | Construccion de las areas incendiadas")
            logger.progreso(45, "Construyendo areas...")
            metodo = v["metodo"].get()

            if metodo == "huella":
                areas = ca.areas_por_huella_pixel(puntos, logger)
                nombre_metodo = "Huella del pixel observado"
            elif metodo == "cluster":
                areas = ca.areas_por_cluster(
                    puntos, logger,
                    distancia_m=v["dist_cluster"].get(),
                    min_puntos=v["min_puntos"].get(),
                    envolvente=v["envolvente"].get())
                nombre_metodo = (f"Agrupacion de detecciones "
                                 f"({v['dist_cluster'].get()} m, "
                                 f"min {v['min_puntos'].get()} puntos)")
            else:
                areas = ca.areas_desde_producto(v["ruta_producto"].get(), logger)
                nombre_metodo = "Producto de area quemada"
                if mgn is not None and v["filtrar_dpto"].get():
                    codigos = [self.lista_dptos.get(i).split(" - ")[0]
                               for i in self.lista_dptos.curselection()]
                    if codigos:
                        areas = ae.filtrar_por_dpto(areas, mgn, codigos, logger)

            if areas.empty:
                raise RuntimeError("No se generaron areas incendiadas con los parametros "
                                   "indicados.")

            # ---------------- 4. Cruces espaciales --------------------
            logger.info("PASO 4/5 | Cruce con censo bovino y terrenos catastrales")
            logger.progreso(60, "Cruzando con predios...")

            bovinos = gpd.GeoDataFrame(geometry=[], crs=CRS_METRICO)
            if v["ruta_censo"].get():
                censo = ae.cargar_capa(v["ruta_censo"].get(), logger, "censo bovino")
                bovinos = ae.analizar_censo_bovino(
                    censo, areas, logger,
                    error_gps_m=v["error_gps"].get(),
                    buffer_medio_m=v["buffer_medio"].get(),
                    buffer_bajo_m=v["buffer_bajo"].get(),
                    campo_cabezas=v["campo_cabezas"].get().strip() or None)

            logger.progreso(75, "Cruzando con catastro...")
            terrenos = gpd.GeoDataFrame(geometry=[], crs=CRS_METRICO)
            if v["ruta_terrenos"].get():
                capa_terrenos = ae.cargar_capa(v["ruta_terrenos"].get(), logger,
                                               "terrenos catastrales")
                terrenos = ae.analizar_terrenos(
                    capa_terrenos, areas, logger,
                    campo_predial=v["campo_predial"].get().strip() or None,
                    buffer_cercania_m=v["buffer_terrenos"].get(),
                    area_minima_ha=float(v["area_minima"].get()))

            resumen_territorial = ae.agregar_por_territorio(areas, mgn, logger) \
                if mgn is not None else None

            # ---------------- 5. Exportacion --------------------------
            logger.info("PASO 5/5 | Exportacion de resultados")
            logger.progreso(85, "Escribiendo archivos...")

            exp = Exportador(carpeta, logger, etiqueta)

            if v["exp_puntos"].get() and not puntos.empty:
                exp.guardar_shp(puntos, "puntos_calor", crs_salida)
            if v["exp_areas"].get():
                exp.guardar_shp(areas, "areas_incendiadas", crs_salida)
            if v["exp_bovinos"].get() and len(bovinos):
                exp.guardar_shp(bovinos, "censo_bovino_afectado", crs_salida)
            if v["exp_terrenos"].get() and len(terrenos):
                exp.guardar_shp(terrenos, "terrenos_afectados", crs_salida)

            parametros = {
                "Fecha inicial": f_ini.isoformat(),
                "Fecha final": f_fin.isoformat(),
                "Sensores": ", ".join(sensores),
                "Confianza minima VIIRS": v["confianza"].get(),
                "Confianza minima MODIS": v["conf_modis"].get(),
                "Solo fuego de vegetacion": v["solo_vegetacion"].get(),
                "Metodo de area": nombre_metodo,
                "Buffer error GPS (m)": v["error_gps"].get(),
                "Umbral nivel MEDIO (m)": v["buffer_medio"].get(),
                "Umbral nivel BAJO (m)": v["buffer_bajo"].get(),
                "Cercania terrenos (m)": v["buffer_terrenos"].get(),
                "Area minima por predio (ha)": v["area_minima"].get(),
                "CRS de salida": crs_salida,
                "Campo predial": v["campo_predial"].get(),
            }

            if v["exp_excel"].get():
                hojas = {
                    "Resumen": construir_resumen(parametros, puntos, areas,
                                                 bovinos, terrenos),
                    "Areas_incendiadas": areas,
                    "Puntos_calor": puntos,
                    "Censo_bovino_afectado": bovinos,
                    "Terrenos_afectados": terrenos,
                    "Parametros": __import__("pandas").DataFrame(
                        list(parametros.items()), columns=["Parametro", "Valor"]),
                }
                if resumen_territorial is not None and len(resumen_territorial):
                    hojas["Resumen_municipal"] = resumen_territorial
                exp.guardar_excel(hojas)

            estadisticas = {
                "Puntos de calor": f"{len(puntos):,}",
                "Areas incendiadas": f"{len(areas):,}",
                "Superficie total (ha)": f"{areas['area_ha'].sum():,.2f}",
                "Puntos censo bovino afectados": f"{len(bovinos):,}",
                "Terrenos catastrales afectados": f"{len(terrenos):,}",
            }
            if len(bovinos) and "cabezas" in bovinos.columns \
                    and bovinos["cabezas"].notna().any():
                estadisticas["Bovinos en riesgo"] = f"{bovinos['cabezas'].sum():,.0f}"

            exp.guardar_metadata(parametros, estadisticas)

            logger.progreso(100, "Proceso terminado.")
            logger.info("=" * 70)
            logger.info("PROCESO TERMINADO CORRECTAMENTE")
            for k, val in estadisticas.items():
                logger.info(f"  {k}: {val}")
            logger.info(f"  Resultados en: {carpeta}")
            logger.info("=" * 70)

            self.cola.put(("fin", True))

        except Exception as e:
            logger.error(f"ERROR: {e}")
            logger.error(traceback.format_exc())
            self.cola.put(("fin", False))


# ===========================================================================
def main():
    root = tk.Tk()
    AppIncendios(root)
    root.mainloop()


if __name__ == "__main__":
    main()
