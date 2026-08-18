# -*- coding: utf-8 -*-
"""
Utilidades comunes: logging, CRS y helpers de nombres de campo.

Unidad de Seguimiento de Precios de la Leche (USPL)
Direccion de Cadenas Pecuarias, Pesqueras y Acuicolas - MADR
"""

import os
import re
import logging
import unicodedata
from datetime import datetime

# ---------------------------------------------------------------------------
# Sistemas de referencia
# ---------------------------------------------------------------------------
CRS_GEO = "EPSG:4326"          # WGS84 - como llega FIRMS
CRS_METRICO = "EPSG:9377"      # Origen Nacional (MAGNA-SIRGAS) - operaciones metricas


def crear_logger(carpeta_logs="logs", nombre="incendios"):
    """Crea un logger que escribe a archivo y a consola."""
    os.makedirs(carpeta_logs, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    ruta = os.path.join(carpeta_logs, f"{nombre}_{ts}.log")

    logger = logging.getLogger(f"{nombre}_{ts}")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    fmt = logging.Formatter("%(asctime)s | %(levelname)-8s | %(message)s",
                            datefmt="%Y-%m-%d %H:%M:%S")

    fh = logging.FileHandler(ruta, encoding="utf-8")
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    ch = logging.StreamHandler()
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    logger.info(f"Log iniciado en: {ruta}")
    return logger


class LoggerGUI:
    """
    Envoltura del logger que ademas empuja los mensajes a una cola,
    para que la ventana de tkinter los muestre en vivo sin congelarse.
    """

    def __init__(self, logger, cola=None):
        self.logger = logger
        self.cola = cola

    def _emitir(self, nivel, msg):
        getattr(self.logger, nivel)(msg)
        if self.cola is not None:
            prefijo = {"info": "", "warning": "[!] ", "error": "[X] "}.get(nivel, "")
            self.cola.put(("log", f"{prefijo}{msg}"))

    def info(self, msg):
        self._emitir("info", msg)

    def warning(self, msg):
        self._emitir("warning", msg)

    def error(self, msg):
        self._emitir("error", msg)

    def progreso(self, valor, texto=""):
        if self.cola is not None:
            self.cola.put(("progreso", (valor, texto)))


# ---------------------------------------------------------------------------
# Helpers de nombres de campo
# ---------------------------------------------------------------------------
def normalizar_texto(texto):
    """Quita tildes, pasa a mayusculas y elimina caracteres raros."""
    if texto is None:
        return ""
    t = unicodedata.normalize("NFKD", str(texto))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return re.sub(r"[^A-Za-z0-9_]", "", t).upper()


def detectar_campo(columnas, candidatos):
    """
    Busca en 'columnas' el primer campo que coincida con alguno de los
    'candidatos' (comparacion normalizada, tolerante a tildes y mayusculas).
    Devuelve el nombre original de la columna o None.
    """
    mapa = {normalizar_texto(c): c for c in columnas}
    for cand in candidatos:
        cn = normalizar_texto(cand)
        if cn in mapa:
            return mapa[cn]
    # Segunda pasada: coincidencia parcial
    for cand in candidatos:
        cn = normalizar_texto(cand)
        for k, original in mapa.items():
            if cn and cn in k:
                return original
    return None


def acortar_campos_shp(gdf, mapa_nombres=None):
    """
    Los shapefiles solo admiten nombres de campo de 10 caracteres.
    Renombra segun 'mapa_nombres' y trunca lo que sobre, evitando duplicados.
    Devuelve (gdf_renombrado, diccionario_equivalencias).
    """
    mapa_nombres = mapa_nombres or {}
    nuevos = {}
    usados = set()

    for col in gdf.columns:
        if col == gdf.geometry.name:
            continue
        destino = mapa_nombres.get(col, col)[:10]
        base = destino
        i = 1
        while destino in usados:
            sufijo = str(i)
            destino = base[:10 - len(sufijo)] + sufijo
            i += 1
        usados.add(destino)
        nuevos[col] = destino

    equivalencias = {v: k for k, v in nuevos.items()}
    return gdf.rename(columns=nuevos), equivalencias


def timestamp():
    return datetime.now().strftime("%Y%m%d_%H%M%S")
