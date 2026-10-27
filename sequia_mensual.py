"""Sequía mensual SWI040 para Colombia.

SWI040 es el Soil Water Index de Copernicus Global Land (0,1°, unos 12,5 km)
con memoria de cerca de 40 días. Esa ventana coincide con un mes: SWI010
salta de un día a otro y SWI100 mezcla varios meses. El valor del mes es la
media de los días con dato (hace falta un mínimo de 15, para que febrero
también cierre). El percentil compara esa media con el mismo mes calendario
desde 2007, sin meter el año en curso, con el mismo cálculo gaussiano del
visor Sequías Colombia. Las clases son las de ese visor.

Como la precipitación y la temperatura, solo se calculan meses ya cerrados.

Todo queda bajo la carpeta base del clima, con la misma organización de
clima_mensual.py:

    <base>/tif sequia/diarios/AAAA/SWI040_AAAAMMDD.tif
    <base>/tif sequia/diarios/AAAA/QFLAG040_AAAAMMDD.tif
    <base>/tif sequia/rasters_colombia/swi040/SWI040_AAAA_MM.tif
    <base>/tif sequia/rasters_colombia/percentil/SWI040_percentil_AAAA_MM.tif
    <base>/tif sequia/rasters_colombia/clases/SWI040_clases_AAAA_MM.tif
    <base>/tif sequia/rasters_colombia/dias/SWI040_dias_AAAA_MM.tif
    <base>/RESULTADOS CLIMA/Municipal/sequia_municipal.xlsx
    <base>/RESULTADOS CLIMA/Departamental/sequia_departamental.xlsx
    <base>/RESULTADOS CLIMA/Shapefile sequia/AAAA-MM/zonas_sequia.shp
    <base>/RESULTADOS CLIMA/Shapefile sequia/ultimo/zonas_sequia.shp

El shapefile es el suavizado del visor (isobandas a 1/8 de píxel y contorno
Chaikin). El ráster y las hectáreas del Excel siguen en la cuadrícula original.
Los Excel quedan registrados en RESULTADOS CLIMA/_estado.json con la clave
«sequia», junto a los de las demás variables.

Uso (lo lanza la pestaña Clima mensual):

    python sequia_mensual.py estado --base CARPETA [--sin-red]
    python sequia_mensual.py actualizar --base CARPETA
        [--sin-descarga] [--sin-excel] [--sin-curvas]
        [--desde AAAA-MM] [--hasta AAAA-MM]

La primera corrida baja el diario desde 2007 y se puede interrumpir: el día
ya recortado no se vuelve a bajar. Un día que falle no borra lo anterior; si
alguno falló, el proceso termina con código 1 para que la pantalla lo marque.
"""

from __future__ import annotations

import argparse
import calendar
import json
import math
import os
import re
import shutil
import sys
import tempfile
import time
import traceback
import warnings
from datetime import date, datetime
from pathlib import Path

import numpy as np


def configurar_entorno_geoespacial() -> None:
    """Usa el PROJ de rasterio y no el de PostGIS, que deja EPSG:4326 inválido."""
    import importlib.util

    especificacion = importlib.util.find_spec("rasterio")
    if especificacion is None or especificacion.origin is None:
        return
    paquete = Path(especificacion.origin).resolve().parent
    proj = paquete / "proj_data"
    gdal = paquete / "gdal_data"
    if proj.is_dir():
        os.environ["PROJ_LIB"] = str(proj)
        os.environ["PROJ_DATA"] = str(proj)
    if gdal.is_dir():
        os.environ["GDAL_DATA"] = str(gdal)


configurar_entorno_geoespacial()

DIRECTORIO_SCRIPT = Path(__file__).resolve().parent
RUTA_MUNICIPIOS = DIRECTORIO_SCRIPT / "config" / "shapefile" / "MGN_ADM_MPIO_GRAFICO.shp"
RUTA_COLOMBIA = DIRECTORIO_SCRIPT / "config" / "shapefile" / "COLOMBIA.shp"

CARPETA_BASE_DEFECTO = Path(r"D:\min noviembre\codigo chips raster")
CARPETA_RESULTADOS = "RESULTADOS CLIMA"
CARPETA_SHAPEFILE = "Shapefile sequia"
# Igual que NIVELES de clima_mensual.py: carpeta de resultados y nombre fijo.
NIVELES = {
    "municipio": ("Municipal", "sequia_municipal.xlsx"),
    "departamento": ("Departamental", "sequia_departamental.xlsx"),
}
CLAVE_ESTADO = "sequia"

ANIO_INICIO = 2007
MIN_DIAS = 15
MIN_ANIOS = 10
BANDA = 40
NODATA = -9999.0
NODATA_CLASE = 255
NIVELES_CURVA = (30.0, 20.0, 10.0, 5.0, 2.0, 1.0)
CONSERVAR_EXCEL = 6

CATALOG = "https://catalogue.dataspace.copernicus.eu/odata/v1/Products"
DOWNLOAD = "https://download.dataspace.copernicus.eu/odata/v1"
IDENTITY = (
    "https://identity.dataspace.copernicus.eu/auth/realms/CDSE/"
    "protocol/openid-connect/token"
)
DATASETS = ("swi_global_12.5km_daily_v4", "swi_global_12.5km_daily_v3")
AGENTE = "USPL-Observatorio-SequiaMensual/1.0"

ETIQUETAS_CLASE = {
    0: "Sin sequía (percentil >30)",
    1: "Humedad reducida (percentil 20–30)",
    2: "Sequía leve (percentil 10–20)",
    3: "Sequía moderada (percentil 5–10)",
    4: "Sequía severa (percentil 2–5)",
    5: "Sequía extrema (percentil 1–2)",
    6: "Sequía excepcional (percentil ≤1)",
}
# La sequía del reporte empieza en leve. Humedad reducida no entra en ha_sequia.
CLASES_SEQUIA = (2, 3, 4, 5, 6)
CLASES_SEVERAS = (4, 5, 6)

MESES = (
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
)
_FECHA_NOMBRE = re.compile(r"_SWI_(\d{8})")
_DIA_LOCAL = re.compile(r"SWI040_(\d{8})\.tif")
_MES_RASTER = re.compile(r"SWI040_(\d{4})_(\d{2})\.tif")


class ErrorCatalogo(RuntimeError):
    """El catálogo de Copernicus no respondió. No es un día suelto faltante."""


# ---------------------------------------------------------------------------
# Utilidades de calendario y de consola
# ---------------------------------------------------------------------------
def log(mensaje: str = "") -> None:
    print(mensaje, flush=True)


def progreso(porcentaje: float, texto: str) -> None:
    print(f"@@progreso {int(max(0, min(100, porcentaje)))} {texto}", flush=True)


def etiqueta_mes(periodo: tuple[int, int]) -> str:
    return f"{periodo[0]}-{periodo[1]:02d}"


def nombre_mes(periodo: tuple[int, int]) -> str:
    return f"{MESES[periodo[1] - 1]} de {periodo[0]}"


def parse_mes(texto: str) -> tuple[int, int]:
    coincidencia = re.fullmatch(r"(\d{4})-(\d{2})", texto.strip())
    if coincidencia is None:
        raise ValueError(f"El mes debe ir como AAAA-MM, no como {texto!r}.")
    anio, mes = int(coincidencia.group(1)), int(coincidencia.group(2))
    if not 1 <= mes <= 12:
        raise ValueError(f"Mes fuera de rango: {texto}.")
    return anio, mes


def iter_meses(desde: tuple[int, int], hasta: tuple[int, int]):
    anio, mes = desde
    while (anio, mes) <= hasta:
        yield anio, mes
        mes += 1
        if mes == 13:
            anio, mes = anio + 1, 1


def ultimo_mes_incluible(hoy: date) -> tuple[int, int]:
    """Último mes que ya puede calcularse: el anterior, que ya está cerrado.

    El mes en curso no entra, igual que en precipitación y temperatura.
    """
    if hoy.month == 1:
        return hoy.year - 1, 12
    return hoy.year, hoy.month - 1


def es_preliminar(periodo: tuple[int, int], hoy: date) -> bool:
    return (periodo[0], periodo[1]) == (hoy.year, hoy.month)


def estado_mes(periodo: tuple[int, int], hoy: date) -> str:
    return "Preliminar" if es_preliminar(periodo, hoy) else "Cerrado"


def dias_del_mes(anio: int, mes: int, hoy: date | None = None) -> list[date]:
    """Días del mes que ya ocurrieron. No pide fechas futuras a Copernicus."""
    ultimo = calendar.monthrange(anio, mes)[1]
    if hoy is not None and (anio, mes) == (hoy.year, hoy.month):
        ultimo = min(ultimo, hoy.day)
    return [date(anio, mes, dia) for dia in range(1, ultimo + 1)]


def huecos_entre(dias: list[date]) -> int:
    if len(dias) < 2:
        return 0
    unicos = sorted(set(dias))
    return (unicos[-1] - unicos[0]).days + 1 - len(unicos)


# ---------------------------------------------------------------------------
# Cálculo (sin red y sin raster)
# ---------------------------------------------------------------------------
def porcentaje_swi(raw, calidad) -> np.ndarray:
    """Pasa el SWI crudo (0–200 = 0–100 %) a porcentaje y descarta mala calidad.

    Se tira el píxel si el valor crudo no está entre 0 y 200, si la calidad es
    0 o si la calidad pasa de 200. Es la misma regla del visor diario.
    """
    crudo = np.asarray(raw)
    bandera = np.asarray(calidad)
    if crudo.shape != bandera.shape:
        raise ValueError("SWI y calidad no tienen la misma forma.")
    crudo_f = crudo.astype(np.float64, copy=False)
    bandera_f = bandera.astype(np.float64, copy=False)
    valido = np.isfinite(crudo_f) & np.isfinite(bandera_f)
    valido &= (crudo_f >= 0.0) & (crudo_f <= 200.0)
    valido &= (bandera_f > 0.0) & (bandera_f <= 200.0)
    salida = np.full(crudo.shape, np.nan, dtype=np.float32)
    salida[valido] = (crudo_f[valido] * 0.5).astype(np.float32)
    return salida


def media_mensual(pila, min_dias: int = MIN_DIAS):
    """Media de los días y cuántos días válidos tuvo cada píxel.

    `pila` es (días, filas, columnas), con NaN donde el día no tiene dato.
    Con menos de `min_dias` el píxel queda sin mes.
    """
    arreglo = np.asarray(pila, dtype=np.float64)
    if arreglo.ndim != 3:
        raise ValueError("La pila mensual tiene que ser (días, filas, columnas).")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", RuntimeWarning)
        conteo = np.sum(np.isfinite(arreglo), axis=0)
        media = np.nanmean(arreglo, axis=0)
    media = media.astype(np.float32)
    media[conteo < min_dias] = np.nan
    return media, conteo.astype(np.int16)


def percentil_gaussiano(actual, referencias, min_anios: int = MIN_ANIOS):
    """Percentil gaussiano del visor: 50 * (1 + erf(z / √2)).

    Con menos de `min_anios` años finitos el píxel queda en NaN. Si la
    desviación es menor a 0,01 el visor fuerza z = 0 (percentil 50): se
    conserva esa regla para que el mes y el visor no se contradigan.
    """
    vigente = np.asarray(actual, dtype=np.float64)
    historia = np.asarray(referencias, dtype=np.float64)
    if historia.ndim == vigente.ndim:
        historia = historia.reshape((1, *vigente.shape))
    if historia.shape[0] == 0:
        vacio = np.full(vigente.shape, np.nan, dtype=np.float32)
        return vacio, np.zeros(vigente.shape, dtype=np.int16)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", RuntimeWarning)
        conteo = np.sum(np.isfinite(historia), axis=0)
        media = np.nanmean(historia, axis=0)
        desviacion = np.nanstd(historia, axis=0, ddof=1)
    usable = np.isfinite(desviacion) & (desviacion > 0.01)
    zeta = np.zeros(vigente.shape, dtype=np.float64)
    np.divide(vigente - media, desviacion, out=zeta, where=usable)
    percentil = 50.0 * (1.0 + np.vectorize(math.erf, otypes=[np.float64])(zeta / math.sqrt(2.0)))
    percentil = percentil.astype(np.float32)
    percentil[conteo < min_anios] = np.nan
    percentil[~np.isfinite(vigente)] = np.nan
    return percentil, conteo.astype(np.int16)


def clases_desde_percentil(percentil) -> np.ndarray:
    """Clases del visor. 255 es sin dato. El 30 exacto ya es humedad reducida."""
    valores = np.asarray(percentil, dtype=np.float64)
    clases = np.full(valores.shape, NODATA_CLASE, dtype=np.uint8)
    finito = np.isfinite(valores)
    clases[finito] = 0
    for umbral, codigo in ((30, 1), (20, 2), (10, 3), (5, 4), (2, 5), (1, 6)):
        clases[finito & (valores <= umbral)] = codigo
    return clases


def areas_pixel_ha(coeficientes, alto: int, ancho: int) -> np.ndarray:
    """Hectáreas de cada píxel. En grados, el área baja hacia los polos.

    Fórmula de longitud de grado (WGS84) por fila. El raster no puede venir
    rotado: SWI global está alineado al norte.
    """
    a, b, _c, d, e, f = coeficientes
    if abs(b) > 1e-8 or abs(d) > 1e-8:
        raise ValueError("El raster SWI debe estar alineado al norte, sin rotación.")
    lat = f + e * (np.arange(alto, dtype=np.float64) + 0.5)
    lat_rad = np.deg2rad(lat)
    metros_lat = (
        111_132.954
        - 559.822 * np.cos(2.0 * lat_rad)
        + 1.175 * np.cos(4.0 * lat_rad)
    )
    metros_lon = 111_412.84 * np.cos(lat_rad) - 93.5 * np.cos(3.0 * lat_rad)
    hectareas = (abs(a) * metros_lon) * (abs(e) * metros_lat) / 10_000.0
    return np.repeat(hectareas[:, None], ancho, axis=1)


def resumir_etiquetas(etiquetas, areas, swi, percentil, clases, conteo, n: int | None = None):
    """Hectáreas y promedios por unidad. La etiqueta 0 no es una unidad.

    Las etiquetas van de 1 a `n` sin saltos (así las deja la rasterización).
    El promedio de SWI y de percentil pesa por el área del píxel.
    """
    etiquetas = np.asarray(etiquetas)
    areas = np.asarray(areas, dtype=np.float64)
    swi = np.asarray(swi, dtype=np.float64)
    percentil = np.asarray(percentil, dtype=np.float64)
    clases = np.asarray(clases)
    conteo = np.asarray(conteo, dtype=np.float64)
    if n is None:
        n = int(etiquetas.max()) if etiquetas.size else 0
    planos = (
        etiquetas.ravel(),
        areas.ravel(),
        swi.ravel(),
        percentil.ravel(),
        clases.ravel(),
        conteo.ravel(),
    )
    return [_metricas_unidad(*[plano[planos[0] == i] for plano in planos[1:]]) for i in range(1, n + 1)]


def _metricas_unidad(areas, swi, percentil, clases, conteo) -> dict:
    if areas.size == 0:
        return _unidad_vacia()
    con_swi = np.isfinite(swi)
    con_percentil = np.isfinite(percentil)
    ha_swi = float(areas[con_swi].sum()) if con_swi.any() else 0.0
    ha_percentil = float(areas[con_percentil].sum()) if con_percentil.any() else 0.0
    swi_medio = float((areas[con_swi] * swi[con_swi]).sum() / ha_swi) if ha_swi else None
    percentil_medio = (
        float((areas[con_percentil] * percentil[con_percentil]).sum() / ha_percentil)
        if ha_percentil else None
    )
    dias = float((areas[con_swi] * conteo[con_swi]).sum() / ha_swi) if ha_swi else None
    tiene_clase = bool(np.any(clases != NODATA_CLASE)) and ha_percentil > 0
    ha_clase = None
    if tiene_clase:
        ha_clase = []
        for codigo in range(7):
            mascara = clases == codigo
            ha_clase.append(float(areas[mascara].sum()) if mascara.any() else 0.0)
    return {
        "ha_swi": ha_swi,
        "ha_percentil": ha_percentil,
        "swi": swi_medio,
        "percentil": percentil_medio,
        "dias": dias,
        "ha_estudiadas": ha_percentil if tiene_clase else ha_swi,
        "clases": ha_clase,
    }


def _unidad_vacia() -> dict:
    return {
        "ha_swi": 0.0,
        "ha_percentil": 0.0,
        "swi": None,
        "percentil": None,
        "dias": None,
        "ha_estudiadas": 0.0,
        "clases": None,
    }


def agregar_departamentos(filas: list[dict]) -> list[dict]:
    """Suma las hectáreas y pondera SWI y percentil con el área municipal."""
    grupos: dict[str, dict] = {}
    orden: list[str] = []
    for fila in filas:
        clave = fila["codigo_departamento"]
        grupo = grupos.get(clave)
        if grupo is None:
            orden.append(clave)
            grupo = {
                "codigo_departamento": clave,
                "departamento": fila["departamento"],
                "swi_num": 0.0, "swi_den": 0.0,
                "per_num": 0.0, "per_den": 0.0,
                "dias_num": 0.0, "dias_den": 0.0,
                "ha_swi": 0.0, "ha_percentil": 0.0, "ha_estudiadas": 0.0,
                "clases": [0.0] * 7,
                "tiene_clase": False,
                "estado": fila.get("estado"),
                "anios": fila.get("anios"),
            }
            grupos[clave] = grupo
        if fila.get("swi") is not None and fila.get("ha_swi"):
            grupo["swi_num"] += fila["swi"] * fila["ha_swi"]
            grupo["swi_den"] += fila["ha_swi"]
        if fila.get("percentil") is not None and fila.get("ha_percentil"):
            grupo["per_num"] += fila["percentil"] * fila["ha_percentil"]
            grupo["per_den"] += fila["ha_percentil"]
        if fila.get("dias") is not None and fila.get("ha_swi"):
            grupo["dias_num"] += fila["dias"] * fila["ha_swi"]
            grupo["dias_den"] += fila["ha_swi"]
        grupo["ha_swi"] += fila.get("ha_swi") or 0.0
        grupo["ha_percentil"] += fila.get("ha_percentil") or 0.0
        grupo["ha_estudiadas"] += fila.get("ha_estudiadas") or 0.0
        if fila.get("clases"):
            grupo["tiene_clase"] = True
            for codigo in range(7):
                grupo["clases"][codigo] += fila["clases"][codigo]
    salida = []
    for clave in orden:
        grupo = grupos[clave]
        salida.append({
            "codigo_departamento": grupo["codigo_departamento"],
            "departamento": grupo["departamento"],
            "swi": grupo["swi_num"] / grupo["swi_den"] if grupo["swi_den"] else None,
            "percentil": grupo["per_num"] / grupo["per_den"] if grupo["per_den"] else None,
            "dias": grupo["dias_num"] / grupo["dias_den"] if grupo["dias_den"] else None,
            "ha_swi": grupo["ha_swi"],
            "ha_percentil": grupo["ha_percentil"],
            "ha_estudiadas": grupo["ha_estudiadas"],
            "clases": grupo["clases"] if grupo["tiene_clase"] else None,
            "estado": grupo["estado"],
            "anios": grupo["anios"],
        })
    return salida


def _cruce(valor_a, valor_b, punto_a, punto_b, nivel: float):
    if valor_b == valor_a:
        t = 0.5
    else:
        t = (nivel - valor_a) / (valor_b - valor_a)
    if t < 0.0:
        t = 0.0
    elif t > 1.0:
        t = 1.0
    return (
        punto_a[0] + t * (punto_b[0] - punto_a[0]),
        punto_a[1] + t * (punto_b[1] - punto_a[1]),
    )


# Lados de la celda: 0 arriba, 1 derecha, 2 abajo, 3 izquierda.
# El índice suma TL=1, TR=2, BR=4, BL=8 cuando la esquina está en o sobre el nivel.
_LADOS = {
    1: ((3, 0),),
    2: ((0, 1),),
    3: ((3, 1),),
    4: ((1, 2),),
    6: ((0, 2),),
    7: ((3, 2),),
    8: ((2, 3),),
    9: ((0, 2),),
    11: ((1, 2),),
    12: ((1, 3),),
    13: ((0, 1),),
    14: ((0, 3),),
}


def segmentos_nivel(valores, nivel: float) -> list[tuple[tuple[float, float], tuple[float, float]]]:
    """Segmentos de una isolínea, en coordenadas de índice (columna, fila).

    El valor del arreglo está en el centro del píxel. Una celda con alguna
    esquina en NaN no se dibuja: así el borde con el mar no inventa una curva.
    En los empates 5 y 10 (dos esquinas opuestas) manda el promedio de las
    cuatro: si pasa el nivel, las dos zonas altas se unen por el centro.
    """
    grilla = np.asarray(valores, dtype=np.float64)
    filas, columnas = grilla.shape
    segmentos = []
    for fila in range(filas - 1):
        for columna in range(columnas - 1):
            tl = grilla[fila, columna]
            tr = grilla[fila, columna + 1]
            bl = grilla[fila + 1, columna]
            br = grilla[fila + 1, columna + 1]
            if not (math.isfinite(tl) and math.isfinite(tr) and math.isfinite(bl) and math.isfinite(br)):
                continue
            indice = (1 if tl >= nivel else 0) | (2 if tr >= nivel else 0)
            indice |= (4 if br >= nivel else 0) | (8 if bl >= nivel else 0)
            if indice in (0, 15):
                continue
            if indice == 5:
                pares = ((0, 1), (3, 2)) if (tl + tr + bl + br) / 4.0 >= nivel else ((3, 0), (1, 2))
            elif indice == 10:
                pares = ((0, 3), (1, 2)) if (tl + tr + bl + br) / 4.0 >= nivel else ((0, 1), (2, 3))
            else:
                pares = _LADOS[indice]
            ptl, ptr = (columna, fila), (columna + 1, fila)
            pbr, pbl = (columna + 1, fila + 1), (columna, fila + 1)
            bordes = {
                0: _cruce(tl, tr, ptl, ptr, nivel),
                1: _cruce(tr, br, ptr, pbr, nivel),
                2: _cruce(br, bl, pbr, pbl, nivel),
                3: _cruce(tl, bl, ptl, pbl, nivel),
            }
            for lado_a, lado_b in pares:
                segmentos.append((bordes[lado_a], bordes[lado_b]))
    return segmentos


def encadenar(segmentos) -> list[list[tuple[float, float]]]:
    """Une segmentos que se tocan en una sola polilínea, cerrada si es un anillo."""
    from collections import defaultdict

    aristas = []
    adyacencia = defaultdict(list)
    for inicio, fin in segmentos:
        clave_a = (round(inicio[0], 6), round(inicio[1], 6))
        clave_b = (round(fin[0], 6), round(fin[1], 6))
        if clave_a == clave_b:
            continue
        identificador = len(aristas)
        aristas.append((clave_a, clave_b))
        adyacencia[clave_a].append((clave_b, identificador))
        adyacencia[clave_b].append((clave_a, identificador))
    usadas: set[int] = set()
    cadenas = []
    for origen in sorted(adyacencia, key=lambda punto: len(adyacencia[punto])):
        for _vecino, identificador in adyacencia[origen]:
            if identificador in usadas:
                continue
            cadena = [origen]
            actual = origen
            arista = identificador
            while arista is not None and arista not in usadas:
                usadas.add(arista)
                extremo_a, extremo_b = aristas[arista]
                siguiente = extremo_b if extremo_a == actual else extremo_a
                cadena.append(siguiente)
                actual = siguiente
                arista = next(
                    (candidata for _punto, candidata in adyacencia[actual] if candidata not in usadas),
                    None,
                )
            if len(cadena) >= 2:
                cadenas.append(cadena)
    return cadenas


def centro_mapa(coeficientes, columna: float, fila: float) -> tuple[float, float]:
    """Índice de píxel (el entero es el centro) a longitud y latitud."""
    a, b, c, d, e, f = coeficientes
    return (
        a * (columna + 0.5) + b * (fila + 0.5) + c,
        d * (columna + 0.5) + e * (fila + 0.5) + f,
    )


def curvas_de_nivel(valores, niveles=NIVELES_CURVA, coeficientes=None) -> list[dict]:
    """Isolíneas de percentil. Sin coeficientes, los puntos quedan en índices."""
    salidas = []
    for nivel in niveles:
        for cadena in encadenar(segmentos_nivel(valores, float(nivel))):
            if coeficientes is None:
                puntos = [(float(columna), float(fila)) for columna, fila in cadena]
            else:
                puntos = [centro_mapa(coeficientes, columna, fila) for columna, fila in cadena]
            if len(puntos) >= 2:
                salidas.append({"nivel": float(nivel), "puntos": puntos})
    return salidas


# ---------------------------------------------------------------------------
# Rutas
# ---------------------------------------------------------------------------
def carpeta_diarios(base: Path) -> Path:
    return Path(base) / "tif sequia" / "diarios"


def carpeta_rasters(base: Path) -> Path:
    return Path(base) / "tif sequia" / "rasters_colombia"


def carpeta_producto(base: Path, producto: str) -> Path:
    """Un producto por carpeta, como tmax y tmin en temperatura."""
    return carpeta_rasters(base) / producto


def carpeta_resultados(base: Path) -> Path:
    return Path(base) / CARPETA_RESULTADOS


def carpeta_zonas(base: Path) -> Path:
    return carpeta_resultados(base) / CARPETA_SHAPEFILE


def ruta_dia(base: Path, dia: date, calidad: bool = False) -> Path:
    nombre = f"{'QFLAG040' if calidad else 'SWI040'}_{dia:%Y%m%d}.tif"
    return carpeta_diarios(base) / f"{dia.year}" / nombre


def ruta_media(base: Path, periodo: tuple[int, int]) -> Path:
    return carpeta_producto(base, "swi040") / f"SWI040_{periodo[0]}_{periodo[1]:02d}.tif"


def ruta_percentil(base: Path, periodo: tuple[int, int]) -> Path:
    return carpeta_producto(base, "percentil") / f"SWI040_percentil_{periodo[0]}_{periodo[1]:02d}.tif"


def ruta_clases(base: Path, periodo: tuple[int, int]) -> Path:
    return carpeta_producto(base, "clases") / f"SWI040_clases_{periodo[0]}_{periodo[1]:02d}.tif"


def ruta_dias(base: Path, periodo: tuple[int, int]) -> Path:
    return carpeta_producto(base, "dias") / f"SWI040_dias_{periodo[0]}_{periodo[1]:02d}.tif"


def ruta_excel(base: Path, nivel: str) -> Path:
    carpeta, nombre = NIVELES[nivel]
    return carpeta_resultados(base) / carpeta / nombre


def _ruta_estado(base: Path) -> Path:
    return carpeta_resultados(base) / "_estado.json"


def leer_estado_excel(base: Path) -> dict:
    try:
        return json.loads(_ruta_estado(base).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def guardar_estado_excel(base: Path, nivel: str, hasta: tuple[int, int], archivo: Path) -> None:
    """Mismo _estado.json de clima_mensual.py; solo toca la clave «sequia»."""
    estado_excel = leer_estado_excel(base)
    estado_excel.setdefault(CLAVE_ESTADO, {})[nivel] = {
        "hasta": etiqueta_mes(hasta),
        "actualizado": datetime.now().isoformat(timespec="seconds"),
        "archivo": str(archivo),
    }
    ruta = _ruta_estado(base)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(json.dumps(estado_excel, ensure_ascii=False, indent=2), encoding="utf-8")


def listar_dias_locales(base: Path) -> list[date]:
    carpeta = carpeta_diarios(base)
    if not carpeta.is_dir():
        return []
    dias = []
    for ruta in carpeta.glob("*/SWI040_*.tif"):
        coincidencia = _DIA_LOCAL.fullmatch(ruta.name)
        if coincidencia:
            dias.append(datetime.strptime(coincidencia.group(1), "%Y%m%d").date())
    return sorted(set(dias))


def listar_meses_raster(base: Path) -> list[tuple[int, int]]:
    carpeta = carpeta_producto(base, "swi040")
    if not carpeta.is_dir():
        return []
    meses = []
    for ruta in carpeta.glob("SWI040_????_??.tif"):
        coincidencia = _MES_RASTER.fullmatch(ruta.name)
        if coincidencia:
            meses.append((int(coincidencia.group(1)), int(coincidencia.group(2))))
    return sorted(set(meses))


def _mas_nuevo(rutas) -> float:
    return max(ruta.stat().st_mtime for ruta in rutas)


def _desactualizado(producto: Path, insumos) -> bool:
    if not producto.is_file() or not insumos:
        return True
    return _mas_nuevo(insumos) > producto.stat().st_mtime + 1e-3


# ---------------------------------------------------------------------------
# Raster
# ---------------------------------------------------------------------------
def _perfil_salida(forma, transform, crs, dtype: str, nodata):
    alto, ancho = forma
    perfil = {
        "driver": "GTiff",
        "height": int(alto),
        "width": int(ancho),
        "count": 1,
        "dtype": dtype,
        "crs": crs,
        "transform": transform,
        "nodata": nodata,
        "compress": "deflate",
        "predictor": 3 if dtype.startswith("float") else 2,
    }
    if alto >= 16 and ancho >= 16:
        perfil["tiled"] = True
        perfil["blockxsize"] = 256 if ancho >= 256 else 16
        perfil["blockysize"] = 256 if alto >= 256 else 16
    return perfil


def _escribir_tif(destino: Path, arreglo, perfil: dict, descripcion: str, etiquetas: dict | None = None) -> None:
    import rasterio

    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    temporal = destino.with_name(destino.name + ".tmp")
    try:
        with rasterio.open(temporal, "w", **perfil) as salida:
            salida.write(np.asarray(arreglo), 1)
            salida.set_band_description(1, descripcion)
            if etiquetas:
                salida.update_tags(**{clave: str(valor) for clave, valor in etiquetas.items()})
        os.replace(temporal, destino)
    except Exception:
        if temporal.exists():
            try:
                temporal.unlink()
            except OSError:
                pass
        raise


def leer_porcentaje(ruta: Path):
    """Lee un SWI ya pasado a porcentaje. El nodata vuelve como NaN."""
    import rasterio

    with rasterio.open(ruta) as fuente:
        datos = fuente.read(1).astype(np.float32)
        nodata = fuente.nodata
        transform = fuente.transform
        perfil = fuente.profile.copy()
        etiquetas = fuente.tags()
    if nodata is not None:
        datos[np.isclose(datos, nodata)] = np.nan
    datos[~np.isfinite(datos)] = np.nan
    return datos, transform, perfil, etiquetas


def apilar_dias(rutas):
    """Media y conteo a partir de los GeoTIFF diarios ya recortados."""
    pilas = []
    transform = perfil = None
    forma = None
    for ruta in rutas:
        datos, transform_i, perfil_i, _etiquetas = leer_porcentaje(ruta)
        if transform is None:
            transform, perfil, forma = transform_i, perfil_i, datos.shape
        # Copernicus mueve el origen en el undécimo decimal entre días (2007-01):
        # es la misma malla, así que se compara con tolerancia y no exacto.
        elif datos.shape != forma or not transform_i.almost_equals(transform, precision=1e-6):
            raise ValueError(
                f"{Path(ruta).name} no tiene la misma malla que el resto del mes. "
                "Borre ese día y vuelva a actualizar para recortarlo de nuevo."
            )
        pilas.append(datos)
    media, conteo = media_mensual(np.stack(pilas, axis=0), MIN_DIAS)
    return media, conteo, transform, perfil


def guardar_recorte_diario(ruta_cruda_swi, ruta_cruda_calidad, destino_swi, destino_calidad, bbox) -> None:
    """Recorta el GeoTIFF global al rectángulo de Colombia y lo deja en porcentaje."""
    import rasterio

    from recorte_colombia import _ventana_recorte

    with rasterio.open(ruta_cruda_swi) as fuente:
        ventana = _ventana_recorte(fuente, bbox)
        if int(ventana.width) == 0 or int(ventana.height) == 0:
            raise ValueError(f"{Path(ruta_cruda_swi).name} no cruza el área de Colombia.")
        crudo = fuente.read(1, window=ventana)
        transform = fuente.window_transform(ventana)
        crs = fuente.crs
    with rasterio.open(ruta_cruda_calidad) as fuente:
        calidad = fuente.read(1, window=ventana)
    if calidad.shape != crudo.shape:
        raise ValueError("SWI y QFLAG no cubren la misma ventana de Colombia.")
    porcentaje = porcentaje_swi(crudo, calidad)
    perfil = _perfil_salida(porcentaje.shape, transform, crs, "float32", NODATA)
    swi = np.where(np.isfinite(porcentaje), porcentaje, NODATA).astype(np.float32)
    bandera = np.full(calidad.shape, NODATA, dtype=np.float32)
    validos = np.isfinite(porcentaje)
    bandera[validos] = calidad[validos].astype(np.float32) * np.float32(0.5)
    _escribir_tif(destino_swi, swi, perfil, "SWI040 diario (%)")
    _escribir_tif(destino_calidad, bandera, perfil, "QFLAG040 diario (%)")


_COLOMBIA_CACHE = None


def _geometria_colombia():
    import geopandas as gpd
    from shapely.ops import unary_union

    global _COLOMBIA_CACHE
    if _COLOMBIA_CACHE is not None:
        return _COLOMBIA_CACHE
    if not RUTA_COLOMBIA.is_file():
        raise FileNotFoundError(f"No está el contorno de Colombia: {RUTA_COLOMBIA}")
    capa = gpd.read_file(RUTA_COLOMBIA)
    if capa.crs is not None and capa.crs.to_epsg() != 4326:
        capa = capa.to_crs(4326)
    geometria = unary_union(capa.geometry.values)
    if not geometria.is_valid:
        geometria = geometria.buffer(0)
    _COLOMBIA_CACHE = geometria
    return geometria


def _fuera_de_colombia(forma, transform) -> np.ndarray:
    from rasterio.features import geometry_mask

    return geometry_mask(
        [_geometria_colombia()],
        out_shape=forma,
        transform=transform,
        invert=False,
        all_touched=False,
    )


def _aplicar_nan(arreglo, fuera: np.ndarray) -> np.ndarray:
    salida = np.array(arreglo, dtype=np.float32, copy=True)
    salida[fuera] = np.nan
    return salida


def escribir_mes(base: Path, periodo: tuple[int, int], media, conteo, transform, perfil_base, hoy: date) -> None:
    """Guarda la media enmascarada al polígono de Colombia y el conteo de días."""
    fuera = _fuera_de_colombia(media.shape, transform)
    media_colombia = _aplicar_nan(media, fuera)
    conteo_colombia = np.array(conteo, dtype=np.int16, copy=True)
    conteo_colombia[fuera] = 0
    crs = perfil_base.get("crs")
    perfil = _perfil_salida(media.shape, transform, crs, "float32", NODATA)
    arreglo = np.where(np.isfinite(media_colombia), media_colombia, NODATA).astype(np.float32)
    etiquetas = {
        "producto": "SWI040",
        "periodo": etiqueta_mes(periodo),
        "estado": estado_mes(periodo, hoy),
        "min_dias": MIN_DIAS,
        "fuente": "Copernicus CLMS SWI 12.5 km",
    }
    _escribir_tif(
        ruta_media(base, periodo), arreglo, perfil,
        f"SWI040 media {etiqueta_mes(periodo)} (%)", etiquetas,
    )
    perfil_dias = _perfil_salida(conteo_colombia.shape, transform, crs, "int16", -1)
    _escribir_tif(
        ruta_dias(base, periodo), conteo_colombia, perfil_dias,
        f"Días válidos {etiqueta_mes(periodo)}", etiquetas,
    )


def referencias_del_mes(base: Path, anio: int, mes: int) -> list[Path]:
    """Medias del mismo mes calendario, de 2007 al año anterior."""
    rutas = []
    for previo in range(ANIO_INICIO, anio):
        ruta = ruta_media(base, (previo, mes))
        if ruta.is_file():
            rutas.append(ruta)
    return rutas


def escribir_percentil(base: Path, periodo: tuple[int, int], hoy: date) -> bool:
    """Percentil, clases y nada si todavía no hay 10 años de ese mes.

    Devuelve True cuando dejó un percentil escrito.
    """
    anio, mes = periodo
    actual_ruta = ruta_media(base, periodo)
    referencias = referencias_del_mes(base, anio, mes)
    if not actual_ruta.is_file():
        return False
    insumos = [actual_ruta, *referencias]
    if not _desactualizado(ruta_percentil(base, periodo), insumos) and ruta_clases(base, periodo).is_file():
        return True
    if len(referencias) < MIN_ANIOS:
        log(
            f"   {etiqueta_mes(periodo)}: hay media, todavía sin percentil "
            f"({len(referencias)} años de referencia; hacen falta {MIN_ANIOS})."
        )
        return False
    actual, transform, perfil, _etiquetas = leer_porcentaje(actual_ruta)
    historia = [leer_porcentaje(ruta)[0] for ruta in referencias]
    for capa in historia:
        if capa.shape != actual.shape:
            raise ValueError(
                f"La media de {etiqueta_mes(periodo)} no coincide en tamaño con un año de referencia."
            )
    percentil, conteo_anios = percentil_gaussiano(actual, np.stack(historia, axis=0), MIN_ANIOS)
    clases = clases_desde_percentil(percentil)
    crs = perfil.get("crs")
    perfil_float = _perfil_salida(percentil.shape, transform, crs, "float32", NODATA)
    arreglo = np.where(np.isfinite(percentil), percentil, NODATA).astype(np.float32)
    anios = int(np.max(conteo_anios)) if conteo_anios.size else 0
    etiquetas = {
        "producto": "SWI040 percentil",
        "periodo": etiqueta_mes(periodo),
        "estado": estado_mes(periodo, hoy),
        "anios_referencia": anios,
        "metodo": "gaussiano, mismo mes calendario, sin el anio en curso",
    }
    _escribir_tif(
        ruta_percentil(base, periodo), arreglo, perfil_float,
        f"Percentil SWI040 {etiqueta_mes(periodo)}", etiquetas,
    )
    perfil_clase = _perfil_salida(clases.shape, transform, crs, "uint8", NODATA_CLASE)
    _escribir_tif(
        ruta_clases(base, periodo), clases, perfil_clase,
        f"Clases de sequía {etiqueta_mes(periodo)}",
        {**etiquetas, "clases": "0 >30; 1 20-30; 2 10-20; 3 5-10; 4 2-5; 5 1-2; 6 <=1; 255 sin dato"},
    )
    return True


MARCA_ZONAS = "suavizado_visor"


def _chaikin(anillo, rondas: int = 3, limite: int = 6000):
    """Redondea un anillo. Es el mismo Chaikin del shapefile suavizado del visor.

    La escalera de la cuadrícula pasa a una curva. El borde sigue siendo nítido:
    no se difumina la clase, solo se le quitan los dientes.
    """
    puntos = np.asarray(anillo, dtype=np.float64)
    if len(puntos) > 1 and np.allclose(puntos[0], puntos[-1]):
        puntos = puntos[:-1]
    if len(puntos) < 4:
        return anillo
    for _ in range(rondas):
        if len(puntos) * 2 > limite:
            break
        siguiente = np.roll(puntos, -1, axis=0)
        cuarto = 0.75 * puntos + 0.25 * siguiente
        tres_cuartos = 0.25 * puntos + 0.75 * siguiente
        puntos = np.empty((len(puntos) * 2, 2), dtype=np.float64)
        puntos[0::2] = cuarto
        puntos[1::2] = tres_cuartos
    return np.vstack([puntos, puntos[:1]]).tolist()


def _suavizar_contorno(geom, paso: float):
    """Quita los dientes de un polígono rasterizado, igual que el visor."""
    from shapely.geometry import MultiPolygon, Polygon
    from shapely.ops import unary_union
    from shapely.validation import make_valid

    simplificada = geom.simplify(paso * 1.5, preserve_topology=True)
    if simplificada.is_empty:
        return geom
    partes = simplificada.geoms if simplificada.geom_type == "MultiPolygon" else [simplificada]
    redondeadas = []
    for parte in partes:
        if parte.is_empty or parte.geom_type != "Polygon":
            continue
        exterior = _chaikin(list(parte.exterior.coords))
        interiores = [
            _chaikin(list(anillo.coords))
            for anillo in parte.interiors
            if len(anillo.coords) >= 5
        ]
        try:
            candidata = Polygon(exterior, interiores)
        except (ValueError, TypeError):
            continue
        if not candidata.is_valid:
            candidata = make_valid(candidata)
        if candidata.is_empty:
            continue
        if candidata.geom_type == "Polygon":
            redondeadas.append(candidata)
        elif candidata.geom_type == "MultiPolygon":
            redondeadas.extend(pieza for pieza in candidata.geoms if pieza.geom_type == "Polygon")
        elif candidata.geom_type == "GeometryCollection":
            for pieza in candidata.geoms:
                if pieza.geom_type == "Polygon":
                    redondeadas.append(pieza)
                elif pieza.geom_type == "MultiPolygon":
                    redondeadas.extend(sub for sub in pieza.geoms if sub.geom_type == "Polygon")
    if not redondeadas:
        return simplificada
    if len(redondeadas) == 1:
        resultado = redondeadas[0]
    else:
        resultado = MultiPolygon(redondeadas)
    if resultado.is_empty or not resultado.is_valid:
        resultado = unary_union(redondeadas)
    return resultado


def _categorias_suavizadas(valores, transform):
    """Rejilla fina del visor: gaussiano leve, zoom ×8 y los seis umbrales.

    El paso de la curva es un octavo del píxel de 0,1°. Los huecos interiores
    de hasta 12 celdas se cierran; el mar, que toca el borde, se queda vacío.
    """
    from affine import Affine
    from scipy.ndimage import (
        binary_fill_holes,
        distance_transform_edt,
        gaussian_filter,
        label,
        zoom,
    )

    valores = np.asarray(valores, dtype=np.float32)
    validos = np.isfinite(valores)
    if not validos.any():
        return np.zeros(valores.shape, dtype=np.uint8), transform, abs(float(transform.a))
    indices = distance_transform_edt(~validos, return_distances=False, return_indices=True)
    relleno = valores[tuple(indices)]
    dibujables = validos
    huecos = binary_fill_holes(validos) & ~validos
    if huecos.any():
        marcas, encontrados = label(huecos)
        if encontrados:
            tamanos = np.bincount(marcas.ravel())
            pequenos = np.isin(marcas, np.flatnonzero(tamanos <= 12)) & huecos
            dibujables = validos | pequenos
    continuo = gaussian_filter(relleno, sigma=0.75, mode="nearest")
    factor = 8
    detallado = zoom(continuo, factor, order=3, mode="nearest", prefilter=True)
    detalle_valido = zoom(dibujables.astype(np.uint8), factor, order=1) > 0.5
    categorias = np.zeros(detallado.shape, dtype=np.uint8)
    for umbral, codigo in ((30, 1), (20, 2), (10, 3), (5, 4), (2, 5), (1, 6)):
        categorias[(detallado <= umbral) & detalle_valido] = codigo
    fino = transform * Affine.scale(1 / factor, 1 / factor)
    return categorias, fino, abs(float(transform.a)) / factor


def _solo_poligonos(figura):
    from shapely.ops import unary_union

    if figura is None or figura.is_empty:
        return None
    if figura.geom_type in ("Polygon", "MultiPolygon"):
        return figura
    if figura.geom_type == "GeometryCollection":
        partes = [
            parte for parte in figura.geoms
            if parte.geom_type in ("Polygon", "MultiPolygon")
        ]
        return unary_union(partes) if partes else None
    return None


def _zonas_vigentes(carpeta: Path, insumos: list[Path]) -> bool:
    """El mes ya tiene el suavizado del visor y no es más viejo que el percentil."""
    marca = carpeta / "zonas_sequia.metodo"
    geojson = carpeta / "zonas_sequia.geojson"
    if not marca.is_file() or not geojson.is_file():
        return False
    if marca.read_text(encoding="utf-8").strip() != MARCA_ZONAS:
        return False
    momento = marca.stat().st_mtime
    return all(momento + 1 >= ruta.stat().st_mtime for ruta in insumos)


def escribir_zonas_mes(base: Path, periodo: tuple[int, int], hoy: date) -> Path | None:
    """Polígonos suavizados de las clases 1 a 6, como el shapefile del visor.

    Sale del percentil continuo, no del ráster de clases: así el borde deja de
    ser la escalera del píxel. Las hectáreas del Excel no usan esta geometría.
    """
    from rasterio.features import shapes as formas_raster
    from shapely.geometry import shape
    from shapely.validation import make_valid

    ruta_perc = ruta_percentil(base, periodo)
    if not ruta_perc.is_file():
        return None
    carpeta = carpeta_zonas(base) / etiqueta_mes(periodo)
    if _zonas_vigentes(carpeta, [ruta_perc]):
        return carpeta
    valores, transform, _perfil, _etiquetas = leer_porcentaje(ruta_perc)
    categorias, transform_fino, paso = _categorias_suavizadas(valores, transform)
    colombia = _geometria_colombia()
    estado = estado_mes(periodo, hoy)
    periodo_texto = etiqueta_mes(periodo)

    poligonos = []
    mascara = (categorias >= 1) & (categorias <= 6)
    for geometria, valor in formas_raster(categorias, mask=mascara, transform=transform_fino):
        figura = _suavizar_contorno(shape(geometria), paso)
        if figura.is_empty:
            continue
        figura = _solo_poligonos(make_valid(figura).intersection(colombia))
        if figura is None or figura.is_empty:
            continue
        codigo = int(valor)
        poligonos.append({
            "geometry": figura,
            "CLASE": codigo,
            "CATEGORIA": ETIQUETAS_CLASE[codigo],
            "PERIODO": periodo_texto,
            "BANDA": "SWI040",
            "ESTADO": estado,
        })

    carpeta.mkdir(parents=True, exist_ok=True)
    _guardar_vector(carpeta / "zonas_sequia.geojson", poligonos)
    _guardar_shapefile(carpeta / "zonas_sequia.shp", poligonos)
    (carpeta / "zonas_sequia.metodo").write_text(MARCA_ZONAS + "\n", encoding="utf-8")
    log(f"   Zonas {periodo_texto}: {len(poligonos)} polígonos suavizados.")
    return carpeta


def _guardar_vector(destino: Path, registros: list[dict]) -> None:
    """GeoJSON. Una colección vacía queda escrita para que el mes no parezca a medias."""
    import json as _json
    from shapely.geometry import mapping

    caracteristicas = []
    for registro in registros:
        geometria = registro["geometry"]
        if geometria is None or geometria.is_empty:
            continue
        propiedades = {clave: valor for clave, valor in registro.items() if clave != "geometry"}
        caracteristicas.append({
            "type": "Feature",
            "geometry": mapping(geometria),
            "properties": propiedades,
        })
    destino.write_text(
        _json.dumps(
            {"type": "FeatureCollection", "features": caracteristicas},
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )


def _guardar_shapefile(destino: Path, registros: list[dict]) -> None:
    import geopandas as gpd

    if not registros:
        # Un shapefile sin geometrías no se puede escribir; el GeoJSON vacío alcanza.
        return
    capa = gpd.GeoDataFrame(registros, geometry="geometry", crs="EPSG:4326")
    if destino.exists():
        for sufijo in (".shp", ".shx", ".dbf", ".prj", ".cpg"):
            candidato = destino.with_suffix(sufijo)
            if candidato.exists():
                try:
                    candidato.unlink()
                except OSError:
                    pass
    capa.to_file(destino, driver="ESRI Shapefile", encoding="UTF-8")


def refrescar_ultimo(base: Path) -> None:
    carpetas = []
    raiz = carpeta_zonas(base)
    if not raiz.is_dir():
        return
    for entrada in raiz.iterdir():
        if entrada.is_dir() and re.fullmatch(r"\d{4}-\d{2}", entrada.name):
            carpetas.append(entrada)
    if not carpetas:
        return
    origen = sorted(carpetas)[-1]
    destino = raiz / "ultimo"
    temporal = raiz / "ultimo_nuevo"
    if temporal.exists():
        shutil.rmtree(temporal, ignore_errors=True)
    shutil.copytree(origen, temporal)
    respaldo = raiz / "ultimo_anterior"
    try:
        if destino.exists():
            if respaldo.exists():
                shutil.rmtree(respaldo, ignore_errors=True)
            os.replace(destino, respaldo)
        os.replace(temporal, destino)
        if respaldo.exists():
            shutil.rmtree(respaldo, ignore_errors=True)
        log(f"   Zonas de referencia (ultimo): {origen.name}")
    except OSError as exc:
        log(f"   ⚠ No se pudo reemplazar zonas/ultimo ({exc}). El mes quedó en {origen.name}.")


# ---------------------------------------------------------------------------
# Zonal y Excel
# ---------------------------------------------------------------------------
def _codigo_texto(valor, ancho: int) -> str:
    texto = str(valor).strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    if texto.isdigit():
        return texto.zfill(ancho)
    return texto


def cargar_municipios():
    import geopandas as gpd

    if not RUTA_MUNICIPIOS.is_file():
        raise FileNotFoundError(f"No está la capa de municipios DANE: {RUTA_MUNICIPIOS}")
    capa = gpd.read_file(
        RUTA_MUNICIPIOS,
        columns=["dpto_ccdgo", "dpto_cnmbr", "mpio_cdpmp", "mpio_cnmbr", "geometry"],
    )
    if capa.crs is not None and capa.crs.to_epsg() != 4326:
        capa = capa.to_crs(4326)
    if not capa.geometry.is_valid.all():
        capa["geometry"] = capa.geometry.buffer(0)
    return capa.sort_values("mpio_cdpmp").reset_index(drop=True)


class ZonasMunicipio:
    """Centros de píxel por municipio, con rescate de los que no cubren un centro.

    Es la misma regla que el Excel de clima: el píxel entra si su centro cae
    en el municipio; si el municipio es más chico que el píxel, entran todos
    los píxeles que toca. En ese rescate un píxel puede contarse en más de un
    municipio. El área es la del píxel, no el AREA_HA oficial del marco DANE.
    """

    def __init__(self, capa, transform, forma):
        from rasterio import features

        self.capa = capa
        self.transform = transform
        self.forma = forma
        self.n = len(capa)
        self.geometrias = list(capa.geometry)
        etiquetas = features.rasterize(
            ((geometria, indice + 1) for indice, geometria in enumerate(self.geometrias)),
            out_shape=forma,
            transform=transform,
            fill=0,
            all_touched=False,
            dtype="int32",
        )
        self.etiquetas = etiquetas
        self.areas = areas_pixel_ha(tuple(transform)[:6], forma[0], forma[1])
        self._tocados: dict[int, np.ndarray] = {}

    def _pixeles_tocados(self, indice: int) -> np.ndarray:
        if indice not in self._tocados:
            from rasterio import features

            mascara = features.rasterize(
                [(self.geometrias[indice], 1)],
                out_shape=self.forma,
                transform=self.transform,
                fill=0,
                all_touched=True,
                dtype="uint8",
            )
            self._tocados[indice] = np.flatnonzero(mascara.ravel())
        return self._tocados[indice]

    def filas(self, swi, percentil, clases, conteo, estado: str, anios) -> list[dict]:
        metricas = resumir_etiquetas(
            self.etiquetas, self.areas, swi, percentil, clases, conteo, n=self.n
        )
        swi_p = np.asarray(swi, dtype=np.float64).ravel()
        per_p = np.asarray(percentil, dtype=np.float64).ravel()
        clase_p = np.asarray(clases).ravel()
        conteo_p = np.asarray(conteo, dtype=np.float64).ravel()
        areas_p = self.areas.ravel()
        filas = []
        for indice, metrica in enumerate(metricas):
            # Municipio más chico que el píxel: ningún centro cayó adentro.
            # Se usan los píxeles que toca, sin quitarlos del municipio vecino.
            if metrica["ha_swi"] == 0.0 and metrica["ha_percentil"] == 0.0:
                pixeles = self._pixeles_tocados(indice)
                if pixeles.size:
                    metrica = _metricas_unidad(
                        areas_p[pixeles], swi_p[pixeles], per_p[pixeles],
                        clase_p[pixeles], conteo_p[pixeles],
                    )
            registro = self.capa.iloc[indice]
            metrica = dict(metrica)
            metrica.update({
                "codigo_departamento": _codigo_texto(registro["dpto_ccdgo"], 2),
                "departamento": str(registro["dpto_cnmbr"]),
                "codigo_municipio": _codigo_texto(registro["mpio_cdpmp"], 5),
                "municipio": str(registro["mpio_cnmbr"]),
                "estado": estado,
                "anios": anios,
            })
            filas.append(metrica)
        return filas


def _leer_bandas_mes(base: Path, periodo: tuple[int, int]):
    """SWI, percentil, clases y días de un mes. El percentil puede no existir."""
    swi, transform, perfil, _etiquetas = leer_porcentaje(ruta_media(base, periodo))
    ruta_perc = ruta_percentil(base, periodo)
    if ruta_perc.is_file():
        percentil, _transform, _perfil, etiquetas = leer_porcentaje(ruta_perc)
        anios = etiquetas.get("anios_referencia")
        try:
            anios = int(anios) if anios not in (None, "") else None
        except ValueError:
            anios = None
    else:
        percentil = np.full(swi.shape, np.nan, dtype=np.float32)
        anios = None
    ruta_clase = ruta_clases(base, periodo)
    if ruta_clase.is_file():
        import rasterio

        with rasterio.open(ruta_clase) as fuente:
            clases = fuente.read(1)
    else:
        clases = np.full(swi.shape, NODATA_CLASE, dtype=np.uint8)
    ruta_conteo = ruta_dias(base, periodo)
    if ruta_conteo.is_file():
        import rasterio

        with rasterio.open(ruta_conteo) as fuente:
            conteo = fuente.read(1).astype(np.float32)
            if fuente.nodata is not None:
                conteo[np.isclose(conteo, fuente.nodata)] = np.nan
    else:
        conteo = np.full(swi.shape, np.nan, dtype=np.float32)
    return swi, percentil, clases, conteo, transform, anios


def matriz_serie(filas_por_mes: list[list[dict]], campo: str) -> np.ndarray:
    if not filas_por_mes:
        return np.zeros((0, 0), dtype=np.float64)
    filas = len(filas_por_mes[0])
    columnas = len(filas_por_mes)
    matriz = np.full((filas, columnas), np.nan, dtype=np.float64)
    for columna, filas_mes in enumerate(filas_por_mes):
        for fila, registro in enumerate(filas_mes):
            valor = registro.get(campo)
            if valor is not None:
                matriz[fila, columna] = valor
    return matriz


def _letra_columna(indice: int) -> str:
    letras = ""
    numero = indice + 1
    while numero:
        numero, resto = divmod(numero - 1, 26)
        letras = chr(65 + resto) + letras
    return letras


def _columnas_ultimo(nivel: str) -> list[tuple[str, str]]:
    identificacion = [
        ("codigo_departamento", "Código departamento"),
        ("departamento", "Departamento"),
    ]
    if nivel == "municipio":
        identificacion += [
            ("codigo_municipio", "Código municipio"),
            ("municipio", "Municipio"),
        ]
    identificacion += [
        ("swi", "SWI040 (%)"),
        ("percentil", "Percentil"),
        ("dias", "Días válidos"),
        ("estado", "Estado del mes"),
        ("anios", "Años de referencia"),
        ("ha_estudiadas", "ha estudiadas"),
        ("ha_0", "ha sin sequía"),
        ("ha_1", "ha humedad reducida"),
        ("ha_2", "ha sequía leve"),
        ("ha_3", "ha sequía moderada"),
        ("ha_4", "ha sequía severa"),
        ("ha_5", "ha sequía extrema"),
        ("ha_6", "ha sequía excepcional"),
        ("ha_sequia", "ha en sequía"),
        ("ha_severa", "ha severa o mayor"),
    ]
    return identificacion


def escribir_libro(ruta: Path, nivel: str, ultimo: list[dict], serie_swi, serie_percentil, periodos, metadatos: dict) -> None:
    import xlsxwriter

    ruta.parent.mkdir(parents=True, exist_ok=True)
    libro = xlsxwriter.Workbook(str(ruta))
    encabezado = libro.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": "#004884",
        "text_wrap": True, "valign": "vcenter", "border": 1, "border_color": "#D8DFE5",
    })
    numero = libro.add_format({"num_format": "0.00"})
    hectarea = libro.add_format({"num_format": "#,##0.0"})
    dias = libro.add_format({"num_format": "0.0"})
    entero = libro.add_format({"num_format": "0"})
    texto = libro.add_format({"num_format": "@"})
    titulo = libro.add_format({"bold": True, "font_size": 14, "font_color": "#004884"})
    campo = libro.add_format({"bold": True, "valign": "top"})
    parrafo = libro.add_format({"text_wrap": True, "valign": "top"})
    formula_ha = libro.add_format({"num_format": "#,##0.0"})

    columnas = _columnas_ultimo(nivel)
    hoja = libro.add_worksheet("Último mes")
    hoja.write_row(0, 0, [titulo_col for _clave, titulo_col in columnas], encabezado)
    hoja.set_row(0, 32)
    hoja.freeze_panes(1, 2 if nivel == "departamento" else 4)
    indices = {clave: posicion for posicion, (clave, _titulo) in enumerate(columnas)}
    for posicion, (clave, _titulo) in enumerate(columnas):
        ancho = 18 if clave.startswith("ha_") or clave in ("departamento", "municipio") else 16
        if clave.startswith("codigo"):
            ancho = 22
        hoja.set_column(posicion, posicion, ancho)

    def formula(fila_excel: int, claves: tuple[str, ...]) -> str:
        return "=" + "+".join(f"{_letra_columna(indices[clave])}{fila_excel}" for clave in claves)

    for i, registro in enumerate(ultimo):
        fila_excel = i + 2
        clases = registro.get("clases")
        valores = {
            "codigo_departamento": registro.get("codigo_departamento", ""),
            "departamento": registro.get("departamento", ""),
            "codigo_municipio": registro.get("codigo_municipio", ""),
            "municipio": registro.get("municipio", ""),
            "swi": registro.get("swi"),
            "percentil": registro.get("percentil"),
            "dias": registro.get("dias"),
            "estado": registro.get("estado") or "",
            "anios": registro.get("anios"),
            "ha_estudiadas": registro.get("ha_estudiadas"),
        }
        if clases is not None:
            for codigo in range(7):
                valores[f"ha_{codigo}"] = clases[codigo]
        for posicion, (clave, _titulo) in enumerate(columnas):
            if clave == "ha_sequia":
                if clases is not None:
                    hoja.write_formula(i + 1, posicion, formula(fila_excel, tuple(f"ha_{c}" for c in CLASES_SEQUIA)), formula_ha)
                continue
            if clave == "ha_severa":
                if clases is not None:
                    hoja.write_formula(i + 1, posicion, formula(fila_excel, tuple(f"ha_{c}" for c in CLASES_SEVERAS)), formula_ha)
                continue
            valor = valores.get(clave)
            if valor is None or (isinstance(valor, float) and not math.isfinite(valor)):
                continue
            if clave.startswith("codigo"):
                hoja.write_string(i + 1, posicion, str(valor), texto)
            elif clave in ("swi", "percentil"):
                hoja.write_number(i + 1, posicion, float(valor), numero)
            elif clave == "dias":
                hoja.write_number(i + 1, posicion, float(valor), dias)
            elif clave == "anios":
                hoja.write_number(i + 1, posicion, int(valor), entero)
            elif clave.startswith("ha_"):
                hoja.write_number(i + 1, posicion, float(valor), hectarea)
            else:
                hoja.write(i + 1, posicion, valor)
    if ultimo:
        hoja.autofilter(0, 0, len(ultimo), len(columnas) - 1)
        hoja.conditional_format(
            1, indices["percentil"], len(ultimo), indices["percentil"],
            {
                "type": "3_color_scale",
                "min_type": "num", "min_value": 0, "min_color": "#A80521",
                "mid_type": "num", "mid_value": 30, "mid_color": "#F4E4C4",
                "max_type": "num", "max_value": 50, "max_color": "#1E7B4D",
            },
        )

    identificacion = [("codigo_departamento", "Código departamento"), ("departamento", "Departamento")]
    if nivel == "municipio":
        identificacion += [("codigo_municipio", "Código municipio"), ("municipio", "Municipio")]
    _escribir_serie(libro, "Serie SWI", identificacion, ultimo, serie_swi, periodos, encabezado, numero, texto)
    _escribir_serie(
        libro, "Serie percentil", identificacion, ultimo, serie_percentil, periodos, encabezado, numero, texto
    )
    _escribir_leame(libro, nivel, periodos, metadatos, titulo, campo, parrafo)
    libro.close()


def _escribir_serie(libro, nombre, identificacion, ultimo, matriz, periodos, encabezado, numero, texto) -> None:
    hoja = libro.add_worksheet(nombre)
    titulos = [titulo for _clave, titulo in identificacion] + [etiqueta_mes(periodo) for periodo in periodos]
    hoja.write_row(0, 0, titulos, encabezado)
    hoja.set_row(0, 32)
    hoja.freeze_panes(1, len(identificacion))
    for posicion in range(len(titulos)):
        hoja.set_column(posicion, posicion, 14 if posicion >= len(identificacion) else 22)
    matriz = np.asarray(matriz, dtype=np.float64) if len(periodos) else np.zeros((len(ultimo), 0))
    for i, registro in enumerate(ultimo):
        for posicion, (clave, _titulo) in enumerate(identificacion):
            hoja.write_string(i + 1, posicion, str(registro.get(clave, "")), texto)
        if matriz.size:
            for columna, valor in enumerate(matriz[i]):
                if math.isfinite(valor):
                    hoja.write_number(i + 1, len(identificacion) + columna, float(valor), numero)
    if ultimo and titulos:
        hoja.autofilter(0, 0, len(ultimo), len(titulos) - 1)


def _escribir_leame(libro, nivel, periodos, metadatos, titulo, campo, parrafo) -> None:
    hoja = libro.add_worksheet("Léame")
    hoja.set_column(0, 0, 32)
    hoja.set_column(1, 1, 110)
    alcance = "municipios" if nivel == "municipio" else "departamentos"
    ultimo = periodos[-1] if periodos else None
    filas = [
        ("Sequía mensual SWI040", f"SWI040 por {alcance}, Colombia"),
        ("Qué es",
         "Media de los días del mes del Soil Water Index con tiempo característico "
         "de 40 días (Copernicus Global Land Service, malla de 0,1°, unos 12,5 km). "
         "Un píxel entra en la media si tuvo al menos 15 días válidos."),
        ("Por qué SWI040",
         "Cuarenta días es la memoria que mejor acompaña un mes. SWI010 reacciona "
         "al día y SWI100 arrastra varios meses. No es una profundidad del suelo: "
         "el número de la banda es el tiempo característico, en días."),
        ("Percentil",
         "Se compara la media del mes con el mismo mes calendario desde 2007, sin "
         "incluir el año en curso. El cálculo es el gaussiano del visor Sequías "
         "Colombia (z sobre la desviación, luego erf). Con menos de 10 años el "
         "percentil queda vacío; la media igual se publica."),
        ("Clases",
         "Iguales a las del visor: sin sequía >30; humedad reducida 20–30; leve "
         "10–20; moderada 5–10; severa 2–5; extrema 1–2; excepcional ≤1. "
         "ha en sequía suma de leve a excepcional (percentil ≤20). La humedad "
         "reducida no entra. ha severa o mayor suma severa, extrema y excepcional "
         "y es una fórmula de Excel."),
        ("Área",
         "Hectáreas del píxel estudiado, no el área oficial del municipio en el "
         "marco DANE. El píxel mide distinto según la latitud. Entra si su centro "
         "cae en el municipio; un municipio más chico que el píxel usa todos los "
         "píxeles que toca, y en ese caso el mismo píxel puede contarse en dos "
         "municipios. El departamento es la suma de sus municipios; SWI y percentil "
         "se ponderan con esa área."),
        ("Estado del mes",
         "Solo se publican meses que ya terminaron, igual que la precipitación y "
         "la temperatura. El mes en curso entra cuando cierra."),
        ("Rásteres",
         "Un GeoTIFF por mes y por producto, recortado al polígono de Colombia, en "
         "tif sequia/rasters_colombia: swi040 (media), percentil, clases y dias. "
         "El diario recortado al rectángulo del país queda en tif sequia/diarios "
         "y no se vuelve a descargar."),
        ("Polígonos",
         "RESULTADOS CLIMA/Shapefile sequia/AAAA-MM/zonas_sequia.shp son los "
         "polígonos suavizados de las clases 1 a 6, con la misma curva del "
         "shapefile suavizado del visor: el percentil se ve a un octavo de píxel "
         "y el contorno se redondea. Sirven para el mapa. Las hectáreas de este "
         "libro salen del ráster original, no de ese contorno. La carpeta "
         "Shapefile sequia/ultimo repite el mes más reciente."),
        ("Qué no es",
         "No reemplaza el cuaderno municipal de octubre de 2026, que se hizo con "
         "el percentil de SWI100 de un día. Esta serie es la media mensual de SWI040."),
        ("Fuente",
         "Copernicus Land Monitoring Service, Soil Water Index global diario 12,5 km. "
         "Catálogo: catalogue.dataspace.copernicus.eu. Producto: swi_global_12.5km_daily_v4 "
         "(si un día no está, se busca en v3)."),
        ("Actualización", "Centro de Procesos USPL → Clima mensual → Actualizar sequía."),
    ]
    if ultimo is not None:
        filas.append(("Último mes de este libro", f"{nombre_mes(ultimo)} ({metadatos.get('estado', '')})"))
    filas.append(("Meses en la serie", str(len(periodos))))
    filas.append(("Generado", datetime.now().strftime("%Y-%m-%d %H:%M")))
    hoja.write(0, 0, filas[0][1], titulo)
    for i, (nombre, valor) in enumerate(filas[1:], start=2):
        hoja.write(i, 0, nombre, campo)
        hoja.write(i, 1, valor, parrafo)


def publicar(temporal: Path, final: Path, conservar: int = CONSERVAR_EXCEL) -> Path:
    """Reemplaza el Excel fijo. Si está abierto, deja el resultado con fecha."""
    if final.exists():
        anteriores = final.parent / "anteriores"
        anteriores.mkdir(exist_ok=True)
        marca = datetime.fromtimestamp(final.stat().st_mtime).strftime("%Y%m%d_%H%M")
        respaldo = anteriores / f"{final.stem}_{marca}{final.suffix}"
        try:
            os.replace(final, respaldo)
        except PermissionError:
            alterno = final.with_name(f"{final.stem}_{datetime.now():%Y%m%d_%H%M}{final.suffix}")
            os.replace(temporal, alterno)
            log(
                f"   ⚠ {final.name} está abierto; el resultado quedó como {alterno.name}. "
                "Ciérrelo y vuelva a actualizar para dejar el nombre fijo."
            )
            return alterno
        viejos = sorted(anteriores.glob(f"{final.stem}_????????_????{final.suffix}"))
        for viejo in viejos[:-conservar]:
            viejo.unlink(missing_ok=True)
    os.replace(temporal, final)
    return final


def generar_excels(base: Path, hoy: date) -> list[Path]:
    periodos = listar_meses_raster(base)
    if not periodos:
        log("   No hay medias mensuales todavía: el Excel se hará cuando exista el primer mes.")
        return []
    capa = cargar_municipios()
    zonas = None
    filas_por_mes = []
    for periodo in periodos:
        swi, percentil, clases, conteo, transform, anios = _leer_bandas_mes(base, periodo)
        if zonas is None or zonas.forma != swi.shape or zonas.transform != transform:
            zonas = ZonasMunicipio(capa, transform, swi.shape)
        filas_por_mes.append(
            zonas.filas(swi, percentil, clases, conteo, estado_mes(periodo, hoy), anios)
        )
        log(f"   Excel: leído {etiqueta_mes(periodo)} ({len(filas_por_mes[-1])} municipios)")
    serie_swi = matriz_serie(filas_por_mes, "swi")
    serie_percentil = matriz_serie(filas_por_mes, "percentil")
    ultimo = filas_por_mes[-1]
    metadatos = {"estado": estado_mes(periodos[-1], hoy)}
    escritos = []
    for nivel, filas in (
        ("municipio", ultimo),
        ("departamento", agregar_departamentos(ultimo)),
    ):
        final = ruta_excel(base, nivel)
        final.parent.mkdir(parents=True, exist_ok=True)
        temporal = final.with_name(f"~{final.stem}.tmp{final.suffix}")
        if nivel == "departamento":
            escribir_libro(
                temporal, nivel, filas,
                _serie_departamental(filas_por_mes, "swi"),
                _serie_departamental(filas_por_mes, "percentil"),
                periodos, metadatos,
            )
        else:
            escribir_libro(temporal, nivel, filas, serie_swi, serie_percentil, periodos, metadatos)
        escritos.append(publicar(temporal, final))
        guardar_estado_excel(base, nivel, periodos[-1], escritos[-1])
        log(f"   ✓ {escritos[-1]}")
    return escritos


def _serie_departamental(filas_por_mes: list[list[dict]], campo: str) -> np.ndarray:
    """Serie departamental en el orden de los departamentos del último mes."""
    ultimo = agregar_departamentos(filas_por_mes[-1])
    orden = [fila["codigo_departamento"] for fila in ultimo]
    matriz = np.full((len(orden), len(filas_por_mes)), np.nan, dtype=np.float64)
    for columna, filas in enumerate(filas_por_mes):
        por_codigo = {fila["codigo_departamento"]: fila for fila in agregar_departamentos(filas)}
        for fila, codigo in enumerate(orden):
            valor = por_codigo.get(codigo, {}).get(campo)
            if valor is not None:
                matriz[fila, columna] = valor
    return matriz


# ---------------------------------------------------------------------------
# Descarga
# ---------------------------------------------------------------------------
def _fecha_nombre(nombre: str) -> date | None:
    coincidencia = _FECHA_NOMBRE.search(nombre or "")
    if coincidencia is None:
        return None
    return datetime.strptime(coincidencia.group(1), "%Y%m%d").date()


def _filtro_catalogo(dataset: str, desde: date, hasta: date) -> str:
    # El día D del producto termina en D (cubre de D-1 12:00 a D 12:00).
    # El límite superior es el propio día: con el día siguiente se cuela el
    # producto de mañana y, al ordenar, gana el que no corresponde.
    return (
        "Collection/Name eq 'CLMS' and "
        "Attributes/OData.CSC.StringAttribute/any(att:att/Name eq 'datasetIdentifier' "
        f"and att/OData.CSC.StringAttribute/Value eq '{dataset}') and "
        f"ContentDate/End ge {desde.isoformat()}T00:00:00Z and "
        f"ContentDate/End le {hasta.isoformat()}T23:59:59Z and "
        "contains(Name,'_cog')"
    )


class ClienteSWI:
    """Catálogo público y descarga con la cuenta CDSE. El token se renueva en 401."""

    def __init__(self):
        import requests

        self._requests = requests
        self.sesion = requests.Session()
        self.sesion.headers["User-Agent"] = AGENTE
        self._token = None
        self._anios: dict[int, dict[date, dict]] = {}

    def _pedir(self, metodo: str, url: str, *, token: bool = False, **kwargs):
        headers = dict(kwargs.pop("headers", {}) or {})
        if token:
            headers["Authorization"] = f"Bearer {self.token()}"
        ultimo = None
        for intento in range(4):
            try:
                respuesta = self.sesion.request(metodo, url, headers=headers, timeout=(20, 180), **kwargs)
                if respuesta.status_code == 401 and token:
                    self._token = None
                    headers["Authorization"] = f"Bearer {self.token()}"
                    continue
                if respuesta.status_code not in (429, 500, 502, 503, 504):
                    return respuesta
                ultimo = respuesta
            except self._requests.RequestException as exc:
                ultimo = exc
            time.sleep(3 * (intento + 1))
        if hasattr(ultimo, "raise_for_status"):
            ultimo.raise_for_status()
        raise ErrorCatalogo("No se pudo conectar con Copernicus Data Space.")

    def token(self) -> str:
        if self._token:
            return self._token
        from credenciales_cdse import get_cdse_account

        cuenta = get_cdse_account()
        respuesta = self._pedir(
            "POST",
            IDENTITY,
            data={"client_id": "cdse-public", "grant_type": "password", "username": cuenta["username"], "password": cuenta["password"]},
            token=False,
        )
        if respuesta.status_code in (400, 401):
            raise ValueError(
                "Copernicus rechazó el correo o la contraseña. Revíselos en la sección "
                "Sequía mensual y confirme que la cuenta de dataspace.copernicus.eu esté activada."
            )
        respuesta.raise_for_status()
        token = (respuesta.json() or {}).get("access_token")
        if not token:
            raise RuntimeError("Copernicus no devolvió un token de descarga.")
        self._token = token
        return token

    def _paginas(self, filtro: str):
        url = CATALOG
        params = {
            "$filter": filtro,
            "$select": "Id,Name,ContentDate",
            "$orderby": "ContentDate/End asc",
            "$top": 1000,
        }
        for _pagina in range(6):
            respuesta = self._pedir("GET", url, params=params, token=False)
            if respuesta.status_code != 200:
                raise ErrorCatalogo(f"El catálogo de Copernicus respondió {respuesta.status_code}.")
            cuerpo = respuesta.json()
            for item in cuerpo.get("value", []):
                yield item
            url = cuerpo.get("@odata.nextLink")
            params = None
            if not url:
                return
        raise ErrorCatalogo("El catálogo devolvió demasiadas páginas para un solo año.")

    def productos_del_anio(self, anio: int) -> dict[date, dict]:
        if anio in self._anios:
            return self._anios[anio]
        unidos: dict[date, dict] = {}
        errores = []
        for dataset in DATASETS:
            try:
                items = list(self._paginas(_filtro_catalogo(dataset, date(anio, 1, 1), date(anio, 12, 31))))
            except ErrorCatalogo as exc:
                errores.append(str(exc))
                continue
            for item in items:
                dia = _fecha_nombre(item.get("Name", ""))
                if dia is None or dia.year != anio or dia in unidos:
                    continue
                unidos[dia] = {"Id": item["Id"], "Name": item["Name"], "dataset": dataset}
            if items and dataset == DATASETS[0]:
                # v4 respondió: v3 solo rellena huecos, y eso ya lo hace el bucle
                # porque no pisa una fecha existente.
                pass
        if not unidos and errores:
            raise ErrorCatalogo(errores[0])
        self._anios[anio] = unidos
        return unidos

    def dias_recientes(self, desde: date, hasta: date) -> list[date]:
        """Días publicados en la ventana reciente. No recorre el histórico."""
        encontrados = set()
        for dataset in DATASETS:
            try:
                items = self._paginas(_filtro_catalogo(dataset, desde, hasta))
            except ErrorCatalogo:
                if dataset == DATASETS[0]:
                    raise
                continue
            for item in items:
                dia = _fecha_nombre(item.get("Name", ""))
                if dia is not None:
                    encontrados.add(dia)
            if encontrados and dataset == DATASETS[0]:
                break
        return sorted(encontrados)

    def _nodos(self, producto_id: str) -> dict:
        raiz = self._pedir("GET", f"{DOWNLOAD}/Products({producto_id})/Nodes", token=True)
        raiz.raise_for_status()
        nodos_raiz = raiz.json().get("result") or []
        if not nodos_raiz:
            raise RuntimeError("El producto SWI no trae archivos.")
        nombre_raiz = nodos_raiz[0]["Name"]
        hijos = self._pedir("GET", nodos_raiz[0]["Nodes"]["uri"], token=True)
        hijos.raise_for_status()
        encontrados = {}
        pendientes = []
        for nodo in hijos.json().get("result") or []:
            self._clasificar_nodo(nodo, encontrados)
            if "Nodes" in nodo and set(encontrados) != {"swi", "quality"}:
                pendientes.append(nodo)
        for nodo in pendientes:
            if set(encontrados) == {"swi", "quality"}:
                break
            sub = self._pedir("GET", nodo["Nodes"]["uri"], token=True)
            sub.raise_for_status()
            for hijo in sub.json().get("result") or []:
                self._clasificar_nodo(hijo, encontrados, padre=nodo["Name"])
        if set(encontrados) != {"swi", "quality"}:
            raise RuntimeError(f"El producto no trae SWI{BANDA:03d} y su calidad.")
        for clave, nodo in encontrados.items():
            padre = nodo.get("_padre")
            if padre:
                url = (
                    f"{DOWNLOAD}/Products({producto_id})/Nodes({nombre_raiz})/"
                    f"Nodes({padre})/Nodes({nodo['Name']})/$value"
                )
            else:
                url = (
                    f"{DOWNLOAD}/Products({producto_id})/Nodes({nombre_raiz})/"
                    f"Nodes({nodo['Name']})/$value"
                )
            nodo["download_url"] = url
        return encontrados

    @staticmethod
    def _clasificar_nodo(nodo: dict, encontrados: dict, padre: str | None = None) -> None:
        nombre = nodo.get("Name") or ""
        if f"SWI-SWI{BANDA:03d}_" in nombre and "swi" not in encontrados:
            encontrados["swi"] = dict(nodo)
            if padre:
                encontrados["swi"]["_padre"] = padre
        elif f"SWI-QFLAG{BANDA:03d}_" in nombre and "quality" not in encontrados:
            encontrados["quality"] = dict(nodo)
            if padre:
                encontrados["quality"]["_padre"] = padre

    def _bajar(self, nodo: dict, destino: Path) -> None:
        esperado = nodo.get("ContentLength")
        for intento in range(4):
            try:
                respuesta = self._pedir("GET", nodo["download_url"], token=True, stream=True)
                if respuesta.status_code != 200:
                    respuesta.raise_for_status()
                with destino.open("wb") as salida:
                    for bloque in respuesta.iter_content(1024 * 256):
                        if bloque:
                            salida.write(bloque)
                if esperado and destino.stat().st_size != int(esperado):
                    raise OSError("La descarga quedó incompleta.")
                if destino.stat().st_size <= 0:
                    raise OSError("La descarga llegó vacía.")
                return
            except (OSError, self._requests.RequestException):
                if destino.exists():
                    destino.unlink(missing_ok=True)
                if intento == 3:
                    raise
                time.sleep(3 * (intento + 1))

    def descargar_dia(self, producto: dict, dia: date, base: Path, bbox) -> None:
        nodos = self._nodos(producto["Id"])
        with tempfile.TemporaryDirectory(prefix="swi040_") as temporal:
            crudo_swi = Path(temporal) / "swi.tif"
            crudo_calidad = Path(temporal) / "qflag.tif"
            self._bajar(nodos["swi"], crudo_swi)
            self._bajar(nodos["quality"], crudo_calidad)
            guardar_recorte_diario(
                crudo_swi, crudo_calidad, ruta_dia(base, dia), ruta_dia(base, dia, calidad=True), bbox
            )


def consultar_dias_recientes(hoy: date, atras: int = 60) -> list[date]:
    desde = hoy.fromordinal(hoy.toordinal() - atras)
    return ClienteSWI().dias_recientes(desde, hoy)


# ---------------------------------------------------------------------------
# Estado
# ---------------------------------------------------------------------------
def estado(base: Path, con_red: bool = True, hoy: date | None = None) -> dict:
    from credenciales_cdse import cuenta_existe, usuario_guardado

    hoy = hoy or date.today()
    base = Path(base)
    dias = listar_dias_locales(base) if base.is_dir() else []
    meses = listar_meses_raster(base) if base.is_dir() else []
    objetivo = ultimo_mes_incluible(hoy)
    excel_municipal = ruta_excel(base, "municipio")
    excel_departamental = ruta_excel(base, "departamento")
    registro = leer_estado_excel(base).get(CLAVE_ESTADO, {})
    salida = {
        "base": str(base),
        "base_existe": base.is_dir(),
        "carpeta_diarios": str(carpeta_diarios(base)),
        "carpeta_rasters": str(carpeta_rasters(base)),
        "carpeta_zonas": str(carpeta_zonas(base)),
        "resultados": str(carpeta_resultados(base)),
        "excel_municipal": str(excel_municipal),
        "excel_departamental": str(excel_departamental),
        "excel_municipal_existe": excel_municipal.is_file(),
        "excel_departamental_existe": excel_departamental.is_file(),
        "excel_hasta": {nivel: datos.get("hasta") for nivel, datos in registro.items()},
        "dias_en_disco": len(dias),
        "primero": dias[0].isoformat() if dias else None,
        "ultimo_local": dias[-1].isoformat() if dias else None,
        "huecos": huecos_entre(dias),
        "meses_raster": len(meses),
        "primer_mes": etiqueta_mes(meses[0]) if meses else None,
        "ultimo_mes": etiqueta_mes(meses[-1]) if meses else None,
        "mes_objetivo": etiqueta_mes(objetivo),
        "mes_objetivo_estado": estado_mes(objetivo, hoy),
        "mes_objetivo_en_disco": objetivo in meses,
        "ultimo_publicado": None,
        "faltan_dias": None,
        "cuenta_cdse": cuenta_existe(),
        "usuario_cdse": usuario_guardado() if cuenta_existe() else "",
        "error_red": None,
        "banda": "SWI040",
    }
    if con_red and base.is_dir():
        try:
            publicados = consultar_dias_recientes(hoy)
            if publicados:
                salida["ultimo_publicado"] = publicados[-1].isoformat()
                locales = set(dias)
                # Los días del mes en curso no se bajan hasta que el mes cierre.
                fin_objetivo = date(objetivo[0], objetivo[1], calendar.monthrange(*objetivo)[1])
                salida["faltan_dias"] = sum(
                    1 for dia in publicados if dia <= fin_objetivo and dia not in locales
                )
        except Exception as exc:  # sin internet o catálogo caído
            salida["error_red"] = str(exc)[:200]
    return salida


# ---------------------------------------------------------------------------
# Actualización
# ---------------------------------------------------------------------------
def _bbox():
    from recorte_colombia import bbox_colombia

    return bbox_colombia()


def actualizar(
    base: Path,
    *,
    descargar: bool = True,
    excel: bool = True,
    curvas: bool = True,
    desde: tuple[int, int] | None = None,
    hasta: tuple[int, int] | None = None,
    hoy: date | None = None,
) -> int:
    hoy = hoy or date.today()
    base = Path(base)
    if not base.is_dir():
        raise FileNotFoundError(f"No existe la carpeta base: {base}")
    desde = desde or (ANIO_INICIO, 1)
    hasta = hasta or ultimo_mes_incluible(hoy)
    if hasta > ultimo_mes_incluible(hoy):
        hasta = ultimo_mes_incluible(hoy)
    if desde > hasta:
        raise ValueError(f"El rango {etiqueta_mes(desde)} a {etiqueta_mes(hasta)} está vacío.")

    meses = list(iter_meses(desde, hasta))
    log(f"Carpeta base: {base}")
    log(f"Rásteres:     {carpeta_rasters(base)}")
    log(f"Excel:        {ruta_excel(base, 'municipio').parent} y {ruta_excel(base, 'departamento').parent}")
    log(f"Shapefile:    {carpeta_zonas(base)}")
    log(f"Rango:        {etiqueta_mes(desde)} a {etiqueta_mes(hasta)} ({len(meses)} meses)")
    log(f"Mes final:    {estado_mes(hasta, hoy)}")
    log("")

    fallos: list[str] = []
    cliente = None
    bbox = None
    if descargar:
        try:
            bbox = _bbox()
        except Exception as exc:
            fallos.append(f"recorte: {exc}")
            log(f"✗ No se pudo armar el recorte de Colombia: {exc}")
            descargar = False

    total_faltan = 0
    plan = []
    for periodo in meses:
        dias = dias_del_mes(periodo[0], periodo[1], hoy)
        presentes = [dia for dia in dias if ruta_dia(base, dia).is_file()]
        faltan = [dia for dia in dias if dia not in presentes] if descargar else []
        total_faltan += len(faltan)
        plan.append((periodo, dias, presentes, faltan))

    # Pesos: la descarga domina. El cálculo de un mes es barato al lado de un día.
    peso_descarga = max(total_faltan, 1) if descargar else 0
    peso_meses = len(meses)
    peso_excel = 2 if excel else 0
    peso_total = peso_descarga + peso_meses + peso_excel
    hecho = 0.0

    def avanzar(fraccion_extra: float, texto: str) -> None:
        progreso(100.0 * (hecho + fraccion_extra) / peso_total, texto)

    if descargar and total_faltan:
        try:
            cliente = ClienteSWI()
            cliente.token()
        except Exception as exc:
            fallos.append(f"cuenta: {exc}")
            log(f"✗ {exc}")
            log("  Se sigue con los días que ya están en disco.")
            cliente = None

    for periodo, dias, presentes, faltan in plan:
        texto_mes = etiqueta_mes(periodo)
        if cliente is not None and faltan:
            log(f"━━ {texto_mes} · {len(faltan)} días por descargar, {len(presentes)} ya en disco")
            sin_producto = []
            catalogo_roto = False
            try:
                catalogo = cliente.productos_del_anio(periodo[0])
            except ErrorCatalogo as exc:
                fallos.append(f"catálogo {periodo[0]}: {exc}")
                log(f"   ✗ Catálogo {periodo[0]}: {exc}")
                catalogo = {}
                catalogo_roto = True
            for dia in faltan:
                hecho += 1
                avanzar(0, f"SWI040 {dia.isoformat()}")
                if catalogo_roto:
                    continue
                producto = catalogo.get(dia)
                if producto is None:
                    sin_producto.append(dia)
                    continue
                try:
                    cliente.descargar_dia(producto, dia, base, bbox)
                except Exception as exc:
                    fallos.append(f"{dia.isoformat()}: {exc}")
                    log(f"   ✗ {dia.isoformat()}: {exc}")
            if sin_producto:
                log(
                    f"   Sin producto publicado: {sin_producto[0].isoformat()} "
                    f"({len(sin_producto)} días). No se cuentan como fallo."
                )
        else:
            if faltan and descargar:
                log(f"━━ {texto_mes} · {len(faltan)} días pendientes, sin descarga en esta corrida")
            else:
                log(f"━━ {texto_mes} · días ya en disco ({len(presentes)} de {len(dias)})")
            hecho += len(faltan)

        rutas = [ruta_dia(base, dia) for dia in dias if ruta_dia(base, dia).is_file()]
        if len(rutas) < MIN_DIAS:
            log(f"   {texto_mes}: {len(rutas)} días en disco; hacen falta {MIN_DIAS} para la media.")
            hecho += 1
            avanzar(0, f"SWI040 {texto_mes}")
            continue
        try:
            if _desactualizado(ruta_media(base, periodo), rutas) or _desactualizado(ruta_dias(base, periodo), rutas):
                media, conteo, transform, perfil = apilar_dias(rutas)
                if not np.isfinite(media).any():
                    log(f"   {texto_mes}: ningún píxel alcanzó {MIN_DIAS} días válidos.")
                else:
                    escribir_mes(base, periodo, media, conteo, transform, perfil, hoy)
                    log(f"   ✓ Media {texto_mes}")
            escribir_percentil(base, periodo, hoy)
            if curvas:
                escribir_zonas_mes(base, periodo, hoy)
        except Exception as exc:
            fallos.append(f"{texto_mes}: {exc}")
            log(f"   ✗ {texto_mes}: {exc}")
        hecho += 1
        avanzar(0, f"SWI040 {texto_mes}")

    if curvas:
        try:
            refrescar_ultimo(base)
        except Exception as exc:
            fallos.append(f"zonas ultimo: {exc}")
            log(f"   ✗ zonas/ultimo: {exc}")

    if excel:
        avanzar(0, "Excel municipal y departamental")
        try:
            generar_excels(base, hoy)
        except Exception as exc:
            fallos.append(f"excel: {exc}")
            log(f"   ✗ Excel: {exc}")
        hecho += peso_excel

    progreso(100, "Terminado")
    log("")
    log("━━ Resumen")
    log(f"   Rásteres mensuales: {len(listar_meses_raster(base))} en {carpeta_rasters(base)}")
    if fallos:
        log(f"   Con problemas: {len(fallos)}")
        for fallo in fallos[:30]:
            log(f"     • {fallo}")
        if len(fallos) > 30:
            log(f"     • … y {len(fallos) - 30} más")
        return 1
    log("   La sequía mensual quedó al día con lo que Copernicus tiene publicado.")
    return 0


def main(argv: list[str] | None = None) -> int:
    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, OSError, ValueError):
            pass
    parser = argparse.ArgumentParser(description="Sequía mensual SWI040 del Observatorio USPL")
    sub = parser.add_subparsers(dest="comando", required=True)

    p_estado = sub.add_parser("estado", help="días en disco y último día publicado")
    p_estado.add_argument("--base", default=str(CARPETA_BASE_DEFECTO))
    p_estado.add_argument("--sin-red", action="store_true")

    p_act = sub.add_parser("actualizar", help="descarga los días que faltan y regenera el mes")
    p_act.add_argument("--base", default=str(CARPETA_BASE_DEFECTO))
    p_act.add_argument("--sin-descarga", action="store_true")
    p_act.add_argument("--sin-excel", action="store_true")
    p_act.add_argument("--sin-curvas", action="store_true")
    p_act.add_argument("--desde", default=f"{ANIO_INICIO}-01")
    p_act.add_argument("--hasta", default="")

    sub.add_parser("guardar-cuenta", help="guarda la cuenta CDSE leída por stdin")

    args = parser.parse_args(argv)
    if args.comando == "estado":
        print(
            "@@estado " + json.dumps(estado(Path(args.base), not args.sin_red), ensure_ascii=False),
            flush=True,
        )
        return 0
    if args.comando == "guardar-cuenta":
        try:
            datos = json.loads(sys.stdin.read() or "{}")
            from credenciales_cdse import save_cdse_account

            save_cdse_account(str(datos.get("username", "")), str(datos.get("password", "")))
        except Exception as exc:
            log(f"ERROR: {exc}")
            return 1
        print("@@cuenta guardada", flush=True)
        return 0

    try:
        desde = parse_mes(args.desde)
        hasta = parse_mes(args.hasta) if args.hasta else None
    except ValueError as exc:
        log(f"ERROR: {exc}")
        return 2
    try:
        return actualizar(
            Path(args.base),
            descargar=not args.sin_descarga,
            excel=not args.sin_excel,
            curvas=not args.sin_curvas,
            desde=desde,
            hasta=hasta,
        )
    except Exception as exc:
        log(f"\nERROR: {exc}")
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
