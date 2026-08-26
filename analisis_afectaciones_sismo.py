"""
Análisis de afectaciones por sismo (intensidad instrumental ShakeMap).

Integra la huella de intensidad instrumental del sismo con:
  1. Secciones rurales del MGN-DANE   (población, viviendas y hogares)
  2. Secciones urbanas del MGN-DANE   (población, viviendas y hogares)
  3. Municipios (MGN_ADM_MPIO_GRAFICO) → resumen ejecutivo por DIVIPOLA
  4. Plantas de leche  (vista `v_plantas_qgis` de la base USPL)
  5. Puntos del censo bovino + polígonos catastrales

Reglas de negocio
-----------------
Un sismo no es una cicatriz discreta como un incendio o una inundación: es una
**manta continua** de intensidad. Todo elemento dentro de la huella queda
expuesto, así que el «% de área afectada» de un predio casi siempre da 100 %.
Lo que informa aquí no es cuánta área, sino **a qué intensidad quedó expuesto**
cada elemento. Por eso:

- A cada polígono (sección, municipio, predio) se le corta la huella por bandas
  de intensidad y se le asigna la **banda dominante**: la que aporta más área
  dentro de ese polígono. Es la regla que pidió la USPL —«la afectación según
  el valor de la mayor área afectada»— y equivale a la «cicatriz dominante»
  del análisis de incendios.
- Además se guarda `MMI_MAX`, la banda más alta que toca el polígono, porque
  para efectos de alerta importa el peor caso y no solo el mayoritario.
- La banda se traduce a la **escala de Mercalli Modificada** oficial (USGS/SGC)
  redondeando al entero más cercano, que es como se publica la intensidad.
- A los puntos (plantas, censo bovino) se les asigna directamente la banda del
  polígono de intensidad que los contiene.
- La población de cada sección se reparte proporcionalmente al área que aporta
  cada banda, para poder sumar población expuesta por nivel de intensidad.

Catastro
--------
Ver `catastro_geopaquete.py`. A diferencia de incendios e inundación, aquí la
huella cubre decenas de miles de km² y el catastro dentro de ella puede pasar
del millón de predios, así que **no se carga todo a memoria**: se recorre una
malla regular sobre la huella, se lee cada celda por el índice espacial y se
retienen solo los predios que contienen un punto del censo bovino, acumulando
el resto como conteos y áreas. La capa completa de predios solo se exporta si
se marca la casilla correspondiente (puede pesar varios GB).

Integración con el Centro de Procesos USPL
-----------------------------------------
Registrado como proceso tipo "ventana" en la pestaña Utilidades.
"""

from __future__ import annotations

import os
import re
import queue
import sys
import threading
import time
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Sequence

import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# Dependencias geoespaciales (mensajes claros si faltan)
# ---------------------------------------------------------------------------
try:
    import geopandas as gpd
    from shapely import STRtree, box, make_valid, union_all
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "Faltan dependencias geoespaciales.\n"
        "Instale con:\n"
        "  pip install geopandas shapely pyogrio\n"
        f"Detalle: {exc}"
    ) from exc

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

sys.path.insert(0, str(Path(__file__).resolve().parent))
import catastro_geopaquete as cat  # noqa: E402  (requiere la ruta de arriba)

# ---------------------------------------------------------------------------
# Constantes de presentación institucional (alineadas al tema USPL / Gov.co)
# ---------------------------------------------------------------------------
AZUL_OSCURO = "#0B2239"
AZUL_PRIMARIO = "#004884"
AZUL_CLARO = "#3366CC"
FONDO = "#F4F6F8"
BLANCO = "#FFFFFF"
TEXTO = "#1C2B33"
TEXTO_SUAVE = "#5A6B75"
BORDE = "#D8DFE5"
VERDE_OK = "#1E7B4D"
ROJO_ERROR = "#A80521"
AMBAR = "#B98A00"
BANDERA_AMARILLO = "#FCD116"
BANDERA_AZUL = "#003893"
BANDERA_ROJO = "#CE1126"

CRS_METRIC = "EPSG:9377"  # MAGNA-SIRGAS Origen Nacional (metros → ha)

# ---------------------------------------------------------------------------
# Intensidad instrumental
# ---------------------------------------------------------------------------
# Campo con el valor de intensidad en los shapefiles ShakeMap (USGS / SGC).
# `mi.shp` lo trae en PARAMVALUE; el resto son variantes vistas en otras
# entregas del mismo producto.
CANDIDATOS_INTENSIDAD = [
    "PARAMVALUE", "PARAMVAL", "GRID_CODE", "GRIDCODE", "VALUE",
    "MMI", "INTENSITY", "INTENSIDAD", "MI", "DN",
]

# Escala de Mercalli Modificada. El corte es el límite superior (exclusivo) del
# nivel, de modo que el valor se clasifica por redondeo al entero más cercano,
# que es como el USGS publica la intensidad: 2.4 → II, 2.6 → III.
ESCALA_MMI: list[tuple[float, str, str, str, str]] = [
    (1.5, "I", "No sentido",
     "No sentido, salvo por muy pocas personas en condiciones favorables.",
     "Ninguno"),
    (2.5, "II", "Muy leve",
     "Sentido solo por algunas personas en reposo, especialmente en pisos altos.",
     "Ninguno"),
    (3.5, "III", "Leve",
     "Sentido claramente en interiores; vibración parecida al paso de un camión.",
     "Ninguno"),
    (4.5, "IV", "Moderado",
     "Sentido por muchos en interiores; vidrios, puertas y vajilla vibran.",
     "Ninguno"),
    (5.5, "V", "Poco fuerte",
     "Sentido por casi todos; objetos inestables se vuelcan y algunos vidrios se rompen.",
     "Muy leve"),
    (6.5, "VI", "Fuerte",
     "Sentido por todos; muebles pesados se desplazan y cae pañete.",
     "Leve"),
    (7.5, "VII", "Muy fuerte",
     "Todos salen al exterior; difícil mantenerse en pie.",
     "Moderado"),
    (8.5, "VIII", "Severo",
     "Pánico general; conducción difícil; daño considerable en edificaciones ordinarias.",
     "Moderado a fuerte"),
    (9.5, "IX", "Violento",
     "Pánico general; estructuras desplazadas de sus cimientos; el terreno se agrieta.",
     "Fuerte"),
    (float("inf"), "X+", "Extremo",
     "Destrucción generalizada de mampostería y estructuras; grandes deslizamientos.",
     "Muy fuerte"),
]

# ---------------------------------------------------------------------------
# Censo bovino
# ---------------------------------------------------------------------------
COL_ANIMALES_TOTAL = "Suma de TO"
COL_CODIGO_SIT = "CODIGO_SIT"

# Columna del total de animales, según la base de censo que se cargue:
#   · «Suma de TO»           → bases C3 2024 y anteriores
#   · «TOTAL_AFTOSA_BOVINOS» → base 2C 2025 con RUV (bovinos del ciclo de aftosa)
CANDIDATOS_ANIMALES = [
    COL_ANIMALES_TOTAL,
    "TOTAL_AFTOSA_BOVINOS",
    "TOTAL",
    "total_animales",
]

# Desglose por especie de la base 2C 2025 (se usa el que exista en la capa).
# El orden manda en el reporte: primero la cadena láctea.
ESPECIES = [
    ("TOTAL_AFTOSA_BOVINOS", "bovinos"),
    ("TOTAL_AFTOSA_BUFALINOS", "bufalinos"),
    ("TOTAL_EQUINOS", "equinos"),
    ("TOTAL_PORCINOS", "porcinos"),
    ("TOTAL_OVINOS", "ovinos"),
    ("TOTAL_CAPRINOS", "caprinos"),
    ("TOTAL_OTROS", "otros"),
]

# Columnas de identificación del censo que sí se llevan al reporte (la base 2C
# 2025 trae más de 200 columnas de desglose por edad y sexo que no se usan).
CENSO_ID = [
    COL_CODIGO_SIT, "DEPARTAMEN", "MUNICIPIO", "VEREDA", "NOMBRE_PREDIO",
    "PREDIO", "GANADERO", "CODIGO_RUV", "OEGA", "OFICINA_LOCAL",
    "LATITUD", "LONGITUD",
]

# ---------------------------------------------------------------------------
# Plantas de leche (vista de la base USPL)
# ---------------------------------------------------------------------------
VISTA_PLANTAS = "v_plantas_qgis"
ESTADOS_PLANTA_DEFECTO = ("Activa", "No registrada")

# ---------------------------------------------------------------------------
# Campos del MGN-DANE que sí sirven en el reporte
# ---------------------------------------------------------------------------
# Las capas de secciones traen más de 100 columnas del censo, varias con el
# nombre corrompido por el truncado del DBF. Se conserva la identificación
# geográfica y los agregados de población, que es lo que se reporta.
CAMPOS_DANE_ID = [
    "DPTO_CCDGO", "MPIO_CCDGO", "MPIO_CDPMP", "CLAS_CCDGO",
    "SETR_CCDGO", "SETR_CCNCT", "SECR_CCDGO", "SECR_CCNCT",
    "ZU_CCDGO", "ZU_CDIVI", "ZU_CNMBRE",
    "SETU_CCDGO", "SETU_CCNCT", "SECU_CCDGO", "SECU_CCNCT",
    "AG_CCDGO", "LATITUD", "LONGITUD",
]

# Agregados del censo 2018 (DANE) que se reparten por banda de intensidad.
POBLACION_DANE: list[tuple[str, str]] = [
    ("STP27_PERS", "PERSONAS"),
    ("STVIVIENDA", "VIVIENDAS"),
    ("TSP16_HOG", "HOGARES"),
    ("STP32_1_SE", "HOMBRES"),
    ("STP32_2_SE", "MUJERES"),
]

# Nombre ya recortado de la columna de personas expuestas (ver `col_afectada`)
_COL_PERSONAS = "AF_PERSONA"

# Campos de MGN_ADM_MPIO_GRAFICO.shp
MGN_MPIO_ID = ["dpto_ccdgo", "mpio_ccdgo", "mpio_cdpmp", "dpto_cnmbr", "mpio_cnmbr"]
MGN_MPIO_COD = ["mpio_cdpmp", "MPIO_CDPMP", "mpio_ccnct", "MPIO_CCNCT"]
MGN_MPIO_DPTO = ["dpto_cnmbr", "DPTO_CNMBR"]
MGN_MPIO_NOMB = ["mpio_cnmbr", "MPIO_CNMBR"]


# ===========================================================================
# Utilidades generales
# ===========================================================================

def _log_print(msg: str) -> None:
    """Imprime en consola sin caerse si la terminal no es UTF-8.

    La consola de Windows suele venir en cp1252, donde los círculos numerados
    y las flechas del log no existen. Se sustituyen por su equivalente ASCII en
    vez de dejar reventar el proceso a mitad del análisis.
    """
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        codificacion = getattr(sys.stdout, "encoding", None) or "ascii"
        print(msg.encode(codificacion, errors="replace").decode(codificacion), flush=True)


def _asegurar_valido(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
    """Quita geometrías nulas o vacías y repara las inválidas."""
    if not len(gdf):
        return gdf
    out = gdf[~gdf.geometry.isna()].copy()
    out = out[~out.geometry.is_empty]
    malas = ~out.geometry.is_valid
    if malas.any():
        out.loc[malas, "geometry"] = out.loc[malas, "geometry"].apply(make_valid)
        out = out[out.geometry.is_valid]
    return out


def _solo_poligonos(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
    return gdf[gdf.geometry.geom_type.isin(["Polygon", "MultiPolygon"])].copy()


def _a_crs_metrico(
    gdf: gpd.GeoDataFrame, nombre: str, log: Callable[[str], None]
) -> gpd.GeoDataFrame:
    if gdf.crs is None:
        raise ValueError(
            f"La capa «{nombre}» no tiene sistema de coordenadas (CRS) definido. "
            "Asígnelo en QGIS antes de continuar."
        )
    if str(gdf.crs) != CRS_METRIC:
        log(f"   · {nombre}: {gdf.crs} → {CRS_METRIC}")
        gdf = gdf.to_crs(CRS_METRIC)
    return gdf


def _puntos_simples(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
    """Deja una geometría de punto por fila (explota los multipunto)."""
    if not len(gdf):
        return gdf
    tipos = set(gdf.geometry.geom_type.unique())
    if tipos - {"Point"}:
        gdf = gdf.explode(index_parts=False, ignore_index=True)
    return gdf[gdf.geometry.geom_type == "Point"].copy()


def _col_si_existe(df: pd.DataFrame, candidatos: Sequence[str]) -> str | None:
    """Primera columna de `candidatos` presente en `df`, ignorando mayúsculas."""
    mapa = {str(c).upper(): c for c in df.columns}
    for cand in candidatos:
        real = mapa.get(str(cand).upper())
        if real is not None:
            return real
    return None


def _num_series(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce").fillna(0)


def col_afectada(etiqueta: str) -> str:
    """Nombre de la columna con el valor expuesto: PERSONAS → AF_PERSONA.

    Se recorta a 10 caracteres porque es el máximo que admite el formato
    shapefile; si se dejara más largo, GDAL lo truncaría por su cuenta y el
    nombre dejaría de coincidir con el que usa el resto del código.
    """
    return f"AF_{etiqueta}"[:10]


def _campos_utiles(gdf: gpd.GeoDataFrame) -> tuple[list[str], list[tuple[str, str]]]:
    """Identificación geográfica y agregados de población presentes en la capa.

    Descarta el resto de columnas del censo DANE: son más de cien y varias
    llegan con el nombre corrompido por el truncado a 10 caracteres del DBF,
    lo que rompe la exportación a shapefile.
    """
    ids = [c for c in CAMPOS_DANE_ID if _col_si_existe(gdf, [c])]
    ids = [_col_si_existe(gdf, [c]) or c for c in ids]
    pobl = [
        (real, etiqueta)
        for col, etiqueta in POBLACION_DANE
        if (real := _col_si_existe(gdf, [col]))
    ]
    return ids, pobl


# ===========================================================================
# Escala de intensidad
# ===========================================================================

def detectar_campo_intensidad(gdf: gpd.GeoDataFrame) -> str:
    """Campo que contiene el valor de intensidad instrumental."""
    col = _col_si_existe(gdf, CANDIDATOS_INTENSIDAD)
    if col:
        return col
    # Respaldo: campo numérico con menos valores distintos (las bandas son pocas)
    numericos = [
        c for c in gdf.columns
        if c != "geometry" and pd.api.types.is_numeric_dtype(gdf[c])
    ]
    if numericos:
        numericos.sort(key=lambda c: gdf[c].nunique())
        return numericos[0]
    campos = [c for c in gdf.columns if c != "geometry"]
    raise ValueError(
        "No se pudo detectar el campo de intensidad en la capa del sismo. "
        f"Campos disponibles: {campos}"
    )


def clasificar_mmi(valor: float | None) -> tuple[str, str, str, str]:
    """Valor MMI → (nivel romano, descriptor, percepción, daño potencial)."""
    if valor is None:
        return ("", "", "", "")
    try:
        v = float(valor)
    except (TypeError, ValueError):
        return ("", "", "", "")
    if np.isnan(v):
        return ("", "", "", "")
    for corte, nivel, desc, percep, dano in ESCALA_MMI:
        if v < corte:
            return (nivel, desc, percep, dano)
    ultimo = ESCALA_MMI[-1]
    return (ultimo[1], ultimo[2], ultimo[3], ultimo[4])


def nombre_col_banda(valor: float) -> str:
    """3.4 → I3_4_HA  ·  10.0 → I10_0_HA  (≤ 10 caracteres, apto para shapefile)."""
    return "I" + f"{float(valor):.1f}".replace(".", "_") + "_HA"


def _agregar_columnas_mmi(df: pd.DataFrame, col_valor: str) -> pd.DataFrame:
    """Añade NIVEL_MMI / DESC_MMI / DANO_MMI a partir de `col_valor`."""
    clases = [clasificar_mmi(v) for v in df[col_valor]]
    df["NIVEL_MMI"] = [c[0] for c in clases]
    df["DESC_MMI"] = [c[1] for c in clases]
    df["DANO_MMI"] = [c[3] for c in clases]
    return df


def cargar_intensidad(
    ruta: str | Path,
    *,
    log: Callable[[str], None] = _log_print,
) -> tuple[gpd.GeoDataFrame, list[float]]:
    """Lee la huella de intensidad instrumental y la deja lista para cortar.

    Devuelve la capa en CRS métrico con una única columna `MMI` y la lista
    ordenada de bandas presentes.
    """
    gdf = cat.leer_vector(ruta, log=log)
    if not len(gdf):
        raise ValueError(f"La capa de intensidad «{Path(ruta).name}» está vacía.")

    campo = detectar_campo_intensidad(gdf)
    log(f"   Campo de intensidad detectado: «{campo}»")

    gdf = _asegurar_valido(gdf)
    gdf = _solo_poligonos(gdf)
    gdf = _a_crs_metrico(gdf, "intensidad", log)

    gdf["MMI"] = pd.to_numeric(gdf[campo], errors="coerce")
    gdf = gdf[gdf["MMI"].notna()].copy()
    if not len(gdf):
        raise ValueError(f"El campo «{campo}» no tiene valores numéricos utilizables.")

    bandas = sorted(float(v) for v in gdf["MMI"].unique())
    gdf = gdf[["MMI", "geometry"]].reset_index(drop=True)

    nivel_min = clasificar_mmi(bandas[0])
    nivel_max = clasificar_mmi(bandas[-1])
    log(f"   → {len(gdf):,} polígonos · bandas MMI {bandas[0]:.1f} a {bandas[-1]:.1f}")
    log(f"   → Escala Mercalli: {nivel_min[0]} ({nivel_min[1]}) a {nivel_max[0]} ({nivel_max[1]})")
    log(f"   → Daño potencial en la banda más alta: {nivel_max[3].lower()}")
    return gdf, bandas


# ===========================================================================
# Nombres de departamento y municipio (MGN-DANE)
# ===========================================================================

def tabla_municipios(
    ruta_mgn: str | Path | None,
    *,
    log: Callable[[str], None] = _log_print,
) -> pd.DataFrame:
    """Tabla DIVIPOLA → nombre de departamento y municipio, sin geometría."""
    vacia = pd.DataFrame(columns=["COD_DIVI", "DPTO_NOMB", "MPIO_NOMB"])
    if not ruta_mgn or not Path(ruta_mgn).exists():
        log("   ⚠ Sin MGN_ADM_MPIO_GRAFICO.shp: las capas quedan solo con códigos DIVIPOLA.")
        return vacia
    try:
        mgn = cat.leer_vector(ruta_mgn, log=log, read_geometry=False)
    except Exception as exc:
        log(f"   ⚠ No se pudo leer el MGN municipal ({exc}).")
        return vacia

    c_cod = _col_si_existe(mgn, MGN_MPIO_COD)
    c_dpto = _col_si_existe(mgn, MGN_MPIO_DPTO)
    c_mpio = _col_si_existe(mgn, MGN_MPIO_NOMB)
    if not (c_cod and c_dpto and c_mpio):
        log("   ⚠ El MGN municipal no trae los campos esperados.")
        return vacia

    tabla = mgn[[c_cod, c_dpto, c_mpio]].copy()
    tabla.columns = ["COD_DIVI", "DPTO_NOMB", "MPIO_NOMB"]
    tabla["COD_DIVI"] = tabla["COD_DIVI"].astype("string").str.strip().str.zfill(5)
    return tabla.drop_duplicates(subset=["COD_DIVI"])


def _pegar_nombres(
    gdf: gpd.GeoDataFrame, municipios: pd.DataFrame
) -> gpd.GeoDataFrame:
    """Añade DEPARTAMENTO y MUNICIPIO_MGN usando el código DIVIPOLA del polígono."""
    if not len(gdf) or not len(municipios):
        return gdf
    col_cod = _col_si_existe(gdf, ["MPIO_CDPMP", "mpio_cdpmp", "COD_DIVI"])
    if not col_cod:
        return gdf
    out = gdf.copy()
    out["COD_DIVI"] = out[col_cod].astype("string").str.strip().str.zfill(5)
    ya = [c for c in ("DPTO_NOMB", "MPIO_NOMB") if c in out.columns]
    if ya:
        out = out.drop(columns=ya)
    return out.merge(municipios, on="COD_DIVI", how="left")


# ===========================================================================
# Cruce de una capa poligonal con las bandas de intensidad
# ===========================================================================

def cruzar_poligonos(
    capa: gpd.GeoDataFrame,
    mmi: gpd.GeoDataFrame,
    bandas: list[float],
    *,
    nombre: str,
    campos_id: list[str],
    campos_pob: list[tuple[str, str]],
    log: Callable[[str], None] = _log_print,
) -> tuple[gpd.GeoDataFrame, gpd.GeoDataFrame]:
    """Corta `capa` por las bandas de intensidad y le asigna la banda dominante.

    Devuelve dos capas:
      · resultado — un registro por polígono afectado, con una columna de
        hectáreas por banda, la banda dominante (mayor área), la banda máxima
        que lo toca y la población repartida por proporción de área.
      · piezas   — un registro por polígono-banda (fragmentos disueltos), para
        simbolizar el mapa por intensidad.
    """
    vacio = gpd.GeoDataFrame(geometry=[], crs=CRS_METRIC)
    if not len(capa):
        return vacio, vacio

    capa = capa.reset_index(drop=True)
    capa["__UID__"] = capa.index.astype("int64")
    capa["AREA_TOT"] = capa.geometry.area / 10_000.0

    # Prefiltro por índice espacial: solo se cortan los polígonos que tocan algo
    candidatas = gpd.sjoin(
        capa[["__UID__", "geometry"]], mmi, how="inner", predicate="intersects"
    )
    uids = pd.unique(candidatas["__UID__"])
    sub = capa[capa["__UID__"].isin(uids)].copy()
    log(f"   · {nombre}: {len(sub):,} de {len(capa):,} polígonos tocan la huella")
    if not len(sub):
        return vacio, vacio

    piezas = gpd.overlay(
        sub[["__UID__", "geometry"]], mmi, how="intersection", keep_geom_type=True
    )
    if not len(piezas):
        return vacio, vacio
    piezas["AREA_HA"] = piezas.geometry.area / 10_000.0

    # --- Pivote: una columna de hectáreas por banda -------------------------
    agg = piezas.groupby(["__UID__", "MMI"], as_index=False)["AREA_HA"].sum()
    pivote = agg.pivot(index="__UID__", columns="MMI", values="AREA_HA")
    presentes = sorted(float(c) for c in pivote.columns)
    pivote = pivote[presentes].fillna(0.0)

    # Banda dominante: la de mayor área. Si dos empatan, gana la más alta —el
    # criterio conservador para una alerta.
    desc = pivote[sorted(presentes, reverse=True)]
    mmi_may = desc.idxmax(axis=1)
    area_may = desc.max(axis=1)
    # Banda máxima que toca el polígono (aunque aporte poca área)
    mmi_max = pd.Series(
        [
            max((b for b, v in zip(presentes, fila) if v > 0), default=np.nan)
            for fila in pivote[presentes].to_numpy()
        ],
        index=pivote.index,
    )

    cols_banda = [nombre_col_banda(v) for v in presentes]
    pivote.columns = cols_banda
    pivote["AREA_AFE"] = pivote[cols_banda].sum(axis=1)
    pivote["MMI_MAY"] = mmi_may.values
    pivote["AREA_MAY"] = area_may.values
    pivote["MMI_MAX"] = mmi_max.values
    pivote = pivote.reset_index()

    resultado = sub.merge(pivote, on="__UID__", how="inner")
    resultado["PCT_AFE"] = np.where(
        resultado["AREA_TOT"] > 0,
        resultado["AREA_AFE"] / resultado["AREA_TOT"] * 100.0,
        0.0,
    ).clip(0, 100)
    resultado = _agregar_columnas_mmi(resultado, "MMI_MAY")

    # --- Población expuesta, repartida por proporción de área ---------------
    cols_pob: list[str] = []
    for col, etiqueta in campos_pob:
        resultado[etiqueta] = _num_series(resultado[col]).astype("int64")
        af = col_afectada(etiqueta)
        # Dos decimales, no entero. Redondear a persona entera en cada sección
        # rompe la identidad del DANE —donde STP27_PERS es exactamente hombres
        # más mujeres— porque cada columna se redondea por su lado y los
        # errores se acumulan al sumar: en las 2.154 secciones rurales del
        # sismo del 26-08 el total quedaba con 6 personas de diferencia.
        resultado[af] = (resultado[etiqueta] * resultado["PCT_AFE"] / 100.0).round(2)
        cols_pob += [etiqueta, af]

    orden = (
        [c for c in campos_id if c in resultado.columns]
        + [c for c in ("DPTO_NOMB", "MPIO_NOMB", "COD_DIVI") if c in resultado.columns]
        + ["AREA_TOT", "AREA_AFE", "PCT_AFE"]
        + cols_banda
        + ["MMI_MAY", "AREA_MAY", "MMI_MAX", "NIVEL_MMI", "DESC_MMI", "DANO_MMI"]
        + cols_pob
    )
    orden = list(dict.fromkeys(c for c in orden if c in resultado.columns))
    resultado = gpd.GeoDataFrame(
        resultado[orden + ["geometry"]], geometry="geometry", crs=CRS_METRIC
    )
    numericas = ["AREA_TOT", "AREA_AFE", "PCT_AFE", "AREA_MAY"] + cols_banda
    resultado[numericas] = resultado[numericas].round(4)
    resultado = resultado.sort_values(
        ["MMI_MAY", "AREA_MAY"], ascending=[False, False]
    ).reset_index(drop=True)

    # --- Piezas cortadas, disueltas por polígono y banda --------------------
    piezas_dis = piezas.dissolve(by=["__UID__", "MMI"], as_index=False)
    piezas_dis["AREA_HA"] = (piezas_dis.geometry.area / 10_000.0).round(4)
    atributos = pd.DataFrame(sub.drop(columns="geometry"))
    llevar = ["__UID__", "AREA_TOT"] + [
        c for c in campos_id + ["DPTO_NOMB", "MPIO_NOMB", "COD_DIVI"]
        if c in atributos.columns
    ]
    llevar += [c for c, _ in campos_pob if c in atributos.columns]
    piezas_out = piezas_dis.merge(
        atributos[list(dict.fromkeys(llevar))], on="__UID__", how="left"
    )
    piezas_out["PCT_POLIG"] = np.where(
        piezas_out["AREA_TOT"] > 0,
        (piezas_out["AREA_HA"] / piezas_out["AREA_TOT"] * 100.0).round(4),
        0.0,
    )
    # Población de la pieza: la del polígono repartida por su fracción de área.
    # Dos decimales por lo mismo que arriba: es de estas piezas que sale el
    # resumen por banda de intensidad, y con enteros no cuadraba con el total.
    for col, etiqueta in campos_pob:
        piezas_out[col_afectada(etiqueta)] = (
            _num_series(piezas_out[col]) * piezas_out["PCT_POLIG"] / 100.0
        ).round(2)
        piezas_out = piezas_out.drop(columns=[col])
    piezas_out = _agregar_columnas_mmi(piezas_out, "MMI")
    piezas_out = piezas_out.drop(columns=["__UID__"])
    piezas_out = gpd.GeoDataFrame(piezas_out, geometry="geometry", crs=CRS_METRIC)
    piezas_out = piezas_out.sort_values(
        ["MMI", "AREA_HA"], ascending=[False, False]
    ).reset_index(drop=True)

    ha = float(resultado["AREA_AFE"].sum())
    log(f"     → {len(resultado):,} polígonos afectados · {ha:,.0f} ha dentro de la huella")
    return resultado, piezas_out


# ===========================================================================
# Cruce de una capa de puntos con las bandas de intensidad
# ===========================================================================

def cruzar_puntos(
    pts: gpd.GeoDataFrame,
    mmi: gpd.GeoDataFrame,
    *,
    nombre: str,
    log: Callable[[str], None] = _log_print,
) -> gpd.GeoDataFrame:
    """Asigna a cada punto la banda de intensidad del polígono que lo contiene.

    Si un punto cae sobre el borde y toca dos bandas, se queda con la más alta.
    Los puntos fuera de la huella se descartan.
    """
    vacio = gpd.GeoDataFrame(geometry=[], crs=CRS_METRIC)
    if not len(pts):
        return vacio

    pts = pts.reset_index(drop=True)
    pts["__PID__"] = pts.index.astype("int64")
    unido = gpd.sjoin(pts, mmi, how="inner", predicate="intersects")
    if not len(unido):
        log(f"   · {nombre}: ningún punto cae dentro de la huella")
        return vacio

    mejor = unido.groupby("__PID__")["MMI"].max()
    out = pts[pts["__PID__"].isin(mejor.index)].copy()
    out["MMI"] = out["__PID__"].map(mejor)
    out = _agregar_columnas_mmi(out, "MMI")
    out = out.drop(columns=["__PID__"])
    log(f"   · {nombre}: {len(out):,} de {len(pts):,} puntos dentro de la huella")
    return gpd.GeoDataFrame(out, geometry="geometry", crs=CRS_METRIC)


# ===========================================================================
# Plantas de leche desde la base USPL
# ===========================================================================

def cargar_plantas_bd(
    estados: Sequence[str] = ESTADOS_PLANTA_DEFECTO,
    *,
    vista: str = VISTA_PLANTAS,
    log: Callable[[str], None] = _log_print,
) -> gpd.GeoDataFrame:
    """Lee la vista `v_plantas_qgis` y devuelve las plantas con coordenadas.

    Las credenciales salen del `.env` que acompaña al Centro de Procesos. Las
    plantas sin geometría se descartan e informan: no se pueden ubicar dentro
    de la huella del sismo.
    """
    try:
        import psycopg2
        from dotenv import load_dotenv
    except ImportError as exc:
        raise RuntimeError(
            "Para leer las plantas de la base se necesita psycopg2 y python-dotenv.\n"
            "Instale con:  pip install psycopg2-binary python-dotenv\n"
            f"Detalle: {exc}"
        ) from exc

    load_dotenv(Path(__file__).resolve().parent / ".env")
    faltantes = [
        v for v in ("DB_HOST", "DB_PORT", "DB_NAME", "DB_USER", "DB_PASSWORD")
        if not os.getenv(v)
    ]
    if faltantes:
        raise RuntimeError(
            "Faltan variables de conexión en el .env: " + ", ".join(faltantes)
        )

    log(f"   Conectando a {os.getenv('DB_HOST')}/{os.getenv('DB_NAME')}…")
    conn = psycopg2.connect(
        host=os.getenv("DB_HOST"),
        port=int(os.getenv("DB_PORT")),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
        connect_timeout=30,
    )
    try:
        sql_total = f"SELECT estado_pla, count(*) AS n FROM {vista} GROUP BY 1"
        inventario = pd.read_sql(sql_total, conn)
        for fila in inventario.itertuples():
            marca = "✓" if fila.estado_pla in estados else "·"
            log(f"      {marca} {fila.estado_pla}: {fila.n:,}")

        sql = f"""
            SELECT *, ST_AsText(geometria) AS __wkt__
            FROM {vista}
            WHERE estado_pla = ANY(%(estados)s)
        """
        df = pd.read_sql(sql, conn, params={"estados": list(estados)})
    finally:
        conn.close()

    if not len(df):
        raise ValueError(
            "La vista no devolvió plantas para los estados: " + ", ".join(estados)
        )

    sin_geom = int(df["__wkt__"].isna().sum())
    if sin_geom:
        log(
            f"   ⚠ {sin_geom:,} plantas de los estados pedidos no tienen coordenadas "
            "y quedan fuera del cruce (se listan aparte en el Excel)."
        )
    sin_ubicar = df[df["__wkt__"].isna()].drop(columns=["__wkt__", "geometria"], errors="ignore")

    con = df[df["__wkt__"].notna()].copy()
    geom = gpd.GeoSeries.from_wkt(con["__wkt__"], crs="EPSG:4326")
    con = con.drop(columns=["__wkt__", "geometria"], errors="ignore")
    gdf = gpd.GeoDataFrame(con, geometry=geom.values, crs="EPSG:4326")
    gdf.attrs["sin_ubicar"] = sin_ubicar
    log(f"   → {len(gdf):,} plantas georreferenciadas en los estados pedidos")
    return gdf


# ===========================================================================
# Catastro: recorrido por malla sobre la huella
# ===========================================================================

def _malla(
    bounds: tuple[float, float, float, float], tam_celda: float
) -> list[tuple[float, float, float, float]]:
    """Malla regular no solapada que cubre `bounds`."""
    minx, miny, maxx, maxy = bounds
    xs = np.arange(minx, maxx + tam_celda, tam_celda)
    ys = np.arange(miny, maxy + tam_celda, tam_celda)
    return [
        (float(x), float(y), float(x + tam_celda), float(y + tam_celda))
        for x in xs[:-1]
        for y in ys[:-1]
    ]


def _segmentos_de_borde(geoms: Sequence[Any]) -> list[Any]:
    """Parte el contorno de cada banda en segmentos de dos puntos.

    Un índice espacial construido sobre los contornos completos no sirve de
    nada: la caja de un contorno que atraviesa toda la celda se solapa con la
    de todos los predios, así que el índice no descarta ninguno y hay que
    evaluar la geometría entera una y otra vez. Partido en segmentos, la caja
    de cada uno es diminuta y el índice sí filtra.
    """
    from shapely import get_coordinates, get_parts
    from shapely.geometry import LineString

    salida: list[Any] = []
    for geom in geoms:
        if geom is None or geom.is_empty:
            continue
        borde = geom.boundary
        anillos = [borde] if borde.geom_type == "LineString" else list(get_parts(borde))
        for anillo in anillos:
            coords = get_coordinates(anillo)
            salida.extend(
                LineString(coords[i:i + 2]) for i in range(len(coords) - 1)
            )
    return salida


def _banda_dominante_por_poligono(
    predios: gpd.GeoDataFrame, mmi: gpd.GeoDataFrame
) -> pd.DataFrame:
    """Banda dominante y máxima de cada predio, por área de intersección.

    El predio catastral es diminuto frente a una banda de intensidad, así que
    salvo excepción cae entero dentro de una sola: su punto representativo
    basta para saber cuál, y eso es una consulta de punto en polígono, barata.
    Solo los predios que cruzan un contorno —una cinta delgada del total—
    pagan el recorte geométrico que decide qué banda aporta más área.

    Probar cada predio contra las bandas con `intersects` daría el mismo
    resultado, pero cuesta unas doscientas veces más: la caja de una banda
    cubre la celda entera, el índice no descarta nada y cada predio termina
    evaluado contra un polígono de cientos de vértices.
    """
    vacio = pd.DataFrame(columns=["__CID__", "MMI_MAY", "MMI_MAX"])
    if not len(predios) or not len(mmi):
        return vacio

    # --- 1. Banda del punto representativo (resuelve casi todos) -----------
    puntos = gpd.GeoDataFrame(
        {"__CID__": predios["__CID__"].to_numpy()},
        geometry=predios.geometry.representative_point(),
        crs=predios.crs,
    )
    base = gpd.sjoin(puntos, mmi, how="inner", predicate="within")
    base = (
        base.groupby("__CID__", as_index=False)["MMI"].max()
        .rename(columns={"MMI": "MMI_MAY"})
    )
    base["MMI_MAX"] = base["MMI_MAY"]

    # --- 2. Predios que cruzan un contorno: se recortan de verdad -----------
    segmentos = _segmentos_de_borde(mmi.geometry.values)
    corregidos = pd.DataFrame(columns=["__CID__", "MMI_MAY", "MMI_MAX"])
    if segmentos:
        segs = gpd.GeoDataFrame(geometry=segmentos, crs=predios.crs)
        tocan = gpd.sjoin(
            predios[["__CID__", "geometry"]], segs, how="inner", predicate="intersects"
        )
        ids = pd.unique(tocan["__CID__"])
        if len(ids):
            sub = predios[predios["__CID__"].isin(ids)][["__CID__", "geometry"]]
            trozos = gpd.overlay(sub, mmi, how="intersection", keep_geom_type=True)
            if len(trozos):
                trozos["A"] = trozos.geometry.area
                agg = trozos.groupby(["__CID__", "MMI"], as_index=False)["A"].sum()
                # Empate de área → gana la banda más alta (criterio conservador)
                agg = agg.sort_values(
                    ["__CID__", "A", "MMI"], ascending=[True, False, False]
                )
                dom = (
                    agg.drop_duplicates(subset=["__CID__"], keep="first")[["__CID__", "MMI"]]
                    .rename(columns={"MMI": "MMI_MAY"})
                )
                mx = (
                    agg.groupby("__CID__", as_index=False)["MMI"].max()
                    .rename(columns={"MMI": "MMI_MAX"})
                )
                corregidos = dom.merge(mx, on="__CID__", how="left")

    if not len(corregidos):
        return base
    # El recorte manda sobre el punto representativo
    solo_punto = base[~base["__CID__"].isin(corregidos["__CID__"])]
    return pd.concat([solo_punto, corregidos], ignore_index=True)


def cruzar_catastro(
    ruta_catastro: str | Path,
    mmi: gpd.GeoDataFrame,
    huella,
    puntos: gpd.GeoDataFrame,
    *,
    capas: Sequence[str] | None = None,
    tam_celda: float = 20_000.0,
    margen: float = 300.0,
    exportar_todo: bool = False,
    ruta_todos: Path | None = None,
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
    pct_ini: int = 0,
    pct_fin: int = 100,
) -> dict[str, Any]:
    """Recorre el catastro por celdas y lo cruza con las bandas de intensidad.

    La huella de un sismo cubre decenas de miles de km², donde el catastro
    puede pasar del millón de predios. Cargarlo entero reventaría la memoria,
    así que se recorre una malla regular: cada celda se lee por el índice
    espacial del geopaquete, se le asigna la banda de intensidad y se descarta,
    reteniendo únicamente los predios que contienen un punto del censo bovino
    y los agregados por municipio y banda.

    Cada predio se cuenta en la celda que contiene su centroide, así que los
    predios que cruzan el borde de una celda no se cuentan dos veces.
    """
    ruta_catastro = Path(ruta_catastro)
    if not ruta_catastro.exists():
        raise FileNotFoundError(f"No existe la capa catastral: {ruta_catastro}")

    capas_uso = list(capas) if capas else (
        cat.capas_por_defecto(ruta_catastro) if cat.es_geopaquete(ruta_catastro) else [None]
    )
    if not capas_uso:
        raise ValueError(f"El geopaquete «{ruta_catastro.name}» no tiene capas poligonales.")

    minx, miny, maxx, maxy = huella.bounds
    celdas = [c for c in _malla((minx, miny, maxx, maxy), tam_celda)
              if huella.intersects(box(*c))]
    log(
        f"   Malla de {tam_celda / 1000:.0f} km: {len(celdas):,} celdas sobre la huella "
        f"({(maxx - minx) / 1000:.0f} × {(maxy - miny) / 1000:.0f} km)"
    )

    # Índice de los puntos del censo por celda, para no reconstruirlo cada vez
    pts_x = puntos.geometry.x.to_numpy() if len(puntos) else np.array([])
    pts_y = puntos.geometry.y.to_numpy() if len(puntos) else np.array([])

    retenidos: list[gpd.GeoDataFrame] = []
    resumen: list[pd.DataFrame] = []
    vinculos: list[pd.DataFrame] = []
    total_predios = 0
    total_area = 0.0
    escritos_todo = 0
    celdas_vacias = 0

    for i, celda in enumerate(celdas, start=1):
        if progreso:
            pct = pct_ini + int((pct_fin - pct_ini) * i / max(len(celdas), 1))
            progreso(pct, f"Catastro: celda {i:,} de {len(celdas):,}")

        c0, c1, c2, c3 = celda
        bb = (c0 - margen, c1 - margen, c2 + margen, c3 + margen)
        trozos: list[gpd.GeoDataFrame] = []
        for capa in capas_uso:
            try:
                kw: dict[str, Any] = {"bbox": bb}
                if capa:
                    kw["layer"] = capa
                t = cat.leer_vector(ruta_catastro, log=lambda _m: None, **kw)
            except Exception as exc:
                log(f"   ⚠ Celda {i} omitida en «{capa or ruta_catastro.name}»: {exc}")
                continue
            if len(t):
                t["origen_capa"] = capa or ruta_catastro.stem
                trozos.append(t)

        if not trozos:
            celdas_vacias += 1
            continue

        pred = gpd.GeoDataFrame(pd.concat(trozos, ignore_index=True), crs=trozos[0].crs)
        pred = _asegurar_valido(pred)
        pred = _solo_poligonos(pred)
        if not len(pred):
            celdas_vacias += 1
            continue
        if str(pred.crs) != CRS_METRIC:
            pred = pred.to_crs(CRS_METRIC)

        # Un predio pertenece a la celda que contiene su centroide: así los que
        # cruzan el borde no se cuentan en las dos celdas vecinas.
        cen = pred.geometry.representative_point()
        dentro = (
            (cen.x >= c0) & (cen.x < c2) & (cen.y >= c1) & (cen.y < c3)
        ).to_numpy()
        pred = pred[dentro]
        if not len(pred):
            celdas_vacias += 1
            continue

        # La base repite el predio por cada derecho o propietario, con la misma
        # geometría: sin colapsar por código el área se contaría varias veces.
        col_cod = _col_si_existe(pred, cat.CANDIDATOS_CODIGO) or "codigo"
        if col_cod != "codigo":
            pred = pred.rename(columns={col_cod: "codigo"})
        if "codigo" not in pred.columns:
            pred["codigo"] = pd.NA
        pred["codigo"] = pred["codigo"].astype("string").str.strip()
        pred = pred.drop_duplicates(subset=["codigo"], keep="first")
        pred = pred.reset_index(drop=True)
        pred["__CID__"] = pred.index.astype("int64")
        pred["AREA_CAT_H"] = pred.geometry.area / 10_000.0

        # Las bandas se recortan a la celda antes de cruzarlas. Sin recortar,
        # cada prueba geométrica se hace contra un polígono de cientos de
        # vértices que abarca toda la región; dentro de una celda de 20 km el
        # contorno queda con unas pocas decenas. El margen holgado evita que un
        # predio grande sobresalga del recorte.
        mmi_celda = gpd.clip(mmi, box(c0 - 5_000, c1 - 5_000, c2 + 5_000, c3 + 5_000))
        mmi_celda = _solo_poligonos(mmi_celda)
        if not len(mmi_celda):
            celdas_vacias += 1
            continue

        bandas_pred = _banda_dominante_por_poligono(pred, mmi_celda)
        if not len(bandas_pred):
            celdas_vacias += 1
            continue
        pred = pred.merge(bandas_pred, on="__CID__", how="inner")
        if not len(pred):
            celdas_vacias += 1
            continue

        pred["COD_DIVI"] = pred["codigo"].str.slice(0, 5)
        pred["COD_DIVI"] = pred["COD_DIVI"].where(
            pred["COD_DIVI"].str.fullmatch(r"\d{5}").fillna(False), pd.NA
        )

        total_predios += len(pred)
        total_area += float(pred["AREA_CAT_H"].sum())
        resumen.append(
            pred.groupby(["COD_DIVI", "MMI_MAY"], dropna=False, as_index=False)
            .agg(PREDIOS=("codigo", "size"), AREA_HA=("AREA_CAT_H", "sum"))
        )

        if exportar_todo and ruta_todos is not None:
            salida_todo = pred.drop(columns=["__CID__"])
            salida_todo = _agregar_columnas_mmi(salida_todo, "MMI_MAY")
            try:
                import pyogrio

                pyogrio.write_dataframe(
                    salida_todo,
                    str(ruta_todos),
                    layer="predios_afectados",
                    append=escritos_todo > 0,
                )
                escritos_todo += len(salida_todo)
            except Exception as exc:
                log(f"   ⚠ No se pudo anexar la celda {i} a la capa completa: {exc}")

        # --- Predios que contienen un punto del censo bovino -----------------
        if len(puntos):
            en_celda = (
                (pts_x >= c0 - margen) & (pts_x < c2 + margen)
                & (pts_y >= c1 - margen) & (pts_y < c3 + margen)
            )
            if en_celda.any():
                sub_pts = puntos[en_celda]
                enlace = gpd.sjoin(
                    sub_pts[[COL_CODIGO_SIT, "geometry"]] if COL_CODIGO_SIT in sub_pts.columns
                    else sub_pts[["geometry"]],
                    pred[["__CID__", "codigo", "AREA_CAT_H", "MMI_MAY", "MMI_MAX", "geometry"]],
                    how="inner",
                    predicate="within",
                )
                if len(enlace):
                    cols_enl = [
                        c for c in (COL_CODIGO_SIT, "codigo", "AREA_CAT_H", "MMI_MAY", "MMI_MAX")
                        if c in enlace.columns
                    ]
                    v = pd.DataFrame(enlace[cols_enl]).copy()
                    v = v.rename(
                        columns={
                            "codigo": "COD_CATAST",
                            "MMI_MAY": "MMI_CAT_MAY",
                            "MMI_MAX": "MMI_CAT_MAX",
                        }
                    )
                    v["__idx_pt__"] = enlace.index
                    vinculos.append(v)
                    con_punto = pred[pred["__CID__"].isin(enlace["__CID__"].unique())]
                    if len(con_punto):
                        retenidos.append(con_punto.drop(columns=["__CID__"]).copy())

    log(f"   → {total_predios:,} predios catastrales dentro de la huella")
    log(f"   → {total_area:,.0f} ha de terreno catastral expuesto")
    if celdas_vacias:
        log(f"   · {celdas_vacias:,} celdas sin cobertura catastral")
    if exportar_todo and escritos_todo:
        log(f"   → Capa completa de predios: {escritos_todo:,} registros escritos")

    predios_bov = gpd.GeoDataFrame(geometry=[], crs=CRS_METRIC)
    if retenidos:
        predios_bov = gpd.GeoDataFrame(
            pd.concat(retenidos, ignore_index=True), crs=CRS_METRIC
        )
        predios_bov = predios_bov.drop_duplicates(subset=["codigo"], keep="first")
        predios_bov = _agregar_columnas_mmi(predios_bov, "MMI_MAY").reset_index(drop=True)
        log(f"   → {len(predios_bov):,} predios catastrales con al menos un punto del censo")

    df_resumen = (
        pd.concat(resumen, ignore_index=True)
        .groupby(["COD_DIVI", "MMI_MAY"], dropna=False, as_index=False)
        .agg(PREDIOS=("PREDIOS", "sum"), AREA_HA=("AREA_HA", "sum"))
        if resumen
        else pd.DataFrame(columns=["COD_DIVI", "MMI_MAY", "PREDIOS", "AREA_HA"])
    )
    df_vinculos = (
        pd.concat(vinculos, ignore_index=True)
        if vinculos
        else pd.DataFrame(columns=["__idx_pt__", "COD_CATAST"])
    )

    return {
        "predios_con_bovinos": predios_bov,
        "resumen": df_resumen,
        "vinculos": df_vinculos,
        "total_predios": total_predios,
        "total_area_ha": total_area,
        "celdas": len(celdas),
        "escritos_todo": escritos_todo,
    }


# ===========================================================================
# Exportación
# ===========================================================================

def _preparar_para_shp(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
    """Deja la tabla apta para el formato shapefile (nombres y tipos)."""
    out = gdf.copy()
    for col in out.columns:
        if col == "geometry":
            continue
        if pd.api.types.is_datetime64_any_dtype(out[col]):
            out[col] = out[col].dt.strftime("%Y-%m-%d")
        elif out[col].dtype == "object":
            # Las fechas de PostgreSQL llegan como datetime.date sueltos
            muestra = out[col].dropna()
            if len(muestra) and hasattr(muestra.iloc[0], "isoformat"):
                out[col] = out[col].map(lambda v: v.isoformat() if v is not None else None)
    return out


# Tope de filas del Excel de control. El formato admite 1.048.576, pero un
# libro de cientos de miles de filas tarda minutos en abrirse y deja de servir
# como tabla de revisión; pasado el tope se deja solo la capa geográfica.
LIMITE_FILAS_EXCEL = 200_000


def _escribir_reintentando(
    escribir: Callable[[], None],
    ruta: Path,
    *,
    log: Callable[[str], None] = _log_print,
    intentos: int = 4,
    espera: float = 4.0,
) -> bool:
    """Escribe un archivo tolerando que esté momentáneamente en uso.

    En este equipo los resultados caen en OneDrive y suelen mirarse en QGIS, así
    que el archivo puede estar bloqueado justo cuando toca reescribirlo. El
    bloqueo de la sincronización se suelta solo; el de QGIS no. Se reintenta
    unas veces y, si no cede, se avisa y se sigue con los demás productos: una
    capa bloqueada no debe tirar a la basura todo el análisis.
    """
    for intento in range(intentos):
        try:
            escribir()
            return True
        except PermissionError:
            if intento == intentos - 1:
                break
            log(
                f"   ⚠ {ruta.name} está en uso (¿abierto en QGIS, o OneDrive "
                f"sincronizando?); reintento {intento + 1} de {intentos - 1} "
                f"en {espera:.0f} s…"
            )
            time.sleep(espera)
    log(
        f"   ⚠ {ruta.name}: sigue en uso por otro programa y NO se actualizó. "
        "Ciérrelo y vuelva a correr el proceso; el resto de productos sí quedó."
    )
    return False


def _excel_de_control(
    tabla: pd.DataFrame,
    ruta_capa: Path,
    *,
    log: Callable[[str], None] = _log_print,
) -> Path | None:
    """Escribe la tabla de atributos de una capa como Excel a su lado.

    Es la convención con la que la USPL revisa cada producto: el shapefile para
    el mapa y un Excel del mismo nombre para leer y filtrar los atributos sin
    abrir un SIG.
    """
    ruta = ruta_capa.with_suffix(".xlsx")
    if len(tabla) > LIMITE_FILAS_EXCEL:
        log(
            f"   · {ruta.name}: {len(tabla):,} filas superan el tope de "
            f"{LIMITE_FILAS_EXCEL:,}; se deja solo la capa geográfica"
        )
        return None
    def escribir() -> None:
        tabla.to_excel(ruta, index=False, sheet_name=ruta_capa.stem[:31])

    try:
        if not _escribir_reintentando(escribir, ruta, log=log):
            return None
    except Exception as exc:
        log(f"   ⚠ No se pudo escribir {ruta.name}: {exc}")
        return None
    log(f"   ✓ {ruta.name}  ({len(tabla):,} filas)")
    return ruta


def exportar_capa(
    gdf: gpd.GeoDataFrame,
    ruta: Path,
    *,
    excel: bool = True,
    log: Callable[[str], None] = _log_print,
) -> Path | None:
    """Escribe una capa en shapefile (o GeoPackage) y su Excel de control."""
    if gdf is None or not len(gdf):
        log(f"   · {ruta.name}: sin registros, no se escribe")
        return None
    ruta.parent.mkdir(parents=True, exist_ok=True)
    salida = _preparar_para_shp(gdf)
    if ruta.suffix.lower() == ".shp":
        largos = [c for c in salida.columns if c != "geometry" and len(str(c)) > 10]
        if largos:
            log(f"   ⚠ {ruta.name}: nombres recortados a 10 caracteres → {', '.join(largos)}")

        def escribir() -> None:
            salida.to_file(ruta, driver="ESRI Shapefile", encoding="utf-8")
    else:
        def escribir() -> None:
            salida.to_file(ruta, driver="GPKG", layer=ruta.stem)

    capa_ok = _escribir_reintentando(escribir, ruta, log=log)
    if capa_ok:
        log(f"   ✓ {ruta.name}  ({len(salida):,} registros)")

    # El Excel de control se intenta aunque la capa haya quedado bloqueada: son
    # productos independientes, y si el SIG tiene la capa abierta es justo
    # cuando más falta hace la tabla para revisar.
    libro = None
    if excel:
        libro = _excel_de_control(
            pd.DataFrame(salida.drop(columns="geometry")), ruta, log=log
        )
    return ruta if (capa_ok or libro is not None) else None


def _leer_con_bbox(
    ruta: str | Path,
    huella,
    *,
    nombre: str,
    layer: str | None = None,
    margen: float = 2_000.0,
    log: Callable[[str], None] = _log_print,
) -> gpd.GeoDataFrame:
    """Lee de una capa solo lo que cae en la caja de la huella, en su propio CRS."""
    import pyogrio

    minx, miny, maxx, maxy = huella.bounds
    caja = box(minx - margen, miny - margen, maxx + margen, maxy + margen)
    kw: dict[str, Any] = {}
    if layer:
        kw["layer"] = layer
    try:
        info = pyogrio.read_info(str(ruta), **kw)
        crs_capa = info.get("crs") or CRS_METRIC
        bb = gpd.GeoSeries([caja], crs=CRS_METRIC).to_crs(crs_capa).total_bounds
        kw["bbox"] = tuple(float(v) for v in bb)
    except Exception as exc:
        log(f"   ⚠ {nombre}: no se pudo aplicar el filtro por caja ({exc}); se lee completa.")

    gdf = cat.leer_vector(ruta, log=log, **kw)
    log(f"   · {nombre}: {len(gdf):,} registros leídos en la caja de la huella")
    return gdf


def _agregar_por_banda(piezas: list[gpd.GeoDataFrame]) -> pd.DataFrame:
    """Suma área y población de las piezas cortadas, por banda de intensidad."""
    utiles = [p for p in piezas if p is not None and len(p)]
    if not utiles:
        return pd.DataFrame()
    filas = []
    for p in utiles:
        cols = {"AREA_HA": "sum"}
        for _, etiqueta in POBLACION_DANE:
            col = col_afectada(etiqueta)
            if col in p.columns:
                cols[col] = "sum"
        filas.append(pd.DataFrame(p.drop(columns="geometry")).groupby("MMI").agg(cols))
    total = pd.concat(filas).groupby(level=0).sum().reset_index()
    return total.sort_values("MMI", ascending=False)


def _agregar_por_municipio(piezas: list[gpd.GeoDataFrame]) -> pd.DataFrame:
    """Población expuesta por municipio, sumando secciones rurales y urbanas."""
    utiles = [
        p for p in piezas
        if p is not None and len(p) and "COD_DIVI" in p.columns
    ]
    if not utiles:
        return pd.DataFrame()
    filas = []
    for p in utiles:
        cols = {"AREA_HA": "sum"}
        for _, etiqueta in POBLACION_DANE:
            col = col_afectada(etiqueta)
            if col in p.columns:
                cols[col] = "sum"
        filas.append(pd.DataFrame(p.drop(columns="geometry")).groupby("COD_DIVI").agg(cols))
    return pd.concat(filas).groupby(level=0).sum().reset_index()


def _asignar_divipola_a_puntos(
    pts: gpd.GeoDataFrame, municipios: gpd.GeoDataFrame
) -> gpd.GeoDataFrame:
    """Añade COD_DIVI / DEPARTAMENTO / MUNICIPIO_MGN al punto por ubicación."""
    if not len(pts) or municipios is None or not len(municipios):
        return pts
    cols = [
        c for c in ("COD_DIVI", "DPTO_NOMB", "MPIO_NOMB")
        if c in municipios.columns
    ]
    if not cols:
        return pts
    out = pts.drop(columns=[c for c in cols if c in pts.columns], errors="ignore")
    unido = gpd.sjoin(
        out, municipios[cols + ["geometry"]], how="left", predicate="within"
    )
    unido = unido[~unido.index.duplicated(keep="first")]
    return gpd.GeoDataFrame(
        unido.drop(columns=["index_right"], errors="ignore"),
        geometry="geometry",
        crs=pts.crs,
    )


# ===========================================================================
# Proceso principal
# ===========================================================================

def analizar_afectaciones_sismo(
    ruta_sismo: str | Path,
    carpeta_salida: str | Path,
    *,
    ruta_secciones_rurales: str | Path | None = None,
    ruta_secciones_urbanas: str | Path | None = None,
    ruta_municipios: str | Path | None = None,
    ruta_bovinos: str | Path | None = None,
    ruta_catastro: str | Path | None = None,
    capas_catastro: Sequence[str] | None = None,
    ruta_plantas: str | Path | None = None,
    estados_planta: Sequence[str] = ESTADOS_PLANTA_DEFECTO,
    usar_bd_plantas: bool = True,
    exportar_catastro_completo: bool = False,
    tam_celda: float = 20_000.0,
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
) -> dict[str, Any]:
    """Ejecuta el análisis completo de afectación por sismo.

    Solo `ruta_sismo` y `carpeta_salida` son obligatorias: cada capa que se
    omita simplemente no genera su producto, de modo que se puede correr un
    análisis parcial (por ejemplo, solo secciones y plantas) mientras llega el
    resto de la información.
    """
    def _prog(pct: int, texto: str = "") -> None:
        if progreso:
            progreso(max(0, min(100, pct)), texto)

    t0 = time.time()
    salida = Path(carpeta_salida)
    salida.mkdir(parents=True, exist_ok=True)
    marca = datetime.now().strftime("%Y%m%d_%H%M%S")
    productos: dict[str, str] = {}
    archivos_control: list[tuple[str, str, int]] = []
    columnas_por_archivo: dict[str, list[str]] = {}

    def _exportar(gdf: gpd.GeoDataFrame, ruta: Path, **kw: Any) -> Path | None:
        """Exporta la capa, anota su Excel de control y sus columnas.

        El inventario de columnas alimenta el diccionario de datos del informe:
        así solo se documentan las columnas que esta corrida realmente produjo.
        """
        kw.setdefault("log", log)
        escrita = exportar_capa(gdf, ruta, **kw)
        if escrita is not None:
            columnas_por_archivo[escrita.name] = [
                str(c) for c in gdf.columns if c != "geometry"
            ]
            libro = escrita.with_suffix(".xlsx")
            if libro.exists():
                archivos_control.append((escrita.name, libro.name, len(gdf)))
        return escrita

    # ---- 1. Huella de intensidad instrumental ----
    _prog(2, "Cargando intensidad instrumental…")
    log("① Cargando la intensidad instrumental del sismo (ShakeMap)…")
    mmi, bandas = cargar_intensidad(ruta_sismo, log=log)
    huella = union_all(mmi.geometry.values)
    area_huella_ha = huella.area / 10_000.0
    log(f"   → Huella total: {area_huella_ha / 100:,.0f} km² ({area_huella_ha:,.0f} ha)")

    huella_out = mmi.copy()
    huella_out["AREA_HA"] = (huella_out.geometry.area / 10_000.0).round(4)
    huella_out = _agregar_columnas_mmi(huella_out, "MMI")
    productos["huella"] = str(
        _exportar(huella_out, salida / "HUELLA_SISMO_INTENSIDAD.shp", log=log) or ""
    )

    # ---- 2. Nombres de departamento y municipio ----
    tabla_mpio = tabla_municipios(ruta_municipios, log=log)

    # ---- 3. Municipios ----
    _prog(8, "Cruzando municipios…")
    municipios_afe = gpd.GeoDataFrame(geometry=[], crs=CRS_METRIC)
    if ruta_municipios and Path(ruta_municipios).exists():
        log("② Cruzando municipios (MGN-DANE)…")
        mun = _leer_con_bbox(ruta_municipios, huella, nombre="municipios", log=log)
        mun = _solo_poligonos(_asegurar_valido(mun))
        mun = _a_crs_metrico(mun, "municipios", log)
        mun = _pegar_nombres(mun, tabla_mpio)
        campos_mun = [c for c in MGN_MPIO_ID if c in mun.columns]
        municipios_afe, _ = cruzar_poligonos(
            mun, mmi, bandas,
            nombre="municipios", campos_id=campos_mun, campos_pob=[], log=log,
        )
    else:
        log("② Municipios: no se indicó la capa, se omite.")

    # ---- 4. Secciones rurales y urbanas ----
    secciones: dict[str, gpd.GeoDataFrame] = {}
    piezas_secciones: list[gpd.GeoDataFrame] = []
    plan = [
        ("rurales", ruta_secciones_rurales, "SECCIONES_RURALES_AFECTADAS", 14),
        ("urbanas", ruta_secciones_urbanas, "SECCIONES_URBANAS_AFECTADAS", 24),
    ]
    for clave, ruta, nombre_out, pct in plan:
        if not ruta or not Path(ruta).exists():
            log(f"③ Secciones {clave}: no se indicó la capa, se omite.")
            continue
        _prog(pct, f"Cruzando secciones {clave}…")
        log(f"③ Cruzando secciones {clave} del MGN-DANE…")
        sec = _leer_con_bbox(ruta, huella, nombre=f"secciones {clave}", log=log)
        sec = _solo_poligonos(_asegurar_valido(sec))
        sec = _a_crs_metrico(sec, f"secciones {clave}", log)
        sec = _pegar_nombres(sec, tabla_mpio)
        ids, pobl = _campos_utiles(sec)
        res, piezas = cruzar_poligonos(
            sec, mmi, bandas,
            nombre=f"secciones {clave}", campos_id=ids, campos_pob=pobl, log=log,
        )
        secciones[clave] = res
        if len(piezas):
            piezas_secciones.append(piezas)
        productos[f"secciones_{clave}"] = str(
            _exportar(res, salida / f"{nombre_out}.shp", log=log) or ""
        )
        productos[f"piezas_{clave}"] = str(
            _exportar(piezas, salida / f"{nombre_out}_PIEZAS.shp", log=log) or ""
        )

    # ---- 5. Plantas de leche ----
    _prog(34, "Cruzando plantas de leche…")
    plantas_afe = gpd.GeoDataFrame(geometry=[], crs=CRS_METRIC)
    plantas_sin_ubicar = pd.DataFrame()
    try:
        if ruta_plantas and Path(str(ruta_plantas)).exists():
            log("④ Cargando plantas de leche desde la capa indicada…")
            plantas = cat.leer_vector(ruta_plantas, log=log)
        elif usar_bd_plantas:
            log(f"④ Cargando plantas de leche desde «{VISTA_PLANTAS}»…")
            log(f"   Estados solicitados: {', '.join(estados_planta)}")
            plantas = cargar_plantas_bd(estados_planta, log=log)
            plantas_sin_ubicar = plantas.attrs.get("sin_ubicar", pd.DataFrame())
        else:
            plantas = gpd.GeoDataFrame(geometry=[], crs="EPSG:4326")
            log("④ Plantas de leche: omitidas por configuración.")

        if len(plantas):
            plantas = _puntos_simples(_asegurar_valido(plantas))
            plantas = _a_crs_metrico(plantas, "plantas", log)
            plantas_afe = cruzar_puntos(plantas, mmi, nombre="plantas de leche", log=log)
            plantas_afe = _asignar_divipola_a_puntos(plantas_afe, municipios_afe)
            productos["plantas"] = str(
                _exportar(plantas_afe, salida / "PLANTAS_LECHE_AFECTADAS.shp", log=log) or ""
            )
            if len(plantas_afe) and "estado_pla" in plantas_afe.columns:
                for estado, n in plantas_afe["estado_pla"].value_counts().items():
                    log(f"     · {estado}: {n:,} plantas dentro de la huella")
    except Exception as exc:
        log(f"   ⚠ No se pudieron cargar las plantas: {exc}")
        log("     El resto del análisis continúa sin ellas.")

    # ---- 6. Puntos del censo bovino ----
    _prog(42, "Cruzando censo bovino…")
    bovinos_afe = gpd.GeoDataFrame(geometry=[], crs=CRS_METRIC)
    col_anim: str | None = None
    especies_presentes: list[tuple[str, str]] = []
    if ruta_bovinos and Path(ruta_bovinos).exists():
        log("⑤ Cruzando puntos del censo bovino…")
        capa_bov = None
        if cat.es_geopaquete(ruta_bovinos):
            try:
                import pyogrio

                capas_b = pyogrio.list_layers(str(ruta_bovinos))
                capa_bov = str(capas_b[0][0]) if len(capas_b) else None
            except Exception:
                capa_bov = None
        bov = _leer_con_bbox(
            ruta_bovinos, huella, nombre="censo bovino", layer=capa_bov, log=log
        )
        bov = _puntos_simples(_asegurar_valido(bov))
        bov = _a_crs_metrico(bov, "censo bovino", log)
        col_anim = _col_si_existe(bov, CANDIDATOS_ANIMALES)
        especies_presentes = [
            (real, etiq) for col, etiq in ESPECIES if (real := _col_si_existe(bov, [col]))
        ]
        if col_anim:
            log(f"   Total de animales tomado de «{col_anim}»")
        bovinos_afe = cruzar_puntos(bov, mmi, nombre="censo bovino", log=log)
        bovinos_afe = _asignar_divipola_a_puntos(bovinos_afe, municipios_afe)
    else:
        log("⑤ Censo bovino: no se indicó la capa, se omite.")

    # ---- 7. Catastro ----
    catastro: dict[str, Any] = {}
    if ruta_catastro and Path(ruta_catastro).exists():
        log("⑥ Recorriendo el catastro por celdas sobre la huella…")
        ruta_todos = salida / "PREDIOS_CATASTRALES_AFECTADOS.gpkg"
        if exportar_catastro_completo and ruta_todos.exists():
            ruta_todos.unlink()
        catastro = cruzar_catastro(
            ruta_catastro, mmi, huella, bovinos_afe,
            capas=capas_catastro,
            tam_celda=tam_celda,
            exportar_todo=exportar_catastro_completo,
            ruta_todos=ruta_todos,
            log=log, progreso=progreso, pct_ini=45, pct_fin=85,
        )
        predios_bov = catastro.get("predios_con_bovinos")
        if predios_bov is not None and len(predios_bov):
            predios_bov = _pegar_nombres(predios_bov, tabla_mpio)
            catastro["predios_con_bovinos"] = predios_bov
            productos["predios_catastrales"] = str(
                _exportar(
                    predios_bov, salida / "PREDIOS_CATASTRALES_CON_BOVINOS.gpkg", log=log
                ) or ""
            )
        if exportar_catastro_completo and catastro.get("escritos_todo"):
            productos["predios_todos"] = str(ruta_todos)

        # Pegar el predio catastral a cada punto del censo
        vinc = catastro.get("vinculos")
        if vinc is not None and len(vinc) and len(bovinos_afe):
            v = vinc.drop_duplicates(subset=["__idx_pt__"], keep="first").set_index("__idx_pt__")
            for col in ("COD_CATAST", "AREA_CAT_H", "MMI_CAT_MAY", "MMI_CAT_MAX"):
                if col in v.columns:
                    bovinos_afe[col] = bovinos_afe.index.map(v[col])
            n_con = int(bovinos_afe["COD_CATAST"].notna().sum()) if "COD_CATAST" in bovinos_afe else 0
            log(
                f"   → {n_con:,} de {len(bovinos_afe):,} puntos del censo quedaron "
                f"vinculados a un predio catastral "
                f"({len(bovinos_afe) - n_con:,} sin cobertura catastral)"
            )
    else:
        log("⑥ Catastro: no se indicó la capa, se omite.")

    # ---- 8. Exportar el censo bovino ya enriquecido ----
    if len(bovinos_afe):
        _prog(87, "Exportando censo bovino…")
        renombres = {
            "DEPARTAMEN": "DEPTO",
            "NOMBRE_PREDIO": "PREDIO_NOM",
            "OFICINA_LOCAL": "OFI_LOCAL",
            "CODIGO_RUV": "COD_RUV",
            "MMI_CAT_MAY": "MMI_CAT",
            "MMI_CAT_MAX": "MMI_CATMAX",
        }
        cols_bov = [c for c in CENSO_ID if c in bovinos_afe.columns]
        cols_bov += [c for c, _ in especies_presentes]
        if col_anim and col_anim not in cols_bov:
            cols_bov.append(col_anim)
        cols_bov += [
            c for c in (
                "COD_DIVI", "DPTO_NOMB", "MPIO_NOMB",
                "MMI", "NIVEL_MMI", "DESC_MMI", "DANO_MMI",
                "COD_CATAST", "AREA_CAT_H", "MMI_CAT_MAY", "MMI_CAT_MAX",
            )
            if c in bovinos_afe.columns
        ]
        cols_bov = list(dict.fromkeys(cols_bov))
        bov_out = bovinos_afe[cols_bov + ["geometry"]].copy()
        for orig, etiq in especies_presentes:
            renombres[orig] = etiq.upper()[:10]
        if col_anim and col_anim not in renombres:
            renombres[col_anim] = "ANIMALES"
        bov_out = bov_out.rename(columns=renombres)
        productos["bovinos"] = str(
            _exportar(bov_out, salida / "PREDIOS_BOVINOS_AFECTADOS.shp", log=log) or ""
        )

    # ---- 9. Municipios: se les pega el conteo de todo lo demás ----
    _prog(89, "Consolidando por municipio…")
    pob_mpio = _agregar_por_municipio(piezas_secciones)
    if len(municipios_afe):
        if len(pob_mpio):
            municipios_afe = municipios_afe.merge(
                pob_mpio.drop(columns=["AREA_HA"], errors="ignore"),
                on="COD_DIVI", how="left",
            )
        res_cat = catastro.get("resumen")
        if res_cat is not None and len(res_cat):
            g = res_cat.groupby("COD_DIVI", as_index=False).agg(
                PREDIOS_CA=("PREDIOS", "sum"), AREA_CAT_H=("AREA_HA", "sum")
            )
            municipios_afe = municipios_afe.merge(g, on="COD_DIVI", how="left")
        if len(bovinos_afe) and "COD_DIVI" in bovinos_afe.columns:
            tmp = pd.DataFrame(bovinos_afe.drop(columns="geometry"))
            agg: dict[str, Any] = {"PTOS_BOV": ("COD_DIVI", "size")}
            for real, etiq in especies_presentes:
                tmp[real] = _num_series(tmp[real])
                agg[etiq.upper()[:10]] = (real, "sum")
            g = tmp.groupby("COD_DIVI", as_index=False).agg(**agg)
            municipios_afe = municipios_afe.merge(g, on="COD_DIVI", how="left")
        if len(plantas_afe) and "COD_DIVI" in plantas_afe.columns:
            tmp = pd.DataFrame(plantas_afe.drop(columns="geometry"))
            g = tmp.groupby("COD_DIVI", as_index=False).size()
            g = g.rename(columns={"size": "PLANTAS"})
            if "estado_pla" in tmp.columns:
                piv = (
                    tmp.pivot_table(
                        index="COD_DIVI", columns="estado_pla",
                        values="planta_id" if "planta_id" in tmp.columns else "estado_pla",
                        aggfunc="count",
                    )
                    .fillna(0)
                    .astype("int64")
                )
                # «No registrada» → PL_NOREGIS: sin espacios ni tildes, que en
                # un nombre de campo de shapefile son un estorbo.
                piv.columns = [
                    "PL_" + re.sub(r"[^A-Z0-9]", "", str(c).upper())[:7]
                    for c in piv.columns
                ]
                g = g.merge(piv.reset_index(), on="COD_DIVI", how="left")
            municipios_afe = municipios_afe.merge(g, on="COD_DIVI", how="left")

        nuevas = [
            c for c in municipios_afe.columns
            if c not in ("geometry",) and municipios_afe[c].dtype.kind in "fiu"
        ]
        municipios_afe[nuevas] = municipios_afe[nuevas].fillna(0)
        municipios_afe = gpd.GeoDataFrame(
            municipios_afe, geometry="geometry", crs=CRS_METRIC
        ).sort_values(["MMI_MAY", "AREA_AFE"], ascending=[False, False])
        productos["municipios"] = str(
            _exportar(municipios_afe, salida / "MUNICIPIOS_AFECTADOS.shp", log=log) or ""
        )

    # ---- 10. Excel para la jefatura ----
    _prog(93, "Escribiendo el Excel…")
    log("⑦ Escribiendo el libro de Excel…")
    ruta_excel = salida / f"AFECTACION_SISMO_{marca}.xlsx"

    por_banda = _agregar_por_banda(piezas_secciones)
    if len(por_banda):
        por_banda = _agregar_columnas_mmi(por_banda, "MMI")
    # Área de la huella por banda (independiente de las secciones)
    area_banda = (
        pd.DataFrame(huella_out.drop(columns="geometry"))
        .groupby("MMI", as_index=False)["AREA_HA"].sum()
        .rename(columns={"AREA_HA": "AREA_HUELLA_HA"})
    )
    if len(por_banda):
        por_banda = area_banda.merge(por_banda, on="MMI", how="outer")
    else:
        por_banda = _agregar_columnas_mmi(area_banda, "MMI")
    # Conteos por banda de los puntos y predios. El censo trae siete especies,
    # no solo bovinos: reportar únicamente el ciclo de aftosa deja por fuera
    # búfalos, ovinos, caprinos, equinos y porcinos, que en una zona lechera
    # pesan lo suyo. «ANIMALES» es la suma de todas.
    ganaderia = pd.DataFrame()
    animales_todas = 0
    if len(bovinos_afe):
        tabla_bov = pd.DataFrame(bovinos_afe.drop(columns="geometry"))
        g = tabla_bov.groupby("MMI").size()
        por_banda["PTOS_BOVINOS"] = por_banda["MMI"].map(g).fillna(0).astype("int64")

        total_banda = np.zeros(len(por_banda), dtype="float64")
        filas_esp: list[dict[str, Any]] = []
        for real, etiqueta in especies_presentes:
            serie = _num_series(tabla_bov[real])
            por_b = serie.groupby(tabla_bov["MMI"]).sum()
            mapeado = por_banda["MMI"].map(por_b).fillna(0)
            total_banda = total_banda + mapeado.to_numpy(dtype="float64")
            fila: dict[str, Any] = {
                "ESPECIE": etiqueta.capitalize(),
                "PREDIOS_ESP": int((serie > 0).sum()),
                "ANIMALES": int(serie.sum()),
            }
            for banda in sorted(bandas, reverse=True):
                fila[f"MMI {banda:.1f}"] = int(por_b.get(banda, 0))
            filas_esp.append(fila)
            if real == col_anim:
                por_banda["BOVINOS"] = mapeado.astype("int64").values

        if filas_esp:
            ganaderia = (
                pd.DataFrame(filas_esp)
                .sort_values("ANIMALES", ascending=False)
                .reset_index(drop=True)
            )
            animales_todas = int(ganaderia["ANIMALES"].sum())
            por_banda["ANIMALES"] = total_banda.round(0).astype("int64")
        elif col_anim:
            ga = _num_series(tabla_bov[col_anim]).groupby(tabla_bov["MMI"]).sum()
            por_banda["ANIMALES"] = por_banda["MMI"].map(ga).fillna(0).astype("int64")
            animales_todas = int(por_banda["ANIMALES"].sum())
    if len(plantas_afe):
        g = pd.DataFrame(plantas_afe.drop(columns="geometry")).groupby("MMI").size()
        por_banda["PLANTAS"] = por_banda["MMI"].map(g).fillna(0).astype("int64")
    res_cat = catastro.get("resumen")
    if res_cat is not None and len(res_cat):
        g = res_cat.groupby("MMI_MAY")["PREDIOS"].sum()
        por_banda["PREDIOS_CATASTRALES"] = por_banda["MMI"].map(g).fillna(0).astype("int64")
    # El resumen se presenta en personas enteras. El prorrateo por sección se
    # guarda con decimales justamente para que estas sumas cuadren: redondear
    # antes de sumar descuadraba AF_PERSONA contra AF_HOMBRES + AF_MUJERES.
    cols_pob_res = [
        col_afectada(etiqueta) for _, etiqueta in POBLACION_DANE
        if col_afectada(etiqueta) in por_banda.columns
    ]
    if cols_pob_res:
        exactos = por_banda[cols_pob_res].fillna(0)
        enteros = exactos.round(0).astype("int64")
        # En el DANE STP27_PERS es exactamente hombres más mujeres. Redondeando
        # las tres columnas por separado el total puede quedar una persona
        # arriba o abajo, y en el reporte eso se lee como un error de cálculo.
        # Cuando los valores sin redondear confirman la identidad, el total se
        # presenta como la suma de sus partes.
        c_p = _COL_PERSONAS
        c_h, c_m = col_afectada("HOMBRES"), col_afectada("MUJERES")
        if {c_p, c_h, c_m} <= set(exactos.columns):
            coincide = (exactos[c_p] - exactos[c_h] - exactos[c_m]).abs() < 1.0
            enteros.loc[coincide, c_p] = (
                enteros.loc[coincide, c_h] + enteros.loc[coincide, c_m]
            )
        por_banda[cols_pob_res] = enteros
    por_banda = por_banda.sort_values("MMI", ascending=False)

    def _sin_geom(gdf: gpd.GeoDataFrame | None) -> pd.DataFrame:
        if gdf is None or not len(gdf):
            return pd.DataFrame()
        return pd.DataFrame(gdf.drop(columns="geometry"))

    nivel_max = clasificar_mmi(bandas[-1])
    bovinos_total = (
        int(_num_series(bovinos_afe[col_anim]).sum())
        if len(bovinos_afe) and col_anim else 0
    )
    # `animales_todas` suma las siete especies; `bovinos_total` solo el
    # ciclo de aftosa. No son lo mismo y el informe los distingue.
    animales_total = animales_todas or bovinos_total
    personas_total = (
        int(por_banda[_COL_PERSONAS].sum()) if _COL_PERSONAS in por_banda.columns else 0
    )
    plantas_por_estado = (
        plantas_afe["estado_pla"].value_counts().to_dict()
        if len(plantas_afe) and "estado_pla" in plantas_afe.columns else {}
    )

    metodologia = pd.DataFrame(
        {
            "Concepto": [
                "Intensidad instrumental",
                "Banda dominante (MMI_MAY)",
                "Banda máxima (MMI_MAX)",
                "Escala Mercalli (NIVEL_MMI)",
                "Columnas I2_2_HA, I3_4_HA…",
                "AREA_TOT / AREA_AFE / PCT_AFE",
                "Población expuesta (AF_PERSONA…)",
                "Animales expuestos",
                "Punto (planta o censo bovino)",
                "Predio catastral expuesto",
                "Predios repetidos por código",
                "Predios catastrales exportados",
                "Plantas sin coordenadas",
                "Hoja «Por_intensidad»",
                "Excel de control por capa",
                "CRS de cálculo",
            ],
            "Definición": [
                "Huella del ShakeMap (USGS/SGC): polígonos de igual intensidad "
                "Mercalli instrumental. El valor se lee del campo detectado "
                "automáticamente (PARAMVALUE en mi.shp).",
                "Banda que aporta más área dentro del polígono. Es la regla "
                "«afectación según el valor de la mayor área afectada». Si dos "
                "bandas empatan en área, gana la más alta.",
                "Banda más alta que toca el polígono, aunque aporte poca área. "
                "Para una alerta importa el peor caso, no solo el mayoritario.",
                "Traducción del valor MMI a la escala de Mercalli Modificada "
                "redondeando al entero más cercano, que es como se publica la "
                "intensidad: 2.4 → II, 2.6 → III.",
                "Hectáreas del polígono que caen en cada banda de intensidad. "
                "Suman AREA_AFE.",
                "Área total del polígono, área dentro de la huella y su "
                "porcentaje. En un sismo la huella es continua, así que el "
                "porcentaje suele ser 100 %: lo que informa es la banda, no el área.",
                "Población, viviendas y hogares del censo DANE 2018 de la "
                "sección, repartidos en proporción al área que aporta cada "
                "banda: AF_X = X × PCT_AFE / 100. Es una estimación de "
                "exposición, no un conteo de daños. Cada columna sale de su "
                "campo del MGN-DANE: AF_PERSONA de STP27_PERS, AF_HOMBRES de "
                "STP32_1_SE, AF_MUJERES de STP32_2_SE, AF_VIVIEND de "
                "STVIVIENDA y AF_HOGARES de TSP16_HOG. En el DANE STP27_PERS "
                "es exactamente hombres más mujeres, así que AF_PERSONA debe "
                "cuadrar con AF_HOMBRES + AF_MUJERES; por eso el prorrateo se "
                "guarda con dos decimales y no en personas enteras: "
                "redondeando cada columna por separado los errores se acumulan "
                "y el total se desviaba unas cuantas personas.",
                "Suma de TODAS las especies del censo del ICA que hay en los "
                "predios dentro de la huella: bovinos, bufalinos, equinos, "
                "porcinos, ovinos, caprinos y otras. La hoja «Ganadería por "
                "especie» las abre una por una y por banda de intensidad. Ojo: "
                "«Bovinos» es solo el ciclo de aftosa y no equivale al total.",
                "Se le asigna la banda del polígono de intensidad que lo "
                "contiene. Si cae sobre el borde de dos bandas, se toma la más alta.",
                "Polígono catastral dentro de la huella, con su banda dominante. "
                "Se cuenta en la celda de la malla que contiene su punto "
                "representativo, para no contarlo dos veces.",
                "La base catastral repite el predio por cada derecho o "
                "propietario, con la misma geometría. Se deja un solo registro "
                "por código; sin colapsar, el área se contaría varias veces.",
                "Por defecto solo se exporta la geometría de los predios que "
                "contienen un punto del censo bovino: la huella de un sismo "
                "abarca más de un millón de predios y exportarlos todos pesa "
                "varios GB. El total sí se reporta como conteo y área.",
                "Plantas de los estados solicitados que no tienen coordenadas "
                "en la vista y por lo tanto no se pueden ubicar dentro de la "
                "huella. Se listan aparte para que se puedan georreferenciar.",
                "Cada fila es una banda de intensidad. El área de la huella es "
                "la del ShakeMap; el resto de columnas son los elementos cuya "
                "banda dominante es esa, así que sí se pueden sumar.",
                "Cada capa exportada lleva al lado un Excel del mismo nombre "
                "con su tabla de atributos completa, para revisarla y filtrarla "
                "sin abrir un SIG. Este libro es el resumen; el detalle fila a "
                "fila está en esos archivos, listados en la hoja «Archivos». "
                "Una capa de más de "
                f"{LIMITE_FILAS_EXCEL:,} filas no genera Excel: a ese tamaño "
                "el libro tarda minutos en abrir y deja de servir para revisar.",
                f"{CRS_METRIC} (MAGNA-SIRGAS Origen Nacional, metros → hectáreas).",
            ],
        }
    )

    # El detalle fila a fila de cada capa vive en su propio Excel de control,
    # junto al shapefile. Este libro es el informe para jefatura: portada con
    # cifras clave, metodología y diccionario de datos. Ver `reporte_excel_sismo`.
    catastro_mpio = pd.DataFrame()
    if res_cat is not None and len(res_cat):
        catastro_mpio = _agregar_columnas_mmi(res_cat.copy(), "MMI_MAY")
        if len(tabla_mpio):
            catastro_mpio = catastro_mpio.merge(tabla_mpio, on="COD_DIVI", how="left")
        orden_cat = [
            c for c in ("DPTO_NOMB", "MPIO_NOMB", "COD_DIVI", "MMI_MAY", "NIVEL_MMI",
                        "DESC_MMI", "PREDIOS", "AREA_HA")
            if c in catastro_mpio.columns
        ]
        catastro_mpio = catastro_mpio[orden_cat].sort_values(
            ["MMI_MAY", "PREDIOS"], ascending=[False, False]
        )

    import reporte_excel_sismo as reporte  # noqa: PLC0415  (módulo hermano)

    reporte.escribir_libro(
        ruta_excel,
        contexto={
            "archivo_sismo": Path(ruta_sismo).name,
            "fecha_proceso": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "carpeta": str(salida),
            "bandas": bandas,
            "nivel_max": nivel_max,
            "area_huella_km2": round(area_huella_ha / 100, 2),
            "n_municipios": len(municipios_afe),
            "n_sec_rurales": len(secciones.get("rurales", [])),
            "n_sec_urbanas": len(secciones.get("urbanas", [])),
            "personas": personas_total,
            "n_plantas": len(plantas_afe),
            "plantas_por_estado": {str(k): int(v) for k, v in plantas_por_estado.items()},
            "n_plantas_sin_coord": len(plantas_sin_ubicar),
            "n_bovinos": len(bovinos_afe),
            "bovinos": bovinos_total,
            "animales": animales_total,
            "especies": {
                str(r.ESPECIE): int(r.ANIMALES) for r in ganaderia.itertuples()
            } if len(ganaderia) else {},
            "n_predios": int(catastro.get("total_predios", 0)),
            "area_catastral_ha": round(float(catastro.get("total_area_ha", 0.0)), 2),
            "n_predios_con_bovinos": len(catastro.get("predios_con_bovinos", [])),
            "crs": CRS_METRIC,
            "segundos": round(time.time() - t0, 1),
        },
        por_banda=por_banda,
        municipios=_sin_geom(municipios_afe),
        plantas=_sin_geom(plantas_afe),
        plantas_sin_coord=plantas_sin_ubicar,
        catastro_mpio=catastro_mpio,
        ganaderia=ganaderia,
        archivos=pd.DataFrame(
            archivos_control, columns=["Capa", "Excel de control", "Filas"]
        ),
        metodologia=metodologia,
        columnas_por_archivo=columnas_por_archivo,
        log=log,
    )

    productos["excel"] = str(ruta_excel)

    _prog(100, "Completado")
    log(f"✓ Proceso finalizado en {time.time() - t0:.1f} s")
    log(f"   Carpeta de salida: {salida}")

    return {
        "productos": productos,
        "excel": str(ruta_excel),
        "carpeta": str(salida),
        "bandas": bandas,
        "nivel_maximo": f"{nivel_max[0]} — {nivel_max[1]}",
        "dano_maximo": nivel_max[3],
        "area_huella_km2": round(area_huella_ha / 100, 2),
        "n_municipios": len(municipios_afe),
        "n_sec_rurales": len(secciones.get("rurales", [])),
        "n_sec_urbanas": len(secciones.get("urbanas", [])),
        "personas": personas_total,
        "n_plantas": len(plantas_afe),
        "plantas_por_estado": {str(k): int(v) for k, v in plantas_por_estado.items()},
        "n_plantas_sin_coord": len(plantas_sin_ubicar),
        "n_bovinos": len(bovinos_afe),
        "bovinos": bovinos_total,
        "animales": animales_total,
        "especies": {
            str(r.ESPECIE): int(r.ANIMALES) for r in ganaderia.itertuples()
        } if len(ganaderia) else {},
        "n_predios": int(catastro.get("total_predios", 0)),
        "area_catastral_ha": round(float(catastro.get("total_area_ha", 0.0)), 2),
        "n_predios_con_bovinos": len(catastro.get("predios_con_bovinos", [])),
        "segundos": round(time.time() - t0, 1),
    }


# ===========================================================================
# Rutas por defecto (las que usa la USPL en el equipo de trabajo)
# ===========================================================================

_ONEDRIVE = Path(
    r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural"
    r"\Mayra Personal\Ministerio de Agricultura"
)

RUTAS_DEFECTO: dict[str, list[Path]] = {
    "sismo": [
        _ONEDRIVE / "TEMBLORES COLOMBIA" / "26-08-2026" / "mi.shp",
    ],
    "rurales": [
        _ONEDRIVE / "DANE" / "ShapefileMGN_ANM_SECCION_RURAL"
        / "ShapefileMGN_ANM_SECCION_RURAL"
        / "MGN_ANM_SECCION_RURAL_GEOMETRIAS_CORREGIDAS.shp",
    ],
    "urbanas": [
        _ONEDRIVE / "DANE" / "ShapefileMGN_ANM_SECCION_URBANA (1)"
        / "ShapefileMGN_ANM_SECCION_URBANA" / "MGN_ANM_SECCION_URBANA.shp",
    ],
    "municipios": [
        _ONEDRIVE / "colombia" / "MGN2024_00_COLOMBIA" / "ADMINISTRATIVO"
        / "MGN_ADM_MPIO_GRAFICO.shp",
        Path(r"E:\MINISTERIO 2026\MAYO\CODIGO POLIGONOS CATASTRALES\MGN_ADM_MPIO_GRAFICO.shp"),
    ],
    "bovinos": [
        _ONEDRIVE / "BASE DE PREDIOS" / "BASE PREDIOS 2C 2025"
        / "BASE_PREDIOS_2C_2025_GEO_RUV.gpkg",
    ],
    "catastro": [
        _ONEDRIVE / "BASE CATASTRAL" / "BASE COLOMBIA COMPLETO"
        / "BASE_CATASTRAL_COLOMBIA_UNIDA.gpkg",
        Path(r"E:\MINISTERIO 2026\MAYO\CODIGO POLIGONOS CATASTRALES"
             r"\RECOPILACION_BASE_CATASTRAL_COLOMBIA.gpkg"),
    ],
}


def _primera_existente(clave: str) -> str:
    for p in RUTAS_DEFECTO.get(clave, []):
        if p.exists():
            return str(p)
    return ""


# ===========================================================================
# Interfaz gráfica (ventana del proceso)
# ===========================================================================

class VentanaAfectacionesSismo:
    """Ventana de escritorio institucional para el análisis de sismos."""

    FILTROS_VECTOR = [
        ("Capas vectoriales", "*.shp *.gpkg"),
        ("Shapefile", "*.shp"),
        ("GeoPackage", "*.gpkg"),
        ("Todos", "*.*"),
    ]

    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title(
            "Afectaciones por sismo — Intensidad instrumental · USPL / MADR"
        )
        self.root.geometry("960x880")
        self.root.minsize(860, 700)
        self.root.configure(bg=FONDO)

        self.cola: queue.Queue = queue.Queue()
        self.en_ejecucion = False
        self.resultado: dict[str, Any] | None = None

        self.var_sismo = tk.StringVar(value=_primera_existente("sismo"))
        self.var_rurales = tk.StringVar(value=_primera_existente("rurales"))
        self.var_urbanas = tk.StringVar(value=_primera_existente("urbanas"))
        self.var_municipios = tk.StringVar(value=_primera_existente("municipios"))
        self.var_bovinos = tk.StringVar(value=_primera_existente("bovinos"))
        self.var_catastro = tk.StringVar(value=_primera_existente("catastro"))
        self.var_salida = tk.StringVar()
        self.var_bd_plantas = tk.BooleanVar(value=True)
        self.var_todo_catastro = tk.BooleanVar(value=False)
        self.vars_estado: dict[str, tk.BooleanVar] = {
            "Activa": tk.BooleanVar(value=True),
            "No registrada": tk.BooleanVar(value=True),
            "Inactiva": tk.BooleanVar(value=False),
        }
        self.capas_catastro: list[dict[str, Any]] = []

        if self.var_sismo.get():
            self.var_salida.set(str(Path(self.var_sismo.get()).parent / "resultados"))

        self._configurar_estilos()
        self._construir_ui()
        self._centrar()
        self.root.after(120, self._procesar_cola)
        self.root.protocol("WM_DELETE_WINDOW", self._al_cerrar)

    # ------------------------------------------------------------------
    def _configurar_estilos(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=FONDO)
        style.configure("Card.TFrame", background=BLANCO)
        style.configure("TLabel", background=FONDO, foreground=TEXTO, font=("Segoe UI", 9))
        style.configure("Card.TLabel", background=BLANCO, foreground=TEXTO, font=("Segoe UI", 9))
        style.configure("Titulo.TLabel", background=FONDO, foreground=AZUL_OSCURO,
                        font=("Segoe UI", 14, "bold"))
        style.configure("Sub.TLabel", background=FONDO, foreground=TEXTO_SUAVE,
                        font=("Segoe UI", 9))
        style.configure("Muted.TLabel", background=BLANCO, foreground=TEXTO_SUAVE,
                        font=("Segoe UI", 8))
        style.configure("TLabelframe", background=BLANCO, foreground=AZUL_OSCURO,
                        bordercolor=BORDE)
        style.configure("TLabelframe.Label", background=BLANCO, foreground=AZUL_PRIMARIO,
                        font=("Segoe UI", 9, "bold"))
        style.configure("TEntry", fieldbackground=BLANCO, foreground=TEXTO)
        style.configure("TCheckbutton", background=BLANCO, foreground=TEXTO,
                        font=("Segoe UI", 9))
        style.configure("Secondary.TButton", font=("Segoe UI", 9))
        style.configure(
            "USPL.Horizontal.TProgressbar",
            troughcolor=BORDE, background=AZUL_PRIMARIO, bordercolor=BORDE,
            lightcolor=AZUL_CLARO, darkcolor=AZUL_PRIMARIO, thickness=16,
        )

    def _centrar(self) -> None:
        self.root.update_idletasks()
        w, h = self.root.winfo_width(), self.root.winfo_height()
        x = max((self.root.winfo_screenwidth() - w) // 2, 0)
        y = max((self.root.winfo_screenheight() - h) // 2, 0)
        self.root.geometry(f"+{x}+{y}")
        self.root.lift()
        try:
            self.root.attributes("-topmost", True)
            self.root.after(700, lambda: self.root.attributes("-topmost", False))
        except tk.TclError:
            pass
        self.root.focus_force()

    def _franja_tricolor(self, parent) -> None:
        franja = tk.Frame(parent, height=4, bg=FONDO)
        franja.pack(fill=tk.X)
        franja.pack_propagate(False)
        tk.Frame(franja, bg=BANDERA_AMARILLO).pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tk.Frame(franja, bg=BANDERA_AZUL).pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tk.Frame(franja, bg=BANDERA_ROJO).pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        for child, _w in zip(franja.winfo_children(), (2, 1, 1)):
            child.pack_configure(expand=True)

    def _construir_ui(self) -> None:
        self._franja_tricolor(self.root)

        encabezado = tk.Frame(self.root, bg=BLANCO, highlightthickness=0)
        encabezado.pack(fill=tk.X)
        tk.Frame(encabezado, bg=BORDE, height=1).pack(fill=tk.X, side=tk.BOTTOM)
        enc_in = tk.Frame(encabezado, bg=BLANCO, padx=22, pady=12)
        enc_in.pack(fill=tk.X)
        tk.Label(
            enc_in, text="Análisis de afectaciones por sismo",
            bg=BLANCO, fg=AZUL_OSCURO, font=("Segoe UI", 14, "bold"), anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            enc_in,
            text="Unidad de Seguimiento de Precios de la Leche · Ministerio de "
                 "Agricultura y Desarrollo Rural",
            bg=BLANCO, fg=TEXTO_SUAVE, font=("Segoe UI", 9), anchor="w",
        ).pack(fill=tk.X)

        cuerpo = ttk.Frame(self.root, padding=14)
        cuerpo.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            cuerpo,
            text=(
                "Cruce de la intensidad instrumental del sismo (ShakeMap) con las "
                "secciones del DANE, los municipios, las plantas de leche, el censo "
                "bovino y el catastro. A cada elemento se le asigna la banda de "
                "intensidad que aporta más área y su nivel en la escala de Mercalli."
            ),
            style="Sub.TLabel", wraplength=900, justify=tk.LEFT,
        ).pack(anchor=tk.W, pady=(0, 8))

        grp = ttk.LabelFrame(cuerpo, text=" Capas de entrada ", padding=10)
        grp.pack(fill=tk.X, pady=(0, 8))
        filas = [
            ("① Intensidad instrumental del sismo — mi.shp (obligatoria):", self.var_sismo),
            ("② Secciones rurales del DANE:", self.var_rurales),
            ("③ Secciones urbanas del DANE:", self.var_urbanas),
            ("④ Municipios — MGN_ADM_MPIO_GRAFICO.shp:", self.var_municipios),
            ("⑤ Puntos del censo bovino:", self.var_bovinos),
            ("⑥ Polígonos catastrales:", self.var_catastro),
        ]
        for i, (etiqueta, variable) in enumerate(filas):
            es_catastro = variable is self.var_catastro
            self._fila_archivo(
                grp, i, etiqueta, variable,
                lambda v=variable, c=es_catastro: self._elegir_capa(v, c),
            )

        # --- Capas del geopaquete catastral ---
        self.grp_capas = ttk.LabelFrame(
            cuerpo, text=" Capas del geopaquete catastral ", padding=10
        )
        self.grp_capas.pack(fill=tk.X, pady=(0, 8))
        cont_lista = ttk.Frame(self.grp_capas)
        cont_lista.pack(fill=tk.X)
        self.lst_capas = tk.Listbox(
            cont_lista, selectmode=tk.EXTENDED, height=3, exportselection=False,
            font=("Segoe UI", 9), bg=BLANCO, fg=TEXTO,
            highlightthickness=1, highlightbackground=BORDE,
            relief=tk.FLAT, activestyle="none",
        )
        self.lst_capas.pack(side=tk.LEFT, fill=tk.X, expand=True)
        sb = ttk.Scrollbar(cont_lista, orient=tk.VERTICAL, command=self.lst_capas.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.lst_capas.configure(yscrollcommand=sb.set)
        ttk.Checkbutton(
            self.grp_capas,
            text="Exportar también la capa completa de predios catastrales "
                 "(puede pesar varios GB y tardar bastante)",
            variable=self.var_todo_catastro,
        ).pack(anchor=tk.W, pady=(6, 0))
        self._refrescar_capas()

        # --- Plantas de leche ---
        grp_pl = ttk.LabelFrame(cuerpo, text=" Plantas de leche ", padding=10)
        grp_pl.pack(fill=tk.X, pady=(0, 8))
        ttk.Checkbutton(
            grp_pl,
            text=f"Traer las plantas de la base USPL (vista «{VISTA_PLANTAS}»)",
            variable=self.var_bd_plantas,
        ).pack(anchor=tk.W)
        fila_est = ttk.Frame(grp_pl)
        fila_est.pack(anchor=tk.W, pady=(4, 0))
        ttk.Label(fila_est, text="Estados a incluir:", style="Card.TLabel").pack(
            side=tk.LEFT, padx=(18, 8)
        )
        for estado, var in self.vars_estado.items():
            ttk.Checkbutton(fila_est, text=estado, variable=var).pack(
                side=tk.LEFT, padx=(0, 12)
            )

        # --- Salida ---
        grp2 = ttk.LabelFrame(cuerpo, text=" Carpeta de resultados ", padding=10)
        grp2.pack(fill=tk.X, pady=(0, 8))
        self._fila_archivo(
            grp2, 0, "Carpeta donde se guardarán los shapefiles y el Excel:",
            self.var_salida, self._elegir_salida,
        )

        nota = tk.Frame(cuerpo, bg="#FBF3E6", highlightbackground="#EBD9B4",
                        highlightthickness=1)
        nota.pack(fill=tk.X, pady=(0, 8))
        tk.Label(
            nota,
            text=(
                "Un sismo cubre el territorio de forma continua: casi todo polígono "
                "dentro de la huella queda 100 % expuesto, así que lo que informa no es "
                "el porcentaje de área sino la banda de intensidad. A cada elemento se le "
                "asigna la banda que aporta más área (MMI_MAY) y también la más alta que "
                "lo toca (MMI_MAX). Salvo la capa del sismo, todas las entradas son "
                "opcionales: la que se deje vacía simplemente no genera su producto."
            ),
            bg="#FBF3E6", fg=AMBAR, font=("Segoe UI", 8),
            wraplength=900, justify=tk.LEFT, padx=10, pady=8,
        ).pack(anchor=tk.W)

        fila_btn = ttk.Frame(cuerpo)
        fila_btn.pack(fill=tk.X, pady=(0, 6))
        self.btn_ejecutar = tk.Button(
            fila_btn, text="▶  Ejecutar análisis", command=self._iniciar,
            bg=AZUL_PRIMARIO, fg="white", activebackground=AZUL_CLARO,
            activeforeground="white", font=("Segoe UI", 10, "bold"),
            relief=tk.FLAT, padx=18, pady=8, cursor="hand2",
        )
        self.btn_ejecutar.pack(side=tk.LEFT)
        self.btn_abrir = tk.Button(
            fila_btn, text="Abrir carpeta de resultados", command=self._abrir_salida,
            bg=BLANCO, fg=AZUL_PRIMARIO, activebackground="#EEF4FB",
            font=("Segoe UI", 9), relief=tk.SOLID, bd=1, padx=12, pady=7,
            cursor="hand2", state=tk.DISABLED,
        )
        self.btn_abrir.pack(side=tk.LEFT, padx=(10, 0))

        prog_box = tk.Frame(cuerpo, bg=BLANCO, highlightbackground=BORDE,
                            highlightthickness=1)
        prog_box.pack(fill=tk.X, pady=(0, 6))
        self.var_pct = tk.DoubleVar(value=0)
        self.barra = ttk.Progressbar(
            prog_box, variable=self.var_pct, maximum=100,
            style="USPL.Horizontal.TProgressbar",
        )
        self.barra.pack(fill=tk.X, padx=12, pady=(10, 4))
        self.lbl_prog = tk.Label(
            prog_box, text="Esperando…", bg=BLANCO, fg=TEXTO_SUAVE,
            font=("Segoe UI", 8), anchor="w",
        )
        self.lbl_prog.pack(fill=tk.X, padx=12, pady=(0, 8))

        log_box = tk.Frame(cuerpo, bg=BLANCO, highlightbackground=BORDE,
                           highlightthickness=1)
        log_box.pack(fill=tk.BOTH, expand=True)
        tk.Label(
            log_box, text="Registro de ejecución", bg=BLANCO, fg=TEXTO,
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor=tk.W, padx=12, pady=(8, 4))
        self.txt_log = scrolledtext.ScrolledText(
            log_box, height=9, font=("Cascadia Mono", 9),
            bg="#10212F", fg="#D7E3EC", insertbackground="#D7E3EC",
            relief=tk.FLAT, bd=0, state=tk.DISABLED,
        )
        self.txt_log.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        self.txt_log.tag_config("ok", foreground="#7DDEA0")
        self.txt_log.tag_config("err", foreground="#FF8A8A")
        self.txt_log.tag_config("info", foreground="#8EC5F0")
        self.txt_log.tag_config("warn", foreground="#F0D28E")

        pie = tk.Frame(self.root, bg=BLANCO)
        pie.pack(fill=tk.X)
        tk.Frame(pie, bg=BORDE, height=1).pack(fill=tk.X)
        tk.Label(
            pie,
            text="Centro de Procesos USPL  ·  Utilidades  ·  Afectaciones por sismo",
            bg=BLANCO, fg=TEXTO_SUAVE, font=("Segoe UI", 8), padx=14, pady=6,
        ).pack(anchor=tk.W)

    def _fila_archivo(self, parent, fila, etiqueta, variable, comando) -> None:
        ttk.Label(parent, text=etiqueta, style="Card.TLabel").grid(
            row=fila * 2, column=0, columnspan=2, sticky="w", pady=(6 if fila else 0, 2)
        )
        ttk.Entry(parent, textvariable=variable, width=95).grid(
            row=fila * 2 + 1, column=0, sticky="ew", padx=(0, 8)
        )
        ttk.Button(
            parent, text="Examinar…", command=comando, style="Secondary.TButton"
        ).grid(row=fila * 2 + 1, column=1, sticky="e")
        parent.columnconfigure(0, weight=1)

    # ------------------------------------------------------------------
    def _elegir_capa(self, variable: tk.StringVar, es_catastro: bool) -> None:
        p = filedialog.askopenfilename(title="Seleccionar capa", filetypes=self.FILTROS_VECTOR)
        if not p:
            return
        variable.set(p)
        if variable is self.var_sismo and not self.var_salida.get().strip():
            self.var_salida.set(str(Path(p).parent / "resultados"))
        if es_catastro:
            self._refrescar_capas()

    def _elegir_salida(self) -> None:
        p = filedialog.askdirectory(title="Carpeta de resultados")
        if p:
            self.var_salida.set(p)

    def _refrescar_capas(self) -> None:
        self.lst_capas.configure(state=tk.NORMAL)
        self.lst_capas.delete(0, tk.END)
        self.capas_catastro = []
        ruta = self.var_catastro.get().strip()
        if not ruta or not Path(ruta).exists():
            self.lst_capas.insert(tk.END, "  (seleccione primero la capa catastral)")
            self.lst_capas.configure(state=tk.DISABLED)
            return
        if not cat.es_geopaquete(ruta):
            self.lst_capas.insert(tk.END, f"  {Path(ruta).name} — capa única")
            self.lst_capas.configure(state=tk.DISABLED)
            return
        try:
            self.capas_catastro = cat.listar_capas(ruta)
        except Exception as exc:
            self.lst_capas.insert(tk.END, f"  No se pudieron leer las capas: {exc}")
            self.lst_capas.configure(state=tk.DISABLED)
            return
        if not self.capas_catastro:
            self.lst_capas.insert(tk.END, "  El geopaquete no tiene capas poligonales")
            self.lst_capas.configure(state=tk.DISABLED)
            return
        por_defecto = set(cat.capas_por_defecto(ruta))
        for i, capa in enumerate(self.capas_catastro):
            marca = "codigo" if capa["tiene_codigo"] else "sin columna codigo"
            self.lst_capas.insert(
                tk.END,
                f"  {capa['nombre']}  ·  {capa['registros']:,} polígonos  ·  "
                f"{capa['n_campos']} campos  ·  {marca}",
            )
            if capa["nombre"] in por_defecto:
                self.lst_capas.selection_set(i)

    def _capas_seleccionadas(self) -> list[str] | None:
        if not self.capas_catastro:
            return None
        idx = self.lst_capas.curselection()
        if not idx:
            return None
        return [self.capas_catastro[i]["nombre"] for i in idx]

    def _abrir_salida(self) -> None:
        ruta = self.var_salida.get().strip()
        if ruta and Path(ruta).exists():
            try:
                os.startfile(ruta)  # noqa: S606
            except OSError as e:
                messagebox.showerror("Error", f"No se pudo abrir la carpeta:\n{e}")

    # ------------------------------------------------------------------
    def _log(self, msg: str, tag: str = "info") -> None:
        self.txt_log.configure(state=tk.NORMAL)
        ts = datetime.now().strftime("%H:%M:%S")
        self.txt_log.insert(tk.END, f"[{ts}] {msg}\n", tag)
        self.txt_log.see(tk.END)
        self.txt_log.configure(state=tk.DISABLED)

    def _set_progreso(self, pct: int, texto: str = "") -> None:
        self.var_pct.set(pct)
        self.lbl_prog.configure(text=f"{pct}%  —  {texto}" if texto else f"{pct}%")

    def _procesar_cola(self) -> None:
        try:
            while True:
                tipo, payload = self.cola.get_nowait()
                if tipo == "log":
                    msg, tag = payload
                    self._log(msg, tag)
                elif tipo == "prog":
                    pct, texto = payload
                    self._set_progreso(pct, texto)
                elif tipo == "fin":
                    ok, data = payload
                    self.en_ejecucion = False
                    self.btn_ejecutar.configure(state=tk.NORMAL, bg=AZUL_PRIMARIO)
                    if ok:
                        self.resultado = data
                        self.btn_abrir.configure(state=tk.NORMAL)
                        self._set_progreso(100, "Completado")
                        detalle_pl = ", ".join(
                            f"{k}: {v:,}" for k, v in data["plantas_por_estado"].items()
                        ) or "sin plantas"
                        messagebox.showinfo(
                            "Análisis completado",
                            (
                                f"Nivel Mercalli máximo: {data['nivel_maximo']}\n"
                                f"Daño potencial: {data['dano_maximo']}\n"
                                f"Huella: {data['area_huella_km2']:,.0f} km²\n\n"
                                f"Municipios afectados: {data['n_municipios']:,}\n"
                                f"Secciones rurales: {data['n_sec_rurales']:,}\n"
                                f"Secciones urbanas: {data['n_sec_urbanas']:,}\n"
                                f"Personas expuestas: {data['personas']:,}\n"
                                f"Plantas de leche: {data['n_plantas']:,} ({detalle_pl})\n"
                                f"Predios del censo bovino: {data['n_bovinos']:,}\n"
                                f"Animales expuestos: {data['animales']:,}\n"
                                f"Predios catastrales: {data['n_predios']:,}\n\n"
                                f"Excel:\n{data['excel']}\n\n"
                                f"Tiempo: {data['segundos']} s"
                            ),
                        )
                    else:
                        self._set_progreso(0, "Error")
                        messagebox.showerror("Error en el análisis", str(data))
        except queue.Empty:
            pass
        self.root.after(120, self._procesar_cola)

    def _iniciar(self) -> None:
        if self.en_ejecucion:
            return
        sismo = self.var_sismo.get().strip()
        sal = self.var_salida.get().strip()
        estados = [e for e, v in self.vars_estado.items() if v.get()]

        faltantes = []
        if not sismo or not Path(sismo).exists():
            faltantes.append("capa de intensidad instrumental del sismo")
        if not sal:
            faltantes.append("carpeta de resultados")
        if self.var_bd_plantas.get() and not estados:
            faltantes.append("al menos un estado de planta")
        if faltantes:
            messagebox.showwarning(
                "Campos incompletos", "Verifique o seleccione:\n• " + "\n• ".join(faltantes)
            )
            return

        opcionales = {
            "ruta_secciones_rurales": self.var_rurales.get().strip() or None,
            "ruta_secciones_urbanas": self.var_urbanas.get().strip() or None,
            "ruta_municipios": self.var_municipios.get().strip() or None,
            "ruta_bovinos": self.var_bovinos.get().strip() or None,
            "ruta_catastro": self.var_catastro.get().strip() or None,
        }
        capas = self._capas_seleccionadas()
        usar_bd = self.var_bd_plantas.get()
        todo_cat = self.var_todo_catastro.get()

        self.en_ejecucion = True
        self.btn_ejecutar.configure(state=tk.DISABLED, bg="#B9C6CF")
        self.btn_abrir.configure(state=tk.DISABLED)
        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.delete("1.0", tk.END)
        self.txt_log.configure(state=tk.DISABLED)
        self._set_progreso(0, "Iniciando…")
        self._log("Iniciando análisis de afectaciones por sismo…", "info")

        def worker() -> None:
            try:
                def log_cb(m: str) -> None:
                    inicio = m.strip()[:2]
                    if inicio.startswith("✓"):
                        tag = "ok"
                    elif inicio.startswith("⚠"):
                        tag = "warn"
                    elif inicio.startswith("❌") or m.startswith("ERROR"):
                        tag = "err"
                    else:
                        tag = "info"
                    self.cola.put(("log", (m, tag)))

                def prog_cb(pct: int, texto: str = "") -> None:
                    self.cola.put(("prog", (pct, texto)))

                res = analizar_afectaciones_sismo(
                    sismo, sal,
                    capas_catastro=capas,
                    estados_planta=estados,
                    usar_bd_plantas=usar_bd,
                    exportar_catastro_completo=todo_cat,
                    log=log_cb, progreso=prog_cb,
                    **opcionales,
                )
                self.cola.put(("fin", (True, res)))
            except Exception as e:
                tb = traceback.format_exc()
                self.cola.put(("log", (f"ERROR: {e}", "err")))
                self.cola.put(("log", (tb, "err")))
                self.cola.put(("fin", (False, str(e))))

        threading.Thread(target=worker, daemon=True).start()

    def _al_cerrar(self) -> None:
        if self.en_ejecucion:
            if not messagebox.askyesno(
                "Proceso en curso",
                "El análisis aún se está ejecutando.\n¿Desea cerrar de todas formas?",
            ):
                return
        self.root.destroy()

    def ejecutar(self) -> None:
        self.root.mainloop()


# ===========================================================================
# Entrada
# ===========================================================================

def main() -> int:
    # --cli <mi.shp> <carpeta_salida>
    #       [rurales] [urbanas] [municipios] [bovinos] [catastro]
    if len(sys.argv) >= 4 and sys.argv[1] == "--cli":
        argumentos = sys.argv[2:]
        sismo, sal, *resto = argumentos
        claves = [
            "ruta_secciones_rurales", "ruta_secciones_urbanas", "ruta_municipios",
            "ruta_bovinos", "ruta_catastro",
        ]
        extra = {k: (v or None) for k, v in zip(claves, resto)}
        try:
            analizar_afectaciones_sismo(sismo, sal, **extra)
            return 0
        except Exception:
            traceback.print_exc()
            return 1

    app = VentanaAfectacionesSismo()
    app.ejecutar()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
