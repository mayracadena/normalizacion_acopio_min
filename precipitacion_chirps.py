"""
Extracción de precipitación CHIRPS (mensual y acumulada).

Soporta:
  1. Polígonos municipales / departamentales (promedio zonal).
  2. Puntos (shapefile / GeoPackage Point o MultiPoint).
  3. Excel o CSV de puntos con columnas de latitud y longitud.
  4. Modo híbrido (predios): punto si hay lat/lon válidas; si no, valor
     municipal (media zonal del municipio DANE). Ideal para bases de predios
     donde parte de los registros no tienen coordenadas.

En el modo híbrido el valor municipal se puede tomar de dos fuentes:
  a) Un resultado municipal YA CALCULADO (Excel/CSV/Parquet/GPKG con
     departamento, municipio y columnas AAAA_mes). Es lo más rápido: no
     vuelve a correr estadística zonal sobre cientos de rasters.
  b) El shapefile municipal DANE, calculando la media zonal en el momento.

Modo puntos a gran escala (millones de puntos × cientos de meses):
  - Índices de píxel calculados una sola vez.
  - Muestreo en paralelo por mes (varios núcleos / procesos).
  - Matriz float32 en RAM; salida principal GeoPackage + Parquet.

Integración: pestaña Observatorio del Centro de Procesos USPL.

Las salidas CSV/Excel se pueden generar con los meses como columnas
(``2024_enero``, ``2024_febrero``…) o como filas
(``anio``, ``mes``, ``nombre_mes``, ``precipitacion_mm``, ``unidad``),
con los mismos nombres de columna que temperatura y radiación solar.

Hay tres tipos de resultado, igual que en temperatura y radiación:
  * periodos individuales: conserva cada año y mes seleccionado;
  * media climatológica mensual: promedia todos los eneros del rango en
    ``media_AAAA_AAAA_enero``, y así con cada mes;
  * mediana climatológica mensual: mediana de todos los eneros del rango en
    ``mediana_AAAA_AAAA_enero``, y así con cada mes.

Ambos agregados se calculan sobre los valores ya extraídos (no generan
GeoTIFF nuevos). Se elige uno u otro, no ambos a la vez.
"""

from __future__ import annotations

import difflib
import os
import queue
import re
import sys
import tempfile
import threading
import time
import traceback
import unicodedata
from concurrent.futures import ProcessPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

import numpy as np
import pandas as pd

try:
    import geopandas as gpd
    import rasterio
    from rasterio.transform import rowcol
    from rasterstats import zonal_stats
    from shapely.geometry import Point
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "Faltan dependencias geoespaciales.\n"
        "Instale con:\n"
        "  pip install geopandas rasterio rasterstats shapely pyogrio openpyxl pyarrow\n"
        f"Detalle: {exc}"
    ) from exc

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import climatologia
from observatorio_rutas import rutas_de_base

# ---------------------------------------------------------------------------
# Paleta institucional (Gov.co / USPL)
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

NODATA_CHIRPS = -9999.0
PATRON_CHIRPS = re.compile(r"chirps-v2\.0\.(\d{4})\.(\d{2})\.tif$", re.IGNORECASE)

# Límites prácticos de Excel (.xlsx)
EXCEL_MAX_FILAS = 1_048_576
EXCEL_MAX_COLUMNAS = 16_384
EXCEL_MAX_CELDAS = 5_000_000

# A partir de estos umbrales el GPKG no lleva las 560 columnas mensuales
# (quedan en Parquet); sí lleva geometría, atributos y prec_acum.
GPKG_ANCHO_MAX_PTOS = 400_000
GPKG_ANCHO_MAX_MESES = 48
# CSV solo si la tabla es manejable
CSV_MAX_CELDAS = 8_000_000

MESES_NOMBRE = {
    "01": "enero",
    "02": "febrero",
    "03": "marzo",
    "04": "abril",
    "05": "mayo",
    "06": "junio",
    "07": "julio",
    "08": "agosto",
    "09": "septiembre",
    "10": "octubre",
    "11": "noviembre",
    "12": "diciembre",
}

# Columnas de precipitación en una salida ya calculada: 2024_marzo, 1991_enero…
PATRON_COL_MES = re.compile(
    r"^(\d{4})_(" + "|".join(MESES_NOMBRE.values()) + r")$", re.IGNORECASE
)

# Similitud mínima (difflib) para emparejar municipios escritos distinto
UMBRAL_SIMILITUD_MPIO = 0.86
UMBRAL_SIMILITUD_DEPTO = 0.82

CANDIDATOS_LAT = [
    "latitud", "latitude", "lat", "y", "coord_y", "norte", "north", "lat_dd",
]
CANDIDATOS_LON = [
    "longitud", "longitude", "lon", "lng", "long", "x", "coord_x", "este", "east", "lon_dd",
]
CANDIDATOS_DEPTO = [
    "departamento", "departamen", "dpto_cnmbr", "depto", "dpto", "nom_dp",
    "nombre_departamento", "departament",
]
CANDIDATOS_MPIO = [
    "municipio", "mpio_cnmbr", "mpnombre", "mpio", "nom_mpio", "nombre_municipio",
    "muni", "ciudad",
]

# Límites geográficos orientativos de Colombia (WGS84) para filtrar coords basura
LAT_CO_MIN, LAT_CO_MAX = -5.0, 15.5
LON_CO_MIN, LON_CO_MAX = -82.5, -66.0

# Alias depto|mpio normalizados → clave DANE (tras normalizar_texto_admin)
ALIAS_CLAVE_MUNICIPIO: dict[str, str] = {
    "VALLE DEL CAUCA|SANTIAGO DE CALI": "VALLE DEL CAUCA|CALI",
    "BOGOTA D C|BOGOTA D C": "BOGOTA D C|BOGOTA D C",
    "BOGOTA DC|BOGOTA DC": "BOGOTA D C|BOGOTA D C",
    "CUNDINAMARCA|BOGOTA": "BOGOTA D C|BOGOTA D C",
    "CUNDINAMARCA|BOGOTA D C": "BOGOTA D C|BOGOTA D C",
    "SAN ANDRES|SAN ANDRES": "ARCHIPIELAGO DE SAN ANDRES PROVIDENCIA Y SANTA CATALINA|SAN ANDRES",
}

# Capas DANE empaquetadas con la app: fallback del híbrido y análisis por nivel
DIRECTORIO_SHAPEFILES = Path(__file__).resolve().parent / "config" / "shapefile"
RUTA_MPIO_DEFAULT = DIRECTORIO_SHAPEFILES / "MGN_ADM_MPIO_GRAFICO.shp"
RUTA_DPTO_DEFAULT = DIRECTORIO_SHAPEFILES / "MGN_ADM_DPTO_POLITICO.shp"


def ruta_capa_nivel(nivel: str) -> Path:
    """Capa incluida que corresponde al nivel elegido en la ventana."""
    return (
        RUTA_DPTO_DEFAULT
        if str(nivel).strip().lower().startswith("departa")
        else RUTA_MPIO_DEFAULT
    )

# Resultado municipal ya calculado (1991-01 … 2024-12) para el fallback rápido
RUTA_MUNICIPAL_PRECALC_DEFAULT = Path(
    r"E:\MINISTERIO 2026\JULIO\PRECIPITACIONES\MUNICIPAL"
    r"\precipitacion_chirps_20260725_141854.xlsx"
)


# ===========================================================================
# Utilidades
# ===========================================================================

def _log_print(msg: str) -> None:
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        # Consolas cp1252 (Windows) no digieren →, ✓, ⚠…
        cod = getattr(sys.stdout, "encoding", None) or "utf-8"
        print(msg.encode(cod, errors="replace").decode(cod, errors="replace"), flush=True)


def workers_por_defecto(n_tareas: int | None = None) -> int:
    """Procesos en paralelo: aprovecha casi toda la CPU del equipo.

    Deja un núcleo libre en equipos de más de 4 núcleos para que la interfaz
    siga respondiendo, y nunca lanza más procesos que tareas hay.
    """
    cpu = os.cpu_count() or 4
    tope = cpu - 1 if cpu > 4 else cpu
    tope = max(1, min(tope, 24))
    if n_tareas:
        tope = max(1, min(tope, n_tareas))
    return tope


def _col_si_existe(df: pd.DataFrame, candidatos: list[str]) -> str | None:
    lower = {str(c).lower(): c for c in df.columns}
    for cand in candidatos:
        if cand in df.columns:
            return cand
        if cand.lower() in lower:
            return lower[cand.lower()]
    return None


def normalizar_texto_admin(valor: Any) -> str:
    """Normaliza nombres de depto/municipio para emparejar con DANE.

    Mayúsculas, sin tildes, sin puntuación extra, espacios colapsados.
    """
    if valor is None or (isinstance(valor, float) and np.isnan(valor)):
        return ""
    texto = str(valor).strip().upper()
    if not texto or texto in {"NAN", "NONE", "NA", "(EN BLANCO)", "EN BLANCO", "-"}:
        return ""
    texto = "".join(
        c for c in unicodedata.normalize("NFD", texto)
        if unicodedata.category(c) != "Mn"
    )
    texto = re.sub(r"[^A-Z0-9 ]+", " ", texto)
    texto = re.sub(r"\s+", " ", texto).strip()
    return texto


def clave_admin(depto: Any, mpio: Any) -> str:
    """Clave estable departamento|municipio (normalizada + alias)."""
    k = f"{normalizar_texto_admin(depto)}|{normalizar_texto_admin(mpio)}"
    return ALIAS_CLAVE_MUNICIPIO.get(k, k)


def claves_admin_serie(deptos, mpios) -> pd.Series:
    """clave_admin para columnas completas, normalizando solo valores únicos.

    En una base de 600.000 predios hay ~1.100 pares depto/municipio distintos:
    normalizar únicos y expandir por códigos evita 600.000 llamadas a regex y
    unicodedata (segundos en vez de minutos).
    """
    s_dep = pd.Series(deptos).reset_index(drop=True)
    s_mun = pd.Series(mpios).reset_index(drop=True)

    cod_d, uniq_d = pd.factorize(s_dep, use_na_sentinel=False)
    cod_m, uniq_m = pd.factorize(s_mun, use_na_sentinel=False)
    norm_d = np.array([normalizar_texto_admin(v) for v in uniq_d], dtype=object)
    norm_m = np.array([normalizar_texto_admin(v) for v in uniq_m], dtype=object)

    crudas = pd.Series(norm_d[cod_d]).str.cat(pd.Series(norm_m[cod_m]), sep="|")
    # Alias también sobre únicos
    cod_k, uniq_k = pd.factorize(crudas, use_na_sentinel=False)
    finales = np.array(
        [ALIAS_CLAVE_MUNICIPIO.get(k, k) for k in uniq_k], dtype=object
    )
    return pd.Series(finales[cod_k], index=pd.Series(deptos).index)


def resolver_claves_similares(
    claves_faltantes,
    claves_disponibles,
    *,
    umbral_mpio: float = UMBRAL_SIMILITUD_MPIO,
    umbral_depto: float = UMBRAL_SIMILITUD_DEPTO,
    log: Callable[[str], None] = _log_print,
) -> dict[str, str]:
    """Empareja claves depto|mpio sin match exacto con la más parecida.

    La búsqueda se hace dentro del mismo departamento (y si el departamento
    tampoco existe, primero se busca el departamento más parecido). Solo se
    ejecuta sobre las claves únicas no emparejadas, que son pocas.
    """
    por_depto: dict[str, list[str]] = {}
    for k in claves_disponibles:
        d, _, m = str(k).partition("|")
        por_depto.setdefault(d, []).append(m)
    deptos = list(por_depto)

    mapa: dict[str, str] = {}
    for k in claves_faltantes:
        d, _, m = str(k).partition("|")
        if not d or not m:
            continue
        if d in por_depto:
            d_ok = d
        else:
            cerca_d = difflib.get_close_matches(d, deptos, n=1, cutoff=umbral_depto)
            if not cerca_d:
                continue
            d_ok = cerca_d[0]
        cerca_m = difflib.get_close_matches(m, por_depto[d_ok], n=1, cutoff=umbral_mpio)
        if cerca_m:
            mapa[k] = f"{d_ok}|{cerca_m[0]}"
    return mapa


def _motor_excel_rapido() -> str | None:
    """'calamine' (lector Rust, ~10× más rápido) si está instalado."""
    try:
        import python_calamine  # noqa: F401
    except ImportError:
        return None
    return "calamine"


def leer_tabla_rapida(
    ruta: str | Path,
    *,
    columnas: list[str] | None = None,
    log: Callable[[str], None] = _log_print,
) -> pd.DataFrame:
    """Lee Excel / CSV / Parquet / GPKG con el motor más rápido disponible."""
    ruta = Path(ruta)
    ext = ruta.suffix.lower()
    t0 = time.time()

    if ext == ".parquet":
        df = pd.read_parquet(ruta, columns=columnas)
        motor = "pyarrow"
    elif ext in {".gpkg", ".shp", ".geojson"}:
        try:
            gdf = gpd.read_file(ruta, engine="pyogrio")
        except Exception:
            gdf = gpd.read_file(ruta)
        df = pd.DataFrame(gdf.drop(columns=["geometry"], errors="ignore"))
        if columnas:
            df = df[[c for c in columnas if c in df.columns]]
        motor = "pyogrio"
    elif ext == ".csv":
        df = pd.read_csv(ruta, usecols=columnas, low_memory=False)
        if df.shape[1] == 1:  # exportes propios: sep=';' decimal=','
            df = pd.read_csv(
                ruta, usecols=columnas, sep=";", decimal=",", low_memory=False
            )
        motor = "pandas-c"
    else:
        motor_xl = _motor_excel_rapido()
        if motor_xl:
            try:
                df = pd.read_excel(ruta, usecols=columnas, engine=motor_xl)
                motor = motor_xl
            except Exception as exc:
                log(f"   ⚠ Motor {motor_xl} falló ({exc}); se usa openpyxl.")
                df = pd.read_excel(ruta, usecols=columnas)
                motor = "openpyxl"
        else:
            df = pd.read_excel(ruta, usecols=columnas)
            motor = "openpyxl"

    log(
        f"   → {len(df):,} filas × {len(df.columns)} columnas "
        f"[{motor}, {time.time() - t0:.1f} s]"
    )
    if motor == "openpyxl" and ext in {".xlsx", ".xlsm"} and len(df) > 100_000:
        log(
            "   ℹ Para leer Excel grandes mucho más rápido: "
            "pip install python-calamine"
        )
    return df


def parsear_coordenadas(
    df: pd.DataFrame,
    col_lat: str,
    col_lon: str,
    *,
    filtrar_colombia: bool = True,
) -> tuple[pd.Series, pd.Series, pd.Series]:
    """Convierte lat/lon a numérico y marca filas con coordenadas usables.

    Trata textos como '(en blanco)', vacíos y coords fuera de Colombia como
    inválidas (para que el modo híbrido use el municipio).
    """
    lat_raw = df[col_lat]
    lon_raw = df[col_lon]

    # LONGITUD a veces llega como object con '(en blanco)'
    if lat_raw.dtype == object:
        lat_raw = lat_raw.replace(
            r"(?i)^\s*(\(en blanco\)|en blanco|n/?a|null|none|-)\s*$",
            np.nan,
            regex=True,
        )
    if lon_raw.dtype == object:
        lon_raw = lon_raw.replace(
            r"(?i)^\s*(\(en blanco\)|en blanco|n/?a|null|none|-)\s*$",
            np.nan,
            regex=True,
        )

    lat = pd.to_numeric(lat_raw, errors="coerce")
    lon = pd.to_numeric(lon_raw, errors="coerce")
    valid = lat.notna() & lon.notna()
    if filtrar_colombia:
        en_co = (
            lat.between(LAT_CO_MIN, LAT_CO_MAX)
            & lon.between(LON_CO_MIN, LON_CO_MAX)
        )
        valid = valid & en_co
    return lat, lon, valid


def mes_numero_a_nombre(numero_mes: str) -> str:
    return MESES_NOMBRE.get(numero_mes, f"mes_{numero_mes}")


def nombre_columna_precip(anio: str, mes: str) -> str:
    return f"{anio}_{mes_numero_a_nombre(mes)}"


def convertir_meses_a_filas(
    df: pd.DataFrame,
    columnas_precip: list[str],
    *,
    log: Callable[[str], None] = _log_print,
) -> pd.DataFrame:
    """Convierte la tabla de salida de meses-columnas a meses-filas.

    Conserva los atributos de cada punto o polígono y agrega ``anio``,
    ``mes`` (número), ``nombre_mes``, ``precipitacion_mm`` y ``unidad``, con
    los mismos nombres que usan temperatura y radiación solar.
    ``prec_acum`` no se repite por cada mes; permanece disponible en el
    Parquet y el GeoPackage anchos.
    """
    columnas_mes = [
        c for c in columnas_precip
        if c in df.columns and climatologia.es_columna_periodo(str(c))
    ]
    if not columnas_mes:
        raise ValueError(
            "No hay columnas mensuales con formato AAAA_mes ni "
            "media_AAAA_AAAA_mes para convertir a filas."
        )

    atributos = [
        c for c in df.columns
        if c not in columnas_mes and c != "prec_acum"
    ]
    log(
        f"   Convirtiendo meses a filas: {len(df):,} registros × "
        f"{len(columnas_mes)} meses…"
    )
    largo = df.melt(
        id_vars=atributos,
        value_vars=columnas_mes,
        var_name="_periodo",
        value_name="precipitacion_mm",
        ignore_index=True,
    )

    periodo = largo.pop("_periodo").astype(str)
    # Una sola descripción por nombre de columna: sirve para AAAA_mes y para
    # media_AAAA_AAAA_mes (media climatológica), sin recorrer millones de filas.
    descripciones = {
        col: climatologia.describir_columna(col) for col in columnas_mes
    }
    largo["tipo_resultado"] = periodo.map(
        lambda c: descripciones[c]["tipo_resultado"]
    )
    largo["anio"] = pd.to_numeric(
        periodo.map(lambda c: descripciones[c]["anio"]), errors="coerce"
    ).astype("Int16")
    largo["anio_desde"] = pd.to_numeric(
        periodo.map(lambda c: descripciones[c]["anio_desde"]), errors="coerce"
    ).astype("Int16")
    largo["anio_hasta"] = pd.to_numeric(
        periodo.map(lambda c: descripciones[c]["anio_hasta"]), errors="coerce"
    ).astype("Int16")
    # mes = número y nombre_mes = nombre, igual que temperatura y radiación
    largo["nombre_mes"] = periodo.map(lambda c: descripciones[c]["nombre_mes"])
    largo["mes"] = periodo.map(lambda c: descripciones[c]["mes"]).astype("Int8")
    largo["unidad"] = "mm"
    if "variable" not in largo.columns:  # puntos y predios: no pasan por admin
        largo["variable"] = "precipitacion"

    antes = len(largo)
    largo = largo[largo["precipitacion_mm"].notna()].reset_index(drop=True)
    if len(largo) < antes:
        log(f"   Se omitieron {antes - len(largo):,} filas mensuales sin dato.")

    # Nombres administrativos uniformes y legibles en la salida larga.
    renombres: dict[str, str] = {}
    col_depto = _col_si_existe(largo, ["dpto_cnmbr"] + CANDIDATOS_DEPTO)
    col_mpio = _col_si_existe(largo, ["mpio_cnmbr"] + CANDIDATOS_MPIO)
    if col_depto and col_depto != "departamento" and "departamento" not in largo.columns:
        renombres[col_depto] = "departamento"
    if col_mpio and col_mpio != "municipio" and "municipio" not in largo.columns:
        renombres[col_mpio] = "municipio"
    if renombres:
        largo = largo.rename(columns=renombres)
    atributos_salida = [renombres.get(c, c) for c in atributos]
    if "variable" not in atributos_salida:
        atributos_salida.append("variable")
    # Identificadores comunes primero; el resto conserva su orden original.
    comunes = [c for c in COLUMNAS_ADMIN if c in atributos_salida]
    atributos_salida = comunes + [c for c in atributos_salida if c not in comunes]

    hay_agregados = largo["tipo_resultado"].isin(
        list(climatologia.TIPOS_AGREGADOS)
    ).any()
    columnas_periodo = ["tipo_resultado", "anio"]
    if hay_agregados:
        columnas_periodo += ["anio_desde", "anio_hasta"]
    return largo[
        atributos_salida
        + columnas_periodo
        + ["mes", "nombre_mes", "precipitacion_mm", "unidad"]
    ]


def listar_archivos_chirps(
    carpeta_raster: str | Path,
    *,
    anio_desde: int | None = None,
    anio_hasta: int | None = None,
    meses: set[str] | None = None,
) -> list[tuple[str, str, str, str]]:
    """Devuelve lista de (ruta, anio, mes, nombre_columna) ordenada."""
    archivos: list[tuple[str, str, str, str]] = []
    carpeta = Path(carpeta_raster)
    if not carpeta.is_dir():
        return archivos

    for root, _dirs, files in os.walk(carpeta):
        for archivo in files:
            coincidencia = PATRON_CHIRPS.search(archivo)
            if not coincidencia:
                continue
            anio, mes = coincidencia.group(1), coincidencia.group(2)
            anio_i = int(anio)
            if anio_desde is not None and anio_i < anio_desde:
                continue
            if anio_hasta is not None and anio_i > anio_hasta:
                continue
            if meses is not None and mes not in meses:
                continue
            ruta = os.path.join(root, archivo)
            archivos.append((ruta, anio, mes, nombre_columna_precip(anio, mes)))

    archivos.sort(key=lambda x: (x[1], x[2]))
    return archivos


def verificar_acceso_raster(ruta: str) -> bool:
    try:
        with rasterio.open(ruta, "r") as src:
            _ = src.bounds
        return True
    except Exception:
        return False


def _misma_malla(a, b, tolerancia: float = 1e-9) -> bool:
    return all(abs(x - y) <= tolerancia for x, y in zip(tuple(a)[:6], tuple(b)[:6]))


def verificar_malla_comun(
    archivos: list[tuple[str, str, str, str]],
    transform,
    width: int,
    height: int,
    log: Callable[[str], None] = _log_print,
) -> None:
    """Exige que todos los rasters compartan la misma malla.

    En modo puntos los índices de fila/columna se calculan una sola vez sobre el
    raster de referencia y se reutilizan en todos los meses. Si la carpeta mezcla
    rasters globales (7200×2000) con rasters recortados a Colombia, esos índices
    apuntarían a píxeles equivocados y el resultado sería silenciosamente falso.
    """
    incompatibles: list[str] = []
    for ruta, _anio, _mes, _col in archivos:
        try:
            with rasterio.open(ruta) as src:
                if (src.width, src.height) != (width, height) or not _misma_malla(
                    src.transform, transform
                ):
                    incompatibles.append(f"{Path(ruta).name} ({src.width}×{src.height}) — {ruta}")
        except Exception as exc:
            incompatibles.append(f"{Path(ruta).name} — ilegible: {exc}")

    if not incompatibles:
        return

    raise ValueError(
        f"{len(incompatibles)} raster(es) no comparten la malla del raster de "
        f"referencia ({width}×{height}). Es lo que ocurre cuando la carpeta mezcla "
        "CHIRPS globales con CHIRPS ya recortados a Colombia.\n\n"
        "Unifíquelos ejecutando:\n"
        "    python recortar_chirps_colombia.py \"<carpeta de rasters>\"\n\n"
        "Archivos con malla distinta (primeros 10):\n  - "
        + "\n  - ".join(incompatibles[:10])
    )


def _puntos_simples(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
    """Point / MultiPoint / otros → Point (primer punto o centroide)."""
    out = gdf.copy()

    def _simple(geom):
        if geom is None or geom.is_empty:
            return geom
        gt = geom.geom_type
        if gt == "Point":
            return geom
        if gt == "MultiPoint":
            return list(geom.geoms)[0] if len(geom.geoms) else geom.centroid
        return geom.centroid

    out["geometry"] = out.geometry.map(_simple)
    return out


def _detectar_tipo_geometria(gdf: gpd.GeoDataFrame) -> str:
    tipos = set(gdf.geom_type.dropna().unique())
    if not tipos:
        return "vacio"
    if tipos <= {"Point", "MultiPoint"}:
        return "puntos"
    if tipos & {"Polygon", "MultiPolygon"}:
        return "poligonos"
    return "mixto"


def cargar_vector_o_excel(
    ruta: str | Path,
    *,
    col_lat: str | None = None,
    col_lon: str | None = None,
    crs_puntos: str = "EPSG:4326",
    log: Callable[[str], None] = _log_print,
) -> tuple[gpd.GeoDataFrame, str]:
    """Carga shapefile/GPKG o Excel/CSV de puntos.

    Returns
    -------
    (gdf, tipo) donde tipo es 'puntos' o 'poligonos'.
    """
    ruta = Path(ruta)
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró el archivo: {ruta}")

    ext = ruta.suffix.lower()
    if ext in {".shp", ".gpkg", ".geojson", ".json", ".gml"}:
        log(f"   Leyendo capa vectorial: {ruta.name}")
        try:
            gdf = gpd.read_file(ruta, engine="pyogrio")
        except Exception:
            gdf = gpd.read_file(ruta)
        if gdf.crs is None:
            log("   ⚠ La capa no tiene CRS; se asume EPSG:4326 (WGS84).")
            gdf = gdf.set_crs("EPSG:4326")
        tipo = _detectar_tipo_geometria(gdf)
        if tipo == "puntos":
            gdf = _puntos_simples(gdf)
            log(f"   → {len(gdf):,} puntos · CRS={gdf.crs}")
        elif tipo == "poligonos":
            log(f"   → {len(gdf):,} polígonos · CRS={gdf.crs}")
        else:
            # Intentar puntos si hay centroides útiles
            log(f"   → Geometría mixta ({tipos_str(gdf)}); se usará centroide como punto.")
            gdf = _puntos_simples(gdf)
            tipo = "puntos"
        return gdf, tipo

    if ext in {".xlsx", ".xlsm", ".xls", ".csv"}:
        log(f"   Leyendo tabla de puntos: {ruta.name}")
        df = leer_tabla_rapida(ruta, log=log)
        if df.empty:
            raise ValueError("El archivo de puntos está vacío.")

        lat_col = col_lat or _col_si_existe(df, CANDIDATOS_LAT)
        lon_col = col_lon or _col_si_existe(df, CANDIDATOS_LON)
        if not lat_col or not lon_col:
            raise ValueError(
                "No se detectaron columnas de latitud/longitud.\n"
                f"Columnas disponibles: {list(df.columns)}\n"
                "Indique columnas con nombres como latitud/longitud o lat/lon."
            )

        lat, lon, validos = parsear_coordenadas(df, lat_col, lon_col, filtrar_colombia=True)
        n_invalidos = int((~validos).sum())
        n_total = len(df)
        if n_invalidos and n_invalidos < n_total:
            log(
                f"   ⚠ {n_invalidos:,}/{n_total:,} filas sin coordenadas válidas "
                f"(en Colombia). En modo «puntos» se omiten; use modo «híbrido» "
                f"para rellenarlas con precipitación municipal."
            )
        elif n_invalidos == n_total:
            raise ValueError(
                "Ninguna fila tiene coordenadas válidas en Colombia.\n"
                "Use modo híbrido/polígonos o corrija latitud/longitud."
            )

        df = df.loc[validos].copy()
        lat = lat.loc[validos]
        lon = lon.loc[validos]
        if df.empty:
            raise ValueError("No quedaron filas con coordenadas válidas.")

        gdf = gpd.GeoDataFrame(
            df,
            geometry=[Point(xy) for xy in zip(lon.tolist(), lat.tolist())],
            crs=crs_puntos,
        )
        log(f"   → {len(gdf):,} puntos desde Excel/CSV · CRS={crs_puntos}")
        log(f"   → Columnas usadas: lon={lon_col}, lat={lat_col}")
        return gdf, "puntos"

    raise ValueError(
        f"Formato no soportado: {ext}. Use .shp, .gpkg, .xlsx, .csv o similar."
    )


def leer_tabla_predios(ruta: str | Path, log: Callable[[str], None] = _log_print) -> pd.DataFrame:
    """Lee Excel/CSV de predios completo (sin filtrar por coordenadas)."""
    ruta = Path(ruta)
    log(f"   Leyendo tabla completa de predios: {ruta.name}")
    df = leer_tabla_rapida(ruta, log=log)
    if df.empty:
        raise ValueError("El archivo de predios está vacío.")
    return df


def detectar_columnas_predios(
    df: pd.DataFrame,
    *,
    col_lat: str | None = None,
    col_lon: str | None = None,
    col_depto: str | None = None,
    col_mpio: str | None = None,
) -> dict[str, str]:
    """Detecta columnas de lat/lon/depto/municipio en la base de predios."""
    lat = col_lat or _col_si_existe(df, CANDIDATOS_LAT)
    lon = col_lon or _col_si_existe(df, CANDIDATOS_LON)
    depto = col_depto or _col_si_existe(df, CANDIDATOS_DEPTO)
    mpio = col_mpio or _col_si_existe(df, CANDIDATOS_MPIO)
    faltan = [n for n, v in (("latitud", lat), ("longitud", lon), ("departamento", depto), ("municipio", mpio)) if not v]
    if faltan:
        raise ValueError(
            "Modo híbrido: faltan columnas en el Excel de predios.\n"
            f"  Requeridas (o equivalentes): latitud, longitud, departamento, municipio\n"
            f"  No detectadas: {faltan}\n"
            f"  Columnas del archivo: {list(df.columns)}"
        )
    return {"lat": lat, "lon": lon, "depto": depto, "mpio": mpio}  # type: ignore[return-value]


def cargar_municipios_dane(
    ruta_shp: str | Path | None = None,
    log: Callable[[str], None] = _log_print,
) -> gpd.GeoDataFrame:
    """Carga shapefile municipal DANE y arma clave_admin + centroide."""
    ruta = Path(ruta_shp) if ruta_shp else RUTA_MPIO_DEFAULT
    if not ruta.exists():
        raise FileNotFoundError(
            "No se encontró el shapefile de municipios DANE.\n"
            f"Ruta esperada: {ruta}\n"
            "Indique la ruta en el modo híbrido o copie MGN_ADM_MPIO_GRAFICO.shp "
            "en config/shapefile/."
        )
    log(f"   Cargando municipios DANE: {ruta.name}")
    try:
        gdf = gpd.read_file(ruta, engine="pyogrio")
    except Exception:
        gdf = gpd.read_file(ruta)
    if gdf.crs is None:
        gdf = gdf.set_crs("EPSG:4326")
    gdf = gdf.copy()
    gdf.columns = [c.lower() if c != "geometry" else c for c in gdf.columns]
    # renombres frecuentes
    if "dpto_cnmbr" not in gdf.columns:
        hallada = _col_si_existe(gdf, ["depto", "departamento", "departamen", "nom_dp"])
        if hallada:
            gdf = gdf.rename(columns={hallada: "dpto_cnmbr"})
    if "mpio_cnmbr" not in gdf.columns:
        hallada = _col_si_existe(gdf, ["municipio", "mpnombre", "nom_mpio"])
        if hallada:
            gdf = gdf.rename(columns={hallada: "mpio_cnmbr"})
    if "dpto_cnmbr" not in gdf.columns or "mpio_cnmbr" not in gdf.columns:
        raise ValueError(
            "El shapefile municipal no tiene dpto_cnmbr / mpio_cnmbr.\n"
            f"Columnas: {list(gdf.columns)}"
        )
    gdf["clave_admin"] = [
        clave_admin(d, m) for d, m in zip(gdf["dpto_cnmbr"], gdf["mpio_cnmbr"])
    ]
    # Centroide en CRS proyectado (MAGNA-SIRGAS / origen-nacional) y devolver a WGS84
    gdf_wgs = gdf.to_crs("EPSG:4326") if "4326" not in str(gdf.crs) else gdf
    try:
        centroides = gdf_wgs.to_crs("EPSG:9377").geometry.centroid.to_crs("EPSG:4326")
    except Exception:
        centroides = gdf_wgs.geometry.centroid
    gdf["lon_centroide"] = centroides.x
    gdf["lat_centroide"] = centroides.y
    log(f"   → {len(gdf):,} municipios · CRS={gdf.crs}")
    return gdf


def cargar_precip_municipal_precalculada(
    ruta: str | Path,
    *,
    log: Callable[[str], None] = _log_print,
) -> tuple[pd.DataFrame, list[str]]:
    """Carga un resultado municipal YA calculado como tabla de consulta.

    Acepta el Excel/CSV/Parquet/GPKG que produce este mismo script en modo
    polígonos (columnas dpto_cnmbr, mpio_cnmbr, mpio_cdpmp y una columna por
    mes: 1991_enero … 2024_diciembre).

    Returns
    -------
    (tabla, columnas_mes) con la tabla indexada por ``clave_admin``.
    """
    ruta = Path(ruta)
    if not ruta.exists():
        raise FileNotFoundError(
            f"No se encontró el archivo municipal precalculado:\n{ruta}"
        )

    # El Parquet hermano trae lo mismo y se lee en ~0,2 s en vez de ~20 s
    if ruta.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}:
        hermano = ruta.with_name(f"{ruta.stem}_precipitacion.parquet")
        if hermano.exists():
            log(f"   Usando Parquet hermano (más rápido): {hermano.name}")
            ruta = hermano

    log(f"   Cargando precipitación municipal precalculada: {ruta.name}")
    df = leer_tabla_rapida(ruta, log=log)
    if df.empty:
        raise ValueError("El archivo municipal precalculado está vacío.")

    col_depto = _col_si_existe(df, ["dpto_cnmbr"] + CANDIDATOS_DEPTO)
    col_mpio = _col_si_existe(df, ["mpio_cnmbr"] + CANDIDATOS_MPIO)
    if not col_depto or not col_mpio:
        raise ValueError(
            "El archivo municipal precalculado no tiene columnas de "
            "departamento y municipio.\n"
            f"Columnas: {list(df.columns)[:25]}…"
        )

    columnas_mes = [c for c in df.columns if PATRON_COL_MES.match(str(c))]
    if not columnas_mes:
        raise ValueError(
            "El archivo municipal precalculado no tiene columnas de mes con el "
            "formato AAAA_mes (p. ej. 2024_marzo).\n"
            f"Columnas: {list(df.columns)[:25]}…"
        )

    meta = [
        c for c in ("dpto_cnmbr", "mpio_cnmbr", "mpio_cdpmp", "dpto_ccdgo")
        if c in df.columns
    ]
    tabla = df[[col_depto, col_mpio] + [c for c in meta if c not in (col_depto, col_mpio)] + columnas_mes].copy()
    tabla["clave_admin"] = claves_admin_serie(tabla[col_depto], tabla[col_mpio])
    tabla = tabla[tabla["clave_admin"].str.strip("|") != ""]

    # Números como float32 (mitad de RAM, suficiente precisión para mm)
    for c in columnas_mes:
        tabla[c] = pd.to_numeric(tabla[c], errors="coerce").astype(np.float32)

    if tabla["clave_admin"].duplicated().any():
        n_dup = int(tabla["clave_admin"].duplicated().sum())
        log(f"   ⚠ {n_dup:,} municipio(s) repetido(s) en el precalculado: se promedian.")
        agg: dict[str, Any] = {c: "mean" for c in columnas_mes}
        for c in meta:
            if c in tabla.columns:
                agg[c] = "first"
        tabla = tabla.groupby("clave_admin", as_index=False).agg(agg)

    tabla = tabla.set_index("clave_admin")
    anios = sorted({str(c).split("_")[0] for c in columnas_mes})
    log(
        f"   → {len(tabla):,} municipios · {len(columnas_mes)} meses "
        f"({anios[0]} – {anios[-1]}) · sin estadística zonal (reutilizado)"
    )
    return tabla, columnas_mes


def extraer_precip_municipios(
    gdf_mpio: gpd.GeoDataFrame,
    archivos: list[tuple[str, str, str, str]],
    *,
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
    pct_ini: int = 10,
    pct_fin: int = 40,
) -> tuple[pd.DataFrame, list[str]]:
    """Media zonal CHIRPS por municipio. Devuelve tabla (clave_admin + meses)."""
    gdf = gdf_mpio.copy()
    columnas_precip: list[str] = []
    total = len(archivos)
    for idx, (raster_path, _anio, _mes, nombre_col) in enumerate(archivos, 1):
        if progreso:
            span = max(pct_fin - pct_ini, 1)
            progreso(pct_ini + int(span * idx / max(total, 1)), f"Municipios {idx}/{total}")
        log(f"   [mun {idx}/{total}] {Path(raster_path).name} → {nombre_col}")
        gdf = extraer_media_poligonos(gdf, raster_path, nombre_col, log=log)
        columnas_precip.append(nombre_col)

    cols = ["clave_admin", "lon_centroide", "lat_centroide"] + columnas_precip
    # Conservar códigos DANE si existen
    for c in ("dpto_cnmbr", "mpio_cnmbr", "mpio_cdpmp", "dpto_ccdgo"):
        if c in gdf.columns and c not in cols:
            cols.insert(1, c)
    tabla = pd.DataFrame(gdf[[c for c in cols if c in gdf.columns]].copy())
    # Si hay claves duplicadas (raro), promediar
    if tabla["clave_admin"].duplicated().any():
        log("   ⚠ Claves municipales duplicadas: se promedian valores.")
        num_cols = [c for c in columnas_precip if c in tabla.columns]
        agg = {c: "mean" for c in num_cols}
        for c in ("lon_centroide", "lat_centroide"):
            if c in tabla.columns:
                agg[c] = "first"
        for c in ("dpto_cnmbr", "mpio_cnmbr", "mpio_cdpmp", "dpto_ccdgo"):
            if c in tabla.columns:
                agg[c] = "first"
        tabla = tabla.groupby("clave_admin", as_index=False).agg(agg)
    return tabla, columnas_precip


def _asignar_por_bloques(
    destino: np.ndarray,
    fuente: np.ndarray,
    filas_destino: np.ndarray,
    filas_fuente: np.ndarray,
    bloque: int = 200_000,
) -> None:
    """destino[filas_destino] = fuente[filas_fuente[filas_destino]] por bloques.

    Copia vectorizada (una sola pasada de numpy en vez de un map de pandas por
    cada uno de los cientos de meses) y por bloques para no crear un temporal
    de varios GB cuando la base tiene cientos de miles de filas.
    """
    if filas_destino.size == 0 or destino.shape[1] == 0:
        return
    for ini in range(0, filas_destino.size, bloque):
        sub = filas_destino[ini:ini + bloque]
        destino[sub, :] = fuente[filas_fuente[sub], :]


def procesar_hibrido_predios(
    df_predios: pd.DataFrame,
    archivos: list[tuple[str, str, str, str]],
    *,
    cols: dict[str, str],
    ruta_municipios: str | Path | None = None,
    tabla_municipal: pd.DataFrame | None = None,
    columnas_mes_municipal: list[str] | None = None,
    agregar_acumulado: bool = True,
    n_workers: int | None = None,
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
) -> tuple[gpd.GeoDataFrame, list[str], list[str], pd.DataFrame]:
    """Precipitación por predio: punto si hay coords; si no, valor municipal.

    El valor municipal sale de ``tabla_municipal`` (resultado ya calculado,
    indexado por clave_admin) cuando se entrega; si no, se calcula la media
    zonal sobre el shapefile DANE.

    Returns
    -------
    (gdf_resultado, columnas_atributo, columnas_precip, df_municipios_sin_match)
    """
    def _prog(pct: int, texto: str = "") -> None:
        if progreso:
            progreso(max(0, min(100, pct)), texto)

    n = len(df_predios)
    lat_col, lon_col = cols["lat"], cols["lon"]
    depto_col, mpio_col = cols["depto"], cols["mpio"]

    lat, lon, mask_punto = parsear_coordenadas(
        df_predios, lat_col, lon_col, filtrar_colombia=True
    )
    v_punto = mask_punto.to_numpy()
    n_punto = int(v_punto.sum())
    n_sin = n - n_punto
    log(f"   Predios con coords válidas (Colombia): {n_punto:,}")
    log(f"   Predios sin coords / inválidas → municipio: {n_sin:,}")

    df = df_predios.copy()
    t_k = time.time()
    df["clave_admin"] = claves_admin_serie(df[depto_col], df[mpio_col]).to_numpy()
    log(f"   Claves depto|municipio normalizadas [{time.time() - t_k:.1f} s]")
    df["fuente_precip"] = np.where(v_punto, "punto", "municipio")

    # El esquema de salida son los meses de los rasters seleccionados
    columnas_precip = [a[3] for a in archivos]
    n_meses = len(columnas_precip)

    # ---------- 1) Fuente del valor municipal ----------
    usar_precalc = tabla_municipal is not None
    if usar_precalc:
        _prog(8, "Precipitación municipal precalculada…")
        log("\n[1/2] Valor municipal: archivo YA calculado (sin estadística zonal)")
        mun_idx = tabla_municipal
        cols_mes_mun = columnas_mes_municipal or [
            c for c in mun_idx.columns if PATRON_COL_MES.match(str(c))
        ]
        log(f"   {len(mun_idx):,} municipios · {len(cols_mes_mun)} meses disponibles")
    else:
        _prog(8, "Extrayendo precipitación municipal…")
        log("\n[1/2] Precipitación por municipio (media zonal CHIRPS)…")
        gdf_mpio = cargar_municipios_dane(ruta_municipios, log=log)
        tabla_mun, cols_mes_mun = extraer_precip_municipios(
            gdf_mpio,
            archivos,
            log=log,
            progreso=progreso,
            pct_ini=8,
            pct_fin=38,
        )
        mun_idx = tabla_mun.set_index("clave_admin")

    # Meses pedidos que la fuente municipal no cubre → quedan en blanco
    meses_sin_cobertura = [c for c in columnas_precip if c not in mun_idx.columns]
    if meses_sin_cobertura:
        log(
            f"   ⚠ {len(meses_sin_cobertura)} mes(es) NO están en la fuente municipal: "
            f"las filas sin coordenadas quedarán vacías en esos meses."
        )
        log(
            "      " + ", ".join(meses_sin_cobertura[:12])
            + (" …" if len(meses_sin_cobertura) > 12 else "")
        )

    # ---------- Emparejamiento depto|municipio ----------
    claves = df["clave_admin"].to_numpy()
    pos = mun_idx.index.get_indexer(pd.Index(claves))
    match_similitud = np.zeros(n, dtype=bool)

    pendientes = pd.unique(claves[(pos < 0) & (~v_punto)])
    if len(pendientes):
        log(f"\n   {len(pendientes)} municipio(s) sin coincidencia exacta; buscando por similitud…")
        mapa = resolver_claves_similares(pendientes, mun_idx.index, log=log)
        if mapa:
            nuevas = pd.Series(claves).map(mapa)
            corregidas = nuevas.notna().to_numpy()
            claves = np.where(corregidas, nuevas.to_numpy(), claves)
            df["clave_admin"] = claves
            pos = mun_idx.index.get_indexer(pd.Index(claves))
            match_similitud = corregidas & (pos >= 0)
            log(f"   ✓ {len(mapa)} emparejado(s) por similitud (revise la lista):")
            for origen, destino in list(mapa.items())[:25]:
                log(f"      · {origen}  →  {destino}")
            if len(mapa) > 25:
                log(f"      … y {len(mapa) - 25} más")
        no_resueltas = [k for k in pendientes if k not in mapa]
        if no_resueltas:
            log(f"   ⚠ {len(no_resueltas)} municipio(s) siguen sin match (quedan sin_dato):")
            for k in no_resueltas[:15]:
                log(f"      · {k}")
            if len(no_resueltas) > 15:
                log(f"      … y {len(no_resueltas) - 15} más")

    df["match_municipio"] = np.where(
        pos < 0, "sin_match", np.where(match_similitud, "similitud", "exacto")
    )

    # Matriz municipal alineada al esquema de salida (NaN en meses sin cobertura)
    cols_disponibles = [(j, c) for j, c in enumerate(columnas_precip) if c in mun_idx.columns]
    matriz_mun = np.full((len(mun_idx), n_meses), np.nan, dtype=np.float32)
    if cols_disponibles:
        js = [j for j, _c in cols_disponibles]
        cs = [c for _j, c in cols_disponibles]
        matriz_mun[:, js] = (
            mun_idx[cs].apply(pd.to_numeric, errors="coerce").to_numpy(dtype=np.float32)
        )

    # ---------- Matriz final ----------
    matriz = np.full((n, n_meses), np.nan, dtype=np.float32)
    idx_mun = np.flatnonzero((~v_punto) & (pos >= 0))
    if idx_mun.size:
        t_g = time.time()
        _asignar_por_bloques(matriz, matriz_mun, idx_mun, pos)
        log(
            f"   Valor municipal asignado a {idx_mun.size:,} predios sin coordenadas "
            f"[{time.time() - t_g:.1f} s]"
        )

    # ---------- 2) Muestreo puntual sobre los que tienen coords ----------
    pct_ini_pts = 12 if usar_precalc else 40
    if n_punto > 0:
        _prog(pct_ini_pts, "Muestreando precipitación en puntos…")
        log(f"\n[2/2] Muestreo CHIRPS en {n_punto:,} puntos con coordenadas…")
        xs = lon.loc[mask_punto].to_numpy(dtype=np.float64)
        ys = lat.loc[mask_punto].to_numpy(dtype=np.float64)
        # CRS de los rasters
        with rasterio.open(archivos[0][0]) as src0:
            raster_crs = src0.crs
        # Puntos en WGS84; reproyectar si el raster no es 4326
        if raster_crs and "4326" not in str(raster_crs):
            gtmp = gpd.GeoDataFrame(
                geometry=gpd.points_from_xy(xs, ys),
                crs="EPSG:4326",
            ).to_crs(raster_crs)
            xs, ys = _coords_xy(gtmp)

        workers = n_workers
        if workers is None:
            workers = workers_por_defecto(len(archivos))

        def _prog_pts(pct: int, texto: str = "") -> None:
            # Remapea el progreso del muestreo (≈15–85) al tramo disponible
            if progreso:
                p_norm = max(0.0, min(1.0, (pct - 15) / 70.0))
                span = 84 - pct_ini_pts
                progreso(pct_ini_pts + int(p_norm * span), texto or "Muestreo puntos")

        _cols_pt, matriz_pt = extraer_puntos_masivo_paralelo(
            archivos, xs, ys, n_workers=workers, log=log, progreso=_prog_pts
        )
        # Alinear columnas por nombre (orden debería coincidir)
        idx_pt = np.flatnonzero(v_punto)
        if list(_cols_pt) == list(columnas_precip):
            matriz[idx_pt, :] = matriz_pt
        else:
            col_a_j = {c: j for j, c in enumerate(columnas_precip)}
            for j_pt, c in enumerate(_cols_pt):
                if c in col_a_j:
                    matriz[idx_pt, col_a_j[c]] = matriz_pt[:, j_pt]
        del matriz_pt

        # Punto que no cayó en el raster → rescatar con el municipio
        if n_meses:
            todo_nan_pt = np.all(np.isnan(matriz[idx_pt, :]), axis=1)
            if todo_nan_pt.any():
                fuera = idx_pt[todo_nan_pt]
                con_mun = fuera[pos[fuera] >= 0]
                sin_mun = fuera[pos[fuera] < 0]
                log(
                    f"   ⚠ {fuera.size:,} punto(s) fuera de la malla del raster; "
                    f"{con_mun.size:,} se rescatan con el valor municipal."
                )
                if con_mun.size:
                    _asignar_por_bloques(matriz, matriz_mun, con_mun, pos)
                    df.loc[df.index[con_mun], "fuente_precip"] = "municipio_rescate"
                if sin_mun.size:
                    df.loc[df.index[sin_mun], "fuente_precip"] = "sin_dato"
    else:
        log("\n[2/2] No hay puntos con coordenadas: solo se usa valor municipal.")

    del matriz_mun

    # Filas sin punto y sin match municipal → sin_dato
    sin_dato = (~v_punto) & (pos < 0)
    if sin_dato.any():
        df.loc[df.index[sin_dato], "fuente_precip"] = "sin_dato"

    # ---------- Geometría ----------
    # Punto real si hay coords; centroide municipal solo si la fuente municipal
    # lo trae (el shapefile sí, un Excel precalculado normalmente no).
    hay_centroides = {"lon_centroide", "lat_centroide"} <= set(mun_idx.columns)
    xs_all = lon.to_numpy(dtype=float)
    ys_all = lat.to_numpy(dtype=float)
    if hay_centroides:
        lon_c = np.full(n, np.nan)
        lat_c = np.full(n, np.nan)
        ok = pos >= 0
        lon_c[ok] = mun_idx["lon_centroide"].to_numpy(dtype=float)[pos[ok]]
        lat_c[ok] = mun_idx["lat_centroide"].to_numpy(dtype=float)[pos[ok]]
        xs_all = np.where(v_punto, xs_all, lon_c)
        ys_all = np.where(v_punto, ys_all, lat_c)
    else:
        xs_all = np.where(v_punto, xs_all, np.nan)
        ys_all = np.where(v_punto, ys_all, np.nan)
        if n_sin:
            log(
                f"   ℹ {n_sin:,} filas sin coordenadas quedan sin geometría "
                f"(sí llevan el valor municipal en las columnas de precipitación)."
            )

    finitos = np.isfinite(xs_all) & np.isfinite(ys_all)
    geoms = np.asarray(gpd.points_from_xy(xs_all, ys_all), dtype=object)
    geoms[~finitos] = None

    # Códigos DANE útiles
    for c_dane in ("mpio_cdpmp", "dpto_ccdgo"):
        if c_dane in mun_idx.columns:
            valores = mun_idx[c_dane].to_numpy()
            salida = np.full(n, None, dtype=object)
            ok = pos >= 0
            salida[ok] = valores[pos[ok]]
            df[c_dane] = salida

    # Reporte de municipios no emparejados (para corregir la base)
    mask_rep = (pos < 0) & (~v_punto)
    if mask_rep.any():
        df_sin_match = (
            df.loc[mask_rep, [depto_col, mpio_col, "clave_admin"]]
            .astype(str)
            .groupby([depto_col, mpio_col, "clave_admin"], dropna=False)
            .size()
            .reset_index(name="n_registros")
            .sort_values("n_registros", ascending=False)
        )
        log(
            f"\n   ⚠ {int(mask_rep.sum()):,} predios sin coords y sin municipio "
            f"({len(df_sin_match)} combinaciones depto/municipio)."
        )
    else:
        df_sin_match = pd.DataFrame(columns=[depto_col, mpio_col, "clave_admin", "n_registros"])

    # ---------- Armar GeoDataFrame ----------
    df_out = df.drop(columns=["_lat_num", "_lon_num"], errors="ignore")
    df_prec = pd.DataFrame(matriz, columns=columnas_precip, index=df_out.index, copy=False)
    gdf = gpd.GeoDataFrame(
        pd.concat([df_out, df_prec], axis=1),
        geometry=geoms,
        crs="EPSG:4326",
    )

    if agregar_acumulado and n_meses > 0:
        log("   Calculando precipitación acumulada…")
        acum = np.nansum(matriz, axis=1).astype(np.float32)
        todo_nan = np.all(np.isnan(matriz), axis=1)
        acum = np.where(todo_nan, np.nan, acum)
        gdf["prec_acum"] = acum
        columnas_precip = list(columnas_precip) + ["prec_acum"]

    # Resumen de fuentes
    conteo = gdf["fuente_precip"].value_counts(dropna=False)
    log("\n   Resumen fuente de precipitación:")
    for fuente, cnt in conteo.items():
        log(f"      · {fuente}: {cnt:,}")

    columnas_base = [c for c in gdf.columns if c not in columnas_precip and c != "geometry"]
    _prog(85, "Híbrido listo para exportar…")
    return gdf, columnas_base, list(columnas_precip), df_sin_match


def tipos_str(gdf: gpd.GeoDataFrame) -> str:
    return ", ".join(sorted(set(gdf.geom_type.dropna().astype(str))))


def _coords_xy(gdf: gpd.GeoDataFrame) -> tuple[np.ndarray, np.ndarray]:
    """Extrae arrays x,y de geometrías Point (tras _puntos_simples)."""
    try:
        xs = gdf.geometry.x.to_numpy(dtype=np.float64, copy=True)
        ys = gdf.geometry.y.to_numpy(dtype=np.float64, copy=True)
        return xs, ys
    except Exception:
        xs = np.empty(len(gdf), dtype=np.float64)
        ys = np.empty(len(gdf), dtype=np.float64)
        for i, g in enumerate(gdf.geometry.values):
            if g is None or g.is_empty:
                xs[i] = np.nan
                ys[i] = np.nan
            else:
                xs[i] = g.x
                ys[i] = g.y
        return xs, ys


def calcular_indices_pixel(
    xs: np.ndarray,
    ys: np.ndarray,
    transform,
    height: int,
    width: int,
) -> tuple[np.ndarray, np.ndarray, np.ndarray]:
    """Fila/columna de píxel y máscara de validez (dentro del raster)."""
    # rowcol acepta arrays
    finitos = np.isfinite(xs) & np.isfinite(ys)
    rows = np.full(xs.shape[0], -1, dtype=np.int32)
    cols = np.full(xs.shape[0], -1, dtype=np.int32)
    if not finitos.any():
        return rows, cols, finitos

    r, c = rowcol(transform, xs[finitos], ys[finitos], op=np.floor)
    r = np.asarray(r, dtype=np.int32)
    c = np.asarray(c, dtype=np.int32)
    rows[finitos] = r
    cols[finitos] = c
    valid = finitos & (rows >= 0) & (rows < height) & (cols >= 0) & (cols < width)
    rows[~valid] = -1
    cols[~valid] = -1
    return rows, cols, valid


def _sample_raster_en_indices(payload: tuple) -> tuple[str, np.ndarray, str | None]:
    """Worker multiproceso (debe ser picklable de nivel módulo).

    payload = (raster_path, rows_path, cols_path, valid_path, col_name, nodata_fallback)
    """
    raster_path, rows_path, cols_path, valid_path, col_name, nodata_fallback = payload
    try:
        rows = np.load(rows_path, mmap_mode="r")
        cols = np.load(cols_path, mmap_mode="r")
        valid = np.load(valid_path, mmap_mode="r")
        n = rows.shape[0]
        out = np.full(n, np.nan, dtype=np.float32)
        with rasterio.open(raster_path) as src:
            data = src.read(1)
            nd = src.nodata if src.nodata is not None else nodata_fallback
            if valid.any():
                vals = data[rows[valid], cols[valid]].astype(np.float32, copy=False)
                if nd is not None:
                    vals = np.where(vals == np.float32(nd), np.nan, vals)
                # CHIRPS / nodata encubierto
                vals = np.where(vals < np.float32(-9000), np.nan, vals)
                out[valid] = vals
        return col_name, out, None
    except Exception as exc:  # noqa: BLE001 — se reporta al padre
        n = 0
        try:
            n = int(np.load(rows_path, mmap_mode="r").shape[0])
        except Exception:
            pass
        return col_name, np.full(max(n, 1), np.nan, dtype=np.float32), str(exc)


def estimar_tiempo_muestreo(n_puntos: int, n_rasters: int, n_workers: int) -> dict[str, float]:
    """Estimación empírica calibrada (I/O de TIF + escritura).

    En un PC de referencia (16 núcleos, SSD): ~10 meses/s con 50k pts y 8 workers.
    Con 2M pts el indexado sigue siendo barato; el techo suele ser el disco al
    leer ~60 MB × N TIF en paralelo y al escribir Parquet/GPKG.
    """
    workers = max(1, n_workers)
    # Tiempo por raster si fuera secuencial (lectura ~0.3–1.2 s + sample)
    seg_por_raster = 0.40 + (n_puntos / 2_000_000.0) * 0.55
    # Paralelismo con saturación de disco (no escala lineal más allá de ~8–12)
    eff_workers = min(workers, 12) * 0.75
    muestreo = (n_rasters * seg_por_raster) / max(eff_workers, 1.0)
    gb_matriz = (n_puntos * n_rasters * 4) / (1024 ** 3)
    # Carga capa + índices
    carga = 20.0 + (n_puntos / 2_000_000.0) * 90.0
    # Parquet zstd + GPKG slim
    escritura = 40.0 + gb_matriz * 70.0 + (n_puntos / 2_000_000.0) * 180.0
    return {
        "seg_muestreo": muestreo,
        "seg_escritura": escritura,
        "seg_carga": carga,
        "seg_total": muestreo + escritura + carga,
        "gb_matriz": gb_matriz,
    }


def extraer_puntos_masivo_paralelo(
    archivos: list[tuple[str, str, str, str]],
    xs: np.ndarray,
    ys: np.ndarray,
    *,
    n_workers: int | None = None,
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
) -> tuple[list[str], np.ndarray]:
    """Muestrea todos los meses en paralelo. Devuelve (nombres_col, matriz float32)."""
    if not archivos:
        return [], np.zeros((len(xs), 0), dtype=np.float32)

    ref_path = archivos[0][0]
    with rasterio.open(ref_path) as src:
        transform = src.transform
        height, width = src.height, src.width
        raster_crs = src.crs
        nodata = src.nodata if src.nodata is not None else NODATA_CHIRPS

    log(f"   Raster de referencia: {Path(ref_path).name}")
    log(f"   Dimensiones: {width}×{height} · CRS={raster_crs}")

    t_malla = time.time()
    verificar_malla_comun(archivos, transform, height=height, width=width, log=log)
    log(
        f"   Malla común verificada en {len(archivos)} raster(es) "
        f"[{time.time() - t_malla:.1f} s]"
    )

    t_idx = time.time()
    rows, cols, valid = calcular_indices_pixel(xs, ys, transform, height, width)
    n_valid = int(valid.sum())
    log(
        f"   Índices de píxel: {n_valid:,}/{len(xs):,} puntos dentro del raster "
        f"[{time.time() - t_idx:.1f} s]"
    )
    if n_valid == 0:
        raise ValueError(
            "Ningún punto cae dentro de la extensión del raster CHIRPS. "
            "Revise el CRS y las coordenadas (deben ser lon/lat WGS84)."
        )

    n_pts = len(xs)
    n_meses = len(archivos)
    workers = n_workers or workers_por_defecto(n_meses)
    est = estimar_tiempo_muestreo(n_pts, n_meses, workers)
    log(
        f"   Paralelo: {workers} procesos · {n_meses} meses · "
        f"matriz ≈ {est['gb_matriz']:.2f} GB (float32)"
    )
    log(
        f"   Tiempo estimado (orientativo): muestreo ~{est['seg_muestreo'] / 60:.0f} min · "
        f"total ~{est['seg_total'] / 60:.0f} min "
        f"(depende de disco SSD/HDD y carga del PC)"
    )

    # Índices en disco para que los workers los lean por mmap (sin re-pickle de 2M arrays)
    tmpdir = tempfile.mkdtemp(prefix="chirps_idx_")
    rows_path = os.path.join(tmpdir, "rows.npy")
    cols_path = os.path.join(tmpdir, "cols.npy")
    valid_path = os.path.join(tmpdir, "valid.npy")
    np.save(rows_path, rows)
    np.save(cols_path, cols)
    np.save(valid_path, valid)
    del rows, cols  # liberar; valid se reutiliza al final para stats

    matriz = np.full((n_pts, n_meses), np.nan, dtype=np.float32)
    nombres = [a[3] for a in archivos]
    nombre_a_idx = {n: i for i, n in enumerate(nombres)}

    tareas = [
        (ruta, rows_path, cols_path, valid_path, col, nodata)
        for ruta, _a, _m, col in archivos
    ]

    def _prog(pct: int, texto: str) -> None:
        if progreso:
            progreso(pct, texto)

    completados = 0
    errores: list[str] = []
    t_m = time.time()

    # En Windows spawn: el pool debe crearse en contexto seguro
    with ProcessPoolExecutor(max_workers=workers) as pool:
        futuros = {pool.submit(_sample_raster_en_indices, t): t[4] for t in tareas}
        for fut in as_completed(futuros):
            col_name, valores, err = fut.result()
            idx = nombre_a_idx[col_name]
            if valores.shape[0] == n_pts:
                matriz[:, idx] = valores
            else:
                errores.append(f"{col_name}: tamaño inesperado {valores.shape}")
            if err:
                errores.append(f"{col_name}: {err}")
            completados += 1
            if completados == 1 or completados % max(1, n_meses // 20) == 0 or completados == n_meses:
                elapsed = time.time() - t_m
                ritmo = completados / max(elapsed, 0.01)
                resta = (n_meses - completados) / max(ritmo, 0.01)
                log(
                    f"   [{completados}/{n_meses}] meses · "
                    f"{ritmo:.2f} mes/s · resta ≈ {resta / 60:.1f} min"
                )
            _prog(
                15 + int(70 * completados / max(n_meses, 1)),
                f"Muestreo paralelo {completados}/{n_meses}",
            )

    # Limpieza índices temporales
    for p in (rows_path, cols_path, valid_path):
        try:
            os.remove(p)
        except OSError:
            pass
    try:
        os.rmdir(tmpdir)
    except OSError:
        pass

    if errores:
        log(f"   ⚠ {len(errores)} aviso(s) en muestreo (primeros 5):")
        for e in errores[:5]:
            log(f"      · {e}")

    nulos_ref = int(np.isnan(matriz[:, 0]).sum()) if n_meses else 0
    log(
        f"   Muestreo terminado en {time.time() - t_m:.1f} s · "
        f"NaN en 1.er mes: {nulos_ref:,}"
    )
    return nombres, matriz


def extraer_media_poligonos(
    gdf: gpd.GeoDataFrame,
    raster_path: str,
    columna: str,
    log: Callable[[str], None] = _log_print,
) -> gpd.GeoDataFrame:
    """Promedio zonal por polígono (municipio / departamento)."""
    log(f"  Procesando {columna} (polígonos, media zonal)…")
    with rasterio.open(raster_path) as src:
        raster_crs = src.crs
        nodata = src.nodata if src.nodata is not None else NODATA_CHIRPS

    if gdf.crs != raster_crs:
        gdf_reproj = gdf.to_crs(raster_crs)
    else:
        gdf_reproj = gdf

    stats = zonal_stats(
        gdf_reproj.geometry,
        raster_path,
        stats=["mean"],
        nodata=nodata,
        all_touched=True,
    )
    promedios = [s["mean"] if s and s.get("mean") is not None else None for s in stats]
    gdf = gdf.copy()
    gdf[columna] = promedios
    nulos = sum(1 for v in promedios if v is None)
    if nulos:
        log(f"    - Advertencia: {nulos:,} polígonos sin datos")
    return gdf


#: Identificadores comunes a temperatura, precipitación y radiación solar.
COLUMNAS_ADMIN = [
    "nivel",
    "codigo_departamento",
    "departamento",
    "codigo_municipio",
    "municipio",
    "variable",
]


def ordenar_columnas_admin(df):
    """Deja los identificadores comunes al frente y en el orden acordado."""
    presentes = [c for c in COLUMNAS_ADMIN if c in df.columns]
    resto = [c for c in df.columns if c not in presentes]
    return df[presentes + resto]


def normalizar_identificadores_admin(
    gdf: gpd.GeoDataFrame,
    nivel: str,
) -> tuple[gpd.GeoDataFrame, list[str]]:
    """Renombra los campos DANE al esquema común del Observatorio.

    Las tres herramientas entregan los mismos identificadores para que las
    salidas se puedan comparar y, más adelante, apilar.
    """
    salida = gdf.copy()
    es_municipio = str(nivel).strip().lower().startswith("munici")
    salida["nivel"] = "municipio" if es_municipio else "departamento"
    salida["codigo_departamento"] = salida["dpto_ccdgo"].fillna("").astype(str)
    salida["departamento"] = salida["dpto_cnmbr"].fillna("").astype(str)
    if es_municipio:
        salida["codigo_municipio"] = salida["mpio_cdpmp"].fillna("").astype(str)
        salida["municipio"] = salida["mpio_cnmbr"].fillna("").astype(str)
    else:
        salida["codigo_municipio"] = ""
        salida["municipio"] = ""
    salida["variable"] = "precipitacion"
    sobrantes = [
        columna
        for columna in ("dpto_ccdgo", "dpto_cnmbr", "mpio_cdpmp", "mpio_cnmbr")
        if columna in salida.columns
    ]
    salida = salida.drop(columns=sobrantes)
    return ordenar_columnas_admin(salida), list(COLUMNAS_ADMIN)


def preparar_nivel_admin(
    gdf: gpd.GeoDataFrame,
    nivel: str,
    log: Callable[[str], None] = _log_print,
) -> tuple[gpd.GeoDataFrame, list[str]]:
    """Ajusta columnas y dissolve para municipio o departamento (DANE)."""
    cols_lower = {c.lower(): c for c in gdf.columns if c != "geometry"}
    gdf = gdf.copy()
    gdf.columns = [c.lower() if c != "geometry" else c for c in gdf.columns]

    if nivel == "Municipio":
        requeridas = ["dpto_cnmbr", "mpio_cnmbr", "mpio_cdpmp"]
        faltan = [c for c in requeridas if c not in gdf.columns]
        if faltan:
            # Alternativas frecuentes (DANE / otras capas)
            alt = {
                "dpto_cnmbr": ["depto", "departamen", "dpto_cnmb", "nom_dp", "departamento"],
                "mpio_cnmbr": ["mpnombre", "municipio", "mpio_cnmb", "nom_mpio"],
                "mpio_cdpmp": ["mpcodigo", "mpio_ccdgo", "cod_mpio", "codigo_mun"],
            }
            for dest, cands in alt.items():
                if dest not in gdf.columns:
                    hallada = _col_si_existe(gdf, cands)
                    if hallada:
                        gdf = gdf.rename(columns={hallada: dest})
            faltan = [c for c in requeridas if c not in gdf.columns]
        if faltan:
            raise ValueError(
                "Para análisis por Municipio se necesitan columnas tipo DANE:\n"
                f"  {requeridas}\n"
                f"Faltan: {faltan}\n"
                f"Columnas del archivo: {list(gdf.columns)}"
            )
        return normalizar_identificadores_admin(gdf, "Municipio")

    # Departamento
    if "dpto_cnmbr" not in gdf.columns:
        hallada = _col_si_existe(gdf, ["depto", "departamen", "departamento", "nom_dp"])
        if hallada:
            gdf = gdf.rename(columns={hallada: "dpto_cnmbr"})
    if "dpto_ccdgo" not in gdf.columns:
        hallada = _col_si_existe(gdf, ["dpto_cdpmp", "cod_dpto", "codigo_dep", "dpto_ccdgo"])
        if hallada:
            gdf = gdf.rename(columns={hallada: "dpto_ccdgo"})

    if "dpto_cnmbr" not in gdf.columns or "dpto_ccdgo" not in gdf.columns:
        raise ValueError(
            "Para análisis por Departamento se necesitan 'dpto_ccdgo' y 'dpto_cnmbr'.\n"
            f"Columnas: {list(gdf.columns)}"
        )

    if "mpio_cnmbr" in gdf.columns or "mpio_cdpmp" in gdf.columns:
        log("   Shapefile municipal detectado → dissolve por departamento…")
        gdf = gdf.dissolve(by=["dpto_ccdgo", "dpto_cnmbr"]).reset_index()

    return normalizar_identificadores_admin(gdf, "Departamento")


def _escribir_gpkg(gdf: gpd.GeoDataFrame, gpkg_path: str, log: Callable[[str], None]) -> None:
    if Path(gpkg_path).exists():
        try:
            Path(gpkg_path).unlink()
        except OSError:
            pass
    try:
        gdf.to_file(gpkg_path, driver="GPKG", layer="precipitacion", engine="pyogrio")
    except Exception:
        gdf.to_file(gpkg_path, driver="GPKG", layer="precipitacion")
    log(f"   ✓ GeoPackage: {gpkg_path}")
    log("     Capa: precipitacion")


def descargar_meses_faltantes(
    carpeta_base: str | Path,
    anio_desde: int,
    anio_hasta: int,
    meses: set[str] | None,
    cancelado: Callable[[], bool] = lambda: False,
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
) -> int:
    """Baja de CHIRPS los meses pedidos que no estén ya en rasters_colombia."""
    from descargar_chirps import (
        descargar_y_descomprimir,
        nombre_archivo_gz,
        nombre_archivo_tif,
        url_descarga,
    )
    from recorte_colombia import bbox_colombia, ruta_shapefile_colombia

    from observatorio_rutas import CARPETA_RASTERS

    carpeta_base = Path(carpeta_base)
    destino = carpeta_base / CARPETA_RASTERS
    pedidos = meses or set(MESES_NOMBRE)
    faltantes = [
        (anio, mes)
        for anio in range(anio_desde, anio_hasta + 1)
        for mes in sorted(pedidos)
        if not (destino / nombre_archivo_tif(anio, mes)).is_file()
    ]
    if not faltantes:
        log("   Están todos los meses pedidos; no hay nada que descargar.")
        return 0
    if not Path(ruta_shapefile_colombia()).exists():
        raise FileNotFoundError(
            "Faltan meses por descargar y no se encontró la capa de recorte:\n"
            f"{ruta_shapefile_colombia()}"
        )
    log(f"   Faltan {len(faltantes)} mes(es); se descargarán de CHIRPS 2.0.")
    destino.mkdir(parents=True, exist_ok=True)
    bbox = bbox_colombia()
    total = len(faltantes)
    for indice, (anio, mes) in enumerate(faltantes, start=1):
        if cancelado():
            raise InterruptedError("Descarga cancelada.")
        if progreso:
            progreso(
                int(2 * indice / total),
                f"Descargando {indice}/{total}: CHIRPS {anio}-{mes}",
            )
        log(f"   [descarga {indice}/{total}] CHIRPS {anio}-{mes}")
        descargar_y_descomprimir(
            url_descarga(anio, mes),
            str(destino / nombre_archivo_gz(anio, mes)),
            str(destino / nombre_archivo_tif(anio, mes)),
            True,
            bbox,
        )
    log(f"   Descarga terminada: {total} GeoTIFF nuevo(s).")
    return total


def procesar_precipitacion(
    carpeta_raster: str | Path,
    ruta_vector: str | Path,
    ruta_salida: str | Path,
    *,
    descargar_faltantes: bool = False,
    carpeta_base: str | Path | None = None,
    modo: str = "auto",
    nivel_admin: str = "Municipio",
    anio_desde: int | None = None,
    anio_hasta: int | None = None,
    meses: set[str] | None = None,
    agregar_acumulado: bool = True,
    formato_meses: str = "columnas",
    tipo_resultado: str = "individual",
    col_lat: str | None = None,
    col_lon: str | None = None,
    col_depto: str | None = None,
    col_mpio: str | None = None,
    ruta_municipios: str | Path | None = None,
    ruta_municipal_precalc: str | Path | None = None,
    n_workers: int | None = None,
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
) -> dict[str, Any]:
    """Motor principal de extracción CHIRPS.

    modo: 'auto' | 'puntos' | 'poligonos' | 'hibrido'
    formato_meses: 'columnas' | 'filas' para las salidas CSV/Excel.
    tipo_resultado: 'individual' conserva cada año y mes; 'media' o 'mediana'
      entrega el agregado climatológico mensual (media_AAAA_AAAA_enero o
      mediana_AAAA_AAAA_enero). No se generan GeoTIFF nuevos: se calcula sobre
      los valores ya extraídos.
    n_workers: procesos en paralelo para muestreo de puntos (default ≈ CPU-1).

    Híbrido (bases de predios con coords incompletas):
      - Si hay lat/lon válidas en Colombia → valor del píxel CHIRPS en el punto.
      - Si no → valor del municipio (por depto + municipio).
      - ``ruta_municipal_precalc``: resultado municipal ya calculado
        (Excel/CSV/Parquet/GPKG con columnas AAAA_mes). Si se entrega, NO se
        vuelve a correr estadística zonal; los meses que ese archivo no cubra
        quedan vacíos para las filas sin coordenadas.
      - Si no se entrega, se calcula la media zonal con el shapefile DANE.
      - Columna ``fuente_precip``: punto | municipio | municipio_rescate | sin_dato.
      - Columna ``match_municipio``: exacto | similitud | sin_match.
    """
    def _prog(pct: int, texto: str = "") -> None:
        if progreso:
            progreso(max(0, min(100, pct)), texto)

    t0 = time.time()
    tipo_resultado = climatologia.normalizar_tipo_resultado(tipo_resultado)
    formato_meses = (formato_meses or "columnas").strip().lower()
    if formato_meses not in {"columnas", "filas"}:
        raise ValueError(
            "formato_meses debe ser 'columnas' o 'filas'. "
            f"Valor recibido: {formato_meses!r}"
        )

    ruta_salida = Path(ruta_salida)
    if ruta_salida.suffix == "" or ruta_salida.is_dir():
        ruta_salida.mkdir(parents=True, exist_ok=True)
        base = ruta_salida / f"precipitacion_chirps_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    else:
        base = ruta_salida.with_suffix("")
        base.parent.mkdir(parents=True, exist_ok=True)

    _prog(2, "Buscando rasters CHIRPS…")
    log("=" * 70)
    log("Extracción de precipitación CHIRPS (motor paralelo)")
    log("=" * 70)
    log(f"Carpeta de rasters: {carpeta_raster}")
    log(f"CPU detectadas: {os.cpu_count() or '?'} · workers solicitados: {n_workers or 'auto'}")
    if descargar_faltantes:
        if anio_desde is None or anio_hasta is None:
            log(
                "   ⚠ Descarga automática omitida: indique año desde y año hasta."
            )
        else:
            descargar_meses_faltantes(
                carpeta_base or Path(carpeta_raster).parent,
                anio_desde,
                anio_hasta,
                meses,
                log=log,
                progreso=progreso,
            )
    archivos = listar_archivos_chirps(
        carpeta_raster,
        anio_desde=anio_desde,
        anio_hasta=anio_hasta,
        meses=meses,
    )
    if not archivos:
        raise FileNotFoundError(
            "No se encontraron archivos chirps-v2.0.YYYY.MM.tif en la carpeta "
            f"(ni subcarpetas).\nRuta: {carpeta_raster}"
        )
    log(
        f"→ {len(archivos)} raster(es) a procesar "
        f"({archivos[0][1]}-{archivos[0][2]} … {archivos[-1][1]}-{archivos[-1][2]})"
    )

    _prog(4, "Verificando muestra de rasters…")
    # No abrir los 560 al inicio: basta una muestra + el de referencia
    muestra_idx = sorted(set(
        [0, len(archivos) // 2, len(archivos) - 1]
        + list(range(0, len(archivos), max(1, len(archivos) // 8)))
    ))
    bloqueados = []
    for i in muestra_idx:
        r = archivos[i][0]
        if not verificar_acceso_raster(r):
            bloqueados.append(os.path.basename(r))
    if bloqueados:
        raise RuntimeError(
            "Rasters de muestra bloqueados o ilegibles:\n  - "
            + "\n  - ".join(bloqueados[:20])
        )

    total = len(archivos)
    columnas_base: list[str] = []
    columnas_precip: list[str] = []
    matriz: np.ndarray | None = None
    df_sin_match: pd.DataFrame | None = None
    ruta_vector_txt = str(ruta_vector or "").strip()
    if ruta_vector_txt and (modo or "").strip().lower() in {"poligonos", "polígonos"}:
        # En modo polígonos una tabla de predios nunca sirve: se manda a la capa
        # DANE del nivel elegido en lugar de abortar la corrida.
        if Path(ruta_vector_txt).suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}:
            log(
                "   ⚠ Modo polígonos con Excel/CSV indicado "
                f"({Path(ruta_vector_txt).name}): se ignora y se usa la capa DANE "
                f"de {nivel_admin}."
            )
            ruta_vector_txt = ""
    if not ruta_vector_txt:
        # Sin capa propia: se analiza sobre la capa DANE incluida en config,
        # igual que en la herramienta de temperatura.
        ruta_vector = ruta_capa_nivel(nivel_admin)
        if not ruta_vector.exists():
            raise FileNotFoundError(
                f"No se encontró la capa incluida para {nivel_admin}:\n"
                f"{ruta_vector}"
            )
        log(f"Capa de análisis incluida ({nivel_admin}): {ruta_vector.name}")
    else:
        ruta_vector = ruta_vector_txt
    ruta_vector = Path(ruta_vector)
    ext_vector = ruta_vector.suffix.lower()
    es_tabla = ext_vector in {".xlsx", ".xlsm", ".xls", ".csv"}

    # ---- Decidir modo efectivo (auto → híbrido si Excel mixto) ----
    modo_solicitado = (modo or "auto").strip().lower()
    df_tabla_cache: pd.DataFrame | None = None
    cols_tabla_cache: dict[str, str] | None = None
    if modo_solicitado in {"híbrido", "hibrido", "hybrid"}:
        modo_efectivo = "hibrido"
    elif modo_solicitado == "auto" and es_tabla:
        # Inspección rápida: si hay filas sin coords → híbrido
        log("\nModo auto: inspeccionando Excel/CSV para detectar coords incompletas…")
        df_peek = leer_tabla_predios(ruta_vector, log=log)
        try:
            cols_peek = detectar_columnas_predios(
                df_peek, col_lat=col_lat, col_lon=col_lon,
                col_depto=col_depto, col_mpio=col_mpio,
            )
            _lat, _lon, mask_v = parsear_coordenadas(
                df_peek, cols_peek["lat"], cols_peek["lon"], filtrar_colombia=True
            )
            n_ok, n_tot = int(mask_v.sum()), len(df_peek)
            if 0 < n_ok < n_tot:
                modo_efectivo = "hibrido"
                log(
                    f"   → Detectado mixto: {n_ok:,} con coords / {n_tot - n_ok:,} sin coords "
                    f"→ modo HÍBRIDO"
                )
            elif n_ok == 0:
                modo_efectivo = "hibrido"
                log("   → Ninguna coord válida → modo HÍBRIDO (solo municipal)")
            else:
                modo_efectivo = "puntos"
                log(f"   → Todas las filas con coords ({n_ok:,}) → modo PUNTOS")
            # reutilizar df si hybrid
            if modo_efectivo == "hibrido":
                df_tabla_cache = df_peek
                cols_tabla_cache = cols_peek
        except ValueError as exc_det:
            log(f"   ⚠ No se pudo decidir híbrido ({exc_det}); se intenta modo puntos.")
            modo_efectivo = "puntos"
            df_tabla_cache = None
            cols_tabla_cache = None
    else:
        modo_efectivo = modo_solicitado if modo_solicitado != "auto" else "auto"

    # -------------------- MODO HÍBRIDO --------------------
    if modo_efectivo == "hibrido":
        log("\n>>> MODO HÍBRIDO: punto si hay coords; si no, media municipal <<<")
        if df_tabla_cache is None:
            if not es_tabla:
                raise ValueError(
                    "El modo híbrido requiere un Excel/CSV de predios con columnas "
                    "latitud, longitud, departamento y municipio."
                )
            df_tabla_cache = leer_tabla_predios(ruta_vector, log=log)
            cols_tabla_cache = detectar_columnas_predios(
                df_tabla_cache,
                col_lat=col_lat, col_lon=col_lon,
                col_depto=col_depto, col_mpio=col_mpio,
            )
        assert cols_tabla_cache is not None
        log(
            f"   Columnas: lat={cols_tabla_cache['lat']}, lon={cols_tabla_cache['lon']}, "
            f"depto={cols_tabla_cache['depto']}, mpio={cols_tabla_cache['mpio']}"
        )

        tabla_municipal = None
        cols_mes_municipal = None
        if ruta_municipal_precalc:
            log("\nFuente del valor municipal: archivo precalculado")
            tabla_municipal, cols_mes_municipal = cargar_precip_municipal_precalculada(
                ruta_municipal_precalc, log=log
            )
        else:
            log("\nFuente del valor municipal: media zonal sobre shapefile DANE")

        gdf, columnas_base, columnas_precip, df_sin_match = procesar_hibrido_predios(
            df_tabla_cache,
            archivos,
            cols=cols_tabla_cache,
            ruta_municipios=ruta_municipios,
            tabla_municipal=tabla_municipal,
            columnas_mes_municipal=cols_mes_municipal,
            agregar_acumulado=agregar_acumulado,
            n_workers=n_workers,
            log=log,
            progreso=progreso,
        )
        del df_tabla_cache, tabla_municipal
        modo_efectivo = "hibrido"
    else:
        _prog(8, "Cargando puntos/polígonos…")
        log("\nCargando capa de análisis…")
        gdf, tipo_detectado = cargar_vector_o_excel(
            ruta_vector, col_lat=col_lat, col_lon=col_lon, log=log
        )

        if modo_efectivo == "auto":
            modo_efectivo = tipo_detectado
        else:
            if modo_efectivo == "poligonos" and tipo_detectado == "puntos":
                ruta_admin = ruta_capa_nivel(nivel_admin)
                if not ruta_admin.exists():
                    raise ValueError(
                        "Seleccionó modo polígonos pero el archivo contiene puntos, "
                        f"y no está la capa DANE incluida:\n{ruta_admin}\n"
                        "Use modo puntos/híbrido o un shapefile de municipios."
                    )
                log(
                    f"   ⚠ El archivo indicado ({ruta_vector.name}) contiene puntos: "
                    f"se usa la capa DANE de {nivel_admin} ({ruta_admin.name})."
                )
                gdf, tipo_detectado = cargar_vector_o_excel(ruta_admin, log=log)
            if modo_efectivo == "puntos" and tipo_detectado == "poligonos":
                log("   ⚠ Capa poligonal en modo puntos: se usará el centroide de cada polígono.")
                gdf = _puntos_simples(gdf)
                modo_efectivo = "puntos"

        if modo_efectivo == "poligonos":
            gdf, columnas_base = preparar_nivel_admin(gdf, nivel_admin, log=log)
            log(f"Nivel administrativo: {nivel_admin} · entidades: {len(gdf):,}")
            for idx, (raster_path, _anio, _mes, nombre_col) in enumerate(archivos, 1):
                _prog(10 + int(75 * idx / max(total, 1)), f"Raster {idx}/{total}: {nombre_col}")
                log(f"[{idx}/{total}] {Path(raster_path).name} → {nombre_col}")
                gdf = extraer_media_poligonos(gdf, raster_path, nombre_col, log=log)
                columnas_precip.append(nombre_col)
            if agregar_acumulado and columnas_precip:
                log("\nCalculando precipitación acumulada…")
                gdf["prec_acum"] = gdf[columnas_precip].apply(
                    pd.to_numeric, errors="coerce"
                ).sum(axis=1, min_count=1)
                columnas_precip = columnas_precip + ["prec_acum"]
        else:
            # -------------------- MODO PUNTOS MASIVO --------------------
            log(f"Modo puntos · registros: {len(gdf):,}")
            columnas_base = [c for c in gdf.columns if c != "geometry"]

            with rasterio.open(archivos[0][0]) as src0:
                raster_crs = src0.crs
            if gdf.crs is None:
                gdf = gdf.set_crs("EPSG:4326")
            if gdf.crs != raster_crs:
                log(f"   Reproyectando puntos {gdf.crs} → {raster_crs}…")
                gdf = gdf.to_crs(raster_crs)

            xs, ys = _coords_xy(gdf)
            workers = n_workers
            if workers is None:
                workers = workers_por_defecto(total)

            est = estimar_tiempo_muestreo(len(gdf), total, workers)
            log(
                f"\n⚠ Escala: {len(gdf):,} puntos × {total} meses "
                f"≈ {est['gb_matriz']:.2f} GB en RAM (float32) · "
                f"tiempo orientativo total ~{est['seg_total'] / 60:.0f} min"
            )

            _prog(12, "Muestreo paralelo de meses…")
            columnas_precip, matriz = extraer_puntos_masivo_paralelo(
                archivos, xs, ys,
                n_workers=workers,
                log=log,
                progreso=progreso,
            )

            # Adjuntar columnas de una vez (evita 560 asignaciones lentas)
            log("   Adjuntando columnas de precipitación al GeoDataFrame…")
            t_adj = time.time()
            crs_pts = gdf.crs
            df_prec = pd.DataFrame(matriz, columns=columnas_precip, index=gdf.index)
            gdf = pd.concat([gdf.drop(columns=columnas_precip, errors="ignore"), df_prec], axis=1)
            gdf = gpd.GeoDataFrame(gdf, geometry="geometry", crs=crs_pts)
            log(f"   Columnas adjuntadas en {time.time() - t_adj:.1f} s")

            if agregar_acumulado and matriz is not None and matriz.shape[1] > 0:
                log("   Calculando precipitación acumulada (nansum)…")
                acum = np.nansum(matriz, axis=1).astype(np.float32)
                # si toda la fila es NaN, nansum da 0 → dejar NaN
                todo_nan = np.all(np.isnan(matriz), axis=1)
                acum = np.where(todo_nan, np.nan, acum)
                gdf["prec_acum"] = acum
                columnas_precip = list(columnas_precip) + ["prec_acum"]
            # liberar matriz grande cuanto antes
            del matriz
            matriz = None

    # ---- Media o mediana climatológica (opcional, sobre lo ya extraído) ----
    if climatologia.es_tipo_agregado(tipo_resultado):
        etiqueta = (
            "mediana" if tipo_resultado == climatologia.TIPO_MEDIANA else "media"
        )
        _prog(86, f"Calculando {etiqueta} de los años de cada mes…")
        log(f"\nTipo de resultado: {etiqueta} climatológica mensual")
        if "prec_acum" in gdf.columns:
            gdf = gdf.drop(columns=["prec_acum"])
        columnas_precip = [c for c in columnas_precip if c != "prec_acum"]
        columnas_precip, _plan = climatologia.colapsar_dataframe(
            gdf,
            columnas_precip,
            tipo_resultado=tipo_resultado,
            log=log,
        )
        if agregar_acumulado and columnas_precip:
            log(
                f"   Acumulado = suma de los meses con {etiqueta} "
                "(año típico)."
            )
            gdf["prec_acum"] = gdf[columnas_precip].apply(
                pd.to_numeric, errors="coerce"
            ).sum(axis=1, min_count=1)
            columnas_precip = columnas_precip + ["prec_acum"]

    # Orden de columnas
    attrs = [c for c in columnas_base if c in gdf.columns and c != "geometry"]
    attrs = [c for c in attrs if c not in columnas_precip]
    cols_finales = attrs + columnas_precip + ["geometry"]
    cols_finales = [c for c in cols_finales if c in gdf.columns]
    gdf_final = gdf[cols_finales].copy()

    # id estable para unir GPKG slim ↔ Parquet
    gdf_final.insert(0, "id_punto", np.arange(len(gdf_final), dtype=np.int64))

    n_pts = len(gdf_final)
    n_meses_prec = len([c for c in columnas_precip if c != "prec_acum"])
    gpkg_completo = not (
        modo_efectivo in {"puntos", "hibrido"}
        and (n_pts > GPKG_ANCHO_MAX_PTOS or n_meses_prec > GPKG_ANCHO_MAX_MESES)
    )

    _prog(88, "Guardando resultados…")
    log("\nGuardando resultados…")
    productos: dict[str, str] = {}
    gpkg_path = f"{base}.gpkg"

    # -------- Parquet (rápido para tablas anchas / millones de filas) --------
    try:
        df_parq = gdf_final.drop(columns=["geometry"], errors="ignore").copy()
        if modo_efectivo in {"puntos", "hibrido"}:
            try:
                gdf_wgs = (
                    gdf_final.to_crs("EPSG:4326")
                    if gdf_final.crs and "4326" not in str(gdf_final.crs)
                    else gdf_final
                )
                # geometry puede ser None en filas sin_dato
                xs_p = []
                ys_p = []
                for g in gdf_wgs.geometry:
                    if g is not None and not g.is_empty:
                        xs_p.append(float(g.x))
                        ys_p.append(float(g.y))
                    else:
                        xs_p.append(np.nan)
                        ys_p.append(np.nan)
                df_parq["lon_wgs84"] = np.asarray(xs_p, dtype=np.float64)
                df_parq["lat_wgs84"] = np.asarray(ys_p, dtype=np.float64)
            except Exception:
                pass
        parquet_path = f"{base}_precipitacion.parquet"
        df_parq.to_parquet(parquet_path, index=False, compression="zstd")
        productos["parquet"] = parquet_path
        log(f"   ✓ Parquet (meses + atributos): {parquet_path}")
    except Exception as exc_pq:
        log(f"   ⚠ Parquet no escrito ({exc_pq}). ¿pip install pyarrow?")

    # -------- GeoPackage principal --------
    try:
        if gpkg_completo:
            log("   GPKG completo (geometría + atributos + meses)…")
            _escribir_gpkg(gdf_final, gpkg_path, log)
        else:
            log(
                f"   GPKG «slim» (geometría + atributos + prec_acum; "
                f"{n_pts:,} pts × {n_meses_prec} meses → meses van en Parquet)…"
            )
            cols_slim = (
                ["id_punto"]
                + [c for c in attrs if c in gdf_final.columns]
                + ([c for c in ("prec_acum",) if c in gdf_final.columns])
                + ["geometry"]
            )
            cols_slim = [c for c in cols_slim if c in gdf_final.columns]
            _escribir_gpkg(gdf_final[cols_slim], gpkg_path, log)
            log("     Una con Parquet por la columna id_punto para ver cada mes.")
        productos["gpkg"] = gpkg_path
    except Exception as exc_gpkg:
        raise RuntimeError(
            f"No se pudo escribir el GeoPackage de salida:\n{exc_gpkg}"
        ) from exc_gpkg

    # -------- CSV / Excel solo si caben --------
    # El Parquet/GPKG se conservan anchos para rendimiento y compatibilidad con
    # el modo híbrido. Esta elección afecta únicamente las salidas tabulares.
    df_tabla_ancha = gdf_final.drop(columns=["geometry"], errors="ignore")
    df_tabla: pd.DataFrame | None = df_tabla_ancha
    if formato_meses == "filas":
        columnas_mes_tabla = [
            c for c in columnas_precip
            if c in df_tabla_ancha.columns and climatologia.es_columna_periodo(str(c))
        ]
        atributos_largos = [
            c for c in df_tabla_ancha.columns
            if c not in columnas_mes_tabla and c != "prec_acum"
        ]
        filas_estimadas = len(df_tabla_ancha) * len(columnas_mes_tabla)
        cols_estimadas = len(atributos_largos) + 4
        celdas_estimadas = filas_estimadas * max(cols_estimadas, 1)
        if celdas_estimadas <= max(CSV_MAX_CELDAS, EXCEL_MAX_CELDAS):
            df_tabla = convertir_meses_a_filas(
                df_tabla_ancha, columnas_precip, log=log,
            )
            log(
                "   Formato tabular: meses en FILAS "
                "(anio, mes, nombre_mes, precipitacion_mm)."
            )
        else:
            df_tabla = None
            log(
                "   ℹ Tabla larga CSV/Excel omitida: tendría aproximadamente "
                f"{filas_estimadas:,} filas × {cols_estimadas} columnas "
                f"({celdas_estimadas:,} celdas). Acote años/meses o use "
                "«meses como columnas». El resultado completo permanece en el Parquet."
            )
    else:
        log("   Formato tabular: meses en COLUMNAS (AAAA_mes).")

    if df_tabla is not None:
        n_filas, n_cols = len(df_tabla), len(df_tabla.columns)
        n_celdas = n_filas * max(n_cols, 1)
    else:
        n_filas = n_cols = n_celdas = 0

    if df_tabla is not None and n_celdas <= CSV_MAX_CELDAS:
        csv_path = f"{base}.csv"
        try:
            df_tabla.to_csv(
                csv_path, index=False, encoding="utf-8-sig", sep=";", decimal=",",
            )
            productos["csv"] = csv_path
            log(f"   ✓ CSV: {csv_path}")
        except Exception as exc_csv:
            log(f"   ⚠ CSV no escrito ({exc_csv})")
    else:
        if df_tabla is not None:
            log(
                f"   ℹ CSV completo omitido ({n_filas:,}×{n_cols} = "
                f"{n_celdas:,} celdas). Los meses quedan en el Parquet."
            )
        log("   Se escribirá un resumen de atributos y precipitación acumulada.")
        # Resumen legible en Excel: atributos + acumulado, sin las columnas mensuales
        cols_resumen = [c for c in attrs if c in df_tabla_ancha.columns]
        if "id_punto" in df_tabla_ancha.columns and "id_punto" not in cols_resumen:
            cols_resumen = ["id_punto"] + cols_resumen
        if "prec_acum" in df_tabla_ancha.columns:
            cols_resumen = cols_resumen + ["prec_acum"]
        resumen_path = f"{base}_resumen.csv"
        try:
            df_tabla_ancha[cols_resumen].to_csv(
                resumen_path, index=False, encoding="utf-8-sig", sep=";", decimal=",",
            )
            productos["resumen"] = resumen_path
            log(
                f"   ✓ Resumen CSV (atributos + prec_acum, se abre en Excel): "
                f"{resumen_path}"
            )
        except Exception as exc_res:
            log(f"   ⚠ Resumen CSV no escrito ({exc_res})")

    # -------- Reporte de municipios no emparejados --------
    if df_sin_match is not None and len(df_sin_match):
        sin_match_path = f"{base}_municipios_sin_match.csv"
        try:
            df_sin_match.to_csv(
                sin_match_path, index=False, encoding="utf-8-sig", sep=";",
            )
            productos["sin_match"] = sin_match_path
            log(
                f"   ✓ Municipios sin match ({len(df_sin_match)}): {sin_match_path}"
            )
        except Exception as exc_sm:
            log(f"   ⚠ Reporte de municipios sin match no escrito ({exc_sm})")

    cabe_excel = (
        df_tabla is not None
        and n_filas < EXCEL_MAX_FILAS
        and n_cols < EXCEL_MAX_COLUMNAS
        and n_celdas <= EXCEL_MAX_CELDAS
    )
    if cabe_excel:
        excel_path = f"{base}.xlsx"
        try:
            df_tabla.to_excel(excel_path, index=False)
            productos["excel"] = excel_path
            log(f"   ✓ Excel: {excel_path}")
        except Exception as exc_xlsx:
            log(f"   ⚠ Excel no escrito ({exc_xlsx})")
    else:
        detalle_excel = (
            f"{n_filas:,} filas × {n_cols} columnas"
            if df_tabla is not None
            else "la tabla larga estimada supera los límites prácticos"
        )
        log(
            f"   ℹ Excel omitido: {detalle_excel}. Para obtener .xlsx, acote "
            "los años/meses; los meses siempre quedan completos en el Parquet."
        )

    _prog(100, "Completado")
    segundos = round(time.time() - t0, 1)
    log("\n" + "=" * 70)
    log(
        f"PROCESO COMPLETADO en {segundos}s ({segundos / 60:.1f} min) · "
        f"{n_pts:,} registros · {len(columnas_precip)} col. precip · "
        f"modo={modo_efectivo} · resultado={tipo_resultado}"
    )
    log(f"Archivo principal GPKG: {gpkg_path}")
    if "parquet" in productos:
        log(f"Tabla ancha Parquet:   {productos['parquet']}")
    log("=" * 70)

    return {
        "productos": productos,
        "n_registros": n_pts,
        "n_rasters": total,
        "modo": modo_efectivo,
        "columnas_precip": columnas_precip,
        "segundos": segundos,
        "base": str(base),
        "gpkg": gpkg_path,
        "n_workers": n_workers,
        "formato_meses": formato_meses,
        "tipo_resultado": tipo_resultado,
    }


# ===========================================================================
# Interfaz gráfica institucional
# ===========================================================================

class VentanaPrecipitacionChirps:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Precipitación CHIRPS — Observatorio · USPL / MADR")
        self.root.geometry("1010x900")
        self.root.minsize(900, 760)
        self.root.configure(bg=FONDO)

        self.cola: queue.Queue = queue.Queue()
        self.en_ejecucion = False

        self.var_raster = tk.StringVar()
        self.var_vector = tk.StringVar()
        self.var_salida = tk.StringVar()
        self.var_descargar = tk.BooleanVar(value=True)
        self.var_municipal_precalc = tk.StringVar()
        self.var_modo = tk.StringVar(value="auto")
        self.var_nivel = tk.StringVar(value="Municipio")
        self.var_acumulado = tk.BooleanVar(value=True)
        self.var_tipo_resultado = tk.StringVar(value="individual")
        self.var_formato_meses = tk.StringVar(value="columnas")
        self.var_anio_desde = tk.StringVar(value="")
        self.var_anio_hasta = tk.StringVar(value="")
        self.var_todos_meses = tk.BooleanVar(value=True)
        self.var_workers = tk.StringVar(value=str(workers_por_defecto()))
        self.vars_meses: dict[str, tk.BooleanVar] = {
            num: tk.BooleanVar(value=True) for num in MESES_NOMBRE
        }

        # La salida siempre acompaña a la carpeta base, igual que en
        # temperatura y radiación solar: <base>/estadisticas.
        self.var_raster.trace_add("write", self._sincronizar_salida)

        # Rutas de ejemplo conocidas del usuario
        for candidata in (
            Path(r"D:\min noviembre\codigo chips raster\tif precipitacion"),
            Path(r"D:\min noviembre\codigo chips raster"),
        ):
            if candidata.is_dir():
                self.var_raster.set(str(candidata))
                break
        if RUTA_MUNICIPAL_PRECALC_DEFAULT.exists():
            self.var_municipal_precalc.set(str(RUTA_MUNICIPAL_PRECALC_DEFAULT))
        predios_hint = Path(
            r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural"
            r"\Mayra Personal\Ministerio de Agricultura\BASE DE PREDIOS"
            r"\BASE PREDIOS 2C 2025\BASE_PREDIOS_2C_2025_geo.xlsx"
        )
        if predios_hint.exists():
            self.var_vector.set(str(predios_hint))
            self.var_modo.set("hibrido")
        else:
            puntos_hint = Path(
                r"E:\MINISTERIO 2026\JULIO\INUNDACIONES\predios bovinos"
                r"\predios_bovinos_dentro_departamentos_afectados.shp"
            )
            if puntos_hint.exists():
                self.var_vector.set(str(puntos_hint))
                self.var_modo.set("puntos")
        self._sincronizar_salida()

        self._configurar_estilos()
        self._construir_ui()
        self._centrar()
        self.root.after(120, self._procesar_cola)
        self.root.protocol("WM_DELETE_WINDOW", self._al_cerrar)

    def _configurar_estilos(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=FONDO)
        style.configure("TLabel", background=FONDO, foreground=TEXTO, font=("Segoe UI", 9))
        style.configure("Titulo.TLabel", background=FONDO, foreground=AZUL_OSCURO,
                        font=("Segoe UI", 14, "bold"))
        style.configure("Sub.TLabel", background=FONDO, foreground=TEXTO_SUAVE,
                        font=("Segoe UI", 9))
        style.configure("TLabelframe", background=BLANCO, foreground=AZUL_OSCURO)
        style.configure("TLabelframe.Label", background=BLANCO, foreground=AZUL_PRIMARIO,
                        font=("Segoe UI", 9, "bold"))
        style.configure("TEntry", fieldbackground=BLANCO, foreground=TEXTO)
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"))
        style.configure("Secondary.TButton", font=("Segoe UI", 9))
        style.configure(
            "USPL.Horizontal.TProgressbar",
            troughcolor=BORDE,
            background=AZUL_PRIMARIO,
            bordercolor=BORDE,
            lightcolor=AZUL_CLARO,
            darkcolor=AZUL_PRIMARIO,
            thickness=16,
        )
        style.configure("TRadiobutton", background=BLANCO, foreground=TEXTO, font=("Segoe UI", 9))
        style.configure("TCheckbutton", background=BLANCO, foreground=TEXTO, font=("Segoe UI", 9))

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

    def _construir_ui(self) -> None:
        self._franja_tricolor(self.root)

        encabezado = tk.Frame(self.root, bg=BLANCO)
        encabezado.pack(fill=tk.X)
        tk.Frame(encabezado, bg=BORDE, height=1).pack(fill=tk.X, side=tk.BOTTOM)
        enc = tk.Frame(encabezado, bg=BLANCO, padx=22, pady=12)
        enc.pack(fill=tk.X)
        tk.Label(
            enc,
            text="Precipitación · CHIRPS 2.0",
            bg=BLANCO, fg=AZUL_OSCURO, font=("Segoe UI", 14, "bold"), anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            enc,
            text=(
                "Departamento · Municipio · Puntos y predios híbridos · "
                "Colombia · Observatorio USPL / MADR"
            ),
            bg=BLANCO, fg=TEXTO_SUAVE, font=("Segoe UI", 9), anchor="w",
        ).pack(fill=tk.X)

        cuerpo = ttk.Frame(self.root, padding=14)
        cuerpo.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            cuerpo,
            text=(
                "Elija una sola carpeta base: los .tif se leen de "
                "«rasters_colombia» y las tablas se escriben en «estadisticas». "
                "Los meses que falten se descargan solos. Puede analizar por "
                "departamento o municipio con las capas incluidas, o sobre sus "
                "propios puntos, polígonos o base de predios."
            ),
            style="Sub.TLabel",
            wraplength=960,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(0, 9))

        cuaderno = ttk.Notebook(cuerpo)
        cuaderno.pack(fill=tk.BOTH, expand=True)
        tab_datos = ttk.Frame(cuaderno, padding=10)
        tab_analisis = ttk.Frame(cuaderno, padding=10)
        cuaderno.add(tab_datos, text="  Carpetas, años y meses  ")
        cuaderno.add(tab_analisis, text="  Nivel y salida  ")

        # --- Rutas ---
        card_rutas = ttk.LabelFrame(
            tab_datos, text="  Carpeta base de precipitación  ", padding=10,
        )
        card_rutas.pack(fill=tk.X)
        self._fila_ruta(
            card_rutas, "Carpeta base:", self.var_raster,
            self._elegir_carpeta_raster, 0,
        )
        ttk.Label(
            card_rutas,
            text=(
                "Los GeoTIFF se leen de «rasters_colombia» y los resultados se "
                "escriben en «estadisticas», dentro de esta misma carpeta."
            ),
            style="Sub.TLabel",
            wraplength=880,
        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(4, 0))
        self.lbl_carpetas = ttk.Label(
            card_rutas, text="", style="Sub.TLabel", wraplength=880,
            justify=tk.LEFT,
        )
        self.lbl_carpetas.grid(row=2, column=0, columnspan=3, sticky="w")
        ttk.Checkbutton(
            card_rutas,
            text="Descargar automáticamente los meses que falten (CHIRPS 2.0)",
            variable=self.var_descargar,
        ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(6, 0))

        card_tiempo = ttk.LabelFrame(tab_datos, text="  Años  ", padding=10)
        card_tiempo.pack(fill=tk.X, pady=(10, 0))
        fila_a = ttk.Frame(card_tiempo)
        fila_a.pack(fill=tk.X)
        ttk.Label(fila_a, text="Desde:").pack(side=tk.LEFT)
        ttk.Entry(fila_a, textvariable=self.var_anio_desde, width=8).pack(
            side=tk.LEFT, padx=(5, 12),
        )
        ttk.Label(fila_a, text="Hasta:").pack(side=tk.LEFT)
        ttk.Entry(fila_a, textvariable=self.var_anio_hasta, width=8).pack(
            side=tk.LEFT, padx=(5, 12),
        )
        ttk.Label(
            fila_a, text="Vacío = todos los años que haya en la carpeta.",
            style="Sub.TLabel",
        ).pack(side=tk.LEFT)

        card_meses = ttk.LabelFrame(tab_datos, text="  Meses  ", padding=10)
        card_meses.pack(fill=tk.X, pady=(10, 0))
        ttk.Checkbutton(
            card_meses,
            text="Todos los meses",
            variable=self.var_todos_meses,
            command=self._toggle_meses,
        ).pack(anchor="w", pady=(0, 5))
        rejilla = ttk.Frame(card_meses)
        rejilla.pack(fill=tk.X)
        for i, (num, nombre) in enumerate(MESES_NOMBRE.items()):
            ttk.Checkbutton(
                rejilla, text=nombre.capitalize(), variable=self.vars_meses[num],
            ).grid(row=i // 4, column=i % 4, sticky="w", padx=8, pady=2)

        # --- Modo ---
        card_modo = ttk.LabelFrame(
            tab_analisis, text="  Ejecución independiente  ", padding=10,
        )
        card_modo.pack(fill=tk.X)
        fila_m = ttk.Frame(card_modo)
        fila_m.pack(fill=tk.X)
        for texto, valor in (
            ("Automático", "auto"),
            ("Puntos", "puntos"),
            ("Polígonos (mun/depto)", "poligonos"),
            ("Híbrido predios (punto+municipio)", "hibrido"),
        ):
            ttk.Radiobutton(
                fila_m, text=texto, variable=self.var_modo, value=valor,
                command=self._actualizar_visibilidad_nivel,
            ).pack(side=tk.LEFT, padx=(0, 12))

        self.frame_nivel = ttk.Frame(card_modo)
        self.frame_nivel.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(self.frame_nivel, text="Nivel admin (solo polígonos):").pack(side=tk.LEFT)
        ttk.Radiobutton(
            self.frame_nivel, text="Municipio (1.121)", variable=self.var_nivel,
            value="Municipio", command=self._actualizar_visibilidad_nivel,
        ).pack(side=tk.LEFT, padx=(12, 8))
        ttk.Radiobutton(
            self.frame_nivel, text="Departamento (33)", variable=self.var_nivel,
            value="Departamento", command=self._actualizar_visibilidad_nivel,
        ).pack(side=tk.LEFT)
        ttk.Label(
            card_modo,
            text=(
                "En modo polígonos se usa siempre la capa DANE incluida del "
                "nivel elegido, igual que en temperatura y radiación solar."
            ),
            style="Sub.TLabel",
            wraplength=880,
        ).pack(anchor="w", pady=(6, 0))
        self.lbl_capa_nivel = ttk.Label(
            card_modo, text="", style="Sub.TLabel", wraplength=880,
        )
        self.lbl_capa_nivel.pack(anchor="w")

        card_archivo = ttk.LabelFrame(
            tab_analisis, text="  Archivo propio de puntos, polígonos o predios  ",
            padding=10,
        )
        card_archivo.pack(fill=tk.X, pady=(10, 0))
        self.entry_vector, self.btn_vector = self._fila_ruta(
            card_archivo, "Puntos / polígonos / Excel:", self.var_vector,
            self._elegir_vector, 0,
        )
        self._fila_ruta(
            card_archivo, "Municipal ya calculado:", self.var_municipal_precalc,
            self._elegir_municipal_precalc, 1,
        )
        ttk.Label(
            card_archivo,
            text=(
                "Solo es obligatorio en los modos Puntos e Híbrido. El "
                "«municipal ya calculado» es una salida previa por municipios "
                "(columnas 2024_marzo, 1991_enero…): si se indica, las filas sin "
                "coordenadas toman ese valor sin recalcular la estadística zonal."
            ),
            style="Sub.TLabel",
            wraplength=880,
            justify=tk.LEFT,
        ).grid(row=2, column=0, columnspan=3, sticky="w", pady=(6, 0))

        card_resultado = ttk.LabelFrame(
            tab_analisis, text="  Tipo de resultado  ", padding=10,
        )
        card_resultado.pack(fill=tk.X, pady=(10, 0))
        ttk.Radiobutton(
            card_resultado,
            text="Conservar cada año y mes como un periodo independiente",
            variable=self.var_tipo_resultado,
            value="individual",
        ).pack(anchor="w", pady=2)
        ttk.Radiobutton(
            card_resultado,
            text="Media climatológica mensual (media_AAAA_AAAA_enero)",
            variable=self.var_tipo_resultado,
            value="media",
        ).pack(anchor="w", pady=2)
        ttk.Radiobutton(
            card_resultado,
            text="Mediana climatológica mensual (mediana_AAAA_AAAA_enero)",
            variable=self.var_tipo_resultado,
            value="mediana",
        ).pack(anchor="w", pady=2)
        ttk.Label(
            card_resultado,
            text=(
                "Media o mediana se calculan sobre los valores ya extraídos "
                "(todos los eneros del rango → una columna, etc.). No generan "
                "GeoTIFF nuevos. Elija un solo tipo de resultado por corrida."
            ),
            style="Sub.TLabel",
            wraplength=880,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(6, 0))

        card_formato = ttk.LabelFrame(
            tab_analisis, text="  Formato de las tablas  ", padding=10,
        )
        card_formato.pack(fill=tk.X, pady=(10, 0))
        ttk.Checkbutton(
            card_formato,
            text="Agregar columna de precipitación acumulada (suma de los meses)",
            variable=self.var_acumulado,
        ).pack(anchor="w")

        fila_formato = ttk.Frame(card_formato)
        fila_formato.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(fila_formato, text="CSV/Excel:").pack(side=tk.LEFT)
        ttk.Radiobutton(
            fila_formato,
            text="Columnas (una columna por mes)",
            variable=self.var_formato_meses,
            value="columnas",
        ).pack(side=tk.LEFT, padx=(12, 10))
        ttk.Radiobutton(
            fila_formato,
            text="Filas (anio, mes, nombre_mes, precipitacion_mm)",
            variable=self.var_formato_meses,
            value="filas",
        ).pack(side=tk.LEFT)
        ttk.Label(
            card_formato,
            text=(
                "Aplica a CSV y Excel. El GeoPackage y el Parquet conservan los "
                "meses en columnas por rendimiento."
            ),
            style="Sub.TLabel",
            wraplength=880,
        ).pack(anchor="w", pady=(4, 0))

        fila_w = ttk.Frame(card_formato)
        fila_w.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(fila_w, text="Procesos en paralelo:").pack(side=tk.LEFT)
        ttk.Entry(fila_w, textvariable=self.var_workers, width=6).pack(
            side=tk.LEFT, padx=(8, 8),
        )
        ttk.Label(
            fila_w,
            text=f"Recomendado 8–{max(1, (os.cpu_count() or 4) - 1)} · "
                 f"CPU detectadas: {os.cpu_count() or '?'}",
            style="Sub.TLabel",
        ).pack(side=tk.LEFT)

        # --- Acciones ---
        acciones = ttk.Frame(cuerpo)
        acciones.pack(fill=tk.X, pady=(10, 6))
        self.btn_ejecutar = ttk.Button(
            acciones, text="Iniciar extracción", style="Primary.TButton",
            command=self._iniciar,
        )
        self.btn_ejecutar.pack(side=tk.LEFT)
        ttk.Button(
            acciones, text="Abrir carpeta de salida", style="Secondary.TButton",
            command=self._abrir_salida,
        ).pack(side=tk.LEFT, padx=(10, 0))

        self.barra = ttk.Progressbar(
            cuerpo, style="USPL.Horizontal.TProgressbar", mode="determinate", maximum=100,
        )
        self.barra.pack(fill=tk.X, pady=(4, 4))
        self.lbl_estado = ttk.Label(cuerpo, text="Listo.", style="Sub.TLabel")
        self.lbl_estado.pack(anchor="w")

        self.log_box = scrolledtext.ScrolledText(
            cuerpo, height=9, font=("Cascadia Mono", 9),
            bg="#10212F", fg="#D7E3EC", insertbackground="white",
            relief=tk.FLAT, wrap=tk.WORD,
        )
        self.log_box.pack(fill=tk.BOTH, expand=True, pady=(7, 0))
        self._log_ui(
            "Seleccione la carpeta base de precipitación, por ejemplo\n"
            "D:\\min noviembre\\codigo chips raster\\tif precipitacion\n"
            "Para una base de predios con coordenadas incompletas use el modo "
            "Híbrido: punto si hay lat/lon; si no, el valor del municipio."
        )
        self._actualizar_visibilidad_nivel()
        self._sincronizar_salida()
        self._toggle_meses()

    def _fila_ruta(self, parent, etiqueta, variable, comando, fila: int) -> tuple:
        ttk.Label(parent, text=etiqueta).grid(row=fila, column=0, sticky="w", pady=4)
        entrada = ttk.Entry(parent, textvariable=variable, width=72)
        entrada.grid(row=fila, column=1, sticky="ew", padx=8, pady=4)
        boton = ttk.Button(
            parent, text="Examinar…", style="Secondary.TButton", command=comando,
        )
        boton.grid(row=fila, column=2, pady=4)
        parent.columnconfigure(1, weight=1)
        return entrada, boton

    def _actualizar_visibilidad_nivel(self) -> None:
        # En polígonos el análisis va siempre sobre la capa DANE del nivel
        # elegido: el archivo propio se bloquea para que no confunda.
        es_poligonos = self.var_modo.get() == "poligonos"
        estado = tk.DISABLED if es_poligonos else tk.NORMAL
        for widget in (
            getattr(self, "entry_vector", None), getattr(self, "btn_vector", None),
        ):
            if widget is not None:
                widget.configure(state=estado)
        etiqueta = getattr(self, "lbl_capa_nivel", None)
        if etiqueta is not None:
            if es_poligonos:
                capa = ruta_capa_nivel(self.var_nivel.get())
                etiqueta.configure(
                    text=f"Capa que se usará: config/shapefile/{capa.name}"
                    + ("" if capa.exists() else "  ← ¡no se encontró el archivo!")
                )
            else:
                etiqueta.configure(text="")

    def _toggle_meses(self) -> None:
        estado = tk.DISABLED if self.var_todos_meses.get() else tk.NORMAL
        # Los checkbutton de meses se habilitan/deshabilitan vía state en cada uno
        for var in self.vars_meses.values():
            if self.var_todos_meses.get():
                var.set(True)

    def _sincronizar_salida(self, *_args) -> None:
        """Los resultados van a «estadisticas» dentro de la carpeta base."""
        base = self.var_raster.get().strip()
        if not base:
            return
        rasters, estadisticas = rutas_de_base(base)
        self.var_salida.set(str(estadisticas))
        etiqueta = getattr(self, "lbl_carpetas", None)
        if etiqueta is not None:
            etiqueta.configure(
                text=f"GeoTIFF: {rasters}\nResultados: {estadisticas}"
            )

    def _elegir_carpeta_raster(self) -> None:
        ruta = filedialog.askdirectory(
            title="Carpeta base de precipitación (contiene rasters_colombia)"
        )
        if ruta:
            self.var_raster.set(ruta)

    def _elegir_vector(self) -> None:
        ruta = filedialog.askopenfilename(
            title="Shapefile, GeoPackage, Excel o CSV de puntos/polígonos/predios",
            filetypes=[
                ("Capas y tablas", "*.shp *.gpkg *.geojson *.xlsx *.xlsm *.xls *.csv"),
                ("Shapefile", "*.shp"),
                ("GeoPackage", "*.gpkg"),
                ("Excel", "*.xlsx *.xlsm *.xls"),
                ("CSV", "*.csv"),
                ("Todos", "*.*"),
            ],
        )
        if ruta:
            self.var_vector.set(ruta)
            # Sugerir híbrido si parece base de predios
            nombre = Path(ruta).name.upper()
            if Path(ruta).suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"} and (
                "PREDIO" in nombre or "BASE" in nombre
            ):
                self.var_modo.set("hibrido")

    def _elegir_municipal_precalc(self) -> None:
        ruta = filedialog.askopenfilename(
            title="Resultado municipal ya calculado (Excel / Parquet / CSV / GPKG)",
            filetypes=[
                ("Resultados", "*.xlsx *.xlsm *.csv *.parquet *.gpkg"),
                ("Excel", "*.xlsx *.xlsm"),
                ("Parquet", "*.parquet"),
                ("CSV", "*.csv"),
                ("GeoPackage", "*.gpkg"),
                ("Todos", "*.*"),
            ],
        )
        if ruta:
            self.var_municipal_precalc.set(ruta)

    def _abrir_salida(self) -> None:
        ruta = self.var_salida.get().strip()
        if not ruta:
            messagebox.showwarning("Salida", "Indique primero la carpeta de salida.")
            return
        p = Path(ruta)
        if p.suffix:
            p = p.parent
        p.mkdir(parents=True, exist_ok=True)
        os.startfile(str(p))  # noqa: S606

    def _log_ui(self, msg: str) -> None:
        self.log_box.insert(tk.END, msg + ("" if msg.endswith("\n") else "\n"))
        self.log_box.see(tk.END)

    def _procesar_cola(self) -> None:
        try:
            while True:
                tipo, dato = self.cola.get_nowait()
                if tipo == "log":
                    self._log_ui(dato)
                elif tipo == "progreso":
                    pct, texto = dato
                    self.barra["value"] = pct
                    self.lbl_estado.configure(text=texto or f"{pct}%")
                elif tipo == "fin":
                    self.en_ejecucion = False
                    self.btn_ejecutar.configure(state=tk.NORMAL)
                    ok, payload = dato
                    if ok:
                        self.barra["value"] = 100
                        self.lbl_estado.configure(text="Completado.")
                        gpkg = payload.get("gpkg") or (
                            (payload.get("productos") or {}).get("gpkg") or ""
                        )
                        extras = []
                        prods = payload.get("productos") or {}
                        if "parquet" in prods:
                            extras.append(f"Parquet:\n{prods['parquet']}")
                        if "csv" in prods:
                            extras.append("CSV de apoyo")
                        if "resumen" in prods:
                            extras.append(f"Resumen CSV:\n{prods['resumen']}")
                        if "excel" in prods:
                            extras.append("Excel opcional")
                        if "sin_match" in prods:
                            extras.append(
                                f"Municipios sin match:\n{prods['sin_match']}"
                            )
                        extra_txt = ("\n\n" + "\n".join(extras)) if extras else ""
                        segs = payload.get("segundos")
                        tiempo = f"\nTiempo: {segs}s ({segs/60:.1f} min)" if segs else ""
                        messagebox.showinfo(
                            "Proceso completado",
                            f"Registros: {payload.get('n_registros', '—'):,}\n"
                            f"Rasters: {payload.get('n_rasters', '—')}\n"
                            f"Modo: {payload.get('modo', '—')}"
                            f"{tiempo}\n\n"
                            f"GeoPackage:\n{gpkg}"
                            f"{extra_txt}",
                        )
                    else:
                        self.lbl_estado.configure(text="Error.")
                        messagebox.showerror("Error", str(payload))
        except queue.Empty:
            pass
        self.root.after(120, self._procesar_cola)

    def _parse_anio(self, texto: str) -> int | None:
        texto = texto.strip()
        if not texto:
            return None
        if not texto.isdigit():
            raise ValueError(f"Año no válido: {texto}")
        return int(texto)

    def _iniciar(self) -> None:
        if self.en_ejecucion:
            return
        raster = self.var_raster.get().strip()
        vector = self.var_vector.get().strip()
        salida = self.var_salida.get().strip()
        if self.var_modo.get() == "poligonos":
            # El análisis por municipio/departamento va sobre la capa DANE del
            # nivel elegido; un archivo propio que quedó en el campo se descarta.
            capa_nivel = ruta_capa_nivel(self.var_nivel.get())
            if not capa_nivel.exists():
                messagebox.showerror(
                    "Capa administrativa",
                    "No se encontró la capa incluida para "
                    f"{self.var_nivel.get()}:\n{capa_nivel}",
                )
                return
            if vector:
                self._log_ui(
                    f"Modo polígonos: se ignora «{Path(vector).name}» y se usa "
                    f"{capa_nivel.name}."
                )
            vector = ""
        if not raster or not Path(raster).is_dir():
            messagebox.showerror("Ruta", "Seleccione una carpeta válida de rasters CHIRPS.")
            return
        # Los resultados van siempre a «estadisticas» dentro de la carpeta base,
        # como en temperatura y radiación solar.
        carpeta_rasters, carpeta_estadisticas = rutas_de_base(raster)
        salida = str(carpeta_estadisticas)
        self.var_salida.set(salida)
        self._log_ui(f"GeoTIFF: {carpeta_rasters}\nResultados: {salida}")
        if vector and not Path(vector).is_file():
            messagebox.showerror("Ruta", "No existe el archivo de puntos/polígonos indicado.")
            return
        if not vector and self.var_modo.get() in {"puntos", "hibrido"}:
            messagebox.showerror(
                "Ruta",
                "Los modos «Puntos» e «Híbrido predios» necesitan un "
                "shapefile, GPKG, Excel o CSV.\n\nDéjelo vacío solo para "
                "analizar por departamento o municipio con las capas incluidas.",
            )
            return
        if not salida:
            messagebox.showerror("Ruta", "Indique la carpeta o ruta base de salida.")
            return

        try:
            anio_desde = self._parse_anio(self.var_anio_desde.get())
            anio_hasta = self._parse_anio(self.var_anio_hasta.get())
        except ValueError as exc:
            messagebox.showerror("Años", str(exc))
            return

        if self.var_todos_meses.get():
            meses = None
        else:
            meses = {m for m, v in self.vars_meses.items() if v.get()}
            if not meses:
                messagebox.showerror("Meses", "Seleccione al menos un mes.")
                return

        self.en_ejecucion = True
        self.btn_ejecutar.configure(state=tk.DISABLED)
        self.barra["value"] = 0
        self.log_box.delete("1.0", tk.END)
        self.lbl_estado.configure(text="Procesando…")

        try:
            n_workers = int(self.var_workers.get().strip())
            if n_workers < 1:
                raise ValueError
        except ValueError:
            messagebox.showerror("Workers", "Indique un número entero de procesos ≥ 1.")
            self.en_ejecucion = False
            self.btn_ejecutar.configure(state=tk.NORMAL)
            return

        # El shapefile municipal del respaldo híbrido siempre sale de config.
        ruta_mpio = str(RUTA_MPIO_DEFAULT) if RUTA_MPIO_DEFAULT.exists() else None

        ruta_precalc = self.var_municipal_precalc.get().strip() or None
        if ruta_precalc and not Path(ruta_precalc).is_file():
            messagebox.showerror(
                "Municipal precalculado",
                f"No existe el archivo municipal ya calculado:\n{ruta_precalc}",
            )
            self.en_ejecucion = False
            self.btn_ejecutar.configure(state=tk.NORMAL)
            return

        args = dict(
            carpeta_raster=raster,
            ruta_vector=vector,
            ruta_salida=salida,
            descargar_faltantes=self.var_descargar.get(),
            carpeta_base=raster,
            modo=self.var_modo.get(),
            nivel_admin=self.var_nivel.get(),
            anio_desde=anio_desde,
            anio_hasta=anio_hasta,
            meses=meses,
            agregar_acumulado=self.var_acumulado.get(),
            formato_meses=self.var_formato_meses.get(),
            tipo_resultado=self.var_tipo_resultado.get(),
            ruta_municipios=ruta_mpio,
            ruta_municipal_precalc=ruta_precalc,
            n_workers=n_workers,
        )

        def trabajador() -> None:
            def log(msg: str) -> None:
                self.cola.put(("log", msg))

            def prog(pct: int, texto: str = "") -> None:
                self.cola.put(("progreso", (pct, texto)))

            try:
                resultado = procesar_precipitacion(**args, log=log, progreso=prog)
                self.cola.put(("fin", (True, resultado)))
            except Exception as exc:
                log("\nERROR:\n" + traceback.format_exc())
                self.cola.put(("fin", (False, str(exc))))

        threading.Thread(target=trabajador, daemon=True).start()

    def _al_cerrar(self) -> None:
        if self.en_ejecucion:
            if not messagebox.askyesno(
                "Proceso en curso",
                "Hay una extracción en ejecución. ¿Cerrar de todas formas?",
            ):
                return
        self.root.destroy()

    def ejecutar(self) -> None:
        self.root.mainloop()


def main() -> int:
    import multiprocessing as mp

    mp.freeze_support()
    VentanaPrecipitacionChirps().ejecutar()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
