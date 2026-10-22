"""
Descarga y análisis de radiación solar mensual TerraClimate para Colombia.

Producto oficial:
  TerraClimate ``srad`` — flujo descendente de radiación de onda corta en la
  superficie, promedio mensual, expresado en W/m².

La herramienta descarga únicamente la ventana de Colombia mediante el
NetCDF Subset Service (NCSS) de NKN/University of Idaho, convierte la escala
del NetCDF y guarda GeoTIFF float32 en EPSG:4326. También puede:

* calcular medias espaciales por municipio o departamento;
* analizar puntos, polígonos o Excel/CSV con latitud y longitud;
* usar el modo híbrido de la herramienta CHIRPS: punto cuando hay coordenadas
  y media municipal cuando faltan;
* entregar meses como columnas o filas en CSV y Parquet;
* convertir W/m² a energía mensual equivalente en kWh/m²;
* entregar cada año y mes por separado, la media climatológica mensual
  (``media_AAAA_AAAA_enero``) o la mediana (``mediana_AAAA_AAAA_enero``),
  calculadas sobre los valores ya extraídos y sin generar GeoTIFF adicionales.

Integración: pestaña Observatorio del Centro de Procesos USPL.
Las capas administrativas se toman de ``config/shapefile``.
"""

from __future__ import annotations

import calendar
import importlib.util
import os
import queue
import threading
import time
import traceback
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import climatologia


def configurar_entorno_geoespacial() -> None:
    """Evita que PROJ/GDAL externos interfieran con Rasterio."""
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


# ---------------------------------------------------------------------------
# Producto, rutas y presentación
# ---------------------------------------------------------------------------
NCSS_URL = (
    "https://tds-proxy.nkn.uidaho.edu/thredds/ncss/"
    "agg_terraclimate_srad_1950_CurrentYear_GLOBE.nc"
)
CATALOGO_URL = (
    "https://tds-proxy.nkn.uidaho.edu/thredds/"
    "terraclimate_aggregated.html"
)
ANIO_MINIMO = 1950
ANIO_MAXIMO = datetime.now().year
ANIO_PREDETERMINADO = max(ANIO_MINIMO, ANIO_MAXIMO - 1)
NODATA = -9999.0

DIRECTORIO_SCRIPT = Path(__file__).resolve().parent
DIRECTORIO_SHAPEFILES = DIRECTORIO_SCRIPT / "config" / "shapefile"
RUTA_COLOMBIA = DIRECTORIO_SHAPEFILES / "COLOMBIA.shp"
RUTA_MUNICIPIOS = DIRECTORIO_SHAPEFILES / "MGN_ADM_MPIO_GRAFICO.shp"
RUTA_DEPARTAMENTOS = DIRECTORIO_SHAPEFILES / "MGN_ADM_DPTO_POLITICO.shp"

MESES = [
    ("01", "Enero"),
    ("02", "Febrero"),
    ("03", "Marzo"),
    ("04", "Abril"),
    ("05", "Mayo"),
    ("06", "Junio"),
    ("07", "Julio"),
    ("08", "Agosto"),
    ("09", "Septiembre"),
    ("10", "Octubre"),
    ("11", "Noviembre"),
    ("12", "Diciembre"),
]
NOMBRE_MES = {numero: nombre.lower() for numero, nombre in MESES}

METRICAS = {
    "wm2": {
        "etiqueta": "Radiación media mensual (W/m²)",
        "columna": "radiacion_w_m2",
        "unidad": "W/m²",
    },
    "energia": {
        "etiqueta": "Energía solar mensual equivalente (kWh/m²/mes)",
        "columna": "energia_kwh_m2_mes",
        "unidad": "kWh/m²/mes",
    },
}

# Paleta institucional compartida con CHIRPS y CHIRTS-ERA5
AZUL_OSCURO = "#0B2239"
AZUL_PRIMARIO = "#004884"
AZUL_CLARO = "#3366CC"
FONDO = "#F4F6F8"
BLANCO = "#FFFFFF"
TEXTO = "#1C2B33"
TEXTO_SUAVE = "#5A6B75"
BORDE = "#D8DFE5"
BANDERA_AMARILLO = "#FCD116"
BANDERA_AZUL = "#003893"
BANDERA_ROJO = "#CE1126"


@dataclass(frozen=True)
class Periodo:
    anio: int
    mes: str

    @property
    def etiqueta(self) -> str:
        return f"{self.anio}-{self.mes}"

    @property
    def columna(self) -> str:
        return f"{self.anio}_{NOMBRE_MES[self.mes]}"


def nombre_raster(periodo: Periodo) -> str:
    return f"TerraClimate_srad_{periodo.anio}_{periodo.mes}_Colombia.tif"


def ruta_raster(destino: Path, periodo: Periodo) -> Path:
    return destino / "rasters_colombia" / "srad" / nombre_raster(periodo)


def url_ncss(periodo: Periodo, bbox: tuple[float, float, float, float]) -> str:
    """Construye una consulta NCSS para un único mes y la ventana de Colombia."""
    minx, miny, maxx, maxy = bbox
    instante = f"{periodo.anio}-{periodo.mes}-01T00:00:00Z"
    parametros = {
        "var": "srad",
        "north": f"{maxy:.8f}",
        "west": f"{minx:.8f}",
        "east": f"{maxx:.8f}",
        "south": f"{miny:.8f}",
        "horizStride": "1",
        "time_start": instante,
        "time_end": instante,
        "timeStride": "1",
        "accept": "netcdf",
    }
    return NCSS_URL + "?" + urllib.parse.urlencode(parametros)


def energia_mensual(valor_w_m2, anio: int, mes: int | str):
    """Convierte potencia media mensual a energía: W/m² × horas / 1000."""
    dias = calendar.monthrange(int(anio), int(mes))[1]
    return valor_w_m2 * (24.0 * dias / 1000.0)


def valor_metrica(valor_w_m2, periodo: Periodo, metrica: str):
    if metrica == "energia":
        return energia_mensual(valor_w_m2, periodo.anio, periodo.mes)
    return valor_w_m2


# ---------------------------------------------------------------------------
# Descarga y conversión NetCDF -> GeoTIFF
# ---------------------------------------------------------------------------
def descargar_archivo(
    url: str,
    destino_temporal: Path,
    cancelado,
    *,
    intentos: int = 3,
) -> None:
    destino_temporal.parent.mkdir(parents=True, exist_ok=True)
    ultimo_error: Exception | None = None
    for intento in range(1, intentos + 1):
        if cancelado():
            raise InterruptedError("Descarga cancelada.")
        try:
            solicitud = urllib.request.Request(
                url,
                headers={"User-Agent": "USPL-Observatorio-TerraClimate/1.0"},
            )
            with urllib.request.urlopen(solicitud, timeout=180) as respuesta:
                tipo = respuesta.headers.get("Content-Type", "")
                if "text/html" in tipo.lower():
                    detalle = respuesta.read(500).decode("utf-8", errors="replace")
                    raise OSError(
                        "El servidor devolvió HTML en vez de NetCDF: " + detalle
                    )
                with destino_temporal.open("wb") as archivo:
                    while True:
                        if cancelado():
                            raise InterruptedError("Descarga cancelada.")
                        bloque = respuesta.read(1024 * 1024)
                        if not bloque:
                            break
                        archivo.write(bloque)
            if destino_temporal.stat().st_size < 1024:
                raise OSError("El servidor devolvió un archivo vacío o incompleto.")
            return
        except urllib.error.HTTPError as exc:
            ultimo_error = exc
            destino_temporal.unlink(missing_ok=True)
            # Los periodos no publicados suelen responder 400/404/500.
            if exc.code in {400, 404}:
                raise
        except InterruptedError:
            destino_temporal.unlink(missing_ok=True)
            raise
        except Exception as exc:
            ultimo_error = exc
            destino_temporal.unlink(missing_ok=True)
        if intento < intentos:
            time.sleep(2 ** (intento - 1))
    if ultimo_error is not None:
        raise ultimo_error
    raise OSError("No fue posible descargar el periodo.")


def convertir_netcdf_a_geotiff(netcdf: Path, salida: Path) -> dict:
    """Aplica scale_factor/offset, fija EPSG:4326 y escribe un GeoTIFF float32."""
    import numpy as np
    import rasterio

    subdataset = f'NETCDF:"{netcdf}":srad'
    temporal = salida.with_name(salida.name + ".part")
    temporal.unlink(missing_ok=True)
    try:
        with rasterio.open(subdataset) as src:
            if src.count != 1:
                raise ValueError(
                    f"Se esperaba un mes en el NetCDF y se encontraron {src.count} bandas."
                )
            datos = src.read(1, masked=True).astype("float32")
            escala = float(src.scales[0] if src.scales else 1.0)
            offset = float(src.offsets[0] if src.offsets else 0.0)
            datos = datos * escala + offset
            arreglo = datos.filled(NODATA).astype("float32", copy=False)
            perfil = {
                "driver": "GTiff",
                "height": src.height,
                "width": src.width,
                "count": 1,
                "dtype": "float32",
                "crs": "EPSG:4326",
                "transform": src.transform,
                "nodata": NODATA,
                "compress": "deflate",
                "predictor": 3,
                "zlevel": 9,
                "tiled": True,
                "blockxsize": 256,
                "blockysize": 256,
            }
        salida.parent.mkdir(parents=True, exist_ok=True)
        with rasterio.open(temporal, "w", **perfil) as dst:
            dst.write(arreglo, 1)
            dst.update_tags(
                producto="TerraClimate",
                variable="srad",
                descripcion="Downward surface shortwave radiation",
                unidades="W/m2",
                conversion_aplicada=f"valor = almacenado * {escala} + {offset}",
                fuente=CATALOGO_URL,
            )
        os.replace(temporal, salida)
        validos = arreglo[arreglo != NODATA]
        return {
            "ancho": perfil["width"],
            "alto": perfil["height"],
            "minimo": float(np.nanmin(validos)) if validos.size else None,
            "maximo": float(np.nanmax(validos)) if validos.size else None,
            "bytes": salida.stat().st_size,
        }
    finally:
        temporal.unlink(missing_ok=True)


def descargar_y_convertir(
    periodo: Periodo,
    destino: Path,
    bbox: tuple[float, float, float, float],
    cancelado,
) -> tuple[Path, dict]:
    salida = ruta_raster(destino, periodo)
    netcdf = salida.with_name(salida.name + ".descarga.nc")
    try:
        descargar_archivo(url_ncss(periodo, bbox), netcdf, cancelado)
        if cancelado():
            raise InterruptedError("Proceso cancelado antes de la conversión.")
        info = convertir_netcdf_a_geotiff(netcdf, salida)
        return salida, info
    finally:
        netcdf.unlink(missing_ok=True)


# ---------------------------------------------------------------------------
# Estadística zonal y salidas tabulares
# ---------------------------------------------------------------------------
def cargar_unidades_administrativas(nivel: str):
    import geopandas as gpd

    if nivel == "municipio":
        ruta = RUTA_MUNICIPIOS
        columnas = [
            "dpto_ccdgo",
            "dpto_cnmbr",
            "mpio_cdpmp",
            "mpio_cnmbr",
            "geometry",
        ]
    else:
        ruta = RUTA_DEPARTAMENTOS
        columnas = ["dpto_ccdgo", "dpto_cnmbr", "geometry"]
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró la capa incluida: {ruta}")
    gdf = gpd.read_file(ruta, columns=columnas)
    if gdf.empty or gdf.crs is None:
        raise ValueError(f"La capa administrativa está vacía o no tiene CRS: {ruta}")
    if not gdf.geometry.is_valid.all():
        gdf["geometry"] = gdf.geometry.buffer(0)
    return gdf


def media_zonal(raster: Path, unidades):
    """Media por polígono; rescata unidades menores que un píxel."""
    import numpy as np
    import rasterio
    from rasterstats import zonal_stats

    with rasterio.open(raster) as src:
        crs = src.crs
        nodata = src.nodata
    zonas = unidades if unidades.crs == crs else unidades.to_crs(crs)
    opciones = {
        "stats": ["mean", "count"],
        "all_touched": False,
        "nodata": nodata,
    }
    estadisticas = zonal_stats(zonas.geometry, str(raster), **opciones)
    medias = np.asarray(
        [
            float(fila["mean"])
            if fila.get("mean") is not None and int(fila.get("count") or 0) > 0
            else np.nan
            for fila in estadisticas
        ],
        dtype="float32",
    )
    faltantes = np.flatnonzero(np.isnan(medias))
    if len(faltantes):
        opciones["all_touched"] = True
        rescate = zonal_stats(
            zonas.geometry.iloc[faltantes],
            str(raster),
            **opciones,
        )
        for indice, fila in zip(faltantes, rescate):
            if fila.get("mean") is not None and int(fila.get("count") or 0) > 0:
                medias[indice] = float(fila["mean"])
    return medias


def tabla_administrativa(
    unidades,
    nivel: str,
    raster: Path,
    periodo: Periodo,
):
    import pandas as pd

    wm2 = media_zonal(raster, unidades)
    if nivel == "municipio":
        codigo_municipio = unidades["mpio_cdpmp"].fillna("").astype(str)
        municipio = unidades["mpio_cnmbr"].fillna("").astype(str)
    else:
        codigo_municipio = [""] * len(unidades)
        municipio = [""] * len(unidades)
    return pd.DataFrame(
        {
            "nivel": [nivel] * len(unidades),
            "codigo_departamento": unidades["dpto_ccdgo"].fillna("").astype(str),
            "departamento": unidades["dpto_cnmbr"].fillna("").astype(str),
            "codigo_municipio": codigo_municipio,
            "municipio": municipio,
            "variable": ["srad"] * len(unidades),
            "anio": pd.Series([periodo.anio] * len(unidades), dtype="int16"),
            "mes": pd.Series([int(periodo.mes)] * len(unidades), dtype="int8"),
            "nombre_mes": [NOMBRE_MES[periodo.mes]] * len(unidades),
            "periodo": [periodo.etiqueta] * len(unidades),
            "columna_mes": [periodo.columna] * len(unidades),
            "radiacion_w_m2": pd.Series(wm2, dtype="float32"),
            "energia_kwh_m2_mes": pd.Series(
                energia_mensual(wm2, periodo.anio, periodo.mes),
                dtype="float32",
            ),
            "raster": [raster.name] * len(unidades),
        }
    )


def agregar_climatologia_administrativa(largo, estadistico: str = "media"):
    """Colapsa la tabla larga administrativa a media o mediana por mes.

    Cada mes queda con el agregado de todos los años disponibles, calculado
    sobre las medias zonales ya extraídas.
    """
    import pandas as pd

    estadistico = climatologia.normalizar_tipo_resultado(estadistico)
    if estadistico not in climatologia.TIPOS_AGREGADOS:
        raise ValueError(
            "estadistico debe ser 'media' o 'mediana'. "
            f"Recibido: {estadistico!r}"
        )
    funcion = "median" if estadistico == climatologia.TIPO_MEDIANA else "mean"
    claves = [
        "nivel",
        "codigo_departamento",
        "departamento",
        "codigo_municipio",
        "municipio",
        "variable",
        "mes",
        "nombre_mes",
    ]
    agrupado = (
        largo.groupby(claves, as_index=False, dropna=False)
        .agg(
            radiacion_w_m2=("radiacion_w_m2", funcion),
            energia_kwh_m2_mes=("energia_kwh_m2_mes", funcion),
            anio_desde=("anio", "min"),
            anio_hasta=("anio", "max"),
            n_anios=("anio", "nunique"),
        )
        .sort_values(claves)
        .reset_index(drop=True)
    )
    agrupado["tipo_resultado"] = estadistico
    agrupado["anio"] = pd.Series([pd.NA] * len(agrupado), dtype="Int16")
    agrupado["periodo"] = (
        f"{estadistico}_"
        + agrupado["anio_desde"].astype(str)
        + "_"
        + agrupado["anio_hasta"].astype(str)
    )
    agrupado["columna_mes"] = agrupado["periodo"] + "_" + agrupado["nombre_mes"]
    agrupado["raster"] = (
        f"{estadistico} de " + agrupado["n_anios"].astype(str) + " raster(es)"
    )
    return agrupado


def promediar_climatologia_administrativa(largo):
    """Compatibilidad: media climatológica administrativa."""
    return agregar_climatologia_administrativa(largo, climatologia.TIPO_MEDIA)


def guardar_resumen_administrativo(
    tablas: list,
    destino: Path,
    nivel: str,
    marca: str,
    formato: str,
    metrica: str,
    tipo_resultado: str = "individual",
) -> dict[str, Path]:
    import pandas as pd

    if not tablas:
        return {}
    directorio = destino / "estadisticas"
    directorio.mkdir(parents=True, exist_ok=True)
    base = directorio / f"terraclimate_srad_{nivel}_{marca}"
    largo = pd.concat(tablas, ignore_index=True)
    tipo = climatologia.normalizar_tipo_resultado(tipo_resultado)
    es_agregado = tipo in climatologia.TIPOS_AGREGADOS
    if es_agregado:
        largo = agregar_climatologia_administrativa(largo, tipo)
    valor = METRICAS[metrica]["columna"]
    if formato == "columnas":
        ids = [
            "nivel",
            "codigo_departamento",
            "departamento",
            "codigo_municipio",
            "municipio",
            "variable",
        ]
        salida = largo.pivot(
            index=ids,
            columns="columna_mes",
            values=valor,
        ).reset_index()
        salida.columns.name = None
        # pivot deja los meses en orden alfabético (abril, agosto…); se
        # devuelven al orden cronológico.
        claves = [c for c in ("anio", "mes") if c in largo.columns]
        cronologico = (
            largo.sort_values(claves, na_position="first", kind="stable")
            .drop_duplicates("columna_mes")["columna_mes"]
            .tolist()
        )
        salida = salida[ids + [c for c in cronologico if c in salida.columns]]
        salida.insert(len(ids), "metrica", valor)
        salida.insert(len(ids) + 1, "unidad", METRICAS[metrica]["unidad"])
    else:
        columnas_largas = [
            "nivel",
            "codigo_departamento",
            "departamento",
            "codigo_municipio",
            "municipio",
            "variable",
            "anio",
            "mes",
            "nombre_mes",
            "periodo",
            "radiacion_w_m2",
            "energia_kwh_m2_mes",
            "raster",
        ]
        if es_agregado:
            # Con el agregado el año concreto no aplica: manda el rango.
            columnas_largas = (
                columnas_largas[:7]
                + ["tipo_resultado", "anio_desde", "anio_hasta", "n_anios"]
                + columnas_largas[7:]
            )
        salida = largo[columnas_largas].copy()
        salida["unidad"] = METRICAS[metrica]["unidad"]
    csv = base.with_suffix(".csv")
    parquet = base.with_suffix(".parquet")
    salida.to_csv(
        csv,
        index=False,
        sep=";",
        decimal=",",
        encoding="utf-8-sig",
    )
    salida.to_parquet(parquet, index=False, compression="zstd")
    productos = {"csv": csv, "parquet": parquet}
    celdas = len(salida) * max(1, len(salida.columns))
    if (
        len(salida) < 1_048_576
        and len(salida.columns) < 16_384
        and celdas <= 5_000_000
    ):
        excel = base.with_suffix(".xlsx")
        salida.to_excel(excel, sheet_name=nivel[:31], index=False)
        productos["excel"] = excel
    return productos


# ---------------------------------------------------------------------------
# Puntos, polígonos y modo híbrido
# ---------------------------------------------------------------------------
def muestrear_puntos(gdf, raster: Path):
    import numpy as np
    import rasterio
    from rasterio.transform import rowcol

    with rasterio.open(raster) as src:
        puntos = gdf if gdf.crs == src.crs else gdf.to_crs(src.crs)
        xs = np.asarray(
            [g.x if g is not None and not g.is_empty else np.nan for g in puntos.geometry],
            dtype="float64",
        )
        ys = np.asarray(
            [g.y if g is not None and not g.is_empty else np.nan for g in puntos.geometry],
            dtype="float64",
        )
        finitos = np.isfinite(xs) & np.isfinite(ys)
        filas = np.full(len(xs), -1, dtype="int32")
        columnas = np.full(len(xs), -1, dtype="int32")
        if finitos.any():
            f, c = rowcol(src.transform, xs[finitos], ys[finitos])
            filas[finitos] = np.asarray(f, dtype="int32")
            columnas[finitos] = np.asarray(c, dtype="int32")
        validos = (
            finitos
            & (filas >= 0)
            & (filas < src.height)
            & (columnas >= 0)
            & (columnas < src.width)
        )
        valores = np.full(len(xs), np.nan, dtype="float32")
        if validos.any():
            datos = src.read(1)
            muestra = datos[filas[validos], columnas[validos]].astype(
                "float32", copy=False
            )
            if src.nodata is not None:
                muestra = np.where(muestra == src.nodata, np.nan, muestra)
            valores[validos] = muestra
    return valores


def _geometrias_punto(df, lat, lon, validos):
    from shapely.geometry import Point

    return [
        Point(float(lon.iloc[i]), float(lat.iloc[i])) if bool(validos.iloc[i]) else None
        for i in range(len(df))
    ]


def preparar_archivo_hibrido(ruta: Path, log):
    import geopandas as gpd
    import numpy as np

    from precipitacion_chirps import (
        detectar_columnas_predios,
        leer_tabla_predios,
        parsear_coordenadas,
    )

    df = leer_tabla_predios(ruta, log=log).reset_index(drop=True)
    columnas = detectar_columnas_predios(df)
    lat, lon, validos = parsear_coordenadas(
        df,
        columnas["lat"],
        columnas["lon"],
        filtrar_colombia=True,
    )
    gdf = gpd.GeoDataFrame(
        df.copy(),
        geometry=_geometrias_punto(df, lat, lon, validos),
        crs="EPSG:4326",
    )
    gdf["fuente_radiacion"] = np.where(validos, "punto", "municipio")
    return gdf, columnas, validos


def claves_hibridas(gdf, columnas, municipios, validos, log):
    import numpy as np
    import pandas as pd

    from precipitacion_chirps import (
        clave_admin,
        claves_admin_serie,
        resolver_claves_similares,
    )

    claves_predio = claves_admin_serie(
        gdf[columnas["depto"]],
        gdf[columnas["mpio"]],
    )
    claves_municipio = pd.Index(
        [
            clave_admin(d, m)
            for d, m in zip(
                municipios["dpto_cnmbr"],
                municipios["mpio_cnmbr"],
            )
        ]
    )
    posiciones = claves_municipio.get_indexer(claves_predio)
    similitud = np.zeros(len(gdf), dtype=bool)
    pendientes = pd.unique(
        claves_predio[(posiciones < 0) & (~validos.to_numpy())]
    )
    if len(pendientes):
        mapa = resolver_claves_similares(pendientes, claves_municipio, log=log)
        if mapa:
            corregidas = claves_predio.map(mapa).notna()
            claves_predio = claves_predio.where(
                ~corregidas,
                claves_predio.map(mapa),
            )
            posiciones = claves_municipio.get_indexer(claves_predio)
            similitud = corregidas.to_numpy() & (posiciones >= 0)
    match = np.where(
        posiciones >= 0,
        np.where(similitud, "similitud", "exacto"),
        "sin_match",
    ).astype(object)
    match[validos.to_numpy()] = "no_aplica_punto"
    return posiciones, match


def guardar_analisis_adicional(
    gdf,
    columnas_mes: list[str],
    periodos: list[Periodo],
    destino: Path,
    marca: str,
    formato: str,
    metrica: str,
    log,
    plan_medias: list | None = None,
) -> dict[str, Path]:
    import numpy as np
    import pandas as pd

    directorio = destino / "analisis_adicional"
    directorio.mkdir(parents=True, exist_ok=True)
    base = directorio / f"terraclimate_srad_analisis_{marca}"
    productos: dict[str, Path] = {}

    valores = gdf[columnas_mes].apply(pd.to_numeric, errors="coerce")
    if metrica == "energia":
        gdf["energia_acumulada_kwh_m2"] = valores.sum(axis=1, min_count=1)
    else:
        gdf["radiacion_media_periodo_w_m2"] = valores.mean(axis=1)
        if plan_medias:
            # Un mes promediado usa los días medios de los años que promedia.
            factores = np.asarray(
                [
                    24.0
                    * climatologia.dias_promedio_del_mes(medida.mes, medida.anios)
                    / 1000.0
                    for medida in plan_medias
                ],
                dtype="float32",
            )
        else:
            factores = np.asarray(
                [
                    24.0 * calendar.monthrange(p.anio, int(p.mes))[1] / 1000.0
                    for p in periodos
                ],
                dtype="float32",
            )
        matriz = valores.to_numpy(dtype="float32", copy=True)
        energia = np.nansum(matriz * factores, axis=1)
        energia[np.all(np.isnan(matriz), axis=1)] = np.nan
        gdf["energia_acumulada_kwh_m2"] = energia

    gdf = gdf.copy()
    gdf.insert(0, "id_registro", np.arange(len(gdf), dtype="int64"))

    parquet = base.with_suffix(".parquet")
    tabla = pd.DataFrame(gdf.drop(columns="geometry", errors="ignore"))
    try:
        wgs = gdf.to_crs("EPSG:4326") if gdf.crs else gdf
        tabla["lon_wgs84"] = [
            geom.x if geom is not None and not geom.is_empty else np.nan
            for geom in wgs.geometry
        ]
        tabla["lat_wgs84"] = [
            geom.y if geom is not None and not geom.is_empty else np.nan
            for geom in wgs.geometry
        ]
    except Exception:
        pass
    tabla.to_parquet(parquet, index=False, compression="zstd")
    productos["parquet"] = parquet
    log(f"   ✓ Parquet: {parquet}")

    gpkg = base.with_suffix(".gpkg")
    if gpkg.exists():
        gpkg.unlink()
    try:
        gdf.to_file(
            gpkg,
            layer="radiacion_solar",
            driver="GPKG",
            engine="pyogrio",
        )
    except Exception:
        gdf.to_file(gpkg, layer="radiacion_solar", driver="GPKG")
    productos["gpkg"] = gpkg
    log(f"   ✓ GeoPackage: {gpkg}")

    if formato == "filas":
        atributos = [c for c in tabla.columns if c not in columnas_mes]
        larga = tabla.melt(
            id_vars=atributos,
            value_vars=columnas_mes,
            var_name="_periodo",
            value_name=METRICAS[metrica]["columna"],
        )
        # Sirve para 2024_enero y para media_1991_2024_enero por igual.
        mapa = {
            columna: climatologia.describir_columna(columna)
            for columna in columnas_mes
        }
        larga["tipo_resultado"] = larga["_periodo"].map(
            lambda x: mapa[x]["tipo_resultado"]
        )
        larga["anio"] = pd.to_numeric(
            larga["_periodo"].map(lambda x: mapa[x]["anio"]), errors="coerce"
        ).astype("Int16")
        if any(
            d["tipo_resultado"] in climatologia.TIPOS_AGREGADOS
            for d in mapa.values()
        ):
            larga["anio_desde"] = larga["_periodo"].map(lambda x: mapa[x]["anio_desde"])
            larga["anio_hasta"] = larga["_periodo"].map(lambda x: mapa[x]["anio_hasta"])
        larga["mes"] = larga["_periodo"].map(lambda x: mapa[x]["mes"])
        larga["nombre_mes"] = larga["_periodo"].map(lambda x: mapa[x]["nombre_mes"])
        larga["unidad"] = METRICAS[metrica]["unidad"]
        larga = larga.drop(columns="_periodo")
        tabla_csv = larga[larga[METRICAS[metrica]["columna"]].notna()]
    else:
        tabla_csv = tabla

    celdas = len(tabla_csv) * max(1, len(tabla_csv.columns))
    if celdas <= 20_000_000:
        csv = base.with_suffix(".csv")
        tabla_csv.to_csv(
            csv,
            index=False,
            sep=";",
            decimal=",",
            encoding="utf-8-sig",
        )
        productos["csv"] = csv
        log(f"   ✓ CSV: {csv}")
    else:
        log(
            f"   ℹ CSV omitido por tamaño ({celdas:,} celdas); "
            "el resultado completo está en Parquet."
        )
    if (
        len(tabla_csv) < 1_048_576
        and len(tabla_csv.columns) < 16_384
        and celdas <= 5_000_000
    ):
        excel = base.with_suffix(".xlsx")
        tabla_csv.to_excel(excel, index=False)
        productos["excel"] = excel
        log(f"   ✓ Excel: {excel}")
    return productos


def procesar_archivo_adicional(
    ruta: Path,
    modo: str,
    nivel: str,
    rasters: list[tuple[Periodo, Path]],
    destino: Path,
    marca: str,
    formato: str,
    metrica: str,
    cancelado,
    log,
    progreso,
    tipo_resultado: str = "individual",
) -> dict[str, Path]:
    import geopandas as gpd
    import numpy as np

    from precipitacion_chirps import cargar_vector_o_excel

    modo = modo.lower()
    municipios = None
    posiciones = None
    validos_hibrido = None
    if modo == "hibrido":
        gdf, columnas_hibrido, validos_hibrido = preparar_archivo_hibrido(
            ruta, log
        )
        municipios = cargar_unidades_administrativas("municipio")
        posiciones, match = claves_hibridas(
            gdf,
            columnas_hibrido,
            municipios,
            validos_hibrido,
            log,
        )
        gdf["match_municipio"] = match
        efectivo = "hibrido"
    else:
        gdf, detectado = cargar_vector_o_excel(ruta, log=log)
        efectivo = detectado if modo == "auto" else modo
        if efectivo == "puntos" and detectado == "poligonos":
            proyectado = gdf.to_crs("EPSG:9377")
            proyectado["geometry"] = proyectado.geometry.centroid
            gdf = proyectado.to_crs("EPSG:4326")
        if efectivo == "poligonos" and detectado == "puntos":
            raise ValueError(
                "Seleccionó polígonos, pero el archivo contiene puntos."
            )

    columnas_mes: list[str] = []
    total = len(rasters)
    for indice, (periodo, raster) in enumerate(rasters, start=1):
        if cancelado():
            raise InterruptedError("Análisis adicional cancelado.")
        progreso(
            72 + int(22 * indice / max(total, 1)),
            f"Análisis adicional {indice}/{total}",
        )
        log(f"   [{indice}/{total}] {periodo.etiqueta} → {periodo.columna}")
        if efectivo == "puntos":
            wm2 = muestrear_puntos(gdf, raster)
        elif efectivo == "poligonos":
            wm2 = media_zonal(raster, gdf)
        else:
            assert municipios is not None
            assert posiciones is not None
            assert validos_hibrido is not None
            wm2 = muestrear_puntos(gdf, raster)
            municipales = media_zonal(raster, municipios)
            sin_punto = ~validos_hibrido.to_numpy()
            con_match = sin_punto & (posiciones >= 0)
            wm2[con_match] = municipales[posiciones[con_match]]
            gdf.loc[sin_punto & (posiciones < 0), "fuente_radiacion"] = "sin_dato"
        valores = valor_metrica(wm2, periodo, metrica)
        gdf[periodo.columna] = np.asarray(valores, dtype="float32")
        columnas_mes.append(periodo.columna)

    if gdf.crs is None:
        gdf = gpd.GeoDataFrame(gdf, geometry="geometry", crs="EPSG:4326")

    plan_medias = None
    if climatologia.es_tipo_agregado(tipo_resultado):
        etiqueta = (
            "Mediana"
            if climatologia.normalizar_tipo_resultado(tipo_resultado)
            == climatologia.TIPO_MEDIANA
            else "Media"
        )
        log(f"   {etiqueta} climatológica mensual sobre los valores extraídos…")
        columnas_mes, plan_medias = climatologia.colapsar_dataframe(
            gdf,
            columnas_mes,
            tipo_resultado=tipo_resultado,
            log=log,
        )

    return guardar_analisis_adicional(
        gdf,
        columnas_mes,
        [p for p, _ in rasters],
        destino,
        marca,
        formato,
        metrica,
        log,
        plan_medias=plan_medias,
    )


# ---------------------------------------------------------------------------
# Motor headless (sin interfaz): reutiliza GeoTIFF ya descargados
# ---------------------------------------------------------------------------
def listar_rasters_existentes(
    carpeta_base: str | Path,
    anio_desde: int,
    anio_hasta: int,
    meses: set[str] | None = None,
) -> list[tuple[Periodo, Path]]:
    """Lista (periodo, ruta) de GeoTIFF srad presentes en la carpeta base."""
    carpeta_base = Path(carpeta_base)
    if meses is None:
        meses = {numero for numero, _ in MESES}
    encontrados: list[tuple[Periodo, Path]] = []
    for anio in range(int(anio_desde), int(anio_hasta) + 1):
        for mes in sorted(meses):
            periodo = Periodo(anio, mes)
            ruta = ruta_raster(carpeta_base, periodo)
            if ruta.is_file():
                encontrados.append((periodo, ruta))
    return encontrados


def procesar_radiacion_existente(
    carpeta_base: str | Path,
    *,
    anio_desde: int,
    anio_hasta: int,
    meses: set[str] | None = None,
    tipo_resultado: str = "individual",
    nivel: str | None = "municipio",
    formato: str = "columnas",
    metrica: str = "wm2",
    resumen_admin: bool = True,
    ruta_archivo: str | Path | None = None,
    modo_archivo: str = "hibrido",
    cancelado=lambda: False,
    log=print,
    progreso=lambda _pct, _texto: None,
) -> dict:
    """Analiza rasters TerraClimate ya descargados (sin abrir la ventana).

    Si ``resumen_admin`` y ``nivel`` están activos, calcula depto/municipio.
    Si se entrega ``ruta_archivo``, corre puntos/polígonos/híbrido además.
    """
    carpeta_base = Path(carpeta_base)
    rasters = listar_rasters_existentes(
        carpeta_base, anio_desde, anio_hasta, meses
    )
    if not rasters:
        raise FileNotFoundError(
            "No hay GeoTIFF TerraClimate srad en el rango pedido.\n"
            f"Base: {carpeta_base}\n"
            f"Años: {anio_desde}–{anio_hasta}"
        )
    marca = datetime.now().strftime("%Y%m%d_%H%M%S")
    tipo = climatologia.normalizar_tipo_resultado(tipo_resultado)
    log(
        f"Radiación srad · {len(rasters)} raster(es) · "
        f"{rasters[0][0].etiqueta} … {rasters[-1][0].etiqueta} · "
        f"resultado={tipo}"
    )
    salidas: dict[str, Path] = {}
    if resumen_admin and nivel:
        progreso(5, f"Cargando {nivel}…")
        unidades = cargar_unidades_administrativas(nivel)
        tablas = []
        total = len(rasters)
        for indice, (periodo, raster) in enumerate(rasters, start=1):
            if cancelado():
                raise InterruptedError("Proceso cancelado.")
            progreso(
                5 + int(60 * indice / max(total, 1)),
                f"{nivel} {indice}/{total}: {periodo.etiqueta}",
            )
            log(f"[{indice}/{total}] {periodo.etiqueta} → {nivel}")
            tablas.append(tabla_administrativa(unidades, nivel, raster, periodo))
        productos = guardar_resumen_administrativo(
            tablas,
            carpeta_base,
            nivel,
            marca,
            formato,
            metrica,
            tipo,
        )
        salidas.update({f"admin_{k}": v for k, v in productos.items()})
        for nombre, ruta in productos.items():
            log(f"   ✓ admin {nombre}: {ruta}")

    if ruta_archivo is not None:
        progreso(70, "Análisis de archivo adicional…")
        productos = procesar_archivo_adicional(
            Path(ruta_archivo),
            modo_archivo,
            nivel or "municipio",
            rasters,
            carpeta_base,
            marca,
            formato,
            metrica,
            cancelado,
            log,
            progreso,
            tipo,
        )
        salidas.update({f"archivo_{k}": v for k, v in productos.items()})

    metadatos = escribir_metadatos(
        carpeta_base,
        marca,
        [p for p, _ in rasters],
        metrica,
        nivel or "no aplica",
        resumen_admin and bool(nivel),
        formato,
        str(ruta_archivo) if ruta_archivo else None,
        tipo,
    )
    salidas["metadatos"] = metadatos
    progreso(100, "Radiación completada")
    return {
        "salidas": salidas,
        "n_rasters": len(rasters),
        "tipo_resultado": tipo,
        "marca": marca,
    }


# ---------------------------------------------------------------------------
# Metadatos
# ---------------------------------------------------------------------------
def escribir_metadatos(
    destino: Path,
    marca: str,
    periodos: list[Periodo],
    metrica: str,
    nivel: str,
    resumen_admin: bool,
    formato: str,
    archivo_adicional: str | None,
    tipo_resultado: str = "individual",
) -> Path:
    ruta = destino / f"LEAME_TERRACLIMATE_SRAD_{marca}.txt"
    primero = periodos[0].etiqueta if periodos else "sin periodos"
    ultimo = periodos[-1].etiqueta if periodos else "sin periodos"
    contenido = f"""TerraClimate — radiación solar mensual para Colombia

Fecha de ejecución: {datetime.now():%Y-%m-%d %H:%M:%S}
Fuente oficial: {CATALOGO_URL}
Servicio usado: {NCSS_URL}
Variable: srad — radiación de onda corta descendente en superficie
Unidad original: W/m² (promedio mensual)
Periodos procesados: {primero} a {ultimo} ({len(periodos)} meses)

Conversión opcional a energía:
  kWh/m²/mes = W/m² × 24 horas × días del mes / 1000

Recorte:
- Consulta remota limitada al bounding box de Colombia con 0,25° de margen.
- GeoTIFF float32, EPSG:4326, resolución original de 1/24° (~4 km).
- Se aplica scale_factor y add_offset del NetCDF antes de guardar.

Resumen administrativo: {"sí" if resumen_admin else "no"}
Nivel: {nivel if resumen_admin else "no aplica"}
Formato tabular solicitado: meses en {formato}
Tipo de resultado: {climatologia.etiqueta_tipo_resultado(tipo_resultado)}
Métrica de las columnas anchas: {METRICAS[metrica]["etiqueta"]}
Archivo adicional: {archivo_adicional or "no"}

Interpretación:
- srad es potencia radiativa media del mes; no es un acumulado.
- La energía en kWh/m²/mes es una conversión física del promedio mensual.
- TerraClimate es un producto climático modelado/interpolado; no reemplaza
  mediciones de estación ni un estudio de potencial fotovoltaico del sitio.
"""
    ruta.write_text(contenido, encoding="utf-8")
    return ruta


# ---------------------------------------------------------------------------
# Interfaz gráfica institucional
# ---------------------------------------------------------------------------
class VentanaRadiacionSolarTerraClimate:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title(
            "Radiación solar TerraClimate — Observatorio · USPL / MADR"
        )
        self.root.geometry("1010x900")
        self.root.minsize(900, 760)
        self.root.configure(bg=FONDO)

        self.cola: queue.Queue = queue.Queue()
        self._cancelar = False
        self._ejecutando = False

        self.var_anio_desde = tk.StringVar(value=str(ANIO_PREDETERMINADO))
        self.var_anio_hasta = tk.StringVar(value=str(ANIO_PREDETERMINADO))
        self.vars_meses = {
            numero: tk.BooleanVar(value=True) for numero, _ in MESES
        }
        self.var_metrica = tk.StringVar(value="wm2")
        self.var_destino = tk.StringVar()
        self.var_omitir = tk.BooleanVar(value=True)
        self.var_admin = tk.BooleanVar(value=True)
        self.var_nivel = tk.StringVar(value="municipio")
        self.var_formato = tk.StringVar(value="columnas")
        self.var_tipo_resultado = tk.StringVar(value="individual")
        self.var_archivo = tk.BooleanVar(value=False)
        self.var_ruta_archivo = tk.StringVar()
        self.var_modo = tk.StringVar(value="auto")
        habitual = Path(r"D:\min noviembre\codigo chips raster\tif radiacion solar")
        if habitual.is_dir():
            self.var_destino.set(str(habitual))

        self._configurar_estilos()
        self._construir_ui()
        self._centrar()
        self.root.after(120, self._procesar_cola)
        self.root.protocol("WM_DELETE_WINDOW", self._al_cerrar)

    def _configurar_estilos(self) -> None:
        estilo = ttk.Style(self.root)
        try:
            estilo.theme_use("clam")
        except tk.TclError:
            pass
        estilo.configure("TFrame", background=FONDO)
        estilo.configure(
            "TLabel",
            background=FONDO,
            foreground=TEXTO,
            font=("Segoe UI", 9),
        )
        estilo.configure(
            "Sub.TLabel",
            background=FONDO,
            foreground=TEXTO_SUAVE,
            font=("Segoe UI", 9),
        )
        estilo.configure("TLabelframe", background=BLANCO)
        estilo.configure(
            "TLabelframe.Label",
            background=BLANCO,
            foreground=AZUL_PRIMARIO,
            font=("Segoe UI", 9, "bold"),
        )
        estilo.configure(
            "TCheckbutton",
            background=BLANCO,
            foreground=TEXTO,
            font=("Segoe UI", 9),
        )
        estilo.configure(
            "TRadiobutton",
            background=BLANCO,
            foreground=TEXTO,
            font=("Segoe UI", 9),
        )
        estilo.configure("Primary.TButton", font=("Segoe UI", 10, "bold"))
        estilo.configure(
            "USPL.Horizontal.TProgressbar",
            troughcolor=BORDE,
            background=AZUL_PRIMARIO,
            lightcolor=AZUL_CLARO,
            darkcolor=AZUL_PRIMARIO,
            thickness=16,
        )

    def _franja_tricolor(self, parent) -> None:
        franja = tk.Frame(parent, height=4, bg=FONDO)
        franja.pack(fill=tk.X)
        franja.pack_propagate(False)
        for color in (BANDERA_AMARILLO, BANDERA_AZUL, BANDERA_ROJO):
            tk.Frame(franja, bg=color).pack(
                side=tk.LEFT, fill=tk.BOTH, expand=True
            )

    def _construir_ui(self) -> None:
        self._franja_tricolor(self.root)
        encabezado = tk.Frame(self.root, bg=BLANCO)
        encabezado.pack(fill=tk.X)
        tk.Frame(encabezado, bg=BORDE, height=1).pack(fill=tk.X, side=tk.BOTTOM)
        enc = tk.Frame(encabezado, bg=BLANCO, padx=22, pady=12)
        enc.pack(fill=tk.X)
        tk.Label(
            enc,
            text="Radiación solar · TerraClimate",
            bg=BLANCO,
            fg=AZUL_OSCURO,
            font=("Segoe UI", 14, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            enc,
            text=(
                "Radiación de onda corta descendente · Colombia · "
                "Observatorio USPL / MADR"
            ),
            bg=BLANCO,
            fg=TEXTO_SUAVE,
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(fill=tk.X)

        cuerpo = ttk.Frame(self.root, padding=14)
        cuerpo.pack(fill=tk.BOTH, expand=True)
        ttk.Label(
            cuerpo,
            text=(
                "Descarga srad mensual a ~4 km, conserva GeoTIFF de Colombia y "
                "calcula resultados por municipio/departamento, puntos, polígonos "
                "o bases híbridas. La fuente está en W/m²; puede convertir cada "
                "mes a kWh/m² según su número de días."
            ),
            style="Sub.TLabel",
            wraplength=960,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(0, 9))

        cuaderno = ttk.Notebook(cuerpo)
        cuaderno.pack(fill=tk.BOTH, expand=True)
        tab_periodos = ttk.Frame(cuaderno, padding=10)
        tab_analisis = ttk.Frame(cuaderno, padding=10)
        cuaderno.add(tab_periodos, text="  Descarga y periodos  ")
        cuaderno.add(tab_analisis, text="  Análisis y salidas  ")

        card_anios = ttk.LabelFrame(tab_periodos, text="  Años  ", padding=10)
        card_anios.pack(fill=tk.X)
        fila = ttk.Frame(card_anios)
        fila.pack(fill=tk.X)
        ttk.Label(fila, text="Desde:").pack(side=tk.LEFT)
        ttk.Entry(fila, textvariable=self.var_anio_desde, width=7).pack(
            side=tk.LEFT, padx=(5, 12)
        )
        ttk.Label(fila, text="Hasta:").pack(side=tk.LEFT)
        ttk.Entry(fila, textvariable=self.var_anio_hasta, width=7).pack(
            side=tk.LEFT, padx=(5, 12)
        )
        ttk.Label(
            fila,
            text=f"Disponibilidad: {ANIO_MINIMO}–último mes publicado por la fuente",
            style="Sub.TLabel",
        ).pack(side=tk.LEFT)
        atajos = ttk.Frame(card_anios)
        atajos.pack(fill=tk.X, pady=(7, 0))
        for texto, desde, hasta in (
            ("Último completo", ANIO_PREDETERMINADO, ANIO_PREDETERMINADO),
            ("1991–2020", 1991, 2020),
            ("1981–actual", 1981, ANIO_MAXIMO),
        ):
            ttk.Button(
                atajos,
                text=texto,
                command=lambda d=desde, h=hasta: self._rango(d, h),
            ).pack(side=tk.LEFT, padx=(0, 6))

        card_meses = ttk.LabelFrame(tab_periodos, text="  Meses  ", padding=10)
        card_meses.pack(fill=tk.X, pady=(10, 0))
        acciones = ttk.Frame(card_meses)
        acciones.pack(fill=tk.X, pady=(0, 5))
        for texto, comando in (
            ("Todos", lambda: self._seleccionar_meses(True)),
            ("Ninguno", lambda: self._seleccionar_meses(False)),
            ("Ene–Jun", lambda: self._seleccionar_rango_meses(1, 6)),
            ("Jul–Dic", lambda: self._seleccionar_rango_meses(7, 12)),
        ):
            ttk.Button(acciones, text=texto, command=comando).pack(
                side=tk.LEFT, padx=(0, 6)
            )
        rejilla = ttk.Frame(card_meses)
        rejilla.pack(fill=tk.X)
        for indice, (numero, nombre) in enumerate(MESES):
            ttk.Checkbutton(
                rejilla,
                text=nombre,
                variable=self.vars_meses[numero],
            ).grid(
                row=indice // 4,
                column=indice % 4,
                sticky="w",
                padx=8,
                pady=2,
            )

        card_metrica = ttk.LabelFrame(
            tab_periodos,
            text="  Métrica para tablas anchas  ",
            padding=10,
        )
        card_metrica.pack(fill=tk.X, pady=(10, 0))
        for clave in ("wm2", "energia"):
            ttk.Radiobutton(
                card_metrica,
                text=METRICAS[clave]["etiqueta"],
                variable=self.var_metrica,
                value=clave,
            ).pack(anchor="w", pady=2)
        ttk.Label(
            card_metrica,
            text=(
                "En formato por filas se guardan ambas medidas. En puntos, "
                "polígonos e híbrido se usa la métrica elegida para las columnas."
            ),
            style="Sub.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        card_resultado = ttk.LabelFrame(
            tab_analisis, text="  Tipo de resultado  ", padding=10
        )
        card_resultado.pack(fill=tk.X, pady=(0, 10))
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
                "(todos los eneros del rango → una columna). No generan "
                "GeoTIFF adicionales. Un solo tipo de resultado por corrida."
            ),
            style="Sub.TLabel",
            wraplength=900,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(4, 0))

        card_admin = ttk.LabelFrame(
            tab_analisis,
            text="  Resumen administrativo incluido  ",
            padding=10,
        )
        card_admin.pack(fill=tk.X)
        ttk.Checkbutton(
            card_admin,
            text="Calcular media espacial para cada periodo",
            variable=self.var_admin,
        ).pack(anchor="w")
        fila_nivel = ttk.Frame(card_admin)
        fila_nivel.pack(fill=tk.X, pady=(6, 2))
        ttk.Radiobutton(
            fila_nivel,
            text="Por municipio (1.121 unidades)",
            variable=self.var_nivel,
            value="municipio",
        ).pack(side=tk.LEFT, padx=(0, 20))
        ttk.Radiobutton(
            fila_nivel,
            text="Por departamento (33 unidades)",
            variable=self.var_nivel,
            value="departamento",
        ).pack(side=tk.LEFT)

        card_archivo = ttk.LabelFrame(
            tab_analisis,
            text="  Puntos, polígonos o base de predios (opcional)  ",
            padding=10,
        )
        card_archivo.pack(fill=tk.X, pady=(10, 0))
        ttk.Checkbutton(
            card_archivo,
            text="Analizar también un archivo adicional",
            variable=self.var_archivo,
        ).pack(anchor="w")
        fila_archivo = ttk.Frame(card_archivo)
        fila_archivo.pack(fill=tk.X, pady=(6, 4))
        ttk.Entry(
            fila_archivo,
            textvariable=self.var_ruta_archivo,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(
            fila_archivo,
            text="Examinar…",
            command=self._elegir_archivo,
        ).pack(side=tk.LEFT)
        modos = ttk.Frame(card_archivo)
        modos.pack(fill=tk.X, pady=(4, 0))
        for texto, valor in (
            ("Automático", "auto"),
            ("Puntos", "puntos"),
            ("Polígonos", "poligonos"),
            ("Híbrido punto + municipio", "hibrido"),
        ):
            ttk.Radiobutton(
                modos,
                text=texto,
                variable=self.var_modo,
                value=valor,
            ).pack(side=tk.LEFT, padx=(0, 14))
        ttk.Label(
            card_archivo,
            text=(
                "Híbrido conserva todas las filas del Excel/CSV: usa el píxel "
                "cuando hay latitud/longitud válida y la media municipal cuando "
                "faltan. Detecta columnas de departamento y municipio."
            ),
            style="Sub.TLabel",
            wraplength=900,
        ).pack(anchor="w", pady=(5, 0))

        card_formato = ttk.LabelFrame(
            tab_analisis, text="  Formato y destino  ", padding=10
        )
        card_formato.pack(fill=tk.X, pady=(10, 0))
        fila_formato = ttk.Frame(card_formato)
        fila_formato.pack(fill=tk.X)
        ttk.Label(fila_formato, text="CSV/Parquet:").pack(side=tk.LEFT)
        ttk.Radiobutton(
            fila_formato,
            text="Columnas (2024_enero, 2024_febrero…)",
            variable=self.var_formato,
            value="columnas",
        ).pack(side=tk.LEFT, padx=(12, 10))
        ttk.Radiobutton(
            fila_formato,
            text="Filas (anio, mes, valor)",
            variable=self.var_formato,
            value="filas",
        ).pack(side=tk.LEFT)
        fila_destino = ttk.Frame(card_formato)
        fila_destino.pack(fill=tk.X, pady=(8, 0))
        ttk.Entry(
            fila_destino,
            textvariable=self.var_destino,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(
            fila_destino,
            text="Carpeta de destino…",
            command=self._elegir_destino,
        ).pack(side=tk.LEFT)
        ttk.Checkbutton(
            card_formato,
            text="Omitir GeoTIFF mensuales que ya existen",
            variable=self.var_omitir,
        ).pack(anchor="w", pady=(7, 0))

        acciones_finales = ttk.Frame(cuerpo)
        acciones_finales.pack(fill=tk.X, pady=(10, 6))
        self.btn_iniciar = ttk.Button(
            acciones_finales,
            text="Descargar y procesar",
            style="Primary.TButton",
            command=self._iniciar,
        )
        self.btn_iniciar.pack(side=tk.LEFT)
        self.btn_cancelar = ttk.Button(
            acciones_finales,
            text="Cancelar",
            command=self._solicitar_cancelacion,
            state=tk.DISABLED,
        )
        self.btn_cancelar.pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(
            acciones_finales,
            text="Abrir carpeta",
            command=self._abrir_carpeta,
        ).pack(side=tk.LEFT, padx=(8, 0))

        self.barra = ttk.Progressbar(
            cuerpo,
            style="USPL.Horizontal.TProgressbar",
            mode="determinate",
            maximum=100,
        )
        self.barra.pack(fill=tk.X)
        self.lbl_estado = ttk.Label(cuerpo, text="Listo.", style="Sub.TLabel")
        self.lbl_estado.pack(anchor="w", pady=(3, 0))
        self.log_box = scrolledtext.ScrolledText(
            cuerpo,
            height=9,
            font=("Cascadia Mono", 9),
            bg="#10212F",
            fg="#D7E3EC",
            insertbackground="white",
            relief=tk.FLAT,
            wrap=tk.WORD,
        )
        self.log_box.pack(fill=tk.BOTH, expand=True, pady=(7, 0))
        self._log(
            f"Fuente: {CATALOGO_URL}\n"
            "Variable: srad · W/m² · resolución 1/24° (~4 km)\n"
            f"Municipios: {RUTA_MUNICIPIOS}\n"
            f"Departamentos: {RUTA_DEPARTAMENTOS}"
        )

    def _centrar(self) -> None:
        self.root.update_idletasks()
        ancho, alto = self.root.winfo_width(), self.root.winfo_height()
        x = max((self.root.winfo_screenwidth() - ancho) // 2, 0)
        y = max((self.root.winfo_screenheight() - alto) // 2, 0)
        self.root.geometry(f"+{x}+{y}")
        self.root.lift()
        try:
            self.root.attributes("-topmost", True)
            self.root.after(700, lambda: self.root.attributes("-topmost", False))
        except tk.TclError:
            pass

    def _rango(self, desde: int, hasta: int) -> None:
        self.var_anio_desde.set(str(desde))
        self.var_anio_hasta.set(str(hasta))

    def _seleccionar_meses(self, valor: bool) -> None:
        for variable in self.vars_meses.values():
            variable.set(valor)

    def _seleccionar_rango_meses(self, desde: int, hasta: int) -> None:
        for indice, (numero, _) in enumerate(MESES, start=1):
            self.vars_meses[numero].set(desde <= indice <= hasta)

    def _elegir_archivo(self) -> None:
        ruta = filedialog.askopenfilename(
            title="Puntos, polígonos o tabla con coordenadas",
            filetypes=[
                (
                    "Capas y tablas",
                    "*.shp *.gpkg *.geojson *.xlsx *.xlsm *.xls *.csv",
                ),
                ("Todos", "*.*"),
            ],
        )
        if ruta:
            self.var_ruta_archivo.set(ruta)
            self.var_archivo.set(True)
            nombre = Path(ruta).name.upper()
            if (
                Path(ruta).suffix.lower() in {".xlsx", ".xlsm", ".xls", ".csv"}
                and "PREDIO" in nombre
            ):
                self.var_modo.set("hibrido")

    def _elegir_destino(self) -> None:
        ruta = filedialog.askdirectory(
            title="Carpeta para radiación solar TerraClimate"
        )
        if ruta:
            self.var_destino.set(ruta)

    def _abrir_carpeta(self) -> None:
        destino = self.var_destino.get().strip()
        if not destino:
            messagebox.showwarning("Destino", "Seleccione una carpeta de destino.")
            return
        Path(destino).mkdir(parents=True, exist_ok=True)
        os.startfile(destino)  # noqa: S606

    def _log(self, mensaje: str) -> None:
        self.log_box.insert(tk.END, mensaje + ("" if mensaje.endswith("\n") else "\n"))
        self.log_box.see(tk.END)

    def _procesar_cola(self) -> None:
        try:
            while True:
                tipo, dato = self.cola.get_nowait()
                if tipo == "log":
                    self._log(dato)
                elif tipo == "progreso":
                    porcentaje, texto = dato
                    self.barra["value"] = porcentaje
                    self.lbl_estado.configure(text=texto)
                elif tipo == "fin":
                    self._ejecutando = False
                    self.btn_iniciar.configure(state=tk.NORMAL)
                    self.btn_cancelar.configure(state=tk.DISABLED)
                    estado, errores, cancelado, destino = dato
                    self.lbl_estado.configure(text=estado)
                    if not cancelado and errores == 0:
                        self.barra["value"] = 100
                        messagebox.showinfo(
                            "Radiación solar TerraClimate",
                            f"{estado}.\n\nResultados:\n{destino}",
                        )
                    elif not cancelado:
                        messagebox.showwarning(
                            "Radiación solar TerraClimate",
                            f"{estado}.\nRevise el registro para conocer los "
                            f"{errores} periodo(s) no procesados.",
                        )
        except queue.Empty:
            pass
        self.root.after(120, self._procesar_cola)

    @staticmethod
    def _parse_anio(texto: str) -> int | None:
        texto = texto.strip()
        if not texto.isdigit():
            return None
        anio = int(texto)
        return anio if ANIO_MINIMO <= anio <= ANIO_MAXIMO else None

    def _iniciar(self) -> None:
        if self._ejecutando:
            return
        desde = self._parse_anio(self.var_anio_desde.get())
        hasta = self._parse_anio(self.var_anio_hasta.get())
        if desde is None or hasta is None:
            messagebox.showwarning(
                "Años",
                f"Ingrese años entre {ANIO_MINIMO} y {ANIO_MAXIMO}.",
            )
            return
        if desde > hasta:
            desde, hasta = hasta, desde
        meses = [
            mes for mes, variable in self.vars_meses.items() if variable.get()
        ]
        if not meses:
            messagebox.showwarning("Meses", "Seleccione al menos un mes.")
            return
        destino_texto = self.var_destino.get().strip()
        if not destino_texto:
            messagebox.showwarning(
                "Destino", "Seleccione una carpeta de destino."
            )
            return
        destino = Path(destino_texto)
        try:
            destino.mkdir(parents=True, exist_ok=True)
            from recorte_colombia import bbox_colombia

            bbox = bbox_colombia(RUTA_COLOMBIA)
        except Exception as exc:
            messagebox.showerror(
                "Preparación", f"No se pudo preparar el proceso:\n\n{exc}"
            )
            return

        ruta_archivo = None
        if self.var_archivo.get():
            ruta_archivo = Path(self.var_ruta_archivo.get().strip())
            if not ruta_archivo.is_file():
                messagebox.showwarning(
                    "Archivo adicional",
                    "Seleccione un archivo válido de puntos, polígonos o predios.",
                )
                return

        solicitados = [
            Periodo(anio, mes)
            for anio in range(desde, hasta + 1)
            for mes in sorted(meses)
        ]
        ahora = datetime.now()
        periodos = [
            p
            for p in solicitados
            if p.anio < ahora.year or int(p.mes) < ahora.month
        ]
        if not periodos:
            messagebox.showwarning(
                "Periodos",
                "La selección solo contiene meses futuros o aún no cerrados.",
            )
            return
        if len(periodos) >= 240 and not messagebox.askyesno(
            "Descarga histórica",
            f"Se solicitaron {len(periodos):,} meses. El proceso puede tardar "
            "varias horas.\n\n¿Desea continuar?",
        ):
            return

        self._cancelar = False
        self._ejecutando = True
        self.btn_iniciar.configure(state=tk.DISABLED)
        self.btn_cancelar.configure(state=tk.NORMAL)
        self.barra["value"] = 0
        self.log_box.delete("1.0", tk.END)
        self.lbl_estado.configure(text="Preparando…")

        omitir = self.var_omitir.get()
        resumen_admin = self.var_admin.get()
        nivel = self.var_nivel.get()
        formato = self.var_formato.get()
        metrica = self.var_metrica.get()
        modo = self.var_modo.get()
        tipo_resultado = self.var_tipo_resultado.get()
        marca = datetime.now().strftime("%Y%m%d_%H%M%S")

        def trabajador() -> None:
            errores = 0
            descargados = 0
            reutilizados = 0
            rasters: list[tuple[Periodo, Path]] = []
            tablas_admin: list = []
            try:
                unidades = (
                    cargar_unidades_administrativas(nivel)
                    if resumen_admin
                    else None
                )
                self.cola.put(
                    (
                        "log",
                        f"TerraClimate srad · {len(periodos)} periodo(s)\n"
                        f"Ventana Colombia: {bbox}\n"
                        f"Métrica tabular: {METRICAS[metrica]['etiqueta']}\n"
                        f"Tipo de resultado: {tipo_resultado}",
                    )
                )
                for indice, periodo in enumerate(periodos, start=1):
                    if self._cancelar:
                        break
                    salida = ruta_raster(destino, periodo)
                    self.cola.put(
                        (
                            "progreso",
                            (
                                int(65 * (indice - 1) / len(periodos)),
                                f"[{indice}/{len(periodos)}] {periodo.etiqueta}",
                            ),
                        )
                    )
                    try:
                        if omitir and salida.is_file():
                            reutilizados += 1
                            self.cola.put(
                                ("log", f"[{indice}] Reutilizado: {salida.name}")
                            )
                        else:
                            self.cola.put(
                                (
                                    "log",
                                    f"[{indice}] Descargando {periodo.etiqueta}…",
                                )
                            )
                            salida, info = descargar_y_convertir(
                                periodo,
                                destino,
                                bbox,
                                lambda: self._cancelar,
                            )
                            descargados += 1
                            self.cola.put(
                                (
                                    "log",
                                    f"    ✓ {salida.name}: "
                                    f"{info['ancho']}×{info['alto']} px · "
                                    f"{info['minimo']:.1f}–{info['maximo']:.1f} W/m²",
                                )
                            )
                        rasters.append((periodo, salida))
                        if resumen_admin and unidades is not None:
                            self.cola.put(
                                ("log", f"    Media por {nivel}…")
                            )
                            tablas_admin.append(
                                tabla_administrativa(
                                    unidades,
                                    nivel,
                                    salida,
                                    periodo,
                                )
                            )
                    except InterruptedError:
                        self._cancelar = True
                    except urllib.error.HTTPError as exc:
                        errores += 1
                        self.cola.put(
                            (
                                "log",
                                f"    ✗ Periodo no disponible o error HTTP "
                                f"{exc.code}: {periodo.etiqueta}",
                            )
                        )
                    except Exception as exc:
                        errores += 1
                        self.cola.put(
                            (
                                "log",
                                f"    ✗ Error en {periodo.etiqueta}: {exc}\n"
                                + traceback.format_exc(limit=5),
                            )
                        )

                if not rasters:
                    raise RuntimeError(
                        "No se obtuvo ningún raster. La fuente puede no haber "
                        "publicado aún los periodos seleccionados."
                    )

                if resumen_admin and tablas_admin:
                    self.cola.put(
                        ("progreso", (68, "Guardando resumen administrativo…"))
                    )
                    productos_admin = guardar_resumen_administrativo(
                        tablas_admin,
                        destino,
                        nivel,
                        marca,
                        formato,
                        metrica,
                        tipo_resultado,
                    )
                    for nombre, ruta in productos_admin.items():
                        self.cola.put(("log", f"{nombre.upper()}: {ruta}"))

                if ruta_archivo is not None and not self._cancelar:
                    self.cola.put(
                        (
                            "progreso",
                            (72, "Procesando puntos, polígonos o predios…"),
                        )
                    )

                    def log_archivo(mensaje: str) -> None:
                        self.cola.put(("log", mensaje))

                    def progreso_archivo(pct: int, texto: str) -> None:
                        self.cola.put(("progreso", (pct, texto)))

                    productos_archivo = procesar_archivo_adicional(
                        ruta_archivo,
                        modo,
                        nivel,
                        rasters,
                        destino,
                        marca,
                        formato,
                        metrica,
                        lambda: self._cancelar,
                        log_archivo,
                        progreso_archivo,
                        tipo_resultado,
                    )
                    for nombre, ruta in productos_archivo.items():
                        self.cola.put(("log", f"{nombre.upper()}: {ruta}"))

                metadatos = escribir_metadatos(
                    destino,
                    marca,
                    [p for p, _ in rasters],
                    metrica,
                    nivel,
                    resumen_admin,
                    formato,
                    str(ruta_archivo) if ruta_archivo else None,
                    tipo_resultado,
                )
                self.cola.put(
                    (
                        "log",
                        f"\nResumen: {descargados} descargados, "
                        f"{reutilizados} reutilizados, {errores} con error.\n"
                        f"Metadatos: {metadatos}",
                    )
                )
                estado = (
                    "Proceso cancelado"
                    if self._cancelar
                    else (
                        f"Finalizado con {errores} periodo(s) no procesados"
                        if errores
                        else "Proceso completado"
                    )
                )
                self.cola.put(
                    (
                        "fin",
                        (estado, errores, self._cancelar, str(destino)),
                    )
                )
            except Exception:
                errores += 1
                self.cola.put(
                    ("log", "ERROR GENERAL:\n" + traceback.format_exc())
                )
                self.cola.put(
                    (
                        "fin",
                        (
                            "Proceso finalizado con error",
                            errores,
                            self._cancelar,
                            str(destino),
                        ),
                    )
                )

        threading.Thread(target=trabajador, daemon=True).start()

    def _solicitar_cancelacion(self) -> None:
        if self._ejecutando:
            self._cancelar = True
            self.lbl_estado.configure(text="Cancelando…")

    def _al_cerrar(self) -> None:
        if self._ejecutando:
            if not messagebox.askyesno(
                "Proceso en curso",
                "Hay una descarga en curso. ¿Cerrar de todas formas?",
            ):
                return
            self._cancelar = True
        self.root.destroy()

    def ejecutar(self) -> None:
        self.root.mainloop()


def main() -> int:
    VentanaRadiacionSolarTerraClimate().ejecutar()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
