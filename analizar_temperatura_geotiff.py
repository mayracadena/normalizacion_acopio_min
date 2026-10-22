"""
Temperatura CHIRTS-ERA5: analiza los GeoTIFF de la carpeta y baja los que falten.

El usuario selecciona una única carpeta base y la herramienta aplica la
convención compartida por el Observatorio:

    <carpeta base>/rasters_colombia/tmax/CHIRTS-ERA5.monthly_Tmax.AAAA.MM.tif
    <carpeta base>/rasters_colombia/tmin/CHIRTS-ERA5.monthly_Tmin.AAAA.MM.tif
    <carpeta base>/estadisticas/…            ← resultados

Si algún mes del rango pedido no está en la carpeta, se descarga y se recorta
a Colombia antes de analizar; los que ya existen no se vuelven a bajar.

Después puede filtrar variables, años y meses y ejecutar, de manera
independiente:

* media espacial por departamento;
* media espacial por municipio;
* temperatura por CODIGO SIT en una base Excel/CSV, usando el píxel cuando
  hay coordenadas válidas y la media municipal cuando faltan.

Hay tres tipos de resultado (uno por corrida):

* periodos individuales: conserva cada año/mes seleccionado;
* media climatológica mensual: para cada mes promedia todos los años
  seleccionados (por ejemplo, enero 1991–2020). Las medias se calculan en
  GeoTIFF temporales (píxel a píxel) y no se guardan, salvo que se marque la
  casilla;
* mediana climatológica mensual: mediana de los valores ya extraídos por
  unidad/punto (``mediana_AAAA_AAAA_enero``), sin GeoTIFF nuevos.

Integración: pestaña Observatorio del Centro de Procesos USPL.
"""

from __future__ import annotations

import importlib.util
import os
import queue
import re
import tempfile
import threading
import traceback
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import climatologia
from observatorio_rutas import rutas_de_base


def configurar_entorno_geoespacial() -> None:
    """Aísla Rasterio de instalaciones externas incompatibles de GDAL/PROJ."""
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
# Producto y rutas incluidas
# ---------------------------------------------------------------------------
DIRECTORIO_SCRIPT = Path(__file__).resolve().parent
DIRECTORIO_SHAPEFILES = DIRECTORIO_SCRIPT / "config" / "shapefile"
RUTA_MUNICIPIOS = DIRECTORIO_SHAPEFILES / "MGN_ADM_MPIO_GRAFICO.shp"
RUTA_DEPARTAMENTOS = DIRECTORIO_SHAPEFILES / "MGN_ADM_DPTO_POLITICO.shp"
NODATA = -9999.0

PATRON_RASTER = re.compile(
    r"(?:CHIRTS-ERA5\.monthly_)?"
    r"(?P<variable>Tmax|Tmin)[._-]"
    r"(?P<anio>\d{4})[._-](?P<mes>\d{2})"
    r"(?:[_-]Colombia)?\.tif$",
    re.IGNORECASE,
)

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

# Valor de los desplegables cuando el motor debe reconocer el encabezado solo
DETECCION_AUTOMATICA = "(detección automática)"

# Paleta institucional compartida con las herramientas climáticas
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
class RasterFuente:
    variable: str
    anio: int
    mes: str
    ruta: Path


@dataclass(frozen=True)
class RasterAnalisis:
    variable: str
    mes: str
    ruta: Path
    tipo: str
    anio: int | None
    anios_fuente: tuple[int, ...]

    @property
    def variable_mayuscula(self) -> str:
        return self.variable.upper()

    @property
    def periodo(self) -> str:
        if self.tipo in climatologia.TIPOS_AGREGADOS:
            return (
                f"{self.tipo}_{min(self.anios_fuente)}_"
                f"{max(self.anios_fuente)}_{NOMBRE_MES[self.mes]}"
            )
        return f"{self.anio}_{NOMBRE_MES[self.mes]}"

    @property
    def columna_admin(self) -> str:
        return self.periodo

    @property
    def columna_sit(self) -> str:
        return f"{self.variable}_{self.periodo}"

    @property
    def etiqueta(self) -> str:
        if self.tipo in climatologia.TIPOS_AGREGADOS:
            return (
                f"{self.variable_mayuscula} · {NOMBRE_MES[self.mes]} · "
                f"{self.tipo} {min(self.anios_fuente)}–{max(self.anios_fuente)} "
                f"({len(self.anios_fuente)} años)"
            )
        return (
            f"{self.variable_mayuscula} · "
            f"{self.anio}-{self.mes}"
        )


def buscar_rasters(carpeta: str | Path) -> list[RasterFuente]:
    """Busca recursivamente los GeoTIFF de temperatura y detecta duplicados."""
    carpeta = Path(carpeta)
    if not carpeta.is_dir():
        return []
    encontrados: dict[tuple[str, int, str], RasterFuente] = {}
    duplicados: dict[tuple[str, int, str], list[Path]] = {}
    for ruta in carpeta.rglob("*.tif"):
        coincidencia = PATRON_RASTER.search(ruta.name)
        if not coincidencia:
            continue
        variable = coincidencia.group("variable").lower()
        anio = int(coincidencia.group("anio"))
        mes = coincidencia.group("mes")
        if mes not in NOMBRE_MES:
            continue
        clave = (variable, anio, mes)
        raster = RasterFuente(variable, anio, mes, ruta)
        if clave in encontrados:
            duplicados.setdefault(clave, [encontrados[clave].ruta]).append(ruta)
        else:
            encontrados[clave] = raster
    if duplicados:
        detalles = []
        for (variable, anio, mes), rutas in list(duplicados.items())[:10]:
            detalles.append(
                f"{variable.upper()} {anio}-{mes}:\n  "
                + "\n  ".join(str(ruta) for ruta in rutas)
            )
        raise ValueError(
            "Hay periodos duplicados dentro de la carpeta. Deje una sola copia "
            "de cada variable/año/mes o seleccione una carpeta más específica:\n\n"
            + "\n".join(detalles)
        )
    return sorted(
        encontrados.values(),
        key=lambda raster: (raster.variable, raster.anio, raster.mes),
    )


def descargar_meses_faltantes(
    carpeta_base: Path,
    variables: set[str],
    anio_desde: int,
    anio_hasta: int,
    meses: set[str],
    catalogo: list[RasterFuente],
    cancelado,
    log,
    progreso,
) -> int:
    """Baja de CHIRTS-ERA5 los meses pedidos que no estén ya en la carpeta."""
    from recorte_colombia import bbox_colombia
    from temperatura_chirts_era5 import (
        RUTA_COLOMBIA,
        Tarea,
        descargar_y_recortar,
        ruta_raster_salida,
    )

    disponibles = {
        (raster.variable, raster.anio, raster.mes) for raster in catalogo
    }
    faltantes = [
        tarea
        for variable in sorted(variables)
        for anio in range(anio_desde, anio_hasta + 1)
        for mes in sorted(meses)
        for tarea in [Tarea(variable, anio, mes)]
        if (variable, anio, mes) not in disponibles
        and not ruta_raster_salida(carpeta_base, tarea).is_file()
    ]
    if not faltantes:
        log("Están todos los meses pedidos; no hay nada que descargar.")
        return 0
    if not RUTA_COLOMBIA.exists():
        raise FileNotFoundError(
            "Faltan meses por descargar y no se encontró la capa de recorte:\n"
            f"{RUTA_COLOMBIA}"
        )
    log(
        f"Faltan {len(faltantes)} mes(es) en la carpeta; se descargarán de "
        "CHIRTS-ERA5 y se recortarán a Colombia."
    )
    bbox = bbox_colombia(RUTA_COLOMBIA)
    total = len(faltantes)
    for indice, tarea in enumerate(faltantes, start=1):
        if cancelado():
            raise InterruptedError("Descarga cancelada.")
        etiqueta = f"{tarea.variable.upper()} {tarea.anio}-{tarea.mes}"
        progreso(
            int(14 * indice / total),
            f"Descargando {indice}/{total}: {etiqueta}",
        )
        log(f"[descarga {indice}/{total}] {etiqueta}")
        descargar_y_recortar(tarea, carpeta_base, bbox, cancelado)
    log(f"Descarga terminada: {total} GeoTIFF nuevo(s).")
    return total


def filtrar_rasters(
    catalogo: list[RasterFuente],
    variables: set[str],
    anio_desde: int,
    anio_hasta: int,
    meses: set[str],
) -> list[RasterFuente]:
    return [
        raster
        for raster in catalogo
        if raster.variable in variables
        and anio_desde <= raster.anio <= anio_hasta
        and raster.mes in meses
    ]


def _perfil_malla(ruta: Path) -> tuple:
    import rasterio

    with rasterio.open(ruta) as src:
        if src.count != 1:
            raise ValueError(
                f"{ruta.name} tiene {src.count} bandas; se esperaba una."
            )
        if src.crs is None:
            raise ValueError(f"{ruta.name} no tiene CRS.")
        return (
            src.width,
            src.height,
            src.transform,
            str(src.crs),
        )


def crear_media_climatologica(
    fuentes: list[RasterFuente],
    salida: Path,
) -> Path:
    """Promedia píxel a píxel todos los años disponibles de un mismo mes."""
    import numpy as np
    import rasterio

    if not fuentes:
        raise ValueError("No hay rasters para calcular la media.")
    referencia = _perfil_malla(fuentes[0].ruta)
    suma = None
    conteo = None
    perfil = None
    for fuente in fuentes:
        if _perfil_malla(fuente.ruta) != referencia:
            raise ValueError(
                "Los rasters que forman la media no comparten la misma malla:\n"
                f"Referencia: {fuentes[0].ruta}\nDiferente: {fuente.ruta}"
            )
        with rasterio.open(fuente.ruta) as src:
            datos = src.read(1, masked=True).astype("float64")
            validos = ~np.ma.getmaskarray(datos)
            if suma is None:
                suma = np.zeros(datos.shape, dtype="float64")
                conteo = np.zeros(datos.shape, dtype="uint16")
                perfil = src.profile.copy()
            suma[validos] += datos.data[validos]
            conteo[validos] += 1
    assert suma is not None
    assert conteo is not None
    assert perfil is not None
    media = np.full(suma.shape, NODATA, dtype="float32")
    validos = conteo > 0
    media[validos] = (suma[validos] / conteo[validos]).astype("float32")
    perfil.update(
        driver="GTiff",
        dtype="float32",
        count=1,
        nodata=NODATA,
        compress="deflate",
        predictor=3,
        zlevel=9,
        tiled=True,
        blockxsize=256,
        blockysize=256,
    )
    salida.parent.mkdir(parents=True, exist_ok=True)
    temporal = salida.with_name(salida.name + ".part")
    temporal.unlink(missing_ok=True)
    try:
        with rasterio.open(temporal, "w", **perfil) as dst:
            dst.write(media, 1)
            dst.update_tags(
                producto="CHIRTS-ERA5",
                tipo="media_climatologica_mensual",
                variable=fuentes[0].variable,
                mes=fuentes[0].mes,
                anios=",".join(str(f.anio) for f in fuentes),
                n_anios=str(len(fuentes)),
                unidades="grados Celsius",
            )
        os.replace(temporal, salida)
    finally:
        temporal.unlink(missing_ok=True)
    return salida


def preparar_productos(
    fuentes: list[RasterFuente],
    tipo_resultado: str,
    destino: Path,
    anio_desde: int,
    anio_hasta: int,
    log,
    progreso,
    carpeta_medias: Path | None = None,
) -> list[RasterAnalisis]:
    """Prepara rasters a muestrear.

    * individual / mediana: un producto por año-mes (la mediana se colapsa
      después sobre los valores extraídos).
    * media: un GeoTIFF climatológico por mes (``carpeta_medias``; si es
      temporal, no queda en la carpeta de resultados).
    """
    tipo = climatologia.normalizar_tipo_resultado(tipo_resultado)
    if tipo in {climatologia.TIPO_INDIVIDUAL, climatologia.TIPO_MEDIANA}:
        return [
            RasterAnalisis(
                variable=fuente.variable,
                mes=fuente.mes,
                ruta=fuente.ruta,
                tipo="individual",
                anio=fuente.anio,
                anios_fuente=(fuente.anio,),
            )
            for fuente in fuentes
        ]

    grupos: dict[tuple[str, str], list[RasterFuente]] = {}
    for fuente in fuentes:
        grupos.setdefault((fuente.variable, fuente.mes), []).append(fuente)
    productos: list[RasterAnalisis] = []
    total = len(grupos)
    for indice, ((variable, mes), grupo) in enumerate(
        sorted(grupos.items()),
        start=1,
    ):
        grupo = sorted(grupo, key=lambda raster: raster.anio)
        anios = tuple(raster.anio for raster in grupo)
        nombre = (
            f"CHIRTS-ERA5.climatologia_{variable.capitalize()}."
            f"{anio_desde}-{anio_hasta}.{mes}.tif"
        )
        salida = (
            Path(carpeta_medias or destino)
            / "medias_climatologicas"
            / variable
            / nombre
        )
        log(
            f"[{indice}/{total}] Media {variable.upper()} "
            f"{NOMBRE_MES[mes]} con {len(grupo)} año(s): "
            f"{min(anios)}–{max(anios)}"
        )
        progreso(
            15 + int(8 * indice / max(total, 1)),
            f"Creando media mensual {indice}/{total}",
        )
        crear_media_climatologica(grupo, salida)
        productos.append(
            RasterAnalisis(
                variable=variable,
                mes=mes,
                ruta=salida,
                tipo="media",
                anio=None,
                anios_fuente=anios,
            )
        )
    return productos


def agregar_climatologia_administrativa_temp(largo, estadistico: str):
    """Media o mediana de la tabla larga administrativa de temperatura."""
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
            temperatura_c=("temperatura_c", funcion),
            anio_desde=("anio", "min"),
            anio_hasta=("anio", "max"),
            n_anios=("anio", "nunique"),
        )
        .sort_values(claves)
        .reset_index(drop=True)
    )
    agrupado["tipo_resultado"] = estadistico
    agrupado["anio"] = pd.Series([pd.NA] * len(agrupado), dtype="Int16")
    agrupado["anios_incluidos"] = (
        agrupado["anio_desde"].astype(str)
        + "–"
        + agrupado["anio_hasta"].astype(str)
    )
    agrupado["columna_periodo"] = (
        estadistico
        + "_"
        + agrupado["anio_desde"].astype(str)
        + "_"
        + agrupado["anio_hasta"].astype(str)
        + "_"
        + agrupado["nombre_mes"]
    )
    agrupado["unidad"] = "°C"
    agrupado["raster"] = (
        f"{estadistico} de " + agrupado["n_anios"].astype(str) + " periodo(s)"
    )
    return agrupado


def productos_desde_plan_agregado(
    plan: list[climatologia.ColumnaAgregada],
) -> list[RasterAnalisis]:
    """Reconstruye metadatos de productos a partir del plan de colapso."""
    productos: list[RasterAnalisis] = []
    for medida in plan:
        prefijo = (medida.prefijo or "").lower()
        if prefijo not in {"tmax", "tmin"}:
            # Columnas admin sin prefijo no usan este camino (SIT sí).
            continue
        productos.append(
            RasterAnalisis(
                variable=prefijo,
                mes=f"{medida.mes:02d}",
                ruta=Path(f"{medida.estadistico}_valores_extraidos"),
                tipo=medida.estadistico,
                anio=None,
                anios_fuente=medida.anios,
            )
        )
    return productos


# ---------------------------------------------------------------------------
# Capas, puntos y estadística zonal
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
        raise ValueError(f"La capa está vacía o no tiene CRS: {ruta}")
    if not gdf.geometry.is_valid.all():
        gdf["geometry"] = gdf.geometry.buffer(0)
    return gdf


def media_zonal(raster: Path, unidades):
    """Media por polígono con rescate all_touched para unidades pequeñas."""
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


def muestrear_puntos(gdf, raster: Path):
    import numpy as np
    import rasterio
    from rasterio.transform import rowcol

    with rasterio.open(raster) as src:
        puntos = gdf if gdf.crs == src.crs else gdf.to_crs(src.crs)
        xs = np.asarray(
            [
                geom.x
                if geom is not None and not geom.is_empty
                else np.nan
                for geom in puntos.geometry
            ],
            dtype="float64",
        )
        ys = np.asarray(
            [
                geom.y
                if geom is not None and not geom.is_empty
                else np.nan
                for geom in puntos.geometry
            ],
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
        salida = np.full(len(xs), np.nan, dtype="float32")
        if validos.any():
            datos = src.read(1)
            valores = datos[filas[validos], columnas[validos]].astype(
                "float32",
                copy=False,
            )
            if src.nodata is not None:
                valores = np.where(valores == src.nodata, np.nan, valores)
            salida[validos] = valores
    return salida


def tabla_administrativa(
    unidades,
    nivel: str,
    producto: RasterAnalisis,
):
    import pandas as pd

    valores = media_zonal(producto.ruta, unidades)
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
            "variable": [producto.variable] * len(unidades),
            "tipo_resultado": [producto.tipo] * len(unidades),
            "anio": pd.Series(
                [producto.anio] * len(unidades),
                dtype="Int16",
            ),
            "anio_desde": [min(producto.anios_fuente)] * len(unidades),
            "anio_hasta": [max(producto.anios_fuente)] * len(unidades),
            "anios_incluidos": [
                ",".join(str(anio) for anio in producto.anios_fuente)
            ]
            * len(unidades),
            "mes": pd.Series([int(producto.mes)] * len(unidades), dtype="int8"),
            "nombre_mes": [NOMBRE_MES[producto.mes]] * len(unidades),
            "columna_periodo": [producto.columna_admin] * len(unidades),
            "temperatura_c": pd.Series(valores, dtype="float32"),
            "unidad": ["°C"] * len(unidades),
            "raster": [producto.ruta.name] * len(unidades),
        }
    )


def cabe_en_excel(tabla) -> bool:
    """Excel admite 1.048.576 filas y 16.384 columnas; evita hojas enormes."""
    celdas = len(tabla) * max(1, len(tabla.columns))
    return (
        len(tabla) < 1_048_576
        and len(tabla.columns) < 16_384
        and celdas <= 5_000_000
    )


def guardar_administrativo(
    tablas: list,
    destino: Path,
    nivel: str,
    marca: str,
    formato: str,
) -> dict[str, Path]:
    import pandas as pd

    if not tablas:
        return {}
    largo = pd.concat(tablas, ignore_index=True)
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
            columns="columna_periodo",
            values="temperatura_c",
        ).reset_index()
        salida.columns.name = None
        # pivot deja los meses en orden alfabético (abril, agosto…); se
        # devuelven al orden cronológico.
        claves = [c for c in ("anio", "mes") if c in largo.columns]
        cronologico = (
            largo.sort_values(claves, na_position="first", kind="stable")
            .drop_duplicates("columna_periodo")["columna_periodo"]
            .tolist()
        )
        salida = salida[ids + [c for c in cronologico if c in salida.columns]]
    else:
        salida = largo.drop(columns="columna_periodo")
    carpeta = destino / "resultados"
    carpeta.mkdir(parents=True, exist_ok=True)
    base = carpeta / f"temperatura_{nivel}_{marca}"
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
    productos_salida = {"csv": csv, "parquet": parquet}
    if cabe_en_excel(salida):
        excel = base.with_suffix(".xlsx")
        salida.to_excel(excel, sheet_name=nivel[:31], index=False)
        productos_salida["excel"] = excel
    return productos_salida


# ---------------------------------------------------------------------------
# Base CODIGO SIT: punto si hay coordenadas, municipio si faltan
# ---------------------------------------------------------------------------
def leer_encabezados(ruta: Path) -> list[str]:
    """Lista los nombres de columna sin cargar la base completa."""
    import pandas as pd

    ruta = Path(ruta)
    extension = ruta.suffix.lower()
    if extension == ".parquet":
        import pyarrow.parquet as pq

        return [str(nombre) for nombre in pq.read_schema(ruta).names]
    if extension == ".csv":
        cabecera = pd.read_csv(ruta, nrows=0)
        if cabecera.shape[1] == 1:  # exportes propios: sep=';'
            cabecera = pd.read_csv(ruta, nrows=0, sep=";")
        return [str(columna) for columna in cabecera.columns]
    if extension in {".xlsx", ".xlsm"}:
        import openpyxl

        libro = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
        try:
            hoja = libro[libro.sheetnames[0]]
            for fila in hoja.iter_rows(min_row=1, max_row=1, values_only=True):
                return [str(valor) for valor in fila if valor is not None]
            return []
        finally:
            libro.close()
    return [str(columna) for columna in pd.read_excel(ruta, nrows=0).columns]


def preparar_base_codigo_sit(
    ruta: Path,
    log,
    col_depto: str | None = None,
    col_mpio: str | None = None,
):
    import geopandas as gpd
    import numpy as np
    from shapely.geometry import Point

    from precipitacion_chirps import (
        CANDIDATOS_DEPTO,
        CANDIDATOS_LAT,
        CANDIDATOS_LON,
        CANDIDATOS_MPIO,
        _col_si_existe,
        leer_tabla_predios,
        parsear_coordenadas,
    )

    df = leer_tabla_predios(ruta, log=log).reset_index(drop=True)
    codigo = _col_si_existe(
        df,
        [
            "CODIGO SIT",
            "CODIGO_SIT",
            "CÓDIGO SIT",
            "CODIGO SITIO",
            "CODIGO_SITIO",
            "COD_SIT",
        ],
    )
    if not codigo:
        raise ValueError(
            "No se encontró la columna CODIGO SIT (o CODIGO_SIT) en la base.\n"
            f"Columnas disponibles: {list(df.columns)}"
        )

    def resolver(elegida: str | None, candidatos: list[str], etiqueta: str):
        """Respeta la columna elegida en la interfaz; si no hay, autodetecta."""
        if not elegida:
            return _col_si_existe(df, candidatos)
        encontrada = _col_si_existe(df, [elegida])
        if not encontrada:
            raise ValueError(
                f"La columna de {etiqueta} elegida «{elegida}» no existe en la "
                f"base.\nColumnas disponibles: {list(df.columns)}"
            )
        log(f"Columna de {etiqueta} indicada manualmente: {encontrada}")
        return encontrada

    depto = resolver(col_depto, CANDIDATOS_DEPTO, "departamento")
    municipio = resolver(col_mpio, CANDIDATOS_MPIO, "municipio")
    if not depto or not municipio:
        raise ValueError(
            "La base de CODIGO SIT necesita columnas de departamento y municipio "
            "para rellenar las filas sin coordenadas.\n"
            "Indíquelas en «Nivel y salida» o renombre los encabezados.\n"
            f"Columnas disponibles: {list(df.columns)}"
        )
    latitud = _col_si_existe(df, CANDIDATOS_LAT)
    longitud = _col_si_existe(df, CANDIDATOS_LON)
    if not latitud:
        latitud = "_latitud_temporal"
        df[latitud] = np.nan
    if not longitud:
        longitud = "_longitud_temporal"
        df[longitud] = np.nan
    lat, lon, validos = parsear_coordenadas(
        df,
        latitud,
        longitud,
        filtrar_colombia=True,
    )
    geometrias = [
        Point(float(lon.iloc[indice]), float(lat.iloc[indice]))
        if bool(validos.iloc[indice])
        else None
        for indice in range(len(df))
    ]
    gdf = gpd.GeoDataFrame(df, geometry=geometrias, crs="EPSG:4326")
    gdf["fuente_temperatura"] = np.where(validos, "punto", "municipio")
    log(
        f"Base CODIGO SIT: {len(gdf):,} filas · "
        f"{int(validos.sum()):,} con coordenadas · "
        f"{int((~validos).sum()):,} con respaldo municipal."
    )
    return gdf, {
        "codigo": codigo,
        "depto": depto,
        "municipio": municipio,
        "latitud": latitud,
        "longitud": longitud,
    }, validos


def emparejar_municipios(gdf, columnas, municipios, validos, log):
    import numpy as np
    import pandas as pd

    from precipitacion_chirps import (
        clave_admin,
        claves_admin_serie,
        resolver_claves_similares,
    )

    claves_base = claves_admin_serie(
        gdf[columnas["depto"]],
        gdf[columnas["municipio"]],
    )
    claves_municipios = pd.Index(
        [
            clave_admin(depto, municipio)
            for depto, municipio in zip(
                municipios["dpto_cnmbr"],
                municipios["mpio_cnmbr"],
            )
        ]
    )
    posiciones = claves_municipios.get_indexer(claves_base)
    similitud = np.zeros(len(gdf), dtype=bool)
    pendientes = pd.unique(
        claves_base[(posiciones < 0) & (~validos.to_numpy())]
    )
    if len(pendientes):
        log(
            f"{len(pendientes)} municipio(s) sin coincidencia exacta; "
            "buscando por similitud…"
        )
        mapa = resolver_claves_similares(
            pendientes,
            claves_municipios,
            log=log,
        )
        if mapa:
            correccion = claves_base.map(mapa)
            corregidas = correccion.notna()
            claves_base = claves_base.where(~corregidas, correccion)
            posiciones = claves_municipios.get_indexer(claves_base)
            similitud = corregidas.to_numpy() & (posiciones >= 0)
    metodo = np.where(
        posiciones >= 0,
        np.where(similitud, "similitud", "exacto"),
        "sin_match",
    ).astype(object)
    metodo[validos.to_numpy()] = "no_aplica_punto"
    return posiciones, metodo


def guardar_codigo_sit(
    gdf,
    productos: list[RasterAnalisis],
    destino: Path,
    marca: str,
    formato: str,
    columnas_temporales: list[str],
) -> dict[str, Path]:
    import pandas as pd

    tabla = pd.DataFrame(gdf.drop(columns="geometry", errors="ignore"))
    tabla = tabla.drop(columns=columnas_temporales, errors="ignore")
    columnas_valor = [producto.columna_sit for producto in productos]
    if formato == "filas":
        atributos = [col for col in tabla.columns if col not in columnas_valor]
        larga = tabla.melt(
            id_vars=atributos,
            value_vars=columnas_valor,
            var_name="_producto",
            value_name="temperatura_c",
        )
        metadatos = {
            producto.columna_sit: producto for producto in productos
        }
        larga["variable"] = larga["_producto"].map(
            lambda columna: metadatos[columna].variable
        )
        larga["tipo_resultado"] = larga["_producto"].map(
            lambda columna: metadatos[columna].tipo
        )
        larga["anio"] = larga["_producto"].map(
            lambda columna: metadatos[columna].anio
        )
        larga["anio_desde"] = larga["_producto"].map(
            lambda columna: min(metadatos[columna].anios_fuente)
        )
        larga["anio_hasta"] = larga["_producto"].map(
            lambda columna: max(metadatos[columna].anios_fuente)
        )
        larga["anios_incluidos"] = larga["_producto"].map(
            lambda columna: ",".join(
                str(anio) for anio in metadatos[columna].anios_fuente
            )
        )
        larga["mes"] = larga["_producto"].map(
            lambda columna: int(metadatos[columna].mes)
        )
        larga["nombre_mes"] = larga["_producto"].map(
            lambda columna: NOMBRE_MES[metadatos[columna].mes]
        )
        salida = larga.drop(columns="_producto")
        salida = salida[salida["temperatura_c"].notna()]
    else:
        salida = tabla
    carpeta = destino / "resultados"
    carpeta.mkdir(parents=True, exist_ok=True)
    base = carpeta / f"temperatura_codigo_sit_{marca}"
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
    productos_salida = {"csv": csv, "parquet": parquet}
    if cabe_en_excel(salida):
        excel = base.with_suffix(".xlsx")
        salida.to_excel(excel, index=False)
        productos_salida["excel"] = excel
    return productos_salida


def procesar_codigo_sit(
    ruta_base: Path,
    productos: list[RasterAnalisis],
    destino: Path,
    marca: str,
    formato: str,
    cancelado,
    log,
    progreso,
    col_depto: str | None = None,
    col_mpio: str | None = None,
    tipo_resultado: str = "individual",
) -> dict[str, Path]:
    import numpy as np

    gdf, columnas, validos = preparar_base_codigo_sit(
        ruta_base,
        log,
        col_depto,
        col_mpio,
    )
    municipios = cargar_unidades_administrativas("municipio")
    posiciones, metodo = emparejar_municipios(
        gdf,
        columnas,
        municipios,
        validos,
        log,
    )
    gdf["match_municipio"] = metodo
    sin_punto = ~validos.to_numpy()
    con_match = sin_punto & (posiciones >= 0)
    sin_match = sin_punto & (posiciones < 0)
    gdf.loc[sin_match, "fuente_temperatura"] = "sin_dato"

    total = len(productos)
    for indice, producto in enumerate(productos, start=1):
        if cancelado():
            raise InterruptedError("Análisis de CODIGO SIT cancelado.")
        progreso(
            22 + int(68 * indice / max(total, 1)),
            f"CODIGO SIT {indice}/{total}: {producto.etiqueta}",
        )
        log(f"[{indice}/{total}] {producto.etiqueta}")
        valores = muestrear_puntos(gdf, producto.ruta)
        medias_municipales = media_zonal(producto.ruta, municipios)
        valores[con_match] = medias_municipales[posiciones[con_match]]
        gdf[producto.columna_sit] = np.asarray(valores, dtype="float32")

    tipo = climatologia.normalizar_tipo_resultado(tipo_resultado)
    if tipo == climatologia.TIPO_MEDIANA:
        log("Mediana climatológica mensual sobre los valores extraídos…")
        columnas_valor = [producto.columna_sit for producto in productos]
        _nuevas, plan = climatologia.colapsar_dataframe(
            gdf,
            columnas_valor,
            tipo_resultado=tipo,
            log=log,
        )
        productos = productos_desde_plan_agregado(plan)
        if not productos:
            raise RuntimeError(
                "No se pudo construir el plan de medianas para CODIGO SIT."
            )

    temporales = [
        columna
        for columna in (
            "_latitud_temporal",
            "_longitud_temporal",
        )
        if columna in gdf.columns
    ]
    return guardar_codigo_sit(
        gdf,
        productos,
        destino,
        marca,
        formato,
        temporales,
    )


# ---------------------------------------------------------------------------
# Motor principal
# ---------------------------------------------------------------------------
def procesar_temperatura_existente(
    carpeta_base: str | Path,
    *,
    variables: set[str],
    anio_desde: int,
    anio_hasta: int,
    meses: set[str],
    tipo_resultado: str,
    modo: str,
    formato: str,
    descargar_faltantes: bool = True,
    guardar_medias_geotiff: bool = False,
    ruta_codigo_sit: str | Path | None = None,
    col_depto: str | None = None,
    col_mpio: str | None = None,
    cancelado=lambda: False,
    log=print,
    progreso=lambda _pct, _texto: None,
) -> dict:
    carpeta_base = Path(carpeta_base)
    carpeta_rasters, destino = rutas_de_base(carpeta_base)
    destino.mkdir(parents=True, exist_ok=True)
    log(f"Rasters: {carpeta_rasters}\nResultados: {destino}")
    catalogo = buscar_rasters(carpeta_rasters)
    if descargar_faltantes:
        descargados = descargar_meses_faltantes(
            carpeta_base,
            variables,
            anio_desde,
            anio_hasta,
            meses,
            catalogo,
            cancelado,
            log,
            progreso,
        )
        if descargados:
            carpeta_rasters, _ = rutas_de_base(carpeta_base)
            catalogo = buscar_rasters(carpeta_rasters)
    seleccionados = filtrar_rasters(
        catalogo,
        variables,
        anio_desde,
        anio_hasta,
        meses,
    )
    if not seleccionados:
        raise FileNotFoundError(
            "No se encontraron GeoTIFF CHIRTS-ERA5 para las variables, "
            "años y meses seleccionados."
        )
    log(
        f"GeoTIFF encontrados: {len(catalogo)} · seleccionados: "
        f"{len(seleccionados)}\nVariables: {', '.join(sorted(variables))} · "
        f"años {anio_desde}–{anio_hasta} · meses "
        f"{', '.join(sorted(meses))}"
    )
    tipo = climatologia.normalizar_tipo_resultado(tipo_resultado)
    # Las medias mensuales (GeoTIFF) necesitan un raster para muestrear; salvo
    # que se pidan explícitamente, van a una carpeta temporal. La mediana no
    # genera rasters: se colapsa sobre los valores ya extraídos (opción A).
    temporal_medias = None
    carpeta_medias = destino
    if tipo == climatologia.TIPO_MEDIA and not guardar_medias_geotiff:
        temporal_medias = tempfile.TemporaryDirectory(prefix="medias_climatologicas_")
        carpeta_medias = Path(temporal_medias.name)
        log(
            "Medias climatológicas en carpeta temporal: no se guardan GeoTIFF "
            "nuevos (marque la casilla si los necesita)."
        )
    if tipo == climatologia.TIPO_MEDIANA:
        log(
            "Mediana climatológica: se muestrean todos los años/meses y luego "
            "se colapsa a mediana_AAAA_AAAA_mes (sin GeoTIFF nuevos)."
        )
    productos = preparar_productos(
        seleccionados,
        tipo,
        destino,
        anio_desde,
        anio_hasta,
        log,
        progreso,
        carpeta_medias,
    )
    if not productos:
        raise RuntimeError("No se pudo preparar ningún raster para el análisis.")
    marca = datetime.now().strftime("%Y%m%d_%H%M%S")
    progreso(20, "Preparando unidades de análisis…")
    if modo in {"departamento", "municipio"}:
        unidades = cargar_unidades_administrativas(modo)
        tablas = []
        total = len(productos)
        for indice, producto in enumerate(productos, start=1):
            if cancelado():
                raise InterruptedError("Análisis cancelado.")
            progreso(
                20 + int(70 * indice / max(total, 1)),
                f"{modo.capitalize()} {indice}/{total}: {producto.etiqueta}",
            )
            log(f"[{indice}/{total}] {producto.etiqueta} → {modo}")
            tablas.append(
                tabla_administrativa(unidades, modo, producto)
            )
        if tipo == climatologia.TIPO_MEDIANA:
            import pandas as pd

            log("Calculando mediana climatológica por unidad y mes…")
            tablas = [
                agregar_climatologia_administrativa_temp(
                    pd.concat(tablas, ignore_index=True),
                    climatologia.TIPO_MEDIANA,
                )
            ]
        salidas = guardar_administrativo(
            tablas,
            destino,
            modo,
            marca,
            formato,
        )
        registros = len(unidades)
        n_productos = (
            len(tablas[0]["columna_periodo"].unique())
            if tipo == climatologia.TIPO_MEDIANA and "columna_periodo" in tablas[0].columns
            else len(productos)
        )
    else:
        if ruta_codigo_sit is None:
            raise ValueError("Seleccione la base Excel/CSV de CODIGO SIT.")
        salidas = procesar_codigo_sit(
            Path(ruta_codigo_sit),
            productos,
            destino,
            marca,
            formato,
            cancelado,
            log,
            progreso,
            col_depto,
            col_mpio,
            tipo_resultado=tipo,
        )
        registros = None
        n_productos = len(productos)

    if temporal_medias is not None:
        temporal_medias.cleanup()
        log("Carpeta temporal de medias eliminada.")

    if tipo == climatologia.TIPO_MEDIA and guardar_medias_geotiff:
        detalle_rasters = (
            "guardados en medias_climatologicas/tmax y medias_climatologicas/tmin"
        )
    elif tipo == climatologia.TIPO_MEDIA:
        detalle_rasters = "no se guardan (se calculan en una carpeta temporal)"
    else:
        detalle_rasters = "no aplica (solo la media usa GeoTIFF climatológicos)"

    metadatos = destino / f"LEAME_ANALISIS_TEMPERATURA_{marca}.txt"
    metadatos.write_text(
        f"""Análisis de temperatura desde GeoTIFF existentes

Fecha: {datetime.now():%Y-%m-%d %H:%M:%S}
Carpeta base: {carpeta_base}
Carpeta de rasters: {carpeta_rasters}
Descarga automática de meses faltantes: {"sí" if descargar_faltantes else "no"}
Variables: {", ".join(sorted(variables))}
Años seleccionados: {anio_desde}–{anio_hasta}
Meses seleccionados: {", ".join(sorted(meses))}
Tipo de resultado: {climatologia.etiqueta_tipo_resultado(tipo)}
Modo de análisis: {modo}
Formato tabular: {formato}
Productos muestreados: {len(productos)}

Agregados climatológicos:
- Media: se promedia píxel a píxel y luego se muestrea. GeoTIFF: {detalle_rasters}.
- Mediana: se muestrean todos los periodos individuales y se colapsa a
  mediana_AAAA_AAAA_mes sobre los valores tabulares (opción A).

CODIGO SIT:
Las filas con coordenadas válidas usan el píxel del GeoTIFF. Las filas sin
coordenadas usan la media del municipio DANE. fuente_temperatura y
match_municipio documentan el método aplicado a cada fila.
""",
        encoding="utf-8",
    )
    salidas["metadatos"] = metadatos
    progreso(100, "Proceso completado")
    return {
        "salidas": salidas,
        "n_productos": n_productos,
        "n_registros": registros,
        "modo": modo,
        "tipo_resultado": tipo,
    }


# ---------------------------------------------------------------------------
# Interfaz gráfica
# ---------------------------------------------------------------------------
class VentanaAnalisisTemperatura:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title(
            "Analizar temperatura descargada — Observatorio · USPL / MADR"
        )
        self.root.geometry("1010x900")
        self.root.minsize(900, 760)
        self.root.configure(bg=FONDO)

        self.cola: queue.Queue = queue.Queue()
        self._ejecutando = False
        self._cancelar = False
        self.catalogo: list[RasterFuente] = []

        self.var_carpeta = tk.StringVar()
        self.var_descargar = tk.BooleanVar(value=True)
        self.var_tmax = tk.BooleanVar(value=True)
        self.var_tmin = tk.BooleanVar(value=True)
        self.var_anio_desde = tk.StringVar()
        self.var_anio_hasta = tk.StringVar()
        self.vars_meses = {
            numero: tk.BooleanVar(value=True) for numero, _ in MESES
        }
        self.var_tipo = tk.StringVar(value="media")
        self.var_guardar_medias = tk.BooleanVar(value=False)
        self.var_modo = tk.StringVar(value="departamento")
        self.var_codigo_sit = tk.StringVar()
        self.var_col_depto = tk.StringVar()
        self.var_col_mpio = tk.StringVar()
        self.var_formato = tk.StringVar(value="columnas")
        self.var_disponibilidad = tk.StringVar(
            value="Seleccione una carpeta y pulse «Examinar carpeta»."
        )

        self._configurar_estilos()
        self._construir_ui()
        self._centrar()
        # Carpeta habitual del Observatorio: así la ventana abre mostrando qué
        # meses hay, en vez de una ruta vacía.
        habitual = Path(r"D:\min noviembre\codigo chips raster\tif temperatura")
        if habitual.is_dir():
            self.var_carpeta.set(str(habitual))
            self.root.after(200, self._escanear)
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
                side=tk.LEFT,
                fill=tk.BOTH,
                expand=True,
            )

    def _fila_ruta(self, parent, variable, comando, texto_boton) -> None:
        fila = ttk.Frame(parent)
        fila.pack(fill=tk.X)
        ttk.Entry(fila, textvariable=variable).pack(
            side=tk.LEFT,
            fill=tk.X,
            expand=True,
            padx=(0, 8),
        )
        ttk.Button(
            fila,
            text=texto_boton,
            command=comando,
        ).pack(side=tk.LEFT)

    def _construir_ui(self) -> None:
        self._franja_tricolor(self.root)
        encabezado = tk.Frame(self.root, bg=BLANCO)
        encabezado.pack(fill=tk.X)
        tk.Frame(encabezado, bg=BORDE, height=1).pack(
            fill=tk.X,
            side=tk.BOTTOM,
        )
        enc = tk.Frame(encabezado, bg=BLANCO, padx=22, pady=12)
        enc.pack(fill=tk.X)
        tk.Label(
            enc,
            text="Temperatura · CHIRTS-ERA5",
            bg=BLANCO,
            fg=AZUL_OSCURO,
            font=("Segoe UI", 14, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            enc,
            text=(
                "Departamento · Municipio · CODIGO SIT híbrido · "
                "Colombia · Observatorio USPL / MADR"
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
                "Elija una sola carpeta base: los .tif se leen de "
                "«rasters_colombia» y las tablas se escriben en «estadisticas». "
                "Los meses que falten se descargan solos. Para una media "
                "climatológica mensual, enero se promedia con todos los eneros "
                "de los años seleccionados, febrero con todos los febreros, y "
                "así sucesivamente."
            ),
            style="Sub.TLabel",
            wraplength=960,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(0, 9))

        cuaderno = ttk.Notebook(cuerpo)
        cuaderno.pack(fill=tk.BOTH, expand=True)
        tab_rasters = ttk.Frame(cuaderno, padding=10)
        tab_salida = ttk.Frame(cuaderno, padding=10)
        cuaderno.add(tab_rasters, text="  GeoTIFF, años y meses  ")
        cuaderno.add(tab_salida, text="  Nivel y salida  ")

        card_carpeta = ttk.LabelFrame(
            tab_rasters,
            text="  Carpeta base de temperatura  ",
            padding=10,
        )
        card_carpeta.pack(fill=tk.X)
        self._fila_ruta(
            card_carpeta,
            self.var_carpeta,
            self._elegir_carpeta,
            "Examinar carpeta…",
        )
        ttk.Label(
            card_carpeta,
            text=(
                "Los GeoTIFF se leen de «rasters_colombia» y los resultados se "
                "escriben en «estadisticas», dentro de esta misma carpeta."
            ),
            style="Sub.TLabel",
            wraplength=900,
        ).pack(anchor="w", pady=(6, 0))
        ttk.Checkbutton(
            card_carpeta,
            text="Descargar automáticamente los meses que falten (CHIRTS-ERA5)",
            variable=self.var_descargar,
        ).pack(anchor="w", pady=(6, 0))
        ttk.Label(
            card_carpeta,
            textvariable=self.var_disponibilidad,
            style="Sub.TLabel",
            wraplength=900,
        ).pack(anchor="w", pady=(6, 0))

        fila_superior = ttk.Frame(tab_rasters)
        fila_superior.pack(fill=tk.X, pady=(10, 0))
        card_variables = ttk.LabelFrame(
            fila_superior,
            text="  Variables  ",
            padding=10,
        )
        card_variables.pack(
            side=tk.LEFT,
            fill=tk.BOTH,
            expand=True,
            padx=(0, 5),
        )
        ttk.Checkbutton(
            card_variables,
            text="Temperatura máxima mensual (Tmax)",
            variable=self.var_tmax,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            card_variables,
            text="Temperatura mínima mensual (Tmin)",
            variable=self.var_tmin,
        ).pack(anchor="w", pady=2)

        card_anios = ttk.LabelFrame(
            fila_superior,
            text="  Años que se usarán  ",
            padding=10,
        )
        card_anios.pack(
            side=tk.LEFT,
            fill=tk.BOTH,
            expand=True,
            padx=(5, 0),
        )
        fila_anios = ttk.Frame(card_anios)
        fila_anios.pack(fill=tk.X)
        ttk.Label(fila_anios, text="Desde:").pack(side=tk.LEFT)
        ttk.Entry(
            fila_anios,
            textvariable=self.var_anio_desde,
            width=8,
        ).pack(side=tk.LEFT, padx=(5, 12))
        ttk.Label(fila_anios, text="Hasta:").pack(side=tk.LEFT)
        ttk.Entry(
            fila_anios,
            textvariable=self.var_anio_hasta,
            width=8,
        ).pack(side=tk.LEFT, padx=(5, 0))
        ttk.Label(
            card_anios,
            text=(
                "En «media mensual», este rango define los años que forman "
                "la climatología."
            ),
            style="Sub.TLabel",
            wraplength=400,
        ).pack(anchor="w", pady=(6, 0))

        card_meses = ttk.LabelFrame(
            tab_rasters,
            text="  Meses  ",
            padding=10,
        )
        card_meses.pack(fill=tk.X, pady=(10, 0))
        acciones_meses = ttk.Frame(card_meses)
        acciones_meses.pack(fill=tk.X, pady=(0, 5))
        for texto, comando in (
            ("Todos", lambda: self._seleccionar_meses(True)),
            ("Ninguno", lambda: self._seleccionar_meses(False)),
            ("Ene–Jun", lambda: self._seleccionar_rango_meses(1, 6)),
            ("Jul–Dic", lambda: self._seleccionar_rango_meses(7, 12)),
        ):
            ttk.Button(
                acciones_meses,
                text=texto,
                command=comando,
            ).pack(side=tk.LEFT, padx=(0, 6))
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

        card_tipo = ttk.LabelFrame(
            tab_rasters,
            text="  Tipo de resultado  ",
            padding=10,
        )
        card_tipo.pack(fill=tk.X, pady=(10, 0))
        ttk.Radiobutton(
            card_tipo,
            text="Conservar cada año y mes como un periodo independiente",
            variable=self.var_tipo,
            value="individual",
        ).pack(anchor="w", pady=2)
        ttk.Radiobutton(
            card_tipo,
            text="Media climatológica mensual (media_AAAA_AAAA_enero)",
            variable=self.var_tipo,
            value="media",
        ).pack(anchor="w", pady=2)
        ttk.Radiobutton(
            card_tipo,
            text="Mediana climatológica mensual (mediana_AAAA_AAAA_enero)",
            variable=self.var_tipo,
            value="mediana",
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            card_tipo,
            text="Guardar además los GeoTIFF de las medias climatológicas",
            variable=self.var_guardar_medias,
        ).pack(anchor="w", pady=(6, 0))
        ttk.Label(
            card_tipo,
            text=(
                "Un solo tipo por corrida. La media usa GeoTIFF temporales "
                "(opcionalmente se guardan). La mediana se calcula sobre los "
                "valores ya extraídos, sin GeoTIFF nuevos."
            ),
            style="Sub.TLabel",
            wraplength=880,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(4, 0))

        card_modo = ttk.LabelFrame(
            tab_salida,
            text="  Ejecución independiente  ",
            padding=10,
        )
        card_modo.pack(fill=tk.X)
        for texto, valor in (
            ("Departamento (33 unidades)", "departamento"),
            ("Municipio (1.121 unidades)", "municipio"),
            (
                "Base CODIGO SIT: punto si hay coordenadas; municipio si faltan",
                "codigo_sit",
            ),
        ):
            ttk.Radiobutton(
                card_modo,
                text=texto,
                variable=self.var_modo,
                value=valor,
            ).pack(anchor="w", pady=3)
        ttk.Label(
            card_modo,
            text=(
                "Puede ejecutar primero departamento, después cambiar a municipio "
                "y finalmente elegir CODIGO SIT, usando los mismos GeoTIFF."
            ),
            style="Sub.TLabel",
            wraplength=900,
        ).pack(anchor="w", pady=(5, 0))

        card_sit = ttk.LabelFrame(
            tab_salida,
            text="  Base Excel/CSV de CODIGO SIT  ",
            padding=10,
        )
        card_sit.pack(fill=tk.X, pady=(10, 0))
        self._fila_ruta(
            card_sit,
            self.var_codigo_sit,
            self._elegir_codigo_sit,
            "Seleccionar base…",
        )
        ttk.Label(
            card_sit,
            text=(
                "Solo es obligatoria en el modo CODIGO SIT. Debe incluir "
                "CODIGO SIT, departamento y municipio; latitud/longitud son "
                "opcionales porque existe el respaldo municipal."
            ),
            style="Sub.TLabel",
            wraplength=900,
        ).pack(anchor="w", pady=(6, 0))
        fila_columnas = ttk.Frame(card_sit)
        fila_columnas.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(fila_columnas, text="Columna departamento:").pack(side=tk.LEFT)
        self.combo_depto = ttk.Combobox(
            fila_columnas,
            textvariable=self.var_col_depto,
            state="readonly",
            width=26,
        )
        self.combo_depto.pack(side=tk.LEFT, padx=(6, 16))
        ttk.Label(fila_columnas, text="Columna municipio:").pack(side=tk.LEFT)
        self.combo_mpio = ttk.Combobox(
            fila_columnas,
            textvariable=self.var_col_mpio,
            state="readonly",
            width=26,
        )
        self.combo_mpio.pack(side=tk.LEFT, padx=(6, 0))
        ttk.Label(
            card_sit,
            text=(
                f"Déjelas en «{DETECCION_AUTOMATICA}» para que el programa "
                "reconozca los encabezados usuales (DEPARTAMENTO, MUNICIPIO, "
                "MPIO_CNMBR…). Úselas si su base los nombra de otra forma."
            ),
            style="Sub.TLabel",
            wraplength=900,
        ).pack(anchor="w", pady=(6, 0))
        self._poblar_columnas([])

        card_formato = ttk.LabelFrame(
            tab_salida,
            text="  Formato de las tablas  ",
            padding=10,
        )
        card_formato.pack(fill=tk.X, pady=(10, 0))
        fila_formato = ttk.Frame(card_formato)
        fila_formato.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(fila_formato, text="CSV/Parquet:").pack(side=tk.LEFT)
        ttk.Radiobutton(
            fila_formato,
            text="Columnas (una columna por periodo)",
            variable=self.var_formato,
            value="columnas",
        ).pack(side=tk.LEFT, padx=(12, 10))
        ttk.Radiobutton(
            fila_formato,
            text="Filas (variable, año, mes, temperatura_c)",
            variable=self.var_formato,
            value="filas",
        ).pack(side=tk.LEFT)

        acciones = ttk.Frame(cuerpo)
        acciones.pack(fill=tk.X, pady=(10, 6))
        self.btn_iniciar = ttk.Button(
            acciones,
            text="Analizar GeoTIFF",
            style="Primary.TButton",
            command=self._iniciar,
        )
        self.btn_iniciar.pack(side=tk.LEFT)
        self.btn_cancelar = ttk.Button(
            acciones,
            text="Cancelar",
            command=self._solicitar_cancelacion,
            state=tk.DISABLED,
        )
        self.btn_cancelar.pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(
            acciones,
            text="Abrir carpeta de salida",
            command=self._abrir_destino,
        ).pack(side=tk.LEFT, padx=(8, 0))

        self.barra = ttk.Progressbar(
            cuerpo,
            style="USPL.Horizontal.TProgressbar",
            mode="determinate",
            maximum=100,
        )
        self.barra.pack(fill=tk.X)
        self.lbl_estado = ttk.Label(
            cuerpo,
            text="Listo.",
            style="Sub.TLabel",
        )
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
            "Seleccione la carpeta base de temperatura, por ejemplo\n"
            "D:\\min noviembre\\codigo chips raster\\tif temperatura"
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

    def _seleccionar_meses(self, valor: bool) -> None:
        for variable in self.vars_meses.values():
            variable.set(valor)

    def _seleccionar_rango_meses(self, desde: int, hasta: int) -> None:
        for indice, (numero, _) in enumerate(MESES, start=1):
            self.vars_meses[numero].set(desde <= indice <= hasta)

    def _elegir_carpeta(self) -> None:
        ruta = filedialog.askdirectory(
            title="Carpeta base de temperatura (contiene rasters_colombia)"
        )
        if ruta:
            self.var_carpeta.set(ruta)
            self._escanear()

    def _escanear(self) -> None:
        base = self.var_carpeta.get().strip()
        if not base:
            return
        carpeta_rasters, _ = rutas_de_base(base)
        try:
            self.catalogo = buscar_rasters(carpeta_rasters)
        except Exception as exc:
            self.catalogo = []
            self.var_disponibilidad.set(str(exc))
            messagebox.showerror("GeoTIFF", str(exc))
            return
        if not self.catalogo:
            self.var_disponibilidad.set(
                "La carpeta aún no tiene GeoTIFF Tmax/Tmin. Con la descarga "
                "automática activada, se bajarán los años y meses que indique."
            )
            return
        anios = sorted({raster.anio for raster in self.catalogo})
        variables = sorted({raster.variable.upper() for raster in self.catalogo})
        meses = sorted({raster.mes for raster in self.catalogo})
        self.var_anio_desde.set(str(min(anios)))
        self.var_anio_hasta.set(str(max(anios)))
        self.var_disponibilidad.set(
            f"{len(self.catalogo)} GeoTIFF · {', '.join(variables)} · "
            f"años {min(anios)}–{max(anios)} · "
            f"meses {', '.join(meses)}"
        )

    def _poblar_columnas(self, columnas: list[str]) -> None:
        """Llena los desplegables y preselecciona lo que detectaría el motor."""
        sugerencias: dict[str, str | None] = {"depto": None, "mpio": None}
        if columnas:
            try:
                from precipitacion_chirps import (
                    CANDIDATOS_DEPTO,
                    CANDIDATOS_MPIO,
                )
            except Exception:
                CANDIDATOS_DEPTO, CANDIDATOS_MPIO = [], []
            for clave, candidatos in (
                ("depto", CANDIDATOS_DEPTO),
                ("mpio", CANDIDATOS_MPIO),
            ):
                sugerencias[clave] = next(
                    (
                        columna
                        for candidato in candidatos
                        for columna in columnas
                        if columna.lower() == candidato.lower()
                    ),
                    None,
                )
        valores = [DETECCION_AUTOMATICA, *columnas]
        for combo, variable, clave in (
            (self.combo_depto, self.var_col_depto, "depto"),
            (self.combo_mpio, self.var_col_mpio, "mpio"),
        ):
            combo.configure(values=valores)
            variable.set(sugerencias[clave] or DETECCION_AUTOMATICA)

    def _elegir_codigo_sit(self) -> None:
        ruta = filedialog.askopenfilename(
            title="Base de CODIGO SIT",
            filetypes=[
                ("Excel o CSV", "*.xlsx *.xlsm *.xls *.csv"),
                ("Todos", "*.*"),
            ],
        )
        if not ruta:
            return
        self.var_codigo_sit.set(ruta)
        self.var_modo.set("codigo_sit")
        try:
            columnas = leer_encabezados(Path(ruta))
        except Exception as exc:
            self._poblar_columnas([])
            self._log(
                f"No se pudieron leer los encabezados de la base ({exc}).\n"
                "Se usará la detección automática de departamento y municipio."
            )
            return
        self._poblar_columnas(columnas)
        self._log(
            f"Base CODIGO SIT con {len(columnas)} columnas · "
            f"departamento: {self.var_col_depto.get()} · "
            f"municipio: {self.var_col_mpio.get()}"
        )

    def _abrir_destino(self) -> None:
        base = self.var_carpeta.get().strip()
        if not base:
            messagebox.showwarning(
                "Salida", "Seleccione primero la carpeta base."
            )
            return
        _, destino = rutas_de_base(base)
        destino.mkdir(parents=True, exist_ok=True)
        os.startfile(destino)  # noqa: S606

    def _log(self, mensaje: str) -> None:
        self.log_box.insert(
            tk.END,
            mensaje + ("" if mensaje.endswith("\n") else "\n"),
        )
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
                    correcto, resultado = dato
                    if correcto:
                        self.barra["value"] = 100
                        self.lbl_estado.configure(text="Proceso completado.")
                        salidas = resultado["salidas"]
                        texto = "\n".join(
                            f"{nombre.upper()}: {ruta}"
                            for nombre, ruta in salidas.items()
                        )
                        messagebox.showinfo(
                            "Análisis de temperatura",
                            f"Proceso completado.\n\n{texto}",
                        )
                    else:
                        self.lbl_estado.configure(text="Proceso con error.")
                        messagebox.showerror(
                            "Análisis de temperatura",
                            str(resultado),
                        )
        except queue.Empty:
            pass
        self.root.after(120, self._procesar_cola)

    @staticmethod
    def _columna_elegida(variable: tk.StringVar) -> str | None:
        texto = variable.get().strip()
        if not texto or texto == DETECCION_AUTOMATICA:
            return None
        return texto

    @staticmethod
    def _parse_anio(texto: str) -> int | None:
        texto = texto.strip()
        if not texto.isdigit():
            return None
        return int(texto)

    def _iniciar(self) -> None:
        if self._ejecutando:
            return
        carpeta = Path(self.var_carpeta.get().strip())
        if not carpeta.is_dir():
            messagebox.showwarning(
                "Carpeta", "Seleccione una carpeta base válida."
            )
            return
        descargar = self.var_descargar.get()
        carpeta_rasters, _ = rutas_de_base(carpeta)
        try:
            catalogo = buscar_rasters(carpeta_rasters)
        except Exception as exc:
            messagebox.showerror("GeoTIFF", str(exc))
            return
        if not catalogo and not descargar:
            messagebox.showwarning(
                "GeoTIFF",
                "La carpeta no contiene GeoTIFF Tmax/Tmin reconocibles.\n"
                "Active la descarga automática o elija otra carpeta.",
            )
            return
        desde = self._parse_anio(self.var_anio_desde.get())
        hasta = self._parse_anio(self.var_anio_hasta.get())
        if desde is None or hasta is None:
            messagebox.showwarning("Años", "Ingrese años válidos.")
            return
        if desde > hasta:
            desde, hasta = hasta, desde
        variables = set()
        if self.var_tmax.get():
            variables.add("tmax")
        if self.var_tmin.get():
            variables.add("tmin")
        if not variables:
            messagebox.showwarning(
                "Variables", "Seleccione Tmax, Tmin o ambas."
            )
            return
        meses = {
            mes for mes, variable in self.vars_meses.items() if variable.get()
        }
        if not meses:
            messagebox.showwarning("Meses", "Seleccione al menos un mes.")
            return
        modo = self.var_modo.get()
        ruta_sit = None
        col_depto = None
        col_mpio = None
        if modo == "codigo_sit":
            ruta_sit = Path(self.var_codigo_sit.get().strip())
            if not ruta_sit.is_file():
                messagebox.showwarning(
                    "CODIGO SIT",
                    "Seleccione la base Excel/CSV de CODIGO SIT.",
                )
                return
            col_depto = self._columna_elegida(self.var_col_depto)
            col_mpio = self._columna_elegida(self.var_col_mpio)

        seleccionados = filtrar_rasters(
            catalogo,
            variables,
            desde,
            hasta,
            meses,
        )
        pedidos = len(variables) * (hasta - desde + 1) * len(meses)
        faltan = pedidos - len(seleccionados)
        if not seleccionados and not descargar:
            messagebox.showwarning(
                "Selección",
                "No hay GeoTIFF para las variables, años y meses elegidos.",
            )
            return
        if faltan > 0:
            if not descargar:
                if not messagebox.askyesno(
                    "Meses faltantes",
                    f"Faltan {faltan} de {pedidos} mes(es) en la carpeta y la "
                    "descarga automática está desactivada.\n\n"
                    "¿Analizar solo con lo que hay?",
                ):
                    return
            elif not messagebox.askyesno(
                "Descarga necesaria",
                f"Faltan {faltan} de {pedidos} mes(es) en la carpeta.\n\n"
                "Se descargarán de CHIRTS-ERA5 antes de analizar. Requiere "
                "conexión a internet y puede tardar.\n\n¿Continuar?",
            ):
                return
        tipo_ui = climatologia.normalizar_tipo_resultado(self.var_tipo.get())
        productos_estimados = (
            max(len(seleccionados), pedidos if descargar else 0)
            if tipo_ui in {
                climatologia.TIPO_INDIVIDUAL,
                climatologia.TIPO_MEDIANA,
            }
            else len(variables) * len(meses)
        )
        if productos_estimados >= 120 and not messagebox.askyesno(
            "Análisis histórico",
            f"Se procesarán aproximadamente {productos_estimados} productos "
            f"para {modo}. Puede tardar bastante tiempo.\n\n¿Continuar?",
        ):
            return

        self._ejecutando = True
        self._cancelar = False
        self.btn_iniciar.configure(state=tk.DISABLED)
        self.btn_cancelar.configure(state=tk.NORMAL)
        self.barra["value"] = 0
        self.log_box.delete("1.0", tk.END)
        self.lbl_estado.configure(text="Preparando…")

        args = {
            "carpeta_base": carpeta,
            "descargar_faltantes": descargar,
            "variables": variables,
            "anio_desde": desde,
            "anio_hasta": hasta,
            "meses": meses,
            "tipo_resultado": self.var_tipo.get(),
            "guardar_medias_geotiff": self.var_guardar_medias.get(),
            "modo": modo,
            "formato": self.var_formato.get(),
            "ruta_codigo_sit": ruta_sit,
            "col_depto": col_depto,
            "col_mpio": col_mpio,
        }

        def trabajador() -> None:
            def log(mensaje: str) -> None:
                self.cola.put(("log", mensaje))

            def progreso(porcentaje: int, texto: str) -> None:
                self.cola.put(("progreso", (porcentaje, texto)))

            try:
                resultado = procesar_temperatura_existente(
                    **args,
                    cancelado=lambda: self._cancelar,
                    log=log,
                    progreso=progreso,
                )
                self.cola.put(("fin", (True, resultado)))
            except Exception as exc:
                log("ERROR:\n" + traceback.format_exc())
                self.cola.put(("fin", (False, str(exc))))

        threading.Thread(target=trabajador, daemon=True).start()

    def _solicitar_cancelacion(self) -> None:
        if self._ejecutando:
            self._cancelar = True
            self.lbl_estado.configure(text="Cancelando…")

    def _al_cerrar(self) -> None:
        if self._ejecutando:
            if not messagebox.askyesno(
                "Proceso en curso",
                "Hay un análisis en curso. ¿Cerrar de todas formas?",
            ):
                return
            self._cancelar = True
        self.root.destroy()

    def ejecutar(self) -> None:
        self.root.mainloop()


def main() -> int:
    VentanaAnalisisTemperatura().ejecutar()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
