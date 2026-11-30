# -*- coding: utf-8 -*-
"""Cruza los puntos del censo con un solo predio de la base catastral.

Cada punto cae en un polígono. Si varios polígonos lo cubren, se queda el de
menor área de terreno. Un predio catastral puede contener varios puntos.
CODIGO_SIT y el código catastral salen siempre.

Uso:
    python cruce_catastro.py --esquema --puntos RUTA --catastro RUTA
    python cruce_catastro.py --puntos RUTA --catastro RUTA --salida CARPETA --formato parquet
"""

from __future__ import annotations

import argparse
import json
import traceback
from datetime import datetime
from pathlib import Path

import polars as pl

CATASTRO_DEFECTO = (
    r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural"
    r"\Mayra Personal\Ministerio de Agricultura\BASE CATASTRAL"
    r"\BASE COLOMBIA COMPLETO\BASE_CATASTRAL_COLOMBIA_UNIDA.gpkg"
)
CAPA_DEFECTO = "base_catastral_colombia"

COLUMNAS_PUNTOS_DEFECTO = [
    "CODIGO_SIT",
    "LATITUD",
    "LONGITUD",
    "CICLO_GEOREFERENCIA",
    "DEPARTAMENTO",
    "MUNICIPIO",
    "VEREDA",
]
COLUMNAS_CATASTRO_DEFECTO = [
    "codigo",
    "numero_predial",
    "departamento",
    "municipio",
    "area_terreno",
    "nombre_gestor",
]
_DECISION = ("codigo", "numero_predial", "area_terreno", "area_digital_gestor", "tipo_derecho")
_FORMATOS = {"xlsx", "csv", "parquet", "shp", "geojson", "kml", "gpkg"}
_EXTENSIONES = {
    "xlsx": ".xlsx",
    "csv": ".csv",
    "parquet": ".parquet",
    "shp": ".shp",
    "geojson": ".geojson",
    "kml": ".kml",
    "gpkg": ".gpkg",
}
_TAMANO_METROS = 20_000.0
_TAMANO_GRADOS = 0.25


class ErrorCruce(Exception):
    """El archivo o las opciones no permiten armar el cruce."""


def _informar(texto: str, porcentaje: int | None = None) -> None:
    print(texto, flush=True)
    if porcentaje is not None:
        print(f"@@progreso {int(porcentaje)} {texto}", flush=True)


def _partir(texto: str | None) -> list[str]:
    if not texto or not texto.strip():
        return []
    vistos: list[str] = []
    ya: set[str] = set()
    for parte in texto.split(","):
        nombre = parte.strip()
        if nombre and nombre not in ya:
            ya.add(nombre)
            vistos.append(nombre)
    return vistos


def _columna(nombres: list[str], candidatos: list[str]) -> str | None:
    por_mayus = {nombre.upper(): nombre for nombre in nombres}
    for candidato in candidatos:
        if candidato in nombres:
            return candidato
        if candidato.upper() in por_mayus:
            return por_mayus[candidato.upper()]
    return None


def _columna_sit(nombres: list[str]) -> str | None:
    directa = _columna(nombres, ["CODIGO_SIT", "CODIGO SIT"])
    if directa:
        return directa
    for nombre in nombres:
        if "CODIGO_SIT" in nombre.upper().replace(" ", "_"):
            return nombre
    return None


def _como_texto(serie: pl.Series) -> pl.Series:
    if serie.dtype in (pl.Float32, pl.Float64):
        return serie.round(0).cast(pl.Int64, strict=False).cast(pl.Utf8)
    return serie.cast(pl.Utf8, strict=False).str.strip_chars()


def _capa_poligonal(ruta: Path, capa: str | None) -> str:
    import pyogrio

    capas = pyogrio.list_layers(ruta)
    if len(capas) == 0:
        raise ErrorCruce(f"El archivo no tiene capas:\n{ruta}")
    nombres = [str(fila[0]) for fila in capas]
    if capa:
        if capa not in nombres:
            raise ErrorCruce(
                f"La capa {capa} no está en el catastro. Capas: {', '.join(nombres)}."
            )
        return capa
    for nombre, tipo in capas:
        if "polygon" in str(tipo).lower():
            return str(nombre)
    return nombres[0]


def _leer_tabla_puntos(ruta: Path, columnas: list[str] | None = None) -> tuple[pl.DataFrame, object | None]:
    """Devuelve la tabla y, si el archivo ya es espacial, su GeoDataFrame."""
    sufijo = ruta.suffix.lower()
    if sufijo == ".parquet":
        if columnas:
            esquema = pl.read_parquet_schema(ruta)
            pedidas = [nombre for nombre in columnas if nombre in esquema]
            if pedidas:
                return pl.read_parquet(ruta, columns=pedidas), None
        return pl.read_parquet(ruta), None
    if sufijo == ".csv":
        muestra = ruta.read_text(encoding="utf-8-sig", errors="replace")[:4000]
        primera = muestra.splitlines()[0] if muestra else ""
        separador = ";" if primera.count(";") >= primera.count(",") else ","
        return (
            pl.read_csv(
                ruta,
                separator=separador,
                decimal_comma=separador == ";",
                infer_schema_length=5000,
            ),
            None,
        )
    if sufijo in {".xlsx", ".xlsm", ".xls"}:
        return pl.read_excel(ruta), None
    if sufijo in {".gpkg", ".shp", ".geojson", ".json", ".kml"}:
        import geopandas as gpd

        capa = gpd.read_file(ruta)
        atributos = capa.drop(columns="geometry")
        tabla = pl.from_pandas(atributos)
        return tabla, capa
    raise ErrorCruce(
        "Los puntos deben ser parquet, Excel, CSV, shapefile, GeoJSON, KML o geopaquete."
    )


def _coordenadas_de_tabla(tabla: pl.DataFrame) -> tuple[str | None, str | None]:
    latitud = _columna(tabla.columns, ["LATITUD", "LAT", "Y"])
    longitud = _columna(tabla.columns, ["LONGITUD", "LON", "LONG", "X"])
    return latitud, longitud


def esquema_fuentes(ruta_puntos: Path, ruta_catastro: Path, capa: str | None = None) -> dict:
    if not ruta_puntos.is_file():
        raise ErrorCruce(f"No se encontró el archivo de puntos:\n{ruta_puntos}")
    if not ruta_catastro.is_file():
        raise ErrorCruce(f"No se encontró la base catastral:\n{ruta_catastro}")
    import pyogrio

    if ruta_puntos.suffix.lower() == ".parquet":
        nombres = list(pl.read_parquet_schema(ruta_puntos))
        filas = int(pl.scan_parquet(ruta_puntos).select(pl.len()).collect().item())
        espacial = None
        latitud = _columna(nombres, ["LATITUD", "LAT", "Y"])
        longitud = _columna(nombres, ["LONGITUD", "LON", "LONG", "X"])
    else:
        tabla, espacial = _leer_tabla_puntos(ruta_puntos)
        nombres = tabla.columns
        filas = tabla.height
        latitud, longitud = _coordenadas_de_tabla(tabla)
    sit = _columna_sit(nombres)
    if sit is None:
        raise ErrorCruce("El archivo de puntos no tiene la columna CODIGO_SIT.")
    nombre_capa = _capa_poligonal(ruta_catastro, capa)
    info = pyogrio.read_info(ruta_catastro, layer=nombre_capa)
    campos = [str(campo) for campo in info["fields"]]
    columnas_puntos = []
    for nombre in nombres:
        if str(nombre).startswith("_"):
            continue
        columnas_puntos.append(
            {"nombre": nombre, "defecto": nombre in COLUMNAS_PUNTOS_DEFECTO or nombre == sit}
        )
    columnas_catastro = [
        {"nombre": nombre, "defecto": nombre in COLUMNAS_CATASTRO_DEFECTO}
        for nombre in campos
    ]
    return {
        "filas_puntos": filas,
        "columnas_puntos": columnas_puntos,
        "columnas_catastro": columnas_catastro,
        "capa": nombre_capa,
        "crs_catastro": str(info.get("crs") or ""),
        "tiene_geometria": espacial is not None,
        "latitud": latitud,
        "longitud": longitud,
        "codigo_sit": sit,
    }


def _puntos_proyectados(tabla: pl.DataFrame, espacial, crs_destino):
    """GeoDataFrame con los puntos válidos, en el CRS del catastro, y columnas _id, _lat, _lon."""
    import geopandas as gpd
    from shapely import force_2d
    from shapely.geometry import Point

    tabla = tabla.with_row_index("_id")
    latitud, longitud = _coordenadas_de_tabla(tabla)
    if espacial is not None:
        capa = espacial.copy()
        capa["_id"] = range(len(capa))
        if capa.crs is None:
            raise ErrorCruce("La capa de puntos no tiene sistema de coordenadas.")
        geometria = force_2d(capa.geometry.array)
        capa = capa.set_geometry(gpd.GeoSeries(geometria, index=capa.index, crs=capa.crs))
        validos = capa.geometry.notna() & ~capa.geometry.is_empty
        capa = capa.loc[validos]
        geograficos = capa.to_crs(4326)
        lats = geograficos.geometry.y
        lons = geograficos.geometry.x
        capa = capa.to_crs(crs_destino)
        return tabla, capa[["_id", "geometry"]], lats, lons

    if latitud is None or longitud is None:
        raise ErrorCruce(
            "Los puntos no tienen geometría ni columnas de latitud y longitud."
        )
    lat = tabla[latitud].cast(pl.Float64, strict=False)
    lon = tabla[longitud].cast(pl.Float64, strict=False)
    validos = (
        lat.is_not_null()
        & lon.is_not_null()
        & lat.is_finite()
        & lon.is_finite()
        & (lat != 0)
        & (lon != 0)
    )
    utiles = tabla.filter(validos).select("_id", latitud, longitud)
    if utiles.is_empty():
        vacio = gpd.GeoDataFrame({"_id": []}, geometry=[], crs=crs_destino)
        return tabla, vacio, [], []
    puntos = gpd.GeoDataFrame(
        {"_id": utiles["_id"].to_list()},
        geometry=[
            Point(xy)
            for xy in zip(utiles[longitud].to_list(), utiles[latitud].to_list(), strict=True)
        ],
        crs="EPSG:4326",
    )
    return tabla, puntos.to_crs(crs_destino), utiles[latitud].to_list(), utiles[longitud].to_list()


def _tamano_celda(crs) -> float:
    if crs is not None and getattr(crs, "is_geographic", False):
        return _TAMANO_GRADOS
    return _TAMANO_METROS


def _clave_area(tabla):
    import numpy as np
    import pandas as pd

    terreno = (
        pd.to_numeric(tabla["area_terreno"], errors="coerce")
        if "area_terreno" in tabla.columns
        else pd.Series(np.nan, index=tabla.index)
    )
    digital = (
        pd.to_numeric(tabla["area_digital_gestor"], errors="coerce")
        if "area_digital_gestor" in tabla.columns
        else pd.Series(np.nan, index=tabla.index)
    )
    geom = tabla["_area_m2"] if "_area_m2" in tabla.columns else pd.Series(np.nan, index=tabla.index)
    clave = terreno.where(terreno > 0)
    clave = clave.fillna(digital.where(digital > 0))
    return clave.fillna(geom).fillna(np.inf)


def _elegir_poligonos(unidos):
    """Una fila por punto. Si hay varios códigos, gana el de menor área."""
    import numpy as np
    import pandas as pd

    vacio = pd.DataFrame(columns=["_id", "codigo_catastral", "NOTA_CRUCE"])
    if unidos.empty:
        return vacio
    trabajo = unidos.copy()
    if "codigo" not in trabajo.columns:
        trabajo["codigo"] = pd.NA
    codigo = trabajo["codigo"].astype("string").str.strip()
    codigo = codigo.mask(codigo.str.lower().isin(["", "none", "nan", "<na>", "null"]))
    trabajo["_codigo"] = codigo
    cuantos = trabajo.groupby("_id")["_codigo"].nunique(dropna=True)
    trabajo = trabajo[trabajo["_codigo"].notna()].copy()
    if trabajo.empty:
        return vacio
    trabajo["_clave_area"] = _clave_area(trabajo)
    trabajo = trabajo.sort_values(["_id", "_clave_area", "_codigo"], kind="mergesort")
    minimo = trabajo.groupby("_id", sort=False)["_clave_area"].idxmin()
    elegido = trabajo.loc[minimo, ["_id", "_codigo"]].rename(columns={"_codigo": "_codigo_elegido"})
    trabajo = trabajo.merge(elegido, on="_id", how="inner")
    trabajo = trabajo[trabajo["_codigo"] == trabajo["_codigo_elegido"]]
    if "tipo_derecho" in trabajo.columns:
        dominio = trabajo["tipo_derecho"].astype("string").str.upper().str.contains("DOMINIO", na=False)
        trabajo = trabajo.assign(_dominio=dominio)
        trabajo = trabajo.sort_values(
            ["_id", "_dominio", "_clave_area"], ascending=[True, False, True], kind="mergesort"
        )
    else:
        trabajo = trabajo.sort_values(["_id", "_clave_area"], kind="mergesort")
    ganador = trabajo.groupby("_id", sort=False).head(1).copy()
    ganador["codigo_catastral"] = ganador["_codigo"].astype("string")
    ganador["N_CODIGOS"] = ganador["_id"].map(cuantos).fillna(0).astype(int)
    ganador["NOTA_CRUCE"] = np.where(
        ganador["N_CODIGOS"] <= 1,
        "un poligono",
        "se eligio el de menor area entre " + ganador["N_CODIGOS"].astype(str) + " poligonos",
    )
    return ganador


def _leer_bloque(
    ruta: Path,
    capa: str,
    bbox: tuple[float, float, float, float],
    columnas: list[str],
    crs,
    campos: list[str],
):
    import geopandas as gpd
    import pyogrio
    from shapely import force_2d, is_valid, make_valid

    disponibles = set(campos)
    pedidas = []
    for nombre in ["codigo", *columnas, *_DECISION]:
        if nombre not in pedidas and nombre in disponibles:
            pedidas.append(nombre)
    kwargs: dict = {"layer": capa, "bbox": bbox}
    if pedidas:
        kwargs["columns"] = pedidas
    poligonos = pyogrio.read_dataframe(ruta, **kwargs)
    if poligonos.empty:
        return poligonos
    if poligonos.crs is None:
        poligonos = poligonos.set_crs(crs)
    if "codigo" not in poligonos.columns and "numero_predial" in poligonos.columns:
        poligonos["codigo"] = poligonos["numero_predial"]
    geometria = force_2d(poligonos.geometry.to_numpy())
    if not bool(is_valid(geometria).all()):
        geometria = make_valid(geometria)
    poligonos = poligonos.set_geometry(
        gpd.GeoSeries(list(geometria), index=poligonos.index, crs=poligonos.crs)
    )
    poligonos = poligonos.loc[~poligonos.geometry.is_empty].copy()
    import warnings

    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Geometry is in a geographic CRS")
        poligonos["_area_m2"] = poligonos.geometry.area
    return poligonos


def _cruzar_bloques(puntos, ruta: Path, capa: str, columnas: list[str], campos: list[str]) -> object:
    import pandas as pd

    if puntos.empty:
        return pd.DataFrame(columns=["_id", "codigo_catastral", "NOTA_CRUCE"])
    tamano = _tamano_celda(puntos.crs)
    geografico = puntos.crs is not None and getattr(puntos.crs, "is_geographic", False)
    relleno = 1e-6 if geografico else 1.0
    trabajo = puntos.copy()
    trabajo["_gx"] = (trabajo.geometry.x // tamano).astype(int)
    trabajo["_gy"] = (trabajo.geometry.y // tamano).astype(int)
    grupos = list(trabajo.groupby(["_gx", "_gy"], sort=False))
    partes = []
    total = max(len(grupos), 1)
    for indice, (_llave, grupo) in enumerate(grupos, start=1):
        minimo_x, minimo_y, maximo_x, maximo_y = grupo.total_bounds
        bbox = (
            float(minimo_x) - relleno,
            float(minimo_y) - relleno,
            float(maximo_x) + relleno,
            float(maximo_y) + relleno,
        )
        _informar(f"Cruzando bloque {indice} de {total}…", 20 + int(65 * indice / total))
        poligonos = _leer_bloque(ruta, capa, bbox, columnas, puntos.crs, campos)
        if poligonos.empty:
            continue
        consulta = grupo.set_index("_id")[["geometry"]]
        unidos = consulta.sjoin(poligonos, how="inner", predicate="intersects")
        if unidos.empty:
            continue
        unidos = unidos.reset_index()
        partes.append(_elegir_poligonos(unidos))
    if not partes:
        return pd.DataFrame(columns=["_id", "codigo_catastral", "NOTA_CRUCE"])
    return pd.concat(partes, ignore_index=True)


def _renombrar_catastro(nombres: list[str], ocupados: set[str]) -> list[tuple[str, str]]:
    pares = []
    usados = set(ocupados)
    for nombre in nombres:
        if nombre == "codigo":
            continue
        destino = nombre
        if destino in usados:
            destino = f"{nombre}__catastro"
            consecutivo = 2
            while destino in usados:
                destino = f"{nombre}__catastro_{consecutivo}"
                consecutivo += 1
        usados.add(destino)
        pares.append((nombre, destino))
    return pares


def _destino(salida: Path, formato: str, momento: datetime) -> Path:
    if salida.suffix.lower() in {extension.lower() for extension in _EXTENSIONES.values()} and not salida.is_dir():
        salida.parent.mkdir(parents=True, exist_ok=True)
        return salida
    salida.mkdir(parents=True, exist_ok=True)
    return salida / f"cruce_catastro_{momento:%Y%m%d_%H%M%S}{_EXTENSIONES[formato]}"


def _cuenta(cantidad: int, cero: str, uno: str, muchos: str) -> str:
    if cantidad == 0:
        return cero
    if cantidad == 1:
        return uno
    return muchos.format(n=cantidad)


def _texto_resultado(con_predio: int, solapes: int, sin_predio: int, sin_coordenada: int) -> str:
    return " ".join(
        (
            _cuenta(
                con_predio,
                "Ningún punto cayó en un predio catastral.",
                "1 punto cayó en un predio catastral.",
                "{n} puntos cayeron en un predio catastral.",
            ),
            _cuenta(
                solapes,
                "Ningún punto estaba cubierto por más de un polígono.",
                "1 estaba cubierto por más de un polígono y se quedó el de menor área.",
                "{n} estaban cubiertos por más de un polígono y se quedó el de menor área.",
            ),
            _cuenta(
                sin_predio,
                "Ningún punto quedó por fuera de los polígonos.",
                "1 no cayó en ningún polígono.",
                "{n} no cayeron en ningún polígono.",
            ),
            _cuenta(
                sin_coordenada,
                "Todos tenían coordenada.",
                "1 no tenía coordenada.",
                "{n} no tenían coordenada.",
            ),
        )
    )


def cruzar(
    ruta_puntos: Path,
    ruta_catastro: Path,
    columnas_puntos: list[str] | None = None,
    columnas_catastro: list[str] | None = None,
    salida: Path | None = None,
    formato: str = "parquet",
    capa: str | None = None,
    momento: datetime | None = None,
) -> dict:
    momento = momento or datetime.now()
    formato = formato.lower().strip()
    if formato not in _FORMATOS:
        raise ErrorCruce("El formato debe ser xlsx, csv, parquet, shp, geojson, kml o gpkg.")
    if salida is None:
        raise ErrorCruce("Falta la ruta de salida.")
    if not ruta_puntos.is_file():
        raise ErrorCruce(f"No se encontró el archivo de puntos:\n{ruta_puntos}")
    if not ruta_catastro.is_file():
        raise ErrorCruce(f"No se encontró la base catastral:\n{ruta_catastro}")

    _informar("Leyendo los puntos…", 5)
    nombre_capa = _capa_poligonal(ruta_catastro, capa)
    import pyogrio

    info = pyogrio.read_info(ruta_catastro, layer=nombre_capa)
    crs = info.get("crs")
    if crs is None:
        raise ErrorCruce("La base catastral no tiene sistema de coordenadas.")
    campos = [str(campo) for campo in info["fields"]]
    if "codigo" not in campos and "numero_predial" not in campos:
        raise ErrorCruce("La base catastral no tiene codigo ni numero_predial.")

    if ruta_puntos.suffix.lower() == ".parquet":
        nombres = list(pl.read_parquet_schema(ruta_puntos))
        espacial = None
    else:
        tabla, espacial = _leer_tabla_puntos(ruta_puntos)
        nombres = tabla.columns
    sit = _columna_sit(nombres)
    if sit is None:
        raise ErrorCruce("El archivo de puntos no tiene la columna CODIGO_SIT.")
    latitud, longitud = _coordenadas_de_tabla(pl.DataFrame({nombre: [] for nombre in nombres}))
    pedidas_puntos = _partir(",".join(columnas_puntos or [])) or [
        nombre for nombre in COLUMNAS_PUNTOS_DEFECTO if nombre in nombres or nombre == sit
    ]
    if sit not in pedidas_puntos:
        pedidas_puntos.insert(0, sit)
    pedidas_puntos = [nombre for nombre in pedidas_puntos if nombre in nombres]
    if ruta_puntos.suffix.lower() == ".parquet":
        necesarias = []
        for nombre in [sit, latitud, longitud, *pedidas_puntos]:
            if nombre and nombre in nombres and nombre not in necesarias:
                necesarias.append(nombre)
        tabla, espacial = _leer_tabla_puntos(ruta_puntos, necesarias)
    pedidas_catastro = _partir(",".join(columnas_catastro or [])) or [
        nombre for nombre in COLUMNAS_CATASTRO_DEFECTO if nombre in campos
    ]
    pedidas_catastro = [nombre for nombre in pedidas_catastro if nombre in campos]
    if "codigo" in campos and "codigo" not in pedidas_catastro:
        pedidas_catastro.insert(0, "codigo")

    _informar("Preparando las coordenadas…", 12)
    tabla, puntos, lats, lons = _puntos_proyectados(tabla, espacial, crs)
    tabla = tabla.with_columns(
        pl.col("_id").cast(pl.Int64),
        _como_texto(tabla[sit]).alias("CODIGO_SIT"),
        pl.Series("_lat", [None] * tabla.height, dtype=pl.Float64),
        pl.Series("_lon", [None] * tabla.height, dtype=pl.Float64),
    )
    if len(puntos):
        if "_id" not in puntos.columns:
            puntos = puntos.reset_index().rename(columns={"index": "_id"})
        ids = [int(valor) for valor in puntos["_id"].to_list()]
        pares_lat = {identificador: float(valor) for identificador, valor in zip(ids, list(lats), strict=True)}
        pares_lon = {identificador: float(valor) for identificador, valor in zip(ids, list(lons), strict=True)}
        tabla = tabla.with_columns(
            pl.col("_id").replace_strict(pares_lat, default=None, return_dtype=pl.Float64).alias("_lat"),
            pl.col("_id").replace_strict(pares_lon, default=None, return_dtype=pl.Float64).alias("_lon"),
        )

    _informar(
        "Buscando predios catastrales para "
        + ("1 punto" if len(puntos) == 1 else f"{len(puntos)} puntos")
        + "…",
        18,
    )
    crudo = _cruzar_bloques(puntos, ruta_catastro, nombre_capa, pedidas_catastro, campos)

    ocupados = {"CODIGO_SIT", "codigo_catastral", "NOTA_CRUCE", *pedidas_puntos}
    renombres = _renombrar_catastro(pedidas_catastro, ocupados)
    if not crudo.empty:
        crudo = crudo.rename(columns={origen: destino for origen, destino in renombres if origen in crudo.columns})
        quedarse = ["_id", "codigo_catastral", "NOTA_CRUCE"]
        quedarse.extend(destino for _origen, destino in renombres if destino in crudo.columns)
        crudo = crudo[quedarse]
        cruce = pl.from_pandas(crudo).with_columns(pl.col("_id").cast(pl.Int64))
        for nombre in cruce.columns:
            if cruce[nombre].dtype == pl.Object:
                cruce = cruce.with_columns(pl.col(nombre).cast(pl.Utf8, strict=False))
    else:
        cruce = pl.DataFrame(
            {
                "_id": pl.Series([], dtype=pl.Int64),
                "codigo_catastral": pl.Series([], dtype=pl.Utf8),
                "NOTA_CRUCE": pl.Series([], dtype=pl.Utf8),
            }
        )

    _informar("Armando la tabla…", 88)
    punto_cols = [nombre for nombre in pedidas_puntos if nombre != sit and nombre in tabla.columns]
    base = tabla.select(["_id", "CODIGO_SIT", *punto_cols, "_lat", "_lon"])
    base = base.join(cruce, on="_id", how="left")
    base = base.with_columns(
        pl.when(pl.col("_lat").is_null() | pl.col("_lon").is_null())
        .then(pl.lit("sin coordenada"))
        .otherwise(pl.col("NOTA_CRUCE").fill_null("sin poligono"))
        .alias("NOTA_CRUCE"),
        pl.col("codigo_catastral").cast(pl.Utf8, strict=False),
    )
    finales = ["CODIGO_SIT", "codigo_catastral", "NOTA_CRUCE", *punto_cols]
    finales.extend(destino for _origen, destino in renombres if destino in base.columns)
    if formato in {"shp", "geojson", "kml", "gpkg"}:
        if "LATITUD" not in finales:
            base = base.with_columns(pl.col("_lat").alias("LATITUD"), pl.col("_lon").alias("LONGITUD"))
            finales.extend(["LATITUD", "LONGITUD"])
        elif "LONGITUD" not in finales:
            base = base.with_columns(pl.col("_lon").alias("LONGITUD"))
            finales.append("LONGITUD")
    columnas_salida = [nombre for nombre in finales if nombre in base.columns]
    marco = base.select(["_id", *columnas_salida]).sort("_id").drop("_id")

    sin_coordenada = marco.filter(pl.col("NOTA_CRUCE") == "sin coordenada").height
    sin_predio = marco.filter(pl.col("NOTA_CRUCE") == "sin poligono").height
    solapes = marco.filter(pl.col("NOTA_CRUCE").str.starts_with("se eligio")).height
    con_predio = marco.height - sin_coordenada - sin_predio
    aviso = _texto_resultado(con_predio, solapes, sin_predio, sin_coordenada)
    _informar(aviso)

    from georreferenciacion_censo import escribir_padron

    destino = _destino(salida, formato, momento)
    _informar(
        "Escribiendo " + ("1 fila" if marco.height == 1 else f"{marco.height} filas") + "…",
        94,
    )
    archivos, aviso_archivo, escritos = escribir_padron(marco, destino, formato)
    aviso = " ".join(parte for parte in (aviso, aviso_archivo) if parte)
    resultado = {
        "filas": escritos,
        "columnas": marco.columns,
        "archivos": [str(ruta) for ruta in archivos],
        "aviso": aviso,
        "con_predio": con_predio,
        "sin_predio": sin_predio,
        "solapes": solapes,
        "sin_coordenada": sin_coordenada,
    }
    print("@@resultado " + json.dumps(resultado, ensure_ascii=False), flush=True)
    _informar(
        "Listo: "
        + ("1 fila" if escritos == 1 else f"{escritos} filas")
        + f" y {marco.width} columnas.",
        100,
    )
    return resultado


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Cruza los puntos del censo con la base catastral, un polígono por punto."
    )
    parser.add_argument("--puntos", required=True, help="Parquet, Excel, CSV o capa de puntos.")
    parser.add_argument("--catastro", default=CATASTRO_DEFECTO, help="Geopaquete catastral.")
    parser.add_argument("--capa", default="", help="Capa de polígonos. Vacío usa la primera.")
    parser.add_argument("--esquema", action="store_true", help="Imprime las columnas y no cruza.")
    parser.add_argument("--columnas-puntos", default="", help="Columnas del censo, separadas por coma.")
    parser.add_argument("--columnas-catastro", default="", help="Columnas del catastro, separadas por coma.")
    parser.add_argument("--salida", default="", help="Carpeta o archivo de salida.")
    parser.add_argument("--formato", default="parquet", choices=sorted(_FORMATOS))
    return parser


def main(argumentos: list[str] | None = None) -> int:
    args = _parser().parse_args(argumentos)
    try:
        puntos = Path(args.puntos)
        catastro = Path(args.catastro)
        capa = args.capa.strip() or None
        if args.esquema:
            _informar("Leyendo columnas…", 10)
            esquema = esquema_fuentes(puntos, catastro, capa)
            print("@@esquema " + json.dumps(esquema, ensure_ascii=False), flush=True)
            _informar(
                f"{esquema['filas_puntos']} puntos, {len(esquema['columnas_catastro'])} columnas catastrales.",
                100,
            )
            return 0
        if not args.salida:
            raise ErrorCruce("Falta --salida.")
        cruzar(
            puntos,
            catastro,
            columnas_puntos=_partir(args.columnas_puntos),
            columnas_catastro=_partir(args.columnas_catastro),
            salida=Path(args.salida),
            formato=args.formato,
            capa=capa,
        )
        return 0
    except ErrorCruce as exc:
        print(f"ERROR: {exc}", flush=True)
        return 1
    except Exception:
        print("\nERROR TÉCNICO (traceback completo):", flush=True)
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
