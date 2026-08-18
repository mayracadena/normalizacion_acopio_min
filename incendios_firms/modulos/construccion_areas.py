# -*- coding: utf-8 -*-
"""
Construccion del poligono de "area incendiada" a partir de los puntos de calor.

Tres metodos, seleccionables en la ventana:

  A. HUELLA DE PIXEL
     Cada deteccion se convierte en el rectangulo real del pixel observado,
     usando los campos scan y track del propio producto FIRMS (tamano del
     pixel a lo largo del barrido y de la traza, en km). Luego se disuelven
     los traslapes. Es el metodo mas conservador y trazable: no inventa
     superficie, solo representa lo que el sensor efectivamente vio.

  B. AGRUPACION POR CERCANIA (clusteres)
     Las detecciones separadas por menos de una distancia dada se agrupan en
     un mismo evento y se genera la envolvente convexa del grupo. Sirve para
     hablar de "incendios" como eventos y no como pixeles sueltos, pero
     SOBREESTIMA el area porque rellena los vacios internos del grupo.

  C. PRODUCTO DE AREA QUEMADA (MODIS MCD64A1 / FireCCI)
     No se descarga por API abierta: requiere credenciales Earthdata o una
     exportacion previa desde Google Earth Engine. El modulo vectoriza el
     raster o lee el vector que se le entregue. Es el unico de los tres que
     mide area realmente quemada y no anomalia termica instantanea.
"""

import os

import numpy as np
import pandas as pd
import geopandas as gpd
from shapely.geometry import box, shape

from .utils import CRS_GEO, CRS_METRICO


# ===========================================================================
# A. HUELLA DE PIXEL
# ===========================================================================
def areas_por_huella_pixel(gdf_puntos, logger, disolver=True):
    """
    Convierte cada punto de calor en el rectangulo del pixel observado.

    Usa scan (ancho a lo largo del barrido, km) y track (alto, km) cuando
    existen; si no, cae al tamano nominal del sensor (res_nom_m).
    """
    if gdf_puntos.empty:
        return gpd.GeoDataFrame(geometry=[], crs=CRS_METRICO)

    g = gdf_puntos.to_crs(CRS_METRICO).copy()

    if "scan" in g.columns and "track" in g.columns:
        ancho = pd.to_numeric(g["scan"], errors="coerce") * 1000.0
        alto = pd.to_numeric(g["track"], errors="coerce") * 1000.0
        nominal = pd.to_numeric(g.get("res_nom_m", 375), errors="coerce")
        ancho = ancho.fillna(nominal)
        alto = alto.fillna(nominal)
        logger.info("  Huella construida con los campos scan/track del producto FIRMS.")
    else:
        nominal = pd.to_numeric(g.get("res_nom_m", 375), errors="coerce").fillna(375)
        ancho = nominal
        alto = nominal
        logger.warning("  Sin campos scan/track: se usa el tamano nominal del pixel.")

    geoms = [
        box(p.x - a / 2.0, p.y - b / 2.0, p.x + a / 2.0, p.y + b / 2.0)
        for p, a, b in zip(g.geometry, ancho, alto)
    ]
    g["geometry"] = geoms

    if not disolver:
        g["area_ha"] = g.geometry.area / 10000.0
        g["metodo"] = "huella_pixel"
        return g

    unido = g.geometry.union_all() if hasattr(g.geometry, "union_all") else g.geometry.unary_union
    partes = gpd.GeoDataFrame(geometry=[unido], crs=CRS_METRICO).explode(
        index_parts=False).reset_index(drop=True)

    partes["id_area"] = ["INC-" + str(i + 1).zfill(5) for i in range(len(partes))]
    partes["metodo"] = "huella_pixel"
    partes["area_ha"] = partes.geometry.area / 10000.0

    partes = _adjuntar_atributos_puntos(partes, gdf_puntos, logger)
    logger.info(f"  Areas por huella de pixel: {len(partes):,} poligonos, "
                f"{partes['area_ha'].sum():,.1f} ha.")
    return partes


# ===========================================================================
# B. AGRUPACION POR CERCANIA
# ===========================================================================
def areas_por_cluster(gdf_puntos, logger, distancia_m=1000, min_puntos=2,
                      envolvente=True):
    """
    Agrupa detecciones cercanas y genera un poligono por evento.

    distancia_m : dos puntos separados por menos de esta distancia quedan en
                  el mismo evento (se implementa con buffer de la mitad + union).
    min_puntos  : numero minimo de detecciones para conservar el evento.
    envolvente  : True -> envolvente convexa del grupo (rellena vacios).
                  False -> union de las huellas de pixel del grupo.
    """
    if gdf_puntos.empty:
        return gpd.GeoDataFrame(geometry=[], crs=CRS_METRICO)

    g = gdf_puntos.to_crs(CRS_METRICO).copy()

    burbujas = g.geometry.buffer(distancia_m / 2.0)
    unido = burbujas.union_all() if hasattr(burbujas, "union_all") else burbujas.unary_union
    grupos = gpd.GeoDataFrame(geometry=[unido], crs=CRS_METRICO).explode(
        index_parts=False).reset_index(drop=True)
    grupos["id_area"] = ["INC-" + str(i + 1).zfill(5) for i in range(len(grupos))]

    # Asignar cada punto a su grupo
    asignado = gpd.sjoin(g, grupos[["id_area", "geometry"]],
                         how="left", predicate="within")
    # Un punto justo en el borde puede asociarse a dos grupos: se conserva uno solo
    asignado = asignado[~asignado.index.duplicated(keep="first")].reindex(g.index)

    huellas = areas_por_huella_pixel(gdf_puntos, logger, disolver=False)
    huellas = huellas.reset_index(drop=True)
    huellas["id_area"] = asignado["id_area"].reset_index(drop=True).values

    filas = []
    for id_area, sub in asignado.groupby("id_area"):
        if len(sub) < min_puntos:
            continue
        if envolvente:
            geom = sub.geometry.union_all() if hasattr(sub.geometry, "union_all") \
                else sub.geometry.unary_union
            geom = geom.convex_hull
            # Un solo punto o una linea no tienen area: se le da la huella del pixel
            if geom.area == 0:
                geom = huellas.loc[huellas["id_area"] == id_area].geometry.union_all()
        else:
            sub_h = huellas.loc[huellas["id_area"] == id_area]
            geom = sub_h.geometry.union_all() if hasattr(sub_h.geometry, "union_all") \
                else sub_h.geometry.unary_union
        filas.append({"id_area": id_area, "geometry": geom, "n_puntos": len(sub)})

    if not filas:
        logger.warning(f"  Ningun grupo alcanzo el minimo de {min_puntos} detecciones.")
        return gpd.GeoDataFrame(geometry=[], crs=CRS_METRICO)

    res = gpd.GeoDataFrame(filas, crs=CRS_METRICO)
    res["metodo"] = f"cluster_{int(distancia_m)}m"
    res["area_ha"] = res.geometry.area / 10000.0
    res = _adjuntar_atributos_puntos(res, gdf_puntos, logger)

    logger.info(f"  Areas por agrupacion ({distancia_m:.0f} m, min {min_puntos} pts): "
                f"{len(res):,} eventos, {res['area_ha'].sum():,.1f} ha.")
    logger.warning("  Recordar: la envolvente convexa sobreestima el area quemada. "
                   "Usar para delimitar eventos, no para reportar hectareas afectadas.")
    return res


# ===========================================================================
# C. PRODUCTO DE AREA QUEMADA
# ===========================================================================
def areas_desde_producto(ruta, logger, valor_minimo=1, campo_filtro=None):
    """
    Lee un producto de area quemada ya descargado.

    Acepta:
      - Raster (.tif/.tiff): vectoriza los pixeles con valor >= valor_minimo.
        Pensado para MCD64A1 (banda BurnDate) exportado desde Google Earth Engine.
      - Vector (.shp/.gpkg/.geojson): se usa tal cual.
    """
    if not ruta or not os.path.exists(ruta):
        raise FileNotFoundError(f"No se encontro el producto de area quemada: {ruta}")

    ext = os.path.splitext(ruta)[1].lower()

    if ext in (".tif", ".tiff"):
        try:
            import rasterio
            from rasterio import features
        except ImportError:
            raise ImportError("Para leer rasteres se requiere 'rasterio'. "
                              "Instalar con: pip install rasterio")

        logger.info(f"  Vectorizando raster de area quemada: {os.path.basename(ruta)}")
        with rasterio.open(ruta) as src:
            banda = src.read(1)
            mascara = banda >= valor_minimo
            if not mascara.any():
                logger.warning("  El raster no tiene pixeles quemados sobre el umbral.")
                return gpd.GeoDataFrame(geometry=[], crs=CRS_METRICO)
            geoms = [
                {"geometry": shape(geom), "valor": val}
                for geom, val in features.shapes(
                    banda.astype(np.int32), mask=mascara, transform=src.transform)
            ]
            gdf = gpd.GeoDataFrame(geoms, crs=src.crs)
    else:
        logger.info(f"  Leyendo vector de area quemada: {os.path.basename(ruta)}")
        gdf = gpd.read_file(ruta)
        if campo_filtro and campo_filtro in gdf.columns:
            gdf = gdf[pd.to_numeric(gdf[campo_filtro], errors="coerce") >= valor_minimo]

    if gdf.crs is None:
        logger.warning("  El producto no trae CRS definido; se asume EPSG:4326.")
        gdf = gdf.set_crs(CRS_GEO)

    gdf = gdf.to_crs(CRS_METRICO).reset_index(drop=True)
    gdf["id_area"] = ["INC-" + str(i + 1).zfill(5) for i in range(len(gdf))]
    gdf["metodo"] = "area_quemada"
    gdf["area_ha"] = gdf.geometry.area / 10000.0

    logger.info(f"  Areas desde producto: {len(gdf):,} poligonos, "
                f"{gdf['area_ha'].sum():,.1f} ha.")
    return gdf


# ===========================================================================
# Helper: resumen de los puntos que caen en cada poligono
# ===========================================================================
def _adjuntar_atributos_puntos(gdf_areas, gdf_puntos, logger):
    """Agrega n_puntos, fechas extremas y FRP maximo a cada poligono."""
    if gdf_areas.empty or gdf_puntos.empty:
        return gdf_areas

    pts = gdf_puntos.to_crs(gdf_areas.crs)
    union = gpd.sjoin(pts, gdf_areas[["id_area", "geometry"]],
                      how="inner", predicate="within")

    if union.empty:
        return gdf_areas

    agregados = {}
    grupos = union.groupby("id_area")

    agregados["n_puntos"] = grupos.size()
    if "acq_date" in union.columns:
        agregados["fecha_ini"] = grupos["acq_date"].min()
        agregados["fecha_fin"] = grupos["acq_date"].max()
    if "frp" in union.columns:
        agregados["frp_max"] = grupos["frp"].max().round(2)
        agregados["frp_sum"] = grupos["frp"].sum().round(2)
    if "sensor" in union.columns:
        agregados["sensores"] = grupos["sensor"].apply(
            lambda s: ", ".join(sorted(set(s)))[:60])

    resumen = pd.DataFrame(agregados)
    gdf_areas = gdf_areas.drop(columns=[c for c in resumen.columns
                                        if c in gdf_areas.columns], errors="ignore")
    gdf_areas = gdf_areas.merge(resumen, left_on="id_area", right_index=True, how="left")
    return gdf_areas
