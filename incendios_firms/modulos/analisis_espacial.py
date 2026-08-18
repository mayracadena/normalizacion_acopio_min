# -*- coding: utf-8 -*-
"""
Cruce espacial de las areas incendiadas contra:
  1. Puntos del censo bovino (levantados en campo, con error de GPS).
  2. Terrenos catastrales (poligonos, identificados por numero predial de 30 digitos).
  3. Opcionalmente, division politico-administrativa (MGN-DANE) para filtro y
     agregacion por departamento / municipio.

Criterio de afectacion (mismo esquema que el flujo de inundaciones):

    ALTO   El elemento intersecta directamente el area incendiada
           (para los puntos, considerando el buffer por error de GPS).
    MEDIO  Esta a menos de 'buffer_medio' metros del borde del incendio.
    BAJO   Esta a menos de 'buffer_bajo' metros del borde del incendio.

El buffer por error de GPS existe porque el censo se levanto con receptores de
telefono celular: la coordenada del punto no es exacta y un cruce estricto de
"punto dentro de poligono" descartaria predios realmente afectados.
"""

import os

import numpy as np
import pandas as pd
import geopandas as gpd

from .utils import CRS_GEO, CRS_METRICO, detectar_campo

# Nombres tipicos del identificador predial en catastro colombiano
CANDIDATOS_PREDIAL = [
    "NUMERO_PREDIAL", "NUMEROPREDIAL", "NUM_PREDIAL", "NUMPREDIAL",
    "CODIGO_PREDIAL_NACIONAL", "COD_PREDIAL", "NUMERO_DEL_PREDIO",
    "NUPRE", "CODIGO_SIT", "NPN", "PREDIAL",
]

CANDIDATOS_CABEZAS = [
    "TOTAL_BOVINOS", "TOTALBOVIN", "TOT_BOVINO", "CABEZAS", "N_BOVINOS",
    "NUM_BOVINOS", "BOVINOS", "TOTAL_ANIMALES", "TOTAL", "NRO_ANIMALES",
]

CANDIDATOS_LAT = ["LATITUD", "LAT", "LATITUDE", "Y", "COORD_Y"]
CANDIDATOS_LON = ["LONGITUD", "LON", "LONGITUDE", "LNG", "X", "COORD_X"]

CANDIDATOS_MUNICIPIO = ["MPIO_CDPMP", "COD_MPIO", "MPIO_CCNCT", "DIVIPOLA",
                        "CODIGO_DANE", "MPIO_CCDGO"]
CANDIDATOS_NOM_MPIO = ["MPIO_CNMBR", "NOM_MPIO", "MUNICIPIO", "NOMBRE_MPIO"]
CANDIDATOS_DPTO = ["DPTO_CCDGO", "COD_DPTO", "DEPARTAMENTO_COD"]
CANDIDATOS_NOM_DPTO = ["DPTO_CNMBR", "NOM_DPTO", "DEPARTAMENTO", "NOMBRE_DPTO"]


# ===========================================================================
# Carga de capas
# ===========================================================================
def cargar_capa(ruta, logger, etiqueta="capa", col_lat=None, col_lon=None):
    """
    Carga una capa vectorial (.shp/.gpkg/.geojson) o una tabla con coordenadas
    (.xlsx/.csv). Devuelve un GeoDataFrame en EPSG:4326.
    """
    if not ruta or not os.path.exists(ruta):
        raise FileNotFoundError(f"No se encontro el archivo de {etiqueta}: {ruta}")

    ext = os.path.splitext(ruta)[1].lower()

    if ext in (".xlsx", ".xls", ".csv"):
        df = pd.read_excel(ruta) if ext != ".csv" else pd.read_csv(ruta, sep=None,
                                                                   engine="python")
        col_lat = col_lat or detectar_campo(df.columns, CANDIDATOS_LAT)
        col_lon = col_lon or detectar_campo(df.columns, CANDIDATOS_LON)
        if not col_lat or not col_lon:
            raise ValueError(
                f"No se identificaron columnas de latitud/longitud en {os.path.basename(ruta)}. "
                f"Columnas disponibles: {', '.join(map(str, df.columns))}")
        logger.info(f"  {etiqueta}: coordenadas tomadas de '{col_lat}' / '{col_lon}'.")
        df[col_lat] = pd.to_numeric(df[col_lat], errors="coerce")
        df[col_lon] = pd.to_numeric(df[col_lon], errors="coerce")
        n0 = len(df)
        df = df.dropna(subset=[col_lat, col_lon])
        if len(df) < n0:
            logger.warning(f"  {etiqueta}: {n0 - len(df):,} registros sin coordenada valida.")
        gdf = gpd.GeoDataFrame(
            df, geometry=gpd.points_from_xy(df[col_lon], df[col_lat]), crs=CRS_GEO)
    else:
        gdf = gpd.read_file(ruta)
        if gdf.crs is None:
            logger.warning(f"  {etiqueta}: sin CRS definido, se asume EPSG:4326.")
            gdf = gdf.set_crs(CRS_GEO)

    vacias = gdf.geometry.isna().sum()
    if vacias:
        logger.warning(f"  {etiqueta}: {vacias:,} registros sin geometria (se descartan).")
        gdf = gdf[~gdf.geometry.isna()]

    logger.info(f"  {etiqueta}: {len(gdf):,} registros | CRS {gdf.crs}")
    return gdf.to_crs(CRS_GEO).reset_index(drop=True)


def listar_campos(ruta):
    """Devuelve la lista de columnas de una capa, para poblar los combos de la GUI."""
    try:
        ext = os.path.splitext(ruta)[1].lower()
        if ext in (".xlsx", ".xls"):
            return list(pd.read_excel(ruta, nrows=5).columns)
        if ext == ".csv":
            return list(pd.read_csv(ruta, nrows=5, sep=None, engine="python").columns)
        return [c for c in gpd.read_file(ruta, rows=5).columns if c != "geometry"]
    except Exception:
        return []


# ===========================================================================
# Filtro geografico opcional
# ===========================================================================
def filtrar_por_dpto(gdf, gdf_mgn, codigos_dpto, logger):
    """
    Recorta 'gdf' a los departamentos indicados usando la capa MGN-DANE.
    'codigos_dpto' es una lista de codigos DANE de 2 digitos ('05', '15', ...).
    """
    if not codigos_dpto:
        return gdf

    campo = detectar_campo(gdf_mgn.columns, CANDIDATOS_DPTO)
    if not campo:
        logger.warning("  No se encontro el campo de codigo de departamento en el MGN; "
                       "no se aplica el filtro.")
        return gdf

    codigos = [str(c).zfill(2) for c in codigos_dpto]
    seleccion = gdf_mgn[gdf_mgn[campo].astype(str).str.zfill(2).isin(codigos)]
    if seleccion.empty:
        logger.warning(f"  Ningun departamento coincide con {codigos}.")
        return gdf

    mascara = seleccion.to_crs(gdf.crs).geometry.union_all() \
        if hasattr(seleccion.geometry, "union_all") \
        else seleccion.to_crs(gdf.crs).geometry.unary_union

    n0 = len(gdf)
    gdf = gdf[gdf.geometry.intersects(mascara)].reset_index(drop=True)
    logger.info(f"  Filtro por departamento(s) {', '.join(codigos)}: "
                f"{len(gdf):,} de {n0:,} registros.")
    return gdf


# ===========================================================================
# Cruce: puntos del censo bovino
# ===========================================================================
def analizar_censo_bovino(gdf_censo, gdf_areas, logger,
                          error_gps_m=50, buffer_medio_m=500, buffer_bajo_m=1000,
                          campo_cabezas=None):
    """
    Clasifica cada punto del censo segun su cercania a las areas incendiadas.
    Devuelve solo los puntos con algun nivel de afectacion.
    """
    if gdf_censo.empty or gdf_areas.empty:
        logger.warning("  Censo bovino o areas incendiadas vacios: no hay cruce.")
        return gpd.GeoDataFrame(geometry=[], crs=CRS_METRICO)

    censo = gdf_censo.to_crs(CRS_METRICO).copy()
    areas = gdf_areas.to_crs(CRS_METRICO)

    campo_cabezas = campo_cabezas or detectar_campo(censo.columns, CANDIDATOS_CABEZAS)
    if campo_cabezas:
        censo["cabezas"] = pd.to_numeric(censo[campo_cabezas], errors="coerce").fillna(0)
        logger.info(f"  Cabezas de ganado tomadas del campo '{campo_cabezas}'.")
        # Un identificador (CODIGO_SIT, numero predial) elegido por error como
        # campo de cabezas produce un total de "bovinos en riesgo" inventado.
        # Se detecta porque los identificadores son casi todos distintos entre si.
        no_nulos = censo.loc[censo["cabezas"] > 0, "cabezas"]
        if len(no_nulos) > 20 and no_nulos.nunique() / len(no_nulos) > 0.95 \
                and no_nulos.median() > 5000:
            logger.warning(
                f"  ATENCION: los valores de '{campo_cabezas}' son casi todos distintos "
                f"y muy altos (mediana {no_nulos.median():,.0f}). Parece un identificador "
                f"de predio, no un conteo de animales. Si es asi, deje el campo de "
                f"bovinos vacio: el reporte contara predios y no publicara una cifra "
                f"de cabezas equivocada.")
    else:
        censo["cabezas"] = np.nan
        logger.warning("  No se identifico el campo de numero de bovinos. "
                       "El reporte contara predios, no animales.")

    union_areas = areas.geometry.union_all() if hasattr(areas.geometry, "union_all") \
        else areas.geometry.unary_union

    # Distancia de cada punto al incendio mas cercano
    logger.info("  Calculando distancia de cada punto al incendio mas cercano...")
    censo["dist_inc_m"] = censo.geometry.distance(union_areas).round(1)

    # Clasificacion
    def clasificar(d):
        if d <= error_gps_m:
            return "ALTO"
        if d <= buffer_medio_m:
            return "MEDIO"
        if d <= buffer_bajo_m:
            return "BAJO"
        return "SIN AFECTACION"

    censo["nivel_afec"] = censo["dist_inc_m"].apply(clasificar)
    censo["tipo_afec"] = np.where(
        censo["dist_inc_m"] <= error_gps_m,
        f"Interseccion directa (buffer GPS {error_gps_m} m)",
        "Proximidad al perimetro del incendio")

    # Identificar a que incendio corresponde el mas cercano
    afectados = censo[censo["nivel_afec"] != "SIN AFECTACION"].copy()

    if not afectados.empty and "id_area" in areas.columns:
        cercanos = gpd.sjoin_nearest(
            afectados[["geometry"]], areas[["id_area", "geometry"]],
            how="left", distance_col="_d")
        cercanos = cercanos[~cercanos.index.duplicated(keep="first")]
        afectados["id_area"] = cercanos["id_area"].values

    resumen = afectados["nivel_afec"].value_counts().to_dict()
    logger.info(f"  Puntos del censo afectados: {len(afectados):,} "
                f"(ALTO {resumen.get('ALTO', 0):,} | MEDIO {resumen.get('MEDIO', 0):,} | "
                f"BAJO {resumen.get('BAJO', 0):,})")

    if afectados["cabezas"].notna().any():
        for nivel in ["ALTO", "MEDIO", "BAJO"]:
            n = afectados.loc[afectados["nivel_afec"] == nivel, "cabezas"].sum()
            if n:
                logger.info(f"    Bovinos en nivel {nivel}: {n:,.0f}")

    return afectados.reset_index(drop=True)


# ===========================================================================
# Cruce: terrenos catastrales
# ===========================================================================
def analizar_terrenos(gdf_terrenos, gdf_areas, logger,
                      campo_predial=None, buffer_cercania_m=500,
                      area_minima_ha=0.0):
    """
    Determina que terrenos catastrales estan afectados.

    Para los que intersectan, calcula el area quemada dentro del predio (ha)
    y el porcentaje respecto al area total del terreno. Para los que no
    intersectan pero estan cerca, registra la distancia minima.
    """
    if gdf_terrenos.empty or gdf_areas.empty:
        logger.warning("  Terrenos o areas incendiadas vacios: no hay cruce.")
        return gpd.GeoDataFrame(geometry=[], crs=CRS_METRICO)

    terrenos = gdf_terrenos.to_crs(CRS_METRICO).copy()
    areas = gdf_areas.to_crs(CRS_METRICO).copy()

    campo_predial = campo_predial or detectar_campo(terrenos.columns, CANDIDATOS_PREDIAL)
    if campo_predial:
        terrenos["num_predial"] = terrenos[campo_predial].astype(str).str.strip()
        if campo_predial != "num_predial":
            terrenos = terrenos.drop(columns=[campo_predial])
        logger.info(f"  Identificador predial: campo '{campo_predial}'.")
        largos = terrenos["num_predial"].str.len()
        if (largos == 30).mean() < 0.5:
            logger.warning(
                f"  Atencion: solo el {100 * (largos == 30).mean():.0f}% de los "
                f"identificadores tiene 30 digitos. Revisar si el campo es el correcto "
                f"o si Excel/el shapefile truncaron ceros a la izquierda.")
    else:
        terrenos["num_predial"] = ["SIN_ID_" + str(i).zfill(6) for i in range(len(terrenos))]
        logger.warning("  No se identifico el campo de numero predial. Se generaron "
                       "identificadores temporales.")

    # Reparar geometrias invalidas (frecuente en catastro)
    invalidas = ~terrenos.geometry.is_valid
    if invalidas.any():
        logger.warning(f"  {invalidas.sum():,} terrenos con geometria invalida: "
                       f"se reparan con buffer(0).")
        terrenos.loc[invalidas, "geometry"] = terrenos.loc[invalidas].geometry.buffer(0)

    terrenos["area_pred_ha"] = terrenos.geometry.area / 10000.0

    # --- Afectacion directa: interseccion geometrica -----------------------
    logger.info("  Calculando interseccion terrenos x areas incendiadas...")
    columnas_area = ["id_area", "geometry"] if "id_area" in areas.columns else ["geometry"]
    interseccion = gpd.overlay(
        terrenos[["num_predial", "area_pred_ha", "geometry"]],
        areas[columnas_area],
        how="intersection", keep_geom_type=False)

    if not interseccion.empty:
        interseccion["area_afec_ha"] = interseccion.geometry.area / 10000.0
        agregado = interseccion.groupby("num_predial").agg(
            area_afec_ha=("area_afec_ha", "sum"),
            n_areas=("area_afec_ha", "size"),
        ).reset_index()
        if "id_area" in interseccion.columns:
            ids = interseccion.groupby("num_predial")["id_area"].apply(
                lambda s: ", ".join(sorted(set(s.astype(str))))[:60]).reset_index(
                name="id_area")
            agregado = agregado.merge(ids, on="num_predial", how="left")
    else:
        agregado = pd.DataFrame(columns=["num_predial", "area_afec_ha", "n_areas"])

    directos = terrenos.merge(agregado, on="num_predial", how="inner")
    if not directos.empty:
        directos["pct_afec"] = (100 * directos["area_afec_ha"] /
                                directos["area_pred_ha"].replace(0, np.nan)).round(2)
        directos["dist_inc_m"] = 0.0
        directos["tipo_afec"] = "Interseccion directa"
        directos["nivel_afec"] = np.where(
            directos["pct_afec"] >= 25, "ALTO",
            np.where(directos["pct_afec"] >= 5, "MEDIO", "BAJO"))

        if area_minima_ha > 0:
            n0 = len(directos)
            directos = directos[directos["area_afec_ha"] >= area_minima_ha]
            logger.info(f"  Filtro area minima ({area_minima_ha} ha): "
                        f"{len(directos):,} de {n0:,} terrenos.")

    # --- Afectacion por cercania ------------------------------------------
    cercanos = gpd.GeoDataFrame(geometry=[], crs=CRS_METRICO)
    if buffer_cercania_m > 0:
        restantes = terrenos[~terrenos["num_predial"].isin(
            directos["num_predial"] if not directos.empty else [])].copy()
        if not restantes.empty:
            union_areas = areas.geometry.union_all() \
                if hasattr(areas.geometry, "union_all") else areas.geometry.unary_union
            # Prefiltro por bbox ampliado para no calcular distancia a todo el pais
            minx, miny, maxx, maxy = union_areas.bounds
            margen = buffer_cercania_m * 1.5
            restantes = restantes.cx[minx - margen:maxx + margen,
                                     miny - margen:maxy + margen]
            if not restantes.empty:
                restantes["dist_inc_m"] = restantes.geometry.distance(union_areas).round(1)
                cercanos = restantes[restantes["dist_inc_m"] <= buffer_cercania_m].copy()
                if not cercanos.empty:
                    cercanos["area_afec_ha"] = 0.0
                    cercanos["pct_afec"] = 0.0
                    cercanos["tipo_afec"] = f"Cercania (<= {buffer_cercania_m:.0f} m)"
                    cercanos["nivel_afec"] = "BAJO"

    partes = [p for p in (directos, cercanos) if not p.empty]
    if not partes:
        logger.warning("  Ningun terreno resulto afectado.")
        return gpd.GeoDataFrame(geometry=[], crs=CRS_METRICO)

    resultado = gpd.GeoDataFrame(pd.concat(partes, ignore_index=True), crs=CRS_METRICO)

    logger.info(f"  Terrenos afectados: {len(resultado):,} "
                f"(directos {len(directos):,} | por cercania {len(cercanos):,}) | "
                f"{resultado['area_afec_ha'].sum():,.1f} ha dentro de predio.")
    return resultado


# ===========================================================================
# Agregacion territorial
# ===========================================================================
def agregar_por_territorio(gdf_areas, gdf_mgn, logger):
    """
    Reparte las hectareas incendiadas por municipio y departamento usando el
    MGN-DANE. Se hace por interseccion, de modo que un incendio a caballo entre
    dos municipios aporta a cada uno el area que realmente le corresponde.
    """
    if gdf_areas.empty or gdf_mgn is None or gdf_mgn.empty:
        return pd.DataFrame()

    areas = gdf_areas.to_crs(CRS_METRICO)
    mgn = gdf_mgn.to_crs(CRS_METRICO).copy()

    c_mpio = detectar_campo(mgn.columns, CANDIDATOS_MUNICIPIO)
    c_nmpio = detectar_campo(mgn.columns, CANDIDATOS_NOM_MPIO)
    c_ndpto = detectar_campo(mgn.columns, CANDIDATOS_NOM_DPTO)

    cols = [c for c in [c_mpio, c_nmpio, c_ndpto] if c]
    if not cols:
        logger.warning("  El MGN no trae campos reconocibles de municipio/departamento.")
        return pd.DataFrame()

    inter = gpd.overlay(areas[["id_area", "geometry"]], mgn[cols + ["geometry"]],
                        how="intersection", keep_geom_type=False)
    if inter.empty:
        return pd.DataFrame()

    inter["area_ha"] = inter.geometry.area / 10000.0
    resumen = inter.groupby(cols).agg(
        area_incendiada_ha=("area_ha", "sum"),
        n_eventos=("id_area", "nunique"),
    ).reset_index().sort_values("area_incendiada_ha", ascending=False)

    resumen["area_incendiada_ha"] = resumen["area_incendiada_ha"].round(2)
    logger.info(f"  Agregacion territorial: {len(resumen):,} municipios con area incendiada.")
    return resumen
