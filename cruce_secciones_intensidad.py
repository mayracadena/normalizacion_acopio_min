# -*- coding: utf-8 -*-
"""
Cruce de Secciones Rurales (MGN-DANE) con la intensidad instrumental (ShakeMap)
del sismo del 10-08-2026 en Colombia.

Salida (1 fila por seccion rural, intensidades en columnas):
    - SECCIONES_RURALES_AFECTADAS.shp
    - SECCIONES_RURALES_AFECTADAS.xlsx

Autor: script generado para Mayra Cadena Blanco - MADR / USPL
Requisitos: geopandas, pandas, numpy, openpyxl, shapely>=2.0
"""

import os
import geopandas as gpd
import pandas as pd
import numpy as np
from shapely.validation import make_valid

# =============================================================================
# CONFIGURACION
# =============================================================================
RUTA_SECCIONES = r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural\Mayra Personal\Ministerio de Agricultura\DANE\ShapefileMGN_ANM_SECCION_RURAL\ShapefileMGN_ANM_SECCION_RURAL\MGN_ANM_SECCION_RURAL_GEOMETRIAS_CORREGIDAS.shp"
RUTA_INTENSIDAD = r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural\Mayra Personal\Ministerio de Agricultura\TEMBLORES COLOMBIA\10-08-2026\shape\mi.shp"
CARPETA_SALIDA = r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural\Mayra Personal\Ministerio de Agricultura\TEMBLORES COLOMBIA\10-08-2026\SECCIONES RURALES AFECTADAS"

NOMBRE_SALIDA = "SECCIONES_RURALES_AFECTADAS"
NOMBRE_PIEZAS = "SECCIONES_RURALES_PIEZAS_INTENSIDAD"   # fragmentos cortados (1 fila por seccion-intensidad)

CRS_METRICO = 9377          # MAGNA-SIRGAS / Origen-Nacional CTM12
CAMPO_INTENSIDAD = None     # None = autodeteccion. Si falla, escribir aqui p.ej. "PARAMVALUE"
AREA_MIN_HA = 0.0           # descarta slivers; p.ej. 0.01 para ignorar astillas topologicas
DECIMALES = 4

# Candidatos tipicos del campo de intensidad en shapefiles ShakeMap (USGS / SGC)
CANDIDATOS_INT = ["PARAMVALUE", "PARAMVAL", "GRID_CODE", "GRIDCODE", "VALUE",
                  "MMI", "INTENSITY", "INTENSIDAD", "MI", "DN"]


# =============================================================================
# UTILIDADES
# =============================================================================
def reparar(gdf, etiqueta):
    """Repara geometrias invalidas y elimina nulas/vacias."""
    n0 = len(gdf)
    gdf = gdf[~gdf.geometry.isna()].copy()
    gdf = gdf[~gdf.geometry.is_empty].copy()
    invalidas = ~gdf.geometry.is_valid
    if invalidas.any():
        print(f"   [{etiqueta}] reparando {int(invalidas.sum())} geometrias invalidas...")
        gdf.loc[invalidas, "geometry"] = gdf.loc[invalidas, "geometry"].apply(make_valid)
        gdf = gdf[gdf.geometry.is_valid].copy()
    gdf = gdf[gdf.geometry.geom_type.isin(["Polygon", "MultiPolygon"])].copy()
    print(f"   [{etiqueta}] {n0} -> {len(gdf)} poligonos utiles")
    return gdf


def detectar_campo_intensidad(gdf):
    """Detecta el campo que contiene el valor de intensidad instrumental."""
    if CAMPO_INTENSIDAD:
        if CAMPO_INTENSIDAD not in gdf.columns:
            raise ValueError(f"El campo '{CAMPO_INTENSIDAD}' no existe. Campos: {list(gdf.columns)}")
        return CAMPO_INTENSIDAD
    cols_upper = {c.upper(): c for c in gdf.columns if c != "geometry"}
    for cand in CANDIDATOS_INT:
        if cand in cols_upper:
            return cols_upper[cand]
    # fallback: primer campo numerico con pocos valores distintos
    numericos = [c for c in gdf.columns
                 if c != "geometry" and pd.api.types.is_numeric_dtype(gdf[c])]
    if numericos:
        numericos.sort(key=lambda c: gdf[c].nunique())
        return numericos[0]
    raise ValueError(f"No se pudo detectar el campo de intensidad. Campos: {list(gdf.columns)}")


def nombre_columna(valor):
    """4.5 -> 'I4_5_HA'   |   10.0 -> 'I10_0_HA'  (<= 10 caracteres para SHP)."""
    return "I" + f"{float(valor):.1f}".replace(".", "_") + "_HA"


# =============================================================================
# 1. LECTURA
# =============================================================================
print("1) Leyendo shapefiles...")
sec = gpd.read_file(RUTA_SECCIONES)
inten = gpd.read_file(RUTA_INTENSIDAD)

print(f"   Secciones rurales : {len(sec):,} registros | CRS {sec.crs}")
print(f"   Intensidad        : {len(inten):,} registros | CRS {inten.crs}")

if sec.crs is None or inten.crs is None:
    raise ValueError("Alguna capa no tiene CRS definido. Asignelo antes de continuar.")

CAMPO_INT = detectar_campo_intensidad(inten)
print(f"   Campo de intensidad detectado: '{CAMPO_INT}'")
print(f"   Valores de intensidad presentes: "
      f"{sorted(pd.to_numeric(inten[CAMPO_INT], errors='coerce').dropna().unique().tolist())}")


# =============================================================================
# 2. REPROYECCION Y REPARACION
# =============================================================================
print(f"\n2) Reproyectando a EPSG:{CRS_METRICO} (CTM12) y reparando geometrias...")
sec = sec.to_crs(epsg=CRS_METRICO)
inten = inten.to_crs(epsg=CRS_METRICO)

sec = reparar(sec, "secciones")
inten = reparar(inten, "intensidad")

# Clave unica interna e inventario de atributos originales del MGN
sec = sec.reset_index(drop=True)
sec["__UID__"] = sec.index.astype("int64")
CAMPOS_MGN = [c for c in sec.columns if c not in ("geometry", "__UID__")]

# Area total original de cada seccion (en CTM12)
sec["AREA_TOT_HA"] = sec.geometry.area / 10000.0

# Normaliza el valor de intensidad
inten[CAMPO_INT] = pd.to_numeric(inten[CAMPO_INT], errors="coerce")
inten = inten[inten[CAMPO_INT].notna()].copy()
inten = inten[["geometry", CAMPO_INT]].rename(columns={CAMPO_INT: "INT_VAL"})


# =============================================================================
# 3. PREFILTRO ESPACIAL + INTERSECCION (CORTE)
# =============================================================================
print("\n3) Prefiltro espacial (indice R-tree)...")
candidatas = gpd.sjoin(sec, inten, how="inner", predicate="intersects")
uids = candidatas["__UID__"].unique()
sec_cand = sec[sec["__UID__"].isin(uids)].copy()
print(f"   Secciones candidatas: {len(sec_cand):,} de {len(sec):,}")

if len(sec_cand) == 0:
    raise SystemExit("No hay interseccion entre las capas. Verifique CRS y extension geografica.")

print("4) Cortando secciones rurales por poligono de intensidad (overlay intersection)...")
piezas = gpd.overlay(
    sec_cand[["__UID__", "geometry"]],
    inten,
    how="intersection",
    keep_geom_type=True,
)
piezas["AREA_HA"] = piezas.geometry.area / 10000.0

if AREA_MIN_HA > 0:
    antes = len(piezas)
    piezas = piezas[piezas["AREA_HA"] >= AREA_MIN_HA].copy()
    print(f"   Slivers descartados (< {AREA_MIN_HA} ha): {antes - len(piezas):,}")

print(f"   Piezas generadas: {len(piezas):,}")


# =============================================================================
# 4. AGREGACION Y PIVOTE (intensidades como COLUMNAS)
# =============================================================================
print("\n5) Agregando areas por seccion e intensidad y pivoteando...")
agg = (piezas.groupby(["__UID__", "INT_VAL"], as_index=False)["AREA_HA"]
             .sum())

pivote = agg.pivot(index="__UID__", columns="INT_VAL", values="AREA_HA")
valores_int = sorted(pivote.columns.tolist())          # ascendente
pivote = pivote[valores_int].fillna(0.0)

# Intensidad dominante = mayor area (empate -> se asigna la intensidad mas alta)
desc = pivote[sorted(valores_int, reverse=True)]
int_may = desc.idxmax(axis=1)
area_may = desc.max(axis=1)

pivote.columns = [nombre_columna(v) for v in valores_int]
COLS_INT = list(pivote.columns)

pivote["AREA_AFE_HA"] = pivote[COLS_INT].sum(axis=1)
pivote["INT_MAY"] = int_may.values
pivote["AREA_MAY_HA"] = area_may.values
pivote = pivote.reset_index()


# =============================================================================
# 5. UNION CON ATRIBUTOS DEL MGN
# =============================================================================
resultado = sec_cand.merge(pivote, on="__UID__", how="inner")
resultado["PCT_AFE"] = np.where(
    resultado["AREA_TOT_HA"] > 0,
    resultado["AREA_AFE_HA"] / resultado["AREA_TOT_HA"] * 100.0,
    0.0,
)

ORDEN = CAMPOS_MGN + ["AREA_TOT_HA"] + COLS_INT + \
        ["AREA_AFE_HA", "PCT_AFE", "INT_MAY", "AREA_MAY_HA"]
resultado = resultado[ORDEN + ["geometry"]].copy()

NUMERICAS = ["AREA_TOT_HA"] + COLS_INT + ["AREA_AFE_HA", "PCT_AFE", "AREA_MAY_HA"]
resultado[NUMERICAS] = resultado[NUMERICAS].round(DECIMALES)

resultado = gpd.GeoDataFrame(resultado, geometry="geometry", crs=f"EPSG:{CRS_METRICO}")
resultado = resultado.sort_values(["INT_MAY", "AREA_MAY_HA"], ascending=[False, False])


# =============================================================================
# 6. EXPORTACION
# =============================================================================
os.makedirs(CARPETA_SALIDA, exist_ok=True)
ruta_shp = os.path.join(CARPETA_SALIDA, NOMBRE_SALIDA + ".shp")
ruta_xls = os.path.join(CARPETA_SALIDA, NOMBRE_SALIDA + ".xlsx")

print("\n6) Exportando resultados...")
resultado.to_file(ruta_shp, driver="ESRI Shapefile", encoding="utf-8")

df_excel = pd.DataFrame(resultado.drop(columns="geometry"))
df_excel.to_excel(ruta_xls, index=False, sheet_name="SECCIONES_AFECTADAS")

print(f"   SHP   -> {ruta_shp}")
print(f"   XLSX  -> {ruta_xls}")

# --- Shapefile de piezas cortadas (para simbologia por intensidad) ------------
# Se disuelven las piezas por seccion + intensidad para que quede 1 registro
# por combinacion (multipart), coherente con las areas del pivote.
print("\n7) Generando shapefile de piezas cortadas...")
piezas_dis = piezas.dissolve(by=["__UID__", "INT_VAL"], as_index=False)
piezas_dis["AREA_HA"] = (piezas_dis.geometry.area / 10000.0).round(DECIMALES)

atributos = pd.DataFrame(sec_cand.drop(columns="geometry"))[["__UID__"] + CAMPOS_MGN + ["AREA_TOT_HA"]]
piezas_out = piezas_dis.merge(atributos, on="__UID__", how="left")
piezas_out["AREA_TOT_HA"] = piezas_out["AREA_TOT_HA"].round(DECIMALES)
piezas_out["PCT_SECC"] = np.where(
    piezas_out["AREA_TOT_HA"] > 0,
    (piezas_out["AREA_HA"] / piezas_out["AREA_TOT_HA"] * 100.0).round(DECIMALES),
    0.0,
)
piezas_out = piezas_out.rename(columns={"INT_VAL": "INTENSIDAD"})
piezas_out = piezas_out[CAMPOS_MGN + ["AREA_TOT_HA", "INTENSIDAD", "AREA_HA", "PCT_SECC", "geometry"]]
piezas_out = gpd.GeoDataFrame(piezas_out, geometry="geometry", crs=f"EPSG:{CRS_METRICO}")
piezas_out = piezas_out.sort_values(["INTENSIDAD", "AREA_HA"], ascending=[False, False])

ruta_piezas = os.path.join(CARPETA_SALIDA, NOMBRE_PIEZAS + ".shp")
piezas_out.to_file(ruta_piezas, driver="ESRI Shapefile", encoding="utf-8")
print(f"   SHP   -> {ruta_piezas}  ({len(piezas_out):,} fragmentos)")

print("\n" + "=" * 70)
print("RESUMEN DE CONTROL (solo consola, no se escribe en el Excel)")
print("=" * 70)
print(f"Secciones rurales afectadas : {len(resultado):,}")
print(f"Area total afectada (ha)    : {resultado['AREA_AFE_HA'].sum():,.2f}")
print("\nSecciones por intensidad dominante:")
print(resultado.groupby("INT_MAY").size().sort_index(ascending=False).to_string())
print("\nArea (ha) por intensidad segun piezas cortadas:")
print(piezas_out.groupby("INTENSIDAD")["AREA_HA"].sum()
      .sort_index(ascending=False).round(2).to_string())
print(f"\nControl de consistencia (piezas vs. pivote): "
      f"{piezas_out['AREA_HA'].sum():,.2f} ha vs {resultado['AREA_AFE_HA'].sum():,.2f} ha")
print("\nProceso finalizado correctamente.")
