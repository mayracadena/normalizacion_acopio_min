"""
Análisis de afectaciones por inundación (censo bovino + catastro + inundación).

Integra tres capas vectoriales:
  1. Polígonos de inundación
  2. Puntos del censo bovino
  3. Polígonos catastrales (cobertura parcial)

Reglas de negocio
-----------------
- Predio afectado: el polígono catastral intersecta la inundación.
  Se calcula área del predio, área inundada y porcentaje.
- Punto bovino afectado si:
    a) cae dentro de un predio afectado (aunque el punto no esté sobre el agua), o
    b) cae sobre la inundación y no existe polígono catastral que lo contenga
       (zona sin catastro → el punto representa el predio afectado).
- Productos: capas vectoriales (GeoPackage) + Excel multi-hoja para la jefatura.

Integración con el Centro de Procesos USPL
-----------------------------------------
Registrado como proceso tipo "ventana" en la pestaña Utilidades.
"""

from __future__ import annotations

import queue
import sys
import threading
import time
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# Dependencias geoespaciales (mensajes claros si faltan)
# ---------------------------------------------------------------------------
try:
    import geopandas as gpd
    from shapely import STRtree, make_valid, union_all
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "Faltan dependencias geoespaciales.\n"
        "Instale con:\n"
        "  pip install geopandas shapely pyogrio\n"
        f"Detalle: {exc}"
    ) from exc

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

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

COL_ANIMALES_TOTAL = "Suma de TO"
COL_CODIGO_SIT = "CODIGO_SIT"
COL_CODIGO_PREDIO = "codigo"

TIPOS_PUNTO = {
    "en_predio_afectado": "En predio catastral afectado",
    "en_inundacion_sin_catastro": "En inundación sin polígono catastral",
}


# ===========================================================================
# Utilidades
# ===========================================================================

def _log_print(msg: str) -> None:
    print(msg, flush=True)


def _asegurar_valido(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
    """Repara geometrías inválidas sin eliminar filas."""
    out = gdf.copy()
    try:
        out["geometry"] = out.geometry.map(
            lambda g: make_valid(g) if g is not None and not g.is_empty else g
        )
    except Exception:
        pass
    out = out[~out.geometry.isna() & ~out.geometry.is_empty].copy()
    return out


def _a_crs_metrico(gdf: gpd.GeoDataFrame, nombre: str, log: Callable[[str], None]) -> gpd.GeoDataFrame:
    if gdf.crs is None:
        raise ValueError(
            f"La capa «{nombre}» no tiene sistema de coordenadas (CRS). "
            "Defínalo en QGIS/ArcGIS antes de procesar."
        )
    if str(gdf.crs).upper() in (CRS_METRIC, "EPSG:9377"):
        return gdf
    log(f"   Reproyectando «{nombre}» de {gdf.crs} → {CRS_METRIC}…")
    return gdf.to_crs(CRS_METRIC)


def _puntos_simples(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
    """Convierte MultiPoint / Point a Point (centroide si hace falta)."""
    out = gdf.copy()

    def _simple(geom):
        if geom is None or geom.is_empty:
            return geom
        gt = geom.geom_type
        if gt == "Point":
            return geom
        if gt == "MultiPoint":
            # primer punto del multipunto (ubicación del predio en censo)
            return list(geom.geoms)[0] if len(geom.geoms) else geom.centroid
        return geom.centroid

    out["geometry"] = out.geometry.map(_simple)
    return out


def _col_si_existe(df: pd.DataFrame, candidatos: list[str]) -> str | None:
    lower = {c.lower(): c for c in df.columns}
    for cand in candidatos:
        if cand in df.columns:
            return cand
        if cand.lower() in lower:
            return lower[cand.lower()]
    return None


def _num_series(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce").fillna(0)


def _interseccion_strtree(
    predios_lote: gpd.GeoDataFrame,
    flood_geo: gpd.GeoDataFrame,
) -> gpd.GeoDataFrame:
    """Respaldo rápido: interseca cada predio solo con vecinos de inundación (STRtree)."""
    flood_geoms = list(flood_geo.geometry.values)
    tree = STRtree(flood_geoms)
    filas: list[dict[str, Any]] = []
    for pid, geom in zip(predios_lote["_pid"].tolist(), predios_lote.geometry.values):
        if geom is None or geom.is_empty:
            continue
        idxs = tree.query(geom, predicate="intersects")
        if len(idxs) == 0:
            continue
        piezas = []
        for j in idxs:
            inter = geom.intersection(flood_geoms[int(j)])
            if inter is not None and not inter.is_empty:
                piezas.append(inter)
        if not piezas:
            continue
        if len(piezas) == 1:
            g_out = piezas[0]
        else:
            g_out = union_all(piezas)
        if g_out is not None and not g_out.is_empty:
            filas.append({"_pid": pid, "geometry": g_out})
    if not filas:
        return gpd.GeoDataFrame(columns=["_pid", "geometry"], crs=predios_lote.crs)
    return gpd.GeoDataFrame(filas, crs=predios_lote.crs)


# ===========================================================================
# Motor de análisis
# ===========================================================================

def analizar_afectaciones(
    ruta_inundacion: str | Path,
    ruta_bovinos: str | Path,
    ruta_predios: str | Path,
    carpeta_salida: str | Path,
    *,
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
) -> dict[str, Any]:
    """Ejecuta el cruce espacial y escribe productos en carpeta_salida.

    Returns
    -------
    dict con rutas de productos y estadísticas resumidas.
    """
    def _prog(pct: int, texto: str = "") -> None:
        if progreso:
            progreso(max(0, min(100, pct)), texto)

    t0 = time.time()
    salida = Path(carpeta_salida)
    salida.mkdir(parents=True, exist_ok=True)
    marca = datetime.now().strftime("%Y%m%d_%H%M%S")

    # ---- 1. Carga ----
    _prog(3, "Cargando inundación…")
    log("① Cargando polígonos de inundación…")
    flood = gpd.read_file(ruta_inundacion, engine="pyogrio")
    flood = _asegurar_valido(flood)
    log(f"   → {len(flood):,} polígonos · CRS={flood.crs}")

    _prog(12, "Cargando censo bovino…")
    log("② Cargando puntos del censo bovino…")
    pts = gpd.read_file(ruta_bovinos, engine="pyogrio")
    pts = _asegurar_valido(pts)
    pts = _puntos_simples(pts)
    log(f"   → {len(pts):,} puntos · CRS={pts.crs}")

    _prog(22, "Cargando predios catastrales…")
    log("③ Cargando polígonos catastrales (puede tardar con capas grandes)…")
    predios = gpd.read_file(ruta_predios, engine="pyogrio")
    predios = _asegurar_valido(predios)
    log(f"   → {len(predios):,} predios · CRS={predios.crs}")

    # ---- 2. CRS métrico ----
    _prog(35, "Reproyectando a CRS métrico…")
    log(f"④ Unificando CRS a {CRS_METRIC} para cálculo de áreas…")
    flood = _a_crs_metrico(flood, "inundación", log)
    pts = _a_crs_metrico(pts, "censo bovino", log)
    predios = _a_crs_metrico(predios, "predios catastrales", log)

    pts = pts.reset_index(drop=True)
    pts["_ptid"] = np.arange(len(pts), dtype=np.int64)
    predios = predios.reset_index(drop=True)
    predios["_pid"] = np.arange(len(predios), dtype=np.int64)

    col_codigo = _col_si_existe(predios, ["codigo", "CODIGO", "numero_pre", "numero_predial"])
    col_uuid = _col_si_existe(predios, ["uuid", "UUID"])
    col_sit = _col_si_existe(pts, [COL_CODIGO_SIT, "codigo_sit", "CODIGO"])
    col_anim = _col_si_existe(pts, [COL_ANIMALES_TOTAL, "Suma de TO", "TOTAL", "total_animales"])

    # ---- 3. Preparar inundación (SIN disolver para el sjoin: es lo que lo volvía ultra lento) ----
    _prog(42, "Preparando inundación…")
    log("⑤ Preparando capa de inundación (índice espacial; no se disuelve para el cruce)…")
    flood = flood.copy()
    flood["_fid"] = np.arange(len(flood), dtype=np.int64)
    # Área total: suma de piezas (si hay solapes menores puede sobrecontar un poco;
    # evita un dissolve de 29k polígonos que puede tardar mucho).
    area_inund_total_ha = float(flood.geometry.area.sum() / 10_000.0)
    minx, miny, maxx, maxy = flood.total_bounds
    # margen 50 m por seguridad numérica
    margen = 50.0
    log(f"   → {len(flood):,} polígonos de inundación · área bruta ≈ {area_inund_total_ha:,.2f} ha")
    log(f"   → Bbox inundación: ({minx:.0f}, {miny:.0f}) – ({maxx:.0f}, {maxy:.0f})")

    # ---- 4. Predios afectados (filtro bbox + sjoin por piezas de inundación) ----
    _prog(48, "Filtrando predios por bbox de inundación…")
    log("⑥ Identificando predios catastrales afectados…")
    log("   6.1 Filtro por caja envolvente de la inundación…")
    t_sjoin = time.time()
    # cx es mucho más rápido que sjoin contra un multipolígono disuelto
    predios_bbox = predios.cx[minx - margen : maxx + margen, miny - margen : maxy + margen].copy()
    log(
        f"   → Predios en bbox: {len(predios_bbox):,} de {len(predios):,} "
        f"({100.0 * len(predios_bbox) / max(len(predios), 1):.1f} %)  "
        f"[{time.time() - t_sjoin:.1f} s]"
    )

    _prog(55, "Cruce espacial predios × inundación…")
    log("   6.2 Cruce espacial (sjoin por polígonos de inundación, con índice R-tree)…")
    t_sjoin = time.time()
    if len(predios_bbox) == 0:
        candidatos = predios_bbox.copy()
        log("   → Ningún predio cae en el bbox de inundación")
    else:
        hit = gpd.sjoin(
            predios_bbox,
            flood[["_fid", "geometry"]],
            how="inner",
            predicate="intersects",
        )
        if "index_right" in hit.columns:
            hit = hit.drop(columns=["index_right"])
        pids = hit["_pid"].unique()
        candidatos = predios[predios["_pid"].isin(pids)].copy()
        log(
            f"   → {len(candidatos):,} predios intersectan la inundación  "
            f"[{time.time() - t_sjoin:.1f} s]"
        )

    # ---- 5. Área inundada por predio (overlay en lotes) ----
    _prog(60, "Calculando área inundada por predio…")
    log("⑦ Calculando área inundada por predio (overlay por lotes)…")
    afectados_inter: gpd.GeoDataFrame | None = None
    if len(candidatos) == 0:
        afectados = candidatos.copy()
        for col in ("area_predio_ha", "area_inundada_ha", "pct_inundado"):
            afectados[col] = pd.Series(dtype="float64")
    else:
        t_area = time.time()
        # Solo geometrías necesarias para el overlay
        cand_geo = candidatos[["_pid", "geometry"]].copy()
        flood_geo = flood[["_fid", "geometry"]].copy()

        # Lotes para no saturar memoria ni colgar el proceso
        tam_lote = 5_000
        piezas_inter: list[gpd.GeoDataFrame] = []
        n_lotes = int(np.ceil(len(cand_geo) / tam_lote))
        for i in range(n_lotes):
            ini, fin = i * tam_lote, min((i + 1) * tam_lote, len(cand_geo))
            lote = cand_geo.iloc[ini:fin]
            _prog(
                60 + int(12 * (i + 1) / max(n_lotes, 1)),
                f"Área inundada lote {i + 1}/{n_lotes}…",
            )
            log(f"   7.{i + 1} Overlay predios {ini + 1:,}–{fin:,} de {len(cand_geo):,}…")
            try:
                inter_lote = gpd.overlay(
                    lote, flood_geo, how="intersection", keep_geom_type=False
                )
            except Exception as exc_ov:
                # Respaldo: STRtree + intersección solo con vecinos
                log(f"   ⚠ overlay falló ({exc_ov}); usando STRtree en este lote…")
                inter_lote = _interseccion_strtree(lote, flood_geo)
            if len(inter_lote):
                piezas_inter.append(inter_lote[["_pid", "geometry"]])

        if piezas_inter:
            inter = gpd.GeoDataFrame(
                pd.concat(piezas_inter, ignore_index=True), crs=cand_geo.crs
            )
            # Área por predio (suma de trozos; si un predio cruza varios polígonos de
            # inundación se suman las piezas — correcto si no se solapan las inundaciones)
            inter["_a"] = inter.geometry.area
            areas = inter.groupby("_pid", sort=False)["_a"].sum() / 10_000.0
            # Geometría unida del tramo inundado por predio (para capa gráfica)
            log("   Uniendo geometrías de intersección por predio…")
            afectados_inter = inter.dissolve(by="_pid").reset_index()
            afectados_inter = afectados_inter.merge(
                candidatos.drop(columns=["geometry"]), on="_pid", how="left"
            )
        else:
            areas = pd.Series(dtype="float64")
            afectados_inter = None

        afectados = candidatos.copy()
        afectados["area_predio_ha"] = afectados.geometry.area / 10_000.0
        afectados["area_inundada_ha"] = afectados["_pid"].map(areas).fillna(0.0)
        afectados["pct_inundado"] = np.where(
            afectados["area_predio_ha"] > 0,
            (afectados["area_inundada_ha"] / afectados["area_predio_ha"]) * 100.0,
            0.0,
        )
        log(f"   → Áreas calculadas en {time.time() - t_area:.1f} s")

    afectados["tipo_afectacion"] = "Predio intersecta inundación"
    if len(afectados):
        afectados["area_predio_ha"] = afectados["area_predio_ha"].round(4)
        afectados["area_inundada_ha"] = afectados["area_inundada_ha"].round(4)
        afectados["pct_inundado"] = afectados["pct_inundado"].round(2)

    n_predios = len(afectados)
    ha_inund_predios = float(afectados["area_inundada_ha"].sum()) if n_predios else 0.0
    log(f"   → Predios afectados: {n_predios:,} · Área inundada en predios: {ha_inund_predios:,.2f} ha")

    # ---- 6. Puntos ↔ predios afectados ----
    _prog(78, "Relacionando puntos bovinos con predios afectados…")
    log("⑧ Relacionando puntos bovinos con predios afectados…")
    cols_join = ["_pid", "geometry"]
    if col_codigo:
        cols_join.append(col_codigo)
    if col_uuid:
        cols_join.append(col_uuid)
    if "area_inundada_ha" in afectados.columns:
        cols_join.append("area_inundada_ha")
    if "area_predio_ha" in afectados.columns:
        cols_join.append("area_predio_ha")
    if "pct_inundado" in afectados.columns:
        cols_join.append("pct_inundado")

    predios_join = afectados[cols_join].copy() if n_predios else afectados
    rename_map = {}
    if col_codigo:
        rename_map[col_codigo] = "codigo_predio"
    if col_uuid:
        rename_map[col_uuid] = "uuid_predio"
    if "area_inundada_ha" in predios_join.columns:
        rename_map["area_inundada_ha"] = "area_inund_predio_ha"
    if "area_predio_ha" in predios_join.columns:
        rename_map["area_predio_ha"] = "area_total_predio_ha"
    predios_join = predios_join.rename(columns=rename_map)

    if n_predios > 0:
        pts_en_predio = gpd.sjoin(
            pts,
            predios_join,
            how="inner",
            predicate="intersects",
        )
        if "index_right" in pts_en_predio.columns:
            pts_en_predio = pts_en_predio.drop(columns=["index_right"])
        # Un punto puede caer en predios solapados: conservar el de mayor área inundada
        if "area_inund_predio_ha" in pts_en_predio.columns and len(pts_en_predio):
            pts_en_predio = (
                pts_en_predio.sort_values("area_inund_predio_ha", ascending=False)
                .drop_duplicates(subset=["_ptid"])
            )
        else:
            pts_en_predio = pts_en_predio.drop_duplicates(subset=["_ptid"])
        pts_en_predio["tipo_punto"] = "en_predio_afectado"
        pts_en_predio["tipo_punto_desc"] = TIPOS_PUNTO["en_predio_afectado"]
    else:
        pts_en_predio = gpd.GeoDataFrame(columns=list(pts.columns) + ["tipo_punto"], crs=pts.crs)

    ids_en_predio_afec = set(pts_en_predio["_ptid"].tolist()) if len(pts_en_predio) else set()
    log(f"   → Puntos dentro de predios afectados: {len(ids_en_predio_afec):,}")

    # ---- 7. Puntos en inundación sin catastro ----
    _prog(85, "Buscando puntos en inundación sin catastro…")
    log("⑨ Identificando puntos en inundación sin polígono catastral…")
    # sjoin contra piezas de inundación (rápido), NO contra multipolígono disuelto
    pts_en_flood = gpd.sjoin(
        pts,
        flood[["_fid", "geometry"]],
        how="inner",
        predicate="intersects",
    )
    if "index_right" in pts_en_flood.columns:
        pts_en_flood = pts_en_flood.drop(columns=["index_right"])
    pts_en_flood = pts_en_flood.drop_duplicates(subset=["_ptid"])
    ids_en_flood = set(pts_en_flood["_ptid"].tolist())
    log(f"   → Puntos que caen sobre inundación: {len(ids_en_flood):,}")

    # ¿Qué puntos tienen algún predio catastral?
    # Solo los que están en inundación y aún no están en predio afectado
    candidatos_huerfanos = pts[pts["_ptid"].isin(ids_en_flood - ids_en_predio_afec)].copy()
    if len(candidatos_huerfanos) and len(predios_bbox):
        # Solo buscar catastro en el bbox de inundación (no en 1.3 M de todo el país)
        con_catastro = gpd.sjoin(
            candidatos_huerfanos,
            predios_bbox[["_pid", "geometry"]],
            how="inner",
            predicate="intersects",
        )
        ids_con_catastro = set(con_catastro["_ptid"].tolist())
    else:
        ids_con_catastro = set()

    ids_sin_catastro = (ids_en_flood - ids_en_predio_afec) - ids_con_catastro
    log(f"   → Puntos en inundación SIN catastro: {len(ids_sin_catastro):,}")

    if ids_sin_catastro:
        pts_huerfanos = pts[pts["_ptid"].isin(ids_sin_catastro)].copy()
        pts_huerfanos["tipo_punto"] = "en_inundacion_sin_catastro"
        pts_huerfanos["tipo_punto_desc"] = TIPOS_PUNTO["en_inundacion_sin_catastro"]
        pts_huerfanos["codigo_predio"] = None
        pts_huerfanos["uuid_predio"] = None
        pts_huerfanos["area_inund_predio_ha"] = np.nan
        pts_huerfanos["area_total_predio_ha"] = np.nan
        pts_huerfanos["pct_inundado"] = np.nan
    else:
        pts_huerfanos = gpd.GeoDataFrame(columns=["geometry"], crs=pts.crs)

    # Unir puntos afectados
    piezas = [g for g in (pts_en_predio, pts_huerfanos) if len(g)]
    if piezas:
        # Alinear columnas
        all_cols = sorted(set().union(*[set(p.columns) for p in piezas]))
        piezas_al = []
        for p in piezas:
            for c in all_cols:
                if c not in p.columns:
                    p = p.copy()
                    p[c] = np.nan if c != "geometry" else None
            piezas_al.append(p[all_cols])
        puntos_afectados = gpd.GeoDataFrame(
            pd.concat(piezas_al, ignore_index=True),
            crs=pts.crs,
        )
        puntos_afectados = puntos_afectados.drop_duplicates(subset=["_ptid"])
    else:
        puntos_afectados = gpd.GeoDataFrame(columns=list(pts.columns), crs=pts.crs)

    n_puntos = len(puntos_afectados)
    if col_anim and col_anim in puntos_afectados.columns:
        animales_totales = float(_num_series(puntos_afectados[col_anim]).sum())
    else:
        animales_totales = 0.0
    log(f"   → Total puntos bovinos afectados: {n_puntos:,}")
    log(f"   → Animales (columna «{col_anim or 'N/D'}»): {animales_totales:,.0f}")

    # Contar puntos por predio
    if n_predios and n_puntos and "_pid" in puntos_afectados.columns:
        conteo = (
            puntos_afectados.dropna(subset=["_pid"])
            .groupby("_pid")
            .agg(
                n_puntos_bovinos=("_ptid", "count"),
                **(
                    { "animales_en_predio": (col_anim, "sum") }
                    if col_anim and col_anim in puntos_afectados.columns
                    else {}
                ),
            )
            .reset_index()
        )
        afectados = afectados.merge(conteo, on="_pid", how="left")
        afectados["n_puntos_bovinos"] = afectados["n_puntos_bovinos"].fillna(0).astype(int)
        if "animales_en_predio" in afectados.columns:
            afectados["animales_en_predio"] = _num_series(afectados["animales_en_predio"]).fillna(0)
        else:
            afectados["animales_en_predio"] = 0
    elif n_predios:
        afectados["n_puntos_bovinos"] = 0
        afectados["animales_en_predio"] = 0

    # ---- 7. Exportar capas ----
    _prog(88, "Exportando capas vectoriales…")
    log("⑩ Exportando capas vectoriales (GeoPackage)…")

    ruta_predios_out = salida / f"predios_afectados_{marca}.gpkg"
    ruta_puntos_out = salida / f"puntos_bovinos_afectados_{marca}.gpkg"
    ruta_inter_out = salida / f"interseccion_inundacion_predios_{marca}.gpkg"
    ruta_excel = salida / f"reporte_afectaciones_inundacion_{marca}.xlsx"

    def _drop_internal(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
        """Quita columnas internas y renombra 'fid' (reservado en GPKG)."""
        out = gdf.copy()
        drop = [c for c in out.columns if c.startswith("_") and c != "geometry"]
        out = out.drop(columns=drop, errors="ignore")
        # GeoPackage usa 'fid' como identificador interno de capa
        if "fid" in out.columns:
            out = out.rename(columns={"fid": "fid_origen"})
        # Evitar columnas duplicadas tras joins
        out = out.loc[:, ~out.columns.duplicated()]
        # Tipos problemáticos para OGR: convertir datetime timezone-aware a naive
        for c in out.columns:
            if c == "geometry":
                continue
            if pd.api.types.is_datetime64_any_dtype(out[c]):
                try:
                    out[c] = pd.to_datetime(out[c]).dt.tz_localize(None)
                except (TypeError, AttributeError, ValueError):
                    out[c] = out[c].astype(str)
        return out

    if n_predios:
        gpd.GeoDataFrame(_drop_internal(afectados), crs=afectados.crs).to_file(
            ruta_predios_out, driver="GPKG", layer="predios_afectados", engine="pyogrio"
        )
        log(f"   ✓ {ruta_predios_out.name}")
        if afectados_inter is not None and len(afectados_inter):
            gpd.GeoDataFrame(_drop_internal(afectados_inter), crs=afectados_inter.crs).to_file(
                ruta_inter_out, driver="GPKG", layer="interseccion", engine="pyogrio"
            )
            log(f"   ✓ {ruta_inter_out.name}")
    else:
        gpd.GeoDataFrame(geometry=[], crs=CRS_METRIC).to_file(
            ruta_predios_out, driver="GPKG", layer="predios_afectados", engine="pyogrio"
        )
        log("   ⚠ Sin predios afectados; se creó capa vacía.")

    if n_puntos:
        gpd.GeoDataFrame(_drop_internal(puntos_afectados), crs=puntos_afectados.crs).to_file(
            ruta_puntos_out, driver="GPKG", layer="puntos_bovinos_afectados", engine="pyogrio"
        )
        log(f"   ✓ {ruta_puntos_out.name}")
    else:
        gpd.GeoDataFrame(geometry=[], crs=CRS_METRIC).to_file(
            ruta_puntos_out, driver="GPKG", layer="puntos_bovinos_afectados", engine="pyogrio"
        )
        log("   ⚠ Sin puntos bovinos afectados; se creó capa vacía.")

    # ---- 8. Excel ----
    _prog(94, "Generando Excel…")
    log("⑪ Generando reporte Excel multi-hoja…")

    resumen_filas = [
        ("Fecha de procesamiento", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("CRS de análisis", CRS_METRIC),
        ("Archivo inundación", str(ruta_inundacion)),
        ("Archivo censo bovino", str(ruta_bovinos)),
        ("Archivo predios catastrales", str(ruta_predios)),
        ("Polígonos de inundación (entrada)", f"{len(flood):,}"),
        ("Puntos censo bovino (entrada)", f"{len(pts):,}"),
        ("Predios catastrales (entrada)", f"{len(predios):,}"),
        ("Área total inundada (ha)", round(area_inund_total_ha, 2)),
        ("Predios catastrales afectados", n_predios),
        ("Área inundada dentro de predios (ha)", round(ha_inund_predios, 2)),
        ("Puntos bovinos afectados (total)", n_puntos),
        (
            "  · En predio catastral afectado",
            int((puntos_afectados.get("tipo_punto") == "en_predio_afectado").sum())
            if n_puntos and "tipo_punto" in puntos_afectados.columns
            else 0,
        ),
        (
            "  · En inundación sin catastro",
            int((puntos_afectados.get("tipo_punto") == "en_inundacion_sin_catastro").sum())
            if n_puntos and "tipo_punto" in puntos_afectados.columns
            else 0,
        ),
        ("Animales posiblemente afectados", int(animales_totales)),
        ("Tiempo de proceso (s)", round(time.time() - t0, 1)),
    ]
    df_resumen = pd.DataFrame(resumen_filas, columns=["Indicador", "Valor"])

    # Predios para Excel (sin geometría)
    if n_predios:
        cols_pred_pref = [
            c
            for c in [
                col_codigo,
                col_uuid,
                "departamen",
                "municipio",
                "numero_pre",
                "area_terre",
                "area_digit",
                "area_predio_ha",
                "area_inundada_ha",
                "pct_inundado",
                "n_puntos_bovinos",
                "animales_en_predio",
                "tipo_afectacion",
                "destinacio",
                "nombre_ges",
                "direccion",
            ]
            if c and c in afectados.columns
        ]
        otras = [
            c
            for c in afectados.columns
            if c not in cols_pred_pref and c != "geometry" and not str(c).startswith("_")
        ]
        df_predios_x = pd.DataFrame(afectados[cols_pred_pref + otras].copy())
        df_predios_x = df_predios_x.sort_values("area_inundada_ha", ascending=False)
    else:
        df_predios_x = pd.DataFrame(
            columns=[
                "codigo",
                "area_predio_ha",
                "area_inundada_ha",
                "pct_inundado",
                "n_puntos_bovinos",
                "animales_en_predio",
            ]
        )

    if n_puntos:
        cols_pt_pref = [
            c
            for c in [
                col_sit,
                "DEPARTAMEN",
                "MUNICIPIO",
                "Depto",
                "CICLO_VACU",
                "LATITUD",
                "LONGITUD",
                col_anim,
                "Suma de HE",
                "Suma de MA",
                "Suma de RE",
                "tipo_punto",
                "tipo_punto_desc",
                "codigo_predio",
                "uuid_predio",
                "area_inund_predio_ha",
                "area_total_predio_ha",
                "pct_inundado",
            ]
            if c and c in puntos_afectados.columns
        ]
        otras_pt = [
            c
            for c in puntos_afectados.columns
            if c not in cols_pt_pref and c != "geometry" and not str(c).startswith("_")
        ]
        df_pts_x = pd.DataFrame(puntos_afectados[cols_pt_pref + otras_pt].copy())
        if col_anim and col_anim in df_pts_x.columns:
            df_pts_x = df_pts_x.sort_values(col_anim, ascending=False)
    else:
        df_pts_x = pd.DataFrame(columns=["CODIGO_SIT", "tipo_punto", "animales"])

    # Hoja solo sin catastro
    if n_puntos and "tipo_punto" in puntos_afectados.columns:
        df_sin_cat = df_pts_x[df_pts_x.get("tipo_punto") == "en_inundacion_sin_catastro"].copy()
    else:
        df_sin_cat = pd.DataFrame()

    # Resumen por departamento (puntos)
    df_por_dpto = pd.DataFrame()
    if n_puntos:
        col_dpto = _col_si_existe(puntos_afectados, ["DEPARTAMEN", "Depto", "departamento"])
        if col_dpto:
            agg_dict: dict[str, Any] = {"_ptid": "count"}
            if col_anim and col_anim in puntos_afectados.columns:
                agg_dict[col_anim] = "sum"
            tmp = puntos_afectados.copy()
            if col_anim and col_anim in tmp.columns:
                tmp[col_anim] = _num_series(tmp[col_anim])
            g = tmp.groupby(col_dpto, dropna=False).agg(agg_dict).reset_index()
            g = g.rename(columns={"_ptid": "puntos_afectados"})
            if col_anim and col_anim in g.columns:
                g = g.rename(columns={col_anim: "animales"})
            df_por_dpto = g.sort_values("puntos_afectados", ascending=False)

    with pd.ExcelWriter(ruta_excel, engine="openpyxl") as writer:
        df_resumen.to_excel(writer, sheet_name="Resumen", index=False)
        df_predios_x.to_excel(writer, sheet_name="Predios_afectados", index=False)
        df_pts_x.to_excel(writer, sheet_name="Puntos_bovinos_afectados", index=False)
        df_sin_cat.to_excel(writer, sheet_name="Puntos_sin_catastro", index=False)
        if len(df_por_dpto):
            df_por_dpto.to_excel(writer, sheet_name="Resumen_por_departamento", index=False)

        # Metodología (hoja de lectura para jefatura)
        metodo = pd.DataFrame(
            {
                "Concepto": [
                    "Predio catastral afectado",
                    "Área inundada del predio",
                    "Punto en predio afectado",
                    "Punto en inundación sin catastro",
                    "Animales posiblemente afectados",
                    "CRS de cálculo",
                ],
                "Definición": [
                    "Polígono catastral que intersecta geométricamente el área de inundación.",
                    "Área de la intersección predio ∩ inundación, en hectáreas.",
                    "Punto del censo bovino que cae dentro de un predio afectado "
                    "(aunque el punto no esté sobre el agua).",
                    "Punto del censo que cae sobre la inundación y no está contenido "
                    "en ningún polígono catastral de la capa cargada.",
                    f"Suma de la columna «{col_anim or 'N/D'}» de los puntos afectados.",
                    f"{CRS_METRIC} (MAGNA-SIRGAS Origen Nacional, metros).",
                ],
            }
        )
        metodo.to_excel(writer, sheet_name="Metodologia", index=False)

    log(f"   ✓ {ruta_excel.name}")
    _prog(100, "Completado")
    log(f"✓ Proceso finalizado en {time.time() - t0:.1f} s")
    log(f"   Carpeta de salida: {salida}")

    return {
        "predios_afectados": str(ruta_predios_out),
        "puntos_afectados": str(ruta_puntos_out),
        "interseccion": str(ruta_inter_out) if n_predios and ruta_inter_out.exists() else None,
        "excel": str(ruta_excel),
        "n_predios": n_predios,
        "n_puntos": n_puntos,
        "ha_inundada_predios": ha_inund_predios,
        "area_inund_total_ha": area_inund_total_ha,
        "animales": int(animales_totales),
        "segundos": round(time.time() - t0, 1),
    }


# ===========================================================================
# Interfaz gráfica (ventana del proceso)
# ===========================================================================

class VentanaAfectacionesInundacion:
    """Ventana de escritorio institucional para el análisis de inundaciones."""

    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Afectaciones por inundación — Censo bovino y catastro · USPL / MADR")
        self.root.geometry("900x720")
        self.root.minsize(780, 640)
        self.root.configure(bg=FONDO)

        self.cola: queue.Queue = queue.Queue()
        self.en_ejecucion = False
        self.resultado: dict[str, Any] | None = None

        self.var_inundacion = tk.StringVar()
        self.var_bovinos = tk.StringVar()
        self.var_predios = tk.StringVar()
        self.var_salida = tk.StringVar()

        # Valores por defecto si existen en el disco del usuario
        base = Path(r"E:\MINISTERIO 2026\JULIO\INUNDACIONES")
        if base.exists():
            p_in = base / "inundaciones_llano_julio_2026" / "inundacion_10_12_julio.shp"
            p_bo = base / "predios bovinos" / "predios_bovinos_dentro_departamentos_afectados.shp"
            p_pr = base / "shp predios" / "predios_inundacion_julio_2026.shp"
            if p_in.exists():
                self.var_inundacion.set(str(p_in))
            if p_bo.exists():
                self.var_bovinos.set(str(p_bo))
            if p_pr.exists():
                self.var_predios.set(str(p_pr))
            self.var_salida.set(str(base / "RESULTADOS_AFECTACION"))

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
        style.configure("CardTitle.TLabel", background=BLANCO, foreground=TEXTO,
                        font=("Segoe UI", 10, "bold"))
        style.configure("Muted.TLabel", background=BLANCO, foreground=TEXTO_SUAVE,
                        font=("Segoe UI", 8))
        style.configure("TLabelframe", background=BLANCO, foreground=AZUL_OSCURO,
                        bordercolor=BORDE)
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
        # proporción 2:1:1 visual aproximada
        for child, w in zip(franja.winfo_children(), (2, 1, 1)):
            child.pack_configure(expand=True)

    def _construir_ui(self) -> None:
        self._franja_tricolor(self.root)

        encabezado = tk.Frame(self.root, bg=BLANCO, highlightthickness=0)
        encabezado.pack(fill=tk.X)
        tk.Frame(encabezado, bg=BORDE, height=1).pack(fill=tk.X, side=tk.BOTTOM)
        enc_in = tk.Frame(encabezado, bg=BLANCO, padx=22, pady=12)
        enc_in.pack(fill=tk.X)
        tk.Label(
            enc_in,
            text="Análisis de afectaciones por inundación",
            bg=BLANCO, fg=AZUL_OSCURO, font=("Segoe UI", 14, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            enc_in,
            text="Unidad de Seguimiento de Precios de la Leche · Ministerio de Agricultura y Desarrollo Rural",
            bg=BLANCO, fg=TEXTO_SUAVE, font=("Segoe UI", 9),
            anchor="w",
        ).pack(fill=tk.X)

        cuerpo = ttk.Frame(self.root, padding=16)
        cuerpo.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            cuerpo,
            text=(
                "Cruce espacial de inundación + predios catastrales + censo bovino.\n"
                "Identifica predios y puntos afectados, área inundada por predio y animales "
                "posiblemente impactados. Exporta capas GeoPackage y Excel multi-hoja."
            ),
            style="Sub.TLabel",
            wraplength=840,
            justify=tk.LEFT,
        ).pack(anchor=tk.W, pady=(0, 10))

        # --- Entradas ---
        grp = ttk.LabelFrame(cuerpo, text=" Capas de entrada ", padding=12)
        grp.pack(fill=tk.X, pady=(0, 10))

        self._fila_archivo(
            grp, 0,
            "① Polígonos de inundación (.shp / .gpkg):",
            self.var_inundacion,
            self._elegir_inundacion,
        )
        self._fila_archivo(
            grp, 1,
            "② Puntos censo bovino (.shp / .gpkg):",
            self.var_bovinos,
            self._elegir_bovinos,
        )
        self._fila_archivo(
            grp, 2,
            "③ Polígonos catastrales (.shp / .gpkg):",
            self.var_predios,
            self._elegir_predios,
        )

        # --- Salida ---
        grp2 = ttk.LabelFrame(cuerpo, text=" Carpeta de resultados ", padding=12)
        grp2.pack(fill=tk.X, pady=(0, 10))
        self._fila_archivo(
            grp2, 0,
            "Carpeta donde se guardarán GPKG + Excel:",
            self.var_salida,
            self._elegir_salida,
            es_carpeta=True,
        )

        # --- Notas metodológicas ---
        nota = tk.Frame(cuerpo, bg="#EEF4FB", highlightbackground="#CFE0F1", highlightthickness=1)
        nota.pack(fill=tk.X, pady=(0, 10))
        tk.Label(
            nota,
            text=(
                "Reglas: (1) predio afectado = intersección con inundación · "
                "(2) punto en predio afectado = afectado aunque no caiga sobre el agua · "
                "(3) punto sobre inundación sin catastro = punto afectado (sin predio vinculado)."
            ),
            bg="#EEF4FB", fg=AZUL_PRIMARIO, font=("Segoe UI", 8),
            wraplength=840, justify=tk.LEFT, padx=10, pady=8,
        ).pack(anchor=tk.W)

        # --- Botones ---
        fila_btn = ttk.Frame(cuerpo)
        fila_btn.pack(fill=tk.X, pady=(0, 8))
        self.btn_ejecutar = tk.Button(
            fila_btn,
            text="▶  Ejecutar análisis",
            command=self._iniciar,
            bg=AZUL_PRIMARIO, fg="white",
            activebackground=AZUL_CLARO, activeforeground="white",
            font=("Segoe UI", 10, "bold"),
            relief=tk.FLAT, padx=18, pady=8, cursor="hand2",
        )
        self.btn_ejecutar.pack(side=tk.LEFT)
        self.btn_abrir = tk.Button(
            fila_btn,
            text="Abrir carpeta de resultados",
            command=self._abrir_salida,
            bg=BLANCO, fg=AZUL_PRIMARIO,
            activebackground="#EEF4FB",
            font=("Segoe UI", 9),
            relief=tk.SOLID, bd=1, padx=12, pady=7, cursor="hand2",
            state=tk.DISABLED,
        )
        self.btn_abrir.pack(side=tk.LEFT, padx=(10, 0))

        # --- Progreso ---
        prog_box = tk.Frame(cuerpo, bg=BLANCO, highlightbackground=BORDE, highlightthickness=1)
        prog_box.pack(fill=tk.X, pady=(0, 8))
        tk.Label(
            prog_box, text="Progreso", bg=BLANCO, fg=TEXTO,
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor=tk.W, padx=12, pady=(8, 4))
        self.var_pct = tk.DoubleVar(value=0)
        self.barra = ttk.Progressbar(
            prog_box, variable=self.var_pct, maximum=100,
            style="USPL.Horizontal.TProgressbar",
        )
        self.barra.pack(fill=tk.X, padx=12, pady=(0, 4))
        self.lbl_prog = tk.Label(
            prog_box, text="Esperando…", bg=BLANCO, fg=TEXTO_SUAVE,
            font=("Segoe UI", 8), anchor="w",
        )
        self.lbl_prog.pack(fill=tk.X, padx=12, pady=(0, 8))

        # --- Log ---
        log_box = tk.Frame(cuerpo, bg=BLANCO, highlightbackground=BORDE, highlightthickness=1)
        log_box.pack(fill=tk.BOTH, expand=True)
        tk.Label(
            log_box, text="Registro de ejecución", bg=BLANCO, fg=TEXTO,
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor=tk.W, padx=12, pady=(8, 4))
        self.txt_log = scrolledtext.ScrolledText(
            log_box, height=12, font=("Cascadia Mono", 9),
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
            text="Centro de Procesos USPL  ·  Utilidades  ·  Afectaciones por inundación",
            bg=BLANCO, fg=TEXTO_SUAVE, font=("Segoe UI", 8), padx=14, pady=6,
        ).pack(anchor=tk.W)

    def _fila_archivo(
        self, parent, fila, etiqueta, variable, comando, es_carpeta: bool = False
    ) -> None:
        ttk.Label(parent, text=etiqueta, style="Card.TLabel").grid(
            row=fila * 2, column=0, columnspan=2, sticky="w", pady=(6 if fila else 0, 2)
        )
        entry = ttk.Entry(parent, textvariable=variable, width=90)
        entry.grid(row=fila * 2 + 1, column=0, sticky="ew", padx=(0, 8))
        ttk.Button(
            parent, text="Examinar…", command=comando, style="Secondary.TButton"
        ).grid(row=fila * 2 + 1, column=1, sticky="e")
        parent.columnconfigure(0, weight=1)

    # ------------------------------------------------------------------
    def _elegir_inundacion(self) -> None:
        p = filedialog.askopenfilename(
            title="Polígonos de inundación",
            filetypes=[
                ("Capas vectoriales", "*.shp *.gpkg"),
                ("Shapefile", "*.shp"),
                ("GeoPackage", "*.gpkg"),
                ("Todos", "*.*"),
            ],
        )
        if p:
            self.var_inundacion.set(p)

    def _elegir_bovinos(self) -> None:
        p = filedialog.askopenfilename(
            title="Puntos del censo bovino",
            filetypes=[
                ("Capas vectoriales", "*.shp *.gpkg"),
                ("Shapefile", "*.shp"),
                ("GeoPackage", "*.gpkg"),
                ("Todos", "*.*"),
            ],
        )
        if p:
            self.var_bovinos.set(p)

    def _elegir_predios(self) -> None:
        p = filedialog.askopenfilename(
            title="Polígonos catastrales",
            filetypes=[
                ("Capas vectoriales", "*.shp *.gpkg"),
                ("Shapefile", "*.shp"),
                ("GeoPackage", "*.gpkg"),
                ("Todos", "*.*"),
            ],
        )
        if p:
            self.var_predios.set(p)

    def _elegir_salida(self) -> None:
        p = filedialog.askdirectory(title="Carpeta de resultados")
        if p:
            self.var_salida.set(p)

    def _abrir_salida(self) -> None:
        ruta = self.var_salida.get().strip()
        if ruta and Path(ruta).exists():
            try:
                import os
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
                        messagebox.showinfo(
                            "Análisis completado",
                            (
                                f"Predios afectados: {data['n_predios']:,}\n"
                                f"Puntos bovinos afectados: {data['n_puntos']:,}\n"
                                f"Animales posiblemente afectados: {data['animales']:,}\n"
                                f"Área inundada en predios: {data['ha_inundada_predios']:,.2f} ha\n\n"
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
        inund = self.var_inundacion.get().strip()
        bov = self.var_bovinos.get().strip()
        pred = self.var_predios.get().strip()
        sal = self.var_salida.get().strip()

        faltantes = []
        if not inund or not Path(inund).exists():
            faltantes.append("polígonos de inundación")
        if not bov or not Path(bov).exists():
            faltantes.append("puntos del censo bovino")
        if not pred or not Path(pred).exists():
            faltantes.append("polígonos catastrales")
        if not sal:
            faltantes.append("carpeta de resultados")
        if faltantes:
            messagebox.showwarning(
                "Campos incompletos",
                "Verifique o seleccione:\n• " + "\n• ".join(faltantes),
            )
            return

        self.en_ejecucion = True
        self.btn_ejecutar.configure(state=tk.DISABLED, bg="#B9C6CF")
        self.btn_abrir.configure(state=tk.DISABLED)
        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.delete("1.0", tk.END)
        self.txt_log.configure(state=tk.DISABLED)
        self._set_progreso(0, "Iniciando…")
        self._log("Iniciando análisis de afectaciones por inundación…", "info")

        def worker() -> None:
            try:
                def log_cb(m: str) -> None:
                    tag = "ok" if m.startswith("✓") or "✓" in m[:4] else (
                        "err" if m.startswith("ERROR") or m.startswith("❌") else (
                            "warn" if m.startswith("⚠") else "info"
                        )
                    )
                    self.cola.put(("log", (m, tag)))

                def prog_cb(pct: int, texto: str = "") -> None:
                    self.cola.put(("prog", (pct, texto)))

                res = analizar_afectaciones(
                    inund, bov, pred, sal,
                    log=log_cb, progreso=prog_cb,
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
    # Si se pasa --cli con rutas, modo no interactivo (pruebas / automatización)
    if len(sys.argv) >= 5 and sys.argv[1] == "--cli":
        _, _, inund, bov, pred, *resto = sys.argv
        sal = resto[0] if resto else str(Path(pred).parent / "RESULTADOS_AFECTACION")
        try:
            analizar_afectaciones(inund, bov, pred, sal)
            return 0
        except Exception:
            traceback.print_exc()
            return 1

    app = VentanaAfectacionesInundacion()
    app.ejecutar()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
