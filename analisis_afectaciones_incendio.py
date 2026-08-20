"""
Análisis de afectaciones por incendio forestal (censo bovino + catastro + cicatrices).

Gemelo de `analisis_afectaciones_inundacion.py`: mismas reglas de negocio, mismos
productos, misma ventana. Cambia la fuente del evento: en vez de polígonos de
inundación entran las cicatrices de incendio (áreas quemadas) compiladas desde
Sentinel-2 / dNBR y puntos de calor.

Integra tres capas vectoriales:
  1. Polígonos de área incendiada (cicatrices)
  2. Puntos del censo bovino
  3. Polígonos catastrales (cobertura parcial)

Reglas de negocio
-----------------
- Predio afectado: el polígono catastral intersecta el área incendiada.
  Se calcula área del predio, área quemada y porcentaje.
- Punto bovino afectado si:
    a) cae dentro de un predio afectado (aunque el punto no esté sobre la
       cicatriz), o
    b) cae sobre el área incendiada y no existe polígono catastral que lo
       contenga (zona sin catastro → el punto representa el predio afectado).
- Productos: capas vectoriales (GeoPackage) + Excel multi-hoja para la jefatura.

Catastro desde el geopaquete de dos capas
-----------------------------------------
La capa catastral puede ser un shapefile (lectura completa) o el geopaquete
`RECOPILACION_BASE_CATASTRAL_COLOMBIA.gpkg`, que trae dos capas complementarias
unidas por la columna `codigo`: `igac_gestores` (con todos los atributos) y
`RECOPILACION_BASE_CATASTRAL_COLOMBIA` (solo codigo/uuid, los predios que la
base no tenía). Ver `catastro_geopaquete.py`: se leen ambas por bloques usando
el índice espacial, se colapsan los códigos repetidos —la base repite el predio
por cada derecho, y sin colapsar el área se contaría varias veces— y a los
predios sin atributos se les deriva departamento y municipio de los 5 primeros
dígitos del código (DIVIPOLA).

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
    from shapely import STRtree, make_valid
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

TIPOS_PUNTO = {
    "en_predio_afectado": "En predio catastral afectado",
    "en_incendio_sin_catastro": "En área incendiada sin polígono catastral",
}

# Campos de la capa de cicatrices (compilado GEE dNBR + focos FIRMS)
CAND_ID_INC = ["id_inc", "ID_INC", "id_incendio", "ID_INCENDIO", "id", "ID"]
CAND_SEV = ["sev_dom", "SEV_DOM", "severidad", "SEVERIDAD"]
CAND_CONF = ["conf", "CONF", "confianza", "CONFIANZA"]
CAND_FGO_INI = ["fgo_ini", "FGO_INI", "fecha_ini", "FECHA_INI"]
CAND_FGO_FIN = ["fgo_fin", "FGO_FIN", "fecha_fin", "FECHA_FIN"]
CAND_FECHA_FOCO = ["fecha_foc", "FECHA_FOC", "fecha_foco"]
CAND_AREA_INC = ["area_ha", "AREA_HA", "ha", "HA"]
CAND_DPTO_INC = ["dpto", "DPTO", "departamento", "DEPARTAMENTO", "DEPARTAMEN"]
CAND_MPIO_INC = ["munic", "MUNIC", "municipio", "MUNICIPIO"]
CAND_FOCOS = ["n_focos", "N_FOCOS", "focos"]
CAND_METODO = ["metodo", "METODO"]


# ===========================================================================
# Utilidades
# ===========================================================================

def _log_print(msg: str) -> None:
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        # Consola heredada de Windows (cp1252): no romper el proceso por el log
        cod = getattr(sys.stdout, "encoding", None) or "ascii"
        print(msg.encode(cod, errors="replace").decode(cod), flush=True)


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
    lower = {str(c).lower(): c for c in df.columns}
    for cand in candidatos:
        if cand in df.columns:
            return cand
        if cand.lower() in lower:
            return lower[cand.lower()]
    return None


def _num_series(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce").fillna(0)

def _codigo_texto(s: pd.Series) -> pd.Series:
    """CODIGO_SIT como texto limpio: 1193860.0 → «1193860», vacíos → «»."""
    num = pd.to_numeric(s, errors="coerce")
    txt = s.astype("string").str.strip().fillna("")
    # Los códigos llegan como float en unas bases y como entero en otras;
    # sin esto el Excel mostraría «1193860.0».
    entero = num.notna() & (num % 1 == 0)
    txt = txt.mask(entero, num.where(entero).astype("Int64").astype("string"))
    return txt.fillna("").replace({"<NA>": "", "nan": "", "None": ""})


def _juntar_codigos(serie: pd.Series) -> str:
    """Lista ordenada y sin repetir de los CODIGO_SIT de un predio."""
    vistos = {str(x).strip() for x in serie if str(x).strip() not in ("", "<NA>", "nan", "None")}
    # Orden natural: los códigos son numéricos, así «999» va antes que «1000»
    return "; ".join(sorted(vistos, key=lambda v: (len(v), v)))



def _interseccion_strtree(
    predios_lote: gpd.GeoDataFrame,
    fuego_geo: gpd.GeoDataFrame,
) -> gpd.GeoDataFrame:
    """Respaldo rápido: interseca cada predio solo con cicatrices vecinas (STRtree).

    Devuelve una fila por par (predio, cicatriz), igual que `overlay`, para no
    perder a qué incendio corresponde cada trozo.
    """
    geoms = list(fuego_geo.geometry.values)
    ids = list(fuego_geo["_iid"].values)
    tree = STRtree(geoms)
    filas: list[dict[str, Any]] = []
    for pid, geom in zip(predios_lote["_pid"].tolist(), predios_lote.geometry.values):
        if geom is None or geom.is_empty:
            continue
        idxs = tree.query(geom, predicate="intersects")
        for j in idxs:
            inter = geom.intersection(geoms[int(j)])
            if inter is not None and not inter.is_empty:
                filas.append({"_pid": pid, "_iid": ids[int(j)], "geometry": inter})
    if not filas:
        return gpd.GeoDataFrame(columns=["_pid", "_iid", "geometry"], crs=predios_lote.crs)
    return gpd.GeoDataFrame(filas, crs=predios_lote.crs)


# ===========================================================================
# Motor de análisis
# ===========================================================================

def analizar_afectaciones(
    ruta_incendios: str | Path,
    ruta_bovinos: str | Path,
    ruta_predios: str | Path,
    carpeta_salida: str | Path,
    *,
    capas_predios: list[str] | None = None,
    ruta_mgn: str | Path | None = None,
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
) -> dict[str, Any]:
    """Ejecuta el cruce espacial y escribe productos en carpeta_salida.

    Parameters
    ----------
    ruta_incendios : capa de cicatrices / áreas incendiadas (polígonos).
    ruta_predios : shapefile catastral o geopaquete de dos capas.
    capas_predios : capas del geopaquete a usar, en orden de prioridad. Si se
        omite, se usan todas las capas poligonales que tengan `codigo`, con la
        de más atributos primero.
    ruta_mgn : MGN_ADM_MPIO_GRAFICO.shp para completar departamento y municipio
        de los predios que solo traen código. Si se omite se busca junto al
        geopaquete.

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
    _prog(3, "Cargando áreas incendiadas…")
    log("① Cargando polígonos de área incendiada…")
    fuego = gpd.read_file(ruta_incendios, engine="pyogrio")
    fuego = _asegurar_valido(fuego)
    log(f"   → {len(fuego):,} cicatrices · CRS={fuego.crs}")

    _prog(12, "Cargando censo bovino…")
    log("② Cargando puntos del censo bovino…")
    pts = gpd.read_file(ruta_bovinos, engine="pyogrio")
    pts = _asegurar_valido(pts)
    pts = _puntos_simples(pts)
    log(f"   → {len(pts):,} puntos · CRS={pts.crs}")

    # ---- 2. CRS métrico ----
    _prog(24, "Reproyectando a CRS métrico…")
    log(f"③ Unificando CRS a {CRS_METRIC} para cálculo de áreas…")
    fuego = _a_crs_metrico(fuego, "áreas incendiadas", log)
    pts = _a_crs_metrico(pts, "censo bovino", log)

    # ---- 3. Catastro: solo lo que puede tocar el incendio ----
    _prog(28, "Cargando predios catastrales…")
    log("④ Cargando polígonos catastrales…")

    def _prog_catastro(i: int, n: int) -> None:
        _prog(28 + int(12 * i / max(n, 1)), f"Leyendo catastro… bloque {i}/{n}")

    capas_usadas = list(capas_predios) if capas_predios else None
    if cat.es_geopaquete(ruta_predios):
        if not capas_usadas:
            capas_usadas = cat.capas_por_defecto(ruta_predios)
        log(f"   Geopaquete · capas unidas por «codigo»: {', '.join(capas_usadas)}")
    predios = cat.cargar_catastro_evento(
        ruta_predios,
        fuego,
        capas=capas_usadas,
        log=log,
        progreso=_prog_catastro,
    )
    if not len(predios):
        raise ValueError(
            "No se encontró ningún predio catastral en el área de los incendios. "
            "Verifique la capa catastral y las capas seleccionadas."
        )

    _prog(41, "Completando DIVIPOLA…")
    ruta_mgn_uso = str(ruta_mgn) if ruta_mgn else cat.resolver_ruta_mgn(ruta_predios)
    predios = cat.completar_divipola(predios, ruta_mgn_uso, log=log)
    predios = _asegurar_valido(predios)

    pts = pts.reset_index(drop=True)
    pts["_ptid"] = np.arange(len(pts), dtype=np.int64)
    predios = predios.reset_index(drop=True)
    predios["_pid"] = np.arange(len(predios), dtype=np.int64)

    conteo_origen = (
        predios[cat.COL_ORIGEN].value_counts().to_dict()
        if cat.COL_ORIGEN in predios.columns
        else {}
    )

    col_codigo = _col_si_existe(predios, ["codigo", "CODIGO", "numero_pre", "numero_predial"])
    col_uuid = _col_si_existe(predios, ["uuid", "UUID"])
    col_sit = _col_si_existe(pts, [COL_CODIGO_SIT, "codigo_sit", "CODIGO"])
    col_anim = _col_si_existe(pts, CANDIDATOS_ANIMALES)
    especies = [(c, etiq) for c, etiq in ESPECIES if c in pts.columns]
    if especies:
        log(
            "   Censo con desglose por especie: "
            + ", ".join(etiq for _, etiq in especies)
        )

    # Campos descriptivos de la cicatriz
    col_id_inc = _col_si_existe(fuego, CAND_ID_INC)
    col_sev = _col_si_existe(fuego, CAND_SEV)
    col_conf = _col_si_existe(fuego, CAND_CONF)
    col_ini = _col_si_existe(fuego, CAND_FGO_INI)
    col_fin = _col_si_existe(fuego, CAND_FGO_FIN)
    col_foco = _col_si_existe(fuego, CAND_FECHA_FOCO)
    col_area_inc = _col_si_existe(fuego, CAND_AREA_INC)
    col_dpto_inc = _col_si_existe(fuego, CAND_DPTO_INC)
    col_mpio_inc = _col_si_existe(fuego, CAND_MPIO_INC)
    col_focos = _col_si_existe(fuego, CAND_FOCOS)

    # ---- 4. Preparar cicatrices (SIN disolver: se pierde el vínculo al incendio) ----
    _prog(42, "Preparando áreas incendiadas…")
    log("⑤ Preparando capa de incendios (índice espacial; cada cicatriz conserva su id)…")
    fuego = fuego.reset_index(drop=True)
    fuego["_iid"] = np.arange(len(fuego), dtype=np.int64)
    area_quemada_total_ha = float(fuego.geometry.area.sum() / 10_000.0)
    minx, miny, maxx, maxy = fuego.total_bounds
    margen = 50.0
    log(f"   → {len(fuego):,} cicatrices · área bruta ≈ {area_quemada_total_ha:,.2f} ha")
    log(f"   → Bbox incendios: ({minx:.0f}, {miny:.0f}) – ({maxx:.0f}, {maxy:.0f})")

    # ---- 5. Predios afectados (filtro bbox + sjoin por cicatriz) ----
    _prog(48, "Filtrando predios por bbox de incendios…")
    log("⑥ Identificando predios catastrales afectados…")
    log("   6.1 Filtro por caja envolvente de los incendios…")
    t_sjoin = time.time()
    predios_bbox = predios.cx[minx - margen : maxx + margen, miny - margen : maxy + margen].copy()
    log(
        f"   → Predios en bbox: {len(predios_bbox):,} de {len(predios):,} "
        f"({100.0 * len(predios_bbox) / max(len(predios), 1):.1f} %)  "
        f"[{time.time() - t_sjoin:.1f} s]"
    )

    _prog(55, "Cruce espacial predios × incendios…")
    log("   6.2 Cruce espacial (sjoin por cicatriz, con índice R-tree)…")
    t_sjoin = time.time()
    if len(predios_bbox) == 0:
        candidatos = predios_bbox.copy()
        log("   → Ningún predio cae en el bbox de los incendios")
    else:
        hit = gpd.sjoin(
            predios_bbox,
            fuego[["_iid", "geometry"]],
            how="inner",
            predicate="intersects",
        )
        if "index_right" in hit.columns:
            hit = hit.drop(columns=["index_right"])
        pids = hit["_pid"].unique()
        candidatos = predios[predios["_pid"].isin(pids)].copy()
        log(
            f"   → {len(candidatos):,} predios intersectan el área incendiada  "
            f"[{time.time() - t_sjoin:.1f} s]"
        )

    # ---- 6. Área quemada por predio (overlay en lotes) ----
    _prog(60, "Calculando área quemada por predio…")
    log("⑦ Calculando área quemada por predio (overlay por lotes)…")
    afectados_inter: gpd.GeoDataFrame | None = None
    inter: gpd.GeoDataFrame | None = None
    if len(candidatos) == 0:
        afectados = candidatos.copy()
        for col in ("area_predio_ha", "area_quemada_ha", "pct_quemado"):
            afectados[col] = pd.Series(dtype="float64")
    else:
        t_area = time.time()
        cand_geo = candidatos[["_pid", "geometry"]].copy()
        fuego_geo = fuego[["_iid", "geometry"]].copy()

        tam_lote = 5_000
        piezas_inter: list[gpd.GeoDataFrame] = []
        n_lotes = int(np.ceil(len(cand_geo) / tam_lote))
        for i in range(n_lotes):
            ini, fin = i * tam_lote, min((i + 1) * tam_lote, len(cand_geo))
            lote = cand_geo.iloc[ini:fin]
            _prog(
                60 + int(12 * (i + 1) / max(n_lotes, 1)),
                f"Área quemada lote {i + 1}/{n_lotes}…",
            )
            log(f"   7.{i + 1} Overlay predios {ini + 1:,}–{fin:,} de {len(cand_geo):,}…")
            try:
                inter_lote = gpd.overlay(
                    lote, fuego_geo, how="intersection", keep_geom_type=False
                )
            except Exception as exc_ov:
                log(f"   ⚠ overlay falló ({exc_ov}); usando STRtree en este lote…")
                inter_lote = _interseccion_strtree(lote, fuego_geo)
            if len(inter_lote):
                piezas_inter.append(inter_lote[["_pid", "_iid", "geometry"]])

        if piezas_inter:
            inter = gpd.GeoDataFrame(
                pd.concat(piezas_inter, ignore_index=True), crs=cand_geo.crs
            )
            inter["_a"] = inter.geometry.area
            areas = inter.groupby("_pid", sort=False)["_a"].sum() / 10_000.0
            n_inc_predio = inter.groupby("_pid", sort=False)["_iid"].nunique()
            # Incendio dominante del predio: el que aporta más área quemada
            idx_dom = inter.groupby("_pid", sort=False)["_a"].idxmax()
            dominante = inter.loc[idx_dom, ["_pid", "_iid"]].set_index("_pid")["_iid"]
            log("   Uniendo geometrías de intersección por predio…")
            afectados_inter = inter.dissolve(by="_pid").reset_index()
            afectados_inter = afectados_inter.drop(columns=["_a"], errors="ignore")
            afectados_inter = afectados_inter.merge(
                candidatos.drop(columns=["geometry"]), on="_pid", how="left"
            )
        else:
            areas = pd.Series(dtype="float64")
            n_inc_predio = pd.Series(dtype="int64")
            dominante = pd.Series(dtype="int64")
            afectados_inter = None

        afectados = candidatos.copy()
        afectados["area_predio_ha"] = afectados.geometry.area / 10_000.0
        afectados["area_quemada_ha"] = afectados["_pid"].map(areas).fillna(0.0)
        afectados["pct_quemado"] = np.where(
            afectados["area_predio_ha"] > 0,
            (afectados["area_quemada_ha"] / afectados["area_predio_ha"]) * 100.0,
            0.0,
        )
        afectados["n_incendios"] = afectados["_pid"].map(n_inc_predio).fillna(0).astype(int)
        afectados["_iid_dom"] = afectados["_pid"].map(dominante)
        log(f"   → Áreas calculadas en {time.time() - t_area:.1f} s")

    afectados["tipo_afectacion"] = "Predio intersecta área incendiada"

    # Atributos del incendio dominante sobre el predio
    if len(afectados) and "_iid_dom" in afectados.columns:
        mapa_inc = fuego.set_index("_iid")
        for destino, origen in (
            ("id_incendio", col_id_inc),
            ("severidad_dominante", col_sev),
            ("confianza", col_conf),
            ("fecha_inicio", col_ini),
            ("fecha_fin", col_fin),
            ("fecha_foco", col_foco),
            ("dpto_incendio", col_dpto_inc),
            ("municipio_incendio", col_mpio_inc),
        ):
            if origen and origen in mapa_inc.columns:
                afectados[destino] = afectados["_iid_dom"].map(mapa_inc[origen])

    if len(afectados):
        afectados["area_predio_ha"] = afectados["area_predio_ha"].round(4)
        afectados["area_quemada_ha"] = afectados["area_quemada_ha"].round(4)
        afectados["pct_quemado"] = afectados["pct_quemado"].round(2)

    n_predios = len(afectados)
    ha_quemada_predios = float(afectados["area_quemada_ha"].sum()) if n_predios else 0.0
    log(
        f"   → Predios afectados: {n_predios:,} · "
        f"Área quemada en predios: {ha_quemada_predios:,.2f} ha"
    )

    # ---- 7. Puntos ↔ predios afectados ----
    _prog(78, "Relacionando puntos bovinos con predios afectados…")
    log("⑧ Relacionando puntos bovinos con predios afectados…")
    cols_join = ["_pid", "geometry"]
    for c in (col_codigo, col_uuid):
        if c:
            cols_join.append(c)
    for c in (
        "area_quemada_ha", "area_predio_ha", "pct_quemado", "n_incendios",
        "id_incendio", "severidad_dominante", "confianza",
        "fecha_inicio", "fecha_fin",
    ):
        if c in afectados.columns:
            cols_join.append(c)

    predios_join = afectados[cols_join].copy() if n_predios else afectados
    rename_map: dict[str, str] = {}
    if col_codigo:
        rename_map[col_codigo] = "codigo_predio"
    if col_uuid:
        rename_map[col_uuid] = "uuid_predio"
    if "area_quemada_ha" in predios_join.columns:
        rename_map["area_quemada_ha"] = "area_quemada_predio_ha"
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
        # Un punto puede caer en predios solapados: conservar el de mayor área quemada
        if "area_quemada_predio_ha" in pts_en_predio.columns and len(pts_en_predio):
            pts_en_predio = (
                pts_en_predio.sort_values("area_quemada_predio_ha", ascending=False)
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

    # ---- 8. Puntos sobre la cicatriz sin catastro ----
    _prog(85, "Buscando puntos en área incendiada sin catastro…")
    log("⑨ Identificando puntos en área incendiada sin polígono catastral…")
    pts_en_fuego = gpd.sjoin(
        pts,
        fuego[["_iid", "geometry"]],
        how="inner",
        predicate="intersects",
    )
    if "index_right" in pts_en_fuego.columns:
        pts_en_fuego = pts_en_fuego.drop(columns=["index_right"])
    pts_en_fuego = pts_en_fuego.drop_duplicates(subset=["_ptid"])
    ids_en_fuego = set(pts_en_fuego["_ptid"].tolist())
    log(f"   → Puntos que caen sobre área incendiada: {len(ids_en_fuego):,}")

    candidatos_huerfanos = pts[pts["_ptid"].isin(ids_en_fuego - ids_en_predio_afec)].copy()
    if len(candidatos_huerfanos) and len(predios_bbox):
        con_catastro = gpd.sjoin(
            candidatos_huerfanos,
            predios_bbox[["_pid", "geometry"]],
            how="inner",
            predicate="intersects",
        )
        ids_con_catastro = set(con_catastro["_ptid"].tolist())
    else:
        ids_con_catastro = set()

    ids_sin_catastro = (ids_en_fuego - ids_en_predio_afec) - ids_con_catastro
    log(f"   → Puntos en área incendiada SIN catastro: {len(ids_sin_catastro):,}")

    if ids_sin_catastro:
        pts_huerfanos = pts[pts["_ptid"].isin(ids_sin_catastro)].copy()
        pts_huerfanos["tipo_punto"] = "en_incendio_sin_catastro"
        pts_huerfanos["tipo_punto_desc"] = TIPOS_PUNTO["en_incendio_sin_catastro"]
        pts_huerfanos["codigo_predio"] = None
        pts_huerfanos["uuid_predio"] = None
        pts_huerfanos["area_quemada_predio_ha"] = np.nan
        pts_huerfanos["area_total_predio_ha"] = np.nan
        pts_huerfanos["pct_quemado"] = np.nan
        # Atributos de la cicatriz sobre la que cae el punto
        mapa_pt_inc = pts_en_fuego.set_index("_ptid")["_iid"]
        pts_huerfanos["_iid_dom"] = pts_huerfanos["_ptid"].map(mapa_pt_inc)
        mapa_inc = fuego.set_index("_iid")
        for destino, origen in (
            ("id_incendio", col_id_inc),
            ("severidad_dominante", col_sev),
            ("confianza", col_conf),
            ("fecha_inicio", col_ini),
            ("fecha_fin", col_fin),
        ):
            if origen and origen in mapa_inc.columns:
                pts_huerfanos[destino] = pts_huerfanos["_iid_dom"].map(mapa_inc[origen])
    else:
        pts_huerfanos = gpd.GeoDataFrame(columns=["geometry"], crs=pts.crs)

    # Unir puntos afectados
    piezas = [g for g in (pts_en_predio, pts_huerfanos) if len(g)]
    if piezas:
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
    if col_anim:
        log(f"   → Animales (columna «{col_anim}»): {animales_totales:,.0f}")
    else:
        log(
            "   ⚠ El censo cargado no trae columna de animales (se buscó "
            + ", ".join(f"«{c}»" for c in CANDIDATOS_ANIMALES)
            + "). El reporte saldrá sin conteo de animales."
        )

    # Totales por especie de los puntos afectados
    especies_presentes = [(c, etiq) for c, etiq in especies if c in puntos_afectados.columns]
    totales_especie: dict[str, float] = {}
    for c, etiq in especies_presentes:
        totales_especie[etiq] = float(_num_series(puntos_afectados[c]).sum()) if n_puntos else 0.0
    if totales_especie:
        log(
            "   → Por especie: "
            + " · ".join(f"{etiq} {v:,.0f}" for etiq, v in totales_especie.items())
        )

    # Contar puntos por predio (+ animales y especies acumuladas en el predio)
    columnas_suma: dict[str, str] = {}
    if col_anim and col_anim in puntos_afectados.columns:
        columnas_suma["animales_en_predio"] = col_anim
    for c, etiq in especies_presentes:
        columnas_suma[f"{etiq}_en_predio"] = c

    if n_predios and n_puntos and "_pid" in puntos_afectados.columns:
        base_conteo = puntos_afectados.dropna(subset=["_pid"]).copy()
        # Coercer a numérico antes de sumar: la capa puede traerlas como texto
        for origen in set(columnas_suma.values()):
            base_conteo[origen] = _num_series(base_conteo[origen])
        # Códigos SIT que caen dentro del terreno (trazabilidad predio ↔ censo)
        agg_codigos: dict[str, Any] = {}
        if col_sit and col_sit in base_conteo.columns:
            base_conteo["_sit_txt"] = _codigo_texto(base_conteo[col_sit])
            agg_codigos["codigos_sit"] = ("_sit_txt", _juntar_codigos)
        conteo = (
            base_conteo.groupby("_pid")
            .agg(
                n_puntos_bovinos=("_ptid", "count"),
                **{destino: (origen, "sum") for destino, origen in columnas_suma.items()},
                **agg_codigos,
            )
            .reset_index()
        )
        afectados = afectados.merge(conteo, on="_pid", how="left")
        afectados["n_puntos_bovinos"] = afectados["n_puntos_bovinos"].fillna(0).astype(int)
        for destino in columnas_suma:
            afectados[destino] = _num_series(afectados[destino]).fillna(0)
        if "animales_en_predio" not in afectados.columns:
            afectados["animales_en_predio"] = 0
        if "codigos_sit" in afectados.columns:
            afectados["codigos_sit"] = afectados["codigos_sit"].fillna("")
        # La capa de intersección lleva los mismos datos, para etiquetar en QGIS
        if afectados_inter is not None and len(afectados_inter):
            cols_traza = ["_pid", "n_puntos_bovinos", "animales_en_predio"]
            if "codigos_sit" in afectados.columns:
                cols_traza.append("codigos_sit")
            afectados_inter = afectados_inter.merge(
                afectados[cols_traza], on="_pid", how="left"
            )
    elif n_predios:
        afectados["n_puntos_bovinos"] = 0
        afectados["animales_en_predio"] = 0
        afectados["codigos_sit"] = ""
        for destino in columnas_suma:
            afectados[destino] = 0

    # ---- 9. Resumen por cicatriz ----
    log("⑩ Resumiendo afectación por incendio…")
    df_incendios = _resumen_por_incendio(
        fuego, inter, afectados, puntos_afectados, col_anim,
        columnas={
            "id": col_id_inc, "sev": col_sev, "conf": col_conf,
            "ini": col_ini, "fin": col_fin, "foco": col_foco,
            "area": col_area_inc, "dpto": col_dpto_inc, "mpio": col_mpio_inc,
            "focos": col_focos,
        },
    )

    # ---- 10. Exportar capas ----
    _prog(88, "Exportando capas vectoriales…")
    log("⑪ Exportando capas vectoriales (GeoPackage)…")

    ruta_predios_out = salida / f"predios_afectados_incendio_{marca}.gpkg"
    ruta_puntos_out = salida / f"puntos_bovinos_afectados_incendio_{marca}.gpkg"
    ruta_inter_out = salida / f"interseccion_incendio_predios_{marca}.gpkg"
    ruta_excel = salida / f"reporte_afectaciones_incendio_{marca}.xlsx"

    def _drop_internal(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
        """Quita columnas internas y renombra 'fid' (reservado en GPKG)."""
        out = gdf.copy()
        drop = [c for c in out.columns if str(c).startswith("_") and c != "geometry"]
        out = out.drop(columns=drop, errors="ignore")
        if "fid" in out.columns:
            out = out.rename(columns={"fid": "fid_origen"})
        out = out.loc[:, ~out.columns.duplicated()]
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

    # ---- 11. Excel ----
    _prog(94, "Generando Excel…")
    log("⑫ Generando reporte Excel multi-hoja…")

    resumen_filas = [
        ("Fecha de procesamiento", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("CRS de análisis", CRS_METRIC),
        ("Archivo áreas incendiadas", str(ruta_incendios)),
        ("Archivo censo bovino", str(ruta_bovinos)),
        ("Archivo predios catastrales", str(ruta_predios)),
        ("Capas catastrales usadas", ", ".join(capas_usadas) if capas_usadas else "capa única"),
        ("Cicatrices de incendio (entrada)", f"{len(fuego):,}"),
        ("Puntos censo bovino (entrada)", f"{len(pts):,}"),
        ("Predios catastrales en el área (únicos por código)", f"{len(predios):,}"),
        *[
            (f"  · Predios aportados por «{capa}»", f"{n:,}")
            for capa, n in conteo_origen.items()
        ],
        ("Área total incendiada (ha)", round(area_quemada_total_ha, 2)),
        ("Predios catastrales afectados", n_predios),
        ("Área quemada dentro de predios (ha)", round(ha_quemada_predios, 2)),
        ("Cicatrices que afectan predios o puntos", int(len(df_incendios)) if len(df_incendios) else 0),
        ("Puntos bovinos afectados (total)", n_puntos),
        (
            "  · En predio catastral afectado",
            int((puntos_afectados.get("tipo_punto") == "en_predio_afectado").sum())
            if n_puntos and "tipo_punto" in puntos_afectados.columns
            else 0,
        ),
        (
            "  · En área incendiada sin catastro",
            int((puntos_afectados.get("tipo_punto") == "en_incendio_sin_catastro").sum())
            if n_puntos and "tipo_punto" in puntos_afectados.columns
            else 0,
        ),
        (
            "Animales posiblemente afectados",
            int(animales_totales)
            if col_anim
            else "Sin dato: el censo cargado no trae columna de animales",
        ),
        ("Columna de animales usada", col_anim or "ninguna"),
        *[
            (f"  · Total {etiq}", int(v))
            for etiq, v in totales_especie.items()
        ],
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
                cat.COL_ORIGEN,
                cat.COL_DIVIPOLA,
                "departamento",
                "municipio",
                "numero_predial",
                "area_terreno",
                "area_predio_ha",
                "area_quemada_ha",
                "pct_quemado",
                "n_incendios",
                "id_incendio",
                "severidad_dominante",
                "confianza",
                "fecha_inicio",
                "fecha_fin",
                "fecha_foco",
                "n_puntos_bovinos",
                "codigos_sit",
                "animales_en_predio",
                *[f"{etiq}_en_predio" for _, etiq in especies_presentes],
                "tipo_afectacion",
                "destinacion_economica",
                "nombre_gestor",
                "direccion",
            ]
            if c and c in afectados.columns
        ]
        # La columna del total de animales puede ser también una especie:
        # sin deduplicar quedaría repetida en el Excel.
        cols_pred_pref = list(dict.fromkeys(cols_pred_pref))
        otras = [
            c
            for c in afectados.columns
            if c not in cols_pred_pref and c != "geometry" and not str(c).startswith("_")
        ]
        df_predios_x = pd.DataFrame(afectados[cols_pred_pref + otras].copy())
        df_predios_x = df_predios_x.sort_values("area_quemada_ha", ascending=False)
    else:
        df_predios_x = pd.DataFrame(
            columns=[
                "codigo",
                "area_predio_ha",
                "area_quemada_ha",
                "pct_quemado",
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
                *[c for c, _ in especies_presentes],
                "Suma de HE",
                "Suma de MA",
                "Suma de RE",
                "tipo_punto",
                "tipo_punto_desc",
                "codigo_predio",
                "uuid_predio",
                "area_quemada_predio_ha",
                "area_total_predio_ha",
                "pct_quemado",
                "id_incendio",
                "severidad_dominante",
                "confianza",
                "fecha_inicio",
                "fecha_fin",
            ]
            if c and c in puntos_afectados.columns
        ]
        cols_pt_pref = list(dict.fromkeys(cols_pt_pref))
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
        df_sin_cat = df_pts_x[df_pts_x.get("tipo_punto") == "en_incendio_sin_catastro"].copy()
    else:
        df_sin_cat = pd.DataFrame()

    # Resumen por departamento (puntos)
    df_por_dpto = pd.DataFrame()
    if n_puntos:
        col_dpto = _col_si_existe(puntos_afectados, ["DEPARTAMEN", "Depto", "departamento"])
        if col_dpto:
            tmp = puntos_afectados.copy()
            agg_dict: dict[str, Any] = {"_ptid": "count"}
            renombres_dpto: dict[str, str] = {"_ptid": "puntos_afectados"}
            if col_anim and col_anim in tmp.columns:
                tmp[col_anim] = _num_series(tmp[col_anim])
                agg_dict[col_anim] = "sum"
                renombres_dpto[col_anim] = "animales"
            for c, etiq in especies_presentes:
                if c == col_anim:
                    continue
                tmp[c] = _num_series(tmp[c])
                agg_dict[c] = "sum"
                renombres_dpto[c] = etiq
            g = tmp.groupby(col_dpto, dropna=False).agg(agg_dict).reset_index()
            g = g.rename(columns=renombres_dpto)
            df_por_dpto = g.sort_values("puntos_afectados", ascending=False)

    with pd.ExcelWriter(ruta_excel, engine="openpyxl") as writer:
        df_resumen.to_excel(writer, sheet_name="Resumen", index=False)
        df_predios_x.to_excel(writer, sheet_name="Predios_afectados", index=False)
        df_pts_x.to_excel(writer, sheet_name="Puntos_bovinos_afectados", index=False)
        df_sin_cat.to_excel(writer, sheet_name="Puntos_sin_catastro", index=False)
        if len(df_incendios):
            df_incendios.to_excel(writer, sheet_name="Incendios", index=False)
        if len(df_por_dpto):
            df_por_dpto.to_excel(writer, sheet_name="Resumen_por_departamento", index=False)

        # Metodología (hoja de lectura para jefatura)
        metodo = pd.DataFrame(
            {
                "Concepto": [
                    "Predio catastral afectado",
                    "Área quemada del predio",
                    "Incendio dominante",
                    "Severidad",
                    "Hoja «Incendios»: predios_afectados",
                    "Punto en predio afectado",
                    "Punto en área incendiada sin catastro",
                    "Animales posiblemente afectados",
                    "Desglose por especie",
                    "codigos_sit",
                    "Fuente catastral (origen_capa)",
                    "Predios repetidos por código",
                    "Departamento y municipio por DIVIPOLA",
                    "CRS de cálculo",
                ],
                "Definición": [
                    "Polígono catastral que intersecta geométricamente el área incendiada.",
                    "Área de la intersección predio ∩ cicatriz, en hectáreas. Si varias "
                    "cicatrices tocan el predio, se suman sus trozos.",
                    "Cicatriz que aporta más área quemada dentro del predio. De ella se "
                    "toman severidad, confianza y fechas del predio.",
                    "Severidad dominante de la cicatriz (dNBR). El desglose por clase "
                    "—alta, moderada alta, moderada baja, baja— existe a nivel de cicatriz "
                    "completa, no por predio; se reporta en la hoja «Incendios».",
                    "Predios que toca esa cicatriz. Un predio tocado por varias "
                    "cicatrices se cuenta en cada una, así que la suma de la columna "
                    "no es el total de predios afectados (ese dato está en «Resumen»). "
                    "En cambio el área quemada y los puntos sí están repartidos sin "
                    "repetición y su suma sí cuadra con el total.",
                    "Punto del censo bovino que cae dentro de un predio afectado "
                    "(aunque el punto no esté sobre la cicatriz).",
                    "Punto del censo que cae sobre el área incendiada y no está contenido "
                    "en ningún polígono catastral de la capa cargada.",
                    f"Suma de la columna «{col_anim or 'N/D'}» de los puntos afectados.",
                    (
                        "Columnas «<especie>_en_predio» y su total en el Resumen: "
                        + ", ".join(f"{etiq} = {c}" for c, etiq in especies_presentes)
                        + ". Ojo: «animales_en_predio» repite la especie que se usó "
                        "como total; no sume esa columna con la de su especie."
                    )
                    if especies_presentes
                    else "El censo cargado no trae desglose por especie.",
                    "Códigos SIT del censo bovino que caen dentro del terreno, "
                    "separados por punto y coma. Permite ir del terreno catastral "
                    "a los predios del censo que contiene; el camino inverso está "
                    "en la hoja de puntos, en la columna «codigo_predio». La capa "
                    "de intersección lleva la misma columna para etiquetar en QGIS.",
                    "Capa del geopaquete de la que salió el predio. Las capas se unen "
                    "por la columna «codigo»: la que trae atributos completos tiene "
                    "prioridad y la otra solo aporta predios que no existían en ella.",
                    "La base catastral repite el predio por cada derecho o propietario, "
                    "con la misma geometría. Se deja un solo registro por código, de lo "
                    "contrario el área afectada se contaría varias veces.",
                    "Los 5 primeros dígitos del código predial son el código DIVIPOLA del "
                    "municipio. Con ellos se completan departamento y municipio de los "
                    "predios que solo traen código, cruzando con MGN-DANE.",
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
        "n_incendios": int(len(df_incendios)) if len(df_incendios) else 0,
        "ha_quemada_predios": ha_quemada_predios,
        "area_quemada_total_ha": area_quemada_total_ha,
        "animales": int(animales_totales),
        "capas_catastro": capas_usadas or [],
        "predios_por_capa": conteo_origen,
        "segundos": round(time.time() - t0, 1),
    }


def _resumen_por_incendio(
    fuego: gpd.GeoDataFrame,
    inter: gpd.GeoDataFrame | None,
    afectados: gpd.GeoDataFrame,
    puntos: gpd.GeoDataFrame,
    col_anim: str | None,
    *,
    columnas: dict[str, str | None],
) -> pd.DataFrame:
    """Una fila por cicatriz que afecta predios o puntos del censo."""
    if inter is None or not len(inter):
        return pd.DataFrame()

    base = (
        inter.groupby("_iid")
        .agg(predios_afectados=("_pid", "nunique"), area_quemada_en_predios_ha=("_a", "sum"))
        .reset_index()
    )
    base["area_quemada_en_predios_ha"] = (base["area_quemada_en_predios_ha"] / 10_000.0).round(4)

    # Puntos y animales: se atribuyen a la cicatriz dominante del punto
    if len(puntos) and "_iid_dom" in afectados.columns and "_pid" in puntos.columns:
        pt = puntos.copy()
        mapa_pid_iid = afectados.set_index("_pid")["_iid_dom"]
        iid_pt = pt["_pid"].map(mapa_pid_iid)
        if "_iid_dom" in pt.columns:
            iid_pt = iid_pt.fillna(pt["_iid_dom"])
        pt["_iid_ref"] = iid_pt
        pt = pt.dropna(subset=["_iid_ref"])
        if len(pt):
            agg: dict[str, Any] = {"puntos_bovinos": ("_ptid", "count")}
            if col_anim and col_anim in pt.columns:
                pt[col_anim] = _num_series(pt[col_anim])
                agg["animales"] = (col_anim, "sum")
            g = pt.groupby("_iid_ref").agg(**agg).reset_index()
            g = g.rename(columns={"_iid_ref": "_iid"})
            g["_iid"] = g["_iid"].astype("int64")
            base = base.merge(g, on="_iid", how="left")
    if "puntos_bovinos" not in base.columns:
        base["puntos_bovinos"] = 0
    base["puntos_bovinos"] = base["puntos_bovinos"].fillna(0).astype(int)
    if "animales" in base.columns:
        base["animales"] = _num_series(base["animales"]).astype(int)

    atributos = ["_iid"]
    renombres: dict[str, str] = {}
    for clave, destino in (
        ("id", "id_incendio"), ("dpto", "departamento"), ("mpio", "municipio"),
        ("area", "area_cicatriz_ha"), ("sev", "severidad_dominante"),
        ("conf", "confianza"), ("ini", "fecha_inicio"), ("fin", "fecha_fin"),
        ("foco", "fecha_foco"), ("focos", "n_focos"),
    ):
        origen = columnas.get(clave)
        if origen and origen in fuego.columns:
            atributos.append(origen)
            renombres[origen] = destino
    # Desglose de severidad de la cicatriz completa (no por predio)
    for c in ("ha_alta", "ha_moda", "ha_modb", "ha_baja"):
        if c in fuego.columns:
            atributos.append(c)

    df = fuego[atributos].merge(base, on="_iid", how="inner").rename(columns=renombres)
    df = df.drop(columns=["_iid"]).sort_values("area_quemada_en_predios_ha", ascending=False)
    return df


# ===========================================================================
# Interfaz gráfica (ventana del proceso)
# ===========================================================================

class VentanaAfectacionesIncendio:
    """Ventana de escritorio institucional para el análisis de incendios."""

    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Afectaciones por incendio forestal — Censo bovino y catastro · USPL / MADR")
        self.root.geometry("900x760")
        self.root.minsize(780, 660)
        self.root.configure(bg=FONDO)

        self.cola: queue.Queue = queue.Queue()
        self.en_ejecucion = False
        self.resultado: dict[str, Any] | None = None

        self.var_incendios = tk.StringVar()
        self.var_bovinos = tk.StringVar()
        self.var_predios = tk.StringVar()
        self.var_salida = tk.StringVar()
        self.capas_predios: list[dict[str, Any]] = []

        # Valores por defecto si existen en el disco del usuario
        p_inc = Path(
            r"E:\MINISTERIO 2026\AGOSTO\INCENDIOS\COMPILADO\incendios_areas_colombia.shp"
        )
        if p_inc.exists():
            self.var_incendios.set(str(p_inc))
            self.var_salida.set(str(p_inc.parent.parent / "RESULTADOS_AFECTACION"))

        # Censo: base 2C 2025 con RUV y desglose por especie
        p_bo = Path(
            r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural"
            r"\Mayra Personal\Ministerio de Agricultura\BASE DE PREDIOS"
            r"\BASE PREDIOS 2C 2025\BASE_PREDIOS_2C_2025_GEO_RUV.gpkg"
        )
        if not p_bo.exists():
            p_bo = Path(
                r"E:\MINISTERIO 2026\FEBRERO\ZONAS DE INUNDACION\DATOS PREDIOS BOVINOS C3 2024"
                r"\BASE_PREDIOS_BOVINOS_C3_2024.shp"
            )
        if p_bo.exists():
            self.var_bovinos.set(str(p_bo))

        p_gpkg = Path(
            r"E:\MINISTERIO 2026\MAYO\CODIGO POLIGONOS CATASTRALES"
            r"\RECOPILACION_BASE_CATASTRAL_COLOMBIA.gpkg"
        )
        if p_gpkg.exists():
            self.var_predios.set(str(p_gpkg))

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
            text="Análisis de afectaciones por incendio forestal",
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
                "Cruce espacial de áreas incendiadas + predios catastrales + censo bovino.\n"
                "Identifica predios y puntos afectados, área quemada por predio y animales "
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
            "① Áreas incendiadas / cicatrices (.shp / .gpkg):",
            self.var_incendios,
            self._elegir_incendios,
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

        # --- Capas del geopaquete ---
        self.grp_capas = ttk.LabelFrame(
            cuerpo, text=" Capas del geopaquete catastral ", padding=12
        )
        self.grp_capas.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(
            self.grp_capas,
            text=(
                "Las capas se unen por la columna «codigo»: la primera de la lista manda "
                "en los atributos y las siguientes solo aportan predios que no estén en "
                "ella. Seleccione una o varias (Ctrl + clic)."
            ),
            style="Card.TLabel",
            wraplength=820,
            justify=tk.LEFT,
        ).pack(anchor=tk.W, pady=(0, 6))
        cont_lista = ttk.Frame(self.grp_capas)
        cont_lista.pack(fill=tk.X)
        self.lst_capas = tk.Listbox(
            cont_lista,
            selectmode=tk.EXTENDED,
            height=4,
            exportselection=False,
            font=("Segoe UI", 9),
            bg=BLANCO, fg=TEXTO,
            highlightthickness=1, highlightbackground=BORDE,
            relief=tk.FLAT,
            activestyle="none",
        )
        self.lst_capas.pack(side=tk.LEFT, fill=tk.X, expand=True)
        sb_capas = ttk.Scrollbar(cont_lista, orient=tk.VERTICAL, command=self.lst_capas.yview)
        sb_capas.pack(side=tk.RIGHT, fill=tk.Y)
        self.lst_capas.configure(yscrollcommand=sb_capas.set)
        self._refrescar_capas()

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
        nota = tk.Frame(cuerpo, bg="#FBF3E6", highlightbackground="#EBD9B4", highlightthickness=1)
        nota.pack(fill=tk.X, pady=(0, 10))
        tk.Label(
            nota,
            text=(
                "Reglas: (1) predio afectado = intersección con el área incendiada · "
                "(2) punto en predio afectado = afectado aunque no caiga sobre la cicatriz · "
                "(3) punto sobre área incendiada sin catastro = punto afectado (sin predio vinculado) · "
                "(4) del geopaquete solo se leen los predios que puede tocar el incendio, "
                "unidos por «codigo» y con un solo registro por predio."
            ),
            bg="#FBF3E6", fg=AMBAR, font=("Segoe UI", 8),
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
            text="Centro de Procesos USPL  ·  Utilidades  ·  Afectaciones por incendio forestal",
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
    def _elegir_incendios(self) -> None:
        p = filedialog.askopenfilename(
            title="Áreas incendiadas / cicatrices",
            filetypes=[
                ("Capas vectoriales", "*.shp *.gpkg"),
                ("Shapefile", "*.shp"),
                ("GeoPackage", "*.gpkg"),
                ("Todos", "*.*"),
            ],
        )
        if p:
            self.var_incendios.set(p)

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
                ("Capas vectoriales", "*.gpkg *.shp"),
                ("GeoPackage", "*.gpkg"),
                ("Shapefile", "*.shp"),
                ("Todos", "*.*"),
            ],
        )
        if p:
            self.var_predios.set(p)
            self._refrescar_capas()

    def _refrescar_capas(self) -> None:
        """Lee las capas del geopaquete catastral y las ofrece para selección."""
        self.lst_capas.configure(state=tk.NORMAL)
        self.lst_capas.delete(0, tk.END)
        self.capas_predios = []
        ruta = self.var_predios.get().strip()
        if not ruta or not Path(ruta).exists():
            self.lst_capas.insert(tk.END, "  (seleccione primero la capa catastral)")
            self.lst_capas.configure(state=tk.DISABLED)
            return
        if not cat.es_geopaquete(ruta):
            self.lst_capas.insert(
                tk.END, f"  {Path(ruta).name} — capa única, se lee completa"
            )
            self.lst_capas.configure(state=tk.DISABLED)
            return

        try:
            self.capas_predios = cat.listar_capas(ruta)
        except Exception as exc:
            self.lst_capas.insert(tk.END, f"  No se pudieron leer las capas: {exc}")
            self.lst_capas.configure(state=tk.DISABLED)
            return

        if not self.capas_predios:
            self.lst_capas.insert(tk.END, "  El geopaquete no tiene capas poligonales")
            self.lst_capas.configure(state=tk.DISABLED)
            return

        por_defecto = set(cat.capas_por_defecto(ruta))
        for i, capa in enumerate(self.capas_predios):
            marca = "codigo" if capa["tiene_codigo"] else "sin columna codigo"
            self.lst_capas.insert(
                tk.END,
                f"  {capa['nombre']}  ·  {capa['registros']:,} polígonos  ·  "
                f"{capa['n_campos']} campos  ·  {marca}",
            )
            if capa["nombre"] in por_defecto:
                self.lst_capas.selection_set(i)

    def _capas_seleccionadas(self) -> list[str] | None:
        """Capas elegidas en la lista, en el orden de prioridad mostrado."""
        if not self.capas_predios:
            return None
        idx = self.lst_capas.curselection()
        if not idx:
            return None
        return [self.capas_predios[i]["nombre"] for i in idx]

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
                                f"Cicatrices con afectación: {data['n_incendios']:,}\n"
                                f"Puntos bovinos afectados: {data['n_puntos']:,}\n"
                                f"Animales posiblemente afectados: {data['animales']:,}\n"
                                f"Área quemada en predios: {data['ha_quemada_predios']:,.2f} ha\n\n"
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
        inc = self.var_incendios.get().strip()
        bov = self.var_bovinos.get().strip()
        pred = self.var_predios.get().strip()
        sal = self.var_salida.get().strip()
        capas = self._capas_seleccionadas()

        faltantes = []
        if not inc or not Path(inc).exists():
            faltantes.append("áreas incendiadas")
        if not bov or not Path(bov).exists():
            faltantes.append("puntos del censo bovino")
        if not pred or not Path(pred).exists():
            faltantes.append("polígonos catastrales")
        if not sal:
            faltantes.append("carpeta de resultados")
        if cat.es_geopaquete(pred) and self.capas_predios and not capas:
            faltantes.append("al menos una capa del geopaquete catastral")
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
        self._log("Iniciando análisis de afectaciones por incendio forestal…", "info")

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
                    inc, bov, pred, sal,
                    capas_predios=capas,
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
    # --cli <incendios> <bovinos> <catastro> [salida] [capa1,capa2]
    if len(sys.argv) >= 5 and sys.argv[1] == "--cli":
        _, _, inc, bov, pred, *resto = sys.argv
        sal = resto[0] if resto else str(Path(pred).parent / "RESULTADOS_AFECTACION")
        capas = [c for c in resto[1].split(",") if c.strip()] if len(resto) > 1 else None
        try:
            analizar_afectaciones(inc, bov, pred, sal, capas_predios=capas)
            return 0
        except Exception:
            traceback.print_exc()
            return 1

    app = VentanaAfectacionesIncendio()
    app.ejecutar()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
