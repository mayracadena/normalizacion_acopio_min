"""
Lectura de catastro desde el geopaquete de dos capas (base catastral Colombia).

Contexto
--------
`RECOPILACION_BASE_CATASTRAL_COLOMBIA.gpkg` tiene dos capas complementarias:

  * ``igac_gestores``                        ~11,3 M polígonos, atributos completos
    (departamento, municipio, numero_predial, area_terreno, nombre_gestor, codigo, uuid)
  * ``RECOPILACION_BASE_CATASTRAL_COLOMBIA``  ~427 k polígonos, SOLO codigo + uuid.
    Son los predios que `actualizador_geopaquete.py` insertó porque no existían
    en la capa base.

La columna común y llave del negocio es ``codigo`` (código predial nacional de
30 dígitos). Reglas que implementa este módulo:

1. Las dos capas se unen por ``codigo``; la capa con atributos tiene prioridad.
2. ``igac_gestores`` repite ``codigo`` (una fila por derecho/propietario, con
   geometría idéntica). Si no se colapsa, el área afectada se cuenta varias
   veces. Aquí se deja un solo polígono por código.
3. Los predios que solo están en la capa sin atributos reciben departamento y
   municipio derivados de los 5 primeros dígitos del código (DIVIPOLA),
   cruzados con MGN-DANE.

Rendimiento
-----------
Leer las 11,3 M de geometrías es inviable. Ambas capas tienen índice R-tree,
así que se lee **solo por cajas envolventes** del evento (inundación, incendio):
las geometrías del evento se agrupan en bloques y se hace una lectura por
bloque. Un evento de 2.800 polígonos se resuelve en segundos.
"""

from __future__ import annotations

import warnings
from pathlib import Path
from typing import Any, Callable, Sequence

import numpy as np
import pandas as pd

import geopandas as gpd
import pyogrio
from shapely import force_2d, make_valid

CRS_METRIC = "EPSG:9377"  # MAGNA-SIRGAS Origen Nacional (metros -> ha)

COL_CODIGO = "codigo"
COL_ORIGEN = "origen_capa"
COL_DIVIPOLA = "cod_divipola"

# Nombres típicos del identificador predial en las capas catastrales
CANDIDATOS_CODIGO = [
    "codigo", "CODIGO", "codigo_predial", "numero_predial", "NUMERO_PREDIAL",
    "numero_pre", "NUMERO_PRE", "npn", "NPN", "cod_predial", "COD_PREDIAL",
]
CANDIDATOS_UUID = ["uuid", "UUID"]
CANDIDATOS_DPTO = ["departamento", "DEPARTAMENTO", "departamen", "DEPARTAMEN", "dpto", "DPTO"]
CANDIDATOS_MPIO = ["municipio", "MUNICIPIO", "mpio", "MPIO"]

# Campos de MGN_ADM_MPIO_GRAFICO (DANE) para completar DIVIPOLA
MGN_COD = ["mpio_cdpmp", "MPIO_CDPMP", "mpio_ccnct", "MPIO_CCNCT"]
MGN_DPTO = ["dpto_cnmbr", "DPTO_CNMBR"]
MGN_MPIO = ["mpio_cnmbr", "MPIO_CNMBR"]

NOMBRE_MGN = "MGN_ADM_MPIO_GRAFICO.shp"


def _nada(_msg: str) -> None:
    return None


def _col(df: pd.DataFrame | gpd.GeoDataFrame, candidatos: Sequence[str]) -> str | None:
    """Primera columna de `candidatos` presente en df (sin distinguir mayúsculas)."""
    lower = {str(c).lower(): c for c in df.columns}
    for cand in candidatos:
        if cand in df.columns:
            return cand
        if cand.lower() in lower:
            return lower[cand.lower()]
    return None


# ===========================================================================
# Lectura tolerante a la codificación del shapefile
# ===========================================================================

# Un shapefile guarda sus textos en el .dbf y declara la codificación en el
# .cpg. Cuando el .cpg miente, pyogrio le cree y revienta con UnicodeDecodeError.
# Caso real: los shapefiles de incendios exportados desde GEE escriben el .dbf en
# la página de códigos de DOS (CP437/CP850, donde 0xA5 es «Ñ») pero estampan
# «UTF-8» en el .cpg; el primer municipio con eñe —Saldaña, Tolima— tumba la
# lectura. Orden de respaldo: primero DOS, después Windows, y latin-1 de último
# porque nunca falla pero puede dejar mojibake.
ENCODINGS_RESPALDO = ("cp850", "cp1252", "latin-1")


def leer_vector(
    ruta: str | Path,
    *,
    log: Callable[[str], None] = _nada,
    **kwargs: Any,
) -> gpd.GeoDataFrame:
    """Lee una capa vectorial sin caerse si el .cpg del shapefile miente.

    Intenta primero la codificación que declara el archivo (lo correcto para
    capas bien escritas) y solo si falla la decodificación prueba las de
    respaldo, avisando por el log cuál funcionó. Acepta los mismos argumentos
    que `pyogrio.read_dataframe` (`layer`, `bbox`, `read_geometry`…).
    """
    try:
        return pyogrio.read_dataframe(str(ruta), **kwargs)
    except UnicodeDecodeError as exc:
        fallo = exc

    nombre = Path(ruta).name
    log(
        f"   ⚠ «{nombre}» declara una codificación que no corresponde a su "
        f"contenido ({fallo}). Reintentando…"
    )
    for enc in ENCODINGS_RESPALDO:
        try:
            gdf = pyogrio.read_dataframe(str(ruta), encoding=enc, **kwargs)
        except (UnicodeDecodeError, ValueError):
            continue
        log(f"   ✓ «{nombre}» leído como {enc} (el .cpg dice otra cosa; conviene corregirlo)")
        return gdf

    raise ValueError(
        f"No se pudo decodificar el texto de «{nombre}» con ninguna de las "
        f"codificaciones probadas (declarada, {', '.join(ENCODINGS_RESPALDO)}).\n"
        f"Detalle: {fallo}\n"
        "Abra la capa en QGIS y expórtela de nuevo con codificación UTF-8, o "
        "corrija el archivo .cpg para que declare la codificación real."
    ) from fallo


# ===========================================================================
# Inspección de la fuente
# ===========================================================================

def es_geopaquete(ruta: str | Path) -> bool:
    return str(ruta).lower().endswith(".gpkg")


def listar_capas(ruta: str | Path) -> list[dict[str, Any]]:
    """Capas poligonales de un GeoPackage, con número de registros y campos.

    Devuelve `[]` si la fuente no es un geopaquete o no se puede inspeccionar.
    """
    if not es_geopaquete(ruta) or not Path(ruta).exists():
        return []
    try:
        capas = pyogrio.list_layers(str(ruta))
    except Exception:
        return []

    salida: list[dict[str, Any]] = []
    for fila in capas:
        nombre = str(fila[0])
        tipo = str(fila[1]) if len(fila) > 1 else ""
        if tipo and "polygon" not in tipo.lower():
            continue
        try:
            info = pyogrio.read_info(str(ruta), layer=nombre)
            campos = list(info.get("fields", []))
            n = int(info.get("features", 0) or 0)
            crs = str(info.get("crs") or "")
        except Exception:
            campos, n, crs = [], 0, ""
        salida.append(
            {
                "nombre": nombre,
                "tipo": tipo,
                "registros": n,
                "campos": campos,
                "crs": crs,
                "tiene_codigo": any(
                    str(c).lower() in {x.lower() for x in CANDIDATOS_CODIGO} for c in campos
                ),
                "n_campos": len(campos),
            }
        )
    # Prioridad: primero las capas con más atributos (la base completa manda
    # sobre la de solo codigo/uuid al resolver duplicados por código).
    salida.sort(key=lambda d: (-d["n_campos"], -d["registros"]))
    return salida


def capas_por_defecto(ruta: str | Path) -> list[str]:
    """Capas a usar si el usuario no elige: todas las poligonales con `codigo`."""
    capas = listar_capas(ruta)
    con_codigo = [c["nombre"] for c in capas if c["tiene_codigo"]]
    return con_codigo or [c["nombre"] for c in capas]


# ===========================================================================
# Bloques de lectura (cajas envolventes del evento)
# ===========================================================================

def bloques_de_lectura(
    bounds: np.ndarray | pd.DataFrame,
    *,
    tam_celda: float = 20_000.0,
    margen: float = 100.0,
    max_bloques: int = 1_500,
) -> list[tuple[float, float, float, float]]:
    """Agrupa las cajas envolventes del evento en bloques de lectura.

    Cada geometría se asigna a la celda de una malla regular según el centro de
    su caja; por celda se devuelve la caja que envuelve a sus miembros, con
    `margen` metros de holgura. Si salen demasiados bloques, la celda se duplica
    hasta bajar de `max_bloques` (menos consultas, cada una más grande).
    """
    arr = np.asarray(bounds, dtype="float64")
    if arr.ndim == 1:
        arr = arr.reshape(1, -1)
    arr = arr[np.isfinite(arr).all(axis=1)]
    if len(arr) == 0:
        return []

    celda = float(max(tam_celda, 1.0))
    g = None
    for _ in range(24):
        cx = (arr[:, 0] + arr[:, 2]) / 2.0
        cy = (arr[:, 1] + arr[:, 3]) / 2.0
        ix = np.floor(cx / celda).astype("int64")
        iy = np.floor(cy / celda).astype("int64")
        df = pd.DataFrame(
            {
                "ix": ix, "iy": iy,
                "minx": arr[:, 0], "miny": arr[:, 1],
                "maxx": arr[:, 2], "maxy": arr[:, 3],
            }
        )
        g = df.groupby(["ix", "iy"], sort=False).agg(
            minx=("minx", "min"), miny=("miny", "min"),
            maxx=("maxx", "max"), maxy=("maxy", "max"),
        )
        if len(g) <= max_bloques:
            break
        celda *= 2.0

    return [
        (float(r.minx) - margen, float(r.miny) - margen,
         float(r.maxx) + margen, float(r.maxy) + margen)
        for r in g.itertuples()
    ]


def _bbox_en_crs(
    bbox: tuple[float, float, float, float],
    crs_origen: Any,
    crs_destino: Any,
) -> tuple[float, float, float, float]:
    """Traduce una caja de `crs_origen` a `crs_destino` (para el filtro de pyogrio)."""
    if crs_destino is None or str(crs_origen) == str(crs_destino):
        return bbox
    from shapely.geometry import box

    s = gpd.GeoSeries([box(*bbox)], crs=crs_origen).to_crs(crs_destino)
    minx, miny, maxx, maxy = s.total_bounds
    return (float(minx), float(miny), float(maxx), float(maxy))


# ===========================================================================
# Normalización de una capa catastral
# ===========================================================================

def _normalizar_capa(gdf: gpd.GeoDataFrame, origen: str) -> gpd.GeoDataFrame:
    """Deja la capa con `codigo` estándar, geometría 2D válida y `origen_capa`."""
    out = gdf.copy()

    col_cod = _col(out, CANDIDATOS_CODIGO)
    if col_cod and col_cod != COL_CODIGO:
        out = out.rename(columns={col_cod: COL_CODIGO})
    if COL_CODIGO not in out.columns:
        out[COL_CODIGO] = None

    out[COL_CODIGO] = (
        out[COL_CODIGO]
        .astype("string")
        .str.strip()
        .replace({"": pd.NA, "None": pd.NA, "nan": pd.NA})
    )
    out[COL_ORIGEN] = origen

    # Geometría: 2D, válida, sin vacías (la base trae MultiPolygon Z)
    try:
        out["geometry"] = out.geometry.map(
            lambda g: None if g is None or g.is_empty else make_valid(force_2d(g))
        )
    except Exception:
        pass
    out = out[~out.geometry.isna() & ~out.geometry.is_empty]
    return out


def _clave_dedup(gdf: gpd.GeoDataFrame, origen: str) -> pd.Series:
    """Llave de deduplicación: código si es utilizable, si no uuid, si no la fila."""
    cod = gdf[COL_CODIGO].astype("string").str.strip()
    valido = (cod.notna() & (cod.str.len() >= 5)).fillna(False)

    col_uuid = _col(gdf, CANDIDATOS_UUID)
    if col_uuid:
        uid = gdf[col_uuid].astype("string").str.strip()
    else:
        uid = pd.Series(pd.NA, index=gdf.index, dtype="string")
    uid_ok = (uid.notna() & (uid.str.len() > 0)).fillna(False)

    respaldo = np.where(
        uid_ok.to_numpy(),
        "U:" + uid.fillna("").astype(str),
        "R:" + str(origen) + ":" + gdf.index.astype(str),
    )
    return pd.Series(
        np.where(valido.to_numpy(), "C:" + cod.fillna("").astype(str), respaldo),
        index=gdf.index,
    )


# ===========================================================================
# Carga del catastro que toca un evento
# ===========================================================================

def cargar_catastro_evento(
    ruta: str | Path,
    evento: gpd.GeoDataFrame,
    *,
    capas: Sequence[str] | None = None,
    margen: float = 100.0,
    tam_celda: float = 20_000.0,
    log: Callable[[str], None] = _nada,
    progreso: Callable[[int, int], None] | None = None,
) -> gpd.GeoDataFrame:
    """Carga los predios catastrales que pueden tocar `evento`.

    Parameters
    ----------
    ruta : GeoPackage de dos capas o shapefile catastral.
    evento : capa del evento (inundación / incendio) ya en CRS métrico.
    capas : capas del geopaquete a usar, en orden de prioridad. La primera que
        aporte un `codigo` gana; las siguientes solo suman predios nuevos.

    Returns
    -------
    GeoDataFrame en `CRS_METRIC`, un registro por código predial, con la columna
    `origen_capa` indicando de qué capa salió cada predio.
    """
    ruta = Path(ruta)
    if not ruta.exists():
        raise FileNotFoundError(f"No existe la capa catastral: {ruta}")

    # --- Shapefile / capa simple: comportamiento clásico (lectura completa) ---
    if not es_geopaquete(ruta):
        log(f"   Leyendo capa catastral completa: {ruta.name}")
        gdf = leer_vector(ruta, log=log)
        if gdf.crs is None:
            raise ValueError(f"La capa «{ruta.name}» no tiene sistema de coordenadas (CRS).")
        gdf = _normalizar_capa(gdf, ruta.stem)
        if str(gdf.crs) != CRS_METRIC:
            gdf = gdf.to_crs(CRS_METRIC)
        return _dedup_final(gdf, log)

    # --- GeoPackage: lectura por bloques usando el índice R-tree ---
    capas_uso = list(capas) if capas else capas_por_defecto(ruta)
    if not capas_uso:
        raise ValueError(f"El geopaquete «{ruta.name}» no tiene capas poligonales.")

    if evento.crs is None:
        raise ValueError("La capa del evento no tiene CRS definido.")
    ev = evento if str(evento.crs) == CRS_METRIC else evento.to_crs(CRS_METRIC)
    bloques = bloques_de_lectura(
        ev.geometry.bounds.to_numpy(), tam_celda=tam_celda, margen=margen
    )
    if not bloques:
        return gpd.GeoDataFrame(columns=[COL_CODIGO, COL_ORIGEN, "geometry"], crs=CRS_METRIC)

    area_bloques = sum((b[2] - b[0]) * (b[3] - b[1]) for b in bloques) / 1e6
    log(
        f"   {len(ev):,} geometrías del evento → {len(bloques):,} bloques de lectura "
        f"({area_bloques:,.0f} km² a consultar)"
    )

    total_pasos = max(len(capas_uso) * len(bloques), 1)
    paso = 0
    piezas: list[gpd.GeoDataFrame] = []

    for capa in capas_uso:
        try:
            info = pyogrio.read_info(str(ruta), layer=capa)
            crs_capa = info.get("crs") or CRS_METRIC
        except Exception as exc:
            log(f"   ⚠ No se pudo leer la capa «{capa}»: {exc}")
            continue

        leidas = 0
        trozos_capa: list[gpd.GeoDataFrame] = []
        for bbox in bloques:
            paso += 1
            if progreso:
                progreso(paso, total_pasos)
            try:
                bb = _bbox_en_crs(bbox, CRS_METRIC, crs_capa)
                trozo = pyogrio.read_dataframe(str(ruta), layer=capa, bbox=bb)
            except Exception as exc:
                log(f"   ⚠ Bloque omitido en «{capa}»: {exc}")
                continue
            if len(trozo):
                trozos_capa.append(trozo)
                leidas += len(trozo)

        if not trozos_capa:
            log(f"   · «{capa}»: sin predios en el área del evento")
            continue

        gdf_capa = gpd.GeoDataFrame(
            pd.concat(trozos_capa, ignore_index=True), crs=trozos_capa[0].crs
        )
        gdf_capa = _normalizar_capa(gdf_capa, capa)
        if str(gdf_capa.crs) != CRS_METRIC:
            gdf_capa = gdf_capa.to_crs(CRS_METRIC)

        n_cod = int(gdf_capa[COL_CODIGO].nunique(dropna=True))
        log(f"   · «{capa}»: {leidas:,} registros leídos → {n_cod:,} códigos prediales únicos")
        piezas.append(gdf_capa.reset_index(drop=True))

    if not piezas:
        return gpd.GeoDataFrame(columns=[COL_CODIGO, COL_ORIGEN, "geometry"], crs=CRS_METRIC)

    columnas: list[str] = []
    for p in piezas:
        for c in p.columns:
            if c not in columnas:
                columnas.append(c)
    alineadas = []
    for p in piezas:
        q = p.copy()
        for c in columnas:
            if c not in q.columns:
                q[c] = pd.NA
        alineadas.append(q[columnas])

    with warnings.catch_warnings():
        # Las capas tienen juegos de atributos distintos: al alinearlas quedan
        # columnas vacías y pandas avisa por el dtype resultante. Es esperado.
        warnings.simplefilter("ignore", FutureWarning)
        unido = gpd.GeoDataFrame(pd.concat(alineadas, ignore_index=True), crs=CRS_METRIC)
    return _dedup_final(unido, log)


def _dedup_final(gdf: gpd.GeoDataFrame, log: Callable[[str], None]) -> gpd.GeoDataFrame:
    """Un registro por código predial; la primera capa de la lista manda."""
    if not len(gdf):
        return gdf
    n0 = len(gdf)
    gdf = gdf.reset_index(drop=True)
    claves = []
    for origen, bloque in gdf.groupby(COL_ORIGEN, sort=False):
        claves.append(_clave_dedup(bloque, str(origen)))
    gdf = gdf.copy()
    gdf["_clave"] = pd.concat(claves).reindex(gdf.index)
    gdf = gdf.drop_duplicates(subset=["_clave"], keep="first").drop(columns=["_clave"])
    quitadas = n0 - len(gdf)
    if quitadas:
        log(
            f"   → {quitadas:,} registros repetidos colapsados por código "
            f"(la base repite el predio por cada derecho/propietario)"
        )
    log(f"   → Catastro consolidado: {len(gdf):,} predios únicos")
    if COL_ORIGEN in gdf.columns:
        for origen, n in gdf[COL_ORIGEN].value_counts().items():
            log(f"      · {origen}: {n:,}")
    return gdf.reset_index(drop=True)


# ===========================================================================
# DIVIPOLA para los predios sin atributos
# ===========================================================================

def resolver_ruta_mgn(ruta_catastro: str | Path) -> str | None:
    """Busca MGN_ADM_MPIO_GRAFICO.shp junto al geopaquete catastral."""
    p = Path(ruta_catastro)
    for carpeta in (p.parent, p.parent.parent):
        cand = carpeta / NOMBRE_MGN
        if cand.exists():
            return str(cand)
    return None


def completar_divipola(
    predios: gpd.GeoDataFrame,
    ruta_mgn: str | Path | None,
    *,
    log: Callable[[str], None] = _nada,
) -> gpd.GeoDataFrame:
    """Deriva departamento y municipio del código predial (DIVIPOLA + MGN-DANE).

    Los 5 primeros dígitos del código predial nacional son el código DIVIPOLA del
    municipio (05467 = Antioquia / Montebello). Solo se rellenan los predios que
    vienen sin esos atributos —los de la capa que trae únicamente codigo/uuid—;
    los valores que ya trae la base catastral no se tocan.
    """
    if not len(predios):
        return predios

    out = predios.copy()
    cod = out[COL_CODIGO].astype("string").str.strip()
    divi = cod.str.slice(0, 5)
    divi = divi.where(divi.str.fullmatch(r"\d{5}").fillna(False), pd.NA)
    out[COL_DIVIPOLA] = divi

    col_dpto = _col(out, CANDIDATOS_DPTO)
    col_mpio = _col(out, CANDIDATOS_MPIO)
    if col_dpto is None:
        col_dpto = "departamento"
        out[col_dpto] = pd.NA
    if col_mpio is None:
        col_mpio = "municipio"
        out[col_mpio] = pd.NA

    if not ruta_mgn or not Path(ruta_mgn).exists():
        log("   ⚠ No se encontró MGN_ADM_MPIO_GRAFICO.shp; no se completa DIVIPOLA.")
        return out

    try:
        mgn = leer_vector(ruta_mgn, log=log, read_geometry=False)
    except Exception as exc:
        log(f"   ⚠ No se pudo leer MGN ({exc}); no se completa DIVIPOLA.")
        return out

    c_cod = _col(mgn, MGN_COD)
    c_dpto = _col(mgn, MGN_DPTO)
    c_mpio = _col(mgn, MGN_MPIO)
    if not (c_cod and c_dpto and c_mpio):
        log("   ⚠ MGN sin los campos esperados; no se completa DIVIPOLA.")
        return out

    mapa = mgn[[c_cod, c_dpto, c_mpio]].copy()
    mapa[c_cod] = mapa[c_cod].astype("string").str.strip().str.zfill(5)
    mapa = mapa.drop_duplicates(subset=[c_cod]).set_index(c_cod)

    vacio_d = out[col_dpto].isna() | (out[col_dpto].astype("string").str.strip() == "")
    vacio_m = out[col_mpio].isna() | (out[col_mpio].astype("string").str.strip() == "")

    nom_d = out[COL_DIVIPOLA].map(mapa[c_dpto])
    nom_m = out[COL_DIVIPOLA].map(mapa[c_mpio])
    out.loc[vacio_d, col_dpto] = nom_d[vacio_d]
    out.loc[vacio_m, col_mpio] = nom_m[vacio_m]

    completados = int((vacio_d & nom_d.notna()).sum())
    if completados:
        log(
            f"   → {completados:,} predios sin atributos recibieron "
            f"departamento/municipio por DIVIPOLA"
        )
    sin_divi = int(out[COL_DIVIPOLA].isna().sum())
    if sin_divi:
        log(f"   ⚠ {sin_divi:,} predios sin código DIVIPOLA reconocible")
    return out
