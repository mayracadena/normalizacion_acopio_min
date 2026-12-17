"""
Predios bovinos en zonas de sequía (cruce del censo con las zonas suavizadas).

Cruza los polígonos de sequía suavizados del visor (``zonas_sequia_suavizadas.shp``,
isobandas de percentil del SWI) con la base georreferenciada de predios bovinos
(``georreferenciacion_censo_*.gpkg``, un punto por CODIGO_SIT) y arma el libro
``Predios_bovinos_afectacion_sequia_<ámbito>_<ciclo>_<fecha>.xlsx``, con las hojas:

  · Predios afectados        — una fila por CODIGO_SIT dentro de un polígono,
                               con todas las columnas del censo + CLASE_SEQUIA y
                               CATEGORIA_SEQUIA (coloreada con el color del visor).
  · Resumen por categoría    — predios, predios con bovinos y animales por clase.
  · Resumen por departamento — solo si el resultado abarca más de un departamento.
  · Resumen por municipio    — predios por clase y bovinos por municipio.

Las cifras de los resúmenes son fórmulas (COUNTIFS/SUMIFS) contra la hoja de
detalle, igual que el libro de Tolima del 14-12-2026: se pueden rastrear y se
recalculan si se corrige una fila. Se escriben con su valor ya calculado para
que se vean también en visores que no recalculan.

Ámbito
------
Toda Colombia, un departamento o uno o varios municipios de un departamento.
El filtro usa las columnas DEPARTAMENTO y MUNICIPIO de la base de predios (no
la geometría), y se compara sin tildes ni mayúsculas. El municipio siempre va
con su departamento: hay nombres repetidos (p. ej. ALBANIA, BOLÍVAR, LA UNIÓN).

Regla del cruce
---------------
Un predio está afectado si su punto cae dentro (o en el borde) de un polígono
de sequía. Toma la clase de ese polígono. Las clases del visor no se solapan,
pero si un archivo trae polígonos superpuestos el predio se queda con la clase
más severa y se cuenta una sola vez.

Integración con el Centro de Procesos USPL
------------------------------------------
Registrado como proceso tipo "ventana" en la pestaña Utilidades. También corre
por consola:

  python analisis_afectaciones_sequia.py --cli --sequia <shp|gpkg|zip|carpeta>
      --predios <gpkg> --salida <carpeta> [--departamento TOLIMA]
      [--municipio IBAGUE --municipio ESPINAL] [--sin-gpkg]
"""

from __future__ import annotations

import argparse
import json
import os
import queue
import re
import sys
import threading
import time
import traceback
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

import numpy as np
import pandas as pd

try:
    import geopandas as gpd
    import pyogrio
    import shapely
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "Faltan dependencias geoespaciales.\n"
        "Instale con:\n"
        "  pip install geopandas shapely pyogrio\n"
        f"Detalle: {exc}"
    ) from exc

import xlsxwriter

# ---------------------------------------------------------------------------
# Presentación institucional (misma paleta que los otros motores de afectación)
# ---------------------------------------------------------------------------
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

AZUL_ENCABEZADO_EXCEL = "#1F4E78"

# ---------------------------------------------------------------------------
# Clases de sequía del visor (las mismas de sequia_mensual.py). Si el shapefile
# trae su propia «categoria» y «color», mandan los del shapefile.
# ---------------------------------------------------------------------------
CLASES_SEQUIA: dict[int, tuple[str, str]] = {
    6: ("Sequía excepcional · percentil ≤1", "#861c3b"),
    5: ("Sequía extrema · percentil 1–2", "#cf343b"),
    4: ("Sequía severa · percentil 2–5", "#ee6939"),
    3: ("Sequía moderada · percentil 5–10", "#ffad32"),
    2: ("Sequía leve · percentil 10–20", "#ffe15c"),
    1: ("Humedad reducida · percentil 20–30", "#ffffad"),
}

COL_CODIGO = "CODIGO_SIT"
CAND_DEPTO = ["DEPARTAMENTO", "DEPARTAMEN", "DPTO", "NOM_DPTO", "DPTO_CNMBR"]
CAND_MPIO = ["MUNICIPIO", "MPIO", "NOM_MPIO", "MPIO_CNMBR"]
CAND_CICLO = ["CICLO_GEOREFERENCIA", "ciclo", "CICLO"]

# Columnas de animales que se resumen (las que existan en la base).
COL_BOVINOS = "TOTAL_BOVINOS"
ANIMALES_RESUMEN = [
    (COL_BOVINOS, "Total bovinos"),
    ("TOTAL_BUFALINOS", "Total bufalinos"),
    ("TOTAL_ANIMALES_VACUNADOS_AFTOSA", "Total animales vacunados aftosa"),
]

COL_CLASE = "CLASE_SEQUIA"
COL_CATEGORIA = "CATEGORIA_SEQUIA"

HOJA_PREDIOS = "Predios afectados"
HOJA_CATEGORIA = "Resumen por categoría"
HOJA_DEPTO = "Resumen por departamento"
HOJA_MPIO = "Resumen por municipio"

ARCHIVO_AJUSTES = Path(__file__).resolve().parent / "ajustes_usuario.json"
PREFIJO_AJUSTES = "sequia_predios:"


# ===========================================================================
# Utilidades
# ===========================================================================

def _log_print(msg: str) -> None:
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        print(msg.encode("ascii", "replace").decode("ascii"), flush=True)


def normalizar_nombre(texto: Any) -> str:
    """Mayúsculas, sin tildes y con un solo espacio: «Ibagué » → «IBAGUE»."""
    if texto is None or (isinstance(texto, float) and pd.isna(texto)):
        return ""
    s = unicodedata.normalize("NFKD", str(texto))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().upper()


def _col_si_existe(columnas, candidatos: list[str]) -> str | None:
    por_mayus = {str(c).upper(): c for c in columnas}
    for cand in candidatos:
        if cand.upper() in por_mayus:
            return por_mayus[cand.upper()]
    return None


def _sql_texto(valor: str) -> str:
    return "'" + str(valor).replace("'", "''") + "'"


def _texto_archivo(texto: str) -> str:
    """Nombre apto para archivo: sin tildes, espacios → guion bajo."""
    s = unicodedata.normalize("NFKD", texto)
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[^\w\-]+", "_", s)
    return re.sub(r"_+", "_", s).strip("_")


def _titulo_lugar(nombre: str) -> str:
    """«NORTE DE SANTANDER» → «Norte de Santander» (para títulos y archivos)."""
    menores = {"de", "del", "la", "las", "los", "y", "el"}
    palabras = str(nombre).lower().split()
    return " ".join(
        p if (i and p in menores) else p[:1].upper() + p[1:]
        for i, p in enumerate(palabras)
    )


def _color_texto(fondo_hex: str) -> str:
    """Blanco sobre los colores oscuros de la escala, negro sobre los claros."""
    h = fondo_hex.lstrip("#")
    try:
        r, g, b = (int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    except ValueError:
        return "#000000"
    return "#FFFFFF" if (0.2126 * r + 0.7152 * g + 0.0722 * b) < 0.45 else "#000000"


def _letra(col: int) -> str:
    return xlsxwriter.utility.xl_col_to_name(col)


def _hoja_ref(nombre: str) -> str:
    return "'" + nombre.replace("'", "''") + "'"


# ===========================================================================
# Lectura de entradas
# ===========================================================================

def resolver_capa_sequia(ruta: str | Path) -> Path:
    """Acepta el .shp, un .gpkg, el .zip que entrega el visor o la carpeta."""
    p = Path(ruta)
    if p.is_dir():
        shps = sorted(p.glob("*.shp")) or sorted(p.rglob("*.shp"))
        preferidos = [s for s in shps if "sequia" in s.stem.lower()]
        if not (preferidos or shps):
            raise FileNotFoundError(f"La carpeta no tiene ningún .shp: {p}")
        return (preferidos or shps)[0]
    if not p.exists():
        raise FileNotFoundError(f"No existe la capa de sequía: {p}")
    return p


def leer_metadatos_sequia(ruta: Path) -> dict[str, str]:
    """Ejecución y territorio del LEEME.txt que acompaña la exportación del visor."""
    datos: dict[str, str] = {}
    carpeta = ruta.parent if ruta.suffix.lower() != ".zip" else ruta.with_suffix("")
    for leeme in (carpeta / "LEEME.txt", ruta.parent / "LEEME.txt"):
        if leeme.is_file():
            try:
                texto = leeme.read_text(encoding="utf-8", errors="replace")
            except OSError:
                break
            for linea in texto.splitlines():
                if ":" in linea:
                    clave, valor = linea.split(":", 1)
                    clave = normalizar_nombre(clave)
                    if clave in ("EJECUCION", "TERRITORIO"):
                        datos[clave.lower()] = valor.strip()
            break
    return datos


def leer_zonas_sequia(ruta: str | Path, log: Callable[[str], None] = _log_print) -> tuple[gpd.GeoDataFrame, dict[int, tuple[str, str]], str]:
    """Polígonos con «clase» y el catálogo clase → (categoría, color)."""
    p = resolver_capa_sequia(ruta)
    zonas = gpd.read_file(p)
    if zonas.empty:
        raise ValueError(f"La capa de sequía no tiene polígonos: {p.name}")
    col_clase = _col_si_existe(zonas.columns, ["clase", "CLASE", "class"])
    if not col_clase:
        raise ValueError(
            f"La capa {p.name} no tiene la columna «clase». Columnas: "
            + ", ".join(c for c in zonas.columns if c != "geometry")
        )
    col_cat = _col_si_existe(zonas.columns, ["categoria", "CATEGORIA", "categoría"])
    col_color = _col_si_existe(zonas.columns, ["color", "COLOR"])
    col_banda = _col_si_existe(zonas.columns, ["banda", "BANDA"])

    zonas = zonas[zonas.geometry.notna() & ~zonas.geometry.is_empty].copy()
    zonas["_clase"] = pd.to_numeric(zonas[col_clase], errors="coerce")
    zonas = zonas[zonas["_clase"].notna()].copy()
    zonas["_clase"] = zonas["_clase"].astype(int)

    invalidas = ~zonas.geometry.is_valid
    if invalidas.any():
        log(f"⚠ {int(invalidas.sum())} polígonos de sequía inválidos: se reparan con make_valid.")
        zonas.loc[invalidas, "geometry"] = zonas.loc[invalidas, "geometry"].make_valid()
    if zonas.crs is None:
        log("⚠ La capa de sequía no declara CRS; se asume WGS84 (EPSG:4326).")
        zonas = zonas.set_crs("EPSG:4326")

    catalogo = dict(CLASES_SEQUIA)
    for clase, grupo in zonas.groupby("_clase"):
        nombre, color = catalogo.get(clase, (f"Clase {clase}", "#BFBFBF"))
        if col_cat and grupo[col_cat].notna().any():
            nombre = str(grupo[col_cat].dropna().iloc[0])
        if col_color and grupo[col_color].notna().any():
            color = str(grupo[col_color].dropna().iloc[0])
        catalogo[int(clase)] = (nombre, color)

    banda = ""
    if col_banda and zonas[col_banda].notna().any():
        banda = ", ".join(sorted(str(b) for b in zonas[col_banda].dropna().unique()))
    return zonas[["_clase", "geometry"]], catalogo, banda


def listar_ambitos(ruta_predios: str | Path) -> pd.DataFrame:
    """Predios por (departamento, municipio), leyendo solo esas dos columnas."""
    info = pyogrio.read_info(str(ruta_predios))
    campos = list(info["fields"])
    col_d = _col_si_existe(campos, CAND_DEPTO)
    col_m = _col_si_existe(campos, CAND_MPIO)
    if not col_d or not col_m:
        raise ValueError(
            "La base de predios no tiene columnas de departamento y municipio "
            f"(se buscó {CAND_DEPTO[0]} y {CAND_MPIO[0]})."
        )
    df = pyogrio.read_dataframe(str(ruta_predios), columns=[col_d, col_m], read_geometry=False)
    df.columns = ["DEPARTAMENTO", "MUNICIPIO"]
    df = df.fillna("(SIN DATO)")
    return (
        df.groupby(["DEPARTAMENTO", "MUNICIPIO"]).size().rename("predios").reset_index()
        .sort_values(["DEPARTAMENTO", "MUNICIPIO"]).reset_index(drop=True)
    )


def resolver_ambito(
    ambitos: pd.DataFrame, departamento: str | None, municipios: list[str] | None
) -> tuple[str | None, list[str]]:
    """Traduce lo que escribe el usuario a los nombres exactos de la base."""
    if not departamento:
        if municipios:
            raise ValueError("Para filtrar por municipio indique también el departamento.")
        return None, []
    deptos = {normalizar_nombre(d): d for d in ambitos["DEPARTAMENTO"].unique()}
    clave = normalizar_nombre(departamento)
    if clave not in deptos:
        parecidos = [d for k, d in deptos.items() if clave in k or k in clave]
        raise ValueError(
            f"El departamento «{departamento}» no está en la base de predios."
            + (f" ¿Quiso decir {', '.join(parecidos)}?" if parecidos else "")
        )
    depto = deptos[clave]
    if not municipios:
        return depto, []
    del_depto = ambitos.loc[ambitos["DEPARTAMENTO"] == depto, "MUNICIPIO"]
    mpios = {normalizar_nombre(m): m for m in del_depto.unique()}
    exactos, faltan = [], []
    for m in municipios:
        k = normalizar_nombre(m)
        if k in mpios:
            if mpios[k] not in exactos:
                exactos.append(mpios[k])
        else:
            faltan.append(m)
    if faltan:
        raise ValueError(
            f"Estos municipios no están en {depto} dentro de la base de predios: "
            + ", ".join(faltan)
        )
    return depto, exactos


def leer_predios(
    ruta_predios: str | Path, departamento: str | None, municipios: list[str]
) -> tuple[gpd.GeoDataFrame, str, str]:
    """Lee la base de predios con el filtro de ámbito aplicado en la lectura."""
    info = pyogrio.read_info(str(ruta_predios))
    campos = list(info["fields"])
    col_d = _col_si_existe(campos, CAND_DEPTO)
    col_m = _col_si_existe(campos, CAND_MPIO)
    where = None
    if departamento:
        where = f'"{col_d}" = {_sql_texto(departamento)}'
        if municipios:
            where += f' AND "{col_m}" IN (' + ", ".join(_sql_texto(m) for m in municipios) + ")"
    predios = pyogrio.read_dataframe(str(ruta_predios), where=where)
    if not isinstance(predios, gpd.GeoDataFrame) or predios.geometry is None:
        raise ValueError("La base de predios no tiene geometría de puntos.")
    if predios.crs is None:
        predios = predios.set_crs("EPSG:4326")
    return predios, col_d, col_m


# ===========================================================================
# Cruce
# ===========================================================================

def cruzar(
    predios: gpd.GeoDataFrame,
    zonas: gpd.GeoDataFrame,
    catalogo: dict[int, tuple[str, str]],
) -> gpd.GeoDataFrame:
    """Predios dentro de un polígono, con su clase (la más severa si hay solape).

    Los polígonos del visor tienen miles de vértices y un ``sjoin`` prueba cada
    punto contra el polígono completo (38 s para todo el país). Aquí cada
    polígono se prepara una vez —shapely le arma su propio índice de aristas—
    y se prueban en bloque solo los puntos de su caja: menos de 2 s.
    """
    if zonas.crs != predios.crs:
        zonas = zonas.to_crs(predios.crs)
    geom = predios.geometry
    validos = geom.notna().to_numpy() & ~geom.is_empty.to_numpy()
    # Un punto por predio; si llegara una multiparte se usa su punto representativo
    if not (geom[validos].geom_type == "Point").all():
        geom = geom.where(geom.geom_type == "Point", geom.representative_point())
    x = np.full(len(predios), np.nan)
    y = np.full(len(predios), np.nan)
    x[validos] = geom[validos].x.to_numpy()
    y[validos] = geom[validos].y.to_numpy()

    clase = np.zeros(len(predios), dtype=np.int32)
    # De la clase más severa a la más leve: el primero que gana se queda
    for c, poligono in sorted(zip(zonas["_clase"], zonas.geometry), key=lambda t: -t[0]):
        if poligono is None or poligono.is_empty:
            continue
        x0, y0, x1, y1 = poligono.bounds
        cand = np.flatnonzero((clase == 0) & (x >= x0) & (x <= x1) & (y >= y0) & (y <= y1))
        if cand.size == 0:
            continue
        shapely.prepare(poligono)
        dentro = shapely.intersects_xy(poligono, x[cand], y[cand])
        clase[cand[dentro]] = c

    afectados = predios.loc[clase > 0].copy()
    afectados[COL_CLASE] = clase[clase > 0]
    afectados[COL_CATEGORIA] = afectados[COL_CLASE].map(lambda c: catalogo[c][0])
    return afectados


def _ciclo_de(predios: pd.DataFrame, ruta: Path) -> str:
    col = _col_si_existe(predios.columns, CAND_CICLO)
    if col and predios[col].notna().any():
        return str(predios[col].mode().iloc[0])
    m = re.search(r"C\d-\d{4}", ruta.stem, re.IGNORECASE)
    return m.group(0).upper() if m else ""


def _describir_ambito(departamento: str | None, municipios: list[str]) -> tuple[str, str]:
    """(texto para títulos, texto para el nombre del archivo)."""
    if not departamento:
        return "Colombia", "Colombia"
    d = _titulo_lugar(departamento)
    if not municipios:
        return d, _texto_archivo(d)
    nombres = [_titulo_lugar(m) for m in municipios]
    if len(nombres) == 1:
        return f"{d} – {nombres[0]}", _texto_archivo(f"{d}_{nombres[0]}")
    titulo = f"{d} – {', '.join(nombres)}" if len(nombres) <= 4 else f"{d} – {len(nombres)} municipios"
    return titulo, _texto_archivo(f"{d}_{len(nombres)}_municipios")


# ===========================================================================
# Excel
# ===========================================================================

def _valor(v: Any) -> Any:
    """Valor apto para xlsxwriter: nativos de Python, vacío para NaN/NA."""
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if hasattr(v, "item"):
        v = v.item()
    if isinstance(v, (pd.Timestamp, datetime)):
        return v.strftime("%Y-%m-%d %H:%M:%S") if (v.hour or v.minute) else v.strftime("%Y-%m-%d")
    if isinstance(v, (bytes, bytearray)):
        return v.decode("utf-8", "replace")
    return v


def escribir_excel(
    ruta: Path,
    detalle: pd.DataFrame,
    catalogo: dict[int, tuple[str, str]],
    *,
    titulo: str,
    fuente: str,
    predios_ambito: int,
    ambito_titulo: str,
    col_depto: str | None,
    col_mpio: str | None,
    varios_deptos: bool,
) -> None:
    """Libro con detalle + resúmenes por fórmula, como el de Tolima del 14-12-2026."""
    wb = xlsxwriter.Workbook(
        str(ruta),
        {
            # Hoja por hoja y fila por fila: así 400 000 filas no llenan la memoria.
            "constant_memory": True,
            "strings_to_urls": False,
            "strings_to_formulas": False,
            "strings_to_numbers": False,
            "nan_inf_to_errors": True,
        },
    )
    f_enc = wb.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": AZUL_ENCABEZADO_EXCEL,
        "align": "center", "valign": "vcenter", "text_wrap": True, "border": 1,
    })
    f_titulo = wb.add_format({"bold": True, "font_size": 13})
    f_pequena = wb.add_format({"font_size": 9, "text_wrap": False})
    f_celda = wb.add_format({"border": 1})
    f_num = wb.add_format({"num_format": "#,##0", "border": 1})
    f_pct = wb.add_format({"num_format": "0.0%", "border": 1})
    f_total_txt = wb.add_format({"bold": True, "border": 1})
    f_total_num = wb.add_format({"bold": True, "num_format": "#,##0", "border": 1})
    f_total_pct = wb.add_format({"bold": True, "num_format": "0.0%", "border": 1})
    f_ambito = wb.add_format({"font_size": 9, "bold": True, "num_format": "#,##0"})

    clases = sorted(catalogo, reverse=True)  # de la más severa a la más leve
    f_clase_det, f_clase_res, f_clase_enc = {}, {}, {}
    for c in clases:
        color = catalogo[c][1]
        texto = _color_texto(color)
        f_clase_det[c] = wb.add_format({"bg_color": color, "font_color": texto})
        f_clase_res[c] = wb.add_format({"bg_color": color, "font_color": texto, "border": 1})
        f_clase_enc[c] = wb.add_format({
            "bold": True, "bg_color": color, "font_color": texto, "align": "center",
            "valign": "vcenter", "text_wrap": True, "border": 1,
        })

    columnas = list(detalle.columns)
    n = len(detalle)
    ult = max(n + 1, 2)  # última fila de datos (1-based); 2 si no hay filas
    idx = {c: i for i, c in enumerate(columnas)}

    def rango(col: str) -> str:
        letra = _letra(idx[col])
        return f"{_hoja_ref(HOJA_PREDIOS)}!${letra}$2:${letra}${ult}"

    r_cat = rango(COL_CATEGORIA)
    animales = [(c, e) for c, e in ANIMALES_RESUMEN if c in idx]
    tiene_bov = COL_BOVINOS in idx

    # ---------------------------------------------------- Predios afectados
    ws = wb.add_worksheet(HOJA_PREDIOS)
    muestra = detalle.head(3000)
    for j, col in enumerate(columnas):
        largo = len(str(col))
        if not muestra.empty:
            largos = muestra[col].astype(str).str.len()
            largo = max(largo, int(largos.quantile(0.95)) if len(largos) else 0)
        ws.set_column(j, j, min(max(largo + 2, 9), 45))
    ws.freeze_panes(1, 1)
    ws.autofilter(0, 0, max(n, 1), len(columnas) - 1)
    ws.set_row(0, 32)
    for j, col in enumerate(columnas):
        ws.write(0, j, col, f_enc)

    j_cat = idx[COL_CATEGORIA]
    # Cada columna se prepara una vez con su tipo, para no decidirlo celda a celda
    escritores, valores = [], []
    for col in columnas:
        serie = detalle[col]
        if pd.api.types.is_datetime64_any_dtype(serie):
            serie = serie.dt.strftime("%Y-%m-%d")
        lista = serie.astype(object).where(serie.notna(), None).tolist()
        if pd.api.types.is_numeric_dtype(serie) and not pd.api.types.is_bool_dtype(serie):
            escritores.append(ws.write_number)
        else:
            lista = [v if v is None or isinstance(v, str) else str(_valor(v)) for v in lista]
            escritores.append(ws.write_string)
        valores.append(lista)
    clase_fila = detalle[COL_CLASE].tolist()
    ncol = len(columnas)
    for i in range(n):
        fila = i + 1
        for j in range(ncol):
            v = valores[j][i]
            if v is None or v == "":
                continue
            if j == j_cat:
                ws.write_string(fila, j, v, f_clase_det.get(clase_fila[i]))
            else:
                escritores[j](fila, j, v)
    del valores

    # Conteos ya calculados (valor visible antes de recalcular)
    por_clase = detalle.groupby(COL_CLASE)
    cnt = por_clase.size()
    cnt_bov = (
        detalle[pd.to_numeric(detalle[COL_BOVINOS], errors="coerce") > 0].groupby(COL_CLASE).size()
        if tiene_bov else None
    )
    sumas = {c: pd.to_numeric(detalle[c], errors="coerce").groupby(detalle[COL_CLASE]).sum() for c, _ in animales}

    # ------------------------------------------------ Resumen por categoría
    ws = wb.add_worksheet(HOJA_CATEGORIA)
    encabezados = ["Clase", "Categoría", "N° predios"]
    if tiene_bov:
        encabezados.append("Predios con bovinos (>0)")
    encabezados += [e for _, e in animales]
    encabezados += ["% de predios afectados", "% sobre predios del ámbito"]
    anchos = [8, 38, 12, 16, 14, 14, 18, 14, 14][: len(encabezados)]
    for j, w in enumerate(anchos):
        ws.set_column(j, j, w)
    ws.set_column(len(anchos), len(encabezados) - 1, 14)

    fila_ini = 4                      # fila (0-based) de la primera clase
    fila_tot = fila_ini + len(clases)  # fila (0-based) del total
    exc_tot = fila_tot + 1            # misma fila en notación de Excel
    j_n = 2
    j_pct = len(encabezados) - 2
    j_pct_amb = len(encabezados) - 1
    total_n = int(cnt.sum()) if len(cnt) else 0

    ws.write(0, 0, titulo, f_titulo)
    ws.write(1, 0, fuente, f_pequena)
    ws.write(2, 0, f"Predios bovinos de la base en el ámbito ({ambito_titulo}):", f_pequena)
    ws.write_number(2, 3, predios_ambito, f_ambito)
    ws.set_row(3, 45)
    for j, e in enumerate(encabezados):
        ws.write(3, j, e, f_enc)

    for k, c in enumerate(clases):
        r = fila_ini + k
        exc = r + 1
        nombre = catalogo[c][0]
        ws.write_number(r, 0, c, f_celda)
        ws.write(r, 1, nombre, f_clase_res[c])
        b = f"$B{exc}"
        ws.write_formula(r, j_n, f"=COUNTIFS({r_cat},{b})", f_num, int(cnt.get(c, 0)))
        j = j_n + 1
        if tiene_bov:
            ws.write_formula(
                r, j, f'=COUNTIFS({r_cat},{b},{rango(COL_BOVINOS)},">0")', f_num,
                int(cnt_bov.get(c, 0)),
            )
            j += 1
        for col, _ in animales:
            ws.write_formula(
                r, j, f"=SUMIFS({rango(col)},{r_cat},{b})", f_num, float(sumas[col].get(c, 0)),
            )
            j += 1
        letra_n = _letra(j_n)
        v_pct = (cnt.get(c, 0) / total_n) if total_n else 0
        ws.write_formula(
            r, j_pct, f"=IF(${letra_n}${exc_tot}=0,0,{letra_n}{exc}/${letra_n}${exc_tot})", f_pct, v_pct,
        )
        v_amb = (cnt.get(c, 0) / predios_ambito) if predios_ambito else 0
        ws.write_formula(r, j_pct_amb, f"=IF($D$3=0,0,{letra_n}{exc}/$D$3)", f_pct, v_amb)

    ws.write(fila_tot, 0, "", f_celda)
    ws.write(fila_tot, 1, "TOTAL", f_total_txt)
    totales_cat = [total_n]
    if tiene_bov:
        totales_cat.append(int(cnt_bov.sum()) if len(cnt_bov) else 0)
    totales_cat += [float(sumas[col].sum()) for col, _ in animales]
    for k, v in enumerate(totales_cat):
        j = j_n + k
        L = _letra(j)
        ws.write_formula(fila_tot, j, f"=SUM({L}{fila_ini + 1}:{L}{fila_tot})", f_total_num, v)
    L = _letra(j_pct)
    ws.write_formula(fila_tot, j_pct, f"=SUM({L}{fila_ini + 1}:{L}{fila_tot})", f_total_pct, 1 if total_n else 0)
    L = _letra(j_pct_amb)
    ws.write_formula(
        fila_tot, j_pct_amb, f"=SUM({L}{fila_ini + 1}:{L}{fila_tot})", f_total_pct,
        (total_n / predios_ambito) if predios_ambito else 0,
    )

    notas = [
        "Nota: un predio cuenta una sola vez, con la clase del polígono en que cae su punto. "
        "«% de predios afectados» reparte los predios afectados entre las clases; "
        "«% sobre predios del ámbito» los compara con todos los predios de la base en el ámbito.",
    ]
    vacias = [catalogo[c][0].split(" · ")[0].lower() for c in clases if cnt.get(c, 0) == 0]
    if vacias:
        notas.append(
            f"Las categorías sin predios ({', '.join(vacias)}) aparecen en 0 porque esos "
            f"polígonos no coinciden con puntos del censo en {ambito_titulo}."
        )
    for k, texto in enumerate(notas):
        ws.write(fila_tot + 2 + k, 0, texto, f_pequena)

    # Celdas con el nombre de cada categoría (para los resúmenes de abajo)
    ref_cat = {
        c: f"{_hoja_ref(HOJA_CATEGORIA)}!$B${fila_ini + k + 1}" for k, c in enumerate(clases)
    }

    def hoja_territorial(nombre_hoja: str, claves: list[str], etiquetas: list[str]) -> None:
        tabla = (
            detalle.groupby(claves + [COL_CLASE]).size().unstack(COL_CLASE, fill_value=0)
            .reindex(columns=clases, fill_value=0)
        )
        bov = (
            pd.to_numeric(detalle[COL_BOVINOS], errors="coerce").groupby([detalle[k] for k in claves]).sum()
            if tiene_bov else None
        )
        tabla = tabla.sort_index()
        ws = wb.add_worksheet(nombre_hoja)
        nclaves = len(claves)
        for j in range(nclaves):
            ws.set_column(j, j, 24 if j == nclaves - 1 else 22)
        ws.set_column(nclaves, nclaves + len(clases) + 1, 16)
        ws.freeze_panes(1, nclaves)
        ws.set_row(0, 60)
        for j, e in enumerate(etiquetas):
            ws.write(0, j, e, f_enc)
        for k, c in enumerate(clases):
            ws.write(0, nclaves + k, f"Predios – {catalogo[c][0]}", f_clase_enc[c])
        j_totp = nclaves + len(clases)
        ws.write(0, j_totp, "Total predios afectados", f_enc)
        if tiene_bov:
            ws.write(0, j_totp + 1, "Total bovinos en predios afectados", f_enc)

        rangos_clave = [rango(k) for k in claves]
        for i, (llave, conteos) in enumerate(tabla.iterrows()):
            r = i + 1
            exc = r + 1
            llave = llave if isinstance(llave, tuple) else (llave,)
            criterios = ",".join(
                f"{rangos_clave[j]},${_letra(j)}{exc}" for j in range(nclaves)
            )
            for j, v in enumerate(llave):
                ws.write(r, j, _valor(v), f_celda)
            for k, c in enumerate(clases):
                ws.write_formula(
                    r, nclaves + k, f"=COUNTIFS({criterios},{r_cat},{ref_cat[c]})", f_num,
                    int(conteos[c]),
                )
            L0, L1 = _letra(nclaves), _letra(j_totp - 1)
            ws.write_formula(r, j_totp, f"=SUM({L0}{exc}:{L1}{exc})", f_num, int(conteos.sum()))
            if tiene_bov:
                ws.write_formula(
                    r, j_totp + 1, f"=SUMIFS({rango(COL_BOVINOS)},{criterios})", f_num,
                    float(bov.get(llave if nclaves > 1 else llave[0], 0)),
                )
        r_tot = len(tabla) + 1
        ws.write(r_tot, 0, "TOTAL", f_total_txt)
        for j in range(1, nclaves):
            ws.write(r_tot, j, "", f_total_txt)
        ncols = len(clases) + 1 + (1 if tiene_bov else 0)
        sum_cols = list(tabla.sum().astype(int)) + [int(tabla.values.sum())]
        if tiene_bov:
            sum_cols.append(float(bov.sum()))
        for k in range(ncols):
            j = nclaves + k
            L = _letra(j)
            ws.write_formula(r_tot, j, f"=SUM({L}2:{L}{max(r_tot, 2)})", f_total_num, sum_cols[k])

    if col_depto and col_depto in idx and varios_deptos:
        hoja_territorial(HOJA_DEPTO, [col_depto], ["Departamento"])
    if col_mpio and col_mpio in idx:
        if varios_deptos and col_depto in idx:
            hoja_territorial(HOJA_MPIO, [col_depto, col_mpio], ["Departamento", "Municipio"])
        else:
            hoja_territorial(HOJA_MPIO, [col_mpio], ["Municipio"])

    wb.close()


def _guardar_con_reintento(escribir: Callable[[Path], None], ruta: Path, log: Callable[[str], None]) -> Path:
    """Si el archivo está abierto en Excel/QGIS, guarda con la hora al final."""
    try:
        escribir(ruta)
        return ruta
    except (PermissionError, xlsxwriter.exceptions.FileCreateError):
        alterna = ruta.with_name(f"{ruta.stem}_{datetime.now():%H%M%S}{ruta.suffix}")
        log(f"⚠ {ruta.name} está abierto o bloqueado; se guarda como {alterna.name}.")
        escribir(alterna)
        return alterna


# ===========================================================================
# Proceso completo
# ===========================================================================

def cruzar_sequia_predios(
    ruta_sequia: str | Path,
    ruta_predios: str | Path,
    carpeta_salida: str | Path,
    departamento: str | None = None,
    municipios: list[str] | None = None,
    exportar_gpkg: bool = True,
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
) -> dict[str, Any]:
    t0 = time.time()

    def prog(pct: int, texto: str = "") -> None:
        if progreso:
            progreso(pct, texto)

    ruta_predios = Path(ruta_predios)
    salida = Path(carpeta_salida)
    salida.mkdir(parents=True, exist_ok=True)

    prog(3, "Leyendo zonas de sequía")
    capa = resolver_capa_sequia(ruta_sequia)
    zonas, catalogo, banda = leer_zonas_sequia(capa, log)
    meta = leer_metadatos_sequia(capa)
    log(f"✓ Zonas de sequía: {len(zonas):,} polígonos ({capa.name}"
        + (f", banda {banda}" if banda else "") + ")")
    for c, g in zonas.groupby("_clase"):
        log(f"   · clase {c}: {len(g):,} polígonos — {catalogo[c][0]}")

    prog(10, "Revisando el ámbito")
    ambitos = listar_ambitos(ruta_predios)
    depto, mpios = resolver_ambito(ambitos, departamento, municipios)
    ambito_titulo, ambito_archivo = _describir_ambito(depto, mpios)
    log(f"Ámbito: {ambito_titulo}")

    prog(15, "Leyendo predios bovinos")
    predios, col_d, col_m = leer_predios(ruta_predios, depto, mpios)
    n_ambito = len(predios)
    if n_ambito == 0:
        raise ValueError(f"La base de predios no tiene registros en {ambito_titulo}.")
    log(f"✓ Predios bovinos en el ámbito: {n_ambito:,}")
    if COL_CODIGO in predios.columns:
        dups = int(predios[COL_CODIGO].duplicated().sum())
        if dups:
            log(f"⚠ {dups:,} CODIGO_SIT repetidos en la base: cada fila se cruza por separado.")

    prog(45, "Cruzando puntos con polígonos")
    afectados = cruzar(predios, zonas, catalogo)
    log(f"✓ Predios dentro de zonas de sequía: {len(afectados):,} "
        f"({len(afectados) / n_ambito:.1%} del ámbito)")

    # Orden de lectura: departamento, municipio y CODIGO_SIT (numérico si lo es)
    orden = [c for c in (col_d, col_m) if c and c in afectados.columns]
    if COL_CODIGO in afectados.columns:
        afectados["_orden_sit"] = pd.to_numeric(afectados[COL_CODIGO], errors="coerce")
        orden += ["_orden_sit", COL_CODIGO]
    if orden and not afectados.empty:
        afectados = afectados.sort_values(orden, kind="stable", na_position="last")
    afectados = afectados.drop(columns=["_orden_sit"], errors="ignore")
    detalle = pd.DataFrame(afectados.drop(columns=afectados.geometry.name))

    resumen = detalle.groupby(COL_CLASE).size() if len(detalle) else pd.Series(dtype=int)
    for c in sorted(catalogo, reverse=True):
        log(f"   · {catalogo[c][0]}: {int(resumen.get(c, 0)):,} predios")
    bovinos = float(pd.to_numeric(detalle.get(COL_BOVINOS), errors="coerce").sum()) if COL_BOVINOS in detalle else 0.0
    if COL_BOVINOS in detalle:
        log(f"   · Bovinos en predios afectados: {bovinos:,.0f}")

    ciclo = _ciclo_de(predios, ruta_predios)
    fecha = datetime.now().strftime("%Y%m%d")
    nombre = "_".join(x for x in ("Predios_bovinos_afectacion_sequia", ambito_archivo, ciclo, fecha) if x)
    varios_deptos = bool(col_d and detalle[col_d].nunique() > 1) if len(detalle) else False

    titulo = "Predios bovinos en zonas de sequía suavizadas" + (f" ({banda})" if banda else "") + f" – {ambito_titulo}"
    fuente = (
        f"Fuente: {capa.name}"
        + (f" (ejecución {meta['ejecucion']})" if meta.get("ejecucion") else "")
        + f" cruzada con {ruta_predios.name} ({f'{n_ambito:,}'.replace(',', '.')} predios en el ámbito)"
        + ". Solo se incluyen predios que caen dentro de un polígono de sequía."
    )

    prog(60, "Escribiendo Excel")
    log("Escribiendo Excel…")
    ruta_excel = _guardar_con_reintento(
        lambda r: escribir_excel(
            r, detalle, catalogo,
            titulo=titulo, fuente=fuente, predios_ambito=n_ambito,
            ambito_titulo=ambito_titulo, col_depto=col_d, col_mpio=col_m,
            varios_deptos=varios_deptos,
        ),
        salida / f"{nombre}.xlsx",
        log,
    )
    log(f"✓ Excel: {ruta_excel}")

    ruta_gpkg = None
    if exportar_gpkg and not afectados.empty:
        prog(88, "Exportando capa de puntos")
        capa_pts = afectados.copy()
        capa_pts["COLOR_SEQUIA"] = capa_pts[COL_CLASE].map(lambda c: catalogo[c][1])

        def _escribir_gpkg(r: Path) -> None:
            if r.exists():
                r.unlink()
            capa_pts.to_file(r, layer="predios_sequia", driver="GPKG")

        try:
            ruta_gpkg = _guardar_con_reintento(_escribir_gpkg, salida / f"{nombre}.gpkg", log)
            log(f"✓ Capa de puntos: {ruta_gpkg}")
        except Exception as exc:  # el Excel ya quedó: no se pierde el análisis
            log(f"⚠ No se pudo escribir la capa de puntos: {exc}")

    seg = round(time.time() - t0, 1)
    prog(100, "Completado")
    log(f"✓ Terminado en {seg} s")
    return {
        "ambito": ambito_titulo,
        "predios_ambito": n_ambito,
        "predios_afectados": len(detalle),
        "por_clase": {int(c): int(resumen.get(c, 0)) for c in catalogo},
        "bovinos": bovinos,
        "excel": str(ruta_excel),
        "gpkg": str(ruta_gpkg) if ruta_gpkg else None,
        "segundos": seg,
    }


# ===========================================================================
# Preferencias (comparte ajustes_usuario.json con el Centro de Procesos)
# ===========================================================================

def _leer_ajustes() -> dict[str, Any]:
    try:
        return json.loads(ARCHIVO_AJUSTES.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def _guardar_ajustes(valores: dict[str, Any]) -> None:
    datos = _leer_ajustes()
    datos.update({PREFIJO_AJUSTES + k: v for k, v in valores.items()})
    try:
        ARCHIVO_AJUSTES.write_text(json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8")
    except OSError:
        pass


# ===========================================================================
# Ventana
# ===========================================================================

def _ventana():  # import diferido: la consola y las pruebas no necesitan Tk
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext, ttk

    MODO_PAIS, MODO_DEPTO, MODO_MPIO = "pais", "depto", "mpio"

    class VentanaSequiaPredios:
        def __init__(self) -> None:
            self.root = tk.Tk()
            self.root.title("Predios bovinos en zonas de sequía · USPL / MADR")
            self.root.geometry("920x820")
            self.root.minsize(800, 700)
            self.root.configure(bg=FONDO)

            self.cola: queue.Queue = queue.Queue()
            self.en_ejecucion = False
            self.ambitos: pd.DataFrame | None = None
            self._ruta_ambitos = ""
            self._mpios_lista: list[str] = []

            aj = _leer_ajustes()
            self.var_sequia = tk.StringVar(value=aj.get(PREFIJO_AJUSTES + "sequia", ""))
            self.var_predios = tk.StringVar(value=aj.get(PREFIJO_AJUSTES + "predios", ""))
            self.var_salida = tk.StringVar(value=aj.get(PREFIJO_AJUSTES + "salida", ""))
            self.var_modo = tk.StringVar(value=aj.get(PREFIJO_AJUSTES + "modo", MODO_PAIS))
            self.var_depto = tk.StringVar(value=aj.get(PREFIJO_AJUSTES + "departamento", ""))
            self._mpios_guardados = list(aj.get(PREFIJO_AJUSTES + "municipios", []))
            self.var_gpkg = tk.BooleanVar(value=bool(aj.get(PREFIJO_AJUSTES + "gpkg", True)))

            base = Path(r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural\CONTRATO 20260191\DICIEMBRE")
            if not self.var_predios.get():
                p = base / "sequias tolima" / "toda colombia" / "georreferenciacion_censo_C1-2026_20261216.gpkg"
                if p.exists():
                    self.var_predios.set(str(p))
            if not self.var_sequia.get():
                p = base / "SEQUIAS" / "15-12-2026" / "zonas_sequia_suavizadas" / "zonas_sequia_suavizadas.shp"
                if p.exists():
                    self.var_sequia.set(str(p))
                    self.var_salida.set(str(p.parent.parent))

            self._estilos()
            self._construir()
            self._centrar()
            self._actualizar_modo()
            self._cargar_ambitos()
            self.root.after(120, self._procesar_cola)
            self.root.protocol("WM_DELETE_WINDOW", self._al_cerrar)

        # -------------------------------------------------------------- UI
        def _estilos(self) -> None:
            st = ttk.Style(self.root)
            try:
                st.theme_use("clam")
            except tk.TclError:
                pass
            st.configure("TFrame", background=FONDO)
            st.configure("TLabel", background=FONDO, foreground=TEXTO, font=("Segoe UI", 9))
            st.configure("Card.TLabel", background=BLANCO, foreground=TEXTO, font=("Segoe UI", 9))
            st.configure("Muted.TLabel", background=BLANCO, foreground=TEXTO_SUAVE, font=("Segoe UI", 8))
            st.configure("TLabelframe", background=BLANCO, foreground=AZUL_OSCURO, bordercolor=BORDE)
            st.configure("TLabelframe.Label", background=BLANCO, foreground=AZUL_PRIMARIO,
                         font=("Segoe UI", 9, "bold"))
            st.configure("TRadiobutton", background=BLANCO, foreground=TEXTO, font=("Segoe UI", 9))
            st.configure("TCheckbutton", background=BLANCO, foreground=TEXTO, font=("Segoe UI", 9))
            st.configure("Secondary.TButton", font=("Segoe UI", 9))
            st.configure("USPL.Horizontal.TProgressbar", troughcolor=BORDE, background=AZUL_PRIMARIO,
                         bordercolor=BORDE, lightcolor=AZUL_CLARO, darkcolor=AZUL_PRIMARIO, thickness=16)

        def _centrar(self) -> None:
            self.root.update_idletasks()
            w, h = self.root.winfo_width(), self.root.winfo_height()
            x = max((self.root.winfo_screenwidth() - w) // 2, 0)
            y = max((self.root.winfo_screenheight() - h) // 2 - 20, 0)
            self.root.geometry(f"+{x}+{y}")
            self.root.lift()
            try:
                self.root.attributes("-topmost", True)
                self.root.after(700, lambda: self.root.attributes("-topmost", False))
            except tk.TclError:
                pass
            self.root.focus_force()

        def _construir(self) -> None:
            franja = tk.Frame(self.root, height=4, bg=FONDO)
            franja.pack(fill=tk.X)
            franja.pack_propagate(False)
            for color in (BANDERA_AMARILLO, BANDERA_AZUL, BANDERA_ROJO):
                tk.Frame(franja, bg=color).pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

            enc = tk.Frame(self.root, bg=BLANCO)
            enc.pack(fill=tk.X)
            tk.Frame(enc, bg=BORDE, height=1).pack(fill=tk.X, side=tk.BOTTOM)
            enc_in = tk.Frame(enc, bg=BLANCO, padx=22, pady=12)
            enc_in.pack(fill=tk.X)
            tk.Label(enc_in, text="Predios bovinos en zonas de sequía", bg=BLANCO, fg=AZUL_OSCURO,
                     font=("Segoe UI", 14, "bold"), anchor="w").pack(fill=tk.X)
            tk.Label(enc_in, text="Cruce de las zonas de sequía suavizadas del visor con la base "
                     "georreferenciada de predios (CODIGO_SIT) · USPL / MADR",
                     bg=BLANCO, fg=TEXTO_SUAVE, font=("Segoe UI", 9), anchor="w").pack(fill=tk.X)

            cuerpo = ttk.Frame(self.root, padding=16)
            cuerpo.pack(fill=tk.BOTH, expand=True)

            grp = ttk.LabelFrame(cuerpo, text=" Capas de entrada ", padding=12)
            grp.pack(fill=tk.X, pady=(0, 10))
            self._fila(grp, 0, "Zonas de sequía (shapefile, GeoPackage, .zip del visor o su carpeta)",
                       self.var_sequia, self._elegir_sequia)
            self._fila(grp, 1, "Base de predios bovinos georreferenciada (georreferenciacion_censo_*.gpkg)",
                       self.var_predios, self._elegir_predios)
            self._fila(grp, 2, "Carpeta de resultados", self.var_salida, self._elegir_salida)

            amb = ttk.LabelFrame(cuerpo, text=" Ámbito del cruce ", padding=12)
            amb.pack(fill=tk.X, pady=(0, 10))
            fila_modo = tk.Frame(amb, bg=BLANCO)
            fila_modo.pack(fill=tk.X)
            for texto, valor in (("Toda Colombia", MODO_PAIS), ("Un departamento", MODO_DEPTO),
                                 ("Municipios de un departamento", MODO_MPIO)):
                ttk.Radiobutton(fila_modo, text=texto, value=valor, variable=self.var_modo,
                                command=self._actualizar_modo).pack(side=tk.LEFT, padx=(0, 18))

            fila_dep = tk.Frame(amb, bg=BLANCO)
            fila_dep.pack(fill=tk.X, pady=(10, 0))
            ttk.Label(fila_dep, text="Departamento:", style="Card.TLabel").pack(side=tk.LEFT)
            self.cmb_depto = ttk.Combobox(fila_dep, textvariable=self.var_depto, state="readonly", width=36)
            self.cmb_depto.pack(side=tk.LEFT, padx=(8, 12))
            self.cmb_depto.bind("<<ComboboxSelected>>", lambda _e: self._llenar_municipios())
            self.lbl_ambito = ttk.Label(fila_dep, text="", style="Muted.TLabel")
            self.lbl_ambito.pack(side=tk.LEFT)

            self.frm_mpios = tk.Frame(amb, bg=BLANCO)
            self.frm_mpios.pack(fill=tk.X, pady=(8, 0))
            ttk.Label(self.frm_mpios, text="Municipios (Ctrl o Mayús para elegir varios):",
                      style="Card.TLabel").pack(anchor=tk.W)
            cont = tk.Frame(self.frm_mpios, bg=BLANCO)
            cont.pack(fill=tk.X)
            self.lst_mpios = tk.Listbox(cont, selectmode=tk.EXTENDED, height=6, exportselection=False,
                                        font=("Segoe UI", 9), relief=tk.FLAT, highlightthickness=1,
                                        highlightbackground=BORDE)
            self.lst_mpios.pack(side=tk.LEFT, fill=tk.X, expand=True)
            self.lst_mpios.bind("<<ListboxSelect>>", lambda _e: self._actualizar_conteo())
            sb = ttk.Scrollbar(cont, orient=tk.VERTICAL, command=self.lst_mpios.yview)
            sb.pack(side=tk.RIGHT, fill=tk.Y)
            self.lst_mpios.configure(yscrollcommand=sb.set)

            ttk.Checkbutton(amb, text="Exportar también la capa de puntos afectados (GeoPackage, para QGIS)",
                            variable=self.var_gpkg).pack(anchor=tk.W, pady=(10, 0))

            nota = tk.Frame(cuerpo, bg="#FBF3E6", highlightbackground="#EBD9B4", highlightthickness=1)
            nota.pack(fill=tk.X, pady=(0, 10))
            tk.Label(nota, bg="#FBF3E6", fg="#6B5200", font=("Segoe UI", 8), wraplength=860,
                     justify=tk.LEFT, padx=10, pady=8, text=(
                         "Un predio está afectado si su punto cae dentro de un polígono de sequía, y toma "
                         "la clase de ese polígono. El filtro usa DEPARTAMENTO y MUNICIPIO de la base de "
                         "predios. El Excel trae el detalle por CODIGO_SIT y resúmenes por categoría y "
                         "municipio calculados con fórmulas.")).pack(anchor=tk.W)

            botones = ttk.Frame(cuerpo)
            botones.pack(fill=tk.X, pady=(0, 8))
            self.btn_ejecutar = tk.Button(botones, text="Ejecutar cruce", command=self._iniciar,
                                          bg=AZUL_PRIMARIO, fg=BLANCO, activebackground=AZUL_OSCURO,
                                          activeforeground=BLANCO, font=("Segoe UI", 10, "bold"),
                                          relief=tk.FLAT, padx=18, pady=8, cursor="hand2")
            self.btn_ejecutar.pack(side=tk.LEFT)
            self.btn_abrir = tk.Button(botones, text="Abrir carpeta de resultados", command=self._abrir_salida,
                                       bg=BLANCO, fg=AZUL_PRIMARIO, font=("Segoe UI", 9), relief=tk.SOLID,
                                       bd=1, padx=12, pady=7, cursor="hand2", state=tk.DISABLED)
            self.btn_abrir.pack(side=tk.LEFT, padx=(10, 0))
            self.btn_excel = tk.Button(botones, text="Abrir Excel", command=self._abrir_excel,
                                       bg=BLANCO, fg=AZUL_PRIMARIO, font=("Segoe UI", 9), relief=tk.SOLID,
                                       bd=1, padx=12, pady=7, cursor="hand2", state=tk.DISABLED)
            self.btn_excel.pack(side=tk.LEFT, padx=(10, 0))
            self._excel = ""

            prog = tk.Frame(cuerpo, bg=BLANCO, highlightbackground=BORDE, highlightthickness=1)
            prog.pack(fill=tk.X, pady=(0, 8))
            self.var_pct = tk.DoubleVar(value=0)
            ttk.Progressbar(prog, variable=self.var_pct, maximum=100,
                            style="USPL.Horizontal.TProgressbar").pack(fill=tk.X, padx=12, pady=(10, 4))
            self.lbl_prog = tk.Label(prog, text="Listo", bg=BLANCO, fg=TEXTO_SUAVE,
                                     font=("Segoe UI", 8), anchor="w")
            self.lbl_prog.pack(fill=tk.X, padx=12, pady=(0, 8))

            log_box = tk.Frame(cuerpo, bg=BLANCO, highlightbackground=BORDE, highlightthickness=1)
            log_box.pack(fill=tk.BOTH, expand=True)
            self.txt_log = scrolledtext.ScrolledText(log_box, height=10, font=("Consolas", 9), bg=BLANCO,
                                                     fg=TEXTO, relief=tk.FLAT, bd=0, state=tk.DISABLED)
            self.txt_log.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
            self.txt_log.tag_configure("ok", foreground="#1E7B4D")
            self.txt_log.tag_configure("warn", foreground="#B98A00")
            self.txt_log.tag_configure("err", foreground="#A80521")

        def _fila(self, parent, fila, etiqueta, variable, comando) -> None:
            ttk.Label(parent, text=etiqueta, style="Card.TLabel").grid(
                row=fila * 2, column=0, columnspan=2, sticky="w", pady=(6 if fila else 0, 2))
            ttk.Entry(parent, textvariable=variable, width=90).grid(
                row=fila * 2 + 1, column=0, sticky="ew", padx=(0, 8))
            ttk.Button(parent, text="Examinar…", command=comando, style="Secondary.TButton").grid(
                row=fila * 2 + 1, column=1, sticky="e")
            parent.columnconfigure(0, weight=1)

        # ------------------------------------------------------ selección
        def _elegir_sequia(self) -> None:
            inicial = Path(self.var_sequia.get()).parent if self.var_sequia.get() else None
            p = filedialog.askopenfilename(
                title="Zonas de sequía suavizadas",
                initialdir=str(inicial) if inicial and inicial.exists() else None,
                filetypes=[("Capas vectoriales", "*.shp *.gpkg *.zip"), ("Todos", "*.*")])
            if p:
                self.var_sequia.set(p)
                # La carpeta de la fecha (p. ej. SEQUIAS/15-12-2026) como salida
                carpeta = Path(p).parent
                if carpeta.name.lower().startswith("zonas_sequia"):
                    carpeta = carpeta.parent
                self.var_salida.set(str(carpeta))

        def _elegir_predios(self) -> None:
            p = filedialog.askopenfilename(
                title="Base de predios bovinos georreferenciada",
                filetypes=[("Capas vectoriales", "*.gpkg *.shp"), ("Todos", "*.*")])
            if p:
                self.var_predios.set(p)
                self._cargar_ambitos()

        def _elegir_salida(self) -> None:
            p = filedialog.askdirectory(title="Carpeta de resultados")
            if p:
                self.var_salida.set(p)

        def _cargar_ambitos(self) -> None:
            ruta = self.var_predios.get().strip()
            if not ruta or not Path(ruta).is_file() or ruta == self._ruta_ambitos:
                return
            self._ruta_ambitos = ruta
            self.lbl_ambito.configure(text="Leyendo departamentos y municipios…")

            def trabajo() -> None:
                try:
                    self.cola.put(("ambitos", (ruta, listar_ambitos(ruta))))
                except Exception as exc:
                    self.cola.put(("ambitos", (ruta, exc)))

            threading.Thread(target=trabajo, daemon=True).start()

        def _recibir_ambitos(self, ruta: str, datos) -> None:
            if ruta != self.var_predios.get().strip():
                return
            if isinstance(datos, Exception):
                self.ambitos = None
                self.lbl_ambito.configure(text=f"No se pudo leer la base: {datos}")
                return
            self.ambitos = datos
            deptos = sorted(datos["DEPARTAMENTO"].unique())
            self.cmb_depto.configure(values=deptos)
            if self.var_depto.get() not in deptos:
                self.var_depto.set(deptos[0] if deptos else "")
            self._llenar_municipios(self._mpios_guardados)
            self._mpios_guardados = []

        def _llenar_municipios(self, seleccion: list[str] | None = None) -> None:
            self.lst_mpios.delete(0, tk.END)
            if self.ambitos is None:
                return
            sel = set(seleccion or [])
            filas = self.ambitos[self.ambitos["DEPARTAMENTO"] == self.var_depto.get()]
            self._mpios_lista = filas["MUNICIPIO"].tolist()
            for i, (m, n) in enumerate(zip(filas["MUNICIPIO"], filas["predios"])):
                self.lst_mpios.insert(tk.END, f"{m}  ·  {n:,} predios")
                if m in sel:
                    self.lst_mpios.selection_set(i)
            self._actualizar_conteo()

        def _municipios_elegidos(self) -> list[str]:
            return [self._mpios_lista[i] for i in self.lst_mpios.curselection()]

        def _actualizar_modo(self) -> None:
            modo = self.var_modo.get()
            self.cmb_depto.configure(state="readonly" if modo != MODO_PAIS else tk.DISABLED)
            self.lst_mpios.configure(state=tk.NORMAL if modo == MODO_MPIO else tk.DISABLED)
            self._actualizar_conteo()

        def _actualizar_conteo(self) -> None:
            if self.ambitos is None:
                return
            modo = self.var_modo.get()
            a = self.ambitos
            if modo == MODO_PAIS:
                n, txt = int(a["predios"].sum()), "en toda la base"
            elif modo == MODO_DEPTO:
                n, txt = int(a.loc[a["DEPARTAMENTO"] == self.var_depto.get(), "predios"].sum()), "en el departamento"
            else:
                m = self._municipios_elegidos()
                filas = a[(a["DEPARTAMENTO"] == self.var_depto.get()) & a["MUNICIPIO"].isin(m)]
                n, txt = int(filas["predios"].sum()), f"en {len(m)} municipio(s) elegido(s)"
            self.lbl_ambito.configure(text=f"{n:,} predios {txt}".replace(",", "."))

        # ------------------------------------------------------ ejecución
        def _log(self, msg: str, tag: str = "info") -> None:
            self.txt_log.configure(state=tk.NORMAL)
            self.txt_log.insert(tk.END, f"[{datetime.now():%H:%M:%S}] {msg}\n", tag)
            self.txt_log.see(tk.END)
            self.txt_log.configure(state=tk.DISABLED)

        def _procesar_cola(self) -> None:
            try:
                while True:
                    tipo, dato = self.cola.get_nowait()
                    if tipo == "log":
                        self._log(*dato)
                    elif tipo == "prog":
                        pct, texto = dato
                        self.var_pct.set(pct)
                        self.lbl_prog.configure(text=f"{pct}%  —  {texto}" if texto else f"{pct}%")
                    elif tipo == "ambitos":
                        self._recibir_ambitos(*dato)
                    elif tipo == "fin":
                        self._terminar(*dato)
            except queue.Empty:
                pass
            self.root.after(120, self._procesar_cola)

        def _terminar(self, ok: bool, dato) -> None:
            self.en_ejecucion = False
            self.btn_ejecutar.configure(state=tk.NORMAL, bg=AZUL_PRIMARIO)
            if not ok:
                self.lbl_prog.configure(text="Error")
                messagebox.showerror("Error en el cruce", str(dato))
                return
            self._excel = dato["excel"]
            self.btn_abrir.configure(state=tk.NORMAL)
            self.btn_excel.configure(state=tk.NORMAL)
            messagebox.showinfo("Cruce terminado", (
                f"Ámbito: {dato['ambito']}\n"
                f"Predios en el ámbito: {dato['predios_ambito']:,}\n"
                f"Predios en zonas de sequía: {dato['predios_afectados']:,}\n"
                f"Bovinos en esos predios: {dato['bovinos']:,.0f}\n\n"
                f"Excel:\n{dato['excel']}\n\nTiempo: {dato['segundos']} s"
            ).replace(",", "."))

        def _iniciar(self) -> None:
            if self.en_ejecucion:
                return
            seq = self.var_sequia.get().strip()
            pred = self.var_predios.get().strip()
            sal = self.var_salida.get().strip()
            modo = self.var_modo.get()
            depto = self.var_depto.get().strip() if modo != MODO_PAIS else None
            mpios = self._municipios_elegidos() if modo == MODO_MPIO else []

            faltan = []
            if not seq or not Path(seq).exists():
                faltan.append("zonas de sequía")
            if not pred or not Path(pred).is_file():
                faltan.append("base de predios bovinos")
            if not sal:
                faltan.append("carpeta de resultados")
            if modo != MODO_PAIS and not depto:
                faltan.append("departamento")
            if modo == MODO_MPIO and not mpios:
                faltan.append("al menos un municipio")
            if faltan:
                messagebox.showwarning("Campos incompletos", "Verifique o seleccione:\n• " + "\n• ".join(faltan))
                return

            _guardar_ajustes({
                "sequia": seq, "predios": pred, "salida": sal, "modo": modo,
                "departamento": self.var_depto.get(), "municipios": mpios, "gpkg": bool(self.var_gpkg.get()),
            })
            self.en_ejecucion = True
            self.btn_ejecutar.configure(state=tk.DISABLED, bg="#B9C6CF")
            self.btn_abrir.configure(state=tk.DISABLED)
            self.btn_excel.configure(state=tk.DISABLED)
            self.txt_log.configure(state=tk.NORMAL)
            self.txt_log.delete("1.0", tk.END)
            self.txt_log.configure(state=tk.DISABLED)
            gpkg = bool(self.var_gpkg.get())

            def trabajo() -> None:
                def log_cb(m: str) -> None:
                    tag = "ok" if m.startswith("✓") else "warn" if m.startswith("⚠") else (
                        "err" if m.startswith("ERROR") else "info")
                    self.cola.put(("log", (m, tag)))

                try:
                    res = cruzar_sequia_predios(
                        seq, pred, sal, departamento=depto, municipios=mpios, exportar_gpkg=gpkg,
                        log=log_cb, progreso=lambda p, t="": self.cola.put(("prog", (p, t))),
                    )
                    self.cola.put(("fin", (True, res)))
                except Exception as exc:
                    self.cola.put(("log", (f"ERROR: {exc}", "err")))
                    self.cola.put(("log", (traceback.format_exc(), "err")))
                    self.cola.put(("fin", (False, str(exc))))

            threading.Thread(target=trabajo, daemon=True).start()

        def _abrir_salida(self) -> None:
            ruta = self.var_salida.get().strip()
            if ruta and Path(ruta).exists():
                os.startfile(ruta)  # noqa: S606

        def _abrir_excel(self) -> None:
            if self._excel and Path(self._excel).exists():
                os.startfile(self._excel)  # noqa: S606

        def _al_cerrar(self) -> None:
            if self.en_ejecucion and not messagebox.askyesno(
                "Proceso en curso", "El cruce aún se está ejecutando.\n¿Desea cerrar de todas formas?"
            ):
                return
            self.root.destroy()

    VentanaSequiaPredios().root.mainloop()


# ===========================================================================
# Entrada
# ===========================================================================

def main(argv: list[str] | None = None) -> int:
    argv = sys.argv[1:] if argv is None else argv
    if not argv or argv[0] != "--cli":
        _ventana()
        return 0
    ap = argparse.ArgumentParser(description="Predios bovinos en zonas de sequía")
    ap.add_argument("--cli", action="store_true")
    ap.add_argument("--sequia", required=True, help="Zonas de sequía: .shp, .gpkg, .zip o carpeta")
    ap.add_argument("--predios", required=True, help="georreferenciacion_censo_*.gpkg")
    ap.add_argument("--salida", required=True, help="Carpeta de resultados")
    ap.add_argument("--departamento", help="Sin este argumento: toda Colombia")
    ap.add_argument("--municipio", action="append", default=[], help="Repetible; exige --departamento")
    ap.add_argument("--sin-gpkg", action="store_true", help="No exportar la capa de puntos")
    a = ap.parse_args(argv)
    try:
        cruzar_sequia_predios(
            a.sequia, a.predios, a.salida, departamento=a.departamento,
            municipios=a.municipio, exportar_gpkg=not a.sin_gpkg,
        )
        return 0
    except Exception:
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
