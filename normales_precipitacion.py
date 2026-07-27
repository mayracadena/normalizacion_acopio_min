"""
Comportamiento típico de la precipitación por predio (mediana y normal).

A partir del Parquet de `precipitacion_chirps.py` (una columna por mes),
resume los 34 años en dos archivos independientes:

  1. MEDIANA — el valor central de cada mes del año. No lo mueven los años
     extremos (un Niño muy seco o una Niña muy lluviosa), así que responde
     "en la mitad de los años llueve esto".

  2. NORMAL — el promedio de cada mes del año, que es la definición de normal
     climatológica, más los parámetros de la distribución normal (desviación
     estándar y límites media ± 1σ) para leer qué tan disperso es cada punto.
     Incluye la normal oficial OMM del período 1991-2020.

Ambos archivos traen una fila por predio, las 12 columnas del ciclo anual y
los agregados anuales. Se escriben en Parquet y CSV (y Excel si se pide).

Uso:
    python normales_precipitacion.py                      # rutas por defecto
    python normales_precipitacion.py <parquet> <salida> [--excel]
"""

from __future__ import annotations

import sys
import time
from pathlib import Path
from typing import Callable

import numpy as np
import pandas as pd

MESES = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
]

# Período de referencia de la normal climatológica oficial (OMM)
OMM_DESDE, OMM_HASTA = 1991, 2020

# Columnas de identificación que se copian tal cual a los dos archivos
COLS_ID = [
    "id_punto", "CODIGO_SIT", "DEPARTAMENTO", "MUNICIPIO", "mpio_cdpmp",
    "fuente_precip", "lon_wgs84", "lat_wgs84",
]

RUTA_PARQUET_DEFAULT = Path(
    r"E:\MINISTERIO 2026\JULIO\PRECIPITACIONES"
    r"\precipitacion_chirps_20260725_211524_precipitacion.parquet"
)
RUTA_SALIDA_DEFAULT = Path(r"E:\MINISTERIO 2026\JULIO\PRECIPITACIONES\NORMALES")


def _log(msg: str) -> None:
    print(msg, flush=True)


def columnas_de_periodo(
    disponibles: list[str], anio_desde: int, anio_hasta: int
) -> tuple[list[str], list[int]]:
    """Columnas AAAA_mes del período, en orden, y la lista de años completos."""
    columnas: list[str] = []
    anios: list[int] = []
    for anio in range(anio_desde, anio_hasta + 1):
        delmes = [f"{anio}_{m}" for m in MESES]
        faltan = [c for c in delmes if c not in disponibles]
        if faltan:
            _log(f"   ⚠ {anio} incompleto ({len(faltan)} mes(es) faltan): se omite el año")
            continue
        columnas.extend(delmes)
        anios.append(anio)
    if not anios:
        raise ValueError(
            f"No hay ningún año completo entre {anio_desde} y {anio_hasta} en el archivo."
        )
    return columnas, anios


def calcular_resumenes(
    matriz: np.ndarray,
    anios: list[int],
    *,
    log: Callable[[str], None] = _log,
) -> tuple[dict[str, np.ndarray], dict[str, np.ndarray]]:
    """Devuelve (columnas_mediana, columnas_normal) a partir de (n, años, 12)."""
    n_predios, n_anios, _ = matriz.shape
    totales = matriz.sum(axis=2)          # (n, años) total de cada año
    idx_omm = [i for i, a in enumerate(anios) if OMM_DESDE <= a <= OMM_HASTA]

    # ------------------------------- MEDIANA -------------------------------
    t = time.time()
    med_mes = np.median(matriz, axis=1)   # (n, 12) mediana de cada mes del año
    mediana: dict[str, np.ndarray] = {
        f"mediana_{m}": med_mes[:, j].astype("float32") for j, m in enumerate(MESES)
    }
    mediana["mediana_anual"] = np.median(totales, axis=1).astype("float32")
    mediana["mediana_mensual"] = np.median(
        matriz.reshape(n_predios, -1), axis=1
    ).astype("float32")
    mediana["min_anual"] = totales.min(axis=1).astype("float32")
    mediana["max_anual"] = totales.max(axis=1).astype("float32")
    mediana["p25_anual"] = np.percentile(totales, 25, axis=1).astype("float32")
    mediana["p75_anual"] = np.percentile(totales, 75, axis=1).astype("float32")
    mediana["anios_usados"] = np.full(n_predios, n_anios, dtype="int16")
    log(f"   Medianas calculadas [{time.time() - t:.1f} s]")

    # -------------------------------- NORMAL -------------------------------
    t = time.time()
    normal_mes = matriz.mean(axis=1)      # (n, 12) promedio de cada mes del año
    normal: dict[str, np.ndarray] = {
        f"normal_{m}": normal_mes[:, j].astype("float32") for j, m in enumerate(MESES)
    }
    media_anual = totales.mean(axis=1)
    desv_anual = totales.std(axis=1, ddof=1)
    normal["normal_anual"] = media_anual.astype("float32")
    if idx_omm:
        normal[f"normal_anual_{OMM_DESDE}_{OMM_HASTA}"] = (
            totales[:, idx_omm].mean(axis=1).astype("float32")
        )
    normal["desv_est_anual"] = desv_anual.astype("float32")
    # Coeficiente de variación: qué tan disperso es el punto respecto a su media
    with np.errstate(divide="ignore", invalid="ignore"):
        cv = np.where(media_anual > 0, desv_anual / media_anual * 100.0, np.nan)
    normal["cv_anual_pct"] = cv.astype("float32")
    # Rango normal: media ± 1σ (≈68% de los años en una distribución normal)
    normal["lim_inf_normal"] = np.maximum(media_anual - desv_anual, 0).astype("float32")
    normal["lim_sup_normal"] = (media_anual + desv_anual).astype("float32")
    normal["anios_usados"] = np.full(n_predios, n_anios, dtype="int16")
    log(f"   Normales calculadas [{time.time() - t:.1f} s]")

    return mediana, normal


def _escribir(
    df: pd.DataFrame,
    base: Path,
    *,
    excel: bool,
    log: Callable[[str], None] = _log,
) -> list[str]:
    """Escribe el mismo resultado en Parquet, CSV y (opcional) Excel."""
    productos: list[str] = []

    t = time.time()
    ruta_pq = base.with_suffix(".parquet")
    df.to_parquet(ruta_pq, index=False, compression="zstd")
    productos.append(str(ruta_pq))
    log(f"   ✓ {ruta_pq.name}  ({ruta_pq.stat().st_size / 1024**2:.1f} MB, {time.time() - t:.1f} s)")

    t = time.time()
    ruta_csv = base.with_suffix(".csv")
    df.to_csv(ruta_csv, index=False, encoding="utf-8-sig", sep=";", decimal=",")
    productos.append(str(ruta_csv))
    log(f"   ✓ {ruta_csv.name}  ({ruta_csv.stat().st_size / 1024**2:.1f} MB, {time.time() - t:.1f} s)")

    if excel:
        t = time.time()
        ruta_xls = base.with_suffix(".xlsx")
        _excel_rapido(df, ruta_xls)
        productos.append(str(ruta_xls))
        log(f"   ✓ {ruta_xls.name}  ({ruta_xls.stat().st_size / 1024**2:.1f} MB, {time.time() - t:.1f} s)")

    return productos


def _excel_rapido(df: pd.DataFrame, ruta: Path) -> None:
    """xlsx fila por fila (memoria constante); pandas escribe por columnas."""
    import xlsxwriter

    libro = xlsxwriter.Workbook(str(ruta), {"constant_memory": True})
    hoja = libro.add_worksheet("resumen")
    fmt = libro.add_format({"bold": True, "bg_color": "#004884", "font_color": "#FFFFFF"})
    hoja.write_row(0, 0, [str(c) for c in df.columns], fmt)
    hoja.freeze_panes(1, 0)
    hoja.autofilter(0, 0, max(len(df), 1), len(df.columns) - 1)
    for i, fila in enumerate(df.itertuples(index=False, name=None), start=1):
        hoja.write_row(i, 0, [
            None if v is None or (isinstance(v, float) and v != v)
            else (v.item() if hasattr(v, "item") else v)
            for v in fila
        ])
    libro.close()


def generar(
    ruta_parquet: str | Path = RUTA_PARQUET_DEFAULT,
    ruta_salida: str | Path = RUTA_SALIDA_DEFAULT,
    *,
    anio_desde: int = 1991,
    anio_hasta: int = 2024,
    excel: bool = False,
    log: Callable[[str], None] = _log,
) -> dict[str, list[str]]:
    """Genera los dos archivos de resumen (mediana y normal)."""
    import pyarrow.parquet as pq

    t0 = time.time()
    ruta_parquet = Path(ruta_parquet)
    ruta_salida = Path(ruta_salida)
    ruta_salida.mkdir(parents=True, exist_ok=True)

    log("=" * 70)
    log(f"Comportamiento típico de la precipitación · {anio_desde}–{anio_hasta}")
    log("=" * 70)
    log(f"Origen: {ruta_parquet.name}")

    disponibles = list(pq.ParquetFile(ruta_parquet).schema_arrow.names)
    cols_mes, anios = columnas_de_periodo(disponibles, anio_desde, anio_hasta)
    cols_id = [c for c in COLS_ID if c in disponibles]
    log(f"   {len(anios)} años completos × 12 meses = {len(cols_mes)} columnas")

    t = time.time()
    df = pd.read_parquet(ruta_parquet, columns=cols_id + cols_mes)
    n = len(df)
    log(f"   {n:,} predios leídos [{time.time() - t:.1f} s]")

    t = time.time()
    matriz = df[cols_mes].to_numpy(dtype="float32").reshape(n, len(anios), 12)
    log(f"   Matriz {matriz.shape} = {matriz.nbytes / 1024**3:.2f} GB [{time.time() - t:.1f} s]")
    n_nulos = int(np.isnan(matriz).sum())
    if n_nulos:
        log(f"   ⚠ {n_nulos:,} valores vacíos: se ignoran en los cálculos")
        matriz = np.ma.filled(np.ma.masked_invalid(matriz), np.nan)

    ident = df[cols_id].copy()
    del df

    mediana, normal = calcular_resumenes(matriz, anios, log=log)
    del matriz

    periodo = f"{anios[0]}_{anios[-1]}"
    log("\nEscribiendo MEDIANA…")
    df_med = pd.concat([ident, pd.DataFrame(mediana, index=ident.index)], axis=1)
    prod_med = _escribir(df_med, ruta_salida / f"precipitacion_mediana_{periodo}",
                         excel=excel, log=log)
    del df_med, mediana

    log("\nEscribiendo NORMAL…")
    df_nor = pd.concat([ident, pd.DataFrame(normal, index=ident.index)], axis=1)
    prod_nor = _escribir(df_nor, ruta_salida / f"precipitacion_normal_{periodo}",
                         excel=excel, log=log)

    log("\n" + "=" * 70)
    log(f"COMPLETADO en {time.time() - t0:.1f} s · {n:,} predios · carpeta: {ruta_salida}")
    log("=" * 70)
    return {"mediana": prod_med, "normal": prod_nor}


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    excel = "--excel" in argv
    argv = [a for a in argv if a != "--excel"]
    parquet = argv[0] if argv else RUTA_PARQUET_DEFAULT
    salida = argv[1] if len(argv) > 1 else RUTA_SALIDA_DEFAULT
    generar(parquet, salida, excel=excel)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
