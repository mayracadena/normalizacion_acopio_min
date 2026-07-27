"""
Extractor de meses a Excel desde el Parquet de precipitación CHIRPS.

`precipitacion_chirps.py` deja el resultado completo en un Parquet (por ejemplo
599.985 predios × 408 meses = 252 millones de celdas). Eso no cabe en un .xlsx
(límite práctico ~5 millones de celdas), así que este extractor permite sacar
el pedazo que se necesite:

  - Filtrar años y meses.
  - Filtrar departamentos y tipo de fila (con coordenadas / por municipio).
  - Sumar por año en vez de dejar los 12 meses (34 columnas en vez de 408).
  - Partir la salida en un archivo por año o por departamento.

Solo lee del Parquet las columnas pedidas, así que sacar 12 meses de un archivo
de 500 MB toma segundos.

Integración: pestaña Observatorio del Centro de Procesos USPL.
"""

from __future__ import annotations

import os
import queue
import re
import sys
import threading
import time
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

import pandas as pd

try:
    import pyarrow.parquet as pq
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "Falta pyarrow.\nInstale con:\n  pip install pyarrow\n"
        f"Detalle: {exc}"
    ) from exc

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

# ---------------------------------------------------------------------------
# Paleta institucional (Gov.co / USPL)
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

MESES_NOMBRE = {
    "01": "enero", "02": "febrero", "03": "marzo", "04": "abril",
    "05": "mayo", "06": "junio", "07": "julio", "08": "agosto",
    "09": "septiembre", "10": "octubre", "11": "noviembre", "12": "diciembre",
}
NOMBRE_A_NUMERO = {v: k for k, v in MESES_NOMBRE.items()}

PATRON_COL_MES = re.compile(
    r"^(\d{4})_(" + "|".join(MESES_NOMBRE.values()) + r")$", re.IGNORECASE
)

# Límites de Excel (.xlsx)
EXCEL_MAX_FILAS = 1_048_576
EXCEL_MAX_COLUMNAS = 16_384
# Por encima de esto el .xlsx se vuelve inmanejable (peso y tiempo de apertura)
EXCEL_CELDAS_ADVERTENCIA = 5_000_000
# Tope de la tabla larga: por encima no cabe en RAM ni sirve como archivo
MAX_FILAS_LARGO = 30_000_000

CANDIDATOS_DEPTO = ["DEPARTAMENTO", "dpto_cnmbr", "departamento", "depto", "DEPTO"]
CANDIDATOS_MPIO = ["MUNICIPIO", "mpio_cnmbr", "municipio", "MPIO"]

# Columnas que se marcan por defecto en el selector (tabla ligera)
ATRIBUTOS_SUGERIDOS = [
    "id_punto", "CODIGO_SIT", "DEPARTAMENTO", "MUNICIPIO", "fuente_precip",
]


def _log_print(msg: str) -> None:
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        cod = getattr(sys.stdout, "encoding", None) or "utf-8"
        print(msg.encode(cod, errors="replace").decode(cod, errors="replace"), flush=True)


# ===========================================================================
# Lógica
# ===========================================================================

def inspeccionar_parquet(ruta: str | Path) -> dict[str, Any]:
    """Lee solo el esquema: filas, columnas de mes y columnas de atributo."""
    ruta = Path(ruta)
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró el archivo:\n{ruta}")

    archivo = pq.ParquetFile(ruta)
    columnas = list(archivo.schema_arrow.names)
    meses = [c for c in columnas if PATRON_COL_MES.match(str(c))]
    atributos = [c for c in columnas if c not in meses]
    anios = sorted({str(c).split("_")[0] for c in meses})

    col_depto = next((c for c in CANDIDATOS_DEPTO if c in atributos), None)
    col_mpio = next((c for c in CANDIDATOS_MPIO if c in atributos), None)

    return {
        "ruta": str(ruta),
        "n_filas": archivo.metadata.num_rows,
        "columnas": columnas,
        "meses": meses,
        "atributos": atributos,
        "anios": anios,
        "col_depto": col_depto,
        "col_mpio": col_mpio,
        "peso_mb": ruta.stat().st_size / (1024 * 1024),
    }


def columnas_de_meses(
    meses_disponibles: list[str],
    *,
    anio_desde: int | None,
    anio_hasta: int | None,
    numeros_mes: set[str] | None,
) -> list[str]:
    """Filtra las columnas AAAA_mes por rango de años y meses marcados."""
    salida: list[str] = []
    for col in meses_disponibles:
        m = PATRON_COL_MES.match(str(col))
        if not m:
            continue
        anio = int(m.group(1))
        num = NOMBRE_A_NUMERO.get(m.group(2).lower())
        if anio_desde is not None and anio < anio_desde:
            continue
        if anio_hasta is not None and anio > anio_hasta:
            continue
        if numeros_mes is not None and num not in numeros_mes:
            continue
        salida.append(col)
    salida.sort(key=lambda c: (c.split("_")[0], NOMBRE_A_NUMERO.get(c.split("_", 1)[1], "00")))
    return salida


def agregar_filas(
    df: pd.DataFrame,
    nivel: str,
    cols_valor: list[str],
    *,
    col_depto: str | None,
    col_mpio: str | None,
    log: Callable[[str], None] = _log_print,
) -> tuple[pd.DataFrame, list[str]]:
    """Colapsa los predios a municipio o departamento (promedio de sus predios).

    Devuelve (df_agregado, atributos_resultantes). El promedio es sobre los
    predios de la base, no la media zonal del polígono: se agrega ``n_predios``
    para que quede explícito de cuántos registros sale cada fila.
    """
    if nivel == "predio":
        return df, [c for c in df.columns if c not in cols_valor]

    if nivel == "departamento":
        claves = [c for c in (col_depto,) if c]
    else:
        claves = [c for c in (col_depto, col_mpio) if c]
    if not claves:
        raise ValueError(
            "El archivo no tiene columnas de departamento/municipio; "
            "no se puede agrupar. Use nivel «Predio»."
        )

    antes = len(df)
    agregaciones: dict[str, Any] = {c: "mean" for c in cols_valor}
    if "mpio_cdpmp" in df.columns and "mpio_cdpmp" not in claves:
        agregaciones["mpio_cdpmp"] = "first"
    salida = df.groupby(claves, as_index=False, observed=True).agg(agregaciones)
    conteo = df.groupby(claves, as_index=False, observed=True).size()
    salida = salida.merge(conteo, on=claves, how="left").rename(columns={"size": "n_predios"})

    atributos = claves + [c for c in ("mpio_cdpmp", "n_predios") if c in salida.columns]
    salida = salida[atributos + [c for c in cols_valor if c in salida.columns]]
    log(f"   Nivel «{nivel}»: {antes:,} predios → {len(salida):,} filas (promedio por grupo)")
    return salida, atributos


def despivotar(
    df: pd.DataFrame,
    cols_valor: list[str],
    atributos: list[str],
    *,
    con_mes: bool,
    nombre_valor: str = "precipitacion_mm",
    log: Callable[[str], None] = _log_print,
) -> pd.DataFrame:
    """Pasa de tabla ancha (una columna por mes) a tabla larga (una fila por mes).

    Se arma con numpy (repeat/tile) en vez de ``pd.melt`` porque el resultado
    tiene filas × meses registros y el melt de pandas duplica la memoria.
    """
    import numpy as np

    n, k = len(df), len(cols_valor)
    if k == 0:
        raise ValueError("No hay columnas de valor para despivotar.")
    if n * k > MAX_FILAS_LARGO:
        raise ValueError(
            f"La tabla larga tendría {n * k:,} filas ({n:,} filas × {k} períodos), "
            f"más de lo que se puede manejar ({MAX_FILAS_LARGO:,}).\n\n"
            "Reduzca con cualquiera de estas opciones:\n"
            "  • «Una fila por: Municipio» en vez de Predio\n"
            "  • «Detalle: Total por año» en vez de un valor por mes\n"
            "  • Acotar los años, los meses o los departamentos\n"
            "  • Usar la forma «Ancha»"
        )
    log(f"   Despivotando: {n:,} filas × {k} columnas → {n * k:,} filas")

    datos: dict[str, Any] = {}
    for col in atributos:
        if col not in df.columns:
            continue
        serie = df[col]
        if serie.dtype == object or isinstance(serie.dtype, pd.CategoricalDtype):
            # Repetir códigos y no cadenas: cada valor ocupa 1–4 bytes, no un puntero
            cat = serie.astype("category")
            datos[col] = pd.Categorical.from_codes(
                np.repeat(cat.cat.codes.to_numpy(), k), cat.cat.categories,
            )
        else:
            datos[col] = np.repeat(serie.to_numpy(), k)

    etiquetas = [str(c) for c in cols_valor]
    anios = np.tile(np.array([e.split("_")[0] for e in etiquetas], dtype=object), n)
    datos["anio"] = pd.Categorical(anios)
    if con_mes:
        nombres = [e.split("_", 1)[1] for e in etiquetas]
        datos["mes"] = pd.Categorical(np.tile(np.array(nombres, dtype=object), n))
        datos["mes_num"] = np.tile(
            np.array([int(NOMBRE_A_NUMERO.get(m, 0)) for m in nombres], dtype="int8"), n
        )
    datos[nombre_valor] = df[cols_valor].to_numpy(dtype="float32").ravel()

    largo = pd.DataFrame(datos)
    # Quitar combinaciones sin dato (p. ej. meses que la fuente municipal no cubría)
    antes = len(largo)
    largo = largo[largo[nombre_valor].notna()]
    if len(largo) < antes:
        log(f"   Se omitieron {antes - len(largo):,} filas sin dato")
    return largo


def agregar_por_anio(
    df: pd.DataFrame,
    cols_mes: list[str],
    *,
    operacion: str = "suma",
) -> tuple[pd.DataFrame, list[str]]:
    """Reemplaza las columnas mensuales por una columna por año."""
    por_anio: dict[str, list[str]] = {}
    for c in cols_mes:
        por_anio.setdefault(str(c).split("_")[0], []).append(c)

    nuevas: list[str] = []
    bloques: dict[str, pd.Series] = {}
    for anio, cols in sorted(por_anio.items()):
        nombre = f"{anio}_total" if operacion == "suma" else f"{anio}_promedio"
        datos = df[cols]
        bloques[nombre] = datos.sum(axis=1, min_count=1) if operacion == "suma" else datos.mean(axis=1)
        nuevas.append(nombre)

    resto = df.drop(columns=cols_mes)
    return pd.concat([resto, pd.DataFrame(bloques, index=df.index)], axis=1), nuevas


def _escribir_excel(df: pd.DataFrame, ruta: str, log: Callable[[str], None]) -> None:
    """Escribe .xlsx fila por fila con xlsxwriter en memoria constante.

    Se escribe a mano y no con ``DataFrame.to_excel`` porque pandas entrega las
    celdas columna por columna; en modo ``constant_memory`` xlsxwriter descarta
    la fila anterior al saltar de fila, y el archivo saldría con solo la primera
    columna llena. Escribiendo por filas el archivo sale completo y la memoria
    se mantiene plana aunque sean cientos de miles de filas.
    """
    t0 = time.time()
    try:
        import xlsxwriter
    except ImportError:
        df.to_excel(ruta, index=False, sheet_name="precipitacion")
        log(
            f"   ✓ Excel: {ruta}\n"
            f"     {len(df):,} filas × {len(df.columns)} columnas "
            f"[openpyxl, {time.time() - t0:.1f} s]"
        )
        return

    libro = xlsxwriter.Workbook(ruta, {"constant_memory": True})
    hoja = libro.add_worksheet("precipitacion")
    fmt_encabezado = libro.add_format({
        "bold": True, "bg_color": AZUL_PRIMARIO, "font_color": "#FFFFFF",
        "border": 1, "text_wrap": False,
    })
    hoja.write_row(0, 0, [str(c) for c in df.columns], fmt_encabezado)
    hoja.freeze_panes(1, 0)
    if len(df.columns):
        hoja.autofilter(0, 0, max(len(df), 1), len(df.columns) - 1)

    for i, fila in enumerate(df.itertuples(index=False, name=None), start=1):
        # NaN/NaT → celda en blanco; numpy escalar → tipo nativo de Python
        hoja.write_row(0 + i, 0, [
            None if v is None or (isinstance(v, float) and v != v)
            else (v.item() if hasattr(v, "item") else v)
            for v in fila
        ])
    libro.close()
    log(
        f"   ✓ Excel: {ruta}\n"
        f"     {len(df):,} filas × {len(df.columns)} columnas "
        f"[xlsxwriter, {time.time() - t0:.1f} s]"
    )


def _escribir_csv(df: pd.DataFrame, ruta: str, log: Callable[[str], None]) -> None:
    t0 = time.time()
    df.to_csv(ruta, index=False, encoding="utf-8-sig", sep=";", decimal=",")
    log(
        f"   ✓ CSV: {ruta}\n"
        f"     {len(df):,} filas × {len(df.columns)} columnas "
        f"[{time.time() - t0:.1f} s]"
    )


def exportar(
    ruta_parquet: str | Path,
    ruta_salida: str | Path,
    *,
    atributos: list[str],
    anio_desde: int | None = None,
    anio_hasta: int | None = None,
    numeros_mes: set[str] | None = None,
    agregacion: str = "meses",        # meses | suma_anual | promedio_anual
    nivel_filas: str = "predio",      # predio | municipio | departamento
    forma: str = "ancha",             # ancha | larga
    departamentos: list[str] | None = None,
    fuentes: list[str] | None = None,
    dividir: str = "uno",             # uno | anio | departamento
    formato: str = "xlsx",            # xlsx | csv
    log: Callable[[str], None] = _log_print,
    progreso: Callable[[int, str], None] | None = None,
) -> dict[str, Any]:
    """Extrae un subconjunto del Parquet y lo escribe en Excel o CSV."""
    def _prog(pct: int, texto: str = "") -> None:
        if progreso:
            progreso(max(0, min(100, pct)), texto)

    t0 = time.time()
    info = inspeccionar_parquet(ruta_parquet)
    log("=" * 70)
    log("Extractor de precipitación CHIRPS → Excel")
    log("=" * 70)
    log(f"Origen: {Path(ruta_parquet).name}  ({info['peso_mb']:.0f} MB)")
    log(f"   {info['n_filas']:,} filas · {len(info['meses'])} meses disponibles "
        f"({info['anios'][0]} – {info['anios'][-1]})" if info["meses"] else "   sin columnas de mes")

    cols_mes = columnas_de_meses(
        info["meses"],
        anio_desde=anio_desde, anio_hasta=anio_hasta, numeros_mes=numeros_mes,
    )
    if not cols_mes and agregacion != "ninguna":
        raise ValueError(
            "El filtro de años/meses no dejó ninguna columna.\n"
            f"Años disponibles: {info['anios'][0]} – {info['anios'][-1]}"
        )
    log(f"   Meses seleccionados: {len(cols_mes)}"
        + (f"  ({cols_mes[0]} … {cols_mes[-1]})" if cols_mes else ""))

    atributos = [c for c in atributos if c in info["atributos"]]
    col_depto = info["col_depto"]
    col_mpio = info["col_mpio"]
    columnas_lectura = list(dict.fromkeys(atributos + cols_mes))
    # Columnas necesarias solo para filtrar o agrupar
    extras = [
        col_depto if (departamentos or nivel_filas in {"municipio", "departamento"}) else None,
        col_mpio if nivel_filas == "municipio" else None,
        "fuente_precip" if fuentes else None,
        "mpio_cdpmp" if nivel_filas == "municipio" else None,
    ]
    for extra in extras:
        if extra and extra in info["columnas"] and extra not in columnas_lectura:
            columnas_lectura.append(extra)

    _prog(15, "Leyendo columnas del Parquet…")
    t_lec = time.time()
    df = pd.read_parquet(ruta_parquet, columns=columnas_lectura)
    log(f"   Leído en {time.time() - t_lec:.1f} s · {df.shape[0]:,} × {df.shape[1]}")

    _prog(45, "Aplicando filtros…")
    if departamentos and col_depto:
        antes = len(df)
        df = df[df[col_depto].isin(departamentos)]
        log(f"   Filtro departamentos ({len(departamentos)}): {antes:,} → {len(df):,} filas")
    if fuentes and "fuente_precip" in df.columns:
        antes = len(df)
        df = df[df["fuente_precip"].isin(fuentes)]
        log(f"   Filtro fuente_precip {fuentes}: {antes:,} → {len(df):,} filas")
    if df.empty:
        raise ValueError("Los filtros no dejaron ninguna fila.")

    _prog(52, "Agrupando filas…")
    if nivel_filas != "predio":
        df, atributos = agregar_filas(
            df, nivel_filas, cols_mes, col_depto=col_depto, col_mpio=col_mpio, log=log,
        )

    if agregacion in {"suma_anual", "promedio_anual"} and cols_mes:
        op = "suma" if agregacion == "suma_anual" else "promedio"
        df, nuevas = agregar_por_anio(df, cols_mes, operacion=op)
        log(f"   Agregación por año ({op}): {len(cols_mes)} meses → {len(nuevas)} columnas")
        cols_valor = nuevas
    else:
        cols_valor = cols_mes

    # Orden: atributos primero, valores después
    atributos = [c for c in atributos if c in df.columns]
    df = df[atributos + [c for c in cols_valor if c in df.columns]]

    # ---------------- Ancha → larga ----------------
    if forma == "larga":
        _prog(55, "Despivotando…")
        nombre_valor = {
            "meses": "precipitacion_mm",
            "suma_anual": "precipitacion_total_mm",
            "promedio_anual": "precipitacion_promedio_mm",
        }[agregacion]
        df = despivotar(
            df, cols_valor, atributos,
            con_mes=(agregacion == "meses"), nombre_valor=nombre_valor, log=log,
        )
        cols_valor = [c for c in ("anio", "mes", "mes_num", nombre_valor) if c in df.columns]
        # En tabla larga ya no se parte por año con columnas: se filtra por la columna
        if dividir == "anio":
            dividir = "anio_largo"

    # ---------------- Partición ----------------
    ruta_salida = Path(ruta_salida)
    if ruta_salida.suffix.lower() in {".xlsx", ".csv"}:
        carpeta = ruta_salida.parent
        base = ruta_salida.stem
    else:
        carpeta = ruta_salida
        base = f"precipitacion_extracto_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    carpeta.mkdir(parents=True, exist_ok=True)

    grupos: list[tuple[str, pd.DataFrame]] = []
    if dividir == "departamento" and col_depto and col_depto in df.columns:
        for nombre, sub in df.groupby(col_depto, sort=True, observed=True):
            limpio = re.sub(r"[^A-Za-zÁÉÍÓÚÑáéíóúñ0-9 ]+", "", str(nombre)).strip()[:40]
            grupos.append((f"{base}_{limpio or 'SIN_DEPTO'}", sub))
    elif dividir == "anio_largo" and "anio" in df.columns:
        for anio, sub in df.groupby("anio", sort=True, observed=True):
            grupos.append((f"{base}_{anio}", sub))
    elif dividir == "anio" and cols_valor:
        anios = sorted({str(c).split("_")[0] for c in cols_valor})
        for anio in anios:
            cols_anio = [c for c in cols_valor if str(c).startswith(f"{anio}_")]
            sub = df[[c for c in atributos if c in df.columns] + cols_anio]
            grupos.append((f"{base}_{anio}", sub))
    else:
        grupos.append((base, df))

    _prog(60, f"Escribiendo {len(grupos)} archivo(s)…")
    log(f"\nEscribiendo {len(grupos)} archivo(s) en: {carpeta}")
    productos: list[str] = []
    avisos: list[str] = []
    for i, (nombre, sub) in enumerate(grupos, 1):
        celdas = len(sub) * max(len(sub.columns), 1)
        usar_csv = formato == "csv"
        if not usar_csv and (len(sub) >= EXCEL_MAX_FILAS or len(sub.columns) >= EXCEL_MAX_COLUMNAS):
            usar_csv = True
            avisos.append(
                f"{nombre}: {len(sub):,} filas × {len(sub.columns)} columnas supera "
                f"el límite de Excel; se escribió como CSV."
            )
        destino = str(carpeta / f"{nombre}.{'csv' if usar_csv else 'xlsx'}")
        if not usar_csv and celdas > EXCEL_CELDAS_ADVERTENCIA:
            log(
                f"   ⚠ {nombre}: {celdas:,} celdas — el .xlsx será pesado y lento "
                f"de abrir. Considere filtrar más o usar CSV."
            )
        if usar_csv:
            _escribir_csv(sub, destino, log)
        else:
            _escribir_excel(sub, destino, log)
        productos.append(destino)
        _prog(60 + int(38 * i / len(grupos)), f"Archivo {i}/{len(grupos)}")

    for aviso in avisos:
        log(f"   ⚠ {aviso}")

    segundos = round(time.time() - t0, 1)
    _prog(100, "Completado")
    log("\n" + "=" * 70)
    log(
        f"COMPLETADO en {segundos}s · {len(productos)} archivo(s) · "
        f"{len(df):,} filas × {len(df.columns)} columnas"
    )
    log("=" * 70)

    return {
        "productos": productos,
        "n_filas": len(df),
        "n_columnas": len(df.columns),
        "carpeta": str(carpeta),
        "segundos": segundos,
    }


# ===========================================================================
# Interfaz gráfica institucional
# ===========================================================================

class VentanaExtractor:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Extraer meses a Excel — Observatorio · USPL / MADR")
        self.root.geometry("980x840")
        self.root.minsize(880, 720)
        self.root.configure(bg=FONDO)

        self.cola: queue.Queue = queue.Queue()
        self.en_ejecucion = False
        self.info: dict[str, Any] | None = None
        self.dim: pd.DataFrame | None = None

        self.var_parquet = tk.StringVar()
        self.var_salida = tk.StringVar()
        self.var_anio_desde = tk.StringVar()
        self.var_anio_hasta = tk.StringVar()
        self.var_todos_meses = tk.BooleanVar(value=True)
        self.var_agregacion = tk.StringVar(value="meses")
        self.var_forma = tk.StringVar(value="larga")
        self.var_nivel = tk.StringVar(value="predio")
        self.var_dividir = tk.StringVar(value="uno")
        self.var_formato = tk.StringVar(value="xlsx")
        self.var_fuente = tk.StringVar(value="todas")
        self.vars_meses: dict[str, tk.BooleanVar] = {
            num: tk.BooleanVar(value=True) for num in MESES_NOMBRE
        }

        self._configurar_estilos()
        self._construir_ui()
        self._sugerir_ultimo_parquet()
        self._centrar()
        self.root.after(120, self._procesar_cola)
        self.root.protocol("WM_DELETE_WINDOW", self._al_cerrar)

    # ---------------------------------------------------------- apariencia
    def _configurar_estilos(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=FONDO)
        style.configure("TLabel", background=FONDO, foreground=TEXTO, font=("Segoe UI", 9))
        style.configure("Sub.TLabel", background=FONDO, foreground=TEXTO_SUAVE,
                        font=("Segoe UI", 9))
        style.configure("Dato.TLabel", background=BLANCO, foreground=AZUL_PRIMARIO,
                        font=("Segoe UI", 9, "bold"))
        style.configure("TLabelframe", background=BLANCO, foreground=AZUL_OSCURO)
        style.configure("TLabelframe.Label", background=BLANCO, foreground=AZUL_PRIMARIO,
                        font=("Segoe UI", 9, "bold"))
        style.configure("TEntry", fieldbackground=BLANCO, foreground=TEXTO)
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"))
        style.configure("Secondary.TButton", font=("Segoe UI", 9))
        style.configure(
            "USPL.Horizontal.TProgressbar",
            troughcolor=BORDE, background=AZUL_PRIMARIO, bordercolor=BORDE,
            lightcolor=AZUL_CLARO, darkcolor=AZUL_PRIMARIO, thickness=16,
        )
        style.configure("TRadiobutton", background=BLANCO, foreground=TEXTO, font=("Segoe UI", 9))
        style.configure("TCheckbutton", background=BLANCO, foreground=TEXTO, font=("Segoe UI", 9))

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

    # ------------------------------------------------------------ interfaz
    def _construir_ui(self) -> None:
        self._franja_tricolor(self.root)

        encabezado = tk.Frame(self.root, bg=BLANCO)
        encabezado.pack(fill=tk.X)
        tk.Frame(encabezado, bg=BORDE, height=1).pack(fill=tk.X, side=tk.BOTTOM)
        enc = tk.Frame(encabezado, bg=BLANCO, padx=22, pady=12)
        enc.pack(fill=tk.X)
        tk.Label(
            enc, text="Extraer meses a Excel (desde el Parquet CHIRPS)",
            bg=BLANCO, fg=AZUL_OSCURO, font=("Segoe UI", 14, "bold"), anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            enc, text="Observatorio · Unidad de Seguimiento de Precios de la Leche · MADR",
            bg=BLANCO, fg=TEXTO_SUAVE, font=("Segoe UI", 9), anchor="w",
        ).pack(fill=tk.X)

        cuerpo = ttk.Frame(self.root, padding=14)
        cuerpo.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            cuerpo,
            text=(
                "El resultado completo de «Precipitación CHIRPS» queda en un Parquet "
                "(cientos de meses × cientos de miles de filas), que no cabe en Excel.\n"
                "Aquí escoge el pedazo que necesita y se lo entrega en .xlsx. La forma "
                "«larga» deja pocas columnas (anio, mes, precipitacion_mm) y es la que "
                "alimenta directo una tabla dinámica."
            ),
            style="Sub.TLabel", justify=tk.LEFT,
        ).pack(anchor="w", pady=(0, 10))

        # --- Rutas ---
        card_rutas = ttk.LabelFrame(cuerpo, text="  Archivos  ", padding=12)
        card_rutas.pack(fill=tk.X, pady=(0, 10))
        self._fila_ruta(card_rutas, "Parquet de precipitación:", self.var_parquet,
                        self._elegir_parquet, 0)
        self._fila_ruta(card_rutas, "Carpeta de salida:", self.var_salida,
                        self._elegir_salida, 1)
        self.lbl_info = ttk.Label(
            card_rutas, text="Seleccione un Parquet para ver su contenido.",
            style="Sub.TLabel", wraplength=820, justify=tk.LEFT,
        )
        self.lbl_info.grid(row=2, column=0, columnspan=3, sticky="w", pady=(8, 0))

        # --- Qué extraer ---
        card_filtros = ttk.LabelFrame(cuerpo, text="  Qué extraer  ", padding=12)
        card_filtros.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        fila_a = ttk.Frame(card_filtros)
        fila_a.pack(fill=tk.X)
        ttk.Label(fila_a, text="Año desde:").pack(side=tk.LEFT)
        ttk.Entry(fila_a, textvariable=self.var_anio_desde, width=8).pack(side=tk.LEFT, padx=(6, 16))
        ttk.Label(fila_a, text="Año hasta:").pack(side=tk.LEFT)
        ttk.Entry(fila_a, textvariable=self.var_anio_hasta, width=8).pack(side=tk.LEFT, padx=(6, 16))
        ttk.Label(fila_a, text="(vacío = todos los años del archivo)",
                  style="Sub.TLabel").pack(side=tk.LEFT)
        for var in (self.var_anio_desde, self.var_anio_hasta):
            var.trace_add("write", lambda *_: self._actualizar_estimacion())

        fila_mes_head = ttk.Frame(card_filtros)
        fila_mes_head.pack(fill=tk.X, pady=(8, 4))
        ttk.Checkbutton(
            fila_mes_head, text="Todos los meses", variable=self.var_todos_meses,
            command=self._toggle_meses,
        ).pack(side=tk.LEFT)
        rejilla = ttk.Frame(card_filtros)
        rejilla.pack(fill=tk.X)
        for i, (num, nombre) in enumerate(MESES_NOMBRE.items()):
            ttk.Checkbutton(
                rejilla, text=nombre.capitalize(), variable=self.vars_meses[num],
                command=self._actualizar_estimacion,
            ).grid(row=i // 6, column=i % 6, sticky="w", padx=6, pady=2)

        fila_forma = ttk.Frame(card_filtros)
        fila_forma.pack(fill=tk.X, pady=(12, 0))
        ttk.Label(fila_forma, text="Forma de la tabla:").pack(side=tk.LEFT, padx=(0, 8))
        ttk.Radiobutton(
            fila_forma, text="Larga / dinámica: una fila por período (pocas columnas)",
            variable=self.var_forma, value="larga", command=self._actualizar_estimacion,
        ).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Radiobutton(
            fila_forma, text="Ancha: una columna por período",
            variable=self.var_forma, value="ancha", command=self._actualizar_estimacion,
        ).pack(side=tk.LEFT)

        fila_niv = ttk.Frame(card_filtros)
        fila_niv.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(fila_niv, text="Una fila por:").pack(side=tk.LEFT, padx=(0, 8))
        for texto, valor in (
            ("Predio", "predio"),
            ("Municipio (promedio de sus predios)", "municipio"),
            ("Departamento (promedio)", "departamento"),
        ):
            ttk.Radiobutton(
                fila_niv, text=texto, variable=self.var_nivel, value=valor,
                command=self._actualizar_estimacion,
            ).pack(side=tk.LEFT, padx=(0, 12))

        fila_ag = ttk.Frame(card_filtros)
        fila_ag.pack(fill=tk.X, pady=(10, 0))
        ttk.Label(fila_ag, text="Detalle:").pack(side=tk.LEFT, padx=(0, 8))
        for texto, valor in (
            ("Un valor por mes", "meses"),
            ("Total por año", "suma_anual"),
            ("Promedio mensual por año", "promedio_anual"),
        ):
            ttk.Radiobutton(
                fila_ag, text=texto, variable=self.var_agregacion, value=valor,
                command=self._actualizar_estimacion,
            ).pack(side=tk.LEFT, padx=(0, 12))

        fila_f = ttk.Frame(card_filtros)
        fila_f.pack(fill=tk.X, pady=(10, 0))
        ttk.Label(fila_f, text="Filas:").pack(side=tk.LEFT, padx=(0, 8))
        for texto, valor in (
            ("Todas", "todas"),
            ("Solo con coordenadas (punto)", "punto"),
            ("Solo por municipio", "municipio"),
        ):
            ttk.Radiobutton(
                fila_f, text=texto, variable=self.var_fuente, value=valor,
                command=self._actualizar_estimacion,
            ).pack(side=tk.LEFT, padx=(0, 12))

        listas = ttk.Frame(card_filtros)
        listas.pack(fill=tk.BOTH, expand=True, pady=(12, 0))
        listas.columnconfigure(0, weight=1)
        listas.columnconfigure(1, weight=1)
        listas.rowconfigure(1, weight=1)

        ttk.Label(
            listas, text="Departamentos (ninguno marcado = todos):",
        ).grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Label(
            listas, text="Columnas del predio a incluir:",
        ).grid(row=0, column=1, sticky="w")

        self.lista_deptos = self._listbox_con_scroll(listas, fila=1, columna=0, alto=6)
        self.lista_deptos.bind("<<ListboxSelect>>", lambda _e: self._actualizar_estimacion())
        self.lista_columnas = self._listbox_con_scroll(listas, fila=1, columna=1, alto=6)
        self.lista_columnas.bind("<<ListboxSelect>>", lambda _e: self._actualizar_estimacion())

        ttk.Label(
            listas,
            text="Ctrl+clic para varios. Menos columnas = archivo más liviano.",
            style="Sub.TLabel",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(4, 0))

        # --- Salida ---
        card_salida = ttk.LabelFrame(cuerpo, text="  Cómo entregarlo  ", padding=12)
        card_salida.pack(fill=tk.X, pady=(0, 10))
        fila_d = ttk.Frame(card_salida)
        fila_d.pack(fill=tk.X)
        ttk.Label(fila_d, text="Partir en:").pack(side=tk.LEFT, padx=(0, 8))
        for texto, valor in (
            ("Un solo archivo", "uno"),
            ("Un archivo por año", "anio"),
            ("Un archivo por departamento", "departamento"),
        ):
            ttk.Radiobutton(
                fila_d, text=texto, variable=self.var_dividir, value=valor,
                command=self._actualizar_estimacion,
            ).pack(side=tk.LEFT, padx=(0, 12))
        fila_fm = ttk.Frame(card_salida)
        fila_fm.pack(fill=tk.X, pady=(8, 0))
        ttk.Label(fila_fm, text="Formato:").pack(side=tk.LEFT, padx=(0, 8))
        ttk.Radiobutton(fila_fm, text="Excel (.xlsx)", variable=self.var_formato,
                        value="xlsx").pack(side=tk.LEFT, padx=(0, 12))
        ttk.Radiobutton(fila_fm, text="CSV (para tablas enormes)", variable=self.var_formato,
                        value="csv").pack(side=tk.LEFT)

        self.lbl_estimacion = ttk.Label(card_salida, text="", style="Sub.TLabel",
                                        wraplength=820, justify=tk.LEFT)
        self.lbl_estimacion.pack(anchor="w", pady=(10, 0))

        # --- Acciones ---
        acciones = ttk.Frame(cuerpo)
        acciones.pack(fill=tk.X, pady=(4, 8))
        self.btn_ejecutar = ttk.Button(
            acciones, text="Generar archivo", style="Primary.TButton", command=self._iniciar,
        )
        self.btn_ejecutar.pack(side=tk.LEFT)
        ttk.Button(acciones, text="Abrir carpeta de salida", style="Secondary.TButton",
                   command=self._abrir_salida).pack(side=tk.LEFT, padx=(10, 0))

        self.barra = ttk.Progressbar(cuerpo, style="USPL.Horizontal.TProgressbar",
                                     mode="determinate", maximum=100)
        self.barra.pack(fill=tk.X, pady=(4, 4))
        self.lbl_estado = ttk.Label(cuerpo, text="Listo.", style="Sub.TLabel")
        self.lbl_estado.pack(anchor="w")

        self.log_box = scrolledtext.ScrolledText(
            cuerpo, height=10, font=("Cascadia Mono", 9),
            bg="#10212F", fg="#D7E3EC", insertbackground="white",
            relief=tk.FLAT, wrap=tk.WORD,
        )
        self.log_box.pack(fill=tk.BOTH, expand=True, pady=(8, 0))
        self._toggle_meses()

    def _listbox_con_scroll(self, parent, *, fila: int, columna: int, alto: int) -> tk.Listbox:
        marco = ttk.Frame(parent)
        marco.grid(row=fila, column=columna, sticky="nsew", padx=(0, 8) if columna == 0 else 0)
        scroll = ttk.Scrollbar(marco, orient=tk.VERTICAL)
        lista = tk.Listbox(
            marco, selectmode=tk.EXTENDED, height=alto, exportselection=False,
            bg=BLANCO, fg=TEXTO, relief=tk.FLAT, highlightthickness=1,
            highlightbackground=BORDE, yscrollcommand=scroll.set,
        )
        scroll.configure(command=lista.yview)
        lista.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll.pack(side=tk.LEFT, fill=tk.Y)
        return lista

    def _fila_ruta(self, parent, etiqueta, variable, comando, fila: int) -> None:
        ttk.Label(parent, text=etiqueta).grid(row=fila, column=0, sticky="w", pady=4)
        ttk.Entry(parent, textvariable=variable, width=76).grid(
            row=fila, column=1, sticky="ew", padx=8, pady=4)
        ttk.Button(parent, text="Examinar…", style="Secondary.TButton",
                   command=comando).grid(row=fila, column=2, pady=4)
        parent.columnconfigure(1, weight=1)

    # -------------------------------------------------------------- lógica
    def _sugerir_ultimo_parquet(self) -> None:
        """Propone el Parquet más reciente de las carpetas habituales."""
        candidatos: list[Path] = []
        for carpeta in (
            Path(r"E:\MINISTERIO 2026\JULIO\PRECIPITACIONES"),
            Path(r"E:\MINISTERIO 2026\JULIO\INUNDACIONES\RESULTADOS_PRECIPITACION"),
        ):
            if carpeta.is_dir():
                candidatos.extend(carpeta.glob("*_precipitacion.parquet"))
        if not candidatos:
            return
        reciente = max(candidatos, key=lambda p: p.stat().st_mtime)
        self.var_parquet.set(str(reciente))
        self.var_salida.set(str(reciente.parent / "EXTRACTOS"))
        self._cargar_info()

    def _elegir_parquet(self) -> None:
        ruta = filedialog.askopenfilename(
            title="Parquet de precipitación (…_precipitacion.parquet)",
            filetypes=[("Parquet", "*.parquet"), ("Todos", "*.*")],
        )
        if ruta:
            self.var_parquet.set(ruta)
            if not self.var_salida.get().strip():
                self.var_salida.set(str(Path(ruta).parent / "EXTRACTOS"))
            self._cargar_info()

    def _elegir_salida(self) -> None:
        ruta = filedialog.askdirectory(title="Carpeta donde dejar los archivos")
        if ruta:
            self.var_salida.set(ruta)

    def _cargar_info(self) -> None:
        ruta = self.var_parquet.get().strip()
        if not ruta:
            return
        try:
            self.info = inspeccionar_parquet(ruta)
        except Exception as exc:
            self.info = None
            self.lbl_info.configure(text=f"No se pudo leer el archivo: {exc}")
            return

        info = self.info
        anios = info["anios"]
        self.lbl_info.configure(
            text=(
                f"{info['n_filas']:,} filas · {len(info['meses'])} meses "
                f"({anios[0]} – {anios[-1]}) · {len(info['atributos'])} columnas de "
                f"atributo · {info['peso_mb']:.0f} MB"
                if anios else
                f"{info['n_filas']:,} filas · sin columnas de mes reconocidas"
            )
        )
        if anios:
            self.var_anio_desde.set(anios[-1])
            self.var_anio_hasta.set(anios[-1])

        # Columnas de atributo disponibles, con las sugeridas ya marcadas
        self.lista_columnas.delete(0, tk.END)
        for i, col in enumerate(info["atributos"]):
            self.lista_columnas.insert(tk.END, col)
            if col in ATRIBUTOS_SUGERIDOS:
                self.lista_columnas.selection_set(i)

        # Dimensiones para estimar sin volver a leer el Parquet en cada clic
        self.lista_deptos.delete(0, tk.END)
        self.dim = None
        cols_dim = [c for c in (info["col_depto"], info["col_mpio"], "fuente_precip")
                    if c and c in info["columnas"]]
        if cols_dim:
            try:
                self.dim = pd.read_parquet(ruta, columns=cols_dim).astype("category")
                if info["col_depto"]:
                    for dep in sorted(self.dim[info["col_depto"]].dropna().astype(str).unique()):
                        self.lista_deptos.insert(tk.END, dep)
            except Exception as exc:
                self._log_ui(f"No se pudieron listar los departamentos: {exc}")
        self._actualizar_estimacion()

    def _dimensiones_filtradas(self) -> tuple[int, int, int]:
        """(filas de predio, municipios, departamentos) tras aplicar los filtros."""
        if self.info is None:
            return 0, 0, 0
        if self.dim is None:
            return self.info["n_filas"], 0, 0

        sub = self.dim
        deptos = self._deptos_marcados()
        col_d, col_m = self.info["col_depto"], self.info["col_mpio"]
        if deptos and col_d:
            sub = sub[sub[col_d].isin(deptos)]
        if self.var_fuente.get() != "todas" and "fuente_precip" in sub.columns:
            objetivo = (["punto"] if self.var_fuente.get() == "punto"
                        else ["municipio", "municipio_rescate"])
            sub = sub[sub["fuente_precip"].isin(objetivo)]

        n_predios = len(sub)
        n_mpios = 0
        if col_d and col_m and self.var_nivel.get() == "municipio":
            n_mpios = sub.groupby([col_d, col_m], observed=True).ngroups
        n_deptos = int(sub[col_d].nunique()) if col_d else 0
        return n_predios, n_mpios, n_deptos

    def _meses_marcados(self) -> set[str] | None:
        if self.var_todos_meses.get():
            return None
        return {m for m, v in self.vars_meses.items() if v.get()}

    def _deptos_marcados(self) -> list[str]:
        return [self.lista_deptos.get(i) for i in self.lista_deptos.curselection()]

    def _columnas_marcadas(self) -> list[str]:
        marcadas = [self.lista_columnas.get(i) for i in self.lista_columnas.curselection()]
        return marcadas or list(self.info["atributos"] if self.info else [])

    def _parse_anio(self, texto: str) -> int | None:
        texto = texto.strip()
        if not texto:
            return None
        if not texto.isdigit():
            raise ValueError(f"Año no válido: {texto}")
        return int(texto)

    def _actualizar_estimacion(self) -> None:
        if not self.info:
            return
        try:
            desde = self._parse_anio(self.var_anio_desde.get())
            hasta = self._parse_anio(self.var_anio_hasta.get())
        except ValueError:
            self.lbl_estimacion.configure(text="Revise los años.", foreground=ROJO_ERROR)
            return

        cols_mes = columnas_de_meses(
            self.info["meses"], anio_desde=desde, anio_hasta=hasta,
            numeros_mes=self._meses_marcados(),
        )
        n_periodos = len(cols_mes)
        anual = self.var_agregacion.get() in {"suma_anual", "promedio_anual"}
        if anual and cols_mes:
            n_periodos = len({c.split("_")[0] for c in cols_mes})

        n_predios, n_mpios, n_deptos = self._dimensiones_filtradas()
        nivel = self.var_nivel.get()
        if nivel == "municipio":
            n_filas = n_mpios or 1
            n_atrib = 4          # depto, municipio, código, n_predios
        elif nivel == "departamento":
            n_filas = n_deptos or 1
            n_atrib = 2
        else:
            n_filas = n_predios
            n_atrib = max(len(self._columnas_marcadas()), 1)

        if self.var_forma.get() == "larga":
            n_filas = n_filas * max(n_periodos, 1)
            # atributos + anio (+ mes, mes_num) + valor
            n_cols = n_atrib + (4 if not anual else 2)
        else:
            n_cols = n_atrib + n_periodos

        deptos = self._deptos_marcados()
        n_archivos = 1
        if self.var_dividir.get() == "anio" and cols_mes:
            n_archivos = max(1, len({c.split("_")[0] for c in cols_mes}))
        elif self.var_dividir.get() == "departamento":
            n_archivos = max(1, len(deptos) or n_deptos or self.lista_deptos.size())

        n_filas = int(n_filas / max(n_archivos, 1))
        celdas = n_filas * n_cols
        texto = (
            f"Estimado: ~{n_filas:,} filas × {n_cols} columnas en {n_archivos} archivo(s) "
            f"≈ {celdas:,.0f} celdas por archivo."
        )
        if self.var_formato.get() == "csv":
            color = VERDE_OK
            texto += "  CSV no tiene límite práctico."
        elif n_filas >= EXCEL_MAX_FILAS:
            color = ROJO_ERROR
            texto += f"  ⚠ Supera el máximo de Excel ({EXCEL_MAX_FILAS:,} filas): se escribirá CSV."
        elif celdas > EXCEL_CELDAS_ADVERTENCIA:
            color = AMBAR
            texto += "  ⚠ Excel lo abrirá, pero pesado y lento. Filtre más o parta la salida."
        else:
            color = VERDE_OK
            texto += "  Tamaño cómodo para Excel."
        self.lbl_estimacion.configure(text=texto, foreground=color)

    def _toggle_meses(self) -> None:
        if self.var_todos_meses.get():
            for var in self.vars_meses.values():
                var.set(True)
        self._actualizar_estimacion()

    def _abrir_salida(self) -> None:
        ruta = self.var_salida.get().strip()
        if not ruta:
            messagebox.showwarning("Salida", "Indique primero la carpeta de salida.")
            return
        p = Path(ruta)
        if p.suffix:
            p = p.parent
        p.mkdir(parents=True, exist_ok=True)
        os.startfile(str(p))  # noqa: S606

    def _log_ui(self, msg: str) -> None:
        self.log_box.insert(tk.END, msg + ("" if msg.endswith("\n") else "\n"))
        self.log_box.see(tk.END)

    def _procesar_cola(self) -> None:
        try:
            while True:
                tipo, dato = self.cola.get_nowait()
                if tipo == "log":
                    self._log_ui(dato)
                elif tipo == "progreso":
                    pct, texto = dato
                    self.barra["value"] = pct
                    self.lbl_estado.configure(text=texto or f"{pct}%")
                elif tipo == "fin":
                    self.en_ejecucion = False
                    self.btn_ejecutar.configure(state=tk.NORMAL)
                    ok, payload = dato
                    if ok:
                        self.barra["value"] = 100
                        self.lbl_estado.configure(text="Completado.")
                        prods = payload["productos"]
                        listado = "\n".join(Path(p).name for p in prods[:12])
                        if len(prods) > 12:
                            listado += f"\n… y {len(prods) - 12} más"
                        messagebox.showinfo(
                            "Extracción completada",
                            f"{payload['n_filas']:,} filas × {payload['n_columnas']} columnas\n"
                            f"Tiempo: {payload['segundos']}s\n\n"
                            f"Carpeta:\n{payload['carpeta']}\n\n{listado}",
                        )
                    else:
                        self.lbl_estado.configure(text="Error.")
                        messagebox.showerror("Error", str(payload))
        except queue.Empty:
            pass
        self.root.after(120, self._procesar_cola)

    def _iniciar(self) -> None:
        if self.en_ejecucion:
            return
        parquet = self.var_parquet.get().strip()
        salida = self.var_salida.get().strip()
        if not parquet or not Path(parquet).is_file():
            messagebox.showerror("Ruta", "Seleccione el archivo Parquet de precipitación.")
            return
        if not salida:
            messagebox.showerror("Ruta", "Indique la carpeta de salida.")
            return
        try:
            desde = self._parse_anio(self.var_anio_desde.get())
            hasta = self._parse_anio(self.var_anio_hasta.get())
        except ValueError as exc:
            messagebox.showerror("Años", str(exc))
            return
        meses = self._meses_marcados()
        if meses is not None and not meses:
            messagebox.showerror("Meses", "Seleccione al menos un mes.")
            return
        if not self.info:
            messagebox.showerror("Archivo", "No se pudo leer el contenido del Parquet.")
            return

        fuente = self.var_fuente.get()
        fuentes = None
        if fuente == "punto":
            fuentes = ["punto"]
        elif fuente == "municipio":
            fuentes = ["municipio", "municipio_rescate"]

        args = dict(
            ruta_parquet=parquet,
            ruta_salida=salida,
            atributos=self._columnas_marcadas(),
            anio_desde=desde,
            anio_hasta=hasta,
            numeros_mes=meses,
            agregacion=self.var_agregacion.get(),
            nivel_filas=self.var_nivel.get(),
            forma=self.var_forma.get(),
            departamentos=self._deptos_marcados() or None,
            fuentes=fuentes,
            dividir=self.var_dividir.get(),
            formato=self.var_formato.get(),
        )

        self.en_ejecucion = True
        self.btn_ejecutar.configure(state=tk.DISABLED)
        self.barra["value"] = 0
        self.log_box.delete("1.0", tk.END)
        self.lbl_estado.configure(text="Procesando…")

        def trabajador() -> None:
            def log(msg: str) -> None:
                self.cola.put(("log", msg))

            def prog(pct: int, texto: str = "") -> None:
                self.cola.put(("progreso", (pct, texto)))

            try:
                resultado = exportar(**args, log=log, progreso=prog)
                self.cola.put(("fin", (True, resultado)))
            except Exception as exc:
                log("\nERROR:\n" + traceback.format_exc())
                self.cola.put(("fin", (False, str(exc))))

        threading.Thread(target=trabajador, daemon=True).start()

    def _al_cerrar(self) -> None:
        if self.en_ejecucion:
            if not messagebox.askyesno(
                "Proceso en curso", "Hay una extracción en ejecución. ¿Cerrar de todas formas?"
            ):
                return
        self.root.destroy()

    def ejecutar(self) -> None:
        self.root.mainloop()


def main() -> int:
    VentanaExtractor().ejecutar()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
