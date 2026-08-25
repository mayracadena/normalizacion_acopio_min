"""
Organiza archivos de liquidación por PERIODO REPORTE.

Lee el registro histórico (columna "Archivo de liqidación de leche cruda" y
"PERIODO REPORTE"), recorre la carpeta elegida y mueve cada Excel a una
carpeta con el nombre del periodo (ej. "mayo 2026").

Integración con la app
----------------------
Registrado como proceso de tipo "ventana". Desde el Centro de Procesos USPL
(pestaña Utilidades) se abre esta ventana de escritorio.

Comportamiento ante carpetas nuevas (mes siguiente)
-------------------------------------------------
Por defecto SOLO procesa carpetas que NO se llaman como un periodo
(ej. "Liquidacion 2026-08-15"). Las ya organizadas ("mayo 2026", ...) se omiten.

Reproceso (archivo que ya existe en el destino)
-----------------------------------------------
Si el archivo ya estaba en la carpeta del periodo, se REEMPLAZA por la versión
nueva; no se crea "_dup1". El sufijo "_dupN" solo aparece cuando en la MISMA
corrida hay dos archivos DISTINTOS (contenido diferente) con el mismo nombre.

Uso CLI:
  python organizar_liquidacion_por_periodo.py
  python organizar_liquidacion_por_periodo.py --no-interactivo --origen "..."
  python organizar_liquidacion_por_periodo.py --ejecutar
"""

from __future__ import annotations

import argparse
import hashlib
import logging
import os
import queue
import re
import shutil
import sys
import threading
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

LOGGER = logging.getLogger("organizar_liquidacion_por_periodo")

# Rutas por defecto
DIR_PROYECTO = Path(__file__).resolve().parent
REGISTRO_DEFAULT = DIR_PROYECTO / "config" / "REGISTRO HISTORICO DE REPORTES.xlsm"
ORIGEN_DEFAULT = Path(r"C:\Users\mayay\OneDrive\Ministerio de Agricultura\LIQUIDACION")
LOGS_DIR = DIR_PROYECTO / "logs"

COL_ARCHIVO = "Archivo de liqidación de leche cruda"
COL_PERIODO = "PERIODO REPORTE"
COL_END_FECHA = "END - Fecha"
COL_END_HORA = "END - Hora"

# Hoja oficial del Kobo. Otras hojas del .xlsm (p. ej. "Datos") pueden
# repetir el mismo archivo con otro PERIODO REPORTE y generan falsos conflictos.
HOJA_REGISTRO_PRINCIPAL = "REGISTRO HISTORICO DE REPORTES"

EXTENSIONES = {".xlsx", ".xlsm", ".xls"}

PERIODO_FOLDER_RE = re.compile(
    r"^(enero|febrero|marzo|abril|mayo|junio|julio|agosto|"
    r"septiembre|octubre|noviembre|diciembre)\s+\d{4}$",
    re.IGNORECASE,
)
LOTE_FOLDER_RE = re.compile(r"^liquidaci[oó]n\s+\d{4}-\d{2}-\d{2}$", re.IGNORECASE)

# Estados que representan un movimiento (real o simulado) del archivo.
ESTADOS_MOVIMIENTO = [
    "pendiente_mover",
    "pendiente_mover_reemplazo",
    "pendiente_mover_renombrado",
    "movido",
    "movido_reemplazado",
    "movido_renombrado",
]
ESTADOS_MOVIDOS = ["movido", "movido_reemplazado", "movido_renombrado"]


# ---------------------------------------------------------------------------
# Utilidades de texto / rutas
# ---------------------------------------------------------------------------

def configurar_logging(verbose: bool = False) -> None:
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    nivel = logging.DEBUG if verbose else logging.INFO
    root = logging.getLogger()
    if not root.handlers:
        logging.basicConfig(
            level=nivel,
            format="%(asctime)s - %(levelname)s - %(message)s",
            handlers=[
                logging.StreamHandler(sys.stdout),
                logging.FileHandler(
                    LOGS_DIR / f"{datetime.now():%Y%m%d_%H%M%S}_organizar_liquidacion.log",
                    encoding="utf-8",
                ),
            ],
        )
    else:
        root.setLevel(nivel)


def texto(valor: Any) -> str:
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    if isinstance(valor, float) and valor == int(valor):
        return str(int(valor))
    return str(valor).strip()


def limpiar_nombre_archivo(valor: Any) -> str | None:
    nombre = texto(valor).replace("\\", "/")
    if not nombre:
        return None
    return nombre.rsplit("/", 1)[-1].strip() or None


def normalizar_clave_archivo(valor: Any) -> str | None:
    nombre = limpiar_nombre_archivo(valor)
    if not nombre:
        return None
    nfkd = unicodedata.normalize("NFKD", nombre)
    sin_acentos = "".join(c for c in nfkd if not unicodedata.combining(c))
    clave = sin_acentos.casefold().strip()
    clave = re.sub(r"\s+", " ", clave)
    clave = re.sub(r"\s*([_\-])\s*", r"\1", clave)
    clave = clave.replace(" ", "_")
    clave = re.sub(r"_+", "_", clave)
    return clave


def normalizar_periodo(valor: Any) -> str | None:
    p = texto(valor)
    if not p:
        return None
    p = re.sub(r"\s+", " ", p.strip().lower())
    if PERIODO_FOLDER_RE.match(p):
        return p
    fecha = pd.to_datetime(valor, errors="coerce", dayfirst=True)
    if not pd.isna(fecha):
        meses = {
            1: "enero", 2: "febrero", 3: "marzo", 4: "abril",
            5: "mayo", 6: "junio", 7: "julio", 8: "agosto",
            9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre",
        }
        return f"{meses[int(fecha.month)]} {int(fecha.year)}"
    return p if p else None


def parsear_fecha_hora_kobo(fecha: Any, hora: Any) -> pd.Timestamp:
    fecha_parseada = pd.to_datetime(fecha, errors="coerce")
    if pd.isna(fecha_parseada):
        return pd.NaT
    fecha_base = fecha_parseada.normalize()

    texto_hora = texto(hora).replace(",", ".")
    numero_hora = pd.to_numeric(texto_hora, errors="coerce")
    if pd.notna(numero_hora) and 0 <= float(numero_hora) < 1:
        return fecha_base + pd.to_timedelta(float(numero_hora), unit="D")

    delta_hora = pd.to_timedelta(texto_hora, errors="coerce")
    if pd.notna(delta_hora):
        return fecha_base + delta_hora
    return fecha_base


def es_carpeta_periodo(nombre: str) -> bool:
    return bool(PERIODO_FOLDER_RE.match(nombre.strip()))


def es_carpeta_lote(nombre: str) -> bool:
    return bool(LOTE_FOLDER_RE.match(nombre.strip()))


def obtener_carpeta_periodo_actual(ruta: Path, raiz: Path) -> str | None:
    try:
        rel = ruta.resolve().relative_to(raiz.resolve())
    except ValueError:
        for parte in ruta.resolve().parts:
            if es_carpeta_periodo(parte):
                return normalizar_periodo(parte)
        return None
    for parte in rel.parts[:-1]:
        if es_carpeta_periodo(parte):
            return normalizar_periodo(parte)
    return None


def esta_dentro_de_carpeta_periodo(ruta: Path, raiz: Path) -> bool:
    return obtener_carpeta_periodo_actual(ruta, raiz) is not None


def carpeta_origen_relativa(ruta: Path, raiz: Path) -> str:
    try:
        rel = ruta.resolve().parent.relative_to(raiz.resolve())
        return str(rel) if str(rel) != "." else "(raiz)"
    except ValueError:
        return str(ruta.parent)


def sugerir_destino_base(origen: Path) -> Path:
    if es_carpeta_lote(origen.name):
        return origen.parent
    return origen


# ---------------------------------------------------------------------------
# Carga del registro y procesamiento
# ---------------------------------------------------------------------------

def _seleccionar_hojas_registro(
    hojas: dict[str, pd.DataFrame],
    log: Callable[[str], None] | None = None,
) -> list[tuple[str, pd.DataFrame, bool]]:
    """
    Elige qué hojas del .xlsm alimentar el mapa archivo→periodo.

    Prioridad:
      1) Hoja oficial HOJA_REGISTRO_PRINCIPAL (fuente Kobo).
      2) Si no existe, cualquier hoja con las columnas requeridas.

    Las hojas auxiliares (Datos, REPORTE DE VOLUMEN DE ACOPIO, …) NO se
    mezclan con la principal: repiten archivos con PERIODO REPORTE distinto
    y generaban falsos positivos en Conflictos_periodo.
    """
    def _log(msg: str) -> None:
        LOGGER.info(msg)
        if log:
            log(msg)

    def _tiene_columnas(df: pd.DataFrame) -> bool:
        cols = {str(c).strip() for c in df.columns}
        return COL_ARCHIVO in cols and COL_PERIODO in cols

    # Búsqueda case-insensitive del nombre oficial
    principal = None
    for nombre in hojas:
        if nombre.strip().casefold() == HOJA_REGISTRO_PRINCIPAL.casefold():
            principal = nombre
            break

    if principal is not None and _tiene_columnas(hojas[principal]):
        omitidas = [
            n for n in hojas
            if n != principal and _tiene_columnas(hojas[n])
        ]
        if omitidas:
            _log(
                f"Usando solo la hoja oficial '{principal}'. "
                f"Se omiten (para evitar falsos conflictos de periodo): "
                f"{', '.join(omitidas)}"
            )
        else:
            _log(f"Usando hoja oficial: '{principal}'")
        return [(principal, hojas[principal], True)]

    if principal is not None:
        _log(
            f"Hoja '{principal}' sin columnas requeridas "
            f"({COL_ARCHIVO} / {COL_PERIODO}). Se buscan otras hojas."
        )

    candidatas: list[tuple[str, pd.DataFrame, bool]] = []
    for nombre, df in hojas.items():
        if _tiene_columnas(df):
            candidatas.append((nombre, df, False))
        else:
            _log(
                f"Hoja '{nombre}' sin columnas requeridas "
                f"({COL_ARCHIVO} / {COL_PERIODO}). Se omite."
            )

    if not candidatas:
        raise ValueError(
            f"Ninguna hoja del registro tiene las columnas "
            f"'{COL_ARCHIVO}' y '{COL_PERIODO}'."
        )

    _log(
        "No se encontró la hoja oficial del registro. "
        f"Usando: {', '.join(n for n, _, _ in candidatas)}"
    )
    return candidatas


def cargar_mapa_archivo_periodo(
    ruta_registro: Path,
    log: Callable[[str], None] | None = None,
) -> tuple[dict[str, str], list[dict[str, Any]]]:
    def _log(msg: str) -> None:
        LOGGER.info(msg)
        if log:
            log(msg)

    if not ruta_registro.exists():
        raise FileNotFoundError(f"No se encuentra el registro: {ruta_registro}")

    _log(f"Leyendo registro: {ruta_registro}")
    hojas = pd.read_excel(ruta_registro, sheet_name=None, engine="openpyxl", dtype=object)

    hojas_a_usar = _seleccionar_hojas_registro(hojas, log=log)

    votos: dict[str, Counter[str]] = defaultdict(Counter)
    nombre_original: dict[str, str] = {}
    ultima_fila: dict[str, tuple[tuple[int, int, int], str]] = {}
    conflictos_detalle: list[dict[str, Any]] = []
    total_filas_con_archivo = 0
    orden_global = 0

    for nombre_hoja, df, _es_principal in hojas_a_usar:
        cols = {str(c).strip(): c for c in df.columns}
        col_a = cols[COL_ARCHIVO]
        col_p = cols[COL_PERIODO]
        col_end_fecha = cols.get(COL_END_FECHA)
        col_end_hora = cols.get(COL_END_HORA)
        n_validas = 0
        for _, row in df.iterrows():
            orden_global += 1
            nombre = limpiar_nombre_archivo(row[col_a])
            periodo = normalizar_periodo(row[col_p])
            if not nombre or not periodo:
                continue
            clave = normalizar_clave_archivo(nombre)
            if not clave:
                continue
            votos[clave][periodo] += 1
            nombre_original.setdefault(clave, nombre)
            fecha_hora = parsear_fecha_hora_kobo(
                row[col_end_fecha] if col_end_fecha is not None else None,
                row[col_end_hora] if col_end_hora is not None else None,
            )
            orden_fecha = (
                1 if pd.notna(fecha_hora) else 0,
                int(fecha_hora.value) if pd.notna(fecha_hora) else -1,
                orden_global,
            )
            anterior = ultima_fila.get(clave)
            if anterior is None or orden_fecha > anterior[0]:
                ultima_fila[clave] = (orden_fecha, periodo)
            n_validas += 1
            total_filas_con_archivo += 1
        _log(f"Hoja '{nombre_hoja}': {n_validas} filas con archivo+periodo")

    mapa: dict[str, str] = {}
    for clave, contador in votos.items():
        periodo_ganador = ultima_fila[clave][1]
        mapa[clave] = periodo_ganador
        if len(contador) > 1:
            conflictos_detalle.append(
                {
                    "archivo": nombre_original.get(clave, clave),
                    "periodos": " | ".join(f"{p}({n})" for p, n in contador.most_common()),
                    "periodo_elegido": periodo_ganador,
                    "criterio": "última carga según END - Fecha/Hora",
                }
            )

    _log(
        f"Mapa construido: {len(mapa)} archivos únicos, "
        f"{len(conflictos_detalle)} con periodos conflictivos "
        f"(de {total_filas_con_archivo} filas)"
    )
    return mapa, conflictos_detalle


def listar_excels(
    raiz: Path,
    solo_pendientes: bool = True,
) -> tuple[list[Path], int]:
    if not raiz.exists():
        raise FileNotFoundError(f"No existe la carpeta de liquidación: {raiz}")

    archivos: list[Path] = []
    omitidos = 0
    for p in raiz.rglob("*"):
        if not p.is_file():
            continue
        if p.suffix.lower() not in EXTENSIONES:
            continue
        if p.name.lower().startswith("reporte_organizacion_liquidacion"):
            continue
        if solo_pendientes and esta_dentro_de_carpeta_periodo(p, raiz):
            omitidos += 1
            continue
        archivos.append(p)
    return archivos, omitidos


def destino_unico(destino: Path, reservados: set[str] | None = None) -> Path:
    """Nombre libre con sufijo _dupN.

    Solo se usa cuando en la MISMA corrida dos archivos distintos apuntan al
    mismo destino; si el destino existe de una corrida anterior se sobrescribe
    (ver `mover_reemplazando`).
    """
    reservados = reservados or set()

    def ocupado(ruta: Path) -> bool:
        return ruta.exists() or str(ruta).casefold() in reservados

    if not ocupado(destino):
        return destino
    stem, suf = destino.stem, destino.suffix
    n = 1
    while True:
        candidato = destino.with_name(f"{stem}_dup{n}{suf}")
        if not ocupado(candidato):
            return candidato
        n += 1


def mismo_contenido(a: Path, b: Path) -> bool:
    """True si los dos archivos son byte a byte iguales."""
    try:
        if a.stat().st_size != b.stat().st_size:
            return False
        h = []
        for ruta in (a, b):
            md5 = hashlib.md5()
            with open(ruta, "rb") as fh:
                for bloque in iter(lambda: fh.read(1024 * 1024), b""):
                    md5.update(bloque)
            h.append(md5.hexdigest())
        return h[0] == h[1]
    except OSError:
        return False


def mover_reemplazando(origen: Path, destino: Path) -> None:
    """Mueve sobrescribiendo el destino si ya existía."""
    try:
        os.replace(str(origen), str(destino))
    except OSError:
        # Distinta unidad (o rename no permitido): copiar encima y borrar.
        shutil.copy2(str(origen), str(destino))
        os.unlink(str(origen))


def procesar(
    origen: Path,
    destino_raiz: Path,
    mapa: dict[str, str],
    ejecutar: bool,
    solo_pendientes: bool = True,
    log: Callable[[str], None] | None = None,
    progreso: Callable[[int, int], None] | None = None,
) -> pd.DataFrame:
    def _log(msg: str) -> None:
        LOGGER.info(msg)
        if log:
            log(msg)

    archivos, omitidos = listar_excels(origen, solo_pendientes=solo_pendientes)
    _log(
        "Alcance: "
        + (
            "solo carpetas pendientes (no tipo periodo)"
            if solo_pendientes
            else "todas las carpetas (incluye organizadas)"
        )
    )
    _log(f"Archivos Excel a evaluar: {len(archivos)}")
    if solo_pendientes and omitidos:
        _log(f"Omitidos por estar ya en carpeta de periodo: {omitidos}")

    filas: list[dict[str, Any]] = []
    contadores: Counter[str] = Counter()
    total = len(archivos)
    # Destinos ya tomados en ESTA corrida (para no pisar dos archivos
    # distintos que se llaman igual y caen en el mismo periodo).
    destinos_reservados: dict[str, Path] = {}

    for i, ruta in enumerate(archivos, start=1):
        if progreso:
            progreso(i, total)
        if i % 1000 == 0 or i == total:
            _log(f"Procesando {i} / {total} ...")

        clave = normalizar_clave_archivo(ruta.name)
        carpeta_orig = carpeta_origen_relativa(ruta, origen)
        periodo_actual = obtener_carpeta_periodo_actual(ruta, destino_raiz)
        if periodo_actual is None:
            periodo_actual = obtener_carpeta_periodo_actual(ruta, origen)

        if not clave or clave not in mapa:
            estado = "sin_match_registro"
            filas.append(
                {
                    "archivo": ruta.name,
                    "carpeta_origen": carpeta_orig,
                    "ruta_origen": str(ruta),
                    "periodo_reporte": None,
                    "carpeta_destino": None,
                    "ruta_destino": None,
                    "estado": estado,
                    "accion": "omitido",
                    "observacion": (
                        "Nombre no encontrado en columna "
                        "Archivo de liqidación de leche cruda"
                    ),
                }
            )
            contadores[estado] += 1
            continue

        periodo = mapa[clave]
        carpeta_dest_rel = periodo
        dest_dir = destino_raiz / periodo
        dest_path = dest_dir / ruta.name

        if periodo_actual == periodo:
            try:
                rel_padre = ruta.resolve().parent.relative_to(destino_raiz.resolve())
                ya_en_raiz_periodo = str(rel_padre).casefold() == periodo.casefold()
            except ValueError:
                ya_en_raiz_periodo = False

            if ya_en_raiz_periodo:
                estado = "ya_organizado"
                filas.append(
                    {
                        "archivo": ruta.name,
                        "carpeta_origen": carpeta_orig,
                        "ruta_origen": str(ruta),
                        "periodo_reporte": periodo,
                        "carpeta_destino": carpeta_dest_rel,
                        "ruta_destino": str(ruta),
                        "estado": estado,
                        "accion": "ninguna",
                        "observacion": "Ya está en la carpeta del periodo correcto",
                    }
                )
                contadores[estado] += 1
                continue

        renombrado = False
        reemplaza = False
        dest_final = dest_path
        mismo_archivo = dest_path.exists() and dest_path.resolve() == ruta.resolve()

        clave_dest = str(dest_path).casefold()
        origen_previo = destinos_reservados.get(clave_dest)

        if origen_previo is not None and not mismo_archivo:
            # En modo ejecutar el archivo previo ya se movió al destino.
            referencia = dest_path if dest_path.exists() else origen_previo
            if mismo_contenido(ruta, referencia):
                # Copia idéntica del mismo archivo: no tiene sentido duplicarla.
                reemplaza = True
            else:
                # Dos archivos DISTINTOS con el mismo nombre en esta corrida:
                # no se pueden pisar entre sí.
                dest_final = destino_unico(dest_path, set(destinos_reservados))
                renombrado = True
        elif dest_path.exists() and not mismo_archivo:
            # Ya estaba de una corrida anterior: se reemplaza (reproceso).
            reemplaza = True

        destinos_reservados[str(dest_final).casefold()] = ruta

        observacion = ""
        if renombrado:
            observacion = (
                f"Otro archivo distinto ya ocupó el destino en esta corrida; "
                f"se usará el nombre {dest_final.name}"
            )
        elif reemplaza:
            observacion = (
                "Copia idéntica ya movida en esta corrida; se reemplaza"
                if origen_previo is not None
                else "Ya existía en el destino; se reemplaza por esta versión"
            )

        if ejecutar:
            try:
                dest_dir.mkdir(parents=True, exist_ok=True)
                if reemplaza:
                    mover_reemplazando(ruta, dest_final)
                    estado = "movido_reemplazado"
                else:
                    shutil.move(str(ruta), str(dest_final))
                    estado = "movido_renombrado" if renombrado else "movido"
                accion = "mover"
            except Exception as exc:  # noqa: BLE001
                estado = "error"
                accion = "error"
                observacion = f"{observacion}; ERROR: {exc}".strip("; ")
                dest_final = dest_path
                _log(f"Error moviendo {ruta} -> {dest_path}: {exc}")
        else:
            if renombrado:
                estado = "pendiente_mover_renombrado"
            elif reemplaza:
                estado = "pendiente_mover_reemplazo"
            else:
                estado = "pendiente_mover"
            accion = "simular_mover"

        filas.append(
            {
                "archivo": ruta.name,
                "carpeta_origen": carpeta_orig,
                "ruta_origen": str(ruta),
                "periodo_reporte": periodo,
                "carpeta_destino": carpeta_dest_rel,
                "ruta_destino": str(dest_final),
                "estado": estado,
                "accion": accion,
                "observacion": observacion,
            }
        )
        contadores[estado] += 1

    _log("Resumen por estado:")
    for k, v in sorted(contadores.items(), key=lambda x: (-x[1], x[0])):
        _log(f"  {k}: {v}")

    return pd.DataFrame(filas)


def guardar_reporte(
    df: pd.DataFrame,
    conflictos: list[dict[str, Any]],
    ruta_reporte: Path,
    origen: Path,
    destino: Path,
    registro: Path,
    ejecutar: bool,
    solo_pendientes: bool,
) -> Path:
    ruta_reporte.parent.mkdir(parents=True, exist_ok=True)

    resumen = (
        df.groupby("estado", dropna=False)
        .size()
        .reset_index(name="cantidad")
        .sort_values("cantidad", ascending=False)
    )
    meta = pd.DataFrame(
        [
            {"campo": "fecha_ejecucion", "valor": datetime.now().isoformat(timespec="seconds")},
            {
                "campo": "modo",
                "valor": "EJECUTAR (movió archivos)" if ejecutar else "DRY-RUN (solo simulación)",
            },
            {
                "campo": "alcance_carpetas",
                "valor": (
                    "solo_pendientes (omite carpetas tipo 'mayo 2026')"
                    if solo_pendientes
                    else "todas (incluye organizadas)"
                ),
            },
            {"campo": "origen", "valor": str(origen)},
            {"campo": "destino", "valor": str(destino)},
            {"campo": "registro", "valor": str(registro)},
            {"campo": "total_archivos_evaluados", "valor": len(df)},
            {
                "campo": "a_mover",
                "valor": int(
                    df["estado"].isin(ESTADOS_MOVIMIENTO).sum()
                ),
            },
            {
                "campo": "sin_match",
                "valor": int((df["estado"] == "sin_match_registro").sum()),
            },
            {
                "campo": "ya_organizados",
                "valor": int((df["estado"] == "ya_organizado").sum()),
            },
            {
                "campo": "reemplazados",
                "valor": int(
                    df["estado"]
                    .isin(["movido_reemplazado", "pendiente_mover_reemplazo"])
                    .sum()
                ),
            },
        ]
    )

    df_conflictos = (
        pd.DataFrame(conflictos)
        if conflictos
        else pd.DataFrame(columns=["archivo", "periodos", "periodo_elegido"])
    )

    cols = [
        "archivo",
        "carpeta_origen",
        "carpeta_destino",
        "periodo_reporte",
        "estado",
        "accion",
        "observacion",
        "ruta_origen",
        "ruta_destino",
    ]
    df_out = df.reindex(columns=cols)

    with pd.ExcelWriter(ruta_reporte, engine="openpyxl") as writer:
        meta.to_excel(writer, sheet_name="Resumen", index=False)
        resumen.to_excel(writer, sheet_name="Resumen", index=False, startrow=len(meta) + 3)
        df_out.to_excel(writer, sheet_name="Detalle", index=False)
        df_conflictos.to_excel(writer, sheet_name="Conflictos_periodo", index=False)

        movs = df_out[df_out["estado"].isin(ESTADOS_MOVIMIENTO)]
        movs.to_excel(writer, sheet_name="Movimientos", index=False)

        sin_match = df_out[df_out["estado"] == "sin_match_registro"]
        sin_match.to_excel(writer, sheet_name="Sin_match", index=False)

    LOGGER.info("Reporte guardado: %s", ruta_reporte)
    return ruta_reporte


# ---------------------------------------------------------------------------
# Ventana de escritorio (integración con la app)
# ---------------------------------------------------------------------------

class VentanaOrganizarLiquidacion:
    """Ventana Tkinter del proceso, al estilo de las demás herramientas."""

    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Organizar liquidación por PERIODO REPORTE — USPL")
        self.root.geometry("820x640")
        self.root.minsize(720, 560)

        self.cola: queue.Queue = queue.Queue()
        self.en_ejecucion = False
        self.ruta_reporte: Path | None = None

        self.var_origen = tk.StringVar(
            value=str(ORIGEN_DEFAULT) if ORIGEN_DEFAULT.exists() else ""
        )
        self.var_destino = tk.StringVar(
            value=str(ORIGEN_DEFAULT) if ORIGEN_DEFAULT.exists() else ""
        )
        self.var_registro = tk.StringVar(
            value=str(REGISTRO_DEFAULT) if REGISTRO_DEFAULT.exists() else ""
        )
        self.var_solo_pendientes = tk.BooleanVar(value=True)
        self.var_modo = tk.StringVar(value="simular")  # simular | ejecutar

        self._construir_ui()
        self._centrar()
        self.root.after(120, self._procesar_cola)
        self.root.protocol("WM_DELETE_WINDOW", self._al_cerrar)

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

    def _construir_ui(self) -> None:
        marco = ttk.Frame(self.root, padding=14)
        marco.pack(fill=tk.BOTH, expand=True)

        titulo = ttk.Label(
            marco,
            text="Organizar liquidación por periodo de reporte",
            font=("Segoe UI", 13, "bold"),
        )
        titulo.pack(anchor=tk.W)

        desc = ttk.Label(
            marco,
            text=(
                "Clasifica los Excel de liquidación según la columna "
                "PERIODO REPORTE del registro histórico (ej. mayo 2026).\n"
                "Elija la carpeta a procesar (raíz LIQUIDACION o un lote "
                "Liquidacion YYYY-MM-DD)."
            ),
            wraplength=780,
            justify=tk.LEFT,
        )
        desc.pack(anchor=tk.W, pady=(4, 12))

        # --- Rutas ---
        grp = ttk.LabelFrame(marco, text="Rutas", padding=10)
        grp.pack(fill=tk.X, pady=(0, 10))

        self._fila_ruta(
            grp, 0, "Carpeta a organizar (origen):",
            self.var_origen, self._elegir_origen, es_carpeta=True,
        )
        self._fila_ruta(
            grp, 1, "Base destino (carpetas mayo 2026, …):",
            self.var_destino, self._elegir_destino, es_carpeta=True,
        )
        self._fila_ruta(
            grp, 2, "Registro histórico:",
            self.var_registro, self._elegir_registro, es_carpeta=False,
        )

        # --- Opciones ---
        opc = ttk.LabelFrame(marco, text="Opciones", padding=10)
        opc.pack(fill=tk.X, pady=(0, 10))

        ttk.Checkbutton(
            opc,
            text=(
                "Solo carpetas pendientes (omite las ya organizadas: "
                "mayo 2026, junio 2026, …)"
            ),
            variable=self.var_solo_pendientes,
        ).pack(anchor=tk.W)

        fila_modo = ttk.Frame(opc)
        fila_modo.pack(anchor=tk.W, pady=(8, 0))
        ttk.Label(fila_modo, text="Modo:").pack(side=tk.LEFT, padx=(0, 10))
        ttk.Radiobutton(
            fila_modo,
            text="Simular (dry-run, no mueve archivos)",
            variable=self.var_modo,
            value="simular",
        ).pack(side=tk.LEFT, padx=(0, 14))
        ttk.Radiobutton(
            fila_modo,
            text="Ejecutar (mover archivos)",
            variable=self.var_modo,
            value="ejecutar",
        ).pack(side=tk.LEFT)

        # --- Botones ---
        fila_btn = ttk.Frame(marco)
        fila_btn.pack(fill=tk.X, pady=(0, 8))

        self.btn_iniciar = ttk.Button(
            fila_btn, text="Iniciar", command=self._iniciar, width=16,
        )
        self.btn_iniciar.pack(side=tk.LEFT)

        self.btn_abrir_reporte = ttk.Button(
            fila_btn,
            text="Abrir reporte Excel",
            command=self._abrir_reporte,
            state=tk.DISABLED,
            width=18,
        )
        self.btn_abrir_reporte.pack(side=tk.LEFT, padx=(8, 0))

        self.btn_abrir_destino = ttk.Button(
            fila_btn,
            text="Abrir carpeta destino",
            command=self._abrir_destino,
            width=18,
        )
        self.btn_abrir_destino.pack(side=tk.LEFT, padx=(8, 0))

        ttk.Button(fila_btn, text="Cerrar", command=self._al_cerrar, width=12).pack(
            side=tk.RIGHT
        )

        # --- Progreso ---
        self.etiqueta_estado = ttk.Label(marco, text="Listo. Configure las rutas e inicie.")
        self.etiqueta_estado.pack(anchor=tk.W, pady=(4, 2))
        self.progreso = ttk.Progressbar(marco, mode="determinate", maximum=100)
        self.progreso.pack(fill=tk.X, pady=(0, 8))

        # --- Log ---
        ttk.Label(marco, text="Registro de la ejecución:").pack(anchor=tk.W)
        self.texto_log = scrolledtext.ScrolledText(
            marco, height=16, state=tk.DISABLED, font=("Consolas", 9), wrap=tk.WORD,
        )
        self.texto_log.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

    def _fila_ruta(
        self,
        padre: ttk.Frame,
        fila: int,
        etiqueta: str,
        variable: tk.StringVar,
        comando,
        *,
        es_carpeta: bool,
    ) -> None:
        ttk.Label(padre, text=etiqueta).grid(row=fila, column=0, sticky=tk.W, pady=3)
        entrada = ttk.Entry(padre, textvariable=variable, width=78)
        entrada.grid(row=fila, column=1, sticky=tk.EW, padx=6, pady=3)
        ttk.Button(padre, text="Examinar…", command=comando, width=12).grid(
            row=fila, column=2, pady=3
        )
        padre.columnconfigure(1, weight=1)

    def _elegir_origen(self) -> None:
        inicial = self.var_origen.get() or str(ORIGEN_DEFAULT)
        ruta = filedialog.askdirectory(
            parent=self.root,
            title="Seleccione la carpeta a organizar (raíz o un lote)",
            initialdir=inicial if Path(inicial).exists() else str(DIR_PROYECTO),
        )
        if not ruta:
            return
        self.var_origen.set(ruta)
        origen = Path(ruta)
        # Sugerir destino si está vacío o coincide con el origen anterior de lote
        actual_dest = self.var_destino.get().strip()
        if not actual_dest or es_carpeta_lote(Path(actual_dest).name):
            self.var_destino.set(str(sugerir_destino_base(origen)))
        elif es_carpeta_lote(origen.name):
            self.var_destino.set(str(sugerir_destino_base(origen)))

    def _elegir_destino(self) -> None:
        inicial = self.var_destino.get() or self.var_origen.get() or str(ORIGEN_DEFAULT)
        ruta = filedialog.askdirectory(
            parent=self.root,
            title="Seleccione la carpeta BASE donde crear periodos (mayo 2026, …)",
            initialdir=inicial if Path(inicial).exists() else str(DIR_PROYECTO),
        )
        if ruta:
            self.var_destino.set(ruta)

    def _elegir_registro(self) -> None:
        inicial = self.var_registro.get() or str(REGISTRO_DEFAULT)
        ruta = filedialog.askopenfilename(
            parent=self.root,
            title="Seleccione REGISTRO HISTORICO DE REPORTES",
            initialdir=str(Path(inicial).parent) if Path(inicial).exists() else str(DIR_PROYECTO / "config"),
            filetypes=[
                ("Excel macro", "*.xlsm"),
                ("Excel", "*.xlsx"),
                ("Todos", "*.*"),
            ],
        )
        if ruta:
            self.var_registro.set(ruta)

    def _log_ui(self, mensaje: str) -> None:
        self.cola.put(("log", mensaje))

    def _set_estado(self, mensaje: str) -> None:
        self.cola.put(("estado", mensaje))

    def _set_progreso(self, actual: int, total: int) -> None:
        self.cola.put(("progreso", (actual, total)))

    def _procesar_cola(self) -> None:
        try:
            while True:
                tipo, contenido = self.cola.get_nowait()
                if tipo == "log":
                    self.texto_log.config(state=tk.NORMAL)
                    self.texto_log.insert(tk.END, str(contenido) + "\n")
                    self.texto_log.see(tk.END)
                    self.texto_log.config(state=tk.DISABLED)
                elif tipo == "estado":
                    self.etiqueta_estado.config(text=str(contenido))
                elif tipo == "progreso":
                    actual, total = contenido
                    if total <= 0:
                        self.progreso["value"] = 0
                    else:
                        self.progreso["value"] = min(100, int(actual * 100 / total))
                elif tipo == "fin":
                    self.en_ejecucion = False
                    self.btn_iniciar.config(state=tk.NORMAL)
                    self.ruta_reporte = Path(contenido["reporte"]) if contenido.get("reporte") else None
                    if self.ruta_reporte:
                        self.btn_abrir_reporte.config(state=tk.NORMAL)
                    self.etiqueta_estado.config(text=contenido.get("mensaje", "Terminado"))
                    self.progreso["value"] = 100
                    messagebox.showinfo(
                        "Proceso terminado",
                        contenido.get("mensaje", "Terminado"),
                        parent=self.root,
                    )
                elif tipo == "error":
                    self.en_ejecucion = False
                    self.btn_iniciar.config(state=tk.NORMAL)
                    self.etiqueta_estado.config(text="Error en la ejecución")
                    messagebox.showerror("Error", str(contenido), parent=self.root)
        except queue.Empty:
            pass
        self.root.after(120, self._procesar_cola)

    def _iniciar(self) -> None:
        if self.en_ejecucion:
            return

        origen = Path(self.var_origen.get().strip())
        destino = Path(self.var_destino.get().strip())
        registro = Path(self.var_registro.get().strip())
        solo_pendientes = bool(self.var_solo_pendientes.get())
        ejecutar = self.var_modo.get() == "ejecutar"

        if not origen.exists():
            messagebox.showwarning(
                "Carpeta origen",
                "Seleccione una carpeta de origen válida.",
                parent=self.root,
            )
            return
        if not registro.exists():
            messagebox.showwarning(
                "Registro",
                "Seleccione el archivo REGISTRO HISTORICO DE REPORTES.",
                parent=self.root,
            )
            return
        if not destino.exists():
            try:
                destino.mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                messagebox.showerror(
                    "Destino",
                    f"No se pudo crear la carpeta destino:\n{exc}",
                    parent=self.root,
                )
                return

        if ejecutar:
            ok = messagebox.askyesno(
                "Confirmar movimiento",
                "Se MOVERÁN los archivos de liquidación a carpetas por periodo "
                f"(ej. mayo 2026) dentro de:\n\n{destino}\n\n"
                "¿Desea continuar?",
                parent=self.root,
            )
            if not ok:
                return

        self.en_ejecucion = True
        self.btn_iniciar.config(state=tk.DISABLED)
        self.btn_abrir_reporte.config(state=tk.DISABLED)
        self.ruta_reporte = None
        self.progreso["value"] = 0
        self.texto_log.config(state=tk.NORMAL)
        self.texto_log.delete("1.0", tk.END)
        self.texto_log.config(state=tk.DISABLED)
        self._set_estado("Ejecutando…")

        threading.Thread(
            target=self._ejecutar_hilo,
            args=(origen, destino, registro, ejecutar, solo_pendientes),
            daemon=True,
        ).start()

    def _ejecutar_hilo(
        self,
        origen: Path,
        destino: Path,
        registro: Path,
        ejecutar: bool,
        solo_pendientes: bool,
    ) -> None:
        try:
            LOGS_DIR.mkdir(parents=True, exist_ok=True)

            def log(msg: str) -> None:
                self._log_ui(msg)

            log("=" * 56)
            log("Organización de liquidación por PERIODO REPORTE")
            log(f"Origen : {origen}")
            log(f"Destino: {destino}")
            log(f"Registro: {registro}")
            log(
                "Alcance: "
                + (
                    "solo pendientes"
                    if solo_pendientes
                    else "todas las carpetas"
                )
            )
            log(f"Modo   : {'EJECUTAR' if ejecutar else 'DRY-RUN (simulación)'}")
            log("=" * 56)

            self._set_estado("Leyendo registro histórico…")
            mapa, conflictos = cargar_mapa_archivo_periodo(registro, log=log)

            self._set_estado("Procesando archivos…")
            df = procesar(
                origen,
                destino,
                mapa,
                ejecutar=ejecutar,
                solo_pendientes=solo_pendientes,
                log=log,
                progreso=self._set_progreso,
            )

            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            ruta_reporte = LOGS_DIR / f"reporte_organizacion_liquidacion_{ts}.xlsx"
            guardar_reporte(
                df,
                conflictos,
                ruta_reporte,
                origen,
                destino,
                registro,
                ejecutar,
                solo_pendientes,
            )
            log(f"Reporte guardado: {ruta_reporte}")

            n_mov = int(df["estado"].isin(ESTADOS_MOVIMIENTO).sum())
            n_ok = int((df["estado"] == "ya_organizado").sum())
            n_sin = int((df["estado"] == "sin_match_registro").sum())
            n_err = int((df["estado"] == "error").sum())

            if ejecutar:
                movidos = int(df["estado"].isin(ESTADOS_MOVIDOS).sum())
                mensaje = (
                    f"Proceso completado.\n\n"
                    f"Archivos movidos: {movidos}\n"
                    f"Sin match en registro: {n_sin}\n"
                    f"Errores: {n_err}\n\n"
                    f"Reporte:\n{ruta_reporte}"
                )
            else:
                mensaje = (
                    f"Simulación terminada (no se movieron archivos).\n\n"
                    f"Se moverían: {n_mov}\n"
                    f"Ya organizados: {n_ok}\n"
                    f"Sin match: {n_sin}\n\n"
                    f"Revise el reporte y, si está de acuerdo, ejecute en modo "
                    f"«Ejecutar (mover archivos)».\n\n"
                    f"Reporte:\n{ruta_reporte}"
                )

            self.cola.put(
                (
                    "fin",
                    {"mensaje": mensaje, "reporte": str(ruta_reporte)},
                )
            )
        except Exception as exc:  # noqa: BLE001
            LOGGER.exception("Error en organización")
            self.cola.put(("error", str(exc)))

    def _abrir_reporte(self) -> None:
        if self.ruta_reporte and self.ruta_reporte.exists():
            os.startfile(str(self.ruta_reporte))  # noqa: S606
        else:
            messagebox.showinfo(
                "Reporte",
                "Aún no hay reporte generado en esta sesión.",
                parent=self.root,
            )

    def _abrir_destino(self) -> None:
        destino = self.var_destino.get().strip()
        if destino and Path(destino).exists():
            os.startfile(destino)  # noqa: S606
        else:
            messagebox.showwarning(
                "Destino",
                "La carpeta destino no existe.",
                parent=self.root,
            )

    def _al_cerrar(self) -> None:
        if self.en_ejecucion:
            if not messagebox.askyesno(
                "Cerrar",
                "Hay una ejecución en curso. ¿Cerrar de todos modos?",
                parent=self.root,
            ):
                return
        self.root.destroy()

    def ejecutar(self) -> None:
        self.root.mainloop()


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Organiza Excels de liquidación en carpetas por PERIODO REPORTE."
    )
    p.add_argument("--origen", type=Path, default=None)
    p.add_argument("--destino", type=Path, default=None)
    p.add_argument("--registro", type=Path, default=REGISTRO_DEFAULT)
    p.add_argument("--reporte", type=Path, default=None)
    p.add_argument("--ejecutar", action="store_true")
    p.add_argument("--dry-run", action="store_true")
    p.add_argument("--solo-pendientes", action="store_true", default=None)
    p.add_argument("--incluir-organizadas", action="store_true")
    p.add_argument(
        "--no-interactivo",
        action="store_true",
        help="CLI sin menú ni ventana. Requiere --origen o usa la raíz por defecto.",
    )
    p.add_argument(
        "--cli",
        action="store_true",
        help="Forzar modo línea de comandos (sin ventana gráfica).",
    )
    p.add_argument("-v", "--verbose", action="store_true")
    return p.parse_args(argv)


def main_cli(args: argparse.Namespace) -> int:
    configurar_logging(args.verbose)

    solo_pendientes = not args.incluir_organizadas
    origen = (args.origen or ORIGEN_DEFAULT).resolve()
    if not origen.exists():
        LOGGER.error("No existe la carpeta origen: %s", origen)
        return 1
    destino = (args.destino or sugerir_destino_base(origen)).resolve()
    registro = args.registro.resolve()
    ejecutar = bool(args.ejecutar) and not args.dry_run

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    reporte = (
        args.reporte.resolve()
        if args.reporte
        else LOGS_DIR / f"reporte_organizacion_liquidacion_{ts}.xlsx"
    )

    LOGGER.info("=== Organización de liquidación por PERIODO REPORTE ===")
    LOGGER.info("Origen : %s", origen)
    LOGGER.info("Destino: %s", destino)
    LOGGER.info("Registro: %s", registro)
    LOGGER.info(
        "Alcance: %s",
        "solo pendientes" if solo_pendientes else "todas las carpetas",
    )
    LOGGER.info("Modo   : %s", "EJECUTAR" if ejecutar else "DRY-RUN")

    try:
        mapa, conflictos = cargar_mapa_archivo_periodo(registro)
        df = procesar(
            origen, destino, mapa, ejecutar=ejecutar, solo_pendientes=solo_pendientes,
        )
        guardar_reporte(
            df, conflictos, reporte, origen, destino, registro, ejecutar, solo_pendientes,
        )
    except Exception as exc:  # noqa: BLE001
        LOGGER.exception("Fallo la organización: %s", exc)
        return 1

    n_mov = int(df["estado"].isin(ESTADOS_MOVIMIENTO).sum())
    print()
    print("=" * 60)
    if ejecutar:
        print(
            f"Listo. Archivos movidos: "
            f"{int(df['estado'].isin(ESTADOS_MOVIDOS).sum())}"
        )
    else:
        print(f"Simulación terminada. Archivos que se moverían: {n_mov}")
        print("Para mover de verdad use: --ejecutar")
    print(f"Reporte: {reporte}")
    print("=" * 60)
    return 0


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)

    # Si hay flags de CLI explícitos, no abrir ventana
    usa_cli = (
        args.cli
        or args.no_interactivo
        or args.origen is not None
        or args.destino is not None
        or args.ejecutar
        or args.dry_run
        or args.incluir_organizadas
        or args.reporte is not None
    )

    if usa_cli:
        return main_cli(args)

    # Por defecto (y desde la app con --run): ventana de escritorio
    try:
        configurar_logging(args.verbose)
        VentanaOrganizarLiquidacion().ejecutar()
        return 0
    except Exception as exc:  # noqa: BLE001
        try:
            messagebox.showerror("Error", str(exc))
        except Exception:  # noqa: BLE001
            print(f"ERROR: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
