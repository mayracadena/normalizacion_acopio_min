from __future__ import annotations

import json
import logging
import os
import threading
import tkinter as tk
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

import pandas as pd
import psycopg2
from dotenv import load_dotenv
from psycopg2.extras import execute_values

from kobo_archivos import extraer_raiz_reporte, limpiar_nombre_archivo, normalizar_nombre_archivo


LOGGER = logging.getLogger("cargar_acopio")
ENV_PATH = Path(__file__).with_name(".env")
load_dotenv(ENV_PATH)

# Columnas obligatorias del Excel (hoja IDENTIFICADOR LIQUIDACION)
COL_ID_ACOPIO = "IDENTIFICADOR LIQUIDACIÓN"
COL_LITROS    = "Suma de Vol. Recibido DE LECHE CRUDA (Lts)"
COL_SOURCE    = "Source.Name.1"

COLUMNAS_OBLIGATORIAS = {COL_ID_ACOPIO, COL_LITROS, COL_SOURCE}


def configurar_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(message)s",
    )


def conectar():
    requeridas = ["DB_HOST", "DB_PORT", "DB_NAME", "DB_USER", "DB_PASSWORD"]
    faltantes = [nombre for nombre in requeridas if not os.getenv(nombre)]
    if faltantes:
        raise RuntimeError("Faltan variables de conexion en .env: " + ", ".join(faltantes))
    return psycopg2.connect(
        host=os.getenv("DB_HOST"),
        port=int(os.getenv("DB_PORT")),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
    )


# ---------------------------------------------------------------------------
# Utilidades de conversión de tipos
# ---------------------------------------------------------------------------

def texto(valor: Any) -> str:
    if valor is None:
        return ""
    try:
        if pd.isna(valor):
            return ""
    except (TypeError, ValueError):
        pass
    return str(valor).strip()


def none_si_vacio(valor: Any) -> str | None:
    v = texto(valor)
    return v or None


def parse_numero(valor: Any) -> float | None:
    if valor is None:
        return None
    try:
        if pd.isna(valor):
            return None
    except (TypeError, ValueError):
        pass
    n = pd.to_numeric(valor, errors="coerce")
    try:
        if pd.isna(n):
            return None
    except (TypeError, ValueError):
        return None
    return float(n)


def parse_entero(valor: Any) -> int | None:
    n = parse_numero(valor)
    return int(n) if n is not None else None


def serializar_json(valor: Any) -> Any:
    if valor is None:
        return None
    try:
        if pd.isna(valor):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(valor, (pd.Timestamp, datetime, date, time)):
        return valor.isoformat()
    if isinstance(valor, Decimal):
        return float(valor)
    return str(valor)


# ---------------------------------------------------------------------------
# Parseo de la llave compuesta de acopio
# ---------------------------------------------------------------------------

def parsear_id_acopio(id_acopio: str) -> dict:
    """
    Desglosa la llave compuesta en componentes separados.

    Entrada : "(FEV-1554)(FEV-1665)|901673961-68077-000161|79797536|2026-04-01-2026-04-15|26876"
    Salida  : dict con id_acopio, id_liquidacion, comprobante_pago, nit_agente,
               divipola, usp_codigo, nit_proveedor, periodo_clave, litros_clave
    """
    partes = str(id_acopio).strip().split("|")
    if len(partes) < 5:
        return {}

    comprobante, planta, nit_prov, periodo, litros = partes[:5]
    segmentos_planta = planta.split("-")
    nit      = segmentos_planta[0] if len(segmentos_planta) > 0 else None
    divipola = segmentos_planta[1] if len(segmentos_planta) > 1 else None
    usp      = segmentos_planta[2] if len(segmentos_planta) > 2 else None

    id_sin_litros = "|".join(partes[:4])

    litros_num = None
    try:
        litros_num = float(litros) if litros else None
    except (ValueError, TypeError):
        pass

    return {
        "id_acopio":       id_acopio.strip(),
        "id_liquidacion":  id_sin_litros,
        "comprobante_pago": comprobante or None,
        "nit_agente":      nit,
        "divipola":        divipola,
        "usp_codigo":      usp,
        "nit_proveedor":   nit_prov or None,
        "periodo_clave":   periodo or None,
        "litros_clave":    litros_num,
    }


# ---------------------------------------------------------------------------
# Validación de columnas
# ---------------------------------------------------------------------------

def validar_columnas(df: pd.DataFrame) -> None:
    faltantes = sorted(COLUMNAS_OBLIGATORIAS.difference(df.columns))
    if faltantes:
        raise ValueError(
            "Faltan columnas obligatorias en la hoja de acopio: " + ", ".join(faltantes)
        )


# ---------------------------------------------------------------------------
# Consulta de versiones vigentes en Kobo (vista v_kobo_volumen_acopio_vigente)
# ---------------------------------------------------------------------------

def obtener_vigentes_vol(cursor, raices: list[str]) -> dict[tuple[str, str], dict[str, Any]]:
    """
    Consulta v_kobo_volumen_acopio_vigente para las raíces VOL del lote.

    NOTA: Los nombres de columna de la vista (raiz_volumen, archivo_volumen,
    archivo_volumen_norm) deben coincidir con los de la BD real. Ajustar si
    la vista usa nombres distintos (p.ej. raiz_reporte, archivo_origen, etc.).
    """
    if not raices:
        return {}

    cursor.execute(
        """
        WITH llaves AS (
            SELECT
                id AS planta_id,
                btrim(llave_archivos_anterior) AS llave_archivo
            FROM public.planta
            WHERE llave_archivos_anterior IS NOT NULL
              AND btrim(llave_archivos_anterior) <> ''

            UNION ALL

            SELECT
                planta_id,
                btrim(llave_archivo) AS llave_archivo
            FROM public.planta_llave_archivo
            WHERE activo = true
              AND llave_archivo IS NOT NULL
              AND btrim(llave_archivo) <> ''
        )
        SELECT
            v.kobo_id,
            v.raiz_volumen_acopio,
            v.archivo_volumen_acopio,
            v.archivo_volumen_acopio_norm,
            COALESCE(m.planta_id, v.planta_id)                  AS planta_id_resuelta,
            COALESCE(m.llave_archivo, v.llave_archivos_anterior) AS llave_archivos_anterior_resuelta
        FROM reportes_usp.v_kobo_volumen_acopio_vigente v
        LEFT JOIN LATERAL (
            SELECT l.planta_id, l.llave_archivo
            FROM llaves l
            WHERE v.archivo_volumen_acopio ILIKE l.llave_archivo || '%%'
            ORDER BY length(l.llave_archivo) DESC
            LIMIT 1
        ) m ON true
        WHERE v.raiz_volumen_acopio = ANY(%s)
        """,
        (raices,),
    )

    resultado: dict[tuple[str, str], dict[str, Any]] = {}
    for row in cursor.fetchall():
        kobo_id, raiz, archivo, archivo_norm, planta_id, llave_archivos = row
        resultado[(raiz, archivo_norm)] = {
            "kobo_id":                 kobo_id,
            "raiz_reporte":            raiz,
            "archivo_origen":          archivo,
            "archivo_origen_norm":     archivo_norm,
            "planta_id":               planta_id,
            "llave_archivos_anterior": llave_archivos,
        }
    return resultado


# ---------------------------------------------------------------------------
# Preparación del DataFrame
# ---------------------------------------------------------------------------

def preparar_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    validar_columnas(df)
    preparado = df.drop_duplicates().copy()
    LOGGER.info("Duplicados exactos eliminados: %s", len(df) - len(preparado))

    preparado["archivo_origen"]      = preparado[COL_SOURCE].map(limpiar_nombre_archivo)
    preparado["archivo_origen_norm"] = preparado["archivo_origen"].map(normalizar_nombre_archivo)
    preparado["raiz_reporte"]        = preparado["archivo_origen"].map(
        lambda v: extraer_raiz_reporte(v, "volumen_acopio")
    )

    sin_raiz = preparado["raiz_reporte"].isna().sum()
    if sin_raiz:
        LOGGER.warning("Filas sin raiz VOL reconocible: %s", sin_raiz)

    preparado = preparado.loc[preparado["raiz_reporte"].notna()].copy()

    # Periodo reporte calculado a partir de año y mes del Excel
    col_anio = "PERIODO REPORTE (Año)"
    col_mes  = "PERIODO REPORTE (mes)"
    if col_anio in preparado.columns and col_mes in preparado.columns:
        preparado["periodo_reporte_calc"] = preparado.apply(
            lambda f: f"{texto(f.get(col_mes)).lower()} {texto(f.get(col_anio))}".strip()
            if texto(f.get(col_mes)) and texto(f.get(col_anio))
            else None,
            axis=1,
        )
    else:
        preparado["periodo_reporte_calc"] = None

    return preparado


def filtrar_vigentes(df: pd.DataFrame, vigentes: dict[tuple[str, str], dict[str, Any]]) -> pd.DataFrame:
    df = df.copy()
    df["_vigente"] = df.apply(
        lambda f: vigentes.get((f["raiz_reporte"], f["archivo_origen_norm"])), axis=1
    )
    descartadas = df["_vigente"].isna().sum()
    if descartadas:
        LOGGER.warning("Filas descartadas por no corresponder a version vigente: %s", descartadas)

    df = df.loc[df["_vigente"].notna()].copy()
    if df.empty:
        return df

    for campo in ["kobo_id", "planta_id", "llave_archivos_anterior"]:
        df[campo] = df["_vigente"].map(lambda item: item.get(campo))

    return df.drop(columns=["_vigente"])


def resolver_duplicados(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """
    Agrupa por IDENTIFICADOR LIQUIDACIÓN: suma litros_recibidos, conserva
    los demás campos del último archivo vigente (keep='last').
    """
    col_id  = COL_ID_ACOPIO
    col_lit = COL_LITROS

    total_antes = len(df)
    agg_dict = {
        col: ("sum" if col == col_lit else "last")
        for col in df.columns
        if col != col_id
    }
    df_dedup = df.groupby(col_id, sort=False).agg(agg_dict).reset_index()
    n_resueltos = total_antes - len(df_dedup)
    if n_resueltos:
        LOGGER.warning(
            "Registros agrupados por id_acopio duplicado (litros sumados): %s → %s",
            total_antes, len(df_dedup),
        )
    return df_dedup, n_resueltos


# ---------------------------------------------------------------------------
# Construcción de tuplas para la BD
# ---------------------------------------------------------------------------

def construir_cabeceras_archivo(df: pd.DataFrame) -> list[tuple[Any, ...]]:
    """Una fila por raiz_reporte para acopio_archivo."""
    cab = df.drop_duplicates("raiz_reporte", keep="last")
    cabeceras = []
    for _, fila in cab.iterrows():
        raiz = none_si_vacio(fila.get("raiz_reporte"))
        if not raiz:
            continue
        cabeceras.append((
            raiz,
            fila.get("kobo_id"),
            parse_entero(fila.get("planta_id")),
            fila.get("llave_archivos_anterior"),
            fila.get("archivo_origen"),
            fila.get("archivo_origen_norm"),
            none_si_vacio(fila.get("periodo-archivo")),
            none_si_vacio(fila.get("periodo_reporte_calc")),
            parse_entero(fila.get("PERIODO REPORTE (Año)")),
            none_si_vacio(fila.get("PERIODO REPORTE (mes)")),
        ))
    return cabeceras


def construir_detalles_acopio(df: pd.DataFrame) -> list[tuple[Any, ...]]:
    """Una fila por IDENTIFICADOR LIQUIDACIÓN (ya deduplicado)."""
    columnas_raw = list(df.columns)
    registros = []
    rechazadas = 0

    for _, fila in df.iterrows():
        id_raw = none_si_vacio(fila.get(COL_ID_ACOPIO))
        if not id_raw:
            rechazadas += 1
            continue

        parsed = parsear_id_acopio(id_raw)
        if not parsed:
            LOGGER.warning("No se pudo parsear id_acopio: %s", id_raw)
            rechazadas += 1
            continue

        raw_data = {
            str(col): serializar_json(fila.get(col))
            for col in columnas_raw
            if not str(col).startswith("_")
        }

        registros.append((
            parsed["id_acopio"],                                                # id_acopio
            parsed["id_liquidacion"],                                           # id_liquidacion
            parsed["comprobante_pago"],                                         # comprobante_pago
            parsed["nit_agente"],                                               # nit_agente
            parsed["divipola"],                                                 # divipola
            parsed["usp_codigo"],                                               # usp_codigo
            parsed["nit_proveedor"],                                            # nit_proveedor
            parsed["periodo_clave"],                                            # periodo_clave
            parsed["litros_clave"],                                             # litros_clave
            parse_numero(fila.get(COL_LITROS)),                                 # litros_recibidos
            none_si_vacio(fila.get("raiz_reporte")),                            # raiz_reporte
            fila.get("kobo_id"),                                                # kobo_id
            parse_entero(fila.get("planta_id")),                                # planta_id
            fila.get("llave_archivos_anterior"),                                # llave_archivos_anterior
            fila.get("archivo_origen"),                                         # archivo_origen
            fila.get("archivo_origen_norm"),                                    # archivo_origen_norm
            none_si_vacio(fila.get("periodo-archivo")),                         # periodo_archivo
            none_si_vacio(fila.get("periodo_reporte_calc")),                    # periodo_reporte
            parse_entero(fila.get("PERIODO REPORTE (Año)")),                    # anio_reporte
            none_si_vacio(fila.get("PERIODO REPORTE (mes)")),                   # mes_reporte
            none_si_vacio(fila.get("CORECCION TIPO DE PROVEEDOR")),             # correccion_tipo_prov
            none_si_vacio(fila.get("CÓDIGO DE PREDIO NormalizarIdentificador")), # codigo_predio
            none_si_vacio(fila.get("DEPARTAMENTO_predio_norm NormalizarIdentificador")),  # depto_predio
            none_si_vacio(fila.get("MUNICIPIO_predio_norm NormalizarIdentificador")),     # municipio_predio
            none_si_vacio(fila.get("DESTINO CENTRO DE ACOPIO")),               # destino_centro_acopio
            none_si_vacio(fila.get("VEHICULO UTILIZADO HASTA EL CENTRO DE ACOPIO")),      # vehiculo_centro_acopio
            parse_numero(fila.get("RANGO EN (KM) HASTA EL CENTRO DE ACOPIO")), # rango_km_centro
            none_si_vacio(fila.get("DESTINO PLANTA PROCESADORA")),             # destino_planta
            none_si_vacio(fila.get("VEHICULO UTILIZADO HASTA LA PLANTA PROCESADORA")),    # vehiculo_planta
            parse_numero(fila.get("RANGO EN (KM) HASTA LA PLANTA PROCESADORA")), # rango_km_planta
            json.dumps(raw_data, ensure_ascii=False),                           # raw_data
        ))

    if rechazadas:
        LOGGER.warning("Registros rechazados (sin id_acopio o parseo fallido): %s", rechazadas)

    return registros


# ---------------------------------------------------------------------------
# Validaciones post-carga
# ---------------------------------------------------------------------------

def ejecutar_validaciones_post_carga(cursor) -> dict:
    validaciones = {}

    cursor.execute("""
        SELECT COUNT(*) FROM reportes_usp.acopio a
        LEFT JOIN reportes_usp.liquidacion l ON l.id_liquidacion = a.id_liquidacion
        WHERE l.id IS NULL
    """)
    validaciones["acopio_sin_liquidacion"] = cursor.fetchone()[0]

    cursor.execute("""
        SELECT COUNT(*) FROM reportes_usp.liquidacion l
        LEFT JOIN reportes_usp.acopio a ON a.id_liquidacion = l.id_liquidacion
        WHERE a.id IS NULL
    """)
    validaciones["liquidacion_sin_acopio"] = cursor.fetchone()[0]

    cursor.execute("""
        SELECT COUNT(*) FROM reportes_usp.v_liquidacion_acopio
        WHERE estado_cruce = 'cruzado_con_diferencia_litros'
    """)
    validaciones["diferencia_litros"] = cursor.fetchone()[0]

    return validaciones


# ---------------------------------------------------------------------------
# Función principal de carga
# ---------------------------------------------------------------------------

def cargar_acopio(
    ruta_excel: Path,
    sheet_name: str = "IDENTIFICADOR LIQUIDACION",
) -> dict:
    stats = {
        "leidas": 0,
        "insertadas": 0,
        "eliminadas_viejas": 0,
        "duplicados": 0,
        "rechazadas": 0,
        "validaciones": {},
    }

    LOGGER.info("Leyendo consolidado acopio: %s", ruta_excel)
    df_raw = pd.read_excel(ruta_excel, sheet_name=sheet_name, dtype=object, engine="openpyxl")
    stats["leidas"] = len(df_raw)
    LOGGER.info("Filas leidas: %s", stats["leidas"])

    df = preparar_dataframe(df_raw)
    stats["rechazadas"] += len(df_raw) - len(df)

    raices = sorted(df["raiz_reporte"].dropna().unique().tolist())
    LOGGER.info("Raices VOL detectadas en Excel: %s", raices)

    with conectar() as conn:
        with conn.cursor() as cur:
            vigentes = obtener_vigentes_vol(cur, raices)
            LOGGER.info("Raices vigentes encontradas en Kobo: %s", len({k[0] for k in vigentes}))

            df_vigente = filtrar_vigentes(df, vigentes)
            if df_vigente.empty:
                LOGGER.warning("No hay filas para insertar despues de filtrar vigentes.")
                return stats

            df_dedup, n_dup = resolver_duplicados(df_vigente)
            stats["duplicados"] = n_dup

            raices_vigentes = sorted(df_dedup["raiz_reporte"].dropna().unique().tolist())
            cabeceras = construir_cabeceras_archivo(df_dedup)
            detalles  = construir_detalles_acopio(df_dedup)

            stats["rechazadas"] += (len(df_dedup) - len(detalles))
            stats["insertadas"]  = len(detalles)

            LOGGER.info("Cabeceras archivo a upsert: %s", len(cabeceras))
            LOGGER.info("Detalles acopio a insertar: %s", len(detalles))

            # 1. Eliminar registros viejos del lote
            cur.execute(
                "DELETE FROM reportes_usp.acopio WHERE raiz_reporte = ANY(%s)",
                (raices_vigentes,),
            )
            stats["eliminadas_viejas"] = cur.rowcount
            LOGGER.info("Registros eliminados por raices vigentes: %s", stats["eliminadas_viejas"])

            # 2. UPSERT acopio_archivo
            execute_values(
                cur,
                """
                INSERT INTO reportes_usp.acopio_archivo (
                    raiz_reporte, kobo_id, planta_id, llave_archivos_anterior,
                    archivo_origen, archivo_origen_norm,
                    periodo_archivo, periodo_reporte, anio_reporte, mes_reporte
                )
                VALUES %s
                ON CONFLICT (raiz_reporte) DO UPDATE SET
                    kobo_id                 = EXCLUDED.kobo_id,
                    planta_id               = EXCLUDED.planta_id,
                    llave_archivos_anterior = EXCLUDED.llave_archivos_anterior,
                    archivo_origen          = EXCLUDED.archivo_origen,
                    archivo_origen_norm     = EXCLUDED.archivo_origen_norm,
                    periodo_archivo         = EXCLUDED.periodo_archivo,
                    periodo_reporte         = EXCLUDED.periodo_reporte,
                    anio_reporte            = EXCLUDED.anio_reporte,
                    mes_reporte             = EXCLUDED.mes_reporte,
                    actualizado_en          = now()
                """,
                cabeceras,
                page_size=500,
            )

            # 3. UPSERT acopio
            execute_values(
                cur,
                """
                INSERT INTO reportes_usp.acopio (
                    id_acopio, id_liquidacion,
                    comprobante_pago, nit_agente, divipola, usp_codigo,
                    nit_proveedor, periodo_clave,
                    litros_clave, litros_recibidos,
                    raiz_reporte, kobo_id, planta_id, llave_archivos_anterior,
                    archivo_origen, archivo_origen_norm,
                    periodo_archivo, periodo_reporte, anio_reporte, mes_reporte,
                    correccion_tipo_prov,
                    codigo_predio, depto_predio, municipio_predio,
                    destino_centro_acopio, vehiculo_centro_acopio, rango_km_centro,
                    destino_planta, vehiculo_planta, rango_km_planta,
                    raw_data
                )
                VALUES %s
                ON CONFLICT (id_acopio) DO UPDATE SET
                    id_liquidacion          = EXCLUDED.id_liquidacion,
                    litros_clave            = EXCLUDED.litros_clave,
                    litros_recibidos        = EXCLUDED.litros_recibidos,
                    raiz_reporte            = EXCLUDED.raiz_reporte,
                    kobo_id                 = EXCLUDED.kobo_id,
                    planta_id               = EXCLUDED.planta_id,
                    llave_archivos_anterior = EXCLUDED.llave_archivos_anterior,
                    periodo_reporte         = EXCLUDED.periodo_reporte,
                    anio_reporte            = EXCLUDED.anio_reporte,
                    mes_reporte             = EXCLUDED.mes_reporte,
                    correccion_tipo_prov    = EXCLUDED.correccion_tipo_prov,
                    codigo_predio           = EXCLUDED.codigo_predio,
                    depto_predio            = EXCLUDED.depto_predio,
                    municipio_predio        = EXCLUDED.municipio_predio,
                    destino_centro_acopio   = EXCLUDED.destino_centro_acopio,
                    vehiculo_centro_acopio  = EXCLUDED.vehiculo_centro_acopio,
                    rango_km_centro         = EXCLUDED.rango_km_centro,
                    destino_planta          = EXCLUDED.destino_planta,
                    vehiculo_planta         = EXCLUDED.vehiculo_planta,
                    rango_km_planta         = EXCLUDED.rango_km_planta,
                    raw_data                = EXCLUDED.raw_data,
                    actualizado_en          = now()
                """,
                detalles,
                page_size=2000,
            )

            # 4. Validaciones post-carga
            try:
                stats["validaciones"] = ejecutar_validaciones_post_carga(cur)
                LOGGER.info("Validaciones: %s", stats["validaciones"])
            except Exception as exc:
                LOGGER.warning("Validaciones post-carga no ejecutadas: %s", exc)

            # 5. Registro en etl_carga_log
            cur.execute(
                """
                INSERT INTO reportes_usp.etl_carga_log (
                    dominio, archivo_procesado,
                    filas_leidas, filas_insertadas, filas_eliminadas,
                    estado, mensaje, finalizado_en
                )
                VALUES ('ACOPIO', %s, %s, %s, %s, 'OK', %s, now())
                """,
                (
                    str(ruta_excel),
                    stats["leidas"],
                    stats["insertadas"],
                    stats["eliminadas_viejas"],
                    f"Raices procesadas: {len(raices_vigentes)}",
                ),
            )

        conn.commit()

    LOGGER.info("Carga de acopio finalizada correctamente.")
    return stats


# ---------------------------------------------------------------------------
# GUI Tkinter
# ---------------------------------------------------------------------------

class AplicacionCargaAcopioGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Carga de Acopio (Volumen) USPL")
        self.root.geometry("640x340")
        self.ruta_archivo = None

        frame = ttk.Frame(root, padding="20")
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            frame, text="Carga de Consolidado de Acopio", font=("Arial", 14, "bold")
        ).pack(pady=10)
        ttk.Label(
            frame,
            text='Hoja requerida: "IDENTIFICADOR LIQUIDACION" del Excel consolidado VOL',
            font=("Arial", 10),
        ).pack(pady=5)

        self.lbl_archivo = ttk.Label(frame, text="Ningún archivo seleccionado", foreground="gray")
        self.lbl_archivo.pack(pady=10)

        ttk.Button(
            frame, text="1. Seleccionar Archivo Excel", command=self.seleccionar_archivo
        ).pack(pady=5)

        self.btn_cargar = ttk.Button(
            frame, text="2. Iniciar Carga a BD", command=self.iniciar_carga, state=tk.DISABLED
        )
        self.btn_cargar.pack(pady=15)

        self.progress = ttk.Progressbar(frame, mode="indeterminate", length=480)

    def seleccionar_archivo(self):
        ruta = filedialog.askopenfilename(filetypes=[("Archivos Excel", "*.xlsx *.xls")])
        if ruta:
            self.ruta_archivo = ruta
            self.lbl_archivo.config(text=f"Archivo: {Path(ruta).name}", foreground="black")
            self.btn_cargar.config(state=tk.NORMAL)

    def iniciar_carga(self):
        self.btn_cargar.config(state=tk.DISABLED)
        self.progress.pack(pady=10)
        self.progress.start(15)
        threading.Thread(target=self.proceso_carga, daemon=True).start()

    def proceso_carga(self):
        try:
            stats = cargar_acopio(Path(self.ruta_archivo))
            self.root.after(0, self.carga_exitosa, stats)
        except Exception as exc:
            self.root.after(0, self.carga_fallida, str(exc))

    def carga_exitosa(self, stats: dict):
        self.progress.stop()
        self.progress.pack_forget()
        self.btn_cargar.config(state=tk.NORMAL)

        v = stats.get("validaciones", {})
        val_txt = ""
        if v:
            val_txt = (
                f"\n\n📋 Validaciones post-carga:\n"
                f"   • Acopio sin liquidación: {v.get('acopio_sin_liquidacion', 'N/A')}\n"
                f"   • Liquidación sin acopio: {v.get('liquidacion_sin_acopio', 'N/A')}\n"
                f"   • Cruzados con diferencia de litros: {v.get('diferencia_litros', 'N/A')}"
            )

        mensaje = (
            f"✅ ¡Proceso completado exitosamente!\n\n"
            f"📊 Filas leídas del Excel:             {stats['leidas']}\n"
            f"📥 Registros insertados/actualizados:  {stats['insertadas']}\n"
            f"🗑️  Registros eliminados (versión vieja): {stats['eliminadas_viejas']}\n"
            f"🔀 Duplicados agrupados (litros sumados): {stats['duplicados']}\n"
            f"❌ Rechazados (sin raiz VOL / parseo):  {stats['rechazadas']}"
            + val_txt
        )
        messagebox.showinfo("Resumen de Carga — Acopio", mensaje)

    def carga_fallida(self, error: str):
        self.progress.stop()
        self.progress.pack_forget()
        self.btn_cargar.config(state=tk.NORMAL)
        messagebox.showerror(
            "Error de Procesamiento",
            f"Ocurrió un error en la carga:\n\n{error}",
        )


def main() -> int:
    configurar_logging()
    root = tk.Tk()
    AplicacionCargaAcopioGUI(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
