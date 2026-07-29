from __future__ import annotations

import argparse
import logging
import os
import re
from datetime import date, datetime
from numbers import Number
from pathlib import Path
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any

import pandas as pd
import psycopg2
from dotenv import load_dotenv
from psycopg2.extras import execute_values


LOGGER = logging.getLogger("cargar_liquidacion")
ENV_PATH = Path(__file__).with_name(".env")
load_dotenv(ENV_PATH)

RAIZ_LIQ_RE = re.compile(
    r"^(?P<raiz>\d+-\d+-[^-]+-LIQUID-\d{4}-\d{2}-\d{2}-\d{4}-\d{2}-\d{2})",
    re.IGNORECASE,
)

MESES = {
    1: "enero",
    2: "febrero",
    3: "marzo",
    4: "abril",
    5: "mayo",
    6: "junio",
    7: "julio",
    8: "agosto",
    9: "septiembre",
    10: "octubre",
    11: "noviembre",
    12: "diciembre",
}

COL_SOURCE = "Source.Name"
COL_ID_LIQ = "Identificacion Liquidacion"
COL_ID_ACOPIO = "Identificacion Acopio"
COL_FECHA_INICIO_VAL = "Fecha Inicio Periodo Validada"
COL_FECHA_FIN_VAL = "Fecha Fin Periodo Validada"
COL_PERIODO_REPORTE = "PERIODO REPORTE"
COL_CIERRE = "CIERRE DE REPORTES"


def configurar_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(message)s",
    )


def conectar():
    requeridas = ["DB_HOST", "DB_PORT", "DB_NAME", "DB_USER", "DB_PASSWORD"]
    faltantes = [nombre for nombre in requeridas if not os.getenv(nombre)]
    if faltantes:
        raise RuntimeError(
            "Faltan variables de conexion en .env: " + ", ".join(faltantes)
        )

    return psycopg2.connect(
        host=os.getenv("DB_HOST"),
        port=int(os.getenv("DB_PORT")),
        dbname=os.getenv("DB_NAME"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
    )


def texto(valor: Any) -> str:
    if valor is None or pd.isna(valor):
        return ""
    return str(valor).strip()


def none_si_vacio(valor: Any) -> str | None:
    valor_limpio = texto(valor)
    return valor_limpio or None


def normalizar_periodo_reporte(valor: Any) -> str | None:
    periodo = none_si_vacio(valor)
    if not periodo:
        return None
    return re.sub(r"\s+", " ", periodo).casefold()


def limpiar_nombre_archivo(valor: Any) -> str | None:
    nombre = texto(valor).replace("\\", "/")
    if not nombre:
        return None
    return nombre.rsplit("/", 1)[-1].strip()


def normalizar_nombre_archivo(valor: Any) -> str | None:
    nombre = limpiar_nombre_archivo(valor)
    return nombre.upper() if nombre else None


def extraer_raiz_liquidacion(valor: Any) -> str | None:
    nombre = limpiar_nombre_archivo(valor)
    if not nombre:
        return None
    coincidencia = RAIZ_LIQ_RE.match(nombre)
    return coincidencia.group("raiz") if coincidencia else None


def parse_fecha(valor: Any) -> date | None:
    if valor is None or pd.isna(valor):
        return None
    if isinstance(valor, pd.Timestamp):
        return valor.date()
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    if isinstance(valor, str):
        fecha_texto = valor.strip()
        coincidencia_iso = re.match(r"^(\d{4}-\d{2}-\d{2})(?:[ T].*)?$", fecha_texto)
        if coincidencia_iso:
            try:
                return date.fromisoformat(coincidencia_iso.group(1))
            except ValueError:
                pass
        for formato in ("%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
            try:
                return datetime.strptime(fecha_texto, formato).date()
            except ValueError:
                continue
    fecha = pd.to_datetime(valor, errors="coerce", dayfirst=True)
    if pd.isna(fecha):
        return None
    return fecha.date()


def parse_numero(valor: Any) -> float | None:
    if valor is None or pd.isna(valor):
        return None
    if isinstance(valor, Number):
        return float(valor)
    numero = pd.to_numeric(valor, errors="coerce")
    if pd.isna(numero):
        return None
    return float(numero)


def parse_entero(valor: Any) -> int | None:
    if valor is None or pd.isna(valor):
        return None
    numero = pd.to_numeric(valor, errors="coerce")
    if pd.isna(numero):
        return None
    return int(numero)


def calcular_periodo_reporte(fecha_inicio: Any, fecha_fin: Any, fallback: Any = None) -> str | None:
    # PERIODO REPORTE es un dato oficial de Kobo. Las fechas validadas describen
    # el periodo liquidado y solo se usan cuando el historico no trae periodo.
    periodo_historico = normalizar_periodo_reporte(fallback)
    if periodo_historico:
        return periodo_historico

    inicio = pd.to_datetime(fecha_inicio, errors="coerce", dayfirst=True)
    fin = pd.to_datetime(fecha_fin, errors="coerce", dayfirst=True)
    if pd.isna(inicio) or pd.isna(fin):
        return None

    fecha_base = inicio if inicio.day >= fin.day else fin
    return f"{MESES[int(fecha_base.month)]} {int(fecha_base.year)}"


def validar_columnas(df: pd.DataFrame) -> None:
    requeridas = {
        COL_SOURCE,
        COL_ID_LIQ,
        COL_ID_ACOPIO,
        COL_FECHA_INICIO_VAL,
        COL_FECHA_FIN_VAL,
    }
    faltantes = sorted(requeridas.difference(df.columns))
    if faltantes:
        raise ValueError("Faltan columnas obligatorias en liquidacion: " + ", ".join(faltantes))


def obtener_vigentes_por_raiz(cursor, raices: list[str]) -> dict[tuple[str, str], dict[str, Any]]:
    """
    Consulta todas las versiones Kobo.

    La revisión a cargar se elige después entre los archivos presentes en el
    lote, no contra la versión absoluta más nueva conocida por Kobo.
    """
    if not raices:
        return {}

    cursor.execute(
        """
        WITH llaves AS (
            SELECT
                id AS planta_id,
                btrim(llave_archivos_anterior) AS llave_archivo,
                'public.planta' AS origen_llave
            FROM public.planta
            WHERE llave_archivos_anterior IS NOT NULL
              AND btrim(llave_archivos_anterior) <> ''

            UNION ALL

            SELECT
                planta_id,
                btrim(llave_archivo) AS llave_archivo,
                'public.planta_llave_archivo' AS origen_llave
            FROM public.planta_llave_archivo
            WHERE activo = true
              AND llave_archivo IS NOT NULL
              AND btrim(llave_archivo) <> ''
        )
        SELECT DISTINCT ON (
            v.raiz_liquidacion,
            v.archivo_liquidacion_norm
        )
            v.kobo_id,
            v.raiz_liquidacion,
            v.archivo_liquidacion,
            v.archivo_liquidacion_norm,
            v.periodo_reporte,
            v.cierre_reportes,
            v.end_fecha,
            v.end_hora,
            v.end_at,
            COALESCE(m.planta_id, v.planta_id) AS planta_id_resuelta,
            COALESCE(m.llave_archivo, v.llave_archivos_anterior) AS llave_archivos_anterior_resuelta
        FROM reportes_usp.kobo_historico v
        LEFT JOIN LATERAL (
            SELECT
                l.planta_id,
                l.llave_archivo
            FROM llaves l
            WHERE v.archivo_liquidacion ILIKE l.llave_archivo || '%%'
            ORDER BY length(l.llave_archivo) DESC
            LIMIT 1
        ) m ON true
        WHERE v.raiz_liquidacion = ANY(%s)
          AND v.archivo_liquidacion_norm IS NOT NULL
        ORDER BY
            v.raiz_liquidacion,
            v.archivo_liquidacion_norm,
            v.end_at DESC NULLS LAST,
            v.kobo_id DESC
        """,
        (raices,),
    )

    resultado: dict[tuple[str, str], dict[str, Any]] = {}
    for row in cursor.fetchall():
        (
            kobo_id,
            raiz,
            archivo,
            archivo_norm,
            periodo_reporte,
            cierre_reportes,
            end_fecha,
            end_hora,
            end_at,
            planta_id,
            llave_archivos,
        ) = row
        resultado[(raiz, archivo_norm)] = {
            "kobo_id": kobo_id,
            "raiz_reporte": raiz,
            "archivo_origen": archivo,
            "archivo_origen_norm": archivo_norm,
            "periodo_reporte": periodo_reporte,
            "cierre_reportes": cierre_reportes,
            "end_fecha": end_fecha,
            "end_hora": end_hora,
            "end_at": end_at,
            "planta_id": planta_id,
            "llave_archivos_anterior": llave_archivos,
        }
    return resultado


def clave_orden_version(metadata: dict[str, Any] | None) -> tuple[int, int]:
    """Clave estable para comparar revisiones Kobo."""
    if not metadata:
        return (-(2**63), -1)
    fecha = pd.to_datetime(metadata.get("end_at"), errors="coerce")
    orden_fecha = int(fecha.value) if pd.notna(fecha) else -(2**63)
    try:
        orden_kobo = int(metadata.get("kobo_id"))
    except (TypeError, ValueError):
        orden_kobo = -1
    return orden_fecha, orden_kobo


def obtener_versiones_liquidacion_cargadas(
    cursor,
    raices: list[str],
    versiones: dict[tuple[str, str], dict[str, Any]],
) -> dict[str, dict[str, Any]]:
    """Identifica la revisión que actualmente aporta detalles en la base."""
    if not raices:
        return {}

    cursor.execute(
        """
        SELECT DISTINCT
            raiz_reporte,
            archivo_origen_norm,
            kobo_id
        FROM reportes_usp.liquidacion_comprobante
        WHERE raiz_reporte = ANY(%s)
          AND archivo_origen_norm IS NOT NULL
        """,
        (raices,),
    )
    resultado: dict[str, dict[str, Any]] = {}
    for raiz, archivo_norm, kobo_id in cursor.fetchall():
        candidata = versiones.get(
            (raiz, archivo_norm),
            {
                "raiz_reporte": raiz,
                "archivo_origen_norm": archivo_norm,
                "kobo_id": kobo_id,
            },
        )
        actual = resultado.get(raiz)
        if actual is None or clave_orden_version(candidata) > clave_orden_version(actual):
            resultado[raiz] = candidata
    return resultado


def preparar_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    validar_columnas(df)
    preparado = df.drop_duplicates().copy()
    LOGGER.info("Duplicados exactos eliminados: %s", len(df) - len(preparado))

    preparado["archivo_origen"] = preparado[COL_SOURCE].map(limpiar_nombre_archivo)
    preparado["archivo_origen_norm"] = preparado["archivo_origen"].map(normalizar_nombre_archivo)
    preparado["raiz_reporte"] = preparado["archivo_origen"].map(extraer_raiz_liquidacion)
    fecha_inicio = pd.to_datetime(preparado[COL_FECHA_INICIO_VAL], errors="coerce", dayfirst=True)
    fecha_fin = pd.to_datetime(preparado[COL_FECHA_FIN_VAL], errors="coerce", dayfirst=True)
    fecha_base = fecha_inicio.where(fecha_inicio.dt.day >= fecha_fin.dt.day, fecha_fin)
    periodo_calc = fecha_base.dt.month.map(MESES) + " " + fecha_base.dt.year.astype("Int64").astype(str)
    if COL_PERIODO_REPORTE in preparado.columns:
        periodo_historico = preparado[COL_PERIODO_REPORTE].map(normalizar_periodo_reporte)
        diferencias = (
            periodo_historico.notna()
            & periodo_calc.notna()
            & periodo_historico.ne(periodo_calc)
        )
        if diferencias.any():
            LOGGER.warning(
                "%s filas tienen fechas validadas de otro mes; se conserva "
                "PERIODO REPORTE de Kobo.",
                int(diferencias.sum()),
            )
        # Kobo manda: la fecha validada es solamente el respaldo para registros
        # antiguos que no tengan PERIODO REPORTE.
        preparado["periodo_reporte_calc"] = periodo_historico.fillna(periodo_calc)
    else:
        preparado["periodo_reporte_calc"] = periodo_calc

    sin_raiz = preparado["raiz_reporte"].isna().sum()
    if sin_raiz:
        LOGGER.warning("Filas sin raiz LIQUID reconocible: %s", sin_raiz)

    preparado = preparado.loc[preparado["raiz_reporte"].notna()].copy()
    return preparado


def seleccionar_ultima_version_disponible(
    df: pd.DataFrame,
    versiones: dict[tuple[str, str], dict[str, Any]],
    versiones_cargadas: dict[str, dict[str, Any]] | None = None,
    recargar_misma_version: bool = False,
) -> tuple[pd.DataFrame, dict[str, int]]:
    """Elige la revisión más nueva presente y evita degradar la base."""
    df = df.copy()
    versiones_cargadas = versiones_cargadas or {}
    resumen = {
        "filas_sin_historico": 0,
        "filas_version_anterior": 0,
        "filas_protegidas_base": 0,
        "raices_protegidas_base": 0,
        "filas_sin_cambios": 0,
        "raices_sin_cambios": 0,
    }
    df["_version"] = df.apply(
        lambda fila: versiones.get(
            (fila["raiz_reporte"], fila["archivo_origen_norm"])
        ),
        axis=1,
    )
    resumen["filas_sin_historico"] = int(df["_version"].isna().sum())
    if resumen["filas_sin_historico"]:
        LOGGER.warning(
            "Filas descartadas porque el archivo no aparece en el historico Kobo: %s",
            resumen["filas_sin_historico"],
        )

    df = df.loc[df["_version"].notna()].copy()
    if df.empty:
        return df, resumen

    archivos_elegidos: dict[str, str] = {}
    archivos_distintos = df[
        ["raiz_reporte", "archivo_origen_norm", "_version"]
    ].drop_duplicates(["raiz_reporte", "archivo_origen_norm"])
    for raiz, grupo in archivos_distintos.groupby("raiz_reporte", sort=False):
        fila_elegida = max(
            grupo.to_dict("records"),
            key=lambda fila: clave_orden_version(fila["_version"]),
        )
        archivos_elegidos[raiz] = fila_elegida["archivo_origen_norm"]

    mascara_elegida = df.apply(
        lambda fila: (
            archivos_elegidos.get(fila["raiz_reporte"])
            == fila["archivo_origen_norm"]
        ),
        axis=1,
    )
    resumen["filas_version_anterior"] = int((~mascara_elegida).sum())
    if resumen["filas_version_anterior"]:
        LOGGER.info(
            "Filas de versiones anteriores descartadas porque una revisión más "
            "nueva sí está presente en el lote: %s",
            resumen["filas_version_anterior"],
        )
    df = df.loc[mascara_elegida].copy()

    raices_protegidas: set[str] = set()
    raices_sin_cambios: set[str] = set()
    for raiz, archivo_elegido in archivos_elegidos.items():
        cargada = versiones_cargadas.get(raiz)
        if not cargada:
            continue
        archivo_cargado = cargada.get("archivo_origen_norm")
        if archivo_cargado == archivo_elegido:
            if not recargar_misma_version:
                raices_sin_cambios.add(raiz)
            continue

        version_cargada = versiones.get((raiz, archivo_cargado), cargada)
        version_lote = versiones.get((raiz, archivo_elegido))
        if (
            (raiz, archivo_cargado) not in versiones
            or clave_orden_version(version_cargada) > clave_orden_version(version_lote)
        ):
            raices_protegidas.add(raiz)
            LOGGER.warning(
                "Raiz %s omitida: la base ya contiene %s y el lote solo ofrece %s.",
                raiz,
                archivo_cargado,
                archivo_elegido,
            )

    if raices_protegidas:
        mascara_protegida = df["raiz_reporte"].isin(raices_protegidas)
        resumen["filas_protegidas_base"] = int(mascara_protegida.sum())
        resumen["raices_protegidas_base"] = len(raices_protegidas)
        df = df.loc[~mascara_protegida].copy()

    if raices_sin_cambios:
        mascara_sin_cambios = df["raiz_reporte"].isin(raices_sin_cambios)
        resumen["filas_sin_cambios"] = int(mascara_sin_cambios.sum())
        resumen["raices_sin_cambios"] = len(raices_sin_cambios)
        LOGGER.info(
            "Raices omitidas porque la misma version ya esta cargada: %s",
            len(raices_sin_cambios),
        )
        df = df.loc[~mascara_sin_cambios].copy()

    for campo in [
        "kobo_id",
        "planta_id",
        "llave_archivos_anterior",
        "end_fecha",
        "end_hora",
    ]:
        df[campo] = df["_version"].map(lambda item: item.get(campo))

    periodo_kobo = df["_version"].map(
        lambda item: normalizar_periodo_reporte(item.get("periodo_reporte"))
    )
    periodo_excel = df["periodo_reporte_calc"].map(normalizar_periodo_reporte)
    diferencias_periodo = (
        periodo_kobo.notna()
        & periodo_excel.notna()
        & periodo_kobo.ne(periodo_excel)
    )
    if diferencias_periodo.any():
        LOGGER.warning(
            "%s filas tienen PERIODO REPORTE distinto a la versión Kobo elegida; "
            "se conserva el valor oficial de esa versión.",
            int(diferencias_periodo.sum()),
        )
    df["periodo_reporte_calc"] = periodo_kobo.fillna(periodo_excel)

    cierre_kobo = df["_version"].map(
        lambda item: none_si_vacio(item.get("cierre_reportes"))
    )
    if COL_CIERRE in df.columns:
        df[COL_CIERRE] = cierre_kobo.fillna(df[COL_CIERRE])
    else:
        df[COL_CIERRE] = cierre_kobo

    df = df.drop(columns=["_version"])
    return df, resumen


def filtrar_vigentes(
    df: pd.DataFrame,
    vigentes: dict[tuple[str, str], dict[str, Any]],
) -> pd.DataFrame:
    """Compatibilidad: filtra sin comparar contra una carga previa."""
    filtrado, _ = seleccionar_ultima_version_disponible(df, vigentes)
    return filtrado


def construir_cabeceras(df: pd.DataFrame) -> list[tuple[Any, ...]]:
    cab = df.drop_duplicates(COL_ID_LIQ, keep="last").copy()
    return [
        (
            none_si_vacio(fila.get(COL_ID_LIQ)),
            fila.get("kobo_id"),
            parse_entero(fila.get("planta_id")),
            fila.get("llave_archivos_anterior"),
            fila.get("archivo_origen"),
            fila.get("archivo_origen_norm"),
            fila.get("raiz_reporte"),
            none_si_vacio(fila.get("COMPROBANTE DE PAGO")),
            none_si_vacio(fila.get("NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA")),
            none_si_vacio(fila.get("NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA")),
            parse_fecha(fila.get(COL_FECHA_INICIO_VAL)),
            parse_fecha(fila.get(COL_FECHA_FIN_VAL)),
            none_si_vacio(fila.get("periodo_reporte_calc")),
            none_si_vacio(fila.get(COL_CIERRE)),
        )
        for fila in cab.to_dict("records")
        if none_si_vacio(fila.get(COL_ID_LIQ))
    ]


def construir_detalles(df: pd.DataFrame) -> list[tuple[Any, ...]]:
    registros: list[tuple[Any, ...]] = []

    for fila in df.to_dict("records"):
        registros.append(
            (
                none_si_vacio(fila.get(COL_ID_ACOPIO)),
                none_si_vacio(fila.get(COL_ID_LIQ)),
                fila.get("kobo_id"),
                parse_entero(fila.get("planta_id")),
                fila.get("llave_archivos_anterior"),
                fila.get("archivo_origen"),
                fila.get("archivo_origen_norm"),
                fila.get("raiz_reporte"),
                none_si_vacio(fila.get("COMPROBANTE DE PAGO")),
                none_si_vacio(fila.get("NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA")),
                none_si_vacio(fila.get("NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA")),
                none_si_vacio(fila.get("DEPARTAMENTO DEL PREDIO")),
                none_si_vacio(fila.get("MUNICIPIO DEL PREDIO")),
                none_si_vacio(fila.get("VEREDA DEL PREDIO")),
                none_si_vacio(fila.get("CÓDIGO DE PREDIO")),
                none_si_vacio(fila.get("TIPO DE PROVEEDOR")),
                none_si_vacio(fila.get("PERIODO LIQUIDADO")),
                none_si_vacio(fila.get("FECHA DE LIQUIDACIÓN")),
                parse_numero(fila.get("PROMEDIO MÓVIL % PROTEÍNA")),
                parse_numero(fila.get("PROMEDIO MÓVIL % GRASA")),
                parse_numero(fila.get("PROMEDIO MÓVIL % SOLIDOS TOTALES")),
                parse_numero(fila.get("PROMEDIO MÓVIL % UFC/ML X 1000")),
                parse_numero(fila.get("PROMEDIO MÓVIL % RCS/ML X 1000")),
                parse_numero(fila.get("CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)")),
                parse_numero(fila.get("CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)")),
                parse_numero(fila.get("HATO CERTIFICADO EN BPG ($/LT)")),
                none_si_vacio(fila.get("CERTIFICACIÓN NTC 6550 (SI/NO)")),
                none_si_vacio(fila.get("CONCEPTO DE PAGO")),
                parse_numero(fila.get("BONIFICACIÓN POR FRIO ($/LT)")),
                parse_numero(fila.get("BONIFICACIONES HIGIÉNICAS ($/LT)")),
                parse_numero(fila.get("BONIFICACIONES VOLUNTARIAS ($/LT)")),
                parse_numero(fila.get("DESCUENTO POR TRANSPORTE ($/LT)")),
                parse_numero(fila.get("PRECIO PAGADO CALIDAD COMPOSICIONAL POR LITRO DE LECHE CRUDA ($/LT)")),
                parse_numero(fila.get("PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)")),
                parse_numero(fila.get("NÚMERO TOTAL DE LITROS COMPRADOS")),
                parse_numero(fila.get("CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993")),
                parse_numero(fila.get("TOTAL A PAGAR ($)")),
                none_si_vacio(fila.get("Extracted_NIT")),
                none_si_vacio(fila.get("Extracted_divipola")),
                none_si_vacio(fila.get("Extracted_usp_codigo")),
                parse_fecha(fila.get("Extracted_fecha_inicio")),
                parse_fecha(fila.get("Extracted_fecha_final")),
                none_si_vacio(fila.get("Extracted_periodo_liquidacion_archivo")),
                none_si_vacio(fila.get("DEPARTAMENTO")),
                none_si_vacio(fila.get("MUNICIPIO")),
                none_si_vacio(fila.get("tipo de planta usp")),
                none_si_vacio(fila.get("agente_provedor_comprador")),
                none_si_vacio(fila.get("TIPO DE PLANTA")),
                none_si_vacio(fila.get("TIPO DE PROVEEDOR FINAL")),
                parse_fecha(fila.get(COL_FECHA_INICIO_VAL)),
                parse_fecha(fila.get(COL_FECHA_FIN_VAL)),
                none_si_vacio(fila.get("periodo_reporte_calc")),
                none_si_vacio(fila.get(COL_CIERRE)),
                fila.get("end_fecha"),
                none_si_vacio(fila.get("end_hora")),
            )
        )

    # registro[0] = id_acopio (llave primaria), registro[1] = id_liquidacion (FK a cabecera).
    # Ambos son obligatorios.
    return [
        registro
        for registro in registros
        if registro[0] is not None and registro[1] is not None
    ]


def cargar_liquidacion(
    ruta_excel: Path,
    sheet_name: str | int | None = None,
    dry_run: bool = False,
    forzar: bool = False,
) -> dict:
    stats = {
        "leidas": 0,
        "insertadas": 0,
        "eliminadas_viejas": 0,
        "duplicados": 0,
        "descartadas_sin_historico": 0,
        "descartadas_version_anterior": 0,
        "raices_protegidas_version_mas_nueva": 0,
        "raices_sin_cambios": 0,
    }

    LOGGER.info("Leyendo consolidado liquidacion: %s", ruta_excel)
    df_raw = pd.read_excel(ruta_excel, sheet_name=sheet_name or 0, dtype=object, engine="openpyxl")
    if isinstance(df_raw, dict):
        first_sheet = next(iter(df_raw))
        LOGGER.info("Usando primera hoja del libro: %s", first_sheet)
        df_raw = df_raw[first_sheet]

    stats["leidas"] = len(df_raw)
    LOGGER.info("Filas leidas: %s", stats["leidas"])
    
    df = preparar_dataframe(df_raw)
    stats["duplicados"] += (len(df_raw) - len(df)) # Duplicados exactos eliminados
    
    raices = sorted(df["raiz_reporte"].dropna().unique().tolist())
    LOGGER.info("Raices detectadas en Excel: %s", len(raices))

    with conectar() as conn:
        with conn.cursor() as cur:
            vigentes = obtener_vigentes_por_raiz(cur, raices)
            cargadas = obtener_versiones_liquidacion_cargadas(cur, raices, vigentes)
            LOGGER.info(
                "Versiones historicas Kobo encontradas: %s archivos de %s raices",
                len(vigentes),
                len({k[0] for k in vigentes}),
            )

            df_vigente, resumen_versiones = seleccionar_ultima_version_disponible(
                df,
                vigentes,
                cargadas,
                recargar_misma_version=forzar,
            )
            stats["descartadas_sin_historico"] = resumen_versiones["filas_sin_historico"]
            stats["descartadas_version_anterior"] = (
                resumen_versiones["filas_version_anterior"]
            )
            stats["raices_protegidas_version_mas_nueva"] = (
                resumen_versiones["raices_protegidas_base"]
            )
            stats["raices_sin_cambios"] = resumen_versiones["raices_sin_cambios"]
            if df_vigente.empty:
                LOGGER.warning(
                    "No hay filas para insertar después de seleccionar las últimas "
                    "versiones disponibles."
                )
                return stats

            # Depuracion por archivo mas reciente: se ordena el lote por la fecha/hora
            # de envio a Kobo y se conserva la ultima ocurrencia de cada id_acopio,
            # que es la llave primaria de la tabla.
            df_vigente = df_vigente.sort_values(
                ["end_fecha", "end_hora"], kind="stable", na_position="first"
            )
            duplicados_clave = df_vigente.duplicated(COL_ID_ACOPIO, keep="last").sum()
            if duplicados_clave:
                LOGGER.warning(
                    "Filas descartadas por id_acopio repetido en lote (se conserva la mas reciente): %s",
                    duplicados_clave,
                )
                stats["duplicados"] += duplicados_clave
                df_vigente = df_vigente.drop_duplicates(COL_ID_ACOPIO, keep="last")

            raices_vigentes = sorted(df_vigente["raiz_reporte"].dropna().unique().tolist())
            cabeceras = construir_cabeceras(df_vigente)
            detalles = construir_detalles(df_vigente)

            LOGGER.info("Cabeceras a upsert: %s", len(cabeceras))
            LOGGER.info("Detalles a insertar/upsert: %s", len(detalles))
            stats["insertadas"] = len(detalles)

            if dry_run:
                LOGGER.info("DRY RUN activo: no se escriben cambios en la base.")
                conn.rollback()
                return stats

            cur.execute(
                """
                DELETE FROM reportes_usp.liquidacion
                WHERE raiz_reporte = ANY(%s)
                """,
                (raices_vigentes,),
            )
            eliminados = cur.rowcount
            LOGGER.info("Detalles eliminados por raices vigentes: %s", eliminados)
            stats["eliminadas_viejas"] = eliminados

            execute_values(
                cur,
                """
                INSERT INTO reportes_usp.liquidacion_comprobante (
                    id_liquidacion,
                    kobo_id,
                    planta_id,
                    llave_archivos_anterior,
                    archivo_origen,
                    archivo_origen_norm,
                    raiz_reporte,
                    comprobante_pago,
                    nit_agente,
                    nit_proveedor,
                    fecha_inicio_val,
                    fecha_fin_val,
                    periodo_reporte,
                    cierre_reportes
                )
                VALUES %s
                ON CONFLICT (id_liquidacion)
                DO UPDATE SET
                    kobo_id = EXCLUDED.kobo_id,
                    planta_id = EXCLUDED.planta_id,
                    llave_archivos_anterior = EXCLUDED.llave_archivos_anterior,
                    archivo_origen = EXCLUDED.archivo_origen,
                    archivo_origen_norm = EXCLUDED.archivo_origen_norm,
                    raiz_reporte = EXCLUDED.raiz_reporte,
                    comprobante_pago = EXCLUDED.comprobante_pago,
                    nit_agente = EXCLUDED.nit_agente,
                    nit_proveedor = EXCLUDED.nit_proveedor,
                    fecha_inicio_val = EXCLUDED.fecha_inicio_val,
                    fecha_fin_val = EXCLUDED.fecha_fin_val,
                    periodo_reporte = EXCLUDED.periodo_reporte,
                    cierre_reportes = EXCLUDED.cierre_reportes,
                    actualizado_en = now()
                """,
                cabeceras,
                page_size=1000,
            )

            execute_values(
                cur,
                """
                INSERT INTO reportes_usp.liquidacion (
                    id_acopio,
                    id_liquidacion,
                    kobo_id,
                    planta_id,
                    llave_archivos_anterior,
                    archivo_origen,
                    archivo_origen_norm,
                    raiz_reporte,
                    comprobante_pago,
                    nit_agente,
                    nit_proveedor,
                    depto_predio,
                    municipio_predio,
                    vereda_predio,
                    codigo_predio,
                    tipo_proveedor,
                    periodo_liquidado,
                    fecha_liquidacion,
                    prom_proteina,
                    prom_grasa,
                    prom_solidos,
                    prom_ufc,
                    prom_rcs,
                    cert_tuberculosis,
                    cert_brucelosis,
                    hato_bpg,
                    cert_ntc6550,
                    concepto_pago,
                    bonif_frio,
                    bonif_higienicas,
                    bonif_voluntarias,
                    desc_transporte,
                    precio_calidad,
                    precio_res017,
                    litros_comprados,
                    cuota_cfgl,
                    total_pagar,
                    nit_extraido,
                    divipola_extraido,
                    usp_codigo_extraido,
                    fecha_inicio_extraida,
                    fecha_final_extraida,
                    periodo_archivo,
                    depto,
                    municipio,
                    tipo_planta_usp,
                    agente_prov_comp,
                    tipo_planta,
                    tipo_prov_final,
                    fecha_inicio_val,
                    fecha_fin_val,
                    periodo_reporte,
                    cierre_reportes,
                    end_fecha,
                    end_hora
                )
                VALUES %s
                ON CONFLICT (id_acopio)
                DO UPDATE SET
                    id_liquidacion = EXCLUDED.id_liquidacion,
                    kobo_id = EXCLUDED.kobo_id,
                    planta_id = EXCLUDED.planta_id,
                    llave_archivos_anterior = EXCLUDED.llave_archivos_anterior,
                    archivo_origen = EXCLUDED.archivo_origen,
                    archivo_origen_norm = EXCLUDED.archivo_origen_norm,
                    raiz_reporte = EXCLUDED.raiz_reporte,
                    litros_comprados = EXCLUDED.litros_comprados,
                    total_pagar = EXCLUDED.total_pagar,
                    periodo_reporte = EXCLUDED.periodo_reporte,
                    cierre_reportes = EXCLUDED.cierre_reportes,
                    end_fecha = EXCLUDED.end_fecha,
                    end_hora = EXCLUDED.end_hora
                """,
                detalles,
                page_size=2000,
            )

            cur.execute(
                """
                INSERT INTO reportes_usp.etl_carga_log (
                    dominio,
                    archivo_procesado,
                    filas_leidas,
                    filas_insertadas,
                    filas_eliminadas,
                    estado,
                    mensaje,
                    finalizado_en
                )
                VALUES (
                    'LIQUIDACION',
                    %s,
                    %s,
                    %s,
                    %s,
                    'OK',
                    %s,
                    now()
                )
                """,
                (
                    str(ruta_excel),
                    len(df),
                    len(detalles),
                    eliminados,
                    f"Raices procesadas: {len(raices_vigentes)}",
                ),
            )

        conn.commit()

    LOGGER.info("Carga de liquidacion finalizada correctamente.")
    return stats


class AplicacionCargaGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Carga de Liquidación Láctea USPL")
        self.root.geometry("600x300")
        self.ruta_archivo = None

        # Marco principal
        frame = ttk.Frame(root, padding="20")
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="Carga de Consolidado de Liquidación", font=("Arial", 14, "bold")).pack(pady=10)
        ttk.Label(frame, text="Sube un archivo .xlsx para actualizar la base de datos", font=("Arial", 10)).pack(pady=5)

        # Contenedor de selección de archivo
        self.lbl_archivo = ttk.Label(frame, text="Ningún archivo seleccionado", foreground="gray")
        self.lbl_archivo.pack(pady=10)

        ttk.Button(frame, text="1. Seleccionar Archivo Excel", command=self.seleccionar_archivo).pack(pady=5)

        # Botón de carga y barra de progreso
        self.btn_cargar = ttk.Button(frame, text="2. Iniciar Carga a BD", command=self.iniciar_carga, state=tk.DISABLED)
        self.btn_cargar.pack(pady=15)

        self.progress = ttk.Progressbar(frame, mode="indeterminate", length=400)

    def seleccionar_archivo(self):
        ruta = filedialog.askopenfilename(filetypes=[("Archivos Excel", "*.xlsx *.xls")])
        if ruta:
            self.ruta_archivo = ruta
            self.lbl_archivo.config(text=f"Archivo: {Path(ruta).name}", foreground="black")
            self.btn_cargar.config(state=tk.NORMAL)

    def iniciar_carga(self):
        self.btn_cargar.config(state=tk.DISABLED)
        self.progress.pack(pady=10)
        self.progress.start(15)  # Velocidad de la barra
        
        # Ejecutar en hilo separado para no congelar la GUI
        thread = threading.Thread(target=self.proceso_carga)
        thread.start()

    def proceso_carga(self):
        try:
            stats = cargar_liquidacion(Path(self.ruta_archivo))
            self.root.after(0, self.carga_exitosa, stats)
        except Exception as e:
            self.root.after(0, self.carga_fallida, str(e))

    def carga_exitosa(self, stats):
        self.progress.stop()
        self.progress.pack_forget()
        self.btn_cargar.config(state=tk.NORMAL)
        
        mensaje = (
            f"✅ ¡Proceso completado exitosamente!\n\n"
            f"📊 Total de filas leídas: {stats['leidas']}\n"
            f"📥 Nuevos registros incorporados: {stats['insertadas']}\n"
            f"🗑️ Eliminados (por versión vieja): {stats['eliminadas_viejas']}\n"
            f"⚠️ Omitidos por duplicados: {stats['duplicados']}"
        )
        messagebox.showinfo("Resumen de Carga", mensaje)

    def carga_fallida(self, error):
        self.progress.stop()
        self.progress.pack_forget()
        self.btn_cargar.config(state=tk.NORMAL)
        messagebox.showerror("Error de Procesamiento", f"Ocurrió un error en la carga:\n\n{error}")


def ejecutar_gui() -> int:
    configurar_logging()
    root = tk.Tk()
    app = AplicacionCargaGUI(root)
    root.mainloop()
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Carga un consolidado de Liquidación. Sin argumentos abre la "
            "interfaz gráfica."
        )
    )
    parser.add_argument("--archivo", type=Path, help="Archivo Excel a procesar.")
    parser.add_argument("--sheet", help="Hoja específica; por defecto usa la primera.")
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Valida Excel y cruce Kobo sin escribir en la base.",
    )
    parser.add_argument(
        "--forzar",
        action="store_true",
        help="Recarga incluso cuando el mismo nombre de version ya esta en la base.",
    )
    args = parser.parse_args()

    if args.archivo is None:
        return ejecutar_gui()

    configurar_logging()
    stats = cargar_liquidacion(
        args.archivo,
        sheet_name=args.sheet,
        dry_run=args.dry_run,
        forzar=args.forzar,
    )
    LOGGER.info(
        "RESUMEN: leidas=%s, preparadas=%s, duplicados=%s, "
        "sin_historico=%s, versiones_anteriores=%s, "
        "raices_protegidas=%s, sin_cambios=%s%s",
        stats["leidas"],
        stats["insertadas"],
        stats["duplicados"],
        stats["descartadas_sin_historico"],
        stats["descartadas_version_anterior"],
        stats["raices_protegidas_version_mas_nueva"],
        stats["raices_sin_cambios"],
        " (simulación)" if args.dry_run else "",
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
