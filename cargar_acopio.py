from __future__ import annotations

import argparse
import logging
import os
import threading
import tkinter as tk
from numbers import Number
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
HOJAS_ACOPIO_COMPATIBLES = ("IDENTIFICADOR LIQUIDACION", "ACOPIO")

MESES = {
    "enero": 1,
    "febrero": 2,
    "marzo": 3,
    "abril": 4,
    "mayo": 5,
    "junio": 6,
    "julio": 7,
    "agosto": 8,
    "septiembre": 9,
    "octubre": 10,
    "noviembre": 11,
    "diciembre": 12,
}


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
    if isinstance(valor, Number):
        return float(valor)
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


def normalizar_periodo_reporte(valor: Any) -> str | None:
    periodo = " ".join(texto(valor).lower().split())
    if not periodo:
        return None
    partes = periodo.split()
    if len(partes) != 2 or partes[0] not in MESES:
        return periodo
    try:
        anio = int(float(partes[1]))
    except (TypeError, ValueError):
        return periodo
    return f"{partes[0]} {anio}"


def separar_periodo_reporte(periodo: Any) -> tuple[int | None, str | None]:
    normalizado = normalizar_periodo_reporte(periodo)
    if not normalizado:
        return None, None
    partes = normalizado.split()
    if len(partes) != 2 or partes[0] not in MESES:
        return None, None
    try:
        return int(partes[1]), partes[0]
    except ValueError:
        return None, None


def resolver_hoja_acopio(ruta_excel: Path, solicitada: str | None = None) -> str:
    with pd.ExcelFile(ruta_excel, engine="openpyxl") as libro:
        hojas = libro.sheet_names

    if solicitada:
        if solicitada in hojas:
            return solicitada
        raise ValueError(
            f"La hoja solicitada {solicitada!r} no existe en {ruta_excel.name}. "
            f"Hojas disponibles: {', '.join(hojas)}"
        )

    for candidata in HOJAS_ACOPIO_COMPATIBLES:
        if candidata in hojas:
            return candidata
    raise ValueError(
        f"{ruta_excel.name} no contiene una hoja de acopio compatible. "
        f"Se esperaba una de: {', '.join(HOJAS_ACOPIO_COMPATIBLES)}. "
        f"Hojas disponibles: {', '.join(hojas)}"
    )


def normalizar_id_acopio(valor: Any) -> str:
    identificador = texto(valor)
    partes = identificador.split("|")
    # Algunos pivotes omiten el comprobante cuando es cero y dejan cuatro
    # componentes. Se repone el "0|" solo cuando el primer componente tiene
    # la forma inequivoca de una planta NIT-DIVIPOLA-USP.
    if len(partes) == 4 and len(partes[0].split("-")) >= 3:
        return "0|" + identificador
    return identificador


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
    id_acopio = normalizar_id_acopio(id_acopio)
    partes = id_acopio.split("|")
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
# Consulta de todas las versiones registradas en Kobo
# ---------------------------------------------------------------------------

def obtener_vigentes_vol(cursor, raices: list[str]) -> dict[tuple[str, str], dict[str, Any]]:
    """
    Consulta todas las versiones Kobo de las raíces VOL del lote.

    La versión que se carga se decide después, usando solamente los archivos
    que realmente están presentes en el Excel. Así, si Kobo ya conoce V2 pero
    el usuario todavía no ha subido el archivo físico V2, se conserva V1.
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
        SELECT DISTINCT ON (
            v.raiz_volumen_acopio,
            v.archivo_volumen_acopio_norm
        )
            v.kobo_id,
            v.raiz_volumen_acopio,
            v.archivo_volumen_acopio,
            v.archivo_volumen_acopio_norm,
            v.periodo_reporte,
            v.end_at,
            COALESCE(m.planta_id, v.planta_id)                    AS planta_id_resuelta,
            COALESCE(m.llave_archivo, v.llave_archivos_anterior) AS llave_archivos_anterior_resuelta
        FROM reportes_usp.kobo_historico v
        LEFT JOIN LATERAL (
            SELECT l.planta_id, l.llave_archivo
            FROM llaves l
            WHERE v.archivo_volumen_acopio ILIKE l.llave_archivo || '%%'
            ORDER BY length(l.llave_archivo) DESC
            LIMIT 1
        ) m ON true
        WHERE v.raiz_volumen_acopio = ANY(%s)
          AND v.archivo_volumen_acopio_norm IS NOT NULL
        ORDER BY
            v.raiz_volumen_acopio,
            v.archivo_volumen_acopio_norm,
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
            end_at,
            planta_id,
            llave_archivos,
        ) = row
        resultado[(raiz, archivo_norm)] = {
            "kobo_id":                 kobo_id,
            "raiz_reporte":            raiz,
            "archivo_origen":          archivo,
            "archivo_origen_norm":     archivo_norm,
            "periodo_reporte":          normalizar_periodo_reporte(periodo_reporte),
            "end_at":                   end_at,
            "planta_id":               planta_id,
            "llave_archivos_anterior": llave_archivos,
        }
    return resultado


def obtener_versiones_acopio_cargadas(cursor, raices: list[str]) -> dict[str, dict[str, Any]]:
    """Devuelve la versión que ya está cargada para cada raíz de Acopio."""
    if not raices:
        return {}

    cursor.execute(
        """
        SELECT
            raiz_reporte,
            archivo_origen_norm,
            kobo_id
        FROM reportes_usp.acopio_archivo
        WHERE raiz_reporte = ANY(%s)
          AND archivo_origen_norm IS NOT NULL
        """,
        (raices,),
    )
    return {
        raiz: {
            "raiz_reporte": raiz,
            "archivo_origen_norm": archivo_norm,
            "kobo_id": kobo_id,
        }
        for raiz, archivo_norm, kobo_id in cursor.fetchall()
    }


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


# ---------------------------------------------------------------------------
# Preparación del DataFrame
# ---------------------------------------------------------------------------

def preparar_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    validar_columnas(df)
    preparado = df.drop_duplicates().copy()
    LOGGER.info("Duplicados exactos eliminados: %s", len(df) - len(preparado))

    ids_originales = preparado[COL_ID_ACOPIO].map(texto)
    preparado[COL_ID_ACOPIO] = preparado[COL_ID_ACOPIO].map(normalizar_id_acopio)
    ids_corregidos = ids_originales.ne(preparado[COL_ID_ACOPIO]).sum()
    if ids_corregidos:
        LOGGER.warning(
            "Identificadores de cuatro componentes corregidos con comprobante 0: %s",
            int(ids_corregidos),
        )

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


def seleccionar_ultima_version_disponible(
    df: pd.DataFrame,
    versiones: dict[tuple[str, str], dict[str, Any]],
    versiones_cargadas: dict[str, dict[str, Any]] | None = None,
    recargar_misma_version: bool = False,
) -> tuple[pd.DataFrame, dict[str, int]]:
    """
    Conserva la versión Kobo más reciente que sí aparece en el lote.

    Si la base ya contiene una versión posterior a la disponible en el lote,
    la raíz se omite por completo para no degradar la información cargada.
    """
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
        lambda f: versiones.get((f["raiz_reporte"], f["archivo_origen_norm"])),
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
        lambda f: archivos_elegidos.get(f["raiz_reporte"]) == f["archivo_origen_norm"],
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

        version_cargada = versiones.get((raiz, archivo_cargado))
        version_lote = versiones.get((raiz, archivo_elegido))
        if version_cargada is None or (
            clave_orden_version(version_cargada) > clave_orden_version(version_lote)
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

    for campo in ["kobo_id", "planta_id", "llave_archivos_anterior"]:
        df[campo] = df["_version"].map(lambda item: item.get(campo))

    df["_end_at"] = df["_version"].map(lambda item: item.get("end_at"))
    periodo_kobo = df["_version"].map(
        lambda item: normalizar_periodo_reporte(item.get("periodo_reporte"))
    )
    periodo_excel = df["periodo_reporte_calc"].map(normalizar_periodo_reporte)
    diferencias = (
        periodo_kobo.notna()
        & periodo_excel.notna()
        & periodo_kobo.ne(periodo_excel)
    )
    if diferencias.any():
        LOGGER.warning(
            "%s filas tienen PERIODO REPORTE distinto a la versión Kobo elegida; "
            "se usara el periodo oficial de Kobo.",
            int(diferencias.sum()),
        )

    df["periodo_reporte_calc"] = periodo_kobo.fillna(periodo_excel)
    df["_periodo_corregido_kobo"] = diferencias
    periodo_partes = df["periodo_reporte_calc"].map(separar_periodo_reporte)
    df["PERIODO REPORTE (Año)"] = periodo_partes.map(lambda valor: valor[0])
    df["PERIODO REPORTE (mes)"] = periodo_partes.map(lambda valor: valor[1])

    return df.drop(columns=["_version"]), resumen


def filtrar_vigentes(
    df: pd.DataFrame,
    vigentes: dict[tuple[str, str], dict[str, Any]],
) -> pd.DataFrame:
    """Compatibilidad: filtra sin comparar contra una carga previa."""
    filtrado, _ = seleccionar_ultima_version_disponible(df, vigentes)
    return filtrado


def resolver_duplicados(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """
    Conserva una sola fila por IDENTIFICADOR LIQUIDACIÓN.

    El identificador ya incluye los litros en su último componente. Sumarlos
    otra vez al encontrar el mismo id duplicaba artificialmente el volumen.
    Se conserva la fila de la versión Kobo más reciente.
    """
    total_antes = len(df)
    orden = [col for col in ["_end_at", "archivo_origen_norm"] if col in df.columns]
    df_ordenado = df.sort_values(orden, kind="stable") if orden else df
    df_dedup = df_ordenado.drop_duplicates(COL_ID_ACOPIO, keep="last").copy()
    n_resueltos = total_antes - len(df_dedup)
    if n_resueltos:
        LOGGER.warning(
            "Registros duplicados por id_acopio eliminados sin sumar litros: %s -> %s",
            total_antes, len(df_dedup),
        )
    return df_dedup, n_resueltos


def corregir_litros_sumados_por_pivote(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """
    Corrige filas donde la tabla dinámica sumó 2 o más veces el mismo volumen.

    El último componente de id_acopio contiene los litros de la observación.
    Solo se corrige cuando el valor del Excel es un múltiplo entero mayor o
    igual a 2; otros desacuerdos se conservan para revisión manual.
    """
    df = df.copy()
    litros_id = pd.to_numeric(
        df[COL_ID_ACOPIO].map(lambda valor: texto(valor).rsplit("|", 1)[-1]),
        errors="coerce",
    )
    litros_excel = pd.to_numeric(df[COL_LITROS], errors="coerce")
    relacion = litros_excel / litros_id
    es_multiplo = (
        litros_id.gt(0)
        & litros_excel.gt(litros_id)
        & relacion.ge(2)
        & relacion.sub(relacion.round()).abs().lt(1e-9)
    )
    corregidas = int(es_multiplo.sum())
    if corregidas:
        df.loc[es_multiplo, COL_LITROS] = litros_id.loc[es_multiplo]
        LOGGER.warning(
            "Filas con litros duplicados/triplicados por el pivote corregidas "
            "desde id_acopio: %s",
            corregidas,
        )
    return df, corregidas


# ---------------------------------------------------------------------------
# Construcción de tuplas para la BD
# ---------------------------------------------------------------------------

def construir_cabeceras_archivo(df: pd.DataFrame) -> list[tuple[Any, ...]]:
    """Una fila por raiz_reporte para acopio_archivo."""
    cab = df.drop_duplicates("raiz_reporte", keep="last")
    cabeceras = []
    for fila in cab.to_dict("records"):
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
    registros = []
    rechazadas = 0

    for fila in df.to_dict("records"):
        id_raw = none_si_vacio(fila.get(COL_ID_ACOPIO))
        if not id_raw:
            rechazadas += 1
            continue

        parsed = parsear_id_acopio(id_raw)
        if not parsed:
            LOGGER.warning("No se pudo parsear id_acopio: %s", id_raw)
            rechazadas += 1
            continue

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
    sheet_name: str | None = None,
    dry_run: bool = False,
    validar_post: bool = True,
    forzar: bool = False,
) -> dict:
    stats = {
        "leidas": 0,
        "insertadas": 0,
        "eliminadas_viejas": 0,
        "duplicados": 0,
        "litros_pivote_corregidos": 0,
        "rechazadas": 0,
        "descartadas_no_vigentes": 0,
        "descartadas_sin_historico": 0,
        "descartadas_version_anterior": 0,
        "raices_protegidas_version_mas_nueva": 0,
        "raices_sin_cambios": 0,
        "periodos_corregidos_kobo": 0,
        "validaciones": {},
        "simulacion": dry_run,
    }

    LOGGER.info("Leyendo consolidado acopio: %s", ruta_excel)
    hoja = resolver_hoja_acopio(ruta_excel, sheet_name)
    LOGGER.info("Hoja de acopio detectada: %s", hoja)
    df_raw = pd.read_excel(ruta_excel, sheet_name=hoja, dtype=object, engine="openpyxl")
    stats["leidas"] = len(df_raw)
    LOGGER.info("Filas leidas: %s", stats["leidas"])

    df = preparar_dataframe(df_raw)
    stats["rechazadas"] += len(df_raw) - len(df)

    raices = sorted(df["raiz_reporte"].dropna().unique().tolist())
    LOGGER.info("Raices VOL detectadas en Excel: %s", len(raices))

    with conectar() as conn:
        with conn.cursor() as cur:
            vigentes = obtener_vigentes_vol(cur, raices)
            cargadas = obtener_versiones_acopio_cargadas(cur, raices)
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
            stats["descartadas_no_vigentes"] = len(df) - len(df_vigente)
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
            stats["periodos_corregidos_kobo"] = int(
                df_vigente["_periodo_corregido_kobo"].sum()
            )

            df_dedup, n_dup = resolver_duplicados(df_vigente)
            stats["duplicados"] = n_dup
            df_dedup, n_litros = corregir_litros_sumados_por_pivote(df_dedup)
            stats["litros_pivote_corregidos"] = n_litros

            raices_vigentes = sorted(df_dedup["raiz_reporte"].dropna().unique().tolist())
            cabeceras = construir_cabeceras_archivo(df_dedup)
            detalles  = construir_detalles_acopio(df_dedup)

            stats["rechazadas"] += (len(df_dedup) - len(detalles))
            stats["insertadas"]  = len(detalles)

            LOGGER.info("Cabeceras archivo a upsert: %s", len(cabeceras))
            LOGGER.info("Detalles acopio a insertar: %s", len(detalles))

            if dry_run:
                LOGGER.info(
                    "SIMULACION: archivo valido; no se eliminaron ni insertaron registros."
                )
                return stats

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
                    destino_planta, vehiculo_planta, rango_km_planta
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
                    actualizado_en          = now()
                """,
                detalles,
                page_size=2000,
            )

            # 4. Validaciones post-carga. En un lote se ejecutan solo al final
            # para no repetir tres consultas globales después de cada mes.
            if validar_post:
                cur.execute("SAVEPOINT validaciones_acopio")
                try:
                    stats["validaciones"] = ejecutar_validaciones_post_carga(cur)
                    LOGGER.info("Validaciones: %s", stats["validaciones"])
                except Exception as exc:
                    cur.execute("ROLLBACK TO SAVEPOINT validaciones_acopio")
                    LOGGER.warning("Validaciones post-carga no ejecutadas: %s", exc)
                finally:
                    cur.execute("RELEASE SAVEPOINT validaciones_acopio")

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
            text='Hojas compatibles: "IDENTIFICADOR LIQUIDACION" o "ACOPIO"',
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
            f"🔀 Duplicados id_acopio eliminados sin sumar: {stats['duplicados']}\n"
            f"🥛 Litros duplicados por el pivote corregidos: {stats['litros_pivote_corregidos']}\n"
            f"🕘 Filas de versiones no vigentes omitidas: {stats['descartadas_no_vigentes']}\n"
            f"📅 Períodos corregidos con Kobo vigente: {stats['periodos_corregidos_kobo']}\n"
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


def ejecutar_gui() -> int:
    configurar_logging()
    root = tk.Tk()
    AplicacionCargaAcopioGUI(root)
    root.mainloop()
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Carga archivos mensuales de acopio. Sin argumentos abre la interfaz gráfica."
        )
    )
    grupo = parser.add_mutually_exclusive_group()
    grupo.add_argument("--archivo", type=Path, help="Archivo Excel individual.")
    grupo.add_argument("--carpeta", type=Path, help="Carpeta con archivos .xlsx.")
    parser.add_argument("--sheet", help="Hoja específica; por defecto se detecta.")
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

    if args.archivo is None and args.carpeta is None:
        return ejecutar_gui()

    configurar_logging()
    archivos = (
        [args.archivo]
        if args.archivo is not None
        else sorted(args.carpeta.glob("*.xlsx"))
    )
    if not archivos:
        parser.error("No se encontraron archivos .xlsx para procesar.")

    resumen = []
    for indice, ruta in enumerate(archivos, start=1):
        LOGGER.info("Procesando archivo %s de %s: %s", indice, len(archivos), ruta.name)
        stats = cargar_acopio(
            ruta,
            sheet_name=args.sheet,
            dry_run=args.dry_run,
            validar_post=(indice == len(archivos)),
            forzar=args.forzar,
        )
        resumen.append((ruta.name, stats))

    LOGGER.info("=== RESUMEN DEL LOTE ===")
    for nombre, stats in resumen:
        LOGGER.info(
            "%s: leidas=%s, preparadas=%s, sin_historico=%s, "
            "versiones_anteriores=%s, raices_protegidas=%s, sin_cambios=%s, "
            "periodos_corregidos=%s, duplicados=%s, litros_pivote=%s, "
            "rechazadas=%s%s",
            nombre,
            stats["leidas"],
            stats["insertadas"],
            stats["descartadas_sin_historico"],
            stats["descartadas_version_anterior"],
            stats["raices_protegidas_version_mas_nueva"],
            stats["raices_sin_cambios"],
            stats["periodos_corregidos_kobo"],
            stats["duplicados"],
            stats["litros_pivote_corregidos"],
            stats["rechazadas"],
            " (simulación)" if stats["simulacion"] else "",
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
