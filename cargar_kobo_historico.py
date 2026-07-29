from __future__ import annotations

import argparse
import json
import logging
import os
import re
from datetime import datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any

import pandas as pd
import psycopg2
from dotenv import load_dotenv
from psycopg2.extras import execute_batch

from kobo_archivos import extraer_raiz_reporte


HOJA_HISTORICO = "REGISTRO HISTORICO DE REPORTES"

COL_ID = "_id"
COL_UUID = "_uuid"
COL_FECHA_INICIO = "Fecha de Inicio"
COL_FECHA_FIN = "fecha de finalización"
COL_END_FECHA = "END - Fecha"
COL_END_HORA = "END - Hora"
COL_PERIODO_REPORTE = "PERIODO REPORTE"
COL_CIERRE_REPORTES = "CIERRE DE REPORTES"
COL_ARCHIVO_VOL = "Archivo de Volumen de leche cruda"
COL_ARCHIVO_LIQ = "Archivo de liqidación de leche cruda"
COL_ARCHIVO_INV = "Archivo de inventarios"
COL_ARCHIVO_VENTAS = "Archivo de ventas productos lácteos"
COL_ARCHIVO_LAB = "Archivo de Análisis de Laboratorio"

RAIZ_LIQ_RE = re.compile(
    r"^(?P<raiz>\d+-\d+-[^-]+-LIQUID-\d{4}-\d{2}-\d{2}-\d{4}-\d{2}-\d{2})",
    re.IGNORECASE,
)
RAIZ_LAB_RE = re.compile(
    r"^(?P<raiz>\d+-\d+-[^-]+-RESLAB-\d{4}-\d{2}-\d{2}-\d{4}-\d{2}-\d{2})",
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

LOGGER = logging.getLogger("cargar_kobo_historico")
ENV_PATH = Path(__file__).with_name(".env")
load_dotenv(ENV_PATH)


def configurar_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s - %(levelname)s - %(message)s",
    )


def texto(valor: Any) -> str:
    if valor is None or pd.isna(valor):
        return ""
    return str(valor).strip()


def texto_o_none(valor: Any) -> str | None:
    valor_limpio = texto(valor)
    return valor_limpio or None


def normalizar_periodo_reporte(valor: Any) -> str | None:
    periodo = texto_o_none(valor)
    if not periodo:
        return None
    return re.sub(r"\s+", " ", periodo).casefold()


def normalizar_kobo_id(valor: Any) -> str:
    if valor is None or pd.isna(valor):
        raise ValueError("Fila sin _id de Kobo")
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    if isinstance(valor, int):
        return str(valor)
    return str(valor).strip()


def limpiar_nombre_archivo(valor: Any) -> str | None:
    nombre = texto(valor).replace("\\", "/")
    if not nombre:
        return None
    return nombre.rsplit("/", 1)[-1].strip()


def normalizar_nombre_archivo(valor: Any) -> str | None:
    nombre = limpiar_nombre_archivo(valor)
    return nombre.upper() if nombre else None


def extraer_raiz(valor: Any, patron: re.Pattern[str]) -> str | None:
    nombre = limpiar_nombre_archivo(valor)
    if not nombre:
        return None
    coincidencia = patron.match(nombre)
    return coincidencia.group("raiz") if coincidencia else None


def parse_fecha(valor: Any) -> pd.Timestamp:
    fecha = pd.to_datetime(valor, errors="coerce")
    if pd.isna(fecha):
        return pd.NaT
    return fecha


def parse_end_at(fecha: Any, hora: Any) -> pd.Timestamp:
    fecha_parseada = parse_fecha(fecha)
    if pd.isna(fecha_parseada):
        return pd.NaT

    fecha_base = fecha_parseada.normalize()

    if isinstance(hora, datetime):
        return fecha_base + pd.to_timedelta(
            hora.hour * 3600 + hora.minute * 60 + hora.second,
            unit="s",
        )

    if isinstance(hora, time):
        return fecha_base + pd.to_timedelta(
            hora.hour * 3600 + hora.minute * 60 + hora.second,
            unit="s",
        )

    hora_txt = texto(hora).replace(",", ".")
    if not hora_txt:
        return pd.NaT

    hora_num = pd.to_numeric(hora_txt, errors="coerce")
    if pd.notna(hora_num) and 0 <= float(hora_num) < 1:
        return fecha_base + pd.to_timedelta(float(hora_num), unit="D")

    delta = pd.to_timedelta(hora_txt, errors="coerce")
    if pd.notna(delta):
        return fecha_base + delta

    combinada = pd.to_datetime(
        f"{fecha_base.date().isoformat()} {hora_txt}",
        errors="coerce",
    )
    return combinada


def calcular_periodo_reporte(fecha_inicio: Any, fecha_fin: Any) -> str | None:
    inicio = parse_fecha(fecha_inicio)
    fin = parse_fecha(fecha_fin)
    if pd.isna(inicio) or pd.isna(fin):
        return None

    fecha_base = inicio if inicio.day >= fin.day else fin
    return f"{MESES[int(fecha_base.month)]} {int(fecha_base.year)}"


def serializar_json(valor: Any) -> Any:
    if valor is None or pd.isna(valor):
        return None
    if isinstance(valor, (pd.Timestamp, datetime)):
        return valor.isoformat()
    if isinstance(valor, time):
        return valor.isoformat()
    if isinstance(valor, Decimal):
        return float(valor)
    return str(valor)


def cargar_llaves_planta(cursor) -> list[tuple[int, str]]:
    cursor.execute(
        """
        SELECT id, llave_archivos_anterior
        FROM public.planta
        WHERE llave_archivos_anterior IS NOT NULL
          AND btrim(llave_archivos_anterior) <> ''
        ORDER BY length(llave_archivos_anterior) DESC
        """
    )
    return [(int(row[0]), str(row[1]).strip()) for row in cursor.fetchall()]


def resolver_planta(
    archivos: list[str | None],
    llaves: list[tuple[int, str]],
) -> tuple[int | None, str | None]:
    for archivo in archivos:
        candidato = archivo or ""
        for planta_id, llave in llaves:
            if candidato.startswith(llave):
                return planta_id, llave
    return None, None


def validar_columnas(df: pd.DataFrame) -> None:
    requeridas = {
        COL_ID,
        COL_END_FECHA,
        COL_END_HORA,
        COL_FECHA_INICIO,
        COL_FECHA_FIN,
        COL_ARCHIVO_VOL,
        COL_ARCHIVO_LIQ,
        COL_ARCHIVO_INV,
        COL_ARCHIVO_VENTAS,
        COL_ARCHIVO_LAB,
    }
    faltantes = sorted(requeridas.difference(df.columns))
    if faltantes:
        raise ValueError("Faltan columnas en el historico: " + ", ".join(faltantes))


def preparar_registros(df: pd.DataFrame, llaves: list[tuple[int, str]]) -> list[dict[str, Any]]:
    registros: list[dict[str, Any]] = []
    omitidos_sin_id = 0
    advertencias_sin_planta = 0
    advertencias_sin_end_at = 0
    diferencias_periodo = 0

    for _, fila in df.iterrows():
        if pd.isna(fila.get(COL_ID)):
            omitidos_sin_id += 1
            continue

        archivo_vol = limpiar_nombre_archivo(fila.get(COL_ARCHIVO_VOL))
        archivo_liq = limpiar_nombre_archivo(fila.get(COL_ARCHIVO_LIQ))
        archivo_inv = limpiar_nombre_archivo(fila.get(COL_ARCHIVO_INV))
        archivo_ventas = limpiar_nombre_archivo(fila.get(COL_ARCHIVO_VENTAS))
        archivo_lab = limpiar_nombre_archivo(fila.get(COL_ARCHIVO_LAB))
        archivos_reporte = [archivo_liq, archivo_lab, archivo_vol, archivo_ventas, archivo_inv]
        planta_id, llave_archivos = resolver_planta(archivos_reporte, llaves)
        end_at = parse_end_at(fila.get(COL_END_FECHA), fila.get(COL_END_HORA))

        if planta_id is None and any(archivos_reporte):
            advertencias_sin_planta += 1
        if pd.isna(end_at):
            advertencias_sin_end_at += 1

        fecha_inicio = parse_fecha(fila.get(COL_FECHA_INICIO))
        fecha_fin = parse_fecha(fila.get(COL_FECHA_FIN))
        periodo_calculado = calcular_periodo_reporte(
            fila.get(COL_FECHA_INICIO),
            fila.get(COL_FECHA_FIN),
        )
        periodo_historico = normalizar_periodo_reporte(
            fila.get(COL_PERIODO_REPORTE)
        )
        if (
            periodo_historico
            and periodo_calculado
            and periodo_historico != periodo_calculado
        ):
            diferencias_periodo += 1

        payload = {
            str(col): serializar_json(fila.get(col))
            for col in df.columns
        }

        registros.append(
            {
                "kobo_id": normalizar_kobo_id(fila.get(COL_ID)),
                "kobo_uuid": texto_o_none(fila.get(COL_UUID)),
                "planta_id": planta_id,
                "llave_archivos_anterior": llave_archivos,
                "fecha_inicio": fecha_inicio.date() if pd.notna(fecha_inicio) else None,
                "fecha_finalizacion": fecha_fin.date() if pd.notna(fecha_fin) else None,
                # PERIODO REPORTE es un dato oficial de Kobo. El cálculo por
                # fechas solo sirve como respaldo cuando la columna viene vacía.
                "periodo_reporte": periodo_historico or periodo_calculado,
                "cierre_reportes": texto_o_none(fila.get(COL_CIERRE_REPORTES)),
                "end_fecha": parse_fecha(fila.get(COL_END_FECHA)).date(),
                "end_hora": texto(fila.get(COL_END_HORA)),
                "end_at": end_at.to_pydatetime() if pd.notna(end_at) else None,
                "archivo_volumen_acopio": archivo_vol,
                "archivo_volumen_acopio_norm": normalizar_nombre_archivo(archivo_vol),
                "raiz_volumen_acopio": extraer_raiz_reporte(archivo_vol, "volumen_acopio"),
                "archivo_liquidacion": archivo_liq,
                "archivo_liquidacion_norm": normalizar_nombre_archivo(archivo_liq),
                "raiz_liquidacion": extraer_raiz_reporte(archivo_liq, "liquidacion"),
                "archivo_inventario": archivo_inv,
                "archivo_inventario_norm": normalizar_nombre_archivo(archivo_inv),
                "raiz_inventario": extraer_raiz_reporte(archivo_inv, "inventario"),
                "archivo_ventas": archivo_ventas,
                "archivo_ventas_norm": normalizar_nombre_archivo(archivo_ventas),
                "raiz_ventas": extraer_raiz_reporte(archivo_ventas, "ventas"),
                "archivo_laboratorio": archivo_lab,
                "archivo_laboratorio_norm": normalizar_nombre_archivo(archivo_lab),
                "raiz_laboratorio": extraer_raiz_reporte(archivo_lab, "laboratorio"),
                "raw_payload": json.dumps(payload, ensure_ascii=False),
            }
        )

    if omitidos_sin_id:
        LOGGER.warning("Filas omitidas sin _id: %s", omitidos_sin_id)
    if advertencias_sin_planta:
        LOGGER.warning("Filas con archivo pero sin planta resuelta: %s", advertencias_sin_planta)
    if advertencias_sin_end_at:
        LOGGER.warning("Filas con END fecha/hora no parseable: %s", advertencias_sin_end_at)
    if diferencias_periodo:
        LOGGER.warning(
            "%s filas tienen fechas de otro mes; se conserva PERIODO REPORTE "
            "del histórico.",
            diferencias_periodo,
        )

    return registros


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


def asegurar_esquema_kobo_historico(conn) -> None:
    sentencias = [
        """
        ALTER TABLE reportes_usp.kobo_historico
            ADD COLUMN IF NOT EXISTS archivo_volumen_acopio text,
            ADD COLUMN IF NOT EXISTS archivo_volumen_acopio_norm text,
            ADD COLUMN IF NOT EXISTS raiz_volumen_acopio text,
            ADD COLUMN IF NOT EXISTS archivo_inventario text,
            ADD COLUMN IF NOT EXISTS archivo_inventario_norm text,
            ADD COLUMN IF NOT EXISTS raiz_inventario text,
            ADD COLUMN IF NOT EXISTS archivo_ventas text,
            ADD COLUMN IF NOT EXISTS archivo_ventas_norm text,
            ADD COLUMN IF NOT EXISTS raiz_ventas text
        """,
        """
        CREATE INDEX IF NOT EXISTS ix_kobo_hist_vol_archivo
            ON reportes_usp.kobo_historico (archivo_volumen_acopio_norm)
        """,
        """
        CREATE INDEX IF NOT EXISTS ix_kobo_hist_vol_raiz_end
            ON reportes_usp.kobo_historico (raiz_volumen_acopio, end_at DESC)
        """,
        """
        CREATE INDEX IF NOT EXISTS ix_kobo_hist_inv_archivo
            ON reportes_usp.kobo_historico (archivo_inventario_norm)
        """,
        """
        CREATE INDEX IF NOT EXISTS ix_kobo_hist_inv_raiz_end
            ON reportes_usp.kobo_historico (raiz_inventario, end_at DESC)
        """,
        """
        CREATE INDEX IF NOT EXISTS ix_kobo_hist_ventas_archivo
            ON reportes_usp.kobo_historico (archivo_ventas_norm)
        """,
        """
        CREATE INDEX IF NOT EXISTS ix_kobo_hist_ventas_raiz_end
            ON reportes_usp.kobo_historico (raiz_ventas, end_at DESC)
        """,
        """
        CREATE OR REPLACE VIEW reportes_usp.v_kobo_historico_con_planta AS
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
        SELECT
            kh.kobo_id,
            kh.kobo_uuid,
            kh.planta_id,
            kh.llave_archivos_anterior,
            kh.fecha_inicio,
            kh.fecha_finalizacion,
            kh.periodo_reporte,
            kh.cierre_reportes,
            kh.end_fecha,
            kh.end_hora,
            kh.end_at,
            kh.archivo_liquidacion,
            kh.archivo_liquidacion_norm,
            kh.raiz_liquidacion,
            kh.archivo_laboratorio,
            kh.archivo_laboratorio_norm,
            kh.raiz_laboratorio,
            kh.raw_payload,
            kh.creado_en,
            kh.actualizado_en,
            m.planta_id AS planta_id_resuelta,
            m.llave_archivo AS llave_archivo_resuelta,
            m.origen_llave,
            kh.archivo_volumen_acopio,
            kh.archivo_volumen_acopio_norm,
            kh.raiz_volumen_acopio,
            kh.archivo_inventario,
            kh.archivo_inventario_norm,
            kh.raiz_inventario,
            kh.archivo_ventas,
            kh.archivo_ventas_norm,
            kh.raiz_ventas
        FROM reportes_usp.kobo_historico kh
        LEFT JOIN LATERAL (
            SELECT
                l.planta_id,
                l.llave_archivo,
                l.origen_llave
            FROM llaves l
            WHERE COALESCE(
                kh.archivo_liquidacion,
                kh.archivo_laboratorio,
                kh.archivo_volumen_acopio,
                kh.archivo_ventas,
                kh.archivo_inventario
            ) ILIKE l.llave_archivo || '%%'
            ORDER BY length(l.llave_archivo) DESC
            LIMIT 1
        ) m ON true
        """,
        """
        CREATE OR REPLACE VIEW reportes_usp.v_kobo_volumen_acopio_vigente AS
        SELECT *
        FROM (
            SELECT
                kh.*,
                row_number() OVER (
                    PARTITION BY kh.raiz_volumen_acopio
                    ORDER BY kh.end_at DESC, kh.kobo_id DESC
                ) AS rn
            FROM reportes_usp.kobo_historico kh
            WHERE kh.archivo_volumen_acopio_norm IS NOT NULL
              AND kh.raiz_volumen_acopio IS NOT NULL
        ) t
        WHERE rn = 1
        """,
        """
        CREATE OR REPLACE VIEW reportes_usp.v_kobo_inventario_vigente AS
        SELECT *
        FROM (
            SELECT
                kh.*,
                row_number() OVER (
                    PARTITION BY kh.raiz_inventario
                    ORDER BY kh.end_at DESC, kh.kobo_id DESC
                ) AS rn
            FROM reportes_usp.kobo_historico kh
            WHERE kh.archivo_inventario_norm IS NOT NULL
              AND kh.raiz_inventario IS NOT NULL
        ) t
        WHERE rn = 1
        """,
        """
        CREATE OR REPLACE VIEW reportes_usp.v_kobo_ventas_vigente AS
        SELECT *
        FROM (
            SELECT
                kh.*,
                row_number() OVER (
                    PARTITION BY kh.raiz_ventas
                    ORDER BY kh.end_at DESC, kh.kobo_id DESC
                ) AS rn
            FROM reportes_usp.kobo_historico kh
            WHERE kh.archivo_ventas_norm IS NOT NULL
              AND kh.raiz_ventas IS NOT NULL
        ) t
        WHERE rn = 1
        """,
    ]

    with conn.cursor() as cur:
        for sentencia in sentencias:
            cur.execute(sentencia)


def sincronizar_periodos_liquidacion(cursor) -> tuple[int, int]:
    """
    Propaga el periodo oficial de Kobo a las tablas de liquidacion existentes.

    Esto corrige cargas anteriores en las que PERIODO REPORTE fue reemplazado
    por un mes calculado a partir de las fechas del archivo.
    """
    cursor.execute(
        """
        SELECT to_regclass('reportes_usp.liquidacion'),
               to_regclass('reportes_usp.liquidacion_comprobante')
        """
    )
    tabla_detalle, tabla_cabecera = cursor.fetchone()
    actualizados_detalle = 0
    actualizados_cabecera = 0

    if tabla_detalle is not None:
        cursor.execute(
            """
            UPDATE reportes_usp.liquidacion l
               SET periodo_reporte = v.periodo_reporte,
                   cierre_reportes = v.cierre_reportes,
                   end_fecha = v.end_fecha,
                   end_hora = v.end_hora
              FROM reportes_usp.v_kobo_liquidacion_vigente v
             WHERE l.raiz_reporte = v.raiz_liquidacion
               AND l.archivo_origen_norm = v.archivo_liquidacion_norm
               AND (
                    l.periodo_reporte IS DISTINCT FROM v.periodo_reporte
                 OR l.cierre_reportes IS DISTINCT FROM v.cierre_reportes
                 OR l.end_fecha IS DISTINCT FROM v.end_fecha
                 OR l.end_hora IS DISTINCT FROM v.end_hora
               )
            """
        )
        actualizados_detalle = cursor.rowcount

    if tabla_cabecera is not None:
        cursor.execute(
            """
            UPDATE reportes_usp.liquidacion_comprobante c
               SET periodo_reporte = v.periodo_reporte,
                   cierre_reportes = v.cierre_reportes,
                   actualizado_en = now()
              FROM reportes_usp.v_kobo_liquidacion_vigente v
             WHERE c.raiz_reporte = v.raiz_liquidacion
               AND c.archivo_origen_norm = v.archivo_liquidacion_norm
               AND (
                    c.periodo_reporte IS DISTINCT FROM v.periodo_reporte
                 OR c.cierre_reportes IS DISTINCT FROM v.cierre_reportes
               )
            """
        )
        actualizados_cabecera = cursor.rowcount

    return actualizados_detalle, actualizados_cabecera


def sincronizar_periodos_acopio(cursor) -> tuple[int, int]:
    """Propaga el PERIODO REPORTE oficial de Kobo a las tablas de acopio."""
    cursor.execute(
        """
        SELECT to_regclass('reportes_usp.acopio'),
               to_regclass('reportes_usp.acopio_archivo')
        """
    )
    tabla_detalle, tabla_cabecera = cursor.fetchone()
    actualizados_detalle = 0
    actualizados_cabecera = 0

    if tabla_detalle is not None:
        cursor.execute(
            """
            UPDATE reportes_usp.acopio a
               SET periodo_reporte = v.periodo_reporte,
                   anio_reporte = CASE
                       WHEN split_part(v.periodo_reporte, ' ', 2) ~ '^[0-9]{4}$'
                       THEN split_part(v.periodo_reporte, ' ', 2)::integer
                       ELSE a.anio_reporte
                   END,
                   mes_reporte = CASE
                       WHEN split_part(v.periodo_reporte, ' ', 1) <> ''
                       THEN split_part(v.periodo_reporte, ' ', 1)
                       ELSE a.mes_reporte
                   END,
                   actualizado_en = now()
              FROM reportes_usp.v_kobo_volumen_acopio_vigente v
             WHERE a.raiz_reporte = v.raiz_volumen_acopio
               AND a.archivo_origen_norm = v.archivo_volumen_acopio_norm
               AND a.periodo_reporte IS DISTINCT FROM v.periodo_reporte
            """
        )
        actualizados_detalle = cursor.rowcount

    if tabla_cabecera is not None:
        cursor.execute(
            """
            UPDATE reportes_usp.acopio_archivo a
               SET periodo_reporte = v.periodo_reporte,
                   anio_reporte = CASE
                       WHEN split_part(v.periodo_reporte, ' ', 2) ~ '^[0-9]{4}$'
                       THEN split_part(v.periodo_reporte, ' ', 2)::integer
                       ELSE a.anio_reporte
                   END,
                   mes_reporte = CASE
                       WHEN split_part(v.periodo_reporte, ' ', 1) <> ''
                       THEN split_part(v.periodo_reporte, ' ', 1)
                       ELSE a.mes_reporte
                   END,
                   actualizado_en = now()
              FROM reportes_usp.v_kobo_volumen_acopio_vigente v
             WHERE a.raiz_reporte = v.raiz_volumen_acopio
               AND a.archivo_origen_norm = v.archivo_volumen_acopio_norm
               AND a.periodo_reporte IS DISTINCT FROM v.periodo_reporte
            """
        )
        actualizados_cabecera = cursor.rowcount

    return actualizados_detalle, actualizados_cabecera


def upsert_kobo_historico(registros: list[dict[str, Any]]) -> None:
    sql = """
        INSERT INTO reportes_usp.kobo_historico (
            kobo_id,
            kobo_uuid,
            planta_id,
            llave_archivos_anterior,
            fecha_inicio,
            fecha_finalizacion,
            periodo_reporte,
            cierre_reportes,
            end_fecha,
            end_hora,
            end_at,
            archivo_volumen_acopio,
            archivo_volumen_acopio_norm,
            raiz_volumen_acopio,
            archivo_liquidacion,
            archivo_liquidacion_norm,
            raiz_liquidacion,
            archivo_inventario,
            archivo_inventario_norm,
            raiz_inventario,
            archivo_ventas,
            archivo_ventas_norm,
            raiz_ventas,
            archivo_laboratorio,
            archivo_laboratorio_norm,
            raiz_laboratorio,
            raw_payload,
            actualizado_en
        )
        VALUES (
            %(kobo_id)s,
            %(kobo_uuid)s,
            %(planta_id)s,
            %(llave_archivos_anterior)s,
            %(fecha_inicio)s,
            %(fecha_finalizacion)s,
            %(periodo_reporte)s,
            %(cierre_reportes)s,
            %(end_fecha)s,
            %(end_hora)s,
            %(end_at)s,
            %(archivo_volumen_acopio)s,
            %(archivo_volumen_acopio_norm)s,
            %(raiz_volumen_acopio)s,
            %(archivo_liquidacion)s,
            %(archivo_liquidacion_norm)s,
            %(raiz_liquidacion)s,
            %(archivo_inventario)s,
            %(archivo_inventario_norm)s,
            %(raiz_inventario)s,
            %(archivo_ventas)s,
            %(archivo_ventas_norm)s,
            %(raiz_ventas)s,
            %(archivo_laboratorio)s,
            %(archivo_laboratorio_norm)s,
            %(raiz_laboratorio)s,
            %(raw_payload)s::jsonb,
            now()
        )
        ON CONFLICT (kobo_id)
        DO UPDATE SET
            kobo_uuid = EXCLUDED.kobo_uuid,
            planta_id = EXCLUDED.planta_id,
            llave_archivos_anterior = EXCLUDED.llave_archivos_anterior,
            fecha_inicio = EXCLUDED.fecha_inicio,
            fecha_finalizacion = EXCLUDED.fecha_finalizacion,
            periodo_reporte = EXCLUDED.periodo_reporte,
            cierre_reportes = EXCLUDED.cierre_reportes,
            end_fecha = EXCLUDED.end_fecha,
            end_hora = EXCLUDED.end_hora,
            end_at = EXCLUDED.end_at,
            archivo_volumen_acopio = EXCLUDED.archivo_volumen_acopio,
            archivo_volumen_acopio_norm = EXCLUDED.archivo_volumen_acopio_norm,
            raiz_volumen_acopio = EXCLUDED.raiz_volumen_acopio,
            archivo_liquidacion = EXCLUDED.archivo_liquidacion,
            archivo_liquidacion_norm = EXCLUDED.archivo_liquidacion_norm,
            raiz_liquidacion = EXCLUDED.raiz_liquidacion,
            archivo_inventario = EXCLUDED.archivo_inventario,
            archivo_inventario_norm = EXCLUDED.archivo_inventario_norm,
            raiz_inventario = EXCLUDED.raiz_inventario,
            archivo_ventas = EXCLUDED.archivo_ventas,
            archivo_ventas_norm = EXCLUDED.archivo_ventas_norm,
            raiz_ventas = EXCLUDED.raiz_ventas,
            archivo_laboratorio = EXCLUDED.archivo_laboratorio,
            archivo_laboratorio_norm = EXCLUDED.archivo_laboratorio_norm,
            raiz_laboratorio = EXCLUDED.raiz_laboratorio,
            raw_payload = EXCLUDED.raw_payload,
            actualizado_en = now()
    """

    with conectar() as conn:
        asegurar_esquema_kobo_historico(conn)
        with conn.cursor() as cur:
            execute_batch(cur, sql, registros, page_size=1000)
            actualizados_detalle, actualizados_cabecera = (
                sincronizar_periodos_liquidacion(cur)
            )
            actualizados_acopio, actualizados_archivo_acopio = (
                sincronizar_periodos_acopio(cur)
            )
        conn.commit()
    LOGGER.info(
        "Periodos sincronizados desde Kobo: %s detalles, %s comprobantes.",
        actualizados_detalle,
        actualizados_cabecera,
    )
    LOGGER.info(
        "Periodos de acopio sincronizados desde Kobo: %s detalles, %s archivos.",
        actualizados_acopio,
        actualizados_archivo_acopio,
    )


def main() -> int:
    configurar_logging()
    parser = argparse.ArgumentParser(
        description="Carga/actualiza reportes_usp.kobo_historico desde el Excel historico de Kobo."
    )
    parser.add_argument(
        "--excel",
        default=r"E:\MINISTERIO 2026\FEBRERO\NORMALIZACION USPL\CODIGO\normalizacion_acopio_min\config\REGISTRO HISTORICO DE REPORTES.xlsm",
        help="Ruta del archivo REGISTRO HISTORICO DE REPORTES.xlsm",
    )
    parser.add_argument("--sheet", default=HOJA_HISTORICO)
    args = parser.parse_args()

    ruta_excel = Path(args.excel)
    if not ruta_excel.exists():
        raise FileNotFoundError(f"No existe el archivo: {ruta_excel}")

    LOGGER.info("Leyendo historico: %s", ruta_excel)
    df = pd.read_excel(ruta_excel, sheet_name=args.sheet, dtype=object, engine="openpyxl")
    validar_columnas(df)
    LOGGER.info("Filas leidas desde Excel: %s", len(df))

    with conectar() as conn:
        with conn.cursor() as cur:
            llaves = cargar_llaves_planta(cur)
    LOGGER.info("Llaves de planta cargadas: %s", len(llaves))

    registros = preparar_registros(df, llaves)
    LOGGER.info("Registros preparados para upsert: %s", len(registros))

    if registros:
        upsert_kobo_historico(registros)

    LOGGER.info("Carga finalizada correctamente.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
