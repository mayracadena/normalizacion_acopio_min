from __future__ import annotations

import argparse
import json
import logging
import os
import re
import threading
import tkinter as tk
import unicodedata
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

import pandas as pd
import psycopg2
from dotenv import load_dotenv
from psycopg2.extras import execute_values


LOGGER = logging.getLogger("cargar_fedegan")
ENV_PATH = Path(__file__).with_name(".env")
load_dotenv(ENV_PATH)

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
    "setiembre": 9,
    "octubre": 10,
    "noviembre": 11,
    "diciembre": 12,
}

NOMBRES_MESES = {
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

COLUMNAS_BASE = {
    "nit": "nit",
    "nombre": "nombre",
    "departamento": "departamento",
    "municipio": "municipio",
    "telefono": "telefono",
    "contacto": "contacto",
    "email": "email",
    "ano": "anio",
    "anio": "anio",
    "año": "anio",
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


def normalizar_columna(valor: Any) -> str:
    nombre = texto(valor).lower()
    nombre = unicodedata.normalize("NFKD", nombre)
    nombre = "".join(c for c in nombre if not unicodedata.combining(c))
    nombre = re.sub(r"\s+", "_", nombre)
    nombre = re.sub(r"[^a-z0-9_]+", "", nombre)
    return nombre.strip("_")


def normalizar_nit(valor: Any) -> tuple[str | None, str | None]:
    nit_original = texto(valor)
    if not nit_original:
        return None, None

    nit_norm = re.sub(r"[^0-9]", "", nit_original)
    if not nit_norm:
        return None, None

    match = re.match(r"^\s*([0-9]+)\s*[-]\s*[0-9a-zA-Z]\s*$", nit_original)
    nit_base = match.group(1) if match else nit_norm
    return nit_norm, nit_base


def parse_entero(valor: Any) -> int | None:
    if valor is None or pd.isna(valor):
        return None
    numero = pd.to_numeric(valor, errors="coerce")
    if pd.isna(numero):
        return None
    return int(numero)


def parse_numero(valor: Any) -> float | None:
    if valor is None or pd.isna(valor):
        return None
    if isinstance(valor, str):
        limpio = valor.strip()
        if not limpio or limpio.upper() in {"NAN", "(EN BLANCO)"}:
            return None
        if "," in limpio:
            limpio = limpio.replace(".", "").replace(",", ".")
        valor = limpio

    numero = pd.to_numeric(valor, errors="coerce")
    if pd.isna(numero):
        return None
    return float(numero)


def serializar_json(valor: Any) -> Any:
    if valor is None or pd.isna(valor):
        return None
    if isinstance(valor, (pd.Timestamp, datetime, date, time)):
        return valor.isoformat()
    if isinstance(valor, Decimal):
        return float(valor)
    return str(valor)


def obtener_hojas_excel(ruta_excel: Path) -> list[str]:
    libro = pd.ExcelFile(ruta_excel, engine="openpyxl")
    return list(libro.sheet_names)


def asegurar_esquema_observatorio(conn) -> None:
    sentencias = [
        "CREATE SCHEMA IF NOT EXISTS observatorio",
        """
        CREATE TABLE IF NOT EXISTS observatorio.fedegan_acopio_mensual (
            id bigserial PRIMARY KEY,
            nit text NOT NULL,
            nit_norm text NOT NULL,
            nit_base text NOT NULL,
            nombre text,
            departamento text,
            municipio text,
            telefono text,
            contacto text,
            email text,
            anio integer NOT NULL,
            mes_num integer NOT NULL CHECK (mes_num BETWEEN 1 AND 12),
            mes text NOT NULL,
            litros numeric,
            archivo_origen text NOT NULL,
            hoja_origen text NOT NULL,
            fila_excel integer,
            raw_data jsonb NOT NULL DEFAULT '{}'::jsonb,
            creado_en timestamptz NOT NULL DEFAULT now(),
            actualizado_en timestamptz NOT NULL DEFAULT now(),
            CONSTRAINT uq_fedegan_acopio_mes UNIQUE (nit_base, anio, mes_num)
        )
        """,
        """
        CREATE INDEX IF NOT EXISTS ix_fedegan_acopio_nit_norm
            ON observatorio.fedegan_acopio_mensual (nit_norm)
        """,
        """
        CREATE INDEX IF NOT EXISTS ix_fedegan_acopio_periodo
            ON observatorio.fedegan_acopio_mensual (anio, mes_num)
        """,
        """
        CREATE OR REPLACE VIEW observatorio.v_comparacion_fedegan_liquidacion AS
        WITH liquidacion_mes AS (
            SELECT
                regexp_replace(coalesce(nit_proveedor, ''), '[^0-9]', '', 'g') AS nit_digits,
                EXTRACT(YEAR FROM fecha_base)::integer AS anio,
                EXTRACT(MONTH FROM fecha_base)::integer AS mes_num,
                sum(litros_comprados) AS litros_liquidacion,
                count(*) AS registros_liquidacion
            FROM (
                SELECT
                    nit_proveedor,
                    litros_comprados,
                    CASE
                        WHEN fecha_inicio_val IS NOT NULL
                         AND fecha_fin_val IS NOT NULL
                         AND EXTRACT(DAY FROM fecha_inicio_val) >= EXTRACT(DAY FROM fecha_fin_val)
                            THEN fecha_inicio_val
                        ELSE fecha_fin_val
                    END AS fecha_base
                FROM reportes_usp.liquidacion
                WHERE nit_proveedor IS NOT NULL
                  AND btrim(nit_proveedor) <> ''
            ) l
            WHERE fecha_base IS NOT NULL
              AND litros_comprados IS NOT NULL
              AND regexp_replace(coalesce(nit_proveedor, ''), '[^0-9]', '', 'g') <> ''
            GROUP BY 1, 2, 3
        )
        SELECT
            f.id AS fedegan_id,
            f.nit,
            f.nit_norm,
            f.nit_base,
            f.nombre,
            f.departamento,
            f.municipio,
            f.anio,
            f.mes_num,
            f.mes,
            f.litros AS litros_fedegan,
            liq.litros_liquidacion,
            f.litros - liq.litros_liquidacion AS diferencia_litros,
            liq.registros_liquidacion,
            liq.nits_liquidacion,
            CASE
                WHEN liq.litros_liquidacion IS NULL THEN 'sin_liquidacion'
                WHEN f.litros IS NULL THEN 'sin_fedegan'
                WHEN abs(f.litros - liq.litros_liquidacion) < 0.01 THEN 'igual'
                WHEN f.litros > liq.litros_liquidacion THEN 'fedegan_mayor'
                ELSE 'liquidacion_mayor'
            END AS estado_comparacion,
            f.archivo_origen,
            f.hoja_origen,
            f.fila_excel,
            f.creado_en
        FROM observatorio.fedegan_acopio_mensual f
        LEFT JOIN LATERAL (
            SELECT
                sum(l.litros_liquidacion) AS litros_liquidacion,
                sum(l.registros_liquidacion) AS registros_liquidacion,
                string_agg(DISTINCT l.nit_digits, ', ' ORDER BY l.nit_digits) AS nits_liquidacion
            FROM liquidacion_mes l
            WHERE l.anio = f.anio
              AND l.mes_num = f.mes_num
              AND (
                    l.nit_digits = f.nit_norm
                 OR l.nit_digits = f.nit_base
                 OR (
                        length(l.nit_digits) = 10
                    AND left(l.nit_digits, length(l.nit_digits) - 1) = f.nit_base
                    )
              )
        ) liq ON true
        """,
    ]

    with conn.cursor() as cur:
        for sentencia in sentencias:
            cur.execute(sentencia)


def validar_columnas(df: pd.DataFrame, hoja: str) -> dict[str, str]:
    columnas_normalizadas = {normalizar_columna(col): str(col) for col in df.columns}
    faltantes = [
        requerida
        for requerida in ("nit", "nombre", "departamento", "municipio", "anio")
        if requerida not in columnas_normalizadas and requerida != "anio"
    ]
    if "anio" not in columnas_normalizadas and "ano" not in columnas_normalizadas:
        faltantes.append("anio/año")

    meses_presentes = [
        col_norm for col_norm in columnas_normalizadas if col_norm in MESES
    ]
    if not meses_presentes:
        faltantes.append("alguna columna de mes")

    if faltantes:
        raise ValueError(
            f"Faltan columnas obligatorias en la hoja '{hoja}': "
            + ", ".join(faltantes)
        )

    return columnas_normalizadas


def preparar_dataframe(df_raw: pd.DataFrame, ruta_excel: Path, hoja: str) -> pd.DataFrame:
    columnas_normalizadas = validar_columnas(df_raw, hoja)
    columnas_renombradas: dict[str, str] = {}
    for col_norm, col_original in columnas_normalizadas.items():
        if col_norm in COLUMNAS_BASE:
            columnas_renombradas[col_original] = COLUMNAS_BASE[col_norm]
        elif col_norm in MESES:
            columnas_renombradas[col_original] = col_norm

    df = df_raw.rename(columns=columnas_renombradas).copy()
    meses = [col for col in df.columns if col in MESES]
    columnas_id = [
        col
        for col in [
            "nit",
            "nombre",
            "departamento",
            "municipio",
            "telefono",
            "contacto",
            "email",
            "anio",
        ]
        if col in df.columns
    ]

    registros: list[dict[str, Any]] = []
    for indice, fila in df.iterrows():
        nit = none_si_vacio(fila.get("nit"))
        nit_norm, nit_base = normalizar_nit(nit)
        anio = parse_entero(fila.get("anio"))
        if not nit or not nit_norm or not nit_base or anio is None:
            continue

        raw_data = {
            str(col): serializar_json(fila.get(col))
            for col in df_raw.columns
        }

        for mes_col in meses:
            litros = parse_numero(fila.get(mes_col))
            if litros is None:
                continue

            registros.append(
                {
                    "nit": nit,
                    "nit_norm": nit_norm,
                    "nit_base": nit_base,
                    "nombre": none_si_vacio(fila.get("nombre")),
                    "departamento": none_si_vacio(fila.get("departamento")),
                    "municipio": none_si_vacio(fila.get("municipio")),
                    "telefono": none_si_vacio(fila.get("telefono")),
                    "contacto": none_si_vacio(fila.get("contacto")),
                    "email": none_si_vacio(fila.get("email")),
                    "anio": anio,
                    "mes_num": MESES[mes_col],
                    "mes": NOMBRES_MESES[MESES[mes_col]],
                    "litros": litros,
                    "archivo_origen": str(ruta_excel),
                    "hoja_origen": hoja,
                    "fila_excel": int(indice) + 2,
                    "raw_data": json.dumps(raw_data, ensure_ascii=False),
                }
            )

    if not registros:
        return pd.DataFrame()

    mensual = pd.DataFrame(registros)
    antes = len(mensual)
    mensual = mensual.drop_duplicates(["nit_base", "anio", "mes_num"], keep="last")
    mensual.attrs["duplicados_lote"] = antes - len(mensual)
    LOGGER.info("Duplicados en lote eliminados: %s", mensual.attrs["duplicados_lote"])
    return mensual


def construir_registros(df: pd.DataFrame) -> list[tuple[Any, ...]]:
    columnas = [
        "nit",
        "nit_norm",
        "nit_base",
        "nombre",
        "departamento",
        "municipio",
        "telefono",
        "contacto",
        "email",
        "anio",
        "mes_num",
        "mes",
        "litros",
        "archivo_origen",
        "hoja_origen",
        "fila_excel",
        "raw_data",
    ]
    return [tuple(fila[col] for col in columnas) for _, fila in df.iterrows()]


def cargar_fedegan(
    ruta_excel: Path,
    sheet_name: str | int | None = None,
    dry_run: bool = False,
) -> dict[str, int]:
    stats = {
        "filas_excel": 0,
        "mensuales_preparadas": 0,
        "insertadas": 0,
        "omitidas_existentes": 0,
        "duplicados_lote": 0,
    }

    LOGGER.info("Leyendo archivo Fedegan: %s", ruta_excel)
    hoja = sheet_name if sheet_name is not None else 0
    df_raw = pd.read_excel(ruta_excel, sheet_name=hoja, dtype=object, engine="openpyxl")
    if isinstance(df_raw, dict):
        first_sheet = next(iter(df_raw))
        LOGGER.info("Usando primera hoja del libro: %s", first_sheet)
        hoja_nombre = str(first_sheet)
        df_raw = df_raw[first_sheet]
    else:
        hoja_nombre = str(sheet_name) if sheet_name is not None else obtener_hojas_excel(ruta_excel)[0]

    stats["filas_excel"] = len(df_raw)
    df_mensual = preparar_dataframe(df_raw, ruta_excel, hoja_nombre)
    stats["mensuales_preparadas"] = len(df_mensual)
    stats["duplicados_lote"] = int(df_mensual.attrs.get("duplicados_lote", 0))

    if df_mensual.empty:
        LOGGER.warning("No hay registros mensuales validos para cargar.")
        return stats

    registros = construir_registros(df_mensual)
    if dry_run:
        LOGGER.info("DRY RUN activo: no se escriben cambios en la base.")
        return stats

    with conectar() as conn:
        asegurar_esquema_observatorio(conn)
        with conn.cursor() as cur:
            insertados = execute_values(
                cur,
                """
                INSERT INTO observatorio.fedegan_acopio_mensual (
                    nit,
                    nit_norm,
                    nit_base,
                    nombre,
                    departamento,
                    municipio,
                    telefono,
                    contacto,
                    email,
                    anio,
                    mes_num,
                    mes,
                    litros,
                    archivo_origen,
                    hoja_origen,
                    fila_excel,
                    raw_data
                )
                VALUES %s
                ON CONFLICT (nit_base, anio, mes_num) DO NOTHING
                RETURNING id
                """,
                registros,
                page_size=2000,
                fetch=True,
            )

            stats["insertadas"] = len(insertados)
            stats["omitidas_existentes"] = len(registros) - stats["insertadas"]

            cur.execute(
                """
                INSERT INTO reportes_usp.etl_carga_log (
                    dominio,
                    archivo_procesado,
                    raiz_reporte,
                    filas_leidas,
                    filas_insertadas,
                    filas_eliminadas,
                    filas_rechazadas,
                    estado,
                    mensaje,
                    finalizado_en
                )
                VALUES (
                    'FEDEGAN',
                    %s,
                    %s,
                    %s,
                    %s,
                    0,
                    %s,
                    'OK',
                    %s,
                    now()
                )
                """,
                (
                    str(ruta_excel),
                    hoja_nombre,
                    stats["filas_excel"],
                    stats["insertadas"],
                    stats["omitidas_existentes"],
                    (
                        "Registros mensuales preparados: "
                        f"{stats['mensuales_preparadas']}"
                    ),
                ),
            )

        conn.commit()

    LOGGER.info("Carga Fedegan finalizada correctamente.")
    return stats


class AplicacionCargaFedeganGUI:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Carga Fedegan - Acopio Leche")
        self.root.geometry("660x360")
        self.ruta_archivo: str | None = None
        self.hojas: list[str] = []

        frame = ttk.Frame(root, padding="20")
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            frame,
            text="Carga de informacion Fedegan",
            font=("Arial", 14, "bold"),
        ).pack(pady=10)
        ttk.Label(
            frame,
            text="Seleccione el archivo Excel y la hoja a cargar en observatorio",
            font=("Arial", 10),
        ).pack(pady=5)

        self.lbl_archivo = ttk.Label(
            frame,
            text="Ningun archivo seleccionado",
            foreground="gray",
        )
        self.lbl_archivo.pack(pady=8)

        ttk.Button(
            frame,
            text="1. Seleccionar Archivo Excel",
            command=self.seleccionar_archivo,
        ).pack(pady=5)

        hoja_frame = ttk.Frame(frame)
        hoja_frame.pack(pady=8, fill=tk.X)
        ttk.Label(hoja_frame, text="Hoja:").pack(side=tk.LEFT, padx=(80, 8))
        self.combo_hojas = ttk.Combobox(
            hoja_frame,
            state="disabled",
            width=38,
            values=[],
        )
        self.combo_hojas.pack(side=tk.LEFT)

        self.btn_cargar = ttk.Button(
            frame,
            text="2. Iniciar Carga a BD",
            command=self.iniciar_carga,
            state=tk.DISABLED,
        )
        self.btn_cargar.pack(pady=15)

        self.progress = ttk.Progressbar(frame, mode="indeterminate", length=420)

    def seleccionar_archivo(self) -> None:
        ruta = filedialog.askopenfilename(
            filetypes=[("Archivos Excel", "*.xlsx *.xls"), ("Todos", "*.*")]
        )
        if not ruta:
            return

        try:
            hojas = obtener_hojas_excel(Path(ruta))
        except Exception as exc:
            messagebox.showerror("Error", f"No se pudieron leer las hojas:\n\n{exc}")
            return

        self.ruta_archivo = ruta
        self.hojas = hojas
        self.lbl_archivo.config(text=f"Archivo: {Path(ruta).name}", foreground="black")
        self.combo_hojas.config(state="readonly", values=hojas)
        if hojas:
            self.combo_hojas.current(0)
            self.btn_cargar.config(state=tk.NORMAL)

    def iniciar_carga(self) -> None:
        self.btn_cargar.config(state=tk.DISABLED)
        self.progress.pack(pady=10)
        self.progress.start(15)
        thread = threading.Thread(target=self.proceso_carga, daemon=True)
        thread.start()

    def proceso_carga(self) -> None:
        try:
            if not self.ruta_archivo:
                raise RuntimeError("No hay archivo seleccionado.")
            hoja = self.combo_hojas.get()
            if not hoja:
                raise RuntimeError("No hay hoja seleccionada.")
            stats = cargar_fedegan(Path(self.ruta_archivo), sheet_name=hoja)
            self.root.after(0, self.carga_exitosa, stats)
        except Exception as exc:
            self.root.after(0, self.carga_fallida, str(exc))

    def carga_exitosa(self, stats: dict[str, int]) -> None:
        self.progress.stop()
        self.progress.pack_forget()
        self.btn_cargar.config(state=tk.NORMAL)
        mensaje = (
            "Proceso completado exitosamente.\n\n"
            f"Filas leidas en Excel: {stats['filas_excel']}\n"
            f"Registros mensuales preparados: {stats['mensuales_preparadas']}\n"
            f"Nuevos registros incorporados: {stats['insertadas']}\n"
            f"Omitidos porque ya existian: {stats['omitidas_existentes']}"
        )
        messagebox.showinfo("Resumen de Carga", mensaje)

    def carga_fallida(self, error: str) -> None:
        self.progress.stop()
        self.progress.pack_forget()
        self.btn_cargar.config(state=tk.NORMAL)
        messagebox.showerror("Error de Procesamiento", f"Ocurrio un error:\n\n{error}")


def main() -> int:
    configurar_logging()
    parser = argparse.ArgumentParser(
        description="Carga informacion mensual de Fedegan en observatorio."
    )
    parser.add_argument("--excel", help="Ruta del archivo Excel de Fedegan.")
    parser.add_argument("--sheet", help="Hoja del libro a cargar.")
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Lee y valida el archivo sin escribir en la base.",
    )
    args = parser.parse_args()

    if args.excel:
        stats = cargar_fedegan(Path(args.excel), sheet_name=args.sheet, dry_run=args.dry_run)
        print(json.dumps(stats, ensure_ascii=False, indent=2))
        return 0

    root = tk.Tk()
    AplicacionCargaFedeganGUI(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
