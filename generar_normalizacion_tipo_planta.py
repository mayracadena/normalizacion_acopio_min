#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Genera el Excel de normalización de proveedores (NormalizarTipoPlanta)
a partir de la hoja BD_PLANTAS de la base de plantas USP.

Columnas de salida:
  - NIT
  - NIT COMPLETO (NIT + CÓDIGO DE VERIFICACIÓN)
  - NOMBRE DE EMPRESA
  - TIPO DE PLANTA
  - ESTADO DE LA PLANTA (consolidado cuando el NIT se repite)
"""

import argparse
from pathlib import Path
from tkinter import Tk, filedialog

import pandas as pd

CARPETA = Path(__file__).resolve().parent
CARPETA_CONFIG = CARPETA / "config"
ARCHIVO_BASE = CARPETA / "BASE DE PLANTAS USP V6.xlsx"
HOJA_ORIGEN = "BD_PLANTAS"
ARCHIVO_SALIDA = CARPETA_CONFIG / "normalización de proveedores (NormalizarTipoPlanta) julio 2026.xlsx"
HOJA_SALIDA = "Hoja2"

COLUMNAS_SALIDA = [
    "NIT",
    "NIT COMPLETO",
    "NOMBRE DE EMPRESA",
    "TIPO DE PLANTA",
    "ESTADO DE LA PLANTA",
]


def limpiar_valor(valor) -> str:
    if pd.isna(valor):
        return ""
    texto = str(valor).strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    return texto


def a_numero_si_posible(valor: str):
    if not valor or not valor.isdigit():
        return valor
    return int(valor)


def es_estado_activa(estado: str) -> bool:
    estado = estado.lower().strip()
    return estado == "activa"


def es_estado_inactiva(estado: str) -> bool:
    return "inactiva" in estado.lower()


def es_estado_sin_registro(estado: str) -> bool:
    estado = estado.lower().strip()
    return (
        "no registrada" in estado
        or "sin registro" in estado
        or "sin dato" in estado
    )


def consolidar_estado_planta(estados) -> str:
    valores = [limpiar_valor(e) for e in estados if limpiar_valor(e)]
    if not valores:
        return ""

    if any(es_estado_activa(estado) for estado in valores):
        return "Activa"
    if any(es_estado_inactiva(estado) for estado in valores):
        return "Inactiva"
    if any(es_estado_sin_registro(estado) for estado in valores):
        return "No registrada"

    return valores[0]


def generar_normalizacion(
    archivo_base: Path = ARCHIVO_BASE,
    archivo_salida: Path = ARCHIVO_SALIDA,
) -> pd.DataFrame:
    df = pd.read_excel(archivo_base, sheet_name=HOJA_ORIGEN)

    columnas_requeridas = [
        "NIT",
        "CÓDIGO DE VERIFICACIÓN",
        "NOMBRE DE EMPRESA",
        "TIPO DE PLANTA",
        "ESTADO DE LA PLANTA",
    ]
    faltantes = [c for c in columnas_requeridas if c not in df.columns]
    if faltantes:
        raise ValueError(f"Faltan columnas en {HOJA_ORIGEN}: {faltantes}")

    trabajo = df.copy()
    trabajo["NIT_KEY"] = trabajo["NIT"].apply(limpiar_valor)
    trabajo["NIT_COMPLETO_TXT"] = trabajo["NIT_KEY"] + trabajo[
        "CÓDIGO DE VERIFICACIÓN"
    ].apply(limpiar_valor)

    trabajo = trabajo[trabajo["NIT_KEY"] != ""].copy()

    estados_por_nit = (
        trabajo.groupby("NIT_KEY", sort=False)["ESTADO DE LA PLANTA"]
        .apply(consolidar_estado_planta)
        .to_dict()
    )

    resultado = trabajo.drop_duplicates(subset=["NIT_KEY"], keep="first").copy()
    resultado["NIT COMPLETO"] = resultado["NIT_COMPLETO_TXT"].apply(a_numero_si_posible)
    resultado["NIT"] = resultado["NIT_KEY"].apply(a_numero_si_posible)
    resultado["ESTADO DE LA PLANTA"] = resultado["NIT_KEY"].map(estados_por_nit)

    salida = resultado[COLUMNAS_SALIDA].copy()

    archivo_salida = Path(archivo_salida)
    archivo_salida.parent.mkdir(parents=True, exist_ok=True)

    # El modo "w" crea el archivo o reemplaza por completo uno existente.
    with pd.ExcelWriter(archivo_salida, engine="openpyxl", mode="w") as writer:
        salida.to_excel(writer, sheet_name=HOJA_SALIDA, index=False)

    return salida


def seleccionar_archivo_base() -> Path:
    root = Tk()
    root.withdraw()
    root.update()
    ruta = filedialog.askopenfilename(
        title="Seleccionar base de plantas USP",
        initialdir=str(CARPETA),
        filetypes=[
            ("Archivos Excel", "*.xlsx *.xlsm *.xls"),
            ("Todos los archivos", "*.*"),
        ],
    )
    root.destroy()

    if not ruta:
        raise FileNotFoundError("No se seleccionó ningún archivo base.")
    return Path(ruta)


def resolver_archivo_base(ruta_argumento: str | None, seleccionar_base: bool) -> Path:
    if ruta_argumento:
        archivo_base = Path(ruta_argumento).expanduser()
        if not archivo_base.exists():
            raise FileNotFoundError(f"No se encontró el archivo base: {archivo_base}")
        return archivo_base

    if seleccionar_base or not ARCHIVO_BASE.exists():
        return seleccionar_archivo_base()

    return ARCHIVO_BASE


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Genera la normalización de proveedores por tipo de planta."
    )
    parser.add_argument(
        "--base",
        help="Ruta del archivo base de plantas USP. Si se omite y no existe la base predeterminada, se abre un selector.",
    )
    parser.add_argument(
        "--salida",
        default=str(ARCHIVO_SALIDA),
        help=f"Ruta del Excel de salida. Por defecto: {ARCHIVO_SALIDA}",
    )
    parser.add_argument(
        "--seleccionar-base",
        action="store_true",
        help="Abre el selector de archivo aunque exista la base predeterminada.",
    )
    return parser.parse_args()


def main():
    args = parse_args()
    archivo_base = resolver_archivo_base(args.base, args.seleccionar_base)
    archivo_salida = Path(args.salida).expanduser()

    filas_origen = len(pd.read_excel(archivo_base, sheet_name=HOJA_ORIGEN))
    salida = generar_normalizacion(archivo_base=archivo_base, archivo_salida=archivo_salida)

    print(f"Archivo base: {archivo_base}")
    print(f"Archivo generado: {archivo_salida}")
    print(f"Registros únicos por NIT: {len(salida)}")
    print(f"Filas consolidadas del origen: {filas_origen - len(salida)}")
    print("Distribución de estado:")
    print(salida["ESTADO DE LA PLANTA"].value_counts(dropna=False).to_string())


if __name__ == "__main__":
    main()
