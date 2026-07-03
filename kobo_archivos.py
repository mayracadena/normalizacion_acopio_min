from __future__ import annotations

import re
import unicodedata
from typing import Any

import pandas as pd


TIPOS_REPORTE = {
    "volumen_acopio": {
        "codigo": "VOL",
        "tokens": (
            "VOL",
            "VOLUMEN ACOPIO",
            "VOLUMEN DE ACOPIO",
            "VOLUMEN DE ACOPIO TOTAL",
        ),
    },
    "liquidacion": {
        "codigo": "LIQUID",
        "tokens": (
            "LIQUID",
            "LIQUIDACION",
        ),
    },
    "inventario": {
        "codigo": "INVENTARIOS",
        "tokens": (
            "INVENTARIO",
            "INVENTARIOS",
        ),
    },
    "ventas": {
        "codigo": "VENTAS LACTEOS",
        "tokens": (
            "VENTAS",
            "VENTAS LACTEOS",
            "VENTAS PRODUCTOS LACTEOS",
            "VENTAS DE PRODUCTOS LACTEOS",
        ),
    },
    "laboratorio": {
        "codigo": "RESLAB",
        "tokens": (
            "RESLAB",
            "RESULTADOS LABORATORIO",
        ),
    },
}


def texto(valor: Any) -> str:
    if valor is None or pd.isna(valor):
        return ""
    return str(valor).strip()


def limpiar_nombre_archivo(valor: Any) -> str | None:
    nombre = texto(valor).replace("\\", "/")
    if not nombre:
        return None
    return nombre.rsplit("/", 1)[-1].strip()


def normalizar_nombre_archivo(valor: Any) -> str | None:
    nombre = limpiar_nombre_archivo(valor)
    return nombre.casefold() if nombre else None


def normalizar_para_raiz(valor: str) -> str:
    sin_tildes = "".join(
        caracter
        for caracter in unicodedata.normalize("NFKD", valor)
        if not unicodedata.combining(caracter)
    )
    normalizado = re.sub(r"[_\s]+", " ", sin_tildes)
    return normalizado.strip()


def _token_regex(token: str) -> str:
    partes = [re.escape(parte) for parte in normalizar_para_raiz(token).split()]
    return r"[\s_]+".join(partes)


def _compilar_patron(tokens: tuple[str, ...]) -> re.Pattern[str]:
    alternativas = sorted((_token_regex(token) for token in tokens), key=len, reverse=True)
    return re.compile(
        rf"^(?P<prefix>.+?)-(?P<tipo>{'|'.join(alternativas)})-"
        r"(?P<inicio>\d{4}-\d{2}-\d{2})-(?P<fin>\d{4}-\d{2}-\d{2})",
        re.IGNORECASE,
    )


PATRONES_RAIZ = {
    tipo: _compilar_patron(config["tokens"])
    for tipo, config in TIPOS_REPORTE.items()
}


def extraer_raiz_reporte(valor: Any, tipo_reporte: str) -> str | None:
    nombre = limpiar_nombre_archivo(valor)
    if not nombre:
        return None

    config = TIPOS_REPORTE[tipo_reporte]
    nombre_normalizado = normalizar_para_raiz(nombre)
    coincidencia = PATRONES_RAIZ[tipo_reporte].match(nombre_normalizado)
    if not coincidencia:
        return None

    prefix = coincidencia.group("prefix").strip()
    inicio = coincidencia.group("inicio")
    fin = coincidencia.group("fin")
    return f"{prefix}-{config['codigo']}-{inicio}-{fin}"
