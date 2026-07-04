"""Historial persistente de ejecuciones (una línea JSON por ejecución)."""

from __future__ import annotations

import json
from typing import Any

from app.core import entorno

_ARCHIVO = "historial.jsonl"


def _ruta():
    return entorno.dir_logs() / _ARCHIVO


def registrar(entrada: dict[str, Any]) -> None:
    try:
        with _ruta().open("a", encoding="utf-8") as f:
            f.write(json.dumps(entrada, ensure_ascii=False) + "\n")
    except OSError:
        pass


def leer_ultimos(cantidad: int = 50) -> list[dict[str, Any]]:
    try:
        lineas = _ruta().read_text(encoding="utf-8").splitlines()
    except OSError:
        return []
    resultado = []
    for linea in reversed(lineas[-cantidad * 2 :]):
        linea = linea.strip()
        if not linea:
            continue
        try:
            resultado.append(json.loads(linea))
        except ValueError:
            continue
        if len(resultado) >= cantidad:
            break
    return resultado
