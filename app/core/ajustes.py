"""Persistencia de preferencias del usuario (últimas carpetas, opciones).

Se guarda como JSON legible en la carpeta base de la aplicación para que
sobreviva a reinstalaciones y sea fácil de inspeccionar o borrar.
"""

from __future__ import annotations

import json
from typing import Any

from app.core import entorno

_ARCHIVO = "ajustes_usuario.json"
_cache: dict[str, Any] | None = None


def _ruta():
    return entorno.dir_base() / _ARCHIVO


def _leer() -> dict[str, Any]:
    global _cache
    if _cache is None:
        try:
            _cache = json.loads(_ruta().read_text(encoding="utf-8"))
        except (OSError, ValueError):
            _cache = {}
    return _cache


def obtener(clave: str, defecto: Any = None) -> Any:
    return _leer().get(clave, defecto)


def guardar(clave: str, valor: Any) -> None:
    datos = _leer()
    datos[clave] = valor
    try:
        _ruta().write_text(
            json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    except OSError:
        pass  # nunca interrumpir la app por no poder guardar preferencias


def ultima_carpeta(clave: str) -> str:
    """Última carpeta usada para un diálogo identificado por `clave`."""
    valor = obtener(f"carpeta:{clave}", "")
    return valor if isinstance(valor, str) else ""


def recordar_carpeta(clave: str, ruta: str) -> None:
    if ruta:
        guardar(f"carpeta:{clave}", ruta)
