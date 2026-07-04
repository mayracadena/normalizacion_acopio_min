"""Rutas y detección de entorno (desarrollo vs. ejecutable congelado).

En desarrollo la app vive en <proyecto>/app y los scripts legados en la raíz
del proyecto. En el paquete congelado (PyInstaller onedir) la estructura es:

    <carpeta_instalacion>/
        Centro de Procesos USPL.exe
        _internal/            (dependencias de PyInstaller)
        scripts/              (scripts legados .py + backup_db.ps1)
        scripts/config/       (archivos Excel de configuración)
        logs/                 (se crea al vuelo)
        backups/              (se crea al vuelo)

Los scripts legados resuelven su configuración con Path(__file__).parent/"config",
por eso la carpeta config viaja SIEMPRE junto a los scripts.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path


def es_congelado() -> bool:
    return getattr(sys, "frozen", False)


def dir_base() -> Path:
    """Carpeta raíz de la aplicación (proyecto en dev, carpeta del exe congelado)."""
    if es_congelado():
        return Path(sys.executable).resolve().parent
    # app/core/entorno.py -> app/ -> raíz del proyecto
    return Path(__file__).resolve().parent.parent.parent


def dir_scripts() -> Path:
    """Carpeta donde viven los scripts legados."""
    if es_congelado():
        return dir_base() / "scripts"
    return dir_base()


def dir_config() -> Path:
    """Carpeta de archivos Excel de configuración (junto a los scripts)."""
    return dir_scripts() / "config"


def dir_logs() -> Path:
    ruta = dir_base() / "logs"
    ruta.mkdir(parents=True, exist_ok=True)
    return ruta


def dir_backups() -> Path:
    ruta = dir_base() / "backups"
    ruta.mkdir(parents=True, exist_ok=True)
    return ruta


def dir_assets() -> Path:
    """Recursos gráficos empaquetados con la app."""
    if es_congelado():
        base = Path(getattr(sys, "_MEIPASS", dir_base()))
        return base / "app" / "assets"
    return Path(__file__).resolve().parent.parent / "assets"


def ruta_env() -> Path:
    """Archivo .env con credenciales de base de datos (junto a los scripts)."""
    return dir_scripts() / ".env"


def comando_subproceso(argumentos: list[str]) -> tuple[str, list[str]]:
    """Programa y argumentos para relanzar esta misma aplicación en modo --run."""
    if es_congelado():
        return sys.executable, list(argumentos)
    lanzador = dir_base() / "run_app.py"
    return sys.executable, [str(lanzador), *argumentos]


def entorno_subproceso() -> dict[str, str]:
    """Variables de entorno para procesos hijos (salida UTF-8 garantizada)."""
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    env["USPL_SUBPROCESO"] = "1"
    return env
