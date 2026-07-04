"""Utilidades comunes para trabajar con archivos Excel de configuración."""

from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path

from app.core import entorno

# Límites para permitir edición dentro de la app (archivos grandes o con
# macros se editan siempre en Excel para no arriesgar su contenido).
TAMANO_MAX_EDICION = 3 * 1024 * 1024  # 3 MB
FILAS_MAX_EDICION = 5000
COLUMNAS_MAX_EDICION = 60


def listar_hojas(ruta: Path) -> list[str]:
    """Nombres de hoja sin cargar el contenido (rápido incluso en archivos grandes)."""
    from openpyxl import load_workbook

    libro = load_workbook(ruta, read_only=True, keep_links=False)
    try:
        return list(libro.sheetnames)
    finally:
        libro.close()


def esta_bloqueado(ruta: Path) -> bool:
    """True si el archivo está abierto en Excel o sin permisos de escritura."""
    try:
        with ruta.open("r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return True


def es_editable_en_app(ruta: Path) -> tuple[bool, str]:
    """Decide si un archivo de configuración puede editarse dentro de la app."""
    if ruta.suffix.lower() != ".xlsx":
        return False, "Contiene macros o formato especial: edítelo en Excel."
    try:
        if ruta.stat().st_size > TAMANO_MAX_EDICION:
            return False, "Archivo demasiado grande para el editor: ábralo en Excel."
    except OSError:
        return False, "No se pudo leer el archivo."
    return True, ""


def crear_respaldo(ruta: Path) -> Path:
    """Copia el archivo a backups/ con marca de tiempo. Devuelve la copia."""
    destino_dir = entorno.dir_backups() / "config"
    destino_dir.mkdir(parents=True, exist_ok=True)
    marca = datetime.now().strftime("%Y%m%d_%H%M%S")
    destino = destino_dir / f"{ruta.stem}_{marca}{ruta.suffix}"
    shutil.copy2(ruta, destino)
    return destino


def leer_hoja(ruta: Path, hoja: str) -> list[list]:
    """Valores de una hoja como lista de filas (para el editor de la app)."""
    from openpyxl import load_workbook

    libro = load_workbook(ruta, read_only=True, data_only=False)
    try:
        ws = libro[hoja]
        filas = []
        for fila in ws.iter_rows(
            max_row=min(ws.max_row or 1, FILAS_MAX_EDICION),
            max_col=min(ws.max_column or 1, COLUMNAS_MAX_EDICION),
            values_only=True,
        ):
            filas.append(list(fila))
        return filas
    finally:
        libro.close()


def guardar_celdas(ruta: Path, hoja: str, cambios: dict[tuple[int, int], object]) -> None:
    """Escribe solo las celdas modificadas (fila, columna 1-based) y guarda.

    Se abre el libro en modo normal para conservar el resto de hojas,
    formatos y fórmulas no tocadas.
    """
    from openpyxl import load_workbook

    libro = load_workbook(ruta)
    ws = libro[hoja]
    for (fila, columna), valor in cambios.items():
        ws.cell(row=fila, column=columna, value=valor)
    libro.save(ruta)
