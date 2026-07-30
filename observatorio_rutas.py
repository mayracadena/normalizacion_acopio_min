"""Convención de carpetas compartida por las herramientas del Observatorio.

Las tres variables climáticas (temperatura, precipitación y radiación solar)
usan la misma estructura, de modo que el usuario elige una sola carpeta base:

    <carpeta base>/rasters_colombia/…      GeoTIFF descargados y recortados
    <carpeta base>/estadisticas/…          CSV, Parquet, Excel y metadatos

Temperatura y radiación separan además por variable dentro de rasters_colombia
(tmax/, tmin/, srad/); precipitación deja los .tif directamente allí.
"""

from __future__ import annotations

from pathlib import Path

CARPETA_RASTERS = "rasters_colombia"
CARPETA_ESTADISTICAS = "estadisticas"


def rutas_de_base(base: str | Path) -> tuple[Path, Path]:
    """Devuelve (carpeta de rasters, carpeta de resultados) para una base.

    Si la carpeta elegida no tiene ``rasters_colombia`` pero sí contiene .tif
    sueltos, se respeta tal cual: así siguen sirviendo las carpetas armadas a
    mano antes de unificar la convención.
    """
    base = Path(base)
    rasters = base / CARPETA_RASTERS
    if not rasters.is_dir() and next(base.rglob("*.tif"), None) is not None:
        rasters = base
    return rasters, base / CARPETA_ESTADISTICAS
