"""Recorte de rasters CHIRPS al área de Colombia.

Un CHIRPS global mensual pesa ~57 MB (7200×2000 px, float32, sin comprimir) y
de todo eso solo ~0,7 % cae sobre Colombia. Este módulo deja únicamente esa
porción: cada raster baja a ~0,4 MB y el histórico 1981–2024 pasa de ~29 GB a
unos 200 MB.

Estrategia: ventana rectangular = bounding box del shapefile nacional
(config/shapefile/COLOMBIA.shp) dilatada BUFFER_GRADOS grados. No se enmascara
el polígono, se conservan todos los píxeles del rectángulo. Así:

  * la ventana se alinea exactamente a la malla original (offsets enteros), de
    modo que ningún valor se reproyecta ni se interpola;
  * el muestreo por puntos y el promedio zonal por municipio de
    precipitacion_chirps.py devuelven exactamente los mismos números que con el
    raster global, incluidos predios costeros y municipios de borde.

Usado por:
  * descargar_chirps.py        — recorta cada imagen apenas se descarga.
  * recortar_chirps_colombia.py — recorte masivo del histórico ya descargado.
"""

from __future__ import annotations

import os
from math import ceil, floor
from pathlib import Path

import numpy as np
import rasterio
from rasterio.windows import Window

NODATA_CHIRPS = -9999.0

# Margen alrededor del bounding box nacional: 0,25° = 5 píxeles CHIRPS. Cubre
# la franja costera y cualquier predio con GPS impreciso que caiga en mar.
BUFFER_GRADOS = 0.25

SUFIJO_TEMPORAL = ".recorte_tmp"

# Respaldo si el shapefile no estuviera disponible: bounding box continental e
# insular de Colombia (Malpelo al occidente, San Andrés y Providencia al norte).
BBOX_COLOMBIA_RESPALDO = (-81.7357, -4.2295, -66.8472, 13.3948)

_CACHE_BBOX: dict[tuple[str, float], tuple[float, float, float, float]] = {}


# ---------------------------------------------------------------------------
# Bounding box de Colombia
# ---------------------------------------------------------------------------

def ruta_shapefile_colombia() -> Path:
    """Shapefile nacional que viaja con los scripts (scripts/config/shapefile)."""
    return Path(__file__).resolve().parent / "config" / "shapefile" / "COLOMBIA.shp"


def _bounds_shapefile(ruta: Path) -> tuple[float, float, float, float] | None:
    """Extensión del shapefile leyendo solo la cabecera cuando se puede."""
    try:
        import pyogrio

        info = pyogrio.read_info(str(ruta))
        bounds = info.get("total_bounds")
        if bounds is not None:
            return tuple(float(v) for v in bounds)  # type: ignore[return-value]
    except Exception:
        pass

    try:
        import geopandas as gpd

        return tuple(float(v) for v in gpd.read_file(ruta).total_bounds)  # type: ignore[return-value]
    except Exception:
        return None


def bbox_colombia(
    ruta_shapefile: str | Path | None = None,
    buffer_grados: float = BUFFER_GRADOS,
) -> tuple[float, float, float, float]:
    """(minx, miny, maxx, maxy) en grados WGS84, ya dilatado por el buffer."""
    ruta = Path(ruta_shapefile) if ruta_shapefile else ruta_shapefile_colombia()
    clave = (str(ruta), float(buffer_grados))
    if clave in _CACHE_BBOX:
        return _CACHE_BBOX[clave]

    bounds = _bounds_shapefile(ruta) if ruta.exists() else None
    if bounds is None:
        bounds = BBOX_COLOMBIA_RESPALDO

    minx, miny, maxx, maxy = bounds
    if not (-180.0 <= minx < maxx <= 180.0 and -90.0 <= miny < maxy <= 90.0):
        raise ValueError(
            f"El shapefile {ruta} no está en coordenadas geográficas WGS84 "
            f"(extensión leída: {bounds}). CHIRPS es EPSG:4326; reproyecte la "
            "capa antes de usarla para el recorte."
        )

    bbox = (
        max(minx - buffer_grados, -180.0),
        max(miny - buffer_grados, -90.0),
        min(maxx + buffer_grados, 180.0),
        min(maxy + buffer_grados, 90.0),
    )
    _CACHE_BBOX[clave] = bbox
    return bbox


# ---------------------------------------------------------------------------
# Recorte
# ---------------------------------------------------------------------------

def _ventana_recorte(src, bbox: tuple[float, float, float, float]) -> Window:
    """Ventana entera (alineada a la malla) que cubre el bbox, sin salirse."""
    minx, miny, maxx, maxy = bbox
    flotante = rasterio.windows.from_bounds(minx, miny, maxx, maxy, transform=src.transform)

    col_ini = floor(flotante.col_off)
    fila_ini = floor(flotante.row_off)
    col_fin = ceil(flotante.col_off + flotante.width)
    fila_fin = ceil(flotante.row_off + flotante.height)

    col_ini = max(0, min(col_ini, src.width))
    fila_ini = max(0, min(fila_ini, src.height))
    col_fin = max(col_ini, min(col_fin, src.width))
    fila_fin = max(fila_ini, min(fila_fin, src.height))

    return Window(col_ini, fila_ini, col_fin - col_ini, fila_fin - fila_ini)


def _perfil_salida(src, ventana: Window) -> dict:
    perfil = src.profile.copy()
    dtype = str(src.dtypes[0])
    perfil.update(
        driver="GTiff",
        height=int(ventana.height),
        width=int(ventana.width),
        transform=src.window_transform(ventana),
        compress="deflate",
        # Predictor de coma flotante para float32; horizontal para enteros.
        predictor=3 if dtype.startswith("float") else 2,
        zlevel=9,
        tiled=True,
        blockxsize=256,
        blockysize=256,
        nodata=src.nodata if src.nodata is not None else NODATA_CHIRPS,
    )
    return perfil


def raster_ya_recortado(ruta: str | Path, bbox: tuple[float, float, float, float]) -> bool:
    """True si el raster ya cabe dentro del bbox (no hay nada que cortar)."""
    with rasterio.open(ruta) as src:
        ventana = _ventana_recorte(src, bbox)
        return (
            ventana.col_off == 0
            and ventana.row_off == 0
            and int(ventana.width) == src.width
            and int(ventana.height) == src.height
        )


def recortar_raster(
    origen: str | Path,
    destino: str | Path,
    bbox: tuple[float, float, float, float] | None = None,
    *,
    verificar: bool = True,
) -> dict:
    """Escribe en `destino` el recorte de `origen` al área de Colombia.

    Devuelve un resumen con tamaños y dimensiones. Si `verificar` es True, el
    archivo escrito se vuelve a abrir y sus píxeles se comparan uno a uno con la
    ventana del original: solo se considera exitoso si son idénticos.
    """
    origen = Path(origen)
    destino = Path(destino)
    if bbox is None:
        bbox = bbox_colombia()

    with rasterio.open(origen) as src:
        ventana = _ventana_recorte(src, bbox)
        if ventana.width == 0 or ventana.height == 0:
            raise ValueError(
                f"El raster {origen.name} no se cruza con el área de Colombia "
                f"(extensión del raster: {tuple(src.bounds)})."
            )
        datos = src.read(window=ventana)
        perfil = _perfil_salida(src, ventana)
        ancho_original, alto_original = src.width, src.height

    destino.parent.mkdir(parents=True, exist_ok=True)
    with rasterio.open(destino, "w", **perfil) as dst:
        dst.write(datos)

    if verificar:
        with rasterio.open(destino) as chk:
            if (chk.width, chk.height) != (int(ventana.width), int(ventana.height)):
                raise RuntimeError(
                    f"Verificación fallida en {destino.name}: dimensiones "
                    f"{chk.width}×{chk.height} en vez de "
                    f"{int(ventana.width)}×{int(ventana.height)}."
                )
            if not np.array_equal(chk.read(), datos, equal_nan=True):
                raise RuntimeError(
                    f"Verificación fallida en {destino.name}: los píxeles escritos "
                    "no coinciden con los del raster original."
                )

    return {
        "origen": str(origen),
        "destino": str(destino),
        "ancho_original": ancho_original,
        "alto_original": alto_original,
        "ancho": int(ventana.width),
        "alto": int(ventana.height),
        "bytes_origen": origen.stat().st_size,
        "bytes_destino": destino.stat().st_size,
    }


def recortar_en_sitio(
    ruta: str | Path,
    bbox: tuple[float, float, float, float] | None = None,
    *,
    omitir_si_recortado: bool = True,
) -> dict:
    """Reemplaza el raster por su recorte a Colombia, en la misma ruta.

    El recorte se escribe primero como archivo temporal y solo se verifica y
    reemplaza al final (os.replace es atómico): si el proceso se interrumpe, el
    raster original queda intacto y solo sobra un .recorte_tmp.
    """
    ruta = Path(ruta)
    if bbox is None:
        bbox = bbox_colombia()

    if omitir_si_recortado and raster_ya_recortado(ruta, bbox):
        tam = ruta.stat().st_size
        return {
            "origen": str(ruta),
            "destino": str(ruta),
            "omitido": True,
            "bytes_origen": tam,
            "bytes_destino": tam,
        }

    temporal = ruta.with_name(ruta.name + SUFIJO_TEMPORAL)
    try:
        info = recortar_raster(ruta, temporal, bbox)
        # Atómico en Windows y POSIX: elimina el global y deja el recorte.
        os.replace(temporal, ruta)
    except Exception:
        if temporal.exists():
            try:
                temporal.unlink()
            except OSError:
                pass
        raise

    info["destino"] = str(ruta)
    info["omitido"] = False
    return info
