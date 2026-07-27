"""Recorte masivo de rasters CHIRPS ya descargados al área de Colombia.

Herramienta de migración: recorre una o más carpetas, y por cada
chirps-v2.0.YYYY.MM.tif global lo reemplaza —en su misma ruta y con su mismo
nombre— por el recorte a Colombia. El nombre no cambia porque
precipitacion_chirps.py localiza los rasters con el patrón exacto
`chirps-v2.0.<año>.<mes>.tif`.

Cada archivo se procesa así:
    1. se escribe el recorte como <nombre>.tif.recorte_tmp;
    2. se reabre y se comparan sus píxeles con la ventana del original;
    3. solo si son idénticos, os.replace sustituye el global por el recorte.
Nunca hay más de un archivo duplicado a la vez y una interrupción no destruye
nada: como mucho deja un .recorte_tmp que la siguiente corrida limpia.

Uso:
    python recortar_chirps_colombia.py "D:\\min noviembre\\codigo chips raster"
    python recortar_chirps_colombia.py CARPETA1 CARPETA2 --workers 6
    python recortar_chirps_colombia.py CARPETA --dry-run

Después de esta migración no hace falta volver a usarlo: descargar_chirps.py
recorta cada imagen nueva en el momento de bajarla.
"""

from __future__ import annotations

import argparse
import os
import re
import sys
import time
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path

from recorte_colombia import (
    BUFFER_GRADOS,
    SUFIJO_TEMPORAL,
    bbox_colombia,
    recortar_en_sitio,
    ruta_shapefile_colombia,
)

PATRON_CHIRPS = re.compile(r"^chirps-v2\.0\.\d{4}\.\d{2}\.tif$", re.IGNORECASE)


def _consola_utf8() -> None:
    """Evita UnicodeEncodeError en consolas Windows con página de códigos cp1252."""
    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


def _mb(n_bytes: float) -> str:
    return f"{n_bytes / (1024 ** 2):,.1f} MB"


def _gb(n_bytes: float) -> str:
    return f"{n_bytes / (1024 ** 3):,.2f} GB"


def listar_rasters(carpetas: list[Path]) -> list[Path]:
    """Todos los chirps-v2.0.YYYY.MM.tif bajo las carpetas dadas (recursivo)."""
    encontrados: list[Path] = []
    vistos: set[str] = set()
    for carpeta in carpetas:
        if not carpeta.is_dir():
            print(f"  ⚠ No es una carpeta válida, se omite: {carpeta}")
            continue
        for raiz, _dirs, archivos in os.walk(carpeta):
            for nombre in archivos:
                if not PATRON_CHIRPS.match(nombre):
                    continue
                ruta = Path(raiz) / nombre
                clave = str(ruta).lower()
                if clave not in vistos:
                    vistos.add(clave)
                    encontrados.append(ruta)
    encontrados.sort(key=lambda p: (str(p.parent).lower(), p.name.lower()))
    return encontrados


def limpiar_temporales(carpetas: list[Path]) -> int:
    """Borra .recorte_tmp de una corrida anterior interrumpida."""
    borrados = 0
    for carpeta in carpetas:
        if not carpeta.is_dir():
            continue
        for raiz, _dirs, archivos in os.walk(carpeta):
            for nombre in archivos:
                if nombre.endswith(SUFIJO_TEMPORAL):
                    try:
                        (Path(raiz) / nombre).unlink()
                        borrados += 1
                    except OSError:
                        pass
    return borrados


def _trabajo(payload: tuple) -> dict:
    """Worker de proceso: recorta un raster en sitio."""
    ruta, bbox = payload
    try:
        info = recortar_en_sitio(ruta, bbox)
        info["error"] = None
        return info
    except Exception as exc:  # noqa: BLE001 — se reporta al proceso padre
        tam = 0
        try:
            tam = Path(ruta).stat().st_size
        except OSError:
            pass
        return {
            "origen": str(ruta),
            "omitido": False,
            "bytes_origen": tam,
            "bytes_destino": tam,
            "error": f"{type(exc).__name__}: {exc}",
        }


def main() -> int:
    _consola_utf8()
    parser = argparse.ArgumentParser(
        description="Recorta al área de Colombia los rasters CHIRPS ya descargados.",
    )
    parser.add_argument(
        "carpetas", nargs="+", type=Path,
        help="Carpetas a recorrer (se buscan .tif CHIRPS de forma recursiva).",
    )
    parser.add_argument(
        "--shapefile", type=Path, default=None,
        help=f"Shapefile de Colombia (por defecto {ruta_shapefile_colombia()}).",
    )
    parser.add_argument(
        "--buffer", type=float, default=BUFFER_GRADOS,
        help=f"Margen en grados alrededor del país (por defecto {BUFFER_GRADOS}).",
    )
    parser.add_argument(
        "--workers", type=int, default=0,
        help="Procesos en paralelo (0 = automático).",
    )
    parser.add_argument(
        "--dry-run", action="store_true",
        help="Solo informa qué haría; no modifica ni borra ningún archivo.",
    )
    args = parser.parse_args()

    carpetas = [Path(c) for c in args.carpetas]

    print("=" * 74)
    print("Recorte de rasters CHIRPS al área de Colombia")
    print("=" * 74)

    bbox = bbox_colombia(args.shapefile, args.buffer)
    origen_bbox = args.shapefile or ruta_shapefile_colombia()
    print(f"Shapefile: {origen_bbox}")
    print(f"Buffer:    {args.buffer}° alrededor del bounding box nacional")
    print(
        "Recorte:   lon {:.4f} … {:.4f} · lat {:.4f} … {:.4f}".format(
            bbox[0], bbox[2], bbox[1], bbox[3]
        )
    )

    if not args.dry_run:
        borrados = limpiar_temporales(carpetas)
        if borrados:
            print(f"Limpieza:  {borrados} temporal(es) de una corrida anterior")

    print("\nBuscando rasters…")
    rasters = listar_rasters(carpetas)
    if not rasters:
        print("No se encontraron archivos chirps-v2.0.YYYY.MM.tif en las carpetas dadas.")
        return 1

    bytes_iniciales = sum(r.stat().st_size for r in rasters)
    print(f"→ {len(rasters)} raster(es) · {_gb(bytes_iniciales)} en total")
    for carpeta in sorted({r.parent for r in rasters}):
        n = sum(1 for r in rasters if r.parent == carpeta)
        print(f"   · {n:>4} en {carpeta}")

    if args.dry_run:
        print("\n--dry-run: no se modificó ningún archivo.")
        return 0

    workers = args.workers or max(1, min(os.cpu_count() or 4, 6, len(rasters)))
    print(f"\nProcesando con {workers} proceso(s) en paralelo…\n")

    total = len(rasters)
    ok = omitidos = fallidos = 0
    bytes_finales = 0
    errores: list[str] = []
    t0 = time.time()

    tareas = [(str(r), bbox) for r in rasters]
    try:
        with ProcessPoolExecutor(max_workers=workers) as pool:
            futuros = {pool.submit(_trabajo, t): t[0] for t in tareas}
            for hechos, futuro in enumerate(as_completed(futuros), start=1):
                info = futuro.result()
                bytes_finales += info.get("bytes_destino", 0)
                nombre = Path(info["origen"]).name
                if info.get("error"):
                    fallidos += 1
                    errores.append(f"{nombre}: {info['error']}")
                    print(f"[{hechos}/{total}] ✗ {nombre} — {info['error']}")
                elif info.get("omitido"):
                    omitidos += 1
                    print(f"[{hechos}/{total}] · {nombre} ya estaba recortado")
                else:
                    ok += 1
                    if hechos == 1 or hechos % 10 == 0 or hechos == total:
                        transcurrido = time.time() - t0
                        ritmo = hechos / max(transcurrido, 0.01)
                        resta = (total - hechos) / max(ritmo, 0.01)
                        print(
                            f"[{hechos}/{total}] ✓ {nombre} "
                            f"{_mb(info['bytes_origen'])} → {_mb(info['bytes_destino'])} "
                            f"· {ritmo:.1f} arch/s · resta ≈ {resta / 60:.1f} min"
                        )
    except KeyboardInterrupt:
        print("\n⚠ Interrumpido por el usuario. Los rasters aún no procesados "
              "quedan intactos; vuelva a ejecutar para continuar.")
        return 130

    segundos = time.time() - t0
    print("\n" + "=" * 74)
    print(
        f"Recortados: {ok} · ya recortados: {omitidos} · con error: {fallidos} "
        f"· {segundos / 60:.1f} min"
    )
    print(f"Antes:   {_gb(bytes_iniciales)}")
    print(f"Después: {_gb(bytes_finales)}")
    if bytes_iniciales:
        liberado = bytes_iniciales - bytes_finales
        print(f"Liberado: {_gb(liberado)} ({100 * liberado / bytes_iniciales:.1f} %)")
    if errores:
        print(f"\n{len(errores)} archivo(s) con error (los originales siguen intactos):")
        for e in errores[:20]:
            print(f"   · {e}")
        if len(errores) > 20:
            print(f"   … y {len(errores) - 20} más")
    print("=" * 74)
    return 0 if not errores else 2


if __name__ == "__main__":
    import multiprocessing as mp

    mp.freeze_support()
    raise SystemExit(main())
