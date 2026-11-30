"""
extraer_panel_enso.py
Saca los datos del panel "Estrés ENSO en pasturas y bovinos" (el HTML de un
solo archivo que entrega el equipo de análisis) y los deja en
estres_enso.json, que es lo que lee la sección del Observatorio del sitio
público (app/static/datos/estres_enso.json en el repositorio del sitio).

El panel original trae unos 5 MB de datos dentro de un <script> en línea. En
el sitio no puede ir así: la política de seguridad bloquea los scripts en línea
sin nonce, y además se descargarían aunque nadie abra la sección. Aquí solo se
toman los datos; el código del panel vive en js/observatorio/estres-enso.js
del sitio.

Hasta el 2026-11-17 vivía en el repositorio del sitio; se trasladó aquí porque
el sitio solo lee. Por eso el resultado ya no se escribe dentro del sitio: por
defecto queda junto al HTML del panel y se copia a app/static/datos/ del sitio.

Cada vez que llegue una versión nueva del panel:
    python extraer_panel_enso.py "ruta\\panel_el_nino_2026_V5.html"
    python extraer_panel_enso.py "ruta\\panel.html" --destino "ruta\\del\\sitio\\app\\static\\datos\\estres_enso.json"
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

NOMBRE_SALIDA = "estres_enso.json"   # el nombre que espera el sitio

# Lo que el JavaScript del Observatorio necesita encontrar. Si el equipo de
# análisis cambia la forma de los datos, mejor fallar aquí que publicar un
# panel en blanco.
CLAVES = ("tasa", "top_deptos", "chi2", "meta", "v4")
CLAVES_V4 = (
    "M", "ND", "NMU", "NCAT", "n", "B", "meses", "meses_disp", "W", "H",
    "deptos", "deptos_nombres", "deptos_centro", "dep_tot", "muni_nombres",
    "muni_dep", "muni_tot_leche", "cat_nombres", "cat_familia", "cat_tot",
    "xy", "blobs", "prioritarios",
)
BLOBS = ("dep", "muni", "cat", "est")


def leer_datos(html: str) -> dict:
    marca = re.search(r"const DATOS\s*=\s*", html)
    if not marca:
        raise ValueError("No se encontró 'const DATOS = ' en el HTML.")
    # raw_decode lee exactamente un objeto JSON y se detiene: no hace falta
    # adivinar dónde termina la línea ni qué viene después.
    datos, _ = json.JSONDecoder().raw_decode(html, marca.end())
    return datos


def validar(datos: dict) -> None:
    faltan = [c for c in CLAVES if c not in datos]
    faltan += [f"v4.{c}" for c in CLAVES_V4 if c not in datos.get("v4", {})]
    faltan += [f"v4.blobs.{c}" for c in BLOBS if c not in datos.get("v4", {}).get("blobs", {})]
    if faltan:
        raise ValueError("Faltan datos en el panel: " + ", ".join(faltan))

    v4 = datos["v4"]
    revisiones = {
        "v4.meses": (len(v4["meses"]), v4["M"]),
        "v4.deptos_nombres": (len(v4["deptos_nombres"]), v4["ND"]),
        "v4.muni_nombres": (len(v4["muni_nombres"]), v4["NMU"]),
        "v4.cat_nombres": (len(v4["cat_nombres"]), v4["NCAT"]),
    }
    malos = [f"{c} tiene {n}, se esperaban {e}" for c, (n, e) in revisiones.items() if n != e]
    if malos:
        raise ValueError("Datos inconsistentes: " + "; ".join(malos))


def leer_encabezado(html: str) -> dict:
    """Fecha de generación y versión que el panel imprime en su encabezado."""
    generado = re.search(r"Generado:\s*([0-9]{4}-[0-9]{2}-[0-9]{2}(?:\s+[0-9]{2}:[0-9]{2})?)", html)
    version = re.search(r"Versi[oó]n\s+(\d+)", html)
    return {
        "generado": generado.group(1) if generado else None,
        "version": int(version.group(1)) if version else None,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("panel", type=Path, help="HTML del panel entregado por el equipo de análisis")
    parser.add_argument(
        "--destino", type=Path, default=None,
        help=f"archivo de salida; por defecto {NOMBRE_SALIDA} en la carpeta del panel",
    )
    args = parser.parse_args()
    destino = args.destino or args.panel.resolve().parent / NOMBRE_SALIDA

    html = args.panel.read_text(encoding="utf-8")
    datos = leer_datos(html)
    validar(datos)
    datos["meta"].update(leer_encabezado(html))

    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(
        json.dumps(datos, ensure_ascii=False, separators=(",", ":")),
        encoding="utf-8",
    )

    v4 = datos["v4"]
    ultimo = v4["meses"][-1]
    print(f"Generado {destino} ({destino.stat().st_size / 1e6:.1f} MB)")
    print(f"  versión {datos['meta']['version']} · generado {datos['meta']['generado']}")
    print(f"  {v4['M']} meses hasta {ultimo['anio']}-{ultimo['mes']:02d} · {v4['n']} predios en el mapa")
    if destino.name != NOMBRE_SALIDA:
        print(f"  Ojo: el sitio busca el archivo con el nombre {NOMBRE_SALIDA}.")
    print("  Para publicarlo, cópielo a app/static/datos/ del sitio.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
