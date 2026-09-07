# -*- coding: utf-8 -*-
"""Publica un reporte de inundaciones en observatorio.reporte.

Uso:

    python cargar_inundaciones.py datos_iniciales/inundaciones_lluvias-2026-07.json
    python cargar_inundaciones.py archivo.json --evento lluvias-2026-11

El archivo de entrada es un objeto donde cada clave es un bloque del reporte y
cada valor su contenido: los cortes que dibuja el tablero mas dos bloques de
apoyo, `municipios_props` (metricas por divipola, para pintar el mapa) y
`departamentos` (que departamentos abarca el reporte).

La geometria NO va aqui. Vive en observatorio.municipios y la API la une con
estas metricas al responder. Guardar los poligonos otra vez seria mantener dos
copias de la misma cartografia y verlas separarse con el tiempo.

Cada corrida reemplaza los bloques del evento: se puede volver a publicar una
correccion sin borrar nada antes.
"""
from __future__ import annotations

import argparse
import json
import logging
import sys
from pathlib import Path

from psycopg2.extras import Json

from observatorio_bd import cerrar_pool, conexion

logging.basicConfig(level=logging.INFO, format="%(levelname)-7s %(message)s")
log = logging.getLogger("etl.inundaciones")

DOMINIO = "inundaciones"

# Sin estos dos bloques la API responde, pero el mapa sale vacio.
BLOQUES_ESPERADOS = ("municipios_props", "departamentos")

SQL_UPSERT = """
insert into observatorio.reporte (dominio, evento, bloque, datos, actualizado)
values (%(dominio)s, %(evento)s, %(bloque)s, %(datos)s, now())
on conflict (dominio, evento, bloque)
do update set datos = excluded.datos,
              actualizado = excluded.actualizado
"""

SQL_SOBRANTES = """
delete from observatorio.reporte
where dominio = %(dominio)s
  and evento  = %(evento)s
  and bloque <> all(%(bloques)s)
"""


def evento_de(ruta: Path) -> str:
    """Deduce el evento del nombre del archivo: inundaciones_<evento>.json."""
    tallo = ruta.stem
    return tallo.split("_", 1)[1] if "_" in tallo else tallo


def cargar(ruta: Path, evento: str) -> int:
    bloques = json.loads(ruta.read_text(encoding="utf-8"))
    if not isinstance(bloques, dict) or not bloques:
        raise SystemExit("%s no es un objeto de bloques" % ruta)

    for esperado in BLOQUES_ESPERADOS:
        if esperado not in bloques:
            log.warning("el archivo no trae el bloque %r: el mapa saldra incompleto", esperado)

    with conexion() as con:
        cur = con.cursor()
        for bloque, datos in sorted(bloques.items()):
            cur.execute(
                SQL_UPSERT,
                {"dominio": DOMINIO, "evento": evento, "bloque": bloque, "datos": Json(datos)},
            )
            tamano = len(datos) if isinstance(datos, (list, dict)) else 1
            log.info("  %-26s %4d elementos", bloque, tamano)

        # Un bloque que desaparece del archivo desaparece del reporte. Si no,
        # una version corregida convive con restos de la anterior y el tablero
        # mezcla las dos sin avisar.
        cur.execute(
            SQL_SOBRANTES,
            {"dominio": DOMINIO, "evento": evento, "bloques": list(bloques)},
        )
        if cur.rowcount:
            log.info("  se eliminaron %d bloques que ya no estan en el archivo", cur.rowcount)
        cur.close()
    return len(bloques)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("archivo", type=Path, help="JSON con los bloques del reporte")
    parser.add_argument("--evento", help="Identificador del evento. Por defecto se toma del nombre del archivo.")
    args = parser.parse_args()

    if not args.archivo.exists():
        raise SystemExit("no existe %s" % args.archivo)

    evento = args.evento or evento_de(args.archivo)
    log.info("publicando %s como evento %r", args.archivo.name, evento)
    try:
        total = cargar(args.archivo, evento)
    finally:
        cerrar_pool()
    log.info("listo: %d bloques publicados", total)
    log.info("comprobar con: select * from observatorio.v_reporte_eventos;")


if __name__ == "__main__":
    main()
