# -*- coding: utf-8 -*-
"""Carga cicatrices de quema en observatorio.incendios.

Uso:

    python cargar_cicatrices.py "ruta\\incendios_Narino_..._areas.shp" \\
           --ventana 1-17 --desde 2026-08-01 --hasta 2026-08-17

El shapefile es la salida del proceso de Google Earth Engine (S2_dNBR_NRT_v2):
un poligono por cicatriz, con los 35 campos que ya tiene la tabla. Este proceso
solo agrega los seis que el shapefile no trae y la tabla si necesita:

    ventana, periodo, fecha_inicio_ventana, fecha_fin_ventana
    area_ha_orig, area_ha_unica

`area_ha_unica` es el area que se puede sumar sin contar dos veces. En un
operativo de una sola ventana es igual a `area_ha`: no hay nada anterior contra
que recortar. Cuando hay varias ventanas, cada una posterior viene recortada
contra todo lo reportado antes, y ese recorte lo hace el proceso que produce el
shapefile, no este. Por eso `--area-unica` permite decir de que campo sale.

Que NO hace este proceso: no toca observatorio.incendios_municipio. Las cifras
de afectacion -predios, animales, terrenos- las publica cargar_incendios.py
desde el libro de Excel del cruce predial.

Requiere ogr2ogr para convertir el shapefile a GeoJSON. Viene con PostgreSQL:
    C:\\Program Files\\PostgreSQL\\16\\bin\\ogr2ogr.exe
"""
from __future__ import annotations

import argparse
import json
import logging
import shutil
import subprocess
import sys
import tempfile
from datetime import date
from pathlib import Path

from observatorio_bd import cerrar_pool, conexion

logging.basicConfig(level=logging.INFO, format="%(levelname)-7s %(message)s")
log = logging.getLogger("etl.cicatrices")

# Los 35 campos que trae el shapefile de GEE. Se listan en vez de tomarlos del
# archivo para que un shapefile con otra forma falle aqui, con un mensaje, y no
# a mitad del insert.
CAMPOS = [
    "id_inc", "munic", "dpto", "metodo", "conf", "sev_dom",
    "area_ha", "ha_baja", "ha_modb", "ha_moda", "ha_alta",
    "n_focos", "fecha_foc", "dist_foco", "frp_max", "con_foco", "con_mcd",
    "fgo_ini", "fgo_fin", "pre_ini", "pre_fin", "pos_ini", "pos_fin", "fecha_pos",
    "dnbr_med", "dnbr_max", "dnbr2_med", "rdnbr_med", "dndvi_med", "dnir_med",
    "nbr_pre", "nbr_post", "brillo_pos", "obs_pre", "obs_post",
]

# El shapefile viene en EPSG:4326 y la tabla guarda en 9377. La transformacion
# la hace PostGIS al insertar, no ogr2ogr: asi el GeoJSON intermedio queda en
# coordenadas que se pueden revisar a ojo si algo sale raro.
SRID_TABLA = 9377

SQL_INSERTAR = """
insert into observatorio.incendios (
    ventana, periodo, fecha_inicio_ventana, fecha_fin_ventana,
    area_ha_orig, area_ha_unica,
    {campos},
    geom
) values (
    %(ventana)s, %(periodo)s, %(desde)s, %(hasta)s,
    %(area_ha_orig)s, %(area_ha_unica)s,
    {marcadores},
    st_transform(st_setsrid(st_geomfromgeojson(%(geometria)s), 4326), {srid})
)
"""

SQL_YA_ESTA = """
select count(*)
from observatorio.incendios
where dpto = %(dpto)s
  and fecha_inicio_ventana = %(desde)s
  and fecha_fin_ventana = %(hasta)s
"""


class ShapefileInesperado(ValueError):
    """El shapefile no tiene los campos que este proceso sabe leer."""


def a_geojson(shp: Path) -> dict:
    """Convierte el shapefile a GeoJSON con ogr2ogr, en EPSG:4326."""
    ogr = shutil.which("ogr2ogr") or r"C:\Program Files\PostgreSQL\16\bin\ogr2ogr.exe"
    if not Path(ogr).exists() and not shutil.which("ogr2ogr"):
        raise SystemExit(
            "no se encontro ogr2ogr. Viene con PostgreSQL, en "
            r"C:\Program Files\PostgreSQL\16\bin, o con QGIS."
        )

    with tempfile.TemporaryDirectory() as carpeta:
        salida = Path(carpeta) / "cicatrices.json"
        proceso = subprocess.run(
            [ogr, "-f", "GeoJSON", str(salida), str(shp),
             "-t_srs", "EPSG:4326", "-nlt", "MULTIPOLYGON"],
            capture_output=True, text=True,
        )
        if proceso.returncode != 0 or not salida.exists():
            raise SystemExit("ogr2ogr fallo:\n%s" % (proceso.stderr or proceso.stdout))
        return json.loads(salida.read_text(encoding="utf-8"))


def cargar(shp: Path, ventana: str, desde: date, hasta: date,
           campo_area_unica: str, reemplazar: bool) -> int:
    coleccion = a_geojson(shp)
    rasgos = coleccion.get("features") or []
    if not rasgos:
        raise ShapefileInesperado("%s no trae ningun poligono" % shp.name)

    faltantes = [c for c in CAMPOS if c not in (rasgos[0].get("properties") or {})]
    if faltantes:
        raise ShapefileInesperado(
            "al shapefile le faltan campos que la tabla necesita: %s" % ", ".join(faltantes)
        )
    if campo_area_unica not in rasgos[0]["properties"]:
        raise ShapefileInesperado("el shapefile no trae el campo %r" % campo_area_unica)

    dpto = rasgos[0]["properties"].get("dpto")
    periodo = "%s a %s" % (desde.isoformat(), hasta.isoformat())
    sql = SQL_INSERTAR.format(
        campos=", ".join(CAMPOS),
        marcadores=", ".join("%%(%s)s" % c for c in CAMPOS),
        srid=SRID_TABLA,
    )

    with conexion() as con:
        cur = con.cursor()

        cur.execute(SQL_YA_ESTA, {"dpto": dpto, "desde": desde.isoformat(),
                                  "hasta": hasta.isoformat()})
        ya_hay = cur.fetchone()[0]
        if ya_hay and not reemplazar:
            raise SystemExit(
                "observatorio.incendios ya tiene %d cicatrices de %s para %s a %s. "
                "Use --reemplazar si quiere volver a cargarlas."
                % (ya_hay, dpto, desde, hasta)
            )
        if ya_hay:
            cur.execute(
                "delete from observatorio.incendios "
                "where dpto = %(dpto)s and fecha_inicio_ventana = %(desde)s "
                "  and fecha_fin_ventana = %(hasta)s",
                {"dpto": dpto, "desde": desde.isoformat(), "hasta": hasta.isoformat()},
            )
            log.info("se reemplazan %d cicatrices ya cargadas", cur.rowcount)

        total = 0
        for rasgo in rasgos:
            props = rasgo["properties"]
            area = props.get("area_ha")
            parametros = {c: props.get(c) for c in CAMPOS}
            parametros.update({
                "ventana": ventana,
                "periodo": periodo,
                "desde": desde.isoformat(),
                "hasta": hasta.isoformat(),
                "area_ha_orig": area,
                "area_ha_unica": props.get(campo_area_unica),
                "geometria": json.dumps(rasgo["geometry"]),
            })
            cur.execute(sql, parametros)
            total += 1
        cur.close()

    # El sitio web guarda las cicatrices en memoria un rato: el cambio se ve
    # alli cuando vence ese plazo (CACHE_GEO_SEGUNDOS en su .env), o al
    # reiniciarlo. Desde aqui, que es otro proceso, no se puede vaciar.
    return total


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("shapefile", type=Path, help="Shapefile de areas del proceso GEE")
    parser.add_argument("--ventana", required=True, help="Etiqueta corta de la ventana, p. ej. 1-17")
    parser.add_argument("--desde", required=True, type=date.fromisoformat, help="AAAA-MM-DD")
    parser.add_argument("--hasta", required=True, type=date.fromisoformat, help="AAAA-MM-DD")
    parser.add_argument(
        "--area-unica", default="area_ha", dest="area_unica",
        help="Campo con el area que se puede sumar sin doble conteo. "
             "En un operativo de una sola ventana es area_ha, que es lo predeterminado.",
    )
    parser.add_argument("--reemplazar", action="store_true",
                        help="Borra lo ya cargado para ese departamento y esas fechas.")
    args = parser.parse_args()

    if not args.shapefile.exists():
        raise SystemExit("no existe %s" % args.shapefile)
    if args.hasta < args.desde:
        raise SystemExit("--hasta es anterior a --desde")

    log.info("cargando %s como ventana %r (%s a %s)",
             args.shapefile.name, args.ventana, args.desde, args.hasta)
    try:
        total = cargar(args.shapefile, args.ventana, args.desde, args.hasta,
                       args.area_unica, args.reemplazar)
    except ShapefileInesperado as error:
        raise SystemExit("el shapefile no tiene la forma esperada: %s" % error)
    finally:
        cerrar_pool()

    log.info("listo: %d cicatrices cargadas", total)
    log.info("ahora publique las cifras del cruce predial con etl/cargar_incendios.py")


if __name__ == "__main__":
    main()
