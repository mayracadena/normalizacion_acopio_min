# -*- coding: utf-8 -*-
"""Publica la afectacion por incendios agregada a municipio.

Uso:

    python cargar_incendios.py "...\\Afectacion_incendios_Tolima_1-31_agosto_2026.xlsx"
    python cargar_incendios.py libro.xlsx --evento incendios-tolima-2026-08

De donde sale cada cifra
------------------------
El Excel del cruce predial trae, predio a predio, que codigo SIT quedo dentro de
una cicatriz, con que inventario y sobre que terreno catastral. Ese detalle no se
publica -son ubicaciones de fincas concretas-, asi que este proceso lo agrega a
municipio y sube solo el agregado.

Hay DOS formatos de ese Excel y el proceso reconoce cual le dieron:

  · «libro»       el libro formateado del contrato: hojas «Predios pecuarios» y
                  «Terrenos catastrales», con un bloque por ventana. Es el del
                  Tolima de agosto de 2026.
  · «geoproceso»  la salida directa del script de cruce: hojas
                  «Puntos_bovinos_afectados», «Predios_afectados» e «Incendios»,
                  planas y de una sola ventana. Es el del Narino.

Los dos terminan en la misma tabla y con las mismas reglas de conteo: cambia de
donde se leen las columnas, no que significan. El formato «geoproceso» ademas
trae el codigo DIVIPOLA del municipio, asi que no hay que cruzar nombres.

    detalle SIT      -> predios, animales y su severidad
    detalle catastral-> terrenos y hectareas de terreno
    observatorio.incendios -> hectareas de cicatriz y municipio

Las hectareas de cicatriz NO se leen del Excel: se calculan desde PostGIS con
los mismos poligonos que despues dibuja el mapa. Asi el numero del indicador y
el del mapa no pueden separarse.

La ventana «acumulado»
----------------------
Las tres ventanas del operativo -1-17, 18-24, 25-31- vienen recortadas contra
lo ya reportado, asi que las hectareas se suman. Los predios no: un SIT quemado
en dos ventanas es un predio, y su inventario se cuenta una sola vez, por el
maximo y no por la suma. Ese acumulado se calcula aqui, desde el detalle, y se
guarda como una ventana mas. Si se dejara para la vista, cualquier `sum()` lo
sacaria mal.

Cada corrida reemplaza el evento completo: se puede volver a publicar una
correccion sin borrar nada antes.
"""
from __future__ import annotations

import argparse
import logging
import re
import sys
import unicodedata
from datetime import date
from pathlib import Path

import pandas as pd

from observatorio_bd import cerrar_pool, conexion

logging.basicConfig(level=logging.INFO, format="%(levelname)-7s %(message)s")
log = logging.getLogger("etl.incendios")

HOJA_PREDIOS = "Predios pecuarios"
HOJA_TERRENOS = "Terrenos catastrales"

# Hojas del Excel que sale directo del script de cruce.
HOJA_PUNTOS_GEO = "Puntos_bovinos_afectados"
HOJA_PREDIOS_GEO = "Predios_afectados"

# Nombre del inventario de cada cadena en el censo 2C 2025, tal como lo deja el
# geoproceso. El libro del contrato ya trae estas columnas renombradas.
COLUMNA_CENSO = {
    "bovinos": "TOTAL_AFTOSA_BOVINOS",
    "bufalinos": "TOTAL_AFTOSA_BUFALINOS",
    "equinos": "TOTAL_EQUINOS",
    "porcinos": "TOTAL_PORCINOS",
    "ovinos": "TOTAL_OVINOS",
    "caprinos": "TOTAL_CAPRINOS",
    "otros": "TOTAL_OTROS",
}

# Los cuatro rangos del libro, con sus cortes. El geoproceso entrega el
# porcentaje crudo; el rango se calcula aqui con los mismos cortes para que las
# dos fuentes produzcan exactamente las mismas etiquetas.
RANGOS = (
    (25.0, "0% - 25%"),
    (50.0, ">25% - 50%"),
    (75.0, ">50% - 75%"),
    (float("inf"), ">75% - 100%"),
)


def rango_de(porcentaje: object) -> str:
    """Del % de terreno quemado a la etiqueta de rango del libro."""
    valor = numero(porcentaje)
    for tope, etiqueta in RANGOS:
        if valor <= tope:
            return etiqueta
    return RANGOS[-1][1]

ESPECIES = ("bovinos", "bufalinos", "equinos", "porcinos", "ovinos", "caprinos", "otros")

VENTANA_ACUMULADA = "acumulado"

# Orden de las columnas del detalle predial, tal como las escribe el libro.
COLS_PREDIOS = [
    "periodo", "sit", "municipio", "vereda",
    "bovinos", "bufalinos", "equinos", "porcinos", "ovinos", "caprinos", "otros",
    "codigo_predial", "ha_quemada", "ha_terreno", "pct_quemado",
    "rango", "severidad", "incendio", "tamano",
]

# Orden de las columnas del detalle catastral.
COLS_TERRENOS = [
    "codigo_predial", "municipio", "ha_terreno", "ha_quemada", "pct_quemado",
    "rango", "severidad", "incendio", "puntos_sit", "bovinos",
]


class LibroInesperado(ValueError):
    """El Excel no tiene la forma que este proceso sabe leer."""


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------

def plano(texto: object) -> str:
    """Mayusculas sin tildes y sin espacios de sobra, para cruzar nombres."""
    limpio = unicodedata.normalize("NFD", str(texto or ""))
    limpio = limpio.encode("ascii", "ignore").decode("ascii")
    return " ".join(limpio.upper().split())


def numero(valor: object) -> float:
    """Numero tolerante: el libro mezcla enteros, textos y celdas vacias."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = str(valor).strip().replace(".", "").replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return 0.0


# El titulo de cada bloque del libro dice el periodo: «Periodo 1-17 de agosto
# de 2026», «2026-08-18 a 2026-08-24 (area nueva)». De ahi salen las fechas y
# la etiqueta corta de la ventana.
_FECHAS = re.compile(r"(\d{4}-\d{2}-\d{2})\s*a\s*(\d{4}-\d{2}-\d{2})")


def ventana_de(periodo: str) -> tuple[str, date | None, date | None]:
    """De «2026-08-18 a 2026-08-24 (area nueva)» saca ('18-24', ini, fin)."""
    encontrado = _FECHAS.search(str(periodo))
    if not encontrado:
        raise LibroInesperado("no se reconoce el periodo %r" % periodo)
    inicio = date.fromisoformat(encontrado.group(1))
    fin = date.fromisoformat(encontrado.group(2))
    return "%d-%d" % (inicio.day, fin.day), inicio, fin


# ---------------------------------------------------------------------------
# Lectura del libro
# ---------------------------------------------------------------------------

def _detalle(hoja: pd.DataFrame, columnas: list[str], primera_col_clave: str) -> pd.DataFrame:
    """Recorta de una hoja con titulos y bloques el detalle de renglones.

    El libro es un informe, no una tabla: cada hoja lleva titulo, nota, uno o
    varios encabezados repetidos y filas de TOTAL. Aqui se conserva solo lo que
    tiene dato en la primera columna clave y no es un encabezado repetido.
    """
    datos = hoja.iloc[:, : len(columnas)].copy()
    datos.columns = columnas
    primera = datos[primera_col_clave].astype(str).str.strip()
    encabezado = plano(columnas[0])
    mascara = (
        primera.notna()
        & (primera != "")
        & (primera.str.lower() != "nan")
        & (primera.map(plano) != encabezado)
        & ~primera.map(plano).str.startswith("TOTAL")
    )
    return datos[mascara]


def leer_predios(ruta: Path) -> pd.DataFrame:
    """Detalle SIT x ventana, ya con la ventana resuelta."""
    hoja = pd.read_excel(ruta, sheet_name=HOJA_PREDIOS, header=None)
    detalle = _detalle(hoja, COLS_PREDIOS, "periodo")
    detalle = detalle[detalle["periodo"].map(lambda v: bool(_FECHAS.search(str(v))))]
    if detalle.empty:
        raise LibroInesperado("la hoja %r no trajo ningun predio" % HOJA_PREDIOS)

    ventanas = detalle["periodo"].map(ventana_de)
    detalle = detalle.assign(
        ventana=[v[0] for v in ventanas],
        fecha_inicio=[v[1] for v in ventanas],
        fecha_fin=[v[2] for v in ventanas],
        sit=detalle["sit"].astype(str).str.strip(),
        municipio_plano=detalle["municipio"].map(plano),
    )
    for especie in ESPECIES:
        detalle[especie] = detalle[especie].map(numero).astype(int)
    detalle["animales"] = detalle[list(ESPECIES)].sum(axis=1)
    log.info("  %-24s %5d predios en %d ventanas",
             HOJA_PREDIOS, len(detalle), detalle["ventana"].nunique())
    return detalle


def leer_terrenos(ruta: Path) -> pd.DataFrame:
    """Detalle catastral x ventana.

    La hoja trae primero un resumen por municipio y despues un listado por
    terreno para cada ventana, sin repetir el periodo en la fila. La ventana se
    deduce del titulo «Listado de terrenos 18-24 area nueva» que abre cada
    bloque, y el resumen inicial se descarta porque su primera columna es el
    nombre del municipio y no un codigo predial de 30 digitos.
    """
    hoja = pd.read_excel(ruta, sheet_name=HOJA_TERRENOS, header=None)
    filas: list[dict] = []
    ventana_actual: str | None = None

    for _, fila in hoja.iterrows():
        primera = str(fila[0]).strip() if not pd.isna(fila[0]) else ""
        if not primera:
            continue
        titulo = plano(primera)
        if titulo.startswith("LISTADO DE TERRENOS"):
            # «Listado de terrenos 18-24 area nueva» -> 18-24
            encontrado = re.search(r"(\d{1,2})\s*[-–]\s*(\d{1,2})", primera)
            ventana_actual = ("%s-%s" % encontrado.groups()) if encontrado else None
            continue
        if ventana_actual is None or not primera.isdigit() or len(primera) < 20:
            continue    # resumen por municipio, encabezados y totales
        registro = dict(zip(COLS_TERRENOS, fila.tolist()[: len(COLS_TERRENOS)]))
        registro["ventana"] = ventana_actual
        filas.append(registro)

    if not filas:
        raise LibroInesperado("la hoja %r no trajo ningun terreno" % HOJA_TERRENOS)

    detalle = pd.DataFrame(filas)
    detalle["codigo_predial"] = detalle["codigo_predial"].astype(str).str.strip()
    detalle["municipio_plano"] = detalle["municipio"].map(plano)
    for columna in ("ha_terreno", "ha_quemada"):
        detalle[columna] = detalle[columna].map(numero)
    log.info("  %-24s %5d terrenos en %d ventanas",
             HOJA_TERRENOS, len(detalle), detalle["ventana"].nunique())
    return detalle


def formato_de(ruta: Path) -> str:
    """Que Excel le dieron: el libro del contrato o la salida del geoproceso."""
    hojas = set(pd.ExcelFile(ruta).sheet_names)
    if {HOJA_PUNTOS_GEO, HOJA_PREDIOS_GEO} <= hojas:
        return "geoproceso"
    if {HOJA_PREDIOS, HOJA_TERRENOS} <= hojas:
        return "libro"
    raise LibroInesperado(
        "el archivo no tiene ni las hojas del libro del contrato (%s, %s) "
        "ni las del geoproceso (%s, %s). Tiene: %s"
        % (HOJA_PREDIOS, HOJA_TERRENOS, HOJA_PUNTOS_GEO, HOJA_PREDIOS_GEO,
           ", ".join(sorted(hojas)))
    )


def _ventana_de_fechas(inicio: date, fin: date) -> str:
    return "%d-%d" % (inicio.day, fin.day)


def leer_predios_geoproceso(ruta: Path) -> pd.DataFrame:
    """Detalle SIT de la hoja «Puntos_bovinos_afectados».

    Una fila por punto del censo que cayo dentro de una cicatriz, con el
    inventario completo del predio y el cruce contra el terreno catastral que lo
    aloja. El municipio no se cruza por nombre: el codigo predial empieza por el
    DIVIPOLA de cinco digitos.
    """
    hoja = pd.read_excel(ruta, sheet_name=HOJA_PUNTOS_GEO)
    if hoja.empty:
        raise LibroInesperado("la hoja %r no trajo ningun punto" % HOJA_PUNTOS_GEO)

    faltan = [c for c in ("CODIGO_SIT", "MUNICIPIO", "codigo_predio", "pct_quemado",
                          "severidad_dominante", "fecha_inicio", "fecha_fin")
              if c not in hoja.columns]
    if faltan:
        raise LibroInesperado("a la hoja %r le faltan columnas: %s"
                              % (HOJA_PUNTOS_GEO, ", ".join(faltan)))

    inicio = pd.to_datetime(hoja["fecha_inicio"]).min().date()
    fin = pd.to_datetime(hoja["fecha_fin"]).max().date()

    detalle = pd.DataFrame({
        "periodo": "%s a %s" % (inicio.isoformat(), fin.isoformat()),
        "sit": hoja["CODIGO_SIT"].astype(str).str.strip(),
        "municipio": hoja["MUNICIPIO"].astype(str),
        "municipio_plano": hoja["MUNICIPIO"].map(plano),
        # Los cinco primeros digitos del codigo predial son el DIVIPOLA.
        "divipola": hoja["codigo_predio"].astype(str).str.strip().str[:5],
        "codigo_predial": hoja["codigo_predio"].astype(str).str.strip(),
        "ha_quemada": hoja.get("area_quemada_predio_ha", 0),
        "ha_terreno": hoja.get("area_total_predio_ha", 0),
        "pct_quemado": hoja["pct_quemado"],
        "rango": hoja["pct_quemado"].map(rango_de),
        "severidad": hoja["severidad_dominante"].astype(str),
        "incendio": hoja.get("id_incendio", ""),
        "ventana": _ventana_de_fechas(inicio, fin),
        "fecha_inicio": inicio,
        "fecha_fin": fin,
    })
    for especie, columna in COLUMNA_CENSO.items():
        detalle[especie] = hoja.get(columna, 0).map(numero).astype(int)
    detalle["animales"] = detalle[list(ESPECIES)].sum(axis=1)

    log.info("  %-24s %5d predios en 1 ventana (%s a %s)",
             HOJA_PUNTOS_GEO, len(detalle), inicio, fin)
    return detalle


def leer_terrenos_geoproceso(ruta: Path) -> pd.DataFrame:
    """Detalle catastral de la hoja «Predios_afectados».

    Una fila por terreno catastral alcanzado por una cicatriz. Trae el DIVIPOLA
    en su propia columna, asi que aqui tampoco se cruzan nombres.
    """
    hoja = pd.read_excel(ruta, sheet_name=HOJA_PREDIOS_GEO)
    if hoja.empty:
        raise LibroInesperado("la hoja %r no trajo ningun terreno" % HOJA_PREDIOS_GEO)

    faltan = [c for c in ("codigo", "cod_divipola", "municipio",
                          "area_quemada_ha", "area_predio_ha", "fecha_inicio", "fecha_fin")
              if c not in hoja.columns]
    if faltan:
        raise LibroInesperado("a la hoja %r le faltan columnas: %s"
                              % (HOJA_PREDIOS_GEO, ", ".join(faltan)))

    inicio = pd.to_datetime(hoja["fecha_inicio"]).min().date()
    fin = pd.to_datetime(hoja["fecha_fin"]).max().date()

    detalle = pd.DataFrame({
        "codigo_predial": hoja["codigo"].astype(str).str.strip(),
        "municipio": hoja["municipio"].astype(str),
        "municipio_plano": hoja["municipio"].map(plano),
        "divipola": hoja["cod_divipola"].astype(str).str.strip().str.zfill(5),
        "ha_terreno": hoja["area_predio_ha"].map(numero),
        "ha_quemada": hoja["area_quemada_ha"].map(numero),
        "ventana": _ventana_de_fechas(inicio, fin),
    })
    log.info("  %-24s %5d terrenos en 1 ventana", HOJA_PREDIOS_GEO, len(detalle))
    return detalle


def leer(ruta: Path) -> tuple[pd.DataFrame, pd.DataFrame, str]:
    """Lee el Excel en el formato que sea y devuelve los dos detalles."""
    formato = formato_de(ruta)
    log.info("formato reconocido: %s", formato)
    if formato == "geoproceso":
        return leer_predios_geoproceso(ruta), leer_terrenos_geoproceso(ruta), formato
    return leer_predios(ruta), leer_terrenos(ruta), formato


# ---------------------------------------------------------------------------
# Agregacion
# ---------------------------------------------------------------------------

def _acumular_predios(predios: pd.DataFrame) -> pd.DataFrame:
    """Un renglon por SIT: el municipio donde aparece y su inventario maximo.

    Por que el maximo y no la suma: el inventario de un predio es el mismo censo
    en las tres ventanas. Sumarlo multiplicaria los animales por el numero de
    veces que ese predio volvio a quemarse.
    """
    columnas = {**{e: "max" for e in ESPECIES},
                "municipio_plano": "first", "municipio": "first"}
    if "divipola" in predios.columns:
        columnas["divipola"] = "first"
    agrupado = predios.groupby("sit", as_index=False).agg(columnas)
    agrupado["animales"] = agrupado[list(ESPECIES)].sum(axis=1)
    return agrupado


def agregar_municipal(predios: pd.DataFrame, terrenos: pd.DataFrame) -> pd.DataFrame:
    """Pecuario y catastro por (ventana, municipio), con el acumulado incluido."""
    trozos = []

    columnas = {**{e: "sum" for e in ESPECIES},
                "animales": "sum", "sit": "nunique", "municipio": "first"}
    if "divipola" in predios.columns:
        columnas["divipola"] = "first"

    for ventana, grupo in predios.groupby("ventana"):
        resumen = grupo.groupby("municipio_plano", as_index=False).agg(columnas)
        trozos.append(resumen.assign(ventana=ventana))

    unicos = _acumular_predios(predios)
    resumen = unicos.groupby("municipio_plano", as_index=False).agg(columnas)
    trozos.append(resumen.assign(ventana=VENTANA_ACUMULADA))

    pecuario = pd.concat(trozos, ignore_index=True).rename(columns={"sit": "predios_sit"})

    # Catastro: por ventana el terreno se cuenta tal cual; en el acumulado, una
    # sola vez por codigo predial aunque haya ardido en dos ventanas. Las
    # hectareas si se suman, porque cada ventana trae area nueva.
    medidas_cat = dict(
        terrenos=("codigo_predial", "nunique"),
        ha_quemada_catastro=("ha_quemada", "sum"),
        ha_terreno=("ha_terreno", "sum"),
    )
    if "divipola" in terrenos.columns:
        medidas_cat["divipola_cat"] = ("divipola", "first")

    por_ventana = terrenos.groupby(["ventana", "municipio_plano"], as_index=False).agg(**medidas_cat)
    agrupa_unicos = dict(ha_quemada=("ha_quemada", "sum"), ha_terreno=("ha_terreno", "max"))
    if "divipola" in terrenos.columns:
        agrupa_unicos["divipola"] = ("divipola", "first")
    unicos_cat = terrenos.groupby(
        ["municipio_plano", "codigo_predial"], as_index=False
    ).agg(**agrupa_unicos)
    acumulado_cat = unicos_cat.groupby("municipio_plano", as_index=False).agg(
        **medidas_cat
    ).assign(ventana=VENTANA_ACUMULADA)
    catastro = pd.concat([por_ventana, acumulado_cat], ignore_index=True)

    return pecuario.merge(catastro, on=["ventana", "municipio_plano"], how="outer")


def agregar_severidad(predios: pd.DataFrame) -> pd.DataFrame:
    """Predios y animales por (ventana, municipio, severidad, rango).

    En el acumulado un predio se clasifica por su ventana mas reciente: es la
    ultima lectura satelital que se tiene de el, y asignarlo a dos severidades
    lo contaria dos veces.
    """
    medidas = {
        "predios_sit": ("sit", "nunique"),
        **{e: (e, "sum") for e in ESPECIES},
        "animales": ("animales", "sum"),
        "ha_quemada_catastro": ("ha_quemada", lambda s: sum(numero(v) for v in s)),
    }

    columnas = ["ventana", "municipio_plano", "municipio", "severidad", "rango"]
    if "divipola" in predios.columns:
        medidas["divipola"] = ("divipola", "first")
    por_ventana = predios.groupby(columnas, as_index=False).agg(**medidas)

    # En el acumulado cada predio entra con el inventario mas alto que se le
    # conocio y con la severidad de su ultima ventana: es la lectura satelital
    # mas reciente que se tiene de el, y clasificarlo en dos lo contaria dos
    # veces.
    ultimo = predios.sort_values("fecha_fin").groupby("sit", as_index=False).last()
    for especie in ESPECIES:
        maximos = predios.groupby("sit")[especie].max()
        ultimo[especie] = ultimo["sit"].map(maximos)
    ultimo["animales"] = ultimo[list(ESPECIES)].sum(axis=1)

    acumulado = ultimo.groupby(
        ["municipio_plano", "municipio", "severidad", "rango"], as_index=False
    ).agg(**medidas).assign(ventana=VENTANA_ACUMULADA)

    return pd.concat([por_ventana, acumulado], ignore_index=True)


# ---------------------------------------------------------------------------
# Cartografia: cicatrices y catalogo DIVIPOLA
# ---------------------------------------------------------------------------

# El municipio de cada cicatriz se resuelve por geometria y no por el campo de
# texto de la tabla: ese campo trae nombres sin tilde, abreviados y con
# caracteres rotos («Salda¥a», «Armero (guayabal)»), y ninguno cruza con
# DIVIPOLA. El punto interior del poligono si.
# La consulta se acota a la corrida que se esta publicando: el departamento que
# la produjo y sus fechas. observatorio.incendios es el deposito de todas las
# cicatrices que ha generado el proceso satelital -Tolima, Narino y las que
# vengan-, asi que sin este recorte publicar Narino arrastraba los 47 municipios
# del Tolima.
#
# El filtro va por `i.dpto`, que dice de que corrida salio el poligono, y no por
# el municipio que resuelve PostGIS. Es a proposito: la cicatriz que se desborda
# al departamento vecino pertenece a esta corrida y tiene que publicarse, con el
# municipio real que le corresponde.
SQL_CICATRICES = """
select m.mpio_cdpmp                        as divipola,
       m.mpio_cnmbr                        as municipio,
       m.dpto_ccdgo                        as dpto_ccdgo,
       m.dpto_cnmbr                        as departamento,
       i.ventana                           as ventana,
       min(i.periodo)                      as periodo,
       round(sum(i.area_ha_unica)::numeric, 2) as ha_cicatriz,
       count(*)                            as poligonos
from observatorio.incendios i
join observatorio.municipios m
  on st_contains(m.geom, st_transform(st_pointonsurface(i.geom), 4326))
where upper(translate(i.dpto, %(acentos)s, %(sinacentos)s)) = %(departamento)s
  and i.fecha_inicio_ventana::date >= %(desde)s
  and i.fecha_fin_ventana::date    <= %(hasta)s
group by 1, 2, 3, 4, 5
"""

# translate() no sabe de Unicode compuesto, asi que la pareja va explicita.
ACENTOS = "ÁÉÍÓÚÜÑáéíóúüñ"
SIN_ACENTOS = "AEIOUUNaeiouun"

SQL_CATALOGO = """
select mpio_cdpmp as divipola,
       mpio_cnmbr as municipio,
       dpto_ccdgo as dpto_ccdgo,
       dpto_cnmbr as departamento
from observatorio.municipios
where dpto_ccdgo = %(dpto)s
"""


def cicatrices_por_municipio(cur, departamento: str, desde: date, hasta: date) -> pd.DataFrame:
    """Cicatrices de esta corrida, agregadas al municipio que resuelve PostGIS."""
    cur.execute(SQL_CICATRICES, {
        "departamento": plano(departamento),
        "acentos": ACENTOS,
        "sinacentos": SIN_ACENTOS,
        "desde": desde.isoformat(),
        "hasta": hasta.isoformat(),
    })
    columnas = [c[0] for c in cur.description]
    marco = pd.DataFrame(cur.fetchall(), columns=columnas)
    if marco.empty:
        return marco
    marco["municipio_plano"] = marco["municipio"].map(plano)
    marco["ha_cicatriz"] = marco["ha_cicatriz"].map(float)

    # El acumulado suma: cada ventana trae area nueva, ya recortada contra lo
    # reportado antes, asi que las hectareas no se cuentan dos veces.
    acumulado = marco.groupby(
        ["divipola", "municipio", "municipio_plano", "dpto_ccdgo", "departamento"],
        as_index=False,
    ).agg(ha_cicatriz=("ha_cicatriz", "sum"),
          poligonos=("poligonos", "sum")).assign(ventana=VENTANA_ACUMULADA, periodo=None)
    return pd.concat([marco, acumulado], ignore_index=True)


def catalogo_divipola(cur, dpto: str) -> dict[str, dict]:
    cur.execute(SQL_CATALOGO, {"dpto": dpto})
    return {plano(f[1]): {"divipola": f[0], "municipio": f[1],
                          "dpto_ccdgo": f[2], "departamento": f[3]}
            for f in cur.fetchall()}


def catalogo_nacional(cur) -> dict[str, dict]:
    """Todos los municipios del pais, por codigo DIVIPOLA.

    Hace falta porque el operativo de un departamento alcanza terrenos del
    vecino: en Narino hay un predio en Florencia, Cauca. Buscarlo por nombre
    seria ademas ambiguo -hay dos Florencia en Colombia-, y por eso cuando el
    Excel trae el codigo se usa el codigo.
    """
    cur.execute(
        "select mpio_cdpmp, mpio_cnmbr, dpto_ccdgo, dpto_cnmbr from observatorio.municipios"
    )
    return {f[0]: {"divipola": f[0], "municipio": f[1],
                   "dpto_ccdgo": f[2], "departamento": f[3]}
            for f in cur.fetchall()}


def _referencia(fila, catalogo: dict, por_divipola: dict) -> dict | None:
    """Que municipio es esta fila, en orden de confianza.

    1. El que resolvio PostGIS con la geometria de la cicatriz. Es el mas
       seguro: sale de donde cae el poligono, no de como este escrito un nombre.
    2. El codigo DIVIPOLA que trae el Excel del geoproceso.
    3. El nombre, contra el catalogo del departamento del libro. Es el ultimo
       recurso porque un nombre puede repetirse entre departamentos.
    """
    if pd.notna(fila.get("divipola")) and fila.get("dpto_ccdgo") is not None             and pd.notna(fila.get("dpto_ccdgo")):
        return {"divipola": fila["divipola"], "municipio": fila["municipio"],
                "dpto_ccdgo": fila["dpto_ccdgo"], "departamento": fila["departamento"]}

    for clave in ("divipola", "divipola_cat"):
        codigo = fila.get(clave)
        if codigo is not None and pd.notna(codigo) and str(codigo) in por_divipola:
            return por_divipola[str(codigo)]

    return catalogo.get(fila["municipio_plano"])


# ---------------------------------------------------------------------------
# Escritura
# ---------------------------------------------------------------------------

SQL_BORRAR_MUNICIPIO = "delete from observatorio.incendios_municipio where evento = %(evento)s"
SQL_BORRAR_SEVERIDAD = "delete from observatorio.incendios_municipio_severidad where evento = %(evento)s"

SQL_INSERTAR_MUNICIPIO = """
insert into observatorio.incendios_municipio (
    evento, ventana, orden_ventana, periodo, fecha_inicio, fecha_fin,
    divipola, municipio, dpto_ccdgo, departamento,
    ha_cicatriz, poligonos,
    predios_sit, bovinos, bufalinos, equinos, porcinos, ovinos, caprinos, otros, animales,
    terrenos, ha_quemada_catastro, ha_terreno, actualizado
) values (
    %(evento)s, %(ventana)s, %(orden_ventana)s, %(periodo)s, %(fecha_inicio)s, %(fecha_fin)s,
    %(divipola)s, %(municipio)s, %(dpto_ccdgo)s, %(departamento)s,
    %(ha_cicatriz)s, %(poligonos)s,
    %(predios_sit)s, %(bovinos)s, %(bufalinos)s, %(equinos)s, %(porcinos)s,
    %(ovinos)s, %(caprinos)s, %(otros)s, %(animales)s,
    %(terrenos)s, %(ha_quemada_catastro)s, %(ha_terreno)s, now()
)
"""

SQL_INSERTAR_SEVERIDAD = """
insert into observatorio.incendios_municipio_severidad (
    evento, ventana, divipola, municipio, severidad, rango,
    predios_sit, bovinos, bufalinos, equinos, porcinos, ovinos, caprinos, otros,
    animales, ha_quemada_catastro, actualizado
) values (
    %(evento)s, %(ventana)s, %(divipola)s, %(municipio)s, %(severidad)s, %(rango)s,
    %(predios_sit)s, %(bovinos)s, %(bufalinos)s, %(equinos)s, %(porcinos)s,
    %(ovinos)s, %(caprinos)s, %(otros)s, %(animales)s, %(ha_quemada_catastro)s, now()
)
"""


def _orden(ventana: str, fechas: dict[str, date | None]) -> int:
    """Las ventanas se ordenan por fecha; el acumulado va siempre de ultimo."""
    if ventana == VENTANA_ACUMULADA:
        return 99
    inicio = fechas.get(ventana)
    return inicio.day if inicio else 0


def publicar(ruta: Path, evento: str, dpto: str) -> tuple[int, int]:
    log.info("leyendo %s", ruta.name)
    predios, terrenos, formato = leer(ruta)

    fechas_ini = {v: g["fecha_inicio"].min() for v, g in predios.groupby("ventana")}
    fechas_fin = {v: g["fecha_fin"].max() for v, g in predios.groupby("ventana")}
    periodos = {v: str(g["periodo"].iloc[0]) for v, g in predios.groupby("ventana")}

    municipal = agregar_municipal(predios, terrenos)
    severidad = agregar_severidad(predios)

    with conexion() as con:
        cur = con.cursor()

        catalogo = catalogo_divipola(cur, dpto)
        if not catalogo:
            raise LibroInesperado("observatorio.municipios no tiene el departamento %r" % dpto)
        por_divipola = catalogo_nacional(cur)
        # El nombre del departamento sale del catalogo, no del nombre del evento:
        # es el mismo que el proceso satelital escribe en la columna `dpto`.
        cur.execute(
            "select distinct dpto_cnmbr from observatorio.municipios where dpto_ccdgo = %s",
            (dpto,),
        )
        fila_dpto = cur.fetchone()
        nombre_dpto = fila_dpto[0] if fila_dpto else ""

        desde_evento = min(f for f in fechas_ini.values() if f)
        hasta_evento = max(f for f in fechas_fin.values() if f)
        cicatriz = cicatrices_por_municipio(cur, nombre_dpto, desde_evento, hasta_evento)
        if cicatriz.empty:
            raise LibroInesperado(
                "observatorio.incendios no tiene cicatrices de %s entre %s y %s. "
                "Cargue el shapefile primero con etl/cargar_cicatrices.py"
                % (nombre_dpto, desde_evento, hasta_evento)
            )

        # Union completa: un municipio puede tener cicatriz sin ningun predio
        # pecuario dentro, y otro puede tener predios afectados por una
        # cicatriz cuyo punto interior cayo en el municipio vecino. Los dos
        # tienen que salir en la tabla, o el mapa pierde afectacion.
        completo = cicatriz.merge(
            municipal,
            on=["ventana", "municipio_plano"],
            how="outer",
            suffixes=("", "_excel"),
        )

        # Los renglones que vienen de la cicatriz ya traen su DIVIPOLA, puesta
        # por PostGIS: el catalogo solo hace falta para los que llegan del
        # Excel con el nombre del municipio y nada mas.
        faltan_divipola = completo["divipola"].isna()
        sin_catalogo = sorted(
            n for n in completo.loc[faltan_divipola, "municipio_plano"].unique()
            if n and n not in catalogo
        )
        if sin_catalogo:
            log.warning("municipios del libro que no cruzan con DIVIPOLA y quedan fuera: %s",
                        ", ".join(sin_catalogo))

        # Una cicatriz puede desbordarse al departamento vecino. Se publica con
        # el municipio real que le puso PostGIS -no se descarta ni se fuerza al
        # departamento del libro-, porque las hectareas quemadas existieron.
        fuera = completo.loc[completo["dpto_ccdgo"].notna()
                             & (completo["dpto_ccdgo"] != dpto), "municipio"].dropna().unique()
        if len(fuera):
            log.info("cicatrices fuera del departamento %s: %s", dpto, ", ".join(sorted(fuera)))

        cur.execute(SQL_BORRAR_MUNICIPIO, {"evento": evento})
        cur.execute(SQL_BORRAR_SEVERIDAD, {"evento": evento})

        filas_municipio = 0
        for _, fila in completo.iterrows():
            referencia = _referencia(fila, catalogo, por_divipola)
            if not referencia:
                continue
            ventana = fila["ventana"]
            cur.execute(SQL_INSERTAR_MUNICIPIO, {
                "evento": evento,
                "ventana": ventana,
                "orden_ventana": _orden(ventana, fechas_ini),
                "periodo": periodos.get(ventana) or fila.get("periodo"),
                "fecha_inicio": fechas_ini.get(ventana) if ventana != VENTANA_ACUMULADA
                                else min(f for f in fechas_ini.values() if f),
                "fecha_fin": fechas_fin.get(ventana) if ventana != VENTANA_ACUMULADA
                             else max(f for f in fechas_fin.values() if f),
                "divipola": referencia["divipola"],
                "municipio": referencia["municipio"],
                "dpto_ccdgo": referencia["dpto_ccdgo"],
                "departamento": referencia["departamento"],
                "ha_cicatriz": round(numero(fila.get("ha_cicatriz")), 2),
                "poligonos": int(numero(fila.get("poligonos"))),
                "predios_sit": int(numero(fila.get("predios_sit"))),
                **{e: int(numero(fila.get(e))) for e in ESPECIES},
                "animales": int(numero(fila.get("animales"))),
                "terrenos": int(numero(fila.get("terrenos"))),
                "ha_quemada_catastro": round(numero(fila.get("ha_quemada_catastro")), 2),
                "ha_terreno": round(numero(fila.get("ha_terreno")), 2),
            })
            filas_municipio += 1

        filas_severidad = 0
        for _, fila in severidad.iterrows():
            referencia = _referencia(fila, catalogo, por_divipola)
            if not referencia:
                continue
            cur.execute(SQL_INSERTAR_SEVERIDAD, {
                "evento": evento,
                "ventana": fila["ventana"],
                "divipola": referencia["divipola"],
                "municipio": referencia["municipio"],
                "severidad": str(fila["severidad"]),
                "rango": str(fila["rango"]),
                "predios_sit": int(numero(fila["predios_sit"])),
                **{e: int(numero(fila[e])) for e in ESPECIES},
                "animales": int(numero(fila["animales"])),
                "ha_quemada_catastro": round(numero(fila["ha_quemada_catastro"]), 2),
            })
            filas_severidad += 1

        cur.close()

    return filas_municipio, filas_severidad


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("archivo", type=Path, help="Libro de Excel del cruce predial")
    parser.add_argument("--evento", default="incendios-tolima-2026-08",
                        help="Identificador del evento en la tabla de paso")
    parser.add_argument("--departamento", default="73",
                        help="Codigo DANE del departamento del libro (73 = Tolima)")
    args = parser.parse_args()

    if not args.archivo.exists():
        raise SystemExit("no existe %s" % args.archivo)

    log.info("publicando %s como evento %r", args.archivo.name, args.evento)
    try:
        municipios, severidades = publicar(args.archivo, args.evento, args.departamento)
    except LibroInesperado as error:
        raise SystemExit("el libro no tiene la forma esperada: %s" % error)
    finally:
        cerrar_pool()

    log.info("listo: %d filas municipales y %d de severidad", municipios, severidades)
    log.info("comprobar con: select * from observatorio.v_incendios_departamento;")


if __name__ == "__main__":
    main()
