# -*- coding: utf-8 -*-
"""Padrón georreferenciado del censo de vacunación.

Una fila por CODIGO_SIT. La coordenada es la más reciente que cae dentro
de Colombia (MGN 2024 del DANE). Si esa queda por fuera, se busca una
anterior; si ninguna cae, se prueba el signo de la longitud y solo se
acepta si el punto queda en el departamento o municipio del predio.
La ficha del ganadero sale de la vacunación más reciente.
Solo se exportan predios presentes en al menos uno de los ciclos elegidos.
Los animales se suman entre los RUV de cada ciclo elegido; para varios
ciclos, un predio puede tener cero en uno si aparece en otro.

El ciclo de negocio es la columna de texto ``ciclo`` (C1-2022, C2-2022…).
La columna entera CICLO no sirve para ordenar: en 2022 el 2 es C1 y el 3
es C2, y en 2025 el 1 es C1.

Uso:
    python georreferenciacion_censo.py --parquet RUTA --esquema
    python georreferenciacion_censo.py --parquet RUTA --ciclos C1-2025,C2-2025 ^
        --columnas CODIGO_SIT,TOTAL_BOVINOS,N_RUV --salida CARPETA --formato xlsx
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import traceback
import unicodedata
from datetime import datetime
from pathlib import Path

import polars as pl

PARQUET_DEFECTO = (
    r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural"
    r"\CONTRATO 20260191\NOVIEMBRE\GEOREFERENCIACION PREDIOS\consolidado.parquet"
)

# No vienen en el parquet: se calculan al armar el padrón.
VIRTUALES = {"N_RUV", "CICLO_GEOREFERENCIA", "NOTA_GEOREFERENCIA"}

ORDEN_FICHA = [
    "CODIGO_SIT",
    "LATITUD",
    "LONGITUD",
    "CICLO_GEOREFERENCIA",
    "NOTA_GEOREFERENCIA",
    "DEPARTAMENTO",
    "MUNICIPIO",
    "VEREDA",
    "GANADERO",
    "IDENTIFICACION_GANADERO",
    "CELULAR_GANADERO",
    "CORREO",
]
CAMPOS_FICHA = [
    "DEPARTAMENTO",
    "MUNICIPIO",
    "VEREDA",
    "GANADERO",
    "IDENTIFICACION_GANADERO",
    "CELULAR_GANADERO",
    "CORREO",
]
FICHA = set(ORDEN_FICHA)

# Dentro de un ciclo no se suman: son constantes o no son animales.
NO_SUMAR = {"CICLO", "AÑO", "FILA_ORIGEN", "LATITUD", "LONGITUD"}

PREFERIDO_CICLO = [
    "evento_ciclo_anterior",
    "evento_repetitividad",
    "clase_trayectoria",
    "TOTAL_ANIMALES_VACUNADOS_AFTOSA",
    "TOTAL_BOVINOS",
    "TOTAL_BUFALINOS",
    "TOTAL_OVINOS",
    "TOTAL_CAPRINOS",
    "TOTAL_EQUINOS",
    "TOTAL_PORCINOS",
    "TOTAL_OTROS",
    "N_RUV",
]

COLUMNAS_DEFECTO = ORDEN_FICHA + [
    "evento_ciclo_anterior",
    "evento_repetitividad",
    "clase_trayectoria",
    "TOTAL_ANIMALES_VACUNADOS_AFTOSA",
    "TOTAL_BOVINOS",
    "TOTAL_BUFALINOS",
    "TOTAL_OVINOS",
    "TOTAL_CAPRINOS",
    "TOTAL_EQUINOS",
    "TOTAL_PORCINOS",
    "TOTAL_OTROS",
    "N_RUV",
]

GRUPOS = [
    "Ubicación",
    "Ganadero",
    "Ciclo y trayectoria",
    "Bovinos",
    "Bufalinos",
    "Rabia",
    "Otras especies",
    "Otros",
]

_UBICACION = {
    "CODIGO_SIT",
    "LATITUD",
    "LONGITUD",
    "CICLO_GEOREFERENCIA",
    "NOTA_GEOREFERENCIA",
    "DEPARTAMENTO",
    "MUNICIPIO",
    "VEREDA",
    "PREDIO",
    "NOMBRE_PREDIO",
    "OEGA",
    "OFICINA_LOCAL",
    "ZLSV",
    "COORDINACION",
    "COORD_AJUSTE",
}
_GANADERO = {
    "GANADERO",
    "IDENTIFICACION_GANADERO",
    "CELULAR_GANADERO",
    "CORREO",
    "SEXO_GANADERO",
    "PROPIETARIO",
}
_CICLO = {
    "ciclo",
    "CICLO",
    "AÑO",
    "N_RUV",
    "evento_ciclo_anterior",
    "evento_repetitividad",
    "clase_trayectoria",
}

_PATRON_CICLO = re.compile(r"^C(\d+)-(\d{4})$", re.IGNORECASE)
_FECHA_VACIA = datetime(1900, 1, 1)
_LIMITE_FILAS_EXCEL = 1_048_575
_LIMITE_COLUMNAS_EXCEL = 16_384
_FORMATOS = {"xlsx", "csv", "parquet", "shp", "geojson", "kml", "gpkg"}
_ESPACIALES = {"shp", "geojson", "kml", "gpkg"}
_EXTENSIONES = {
    "xlsx": ".xlsx",
    "csv": ".csv",
    "parquet": ".parquet",
    "shp": ".shp",
    "geojson": ".geojson",
    "kml": ".kml",
    "gpkg": ".gpkg",
}
_SUFIJOS = {extension: formato for formato, extension in _EXTENSIONES.items()}
# El GPS de la frontera y el polígono del DANE se separan hasta un par de kilómetros.
_TOLERANCIA_LIMITE_KM = 2.0
_KM_POR_GRADO = 111.32
_DIRECTORIO_SHAPEFILE = Path(__file__).resolve().parent / "config" / "shapefile"
_ORIGEN_MGN = Path(
    r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural"
    r"\Mayra Personal\Ministerio de Agricultura\colombia\MGN2024_00_COLOMBIA\ADMINISTRATIVO"
)
_CAPAS_MGN: dict = {"pais": None, "departamentos": None, "municipios": None}
_ALIAS_DEPARTAMENTO = {
    "BOGOTA": "BOGOTA, D.C.",
    "BOGOTA D.C.": "BOGOTA, D.C.",
    "BOGOTA DC": "BOGOTA, D.C.",
    "BOGOTA, D.C.": "BOGOTA, D.C.",
    "BOGOTA, DC": "BOGOTA, D.C.",
    "SANTAFE DE BOGOTA": "BOGOTA, D.C.",
    "DISTRITO CAPITAL": "BOGOTA, D.C.",
    "SAN ANDRES": "ARCHIPIELAGO DE SAN ANDRES, PROVIDENCIA Y SANTA CATALINA",
    "SAN ANDRES Y PROVIDENCIA": "ARCHIPIELAGO DE SAN ANDRES, PROVIDENCIA Y SANTA CATALINA",
    "ARCHIPIELAGO DE SAN ANDRES": "ARCHIPIELAGO DE SAN ANDRES, PROVIDENCIA Y SANTA CATALINA",
    "GUAJIRA": "LA GUAJIRA",
    "VALLE": "VALLE DEL CAUCA",
    "NORTE SANTANDER": "NORTE DE SANTANDER",
}
_SCHEMA_COORDENADA = {
    "CODIGO_SIT": pl.Utf8,
    "LATITUD": pl.Float64,
    "LONGITUD": pl.Float64,
    "CICLO_GEOREFERENCIA": pl.Utf8,
    "NOTA_GEOREFERENCIA": pl.Utf8,
}


class ErrorGeorreferenciacion(Exception):
    """El archivo o las opciones no permiten armar el padrón."""


def clave_ciclo(texto: str) -> tuple[int, int, str]:
    """Orden cronológico a partir del texto C{n}-{año}. Lo que no cumple queda al final."""
    coincidencia = _PATRON_CICLO.match((texto or "").strip())
    if not coincidencia:
        return (9999, 9999, texto or "")
    return (int(coincidencia.group(2)), int(coincidencia.group(1)), texto)


def ordenar_ciclos(ciclos: list[str]) -> list[str]:
    vistos: list[str] = []
    ya: set[str] = set()
    for ciclo in ciclos:
        limpio = (ciclo or "").strip()
        if limpio and limpio not in ya:
            ya.add(limpio)
            vistos.append(limpio)
    return sorted(vistos, key=clave_ciclo)


def anio_de_ciclo(ciclo: str) -> int | None:
    coincidencia = _PATRON_CICLO.match((ciclo or "").strip())
    if not coincidencia:
        return None
    return int(coincidencia.group(2))


def normalizar_texto(valor: str | None) -> str:
    """Mayúsculas, sin tildes y con espacios simples, para comparar lugares."""
    if valor is None:
        return ""
    texto = unicodedata.normalize("NFKD", str(valor))
    texto = "".join(caracter for caracter in texto if not unicodedata.combining(caracter))
    return " ".join(texto.upper().split())


def grupo_columna(nombre: str) -> str:
    if nombre in _UBICACION:
        return "Ubicación"
    mayus = nombre.upper()
    if nombre in _GANADERO or "GANADERO" in mayus:
        return "Ganadero"
    if "RABIA" in mayus:
        return "Rabia"
    if nombre.startswith("TOTAL_ANIMALES") or nombre in _CICLO or "EVENTO" in mayus or "TRAYECTORIA" in mayus:
        return "Ciclo y trayectoria"
    if "BUFAL" in mayus:
        return "Bufalinos"
    if "BOVIN" in mayus:
        return "Bovinos"
    if any(pieza in mayus for pieza in ("OVINO", "CAPRINO", "EQUINO", "PORCINO", "OTROS", "OTRA ESPECIE")):
        return "Otras especies"
    return "Otros"


def cabe_en_excel(filas: int, columnas: int) -> bool:
    return filas <= _LIMITE_FILAS_EXCEL and columnas <= _LIMITE_COLUMNAS_EXCEL


def formatos_efectivos(formato: str, filas: int, columnas: int) -> tuple[list[str], str]:
    if formato == "xlsx" and not cabe_en_excel(filas, columnas):
        return (
            ["csv", "parquet"],
            "Excel no cabe (máximo 1.048.575 filas y 16.384 columnas). "
            "Se escribieron CSV y Parquet.",
        )
    return [formato], ""


def _informar(texto: str, porcentaje: int | None = None) -> None:
    print(texto, flush=True)
    if porcentaje is not None:
        print(f"@@progreso {int(porcentaje)} {texto}", flush=True)


def _collect(marco: pl.LazyFrame) -> pl.DataFrame:
    # ``last`` depende del orden. El motor automático puede pasar a streaming
    # y ese orden deja de ser el del sort.
    return marco.collect(engine="in-memory")


def _texto_util(columna: str) -> pl.Expr:
    texto = pl.col(columna).cast(pl.Utf8, strict=False)
    return texto.is_not_null() & (texto.str.strip_chars() != "")


def _marcar_orden(marco: pl.LazyFrame | pl.DataFrame) -> pl.LazyFrame | pl.DataFrame:
    columnas = set(marco.collect_schema().names()) if isinstance(marco, pl.LazyFrame) else set(marco.columns)
    if "FECHA_VACUNACION" in columnas:
        fecha = pl.col("FECHA_VACUNACION").cast(pl.Datetime("us"), strict=False)
    else:
        fecha = pl.lit(None, dtype=pl.Datetime("us"))
    if "FILA_ORIGEN" in columnas:
        fila = pl.col("FILA_ORIGEN").cast(pl.Int64, strict=False)
    else:
        fila = pl.lit(None, dtype=pl.Int64)
    anio = pl.col("ciclo").cast(pl.Utf8, strict=False).str.extract(r"(?i)^C(\d+)-(\d{4})$", 2).cast(pl.Int32, strict=False)
    numero = pl.col("ciclo").cast(pl.Utf8, strict=False).str.extract(r"(?i)^C(\d+)-(\d{4})$", 1).cast(pl.Int32, strict=False)
    return marco.with_columns(
        pl.col("CODIGO_SIT").cast(pl.Utf8, strict=False).str.strip_chars().alias("CODIGO_SIT"),
        pl.col("ciclo").cast(pl.Utf8, strict=False).str.strip_chars().alias("ciclo"),
        fecha.fill_null(_FECHA_VACIA).alias("_fecha"),
        fila.fill_null(-1).alias("_fila"),
        (anio.fill_null(0) * 100 + numero.fill_null(0)).alias("_orden"),
    ).filter(pl.col("CODIGO_SIT").is_not_null() & (pl.col("CODIGO_SIT") != ""))


def _es_numerico(tipo: pl.DataType) -> bool:
    return bool(getattr(tipo, "is_numeric", lambda: False)())


def _es_texto(tipo: pl.DataType) -> bool:
    base = tipo.base_type() if hasattr(tipo, "base_type") else tipo
    return base in (pl.String, pl.Categorical, pl.Utf8)


def _norm_expr(columna: str) -> pl.Expr:
    return (
        pl.col(columna)
        .cast(pl.Utf8, strict=False)
        .fill_null("")
        .str.normalize("NFKD")
        .str.replace_all(r"\p{M}", "")
        .str.to_uppercase()
        .str.replace_all(r"\s+", " ")
        .str.strip_chars()
    )


def _partir_valores(texto: str) -> list[str]:
    return [normalizar_texto(parte) for parte in texto.split(",") if normalizar_texto(parte)]


def _leer_esquema(ruta: Path) -> pl.Schema:
    if not ruta.is_file():
        raise ErrorGeorreferenciacion(f"No se encontró el parquet:\n{ruta}")
    return pl.scan_parquet(str(ruta)).collect_schema()


def _exigir_claves(esquema: pl.Schema) -> None:
    faltan = [nombre for nombre in ("CODIGO_SIT", "ciclo") if nombre not in esquema]
    if faltan:
        raise ErrorGeorreferenciacion(
            "El parquet no tiene las columnas " + " y ".join(faltan) + "."
        )


def filas_parquet(ruta: Path) -> int:
    import pyarrow.parquet as pq

    return int(pq.ParquetFile(ruta).metadata.num_rows)


def esquema_parquet(ruta: Path) -> dict:
    """Columnas, ciclos y lugares. Lee el esquema y una pasada de las tres columnas de filtro."""
    esquema = _leer_esquema(ruta)
    _exigir_claves(esquema)
    _informar("Leyendo ciclos y lugares del parquet…", 10)

    maestro: list[str] = []
    for nombre in list(ORDEN_FICHA) + list(esquema.names()) + ["N_RUV"]:
        if nombre in maestro:
            continue
        if nombre in esquema.names() or nombre in VIRTUALES:
            maestro.append(nombre)

    columnas = []
    for nombre in maestro:
        columnas.append(
            {
                "nombre": nombre,
                "grupo": grupo_columna(nombre),
                "defecto": nombre in COLUMNAS_DEFECTO,
                "totales": nombre != "NOTA_GEOREFERENCIA"
                and (nombre in FICHA or nombre == "N_RUV" or nombre.startswith("TOTAL_")),
            }
        )

    seleccion = ["ciclo"]
    if "DEPARTAMENTO" in esquema:
        seleccion.append("DEPARTAMENTO")
    if "MUNICIPIO" in esquema:
        seleccion.append("MUNICIPIO")
    lugares = _collect(
        pl.scan_parquet(str(ruta))
        .select([pl.col(nombre).cast(pl.Utf8, strict=False).alias(nombre) for nombre in seleccion])
        .filter(pl.col("ciclo").is_not_null() & (pl.col("ciclo").str.strip_chars() != ""))
        .unique()
    )
    ciclos = ordenar_ciclos(lugares.get_column("ciclo").drop_nulls().to_list())

    departamentos: list[str] = []
    pares: list[dict[str, str]] = []
    if "DEPARTAMENTO" in lugares.columns:
        departamentos = sorted(
            {
                valor.strip()
                for valor in lugares.get_column("DEPARTAMENTO").drop_nulls().to_list()
                if valor and valor.strip()
            },
            key=normalizar_texto,
        )
    if "DEPARTAMENTO" in lugares.columns and "MUNICIPIO" in lugares.columns:
        vistos: set[tuple[str, str]] = set()
        for departamento, municipio in lugares.select(["DEPARTAMENTO", "MUNICIPIO"]).iter_rows():
            if not departamento or not municipio:
                continue
            departamento = departamento.strip()
            municipio = municipio.strip()
            if not departamento or not municipio:
                continue
            llave = (departamento, municipio)
            if llave in vistos:
                continue
            vistos.add(llave)
            pares.append({"departamento": departamento, "municipio": municipio})
        pares.sort(key=lambda par: (normalizar_texto(par["departamento"]), normalizar_texto(par["municipio"])))

    return {
        "filas": filas_parquet(ruta),
        "ciclos": ciclos,
        "columnas": columnas,
        "grupos": GRUPOS,
        "departamentos": departamentos,
        "municipios": pares,
    }


def _ajustar_nombres(nombres: list[str], esquema: pl.Schema) -> list[str]:
    """Recupera el nombre real si al partir la lista se perdieron espacios del encabezado."""
    exactos = set(esquema.names())
    por_recorte: dict[str, str] = {}
    for nombre in esquema.names():
        por_recorte.setdefault(nombre.strip(), nombre)
    ajustados: list[str] = []
    ya: set[str] = set()
    for nombre in nombres:
        if nombre in exactos or nombre in VIRTUALES or nombre in {"ciclo", "AÑO"}:
            real = nombre
        elif nombre.strip() in exactos:
            real = nombre.strip()
        elif nombre.strip() in por_recorte:
            real = por_recorte[nombre.strip()]
        else:
            real = nombre.strip()
        if real not in ya:
            ya.add(real)
            ajustados.append(real)
    if "CODIGO_SIT" not in ya:
        ajustados.insert(0, "CODIGO_SIT")
    return ajustados


def _codigos_ciclos(ruta: Path, ciclos: list[str]) -> pl.DataFrame:
    """Predios con al menos un RUV en los ciclos solicitados."""
    return _collect(
        pl.scan_parquet(str(ruta))
        .select(
            pl.col("CODIGO_SIT").cast(pl.Utf8, strict=False).str.strip_chars().alias("CODIGO_SIT"),
            pl.col("ciclo").cast(pl.Utf8, strict=False).str.strip_chars().alias("ciclo"),
        )
        .filter(pl.col("ciclo").is_in(ciclos) & pl.col("CODIGO_SIT").is_not_null() & (pl.col("CODIGO_SIT") != ""))
        .select("CODIGO_SIT")
        .unique()
    )


def _proyeccion_ficha(ruta: Path, esquema: pl.Schema, codigos: pl.DataFrame) -> pl.DataFrame:
    pedidas = [
        "CODIGO_SIT",
        "ciclo",
        "FECHA_VACUNACION",
        "FILA_ORIGEN",
        "LATITUD",
        "LONGITUD",
        *CAMPOS_FICHA,
    ]
    presentes = [nombre for nombre in pedidas if nombre in esquema]
    return _collect(
        _marcar_orden(pl.scan_parquet(str(ruta)).select(presentes))
        .join(codigos.lazy(), on="CODIGO_SIT", how="semi")
        .sort(["CODIGO_SIT", "_orden", "_fecha", "_fila"])
    )


def _ficha_de(ordenado: pl.DataFrame) -> pl.DataFrame:
    """Último ganadero y, si un dato de esa fila viene vacío, el anterior no vacío."""
    if "GANADERO" in ordenado.columns:
        ancla = (
            ordenado.filter(_texto_util("GANADERO"))
            .sort(["CODIGO_SIT", "_orden", "_fecha", "_fila"])
            .group_by("CODIGO_SIT", maintain_order=True)
            .agg(
                pl.col("_orden").last().alias("_ancla_orden"),
                pl.col("_fecha").last().alias("_ancla_fecha"),
                pl.col("_fila").last().alias("_ancla_fila"),
            )
        )
        unido = ordenado.join(ancla, on="CODIGO_SIT", how="left")
        previos = (
            unido.filter(
                pl.col("_ancla_orden").is_null()
                | (pl.col("_orden") < pl.col("_ancla_orden"))
                | (
                    (pl.col("_orden") == pl.col("_ancla_orden"))
                    & (
                        (pl.col("_fecha") < pl.col("_ancla_fecha"))
                        | (
                            (pl.col("_fecha") == pl.col("_ancla_fecha"))
                            & (pl.col("_fila") <= pl.col("_ancla_fila"))
                        )
                    )
                )
            )
            .sort(["CODIGO_SIT", "_orden", "_fecha", "_fila"])
        )
    else:
        previos = ordenado

    agregados = []
    for campo in CAMPOS_FICHA:
        if campo in previos.columns:
            agregados.append(
                pl.col(campo).filter(_texto_util(campo)).last().cast(pl.Utf8, strict=False).str.strip_chars().alias(campo)
            )
    if agregados:
        ficha = previos.group_by("CODIGO_SIT", maintain_order=True).agg(agregados)
    else:
        ficha = previos.select("CODIGO_SIT").unique(maintain_order=True)
    for campo in CAMPOS_FICHA:
        if campo not in ficha.columns:
            ficha = ficha.with_columns(pl.lit(None, dtype=pl.Utf8).alias(campo))
    return ficha


def _alias_departamento(nombre: str) -> str:
    return _ALIAS_DEPARTAMENTO.get(nombre, nombre)


def _asegurar_mgn() -> None:
    """Copia el MGN 2024 a config/shapefile si el proyecto todavía no lo tiene."""
    _DIRECTORIO_SHAPEFILE.mkdir(parents=True, exist_ok=True)
    faltan = [
        nombre
        for nombre in ("MGN_ADM_DPTO_POLITICO", "MGN_ADM_MPIO_GRAFICO")
        if not (_DIRECTORIO_SHAPEFILE / f"{nombre}.shp").is_file()
    ]
    if not faltan:
        return
    if not _ORIGEN_MGN.is_dir():
        raise ErrorGeorreferenciacion(
            "Falta la capa del DANE en config/shapefile y tampoco está en\n"
            f"{_ORIGEN_MGN}"
        )
    for nombre in faltan:
        origenes = list(_ORIGEN_MGN.glob(f"{nombre}.*"))
        if not origenes:
            raise ErrorGeorreferenciacion(
                f"No está {_ORIGEN_MGN / (nombre + '.shp')}"
            )
        for origen in origenes:
            shutil.copy2(origen, _DIRECTORIO_SHAPEFILE / origen.name)


def _leer_capa_mgn(nombre: str):
    import geopandas as gpd

    _asegurar_mgn()
    ruta = _DIRECTORIO_SHAPEFILE / nombre
    if not ruta.is_file():
        raise ErrorGeorreferenciacion(f"No está la capa del DANE:\n{ruta}")
    capa = gpd.read_file(ruta)
    if capa.crs is not None and capa.crs.to_epsg() != 4326:
        capa = capa.to_crs(4326)
    return capa


def _departamentos_mgn():
    if _CAPAS_MGN["departamentos"] is None:
        _informar("Leyendo departamentos del DANE (MGN 2024)…")
        capa = _leer_capa_mgn("MGN_ADM_DPTO_POLITICO.shp")
        if "dpto_cnmbr" not in capa.columns:
            raise ErrorGeorreferenciacion(
                "La capa de departamentos no tiene el campo dpto_cnmbr."
            )
        _CAPAS_MGN["departamentos"] = capa[["dpto_cnmbr", "geometry"]].copy()
    return _CAPAS_MGN["departamentos"]


def _municipios_mgn():
    if _CAPAS_MGN["municipios"] is None:
        _informar("Leyendo municipios del DANE (MGN 2024)…")
        capa = _leer_capa_mgn("MGN_ADM_MPIO_GRAFICO.shp")
        faltan = [campo for campo in ("dpto_cnmbr", "mpio_cnmbr") if campo not in capa.columns]
        if faltan:
            raise ErrorGeorreferenciacion(
                "La capa de municipios no tiene " + " y ".join(faltan) + "."
            )
        _CAPAS_MGN["municipios"] = capa[["dpto_cnmbr", "mpio_cnmbr", "geometry"]].copy()
    return _CAPAS_MGN["municipios"]


def geometria_colombia():
    """Unión de los departamentos del MGN. El borde cuenta como Colombia."""
    if _CAPAS_MGN["pais"] is None:
        from shapely import union_all

        departamentos = _departamentos_mgn()
        _CAPAS_MGN["pais"] = union_all(departamentos.geometry.to_numpy())
    return _CAPAS_MGN["pais"]


def _indice_lugares(departamentos, municipios) -> dict:
    por_departamento = {}
    for nombre, geometria in zip(departamentos["dpto_cnmbr"], departamentos.geometry):
        por_departamento[_alias_departamento(normalizar_texto(nombre))] = geometria
    por_municipio: dict[tuple[str, str], object] = {}
    por_nombre: dict[str, list] = {}
    if municipios is not None and len(municipios):
        for departamento, municipio, geometria in zip(
            municipios["dpto_cnmbr"], municipios["mpio_cnmbr"], municipios.geometry
        ):
            llave_departamento = _alias_departamento(normalizar_texto(departamento))
            llave_municipio = normalizar_texto(municipio)
            por_municipio[(llave_departamento, llave_municipio)] = geometria
            por_nombre.setdefault(llave_municipio, []).append(geometria)
    return {
        "departamento": por_departamento,
        "municipio": por_municipio,
        "municipio_solo": por_nombre,
    }


def _poligonos_del_lugar(departamento: str, municipio: str, indice: dict):
    llave_departamento = _alias_departamento(normalizar_texto(departamento))
    llave_municipio = normalizar_texto(municipio)
    poligono_departamento = indice["departamento"].get(llave_departamento) if llave_departamento else None
    poligono_municipio = None
    if llave_municipio and llave_departamento:
        poligono_municipio = indice["municipio"].get((llave_departamento, llave_municipio))
    if poligono_municipio is None and llave_municipio and poligono_departamento is None:
        opciones = indice["municipio_solo"].get(llave_municipio, [])
        if len(opciones) == 1:
            poligono_municipio = opciones[0]
    return poligono_departamento, poligono_municipio


def _dentro_de_colombia(longitudes, latitudes, pais) -> list[bool]:
    from shapely import covers, distance, points

    if len(longitudes) == 0:
        return []
    import numpy as np

    geometrias = points(longitudes, latitudes)
    dentro = [bool(valor) for valor in np.atleast_1d(covers(pais, geometrias))]
    faltan = [indice for indice, cabe in enumerate(dentro) if not cabe]
    if not faltan:
        return dentro
    distancias = np.atleast_1d(distance(geometrias[faltan], pais))
    for indice, metros in zip(faltan, distancias):
        if float(metros) <= 1e-8:
            dentro[indice] = True
    return dentro


def _kilometros(punto, poligono) -> float:
    from shapely import distance

    return float(distance(punto, poligono)) * _KM_POR_GRADO


def _mover_adentro(punto, poligono):
    """Deja el punto justo adentro del polígono, del lado de la frontera más cercana."""
    from shapely.geometry import LineString
    from shapely.ops import nearest_points

    if poligono.covers(punto):
        return punto
    # En la frontera el rayo hacia el centro a veces sale del polígono.
    # Un buffer corto recorta solo el borde cercano y de ahí se toma un punto interior.
    alcance = (_kilometros(punto, poligono) * 1000 + 25) / 111_320
    pedazo = poligono.intersection(punto.buffer(alcance))
    if not pedazo.is_empty:
        candidato = pedazo.representative_point()
        if poligono.covers(candidato):
            return candidato
    borde = nearest_points(poligono, punto)[0]
    interior = poligono.representative_point()
    linea = LineString([borde, interior])
    largo = linea.length
    if largo == 0:
        return None
    for metros in (15, 40, 100, 250):
        fraccion = (metros / 111_320) / largo
        if fraccion >= 1:
            continue
        candidato = linea.interpolate(fraccion, normalized=True)
        if poligono.covers(candidato):
            return candidato
    return None


def _corregir_fuera(fila: dict, indice: dict) -> dict | None:
    """Prueba el signo de la longitud y, si sigue afuera, acercar el punto al municipio."""
    from shapely.geometry import Point

    latitud = float(fila["LATITUD"])
    longitud = float(fila["LONGITUD"])
    poligono_departamento, poligono_municipio = _poligonos_del_lugar(
        fila.get("DEPARTAMENTO"), fila.get("MUNICIPIO"), indice
    )
    if longitud > 0:
        corregido = Point(-abs(longitud), latitud)
        if any(
            poligono is not None and poligono.covers(corregido)
            for poligono in (poligono_departamento, poligono_municipio)
        ):
            return {
                "LATITUD": latitud,
                "LONGITUD": -abs(longitud),
                "ciclo": fila.get("ciclo"),
                "NOTA_GEOREFERENCIA": "signo de la longitud",
            }
    punto = Point(longitud, latitud)
    opciones = []
    if poligono_municipio is not None:
        if poligono_municipio.covers(punto):
            return {
                "LATITUD": latitud,
                "LONGITUD": longitud,
                "ciclo": fila.get("ciclo"),
                "NOTA_GEOREFERENCIA": None,
            }
        kilometros = _kilometros(punto, poligono_municipio)
        if kilometros <= _TOLERANCIA_LIMITE_KM:
            opciones.append((0, kilometros, poligono_municipio, "acercada al municipio"))
    if poligono_departamento is not None:
        if poligono_departamento.covers(punto):
            return {
                "LATITUD": latitud,
                "LONGITUD": longitud,
                "ciclo": fila.get("ciclo"),
                "NOTA_GEOREFERENCIA": None,
            }
        kilometros = _kilometros(punto, poligono_departamento)
        if kilometros <= _TOLERANCIA_LIMITE_KM:
            opciones.append((1, kilometros, poligono_departamento, "acercada al departamento"))
    if not opciones:
        return None
    _orden, kilometros, poligono, nota = sorted(opciones)[0]
    movido = _mover_adentro(punto, poligono)
    if movido is None:
        return None
    return {
        "LATITUD": float(movido.y),
        "LONGITUD": float(movido.x),
        "ciclo": fila.get("ciclo"),
        "NOTA_GEOREFERENCIA": f"{nota}, a {kilometros:.1f} km",
    }


def _texto_revision(conteo: dict[str, int]) -> str:
    def _predios(numero: int, singular: str, plural: str) -> str:
        return f"{numero} predio {singular}" if numero == 1 else f"{numero} predios {plural}"

    partes = []
    if conteo["anteriores"]:
        partes.append(
            _predios(conteo["anteriores"], "usó", "usaron")
            + " una coordenada anterior porque la más reciente caía fuera de Colombia."
        )
    if conteo["signo"]:
        partes.append(
            _predios(conteo["signo"], "se corrigió", "se corrigieron")
            + " con el signo de la longitud y quedó en su departamento o municipio."
            if conteo["signo"] == 1
            else _predios(conteo["signo"], "se corrigió", "se corrigieron")
            + " con el signo de la longitud y quedaron en su departamento o municipio."
        )
    if conteo["acercadas"]:
        partes.append(
            _predios(conteo["acercadas"], "estaba", "estaban")
            + f" a menos de {_TOLERANCIA_LIMITE_KM:.0f} km de su municipio o departamento "
            "y se acercó al límite para que el punto quede en Colombia."
            if conteo["acercadas"] == 1
            else _predios(conteo["acercadas"], "estaba", "estaban")
            + f" a menos de {_TOLERANCIA_LIMITE_KM:.0f} km de su municipio o departamento "
            "y se acercaron al límite para que el punto quede en Colombia."
        )
    if conteo["sin_coordenada"]:
        partes.append(
            _predios(conteo["sin_coordenada"], "quedó", "quedaron")
            + " sin coordenada: ninguna caía en Colombia ni, al corregir el signo, "
            "en su departamento o municipio."
        )
    return " ".join(partes)


def resolver_coordenadas(
    validas: pl.DataFrame, pais, departamentos, municipios=None
) -> tuple[pl.DataFrame, str]:
    """Elige, por predio, la coordenada más reciente que queda en Colombia."""
    vacio = pl.DataFrame(schema=_SCHEMA_COORDENADA)
    if validas.is_empty():
        return vacio, ""
    marco = validas.sort(["CODIGO_SIT", "_orden", "_fecha", "_fila"])
    ultimas = marco.group_by("CODIGO_SIT", maintain_order=True).agg(pl.all().last())
    dentro = _dentro_de_colombia(
        ultimas["LONGITUD"].to_list(), ultimas["LATITUD"].to_list(), pais
    )
    ultimas = ultimas.with_columns(pl.Series("_dentro", dentro))
    buenas = ultimas.filter(pl.col("_dentro")).select(
        pl.col("CODIGO_SIT").cast(pl.Utf8),
        pl.col("LATITUD").cast(pl.Float64),
        pl.col("LONGITUD").cast(pl.Float64),
        pl.col("ciclo").cast(pl.Utf8, strict=False).alias("CICLO_GEOREFERENCIA"),
        pl.lit(None, dtype=pl.Utf8).alias("NOTA_GEOREFERENCIA"),
    )
    malos = ultimas.filter(~pl.col("_dentro"))
    conteo = {"anteriores": 0, "signo": 0, "acercadas": 0, "sin_coordenada": 0}
    if malos.is_empty():
        return buenas, ""

    codigos = malos["CODIGO_SIT"].to_list()
    historia = marco.filter(pl.col("CODIGO_SIT").is_in(codigos)).sort(
        ["CODIGO_SIT", "_orden", "_fecha", "_fila"]
    )
    historia = historia.with_columns(
        pl.Series(
            "_dentro",
            _dentro_de_colombia(historia["LONGITUD"].to_list(), historia["LATITUD"].to_list(), pais),
        )
    )
    anteriores = (
        historia.filter(pl.col("_dentro"))
        .group_by("CODIGO_SIT", maintain_order=True)
        .agg(pl.all().last())
        .select(
            pl.col("CODIGO_SIT").cast(pl.Utf8),
            pl.col("LATITUD").cast(pl.Float64),
            pl.col("LONGITUD").cast(pl.Float64),
            pl.col("ciclo").cast(pl.Utf8, strict=False).alias("CICLO_GEOREFERENCIA"),
            pl.lit("coordenada anterior", dtype=pl.Utf8).alias("NOTA_GEOREFERENCIA"),
        )
    )
    conteo["anteriores"] = anteriores.height
    ya = set(anteriores["CODIGO_SIT"].to_list())
    pendientes = [codigo for codigo in codigos if codigo not in ya]
    reparados: list[dict] = []
    indice = None
    if pendientes:
        if municipios is None:
            municipios = _municipios_mgn()
        indice = _indice_lugares(departamentos, municipios)
    for codigo in pendientes:
        filas = list(
            historia.filter(pl.col("CODIGO_SIT") == codigo)
            .sort(["_orden", "_fecha", "_fila"])
            .iter_rows(named=True)
        )
        elegido = None
        for fila in reversed(filas):
            elegido = _corregir_fuera(fila, indice)
            if elegido is not None:
                break
        if elegido is None:
            reparados.append(
                {
                    "CODIGO_SIT": codigo,
                    "LATITUD": None,
                    "LONGITUD": None,
                    "CICLO_GEOREFERENCIA": None,
                    "NOTA_GEOREFERENCIA": "sin coordenada en Colombia",
                }
            )
            conteo["sin_coordenada"] += 1
            continue
        nota = elegido["NOTA_GEOREFERENCIA"] or ""
        if nota.startswith("signo"):
            conteo["signo"] += 1
        elif nota.startswith("acercada"):
            conteo["acercadas"] += 1
        reparados.append(
            {
                "CODIGO_SIT": codigo,
                "LATITUD": elegido["LATITUD"],
                "LONGITUD": elegido["LONGITUD"],
                "CICLO_GEOREFERENCIA": elegido["ciclo"],
                "NOTA_GEOREFERENCIA": elegido["NOTA_GEOREFERENCIA"],
            }
        )

    partes = [buenas]
    if anteriores.height:
        partes.append(anteriores)
    if reparados:
        partes.append(pl.DataFrame(reparados, schema=_SCHEMA_COORDENADA))
    aviso = _texto_revision(conteo)
    if aviso:
        _informar(aviso)
    return pl.concat(partes, how="vertical"), aviso


def _coordenadas_de(ordenado: pl.DataFrame) -> tuple[pl.DataFrame, str]:
    """Coordenada más reciente que cae en Colombia. Ningún eje puede ser cero."""
    vacio = ordenado.select("CODIGO_SIT").unique(maintain_order=True).with_columns(
        pl.lit(None, dtype=pl.Float64).alias("LATITUD"),
        pl.lit(None, dtype=pl.Float64).alias("LONGITUD"),
        pl.lit(None, dtype=pl.Utf8).alias("CICLO_GEOREFERENCIA"),
        pl.lit(None, dtype=pl.Utf8).alias("NOTA_GEOREFERENCIA"),
    )
    if "LATITUD" not in ordenado.columns or "LONGITUD" not in ordenado.columns:
        return vacio, ""
    latitud = pl.col("LATITUD").cast(pl.Float64, strict=False)
    longitud = pl.col("LONGITUD").cast(pl.Float64, strict=False)
    validas = ordenado.filter(
        latitud.is_not_null()
        & longitud.is_not_null()
        & latitud.is_finite()
        & longitud.is_finite()
        & (latitud != 0)
        & (longitud != 0)
    )
    for nombre in ("DEPARTAMENTO", "MUNICIPIO", "ciclo"):
        if nombre not in validas.columns:
            validas = validas.with_columns(pl.lit(None, dtype=pl.Utf8).alias(nombre))
    if validas.is_empty():
        return vacio, ""
    _informar("Revisando que las coordenadas caigan en Colombia…")
    return resolver_coordenadas(validas, geometria_colombia(), _departamentos_mgn())


def _filtrar_lugar(marco: pl.DataFrame, departamento: str, municipio: str) -> pl.DataFrame:
    if departamento:
        valores = _partir_valores(departamento)
        if valores:
            marco = marco.filter(_norm_expr("DEPARTAMENTO").is_in(valores))
    if municipio:
        valores = _partir_valores(municipio)
        if valores:
            marco = marco.filter(_norm_expr("MUNICIPIO").is_in(valores))
    return marco


def _clasificar(seleccion: list[str], esquema: pl.Schema) -> tuple[list[str], list[str], list[str], bool]:
    """Separa las columnas del ciclo en sumas, textos y otros (fechas, CICLO entero)."""
    suma: list[str] = []
    texto: list[str] = []
    constantes: list[str] = []
    for nombre in seleccion:
        if nombre in FICHA or nombre in {"N_RUV", "ciclo", "AÑO"}:
            continue
        if nombre not in esquema:
            raise ErrorGeorreferenciacion(f"La columna {nombre} no está en el parquet.")
        tipo = esquema[nombre]
        if _es_numerico(tipo) and nombre not in NO_SUMAR:
            suma.append(nombre)
        elif _es_texto(tipo):
            texto.append(nombre)
        else:
            constantes.append(nombre)
    return suma, texto, constantes, "N_RUV" in seleccion


def _animales_ciclo(
    ruta: Path,
    esquema: pl.Schema,
    ciclo: str,
    suma: list[str],
    texto: list[str],
    constantes: list[str],
    con_conteo: bool,
    sufijo: str,
) -> pl.DataFrame:
    pedidas = ["CODIGO_SIT", "ciclo", "FECHA_VACUNACION", "FILA_ORIGEN", *suma, *texto, *constantes]
    presentes: list[str] = []
    for nombre in pedidas:
        if nombre in esquema and nombre not in presentes:
            presentes.append(nombre)
    marcado = _marcar_orden(pl.scan_parquet(str(ruta)).select(presentes)).filter(pl.col("ciclo") == ciclo)
    if texto or constantes:
        marcado = marcado.sort(["CODIGO_SIT", "_orden", "_fecha", "_fila"])
    agregados: list[pl.Expr] = []
    for nombre in suma:
        agregados.append(pl.col(nombre).fill_null(0).sum().alias(f"{nombre}{sufijo}"))
    for nombre in texto:
        agregados.append(
            pl.col(nombre)
            .filter(_texto_util(nombre))
            .last()
            .cast(pl.Utf8, strict=False)
            .str.strip_chars()
            .alias(f"{nombre}{sufijo}")
        )
    for nombre in constantes:
        agregados.append(pl.col(nombre).drop_nulls().last().alias(f"{nombre}{sufijo}"))
    if con_conteo:
        agregados.append(pl.len().alias(f"N_RUV{sufijo}"))
    if not agregados:
        return pl.DataFrame({"CODIGO_SIT": pl.Series([], dtype=pl.Utf8)})
    return _collect(marcado.group_by("CODIGO_SIT", maintain_order=True).agg(agregados))


def _en_orden_ciclo(nombres: list[str]) -> list[str]:
    preferidos = [nombre for nombre in PREFERIDO_CICLO if nombre in nombres]
    resto = [nombre for nombre in nombres if nombre not in preferidos]
    return preferidos + resto


def resolver_destino(salida: Path, ciclos: list[str], formato: str, momento: datetime) -> tuple[Path, str]:
    sufijo = salida.suffix.lower()
    if sufijo in _SUFIJOS and not salida.is_dir():
        salida.parent.mkdir(parents=True, exist_ok=True)
        return salida, _SUFIJOS[sufijo]
    salida.mkdir(parents=True, exist_ok=True)
    extension = _EXTENSIONES[formato]
    etiqueta = "_".join(ciclos)
    base = f"georreferenciacion_censo_{etiqueta}_{momento:%Y%m%d}"
    destino = salida / f"{base}{extension}"
    if destino.exists():
        destino = salida / f"{base}_{momento:%H%M%S}{extension}"
    return destino, formato


def acortar_campos_shapefile(nombres: list[str]) -> dict[str, str]:
    """El shapefile solo admite 10 caracteres por campo. Los nombres repetidos se distinguen."""
    usados: set[str] = set()
    mapa: dict[str, str] = {}
    for nombre in nombres:
        if nombre == "geometry":
            continue
        limpio = re.sub(r"[^A-Z0-9_]", "", normalizar_texto(nombre).replace(" ", "_"))
        if not limpio or limpio[0].isdigit():
            limpio = f"C_{limpio}"
        base = (limpio or "CAMPO")[:10]
        candidato = base
        consecutivo = 1
        while candidato in usados:
            extra = str(consecutivo)
            candidato = f"{base[: 10 - len(extra)]}{extra}"
            consecutivo += 1
        usados.add(candidato)
        mapa[nombre] = candidato
    return mapa


def _formatos_texto(columnas: list[str]) -> dict[str, str]:
    formatos = {}
    for nombre in columnas:
        mayus = nombre.upper()
        if (
            nombre == "CODIGO_SIT"
            or nombre.startswith("CODIGO_SIT")
            or "IDENTIFICACION" in mayus
            or "CELULAR" in mayus
            or nombre in {"CORREO"}
            or nombre.startswith("CORREO")
            or "PREDIAL" in mayus
            or "CATASTRAL" in mayus
            or mayus in {"CODIGO", "CODIGO_CATASTRAL"}
        ):
            formatos[nombre] = "@"
    return formatos


def _filtro_coordenada() -> pl.Expr:
    latitud = pl.col("LATITUD").cast(pl.Float64, strict=False)
    longitud = pl.col("LONGITUD").cast(pl.Float64, strict=False)
    return (
        latitud.is_not_null()
        & longitud.is_not_null()
        & latitud.is_finite()
        & longitud.is_finite()
        & (latitud != 0)
        & (longitud != 0)
    )


def _preparar_tabla_espacial(marco: pl.DataFrame) -> pl.DataFrame:
    """Fechas y booleanos pasan a texto o entero: el shapefile y el KML no los guardan bien."""
    expresiones = []
    for nombre, tipo in marco.schema.items():
        base = tipo.base_type()
        if base in (pl.Datetime, pl.Date, pl.Time, pl.Duration):
            expresiones.append(pl.col(nombre).cast(pl.Utf8, strict=False).alias(nombre))
        elif base == pl.Boolean:
            expresiones.append(pl.col(nombre).cast(pl.Int8, strict=False).alias(nombre))
    if expresiones:
        return marco.with_columns(expresiones)
    return marco


def _a_capa(marco: pl.DataFrame):
    import geopandas as gpd

    if "LATITUD" not in marco.columns or "LONGITUD" not in marco.columns:
        raise ErrorGeorreferenciacion(
            "La capa espacial necesita latitud y longitud. "
            "Márquelas en las columnas o use las columnas por defecto."
        )
    utiles = marco.filter(_filtro_coordenada())
    omitidos = marco.height - utiles.height
    if utiles.is_empty():
        raise ErrorGeorreferenciacion(
            "Ningún predio tiene coordenada válida. No se puede armar la capa."
        )
    tabla = _preparar_tabla_espacial(utiles).to_pandas()
    capa = gpd.GeoDataFrame(
        tabla,
        geometry=gpd.points_from_xy(tabla["LONGITUD"], tabla["LATITUD"]),
        crs="EPSG:4326",
    )
    return capa, omitidos


def _escribir_capa(capa, destino: Path, formato: str) -> list[Path]:
    escritos = [destino]
    if formato == "shp":
        mapa = acortar_campos_shapefile([nombre for nombre in capa.columns if nombre != "geometry"])
        acortados = [original for original, corto in mapa.items() if original != corto]
        capa = capa.rename(columns=mapa)
        capa.to_file(destino, driver="ESRI Shapefile", encoding="UTF-8")
        if acortados:
            equivalencia = destino.with_name(f"{destino.stem}_campos.csv")
            lineas = ["campo_original;campo_shapefile"]
            lineas.extend(f"{original};{mapa[original]}" for original in mapa)
            equivalencia.write_text("\n".join(lineas) + "\n", encoding="utf-8-sig")
            escritos.append(equivalencia)
    elif formato == "geojson":
        capa.to_file(destino, driver="GeoJSON")
    elif formato == "kml":
        if "Name" not in capa.columns and "CODIGO_SIT" in capa.columns:
            capa = capa.copy()
            capa.insert(0, "Name", capa["CODIGO_SIT"])
        capa.to_file(destino, driver="LIBKML")
    else:
        capa.to_file(destino, driver="GPKG", layer="predios")
    return escritos


def escribir_padron(marco: pl.DataFrame, destino: Path, formato: str) -> tuple[list[Path], str, int]:
    if formato in _ESPACIALES:
        capa, omitidos = _a_capa(marco)
        escritos = _escribir_capa(capa, destino, formato)
        aviso = ""
        if omitidos:
            aviso = (
                f"La capa tiene {len(capa)} puntos en WGS84 (EPSG:4326). "
                f"Se omitieron {omitidos} predios sin coordenada válida."
            )
        if formato == "shp" and len(escritos) > 1:
            aviso = (
                f"{aviso} En el shapefile los nombres de campo se acortaron a "
                "10 caracteres; la equivalencia está en el CSV."
            ).strip()
        for ruta in escritos:
            _informar(f"Escrito: {ruta}")
        if aviso:
            _informar(aviso)
        return escritos, aviso, len(capa)

    formatos, aviso = formatos_efectivos(formato, marco.height, marco.width)
    escritos: list[Path] = []
    for elegido in formatos:
        ruta = destino if elegido == formato and not aviso else destino.with_suffix(_EXTENSIONES[elegido])
        if elegido == "xlsx":
            marco.write_excel(
                ruta,
                worksheet="predios",
                autofit=False,
                float_precision=8,
                autofilter=True,
                freeze_panes="B2",
                header_format={"bold": True},
                column_formats=_formatos_texto(marco.columns) or None,
            )
        elif elegido == "csv":
            marco.write_csv(
                ruta,
                separator=";",
                include_bom=True,
                decimal_comma=True,
                null_value="",
            )
        else:
            marco.write_parquet(ruta)
        escritos.append(ruta)
        _informar(f"Escrito: {ruta}")
    if aviso:
        _informar(aviso)
    return escritos, aviso, marco.height


def _columnas_pedidas(texto: str | None) -> list[str]:
    if texto is None or not texto.strip():
        return list(COLUMNAS_DEFECTO)
    pedidas: list[str] = []
    ya: set[str] = set()
    for parte in texto.split(","):
        nombre = parte.strip()
        if nombre and nombre not in ya:
            ya.add(nombre)
            pedidas.append(nombre)
    if not pedidas:
        return list(COLUMNAS_DEFECTO)
    if "CODIGO_SIT" not in ya:
        pedidas.insert(0, "CODIGO_SIT")
    return pedidas


def exportar(
    ruta_parquet: Path,
    ciclos: list[str],
    columnas: list[str] | None = None,
    salida: Path | None = None,
    formato: str = "xlsx",
    departamento: str = "",
    municipio: str = "",
    momento: datetime | None = None,
) -> dict:
    """Arma el padrón y lo escribe. Devuelve filas, columnas, archivos y un aviso si lo hay."""
    momento = momento or datetime.now()
    formato = formato.lower().strip()
    if formato not in _FORMATOS:
        raise ErrorGeorreferenciacion(
            "El formato debe ser xlsx, csv, parquet, shp, geojson, kml o gpkg."
        )
    if salida is None:
        raise ErrorGeorreferenciacion("Falta la ruta de salida.")

    esquema = _leer_esquema(ruta_parquet)
    _exigir_claves(esquema)
    seleccion = _ajustar_nombres(
        list(COLUMNAS_DEFECTO) if columnas is None else list(columnas),
        esquema,
    )
    ciclos = ordenar_ciclos(ciclos)
    if not ciclos:
        raise ErrorGeorreferenciacion("Elija al menos un ciclo.")

    _informar("Revisando los ciclos del parquet…", 5)
    disponibles = ordenar_ciclos(
        _collect(
            pl.scan_parquet(str(ruta_parquet))
            .select(pl.col("ciclo").cast(pl.Utf8, strict=False).str.strip_chars().alias("ciclo"))
            .filter(pl.col("ciclo").is_not_null() & (pl.col("ciclo") != ""))
            .unique()
        ).get_column("ciclo").to_list()
    )
    desconocidos = [ciclo for ciclo in ciclos if ciclo not in set(disponibles)]
    if desconocidos:
        raise ErrorGeorreferenciacion(
            "No están en el parquet: "
            + ", ".join(desconocidos)
            + ". Ciclos disponibles: "
            + ", ".join(disponibles)
            + "."
        )

    suma, texto, constantes, con_conteo = _clasificar(seleccion, esquema)
    por_ciclo = _en_orden_ciclo(
        [
            nombre
            for nombre in seleccion
            if nombre not in FICHA and nombre not in {"ciclo", "AÑO"}
        ]
    )

    _informar("Identificando predios presentes en los ciclos elegidos…", 12)
    codigos = _codigos_ciclos(ruta_parquet, ciclos)
    _informar("Armando la ficha del ganadero y la última coordenada…", 15)
    ordenado = _proyeccion_ficha(ruta_parquet, esquema, codigos)
    ficha = _ficha_de(ordenado)
    coordenadas, aviso_coordenadas = _coordenadas_de(ordenado)
    del ordenado

    base = ficha.join(coordenadas, on="CODIGO_SIT", how="left")
    base = _filtrar_lugar(base, departamento, municipio)

    varios = len(ciclos) > 1
    relleno: list[str] = []

    for indice, ciclo in enumerate(ciclos):
        porcentaje = 35 + int(50 * (indice / max(len(ciclos), 1)))
        _informar(f"Sumando animales de {ciclo}…", porcentaje)
        sufijo = f"__{ciclo}" if varios else ""
        animales = _animales_ciclo(
            ruta_parquet, esquema, ciclo, suma, texto, constantes, con_conteo, sufijo
        )
        if animales.width > 1:
            base = base.join(animales, on="CODIGO_SIT", how="left")
        for nombre in suma:
            relleno.append(f"{nombre}{sufijo}")
        if con_conteo:
            relleno.append(f"N_RUV{sufijo}")
        if varios:
            if "ciclo" in seleccion:
                base = base.with_columns(pl.lit(ciclo).alias(f"ciclo{sufijo}"))
            if "AÑO" in seleccion:
                base = base.with_columns(pl.lit(anio_de_ciclo(ciclo)).alias(f"AÑO{sufijo}"))

    if relleno:
        base = base.with_columns([pl.col(nombre).fill_null(0) for nombre in relleno if nombre in base.columns])

    if not varios:
        base = base.with_columns(
            pl.lit(ciclos[0]).alias("ciclo"),
            pl.lit(anio_de_ciclo(ciclos[0])).alias("AÑO"),
        )

    finales = ["CODIGO_SIT"]
    for nombre in ORDEN_FICHA:
        if nombre != "CODIGO_SIT" and nombre in seleccion and nombre in base.columns:
            finales.append(nombre)
    if formato in _ESPACIALES:
        faltan = [
            nombre
            for nombre in ("LATITUD", "LONGITUD")
            if nombre not in finales and nombre in base.columns
        ]
        for desplazamiento, nombre in enumerate(faltan):
            finales.insert(1 + desplazamiento, nombre)
    if not varios:
        finales.extend(["ciclo", "AÑO"])
        for nombre in por_ciclo:
            alias = nombre
            if alias in base.columns and alias not in finales:
                finales.append(alias)
    else:
        for ciclo in ciclos:
            sufijo = f"__{ciclo}"
            if "ciclo" in seleccion:
                finales.append(f"ciclo{sufijo}")
            if "AÑO" in seleccion:
                finales.append(f"AÑO{sufijo}")
            for nombre in por_ciclo:
                finales.append(f"{nombre}{sufijo}")

    presentes = [nombre for nombre in finales if nombre in base.columns]
    padrón = base.select(presentes).sort("CODIGO_SIT")

    _informar(f"Escribiendo {padrón.height} predios…", 90)
    destino, formato_real = resolver_destino(salida, ciclos, formato, momento)
    archivos, aviso, escritos = escribir_padron(padrón, destino, formato_real)
    aviso = " ".join(parte for parte in (aviso_coordenadas, aviso) if parte)
    resultado = {
        "filas": escritos,
        "columnas": padrón.columns,
        "archivos": [str(ruta) for ruta in archivos],
        "aviso": aviso,
    }
    print("@@resultado " + json.dumps(resultado, ensure_ascii=False), flush=True)
    _informar(f"Listo: {escritos} predios y {padrón.width} columnas.", 100)
    return resultado


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Exporta el padrón georreferenciado del censo de vacunación, una fila por CODIGO_SIT."
    )
    parser.add_argument("--parquet", required=True, help="Ruta del consolidado en parquet.")
    parser.add_argument("--esquema", action="store_true", help="Imprime ciclos y columnas, y no exporta.")
    parser.add_argument("--ciclos", default="", help="Ciclos separados por coma, por ejemplo C1-2025,C2-2025.")
    parser.add_argument("--columnas", default="", help="Columnas separadas por coma. Vacío usa las de defecto.")
    parser.add_argument("--salida", default="", help="Carpeta o archivo de salida.")
    parser.add_argument(
        "--formato",
        default="xlsx",
        choices=["xlsx", "csv", "parquet", "shp", "geojson", "kml", "gpkg"],
    )
    parser.add_argument("--departamento", default="", help="Filtro sobre la ficha vigente. Vacío: todo el país.")
    parser.add_argument("--municipio", default="", help="Filtro sobre la ficha vigente.")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    try:
        ruta = Path(args.parquet)
        if args.esquema:
            esquema = esquema_parquet(ruta)
            print("@@esquema " + json.dumps(esquema, ensure_ascii=False), flush=True)
            _informar(
                f"{esquema['filas']} filas, {len(esquema['ciclos'])} ciclos.",
                100,
            )
            return 0
        if not args.salida:
            raise ErrorGeorreferenciacion("Falta --salida.")
        exportar(
            ruta,
            [parte.strip() for parte in args.ciclos.split(",") if parte.strip()],
            _columnas_pedidas(args.columnas) if args.columnas.strip() else None,
            Path(args.salida),
            args.formato,
            args.departamento,
            args.municipio,
        )
        return 0
    except ErrorGeorreferenciacion as exc:
        print(f"ERROR: {exc}", flush=True)
        return 1
    except Exception:
        print("ERROR TÉCNICO (traceback completo):", flush=True)
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
