"""Clima mensual del Observatorio: descarga los meses nuevos y actualiza los Excel.

Reúne en un solo proceso lo que antes exigía abrir tres ventanas distintas:

  1. Revisa qué meses hay en disco y cuál es el último que publicó cada fuente.
  2. Descarga y recorta a Colombia solo los meses que falten.
  3. Regenera los Excel fijos municipal, departamental y del censo bovino con
     la serie mensual, la normal 1991-2020 y la anomalía.

Todo vive bajo una sola carpeta base (la de siempre):

    <base>/tif precipitacion/rasters_colombia/chirps-v2.0.AAAA.MM.tif
    <base>/tif temperatura/rasters_colombia/tmax/CHIRTS-ERA5.monthly_Tmax.AAAA.MM.tif
    <base>/tif temperatura/rasters_colombia/tmin/CHIRTS-ERA5.monthly_Tmin.AAAA.MM.tif
    <base>/tif radiacion solar/rasters_colombia/ssrd_era5land/ERA5Land_ssrd_AAAA_MM_Colombia.tif
    <base>/RESULTADOS CLIMA/Municipal | Departamental | Censo bovino/

Los Excel se recalculan completos desde los GeoTIFF en cada corrida. Es rápido
porque el cruce municipio-píxel se calcula una sola vez por malla, y así un
raster que la fuente corrija queda reflejado sin pasos extra. La versión
anterior de cada Excel se guarda en la subcarpeta «anteriores».

Radiación solar: TerraClimate solo publica años completos (2026 sale en 2027),
así que la actualización mensual usa ERA5-Land (Copernicus), gratuito con una
cuenta y clave personal. La herramienta TerraClimate sigue disponible aparte.

Uso (lo lanza el panel «Clima mensual» del Centro de Procesos):
    python clima_mensual.py estado [--base CARPETA] [--sin-red]
    python clima_mensual.py actualizar [--base CARPETA]
        [--variables precipitacion,tmax,tmin,radiacion]
        [--salidas municipio,departamento,censo] [--censo ARCHIVO]
        [--sin-descarga]
"""

from __future__ import annotations

import argparse
import calendar
import json
import os
import re
import sys
import traceback
import urllib.error
import urllib.request
import warnings
import zipfile
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path


def configurar_entorno_geoespacial() -> None:
    """Usa las bases PROJ/GDAL de rasterio y no las de PostGIS.

    PostgreSQL deja PROJ_LIB apuntando a un proj.db viejo y entonces EPSG:4326
    «no existe». Mismo arreglo que el resto de herramientas del Observatorio.
    """
    import importlib.util

    especificacion = importlib.util.find_spec("rasterio")
    if especificacion is None or especificacion.origin is None:
        return
    paquete = Path(especificacion.origin).resolve().parent
    proj = paquete / "proj_data"
    gdal = paquete / "gdal_data"
    if proj.is_dir():
        os.environ["PROJ_LIB"] = str(proj)
        os.environ["PROJ_DATA"] = str(proj)
    if gdal.is_dir():
        os.environ["GDAL_DATA"] = str(gdal)


configurar_entorno_geoespacial()

DIRECTORIO_SCRIPT = Path(__file__).resolve().parent
DIRECTORIO_SHAPEFILES = DIRECTORIO_SCRIPT / "config" / "shapefile"
RUTA_MUNICIPIOS = DIRECTORIO_SHAPEFILES / "MGN_ADM_MPIO_GRAFICO.shp"
RUTA_DEPARTAMENTOS = DIRECTORIO_SHAPEFILES / "MGN_ADM_DPTO_POLITICO.shp"

CARPETA_BASE_DEFECTO = Path(r"D:\min noviembre\codigo chips raster")
CARPETA_RESULTADOS = "RESULTADOS CLIMA"

# Padrón del censo bovino: es la única base que trae, para los 599.985
# CODIGO SIT, el DIVIPOLA ya cruzado y la coordenada validada (fuente_precip =
# punto | municipio). Se usa solo por esas columnas, no por su precipitación.
CENSO_DEFECTO = Path(
    r"C:\Users\mayay\OneDrive - Ministerio de Agricultura y Desarrollo Rural"
    r"\Mayra Personal\Ministerio de Agricultura\CHIRPS\precipitacion"
    r"\precipitacion_chirps_MEDIANA_predios_bovinos.parquet"
)

ANIO_INICIO = 1991
NORMAL_DESDE, NORMAL_HASTA = 1991, 2020
# La serie por predio arranca en 2008, como los parquet que ya existían:
# 600 mil predios × cada mes desde 1991 ya no cabe cómodo en memoria.
ANIO_INICIO_CENSO = 2008
MESES_ANOMALIA = 12
NODATA = -9999.0
AGENTE = "USPL-Observatorio-ClimaMensual/1.0"

MESES = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
    "agosto", "septiembre", "octubre", "noviembre", "diciembre",
]
MESES_CORTOS = [m[:3] for m in MESES]

# ERA5-Land en Copernicus Climate Data Store
DATASET_ERA5LAND = "reanalysis-era5-land-monthly-means"
URL_API_CDS = "https://cds.climate.copernicus.eu/api"
URL_CATALOGO_ERA5LAND = (
    "https://cds.climate.copernicus.eu/api/catalogue/v1/collections/"
    + DATASET_ERA5LAND
)
URL_LICENCIA_ERA5LAND = (
    "https://cds.climate.copernicus.eu/datasets/"
    + DATASET_ERA5LAND
    + "?tab=download"
)
RUTA_CDSAPIRC = Path.home() / ".cdsapirc"


@dataclass(frozen=True)
class Variable:
    id: str
    titulo: str
    archivo: str          # nombre base de los Excel
    carpeta: str          # subcarpeta de la base
    rasters: str          # carpeta de los GeoTIFF dentro de `carpeta`
    patron: str           # nombre del GeoTIFF, con grupos (año, mes)
    unidad: str
    fuente: str
    total_anual: str      # "suma" | "media" para la columna anual de la normal
    anomalia: str         # "porcentaje" de la normal | "diferencia" con ella
    escala: tuple[float, float, float]   # bajo, centro, alto del semáforo
    colores: tuple[str, str]             # color bajo, color alto
    nota: str


VARIABLES: dict[str, Variable] = {
    "precipitacion": Variable(
        id="precipitacion",
        titulo="Precipitación",
        archivo="precipitacion",
        carpeta="tif precipitacion",
        rasters="rasters_colombia",
        patron=r"chirps-v2\.0\.(\d{4})\.(\d{2})\.tif",
        unidad="mm/mes",
        fuente="CHIRPS 2.0 · Climate Hazards Center (UCSB) · 0,05° (~5 km)",
        total_anual="suma",
        anomalia="porcentaje",
        escala=(40.0, 100.0, 160.0),
        colores=("#A0522D", "#2E75B6"),
        nota="Lluvia acumulada en el mes.",
    ),
    "tmax": Variable(
        id="tmax",
        titulo="Temperatura máxima",
        archivo="temperatura_maxima",
        carpeta="tif temperatura",
        rasters="rasters_colombia/tmax",
        patron=r"CHIRTS-ERA5\.monthly_Tmax\.(\d{4})\.(\d{2})\.tif",
        unidad="°C",
        fuente="CHIRTS-ERA5 · Climate Hazards Center (UCSB) · 0,05° (~5 km)",
        total_anual="media",
        anomalia="diferencia",
        escala=(-2.0, 0.0, 2.0),
        colores=("#2E75B6", "#C0392B"),
        nota="Promedio de las máximas diarias del mes, no el extremo absoluto.",
    ),
    "tmin": Variable(
        id="tmin",
        titulo="Temperatura mínima",
        archivo="temperatura_minima",
        carpeta="tif temperatura",
        rasters="rasters_colombia/tmin",
        patron=r"CHIRTS-ERA5\.monthly_Tmin\.(\d{4})\.(\d{2})\.tif",
        unidad="°C",
        fuente="CHIRTS-ERA5 · Climate Hazards Center (UCSB) · 0,05° (~5 km)",
        total_anual="media",
        anomalia="diferencia",
        escala=(-2.0, 0.0, 2.0),
        colores=("#2E75B6", "#C0392B"),
        nota="Promedio de las mínimas diarias del mes.",
    ),
    "radiacion": Variable(
        id="radiacion",
        titulo="Radiación solar acumulada",
        archivo="radiacion_solar",
        carpeta="tif radiacion solar",
        rasters="rasters_colombia/ssrd_era5land",
        patron=r"ERA5Land_ssrd_(\d{4})_(\d{2})_Colombia\.tif",
        unidad="kWh/m²/mes",
        fuente="ERA5-Land · Copernicus / ECMWF · 0,1° (~9 km)",
        total_anual="suma",
        anomalia="porcentaje",
        escala=(80.0, 100.0, 120.0),
        colores=("#5B7DB1", "#E8A33D"),
        nota=(
            "Radiación solar de onda corta que llega a la superficie (ssrd), "
            "acumulada en el mes. 1 kWh/m² = 3,6 MJ/m². Se usa la media "
            "mensual de las 00:00 UTC, que ECMWF recomienda porque el producto "
            "mensual estándar tuvo un error en los acumulados entre "
            "sep-2022 y feb-2024."
        ),
    ),
}

NIVELES = {
    "municipio": ("Municipal", "municipal"),
    "departamento": ("Departamental", "departamental"),
}
CARPETA_CENSO = "Censo bovino"


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------
def log(mensaje: str = "") -> None:
    print(mensaje, flush=True)


def progreso(porcentaje: float, texto: str) -> None:
    """Línea que el panel convierte en barra de avance (no se muestra en el log)."""
    print(f"@@progreso {int(max(0, min(100, porcentaje)))} {texto}", flush=True)


def etiqueta_mes(periodo: tuple[int, int]) -> str:
    return f"{periodo[0]}-{periodo[1]:02d}"


def columna_mes(periodo: tuple[int, int]) -> str:
    """Nombre de columna AAAA_mes, el mismo que leen las demás herramientas."""
    return f"{periodo[0]}_{MESES[periodo[1] - 1]}"


def rango_meses(desde: tuple[int, int], hasta: tuple[int, int]) -> list[tuple[int, int]]:
    anio, mes = desde
    salida = []
    while (anio, mes) <= hasta:
        salida.append((anio, mes))
        mes += 1
        if mes == 13:
            anio, mes = anio + 1, 1
    return salida


def mes_anterior(hoy: date | None = None) -> tuple[int, int]:
    hoy = hoy or date.today()
    return (hoy.year, hoy.month - 1) if hoy.month > 1 else (hoy.year - 1, 12)


def carpeta_resultados(base: Path) -> Path:
    return Path(base) / CARPETA_RESULTADOS


def carpeta_rasters(base: Path, variable: Variable) -> Path:
    return Path(base) / variable.carpeta / variable.rasters


def meses_locales(base: Path, variable: Variable) -> dict[tuple[int, int], Path]:
    """GeoTIFF de la variable en disco, por (año, mes).

    Solo mira la carpeta exacta (no subcarpetas) y exige el nombre completo, de
    modo que .aux.xml, temporales de descarga y copias sueltas no se cuelan.
    """
    carpeta = carpeta_rasters(base, variable)
    if not carpeta.is_dir():
        return {}
    patron = re.compile(variable.patron, re.IGNORECASE)
    encontrados = {}
    for ruta in carpeta.iterdir():
        coincidencia = patron.fullmatch(ruta.name)
        if coincidencia and ruta.is_file():
            periodo = (int(coincidencia.group(1)), int(coincidencia.group(2)))
            if periodo[0] >= ANIO_INICIO and 1 <= periodo[1] <= 12:
                encontrados[periodo] = ruta
    return dict(sorted(encontrados.items()))


# ---------------------------------------------------------------------------
# Último mes publicado por cada fuente
# ---------------------------------------------------------------------------
def url_fuente(variable: Variable, periodo: tuple[int, int]) -> str:
    anio, mes = periodo
    if variable.id == "precipitacion":
        from descargar_chirps import url_descarga

        return url_descarga(anio, f"{mes:02d}")
    from temperatura_chirts_era5 import url_descarga

    return url_descarga(variable.id, anio, f"{mes:02d}")


def _url_existe(url: str) -> bool:
    solicitud = urllib.request.Request(url, method="HEAD", headers={"User-Agent": AGENTE})
    try:
        with urllib.request.urlopen(solicitud, timeout=25) as respuesta:
            return respuesta.status == 200
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            return False
        raise


def ultimo_publicado(variable: Variable) -> tuple[int, int] | None:
    """Último mes que la fuente ya tiene disponible para descargar."""
    if variable.id == "radiacion":
        solicitud = urllib.request.Request(URL_CATALOGO_ERA5LAND, headers={"User-Agent": AGENTE})
        with urllib.request.urlopen(solicitud, timeout=25) as respuesta:
            datos = json.load(respuesta)
        fin = datos["extent"]["temporal"]["interval"][0][1]
        return int(fin[:4]), int(fin[5:7])

    # CHIRPS y CHIRTS-ERA5 publican un archivo por mes: se prueba hacia atrás
    # desde el mes pasado hasta encontrar el primero que exista.
    periodo = mes_anterior()
    for _ in range(18):
        if _url_existe(url_fuente(variable, periodo)):
            return periodo
        anio, mes = periodo
        periodo = (anio, mes - 1) if mes > 1 else (anio - 1, 12)
    return None


# ---------------------------------------------------------------------------
# Clave de Copernicus (ERA5-Land)
# ---------------------------------------------------------------------------
def clave_copernicus_configurada() -> bool:
    if os.environ.get("CDSAPI_KEY"):
        return True
    try:
        texto = RUTA_CDSAPIRC.read_text(encoding="utf-8")
    except OSError:
        return False
    return re.search(r"^\s*key\s*:\s*\S+", texto, re.MULTILINE) is not None


# ---------------------------------------------------------------------------
# Descargas
# ---------------------------------------------------------------------------
def descargar_faltantes(
    base: Path,
    variable: Variable,
    hasta: tuple[int, int],
    avance,
) -> int:
    """Baja los meses entre 1991-01 y `hasta` que no estén en disco."""
    from recorte_colombia import bbox_colombia

    locales = meses_locales(base, variable)
    faltantes = [p for p in rango_meses((ANIO_INICIO, 1), hasta) if p not in locales]
    if not faltantes:
        log(f"   {variable.titulo}: no hay meses nuevos por descargar.")
        return 0

    destino = carpeta_rasters(base, variable)
    destino.mkdir(parents=True, exist_ok=True)
    log(
        f"   {variable.titulo}: faltan {len(faltantes)} mes(es) "
        f"({etiqueta_mes(faltantes[0])} a {etiqueta_mes(faltantes[-1])}). "
        f"Se guardan en {destino}"
    )
    bbox = bbox_colombia()

    if variable.id == "radiacion":
        return descargar_era5land(destino, faltantes, bbox, avance)

    total = len(faltantes)
    for indice, periodo in enumerate(faltantes, start=1):
        avance(indice / total, f"Descargando {variable.titulo} {etiqueta_mes(periodo)}")
        anio, mes = periodo[0], f"{periodo[1]:02d}"
        if variable.id == "precipitacion":
            from descargar_chirps import (
                descargar_y_descomprimir,
                nombre_archivo_gz,
                nombre_archivo_tif,
                url_descarga,
            )

            descargar_y_descomprimir(
                url_descarga(anio, mes),
                str(destino / nombre_archivo_gz(anio, mes)),
                str(destino / nombre_archivo_tif(anio, mes)),
                True,
                bbox,
            )
        else:
            from temperatura_chirts_era5 import Tarea, descargar_y_recortar

            descargar_y_recortar(
                Tarea(variable.id, anio, mes),
                Path(base) / variable.carpeta,
                bbox,
                lambda: False,
            )
        log(f"      ✓ {etiqueta_mes(periodo)}")
    return total


def _lotes_era5land(faltantes: list[tuple[int, int]]) -> list[tuple[list[int], list[int]]]:
    """Agrupa en pocas solicitudes: Copernicus cruza años × meses de cada una."""
    por_anio: dict[int, list[int]] = {}
    for anio, mes in faltantes:
        por_anio.setdefault(anio, []).append(mes)
    completos = sorted(a for a, meses in por_anio.items() if len(meses) == 12)
    lotes = [
        (completos[i:i + 12], list(range(1, 13)))
        for i in range(0, len(completos), 12)
    ]
    lotes += [
        ([anio], sorted(meses))
        for anio, meses in sorted(por_anio.items())
        if len(meses) < 12
    ]
    return lotes


def descargar_era5land(destino: Path, faltantes, bbox, avance) -> int:
    if not clave_copernicus_configurada():
        raise RuntimeError(
            "Falta la clave de Copernicus. Regístrese gratis en "
            "https://cds.climate.copernicus.eu, copie su clave (token) en la "
            "sección «Clave de Copernicus» del panel Clima mensual y acepte la "
            f"licencia de ERA5-Land en {URL_LICENCIA_ERA5LAND}"
        )
    import cdsapi

    minx, miny, maxx, maxy = bbox
    # Norte, oeste, sur, este, ajustado a la malla de 0,1° de ERA5-Land
    area = [
        round(_techo(maxy, 0.1), 1),
        round(_piso(minx, 0.1), 1),
        round(_piso(miny, 0.1), 1),
        round(_techo(maxx, 0.1), 1),
    ]
    pedidos = set(faltantes)
    lotes = _lotes_era5land(faltantes)
    cliente = cdsapi.Client(quiet=True, progress=False)
    escritos = 0
    for indice, (anios, meses) in enumerate(lotes, start=1):
        rotulo = f"{anios[0]}" if len(anios) == 1 else f"{anios[0]}-{anios[-1]}"
        avance((indice - 1) / len(lotes), f"Copernicus: solicitud {indice}/{len(lotes)} ({rotulo})")
        log(
            f"      Solicitud {indice}/{len(lotes)} a Copernicus ({rotulo}). "
            "Puede quedar en cola varios minutos."
        )
        temporal = destino / f"era5land_ssrd_{rotulo}.descarga.nc"
        peticion = {
            "product_type": ["monthly_averaged_reanalysis_by_hour_of_day"],
            "variable": ["surface_solar_radiation_downwards"],
            "year": [str(a) for a in anios],
            "month": [f"{m:02d}" for m in meses],
            "time": ["00:00"],
            "area": area,
            "data_format": "netcdf",
            "download_format": "unarchived",
        }
        try:
            try:
                cliente.retrieve(DATASET_ERA5LAND, peticion, str(temporal))
            except Exception as exc:
                texto = str(exc)
                if "licen" in texto.lower() or "403" in texto:
                    raise RuntimeError(
                        "Copernicus rechazó la descarga: falta aceptar la licencia "
                        f"de ERA5-Land. Ábrala en {URL_LICENCIA_ERA5LAND} (al final "
                        "del formulario) con su usuario y vuelva a intentar.\n"
                        f"Detalle: {texto}"
                    ) from exc
                raise
            nuevos = convertir_era5land(temporal, destino, pedidos)
            escritos += nuevos
            log(f"      ✓ {nuevos} mes(es) convertidos a GeoTIFF")
        finally:
            temporal.unlink(missing_ok=True)
    return escritos


def _piso(valor: float, paso: float) -> float:
    import math

    return math.floor(valor / paso) * paso


def _techo(valor: float, paso: float) -> float:
    import math

    return math.ceil(valor / paso) * paso


def _fecha_cf(valor: float, unidades: str) -> tuple[int, int]:
    """Convierte un tiempo CF («seconds since 1970-01-01») en (año, mes)."""
    from datetime import timedelta

    coincidencia = re.match(r"\s*(\w+)\s+since\s+(\d{4}-\d{1,2}-\d{1,2})", unidades or "")
    if not coincidencia:
        raise ValueError(f"Unidades de tiempo no reconocidas en el NetCDF: {unidades!r}")
    paso = {
        "seconds": 1, "second": 1, "s": 1,
        "minutes": 60, "minute": 60,
        "hours": 3600, "hour": 3600, "h": 3600,
        "days": 86400, "day": 86400, "d": 86400,
    }[coincidencia.group(1).lower()]
    anio, mes, dia = (int(x) for x in coincidencia.group(2).split("-"))
    instante = datetime(anio, mes, dia) + timedelta(seconds=float(valor) * paso)
    return instante.year, instante.month


def convertir_era5land(netcdf: Path, destino: Path, pedidos: set) -> int:
    """Separa el NetCDF por mes y lo deja como GeoTIFF en kWh/m²/mes.

    En la media mensual de ERA5-Land el acumulado es diario (J/m² por día), así
    que el total del mes es valor × días del mes; / 3,6e6 pasa a kWh/m².
    """
    import numpy as np
    import rasterio

    if zipfile.is_zipfile(netcdf):
        with zipfile.ZipFile(netcdf) as comprimido:
            nombre = next(n for n in comprimido.namelist() if n.endswith(".nc"))
            extraido = netcdf.with_suffix(".extraido.nc")
            extraido.write_bytes(comprimido.read(nombre))
        netcdf.unlink(missing_ok=True)
        extraido.replace(netcdf)

    escritos = 0
    with rasterio.open(f'NETCDF:"{netcdf}":ssrd') as src:
        generales = src.tags()
        for banda in range(1, src.count + 1):
            etiquetas = src.tags(banda)
            clave = next(
                (k for k in etiquetas if re.fullmatch(r"NETCDF_DIM_(valid_time|time)", k)),
                None,
            )
            if clave is None:
                raise ValueError("El NetCDF de ERA5-Land no trae la dimensión de tiempo.")
            dimension = clave[len("NETCDF_DIM_"):]
            periodo = _fecha_cf(float(etiquetas[clave]), generales.get(f"{dimension}#units", ""))
            if periodo not in pedidos:
                continue
            datos = src.read(banda, masked=True).astype("float64")
            escala = float(src.scales[banda - 1] or 1.0)
            desplazamiento = float(src.offsets[banda - 1] or 0.0)
            dias = calendar.monthrange(*periodo)[1]
            kwh = (datos * escala + desplazamiento) * dias / 3.6e6
            arreglo = np.ma.filled(kwh, np.nan).astype("float32")
            arreglo[~np.isfinite(arreglo)] = NODATA

            salida = destino / f"ERA5Land_ssrd_{periodo[0]}_{periodo[1]:02d}_Colombia.tif"
            temporal = salida.with_name(salida.name + ".part")
            perfil = {
                "driver": "GTiff",
                "height": src.height,
                "width": src.width,
                "count": 1,
                "dtype": "float32",
                "crs": "EPSG:4326",
                "transform": src.transform,
                "nodata": NODATA,
                "compress": "deflate",
                "predictor": 3,
            }
            with rasterio.open(temporal, "w", **perfil) as dst:
                dst.write(arreglo, 1)
                dst.update_tags(
                    producto="ERA5-Land monthly averaged reanalysis by hour of day (00 UTC)",
                    variable="surface_solar_radiation_downwards (ssrd)",
                    unidades="kWh/m2/mes",
                    conversion="J/m2 por dia x dias del mes / 3.6e6",
                    fuente=URL_LICENCIA_ERA5LAND,
                )
            os.replace(temporal, salida)
            escritos += 1
    return escritos


# ---------------------------------------------------------------------------
# Cruce raster → municipio / departamento / predio
# ---------------------------------------------------------------------------
def leer_raster(ruta: Path):
    """Valores planos, máscara de válidos y firma de la malla."""
    import numpy as np
    import rasterio

    with rasterio.open(ruta) as src:
        datos = src.read(1).astype("float64").ravel()
        nodata = src.nodata
        # Coeficientes exactos: redondearlos corre los bordes de píxel y un
        # predio sobre el límite cae en la celda vecina.
        malla = (src.width, src.height, tuple(src.transform)[:6])
    validos = np.isfinite(datos)
    if nodata is not None:
        validos &= datos != nodata
    return datos, validos, malla


class IndiceZonal:
    """Qué píxeles de una malla caen dentro de cada unidad administrativa.

    Equivale a la media zonal de rasterstats (centro de píxel), pero se calcula
    una vez y luego cada mes es un bincount de milisegundos. Las unidades sin
    ningún centro de píxel válido (islas, municipios diminutos) usan todos los
    píxeles que tocan, igual que el rescate de las herramientas anteriores.
    """

    def __init__(self, geometrias, malla):
        import numpy as np
        from affine import Affine
        from rasterio import features

        ancho, alto, coeficientes = malla
        self.forma = (alto, ancho)
        self.transform = Affine(*coeficientes)
        self.geometrias = list(geometrias)
        self.n = len(self.geometrias)
        etiquetas = features.rasterize(
            ((geometria, i + 1) for i, geometria in enumerate(self.geometrias)),
            out_shape=self.forma,
            transform=self.transform,
            fill=0,
            all_touched=False,
            dtype="int32",
        )
        self.etiquetas = etiquetas.ravel()
        self._tocados: dict[int, object] = {}
        self._np = np

    def _pixeles_tocados(self, indice: int):
        if indice not in self._tocados:
            from rasterio import features

            mascara = features.rasterize(
                [(self.geometrias[indice], 1)],
                out_shape=self.forma,
                transform=self.transform,
                fill=0,
                all_touched=True,
                dtype="uint8",
            )
            self._tocados[indice] = self._np.flatnonzero(mascara.ravel())
        return self._tocados[indice]

    def medias(self, datos, validos):
        np = self._np
        etiquetas = self.etiquetas[validos]
        sumas = np.bincount(etiquetas, weights=datos[validos], minlength=self.n + 1)[1:]
        conteos = np.bincount(etiquetas, minlength=self.n + 1)[1:]
        with np.errstate(invalid="ignore", divide="ignore"):
            medias = sumas / conteos
        for indice in np.flatnonzero(conteos == 0):
            pixeles = self._pixeles_tocados(int(indice))
            pixeles = pixeles[validos[pixeles]]
            if pixeles.size:
                medias[indice] = datos[pixeles].mean()
        return medias


def cargar_unidades(nivel: str):
    """Municipios o departamentos DANE incluidos, ordenados por código."""
    import geopandas as gpd

    if nivel == "municipio":
        ruta = RUTA_MUNICIPIOS
        columnas = ["dpto_ccdgo", "dpto_cnmbr", "mpio_cdpmp", "mpio_cnmbr", "geometry"]
        orden = "mpio_cdpmp"
    else:
        ruta = RUTA_DEPARTAMENTOS
        columnas = ["dpto_ccdgo", "dpto_cnmbr", "geometry"]
        orden = "dpto_ccdgo"
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró la capa DANE incluida: {ruta}")
    gdf = gpd.read_file(ruta, columns=columnas)
    if gdf.crs is not None and gdf.crs.to_epsg() != 4326:
        gdf = gdf.to_crs(4326)
    if not gdf.geometry.is_valid.all():
        gdf["geometry"] = gdf.geometry.buffer(0)
    gdf = gdf.sort_values(orden).reset_index(drop=True)
    identificacion = gdf.drop(columns="geometry").rename(
        columns={
            "dpto_ccdgo": "codigo_departamento",
            "dpto_cnmbr": "departamento",
            "mpio_cdpmp": "codigo_municipio",
            "mpio_cnmbr": "municipio",
        }
    )
    return identificacion.astype(str), gdf


# ---------------------------------------------------------------------------
# Padrón del censo bovino
# ---------------------------------------------------------------------------
def _clave_columna(nombre: str) -> str:
    import unicodedata

    texto = unicodedata.normalize("NFKD", str(nombre)).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "_", texto.lower()).strip("_")


def _buscar_columna(columnas, candidatos) -> str | None:
    por_clave = {_clave_columna(c): c for c in columnas}
    for candidato in candidatos:
        if candidato in por_clave:
            return por_clave[candidato]
    return None


def cargar_padron(ruta: Path, municipios_id, municipios_gdf):
    """Lee la base del censo y decide para cada predio si usa punto o municipio.

    Acepta Parquet, Excel o CSV con CODIGO SIT y, al menos, coordenadas o el
    código DIVIPOLA del municipio. Si trae una columna de fuente ya validada
    (fuente_precip, fuente_temperatura…), se respeta: «municipio» quiere decir
    que la coordenada no era confiable y se usa el promedio municipal.
    """
    import geopandas as gpd
    import numpy as np
    import pandas as pd

    ruta = Path(ruta)
    if not ruta.is_file():
        raise FileNotFoundError(f"No se encontró la base del censo bovino: {ruta}")
    sufijo = ruta.suffix.lower()
    if sufijo == ".parquet":
        import pyarrow.parquet as pq

        disponibles = pq.read_schema(ruta).names
    elif sufijo == ".csv":
        disponibles = list(pd.read_csv(ruta, nrows=0, sep=None, engine="python").columns)
    else:
        disponibles = list(pd.read_excel(ruta, nrows=0).columns)

    col_codigo = _buscar_columna(disponibles, ["codigo_sit", "cod_sit", "codigosit"])
    if col_codigo is None:
        raise ValueError(f"La base del censo no trae la columna CODIGO SIT: {ruta.name}")
    col_lon = _buscar_columna(disponibles, ["lon_wgs84", "longitud", "lon", "x"])
    col_lat = _buscar_columna(disponibles, ["lat_wgs84", "latitud", "lat", "y"])
    col_mpio = _buscar_columna(
        disponibles, ["mpio_cdpmp", "codigo_municipio", "cod_mpio", "divipola", "cod_dane_mpio"]
    )
    col_fuente = _buscar_columna(
        disponibles, ["fuente_precip", "fuente_temperatura", "fuente_radiacion", "ubicacion"]
    )
    col_depto_nombre = _buscar_columna(disponibles, ["departamento", "dpto_cnmbr"])
    col_mpio_nombre = _buscar_columna(disponibles, ["municipio", "mpio_cnmbr"])
    usadas = [
        c for c in dict.fromkeys(
            [col_codigo, col_lon, col_lat, col_mpio, col_fuente, col_depto_nombre, col_mpio_nombre]
        ) if c
    ]
    if sufijo == ".parquet":
        df = pd.read_parquet(ruta, columns=usadas)
    elif sufijo == ".csv":
        df = pd.read_csv(ruta, usecols=usadas, dtype=str, sep=None, engine="python")
    else:
        df = pd.read_excel(ruta, usecols=usadas, dtype=str)

    n = len(df)
    lon = pd.to_numeric(df[col_lon], errors="coerce") if col_lon else pd.Series(np.nan, index=df.index)
    lat = pd.to_numeric(df[col_lat], errors="coerce") if col_lat else pd.Series(np.nan, index=df.index)
    minx, miny, maxx, maxy = municipios_gdf.total_bounds
    en_colombia = lon.between(minx, maxx) & lat.between(miny, maxy)

    if col_mpio:
        codigo = (
            df[col_mpio].astype(str).str.strip().str.replace(r"\.0$", "", regex=True).str.zfill(5)
        )
    else:
        codigo = pd.Series("", index=df.index)
    validos = set(municipios_id["codigo_municipio"])
    codigo = codigo.where(codigo.isin(validos), "")

    if col_fuente:
        es_municipio = df[col_fuente].astype(str).str.lower().str.startswith("municipio")
        punto = en_colombia & ~es_municipio
    else:
        punto = en_colombia

    # Puntos sin código DIVIPOLA: el municipio sale del cruce espacial
    sin_codigo = punto & (codigo == "")
    if sin_codigo.any():
        puntos = gpd.GeoDataFrame(
            index=df.index[sin_codigo],
            geometry=gpd.points_from_xy(lon[sin_codigo], lat[sin_codigo]),
            crs=4326,
        )
        cruce = gpd.sjoin(
            puntos, municipios_gdf[["mpio_cdpmp", "geometry"]], predicate="within", how="left"
        )
        cruce = cruce[~cruce.index.duplicated()]
        codigo.loc[cruce.index] = cruce["mpio_cdpmp"].fillna("").astype(str)
        log(f"      {int(sin_codigo.sum()):,} predios con coordenada tomaron el municipio por cruce espacial.")

    nombres = municipios_id.set_index("codigo_municipio")
    ubicacion = np.where(punto, "punto", np.where(codigo != "", "municipio", "sin_dato"))
    padron = pd.DataFrame(
        {
            "CODIGO_SIT": df[col_codigo].to_numpy(),
            "codigo_departamento": codigo.str[:2].where(codigo != "", ""),
            "departamento": codigo.map(nombres["departamento"]).fillna(
                df[col_depto_nombre] if col_depto_nombre else ""
            ),
            "codigo_municipio": codigo,
            "municipio": codigo.map(nombres["municipio"]).fillna(
                df[col_mpio_nombre] if col_mpio_nombre else ""
            ),
            "ubicacion": ubicacion,
            "lon": lon.where(punto).to_numpy(),
            "lat": lat.where(punto).to_numpy(),
        }
    )
    conteo = padron["ubicacion"].value_counts()
    log(
        f"      Censo: {n:,} predios · {int(conteo.get('punto', 0)):,} por coordenada · "
        f"{int(conteo.get('municipio', 0)):,} por promedio municipal · "
        f"{int(conteo.get('sin_dato', 0)):,} sin coordenada ni municipio"
    )
    return padron


def pixeles_de_puntos(lon, lat, malla):
    """Índice plano del píxel de cada punto en la malla (-1 si cae fuera)."""
    import numpy as np
    from affine import Affine

    ancho, alto, coeficientes = malla
    transform = ~Affine(*coeficientes)
    columnas, filas = transform * (np.asarray(lon, dtype="float64"), np.asarray(lat, dtype="float64"))
    with np.errstate(invalid="ignore"):
        columnas = np.floor(columnas)
        filas = np.floor(filas)
    dentro = (
        np.isfinite(columnas) & np.isfinite(filas)
        & (columnas >= 0) & (columnas < ancho) & (filas >= 0) & (filas < alto)
    )
    indices = np.full(len(columnas), -1, dtype="int64")
    indices[dentro] = filas[dentro].astype("int64") * ancho + columnas[dentro].astype("int64")
    return indices


# ---------------------------------------------------------------------------
# Cálculo de la serie, la normal y la anomalía
# ---------------------------------------------------------------------------
def calcular_variable(base: Path, variable: Variable, niveles, unidades, padron, avance):
    """Una sola pasada por los GeoTIFF: medias por unidad y valores por predio."""
    import numpy as np

    locales = meses_locales(base, variable)
    if not locales:
        raise FileNotFoundError(
            f"No hay GeoTIFF de {variable.titulo} en {carpeta_rasters(base, variable)}"
        )
    meses = rango_meses(next(iter(locales)), next(reversed(locales)))
    huecos = [p for p in meses if p not in locales]
    if huecos:
        log(
            f"   ⚠ Faltan {len(huecos)} mes(es) en medio de la serie "
            f"(p. ej. {', '.join(etiqueta_mes(p) for p in huecos[:5])}); quedan en blanco."
        )

    # El censo necesita el promedio municipal como respaldo aunque no se pida
    calculo_niveles = set(niveles) | ({"municipio"} if padron is not None else set())
    matrices = {nv: np.full((len(unidades[nv][0]), len(meses)), np.nan) for nv in calculo_niveles}
    indices: dict[tuple, IndiceZonal] = {}

    censo = None
    if padron is not None:
        meses_censo = [p for p in meses if p[0] >= ANIO_INICIO_CENSO]
        n_predios = len(padron)
        es_punto = (padron["ubicacion"] == "punto").to_numpy()
        codigo_a_fila = {c: i for i, c in enumerate(unidades["municipio"][0]["codigo_municipio"])}
        fila_mpio = padron["codigo_municipio"].map(codigo_a_fila).fillna(-1).astype("int64").to_numpy()
        tiene_mpio = fila_mpio >= 0
        censo = {
            "meses": meses_censo,
            "serie": np.full((n_predios, len(meses_censo)), np.nan, dtype="float32", order="F"),
            "suma_normal": np.zeros((n_predios, 12)),
            "cuenta_normal": np.zeros((n_predios, 12), dtype="int16"),
            "pixeles": {},
        }
        primera_columna_censo = meses.index(meses_censo[0]) if meses_censo else len(meses)

    total = len(meses)
    for j, periodo in enumerate(meses):
        ruta = locales.get(periodo)
        if ruta is None:
            continue
        if j % 6 == 0:
            avance(j / total, f"{variable.titulo}: cruzando {etiqueta_mes(periodo)}")
        datos, validos, malla = leer_raster(ruta)
        for nivel in calculo_niveles:
            clave = (nivel, malla)
            if clave not in indices:
                indices[clave] = IndiceZonal(unidades[nivel][1].geometry, malla)
            matrices[nivel][:, j] = indices[clave].medias(datos, validos)

        if censo is not None:
            if malla not in censo["pixeles"]:
                censo["pixeles"][malla] = pixeles_de_puntos(padron["lon"], padron["lat"], malla)
            pixeles = censo["pixeles"][malla]
            valor_punto = np.full(len(pixeles), np.nan)
            usar = es_punto & (pixeles >= 0)
            usar[usar] = validos[pixeles[usar]]
            valor_punto[usar] = datos[pixeles[usar]]
            if NORMAL_DESDE <= periodo[0] <= NORMAL_HASTA:
                censo["suma_normal"][usar, periodo[1] - 1] += valor_punto[usar]
                censo["cuenta_normal"][usar, periodo[1] - 1] += 1
            if j >= primera_columna_censo:
                respaldo = np.isnan(valor_punto) & tiene_mpio
                valor_punto[respaldo] = matrices["municipio"][fila_mpio[respaldo], j]
                censo["serie"][:, j - primera_columna_censo] = valor_punto

    resultado = {"meses": meses, "huecos": huecos, "niveles": {}}
    for nivel in calculo_niveles:
        normal, cobertura = normal_mensual(meses, matrices[nivel])
        resultado["niveles"][nivel] = {"serie": matrices[nivel], "normal": normal, "cobertura": cobertura}

    if censo is not None:
        normal_mpio = resultado["niveles"]["municipio"]["normal"]
        with np.errstate(invalid="ignore", divide="ignore"):
            normal_predio = censo["suma_normal"] / censo["cuenta_normal"]
        sin_pixel = ~np.isfinite(normal_predio) & tiene_mpio[:, None]
        filas, mes_idx = np.nonzero(sin_pixel)
        normal_predio[filas, mes_idx] = normal_mpio[fila_mpio[filas], mes_idx]
        resultado["censo"] = {
            "meses": censo["meses"],
            "serie": censo["serie"],
            "normal": normal_predio,
        }
    return resultado


def normal_mensual(meses, matriz):
    """Media 1991-2020 de cada mes calendario y cuántos años la sostienen."""
    import numpy as np

    normal = np.full((matriz.shape[0], 12), np.nan)
    cobertura = []
    for mes in range(1, 13):
        columnas = [
            j for j, (anio, m) in enumerate(meses)
            if m == mes and NORMAL_DESDE <= anio <= NORMAL_HASTA
        ]
        cobertura.append(len(columnas))
        if columnas:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", RuntimeWarning)
                normal[:, mes - 1] = np.nanmean(matriz[:, columnas], axis=1)
    return normal, cobertura


def anomalia(valores, normal, tipo: str):
    import numpy as np

    with np.errstate(invalid="ignore", divide="ignore"):
        if tipo == "porcentaje":
            return np.where(normal > 0, valores / normal * 100.0, np.nan)
        return valores - normal


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------
class LibroClima:
    """Envoltura de xlsxwriter con el formato institucional de los reportes."""

    def __init__(self, ruta: Path, grande: bool = False):
        import xlsxwriter

        self.libro = xlsxwriter.Workbook(str(ruta), {"constant_memory": grande})
        self.f_encabezado = self.libro.add_format(
            {"bold": True, "font_color": "#FFFFFF", "bg_color": "#004884",
             "text_wrap": True, "valign": "vcenter", "border": 1, "border_color": "#D8DFE5"}
        )
        self.f_numero = self.libro.add_format({"num_format": "0.0"})
        self.f_numero2 = self.libro.add_format({"num_format": "0.00"})
        self.f_porcentaje = self.libro.add_format({"num_format": '0"%"'})
        self.f_diferencia = self.libro.add_format({"num_format": "+0.0;-0.0;0.0"})
        self.f_titulo = self.libro.add_format({"bold": True, "font_size": 14, "font_color": "#004884"})
        self.f_campo = self.libro.add_format({"bold": True, "valign": "top"})
        self.f_texto = self.libro.add_format({"text_wrap": True, "valign": "top"})

    def formato_anomalia(self, variable: Variable):
        return self.f_porcentaje if variable.anomalia == "porcentaje" else self.f_diferencia

    def hoja_tabla(
        self,
        nombre: str,
        ids,
        encabezados_valores: list[str],
        valores,
        formato,
        *,
        decimales: int = 2,
        semaforo: Variable | None = None,
        anchos_ids: dict[str, int] | None = None,
    ) -> None:
        """Hoja con columnas de identificación + una matriz de valores.

        Escribe por bloques de filas para no duplicar en memoria matrices de
        cientos de miles de predios; las celdas sin dato quedan vacías.
        """
        import numpy as np

        hoja = self.libro.add_worksheet(nombre)
        columnas_id = list(ids.columns)
        n_id = len(columnas_id)
        hoja.write_row(0, 0, columnas_id + encabezados_valores, self.f_encabezado)
        hoja.set_row(0, 32)
        for i, columna in enumerate(columnas_id):
            ancho = (anchos_ids or {}).get(columna, max(12, min(28, len(columna) + 2)))
            hoja.set_column(i, i, ancho)
        if encabezados_valores:
            hoja.set_column(n_id, n_id + len(encabezados_valores) - 1, 13)

        valores_id = ids.to_numpy(dtype=object)
        n_filas = len(ids)
        bloque = 50_000
        for inicio in range(0, n_filas, bloque):
            fin = min(n_filas, inicio + bloque)
            parte = np.round(np.asarray(valores[inicio:fin], dtype="float64"), decimales)
            objeto = parte.astype(object)
            objeto[~np.isfinite(parte)] = None
            filas_id = valores_id[inicio:fin].tolist()
            for k, (fila_id, fila_valores) in enumerate(zip(filas_id, objeto.tolist())):
                fila = inicio + k + 1
                hoja.write_row(fila, 0, fila_id)
                if isinstance(formato, list):   # un formato por columna (hojas pequeñas)
                    for c, (valor, formato_c) in enumerate(zip(fila_valores, formato)):
                        hoja.write(fila, n_id + c, valor, formato_c)
                else:
                    hoja.write_row(fila, n_id, fila_valores, formato)

        hoja.freeze_panes(1, n_id)
        ultima_col = n_id + len(encabezados_valores) - 1
        hoja.autofilter(0, 0, max(1, n_filas), ultima_col)
        if semaforo is not None and encabezados_valores and n_filas:
            bajo, centro, alto = semaforo.escala
            color_bajo, color_alto = semaforo.colores
            hoja.conditional_format(
                1, n_id, n_filas, ultima_col,
                {
                    "type": "3_color_scale",
                    "min_type": "num", "min_value": bajo, "min_color": color_bajo,
                    "mid_type": "num", "mid_value": centro, "mid_color": "#FFFFFF",
                    "max_type": "num", "max_value": alto, "max_color": color_alto,
                },
            )

    def hoja_leame(self, filas: list[tuple[str, str]]) -> None:
        hoja = self.libro.add_worksheet("Léame")
        hoja.set_column(0, 0, 28)
        hoja.set_column(1, 1, 110)
        hoja.write(0, 0, filas[0][1], self.f_titulo)
        for i, (campo, valor) in enumerate(filas[1:], start=2):
            hoja.write(i, 0, campo, self.f_campo)
            hoja.write(i, 1, valor, self.f_texto)

    def cerrar(self) -> None:
        self.libro.close()


def _texto_anomalia(variable: Variable) -> str:
    if variable.anomalia == "porcentaje":
        return (
            "Porcentaje de la normal: 100 % = igual a la normal 1991-2020 de ese mes; "
            "60 % = 40 % por debajo; 140 % = 40 % por encima."
        )
    return (
        "Diferencia con la normal en °C: +1,0 = un grado más que la normal 1991-2020 "
        "de ese mes; -1,0 = un grado menos."
    )


def filas_leame(variable: Variable, alcance: str, meses, cobertura, extra: list | None = None):
    ultimo = meses[-1]
    advertencia = ""
    incompletos = [MESES[i] for i, n in enumerate(cobertura) if n < NORMAL_HASTA - NORMAL_DESDE + 1]
    if incompletos:
        advertencia = (
            "Atención: la normal de " + ", ".join(incompletos)
            + " se calculó con menos de 30 años porque faltan GeoTIFF de 1991-2020."
        )
    filas = [
        ("titulo", f"{variable.titulo} — {alcance}"),
        ("Variable", f"{variable.titulo} ({variable.unidad}). {variable.nota}"),
        ("Fuente", variable.fuente),
        ("Periodo de la serie", f"{etiqueta_mes(meses[0])} a {etiqueta_mes(ultimo)}"),
        ("Último mes", f"{MESES[ultimo[1] - 1]} de {ultimo[0]}"),
        ("Normal climatológica", f"Media {NORMAL_DESDE}-{NORMAL_HASTA} de cada mes calendario (norma OMM)."),
        ("Anomalía", _texto_anomalia(variable)),
        ("Hojas",
         "Último mes: valor, normal y anomalía del mes más reciente. "
         "Serie mensual: todos los meses en orden cronológico (columnas AAAA_mes). "
         f"Normal {NORMAL_DESDE}-{NORMAL_HASTA}: un valor por mes calendario y el total o promedio anual. "
         f"Anomalía {MESES_ANOMALIA} meses: la anomalía de los últimos {MESES_ANOMALIA} meses."),
        ("Método",
         "Media de los píxeles cuyo centro cae dentro de cada polígono DANE (MGN). "
         "Las unidades más pequeñas que un píxel usan todos los píxeles que tocan. "
         "Celdas vacías: la fuente no tiene dato en esa zona (p. ej. algunas islas)."),
        ("Actualizado", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Cómo actualizar", "Centro de Procesos USPL → Clima mensual → Actualizar ahora."),
    ]
    filas += extra or []
    if advertencia:
        filas.append(("Advertencia", advertencia))
    return filas


def _anual(normal, variable: Variable):
    import numpy as np

    with warnings.catch_warnings():
        warnings.simplefilter("ignore", RuntimeWarning)
        if variable.total_anual == "suma":
            total = normal.sum(axis=1)
            total[np.isnan(normal).any(axis=1)] = np.nan
            return total
        return np.nanmean(normal, axis=1)


def escribir_excel_admin(ruta: Path, variable: Variable, nivel: str, ids, datos, meses) -> None:
    import numpy as np

    serie, normal = datos["serie"], datos["normal"]
    ultimo = meses[-1]
    mes_ultimo = ultimo[1] - 1
    valor_ultimo = serie[:, -1]
    normal_ultimo = normal[:, mes_ultimo]
    recientes = list(range(max(0, len(meses) - MESES_ANOMALIA), len(meses)))
    meses_normal = np.array([meses[j][1] - 1 for j in recientes])
    anomalias = anomalia(serie[:, recientes], normal[:, meses_normal], variable.anomalia)
    unidad = variable.unidad
    etiqueta_ultimo = f"{MESES_CORTOS[mes_ultimo]}-{ultimo[0]}"
    titulo_anomalia = (
        "% de la normal" if variable.anomalia == "porcentaje" else "Diferencia con la normal (°C)"
    )

    libro = LibroClima(ruta)
    try:
        libro.hoja_tabla(
            "Último mes",
            ids,
            [
                f"{variable.titulo} {etiqueta_ultimo} ({unidad})",
                f"Normal {NORMAL_DESDE}-{NORMAL_HASTA} {MESES[mes_ultimo]} ({unidad})",
                titulo_anomalia,
            ],
            np.column_stack(
                [valor_ultimo, normal_ultimo, anomalia(valor_ultimo, normal_ultimo, variable.anomalia)]
            ),
            [libro.f_numero2, libro.f_numero2, libro.formato_anomalia(variable)],
        )
        hoja = libro.libro.get_worksheet_by_name("Último mes")
        n_id = ids.shape[1]
        hoja.set_column(n_id, n_id + 1, 22)
        hoja.set_column(n_id + 2, n_id + 2, 18)
        if len(ids):
            bajo, centro, alto = variable.escala
            hoja.conditional_format(
                1, n_id + 2, len(ids), n_id + 2,
                {"type": "3_color_scale",
                 "min_type": "num", "min_value": bajo, "min_color": variable.colores[0],
                 "mid_type": "num", "mid_value": centro, "mid_color": "#FFFFFF",
                 "max_type": "num", "max_value": alto, "max_color": variable.colores[1]},
            )
        libro.hoja_tabla("Serie mensual", ids, [columna_mes(p) for p in meses], serie, libro.f_numero2)
        libro.hoja_tabla(
            f"Normal {NORMAL_DESDE}-{NORMAL_HASTA}",
            ids,
            MESES + ["anual (" + ("total" if variable.total_anual == "suma" else "promedio") + ")"],
            np.column_stack([normal, _anual(normal, variable)]),
            libro.f_numero2,
        )
        libro.hoja_tabla(
            f"Anomalía {MESES_ANOMALIA} meses",
            ids,
            [columna_mes(meses[j]) for j in recientes],
            anomalias,
            libro.formato_anomalia(variable),
            decimales=1,
            semaforo=variable,
        )
        alcance = NIVELES[nivel][0]
        libro.hoja_leame(filas_leame(variable, f"{alcance} ({len(ids):,} unidades)", meses, datos["cobertura"]))
    finally:
        libro.cerrar()


def escribir_excel_censo(ruta: Path, variable: Variable, padron, datos, cobertura) -> None:
    import numpy as np

    meses = datos["meses"]
    serie, normal = datos["serie"], datos["normal"]
    recientes = list(range(max(0, len(meses) - MESES_ANOMALIA), len(meses)))
    indice_mes = np.array([meses[j][1] - 1 for j in recientes])
    valores = serie[:, recientes].astype("float64")
    normales = normal[:, indice_mes]
    anomalias = anomalia(valores, normales, variable.anomalia)
    sufijo_anomalia = "pct_normal" if variable.anomalia == "porcentaje" else "dif_normal"
    encabezados = (
        [columna_mes(meses[j]) for j in recientes]
        + [f"normal_{MESES[meses[j][1] - 1]}" for j in recientes]
        + [f"{sufijo_anomalia}_{columna_mes(meses[j])}" for j in recientes]
    )
    ids = padron[["CODIGO_SIT", "codigo_departamento", "departamento",
                  "codigo_municipio", "municipio", "ubicacion"]]

    libro = LibroClima(ruta, grande=True)
    try:
        libro.hoja_tabla(
            "Predios",
            ids,
            encabezados,
            np.concatenate([valores, normales, anomalias], axis=1),
            libro.f_numero,
            decimales=1,
            anchos_ids={"CODIGO_SIT": 12, "departamento": 18, "municipio": 22},
        )
        filas = filas_leame(
            variable,
            f"Censo bovino por CODIGO SIT ({len(padron):,} predios)",
            meses,
            cobertura,
            extra=[
                ("Ubicación",
                 "punto: valor del píxel donde está el predio. municipio: el predio no tenía "
                 "coordenada confiable y toma el promedio de su municipio. sin_dato: no trae "
                 "coordenada ni municipio. Si el píxel del punto no tiene dato, se usa el municipio."),
                ("Columnas",
                 f"Últimos {MESES_ANOMALIA} meses (AAAA_mes), la normal de esos meses "
                 f"(normal_mes) y la anomalía ({sufijo_anomalia}_AAAA_mes)."),
                ("Serie completa",
                 f"El Parquet del mismo nombre trae todos los meses desde {ANIO_INICIO_CENSO} "
                 "y la normal de los 12 meses por predio."),
            ],
        )
        filas[0] = ("titulo", f"{variable.titulo} — Censo bovino")
        libro.hoja_leame(filas)
    finally:
        libro.cerrar()


def escribir_parquet_censo(ruta: Path, padron, datos) -> None:
    import pyarrow as pa
    import pyarrow.parquet as pq

    columnas = {
        c: pa.array(padron[c].to_numpy(), from_pandas=True)
        for c in ["CODIGO_SIT", "codigo_departamento", "departamento",
                  "codigo_municipio", "municipio", "ubicacion"]
    }
    for j, periodo in enumerate(datos["meses"]):
        columnas[columna_mes(periodo)] = pa.array(datos["serie"][:, j], from_pandas=True)
    for m in range(12):
        columnas[f"normal_{NORMAL_DESDE}_{NORMAL_HASTA}_{MESES[m]}"] = pa.array(
            datos["normal"][:, m].astype("float32"), from_pandas=True
        )
    pq.write_table(pa.table(columnas), str(ruta), compression="zstd")


def publicar(temporal: Path, final: Path, conservar: int = 6) -> Path:
    """Reemplaza el archivo fijo y guarda la versión anterior en «anteriores».

    Si el archivo está abierto en Excel (Windows no deja moverlo), el resultado
    queda con la fecha en el nombre para no perder la corrida.
    """
    if final.exists():
        anteriores = final.parent / "anteriores"
        anteriores.mkdir(exist_ok=True)
        marca = datetime.fromtimestamp(final.stat().st_mtime).strftime("%Y%m%d_%H%M")
        respaldo = anteriores / f"{final.stem}_{marca}{final.suffix}"
        try:
            if final.suffix.lower() == ".parquet":
                final.unlink()      # cientos de MB: no se guardan copias
            else:
                os.replace(final, respaldo)
        except PermissionError:
            alterno = final.with_name(f"{final.stem}_{datetime.now():%Y%m%d_%H%M}{final.suffix}")
            os.replace(temporal, alterno)
            log(
                f"   ⚠ {final.name} está abierto en Excel; el resultado quedó como "
                f"{alterno.name}. Cierre Excel y vuelva a actualizar para que quede con el nombre fijo."
            )
            return alterno
        viejos = sorted(anteriores.glob(f"{final.stem}_????????_????{final.suffix}"))
        for viejo in viejos[:-conservar]:
            viejo.unlink(missing_ok=True)
    os.replace(temporal, final)
    return final


def _ruta_temporal(final: Path) -> Path:
    return final.with_name(f"~{final.stem}.tmp{final.suffix}")


# ---------------------------------------------------------------------------
# Estado (lo consulta el panel)
# ---------------------------------------------------------------------------
def _ruta_estado(base: Path) -> Path:
    return carpeta_resultados(base) / "_estado.json"


def leer_estado_excel(base: Path) -> dict:
    try:
        return json.loads(_ruta_estado(base).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def guardar_estado_excel(base: Path, variable: Variable, salida: str, hasta, archivo: Path) -> None:
    estado = leer_estado_excel(base)
    estado.setdefault(variable.id, {})[salida] = {
        "hasta": etiqueta_mes(hasta),
        "actualizado": datetime.now().isoformat(timespec="seconds"),
        "archivo": str(archivo),
    }
    ruta = _ruta_estado(base)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(json.dumps(estado, ensure_ascii=False, indent=2), encoding="utf-8")


def estado(base: Path, con_red: bool = True) -> dict:
    excel = leer_estado_excel(base)
    salida = {
        "base": str(base),
        "resultados": str(carpeta_resultados(base)),
        "base_existe": Path(base).is_dir(),
        "censo_defecto": str(CENSO_DEFECTO) if CENSO_DEFECTO.is_file() else "",
        "clave_copernicus": clave_copernicus_configurada(),
        "url_licencia": URL_LICENCIA_ERA5LAND,
        "variables": [],
    }
    for variable in VARIABLES.values():
        locales = meses_locales(base, variable)
        fila = {
            "id": variable.id,
            "titulo": variable.titulo,
            "unidad": variable.unidad,
            "fuente": variable.fuente.split(" · ")[0],
            "carpeta_rasters": str(carpeta_rasters(base, variable)),
            "n": len(locales),
            "primero": etiqueta_mes(next(iter(locales))) if locales else None,
            "ultimo": etiqueta_mes(next(reversed(locales))) if locales else None,
            "publicado": None,
            "faltan": None,
            "error_red": None,
            "excel": {k: v.get("hasta") for k, v in excel.get(variable.id, {}).items()},
        }
        if locales:
            meses = rango_meses(next(iter(locales)), next(reversed(locales)))
            fila["huecos"] = sum(1 for p in meses if p not in locales)
        if con_red:
            try:
                publicado = ultimo_publicado(variable)
                if publicado:
                    fila["publicado"] = etiqueta_mes(publicado)
                    fila["faltan"] = sum(
                        1 for p in rango_meses((ANIO_INICIO, 1), publicado) if p not in locales
                    )
            except Exception as exc:  # sin internet, servidor caído…
                fila["error_red"] = str(exc)[:200]
        salida["variables"].append(fila)
    return salida


# ---------------------------------------------------------------------------
# Proceso completo
# ---------------------------------------------------------------------------
def actualizar(base: Path, ids_variables, salidas, ruta_censo, descargar: bool) -> int:
    base = Path(base)
    if not base.is_dir():
        raise FileNotFoundError(f"No existe la carpeta base: {base}")
    variables = [VARIABLES[v] for v in ids_variables]
    niveles = [s for s in salidas if s in NIVELES]
    con_censo = "censo" in salidas
    resultados = carpeta_resultados(base)

    # Pesos de cada etapa para la barra de avance
    pasos = []
    for variable in variables:
        if descargar:
            pasos.append((variable, "descarga", 2))
        pasos.append((variable, "calculo", 2))
        pasos += [(variable, nivel, 1) for nivel in niveles]
        if con_censo:
            pasos.append((variable, "censo", 4))
    total = sum(p[2] for p in pasos)
    hecho = 0.0

    def avance_de(peso):
        inicio = hecho

        def avance(fraccion, texto):
            progreso(100 * (inicio + peso * min(1.0, fraccion)) / total, texto)

        return avance

    log(f"Carpeta base: {base}")
    log(f"Resultados:   {resultados}")
    log("")

    unidades = {}
    for nivel in set(niveles) | ({"municipio"} if con_censo else set()):
        unidades[nivel] = cargar_unidades(nivel)
    padron = None
    if con_censo:
        log(f"Base del censo bovino: {ruta_censo}")
        padron = cargar_padron(Path(ruta_censo), unidades["municipio"][0], unidades["municipio"][1])
        log("")

    errores = []
    generados = []
    for variable in variables:
        log(f"━━ {variable.titulo} · {variable.fuente}")
        log(f"   GeoTIFF: {carpeta_rasters(base, variable)}")
        if descargar:
            avance = avance_de(2)
            try:
                avance(0, f"{variable.titulo}: consultando la fuente")
                publicado = ultimo_publicado(variable)
                if publicado is None:
                    log("   ⚠ La fuente no respondió con ningún mes reciente; se usa lo que hay en disco.")
                else:
                    log(f"   Último mes publicado por la fuente: {etiqueta_mes(publicado)}")
                    descargar_faltantes(base, variable, publicado, avance)
            except Exception as exc:
                errores.append(f"{variable.titulo} (descarga): {exc}")
                log(f"   ✗ No se pudo descargar: {exc}")
                log("     Se continúa con los GeoTIFF que ya están en disco.")
            hecho += 2

        if not niveles and not con_censo:
            log("")
            continue
        try:
            avance = avance_de(2)
            calculo = calcular_variable(base, variable, niveles, unidades, padron, avance)
        except Exception as exc:
            errores.append(f"{variable.titulo}: {exc}")
            log(f"   ✗ {exc}")
            hecho += 2 + len(niveles) + (4 if con_censo else 0)
            log("")
            continue
        hecho += 2
        meses = calculo["meses"]
        log(f"   Serie: {etiqueta_mes(meses[0])} a {etiqueta_mes(meses[-1])} ({len(meses)} meses)")

        for nivel in niveles:
            carpeta_nivel, sufijo = NIVELES[nivel]
            final = resultados / carpeta_nivel / f"{variable.archivo}_{sufijo}.xlsx"
            final.parent.mkdir(parents=True, exist_ok=True)
            avance_de(1)(0, f"{variable.titulo}: Excel {sufijo}")
            try:
                temporal = _ruta_temporal(final)
                escribir_excel_admin(
                    temporal, variable, nivel, unidades[nivel][0], calculo["niveles"][nivel], meses
                )
                escrito = publicar(temporal, final)
                guardar_estado_excel(base, variable, nivel, meses[-1], escrito)
                generados.append(escrito)
                log(f"   ✓ Excel {sufijo}: {escrito}")
            except Exception as exc:
                errores.append(f"{variable.titulo} ({sufijo}): {exc}")
                log(f"   ✗ Excel {sufijo}: {exc}")
            hecho += 1

        if con_censo:
            avance = avance_de(4)
            carpeta = resultados / CARPETA_CENSO
            carpeta.mkdir(parents=True, exist_ok=True)
            try:
                datos_censo = calculo["censo"]
                avance(0.05, f"{variable.titulo}: Parquet del censo")
                final_pq = carpeta / f"{variable.archivo}_censo_bovino_serie.parquet"
                temporal = _ruta_temporal(final_pq)
                escribir_parquet_censo(temporal, padron, datos_censo)
                generados.append(publicar(temporal, final_pq))
                avance(0.3, f"{variable.titulo}: Excel del censo ({len(padron):,} predios)")
                final = carpeta / f"{variable.archivo}_censo_bovino.xlsx"
                temporal = _ruta_temporal(final)
                escribir_excel_censo(
                    temporal, variable, padron, datos_censo,
                    calculo["niveles"]["municipio"]["cobertura"],
                )
                escrito = publicar(temporal, final)
                guardar_estado_excel(base, variable, "censo", datos_censo["meses"][-1], escrito)
                generados.append(escrito)
                log(f"   ✓ Censo bovino: {escrito}")
                log(f"   ✓ Serie completa: {final_pq}")
            except Exception as exc:
                errores.append(f"{variable.titulo} (censo): {exc}")
                log(f"   ✗ Censo bovino: {exc}")
            hecho += 4
        log("")

    progreso(100, "Terminado")
    log("━━ Resumen")
    log(f"   Archivos generados: {len(generados)} (en {resultados})")
    if errores:
        log(f"   Con problemas: {len(errores)}")
        for error in errores:
            log(f"     • {error}")
        return 1
    log("   Todo quedó actualizado.")
    return 0


def main(argv: list[str] | None = None) -> int:
    # Fuera de la app la consola de Windows es cp1252 y no imprime «━» ni «✓»
    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, OSError, ValueError):
            pass
    parser = argparse.ArgumentParser(description="Clima mensual del Observatorio USPL")
    sub = parser.add_subparsers(dest="comando", required=True)

    p_estado = sub.add_parser("estado", help="meses en disco y último publicado")
    p_estado.add_argument("--base", default=str(CARPETA_BASE_DEFECTO))
    p_estado.add_argument("--sin-red", action="store_true")

    p_act = sub.add_parser("actualizar", help="descarga lo nuevo y regenera los Excel")
    p_act.add_argument("--base", default=str(CARPETA_BASE_DEFECTO))
    p_act.add_argument("--variables", default=",".join(VARIABLES))
    p_act.add_argument("--salidas", default="municipio,departamento")
    p_act.add_argument("--censo", default=str(CENSO_DEFECTO))
    p_act.add_argument("--sin-descarga", action="store_true")

    args = parser.parse_args(argv)
    if args.comando == "estado":
        print("@@estado " + json.dumps(estado(Path(args.base), not args.sin_red), ensure_ascii=False), flush=True)
        return 0

    variables = [v.strip() for v in args.variables.split(",") if v.strip()]
    salidas = [s.strip() for s in args.salidas.split(",") if s.strip()]
    desconocidas = [v for v in variables if v not in VARIABLES]
    if desconocidas or not variables:
        parser.error(f"Variables válidas: {', '.join(VARIABLES)}")
    if not salidas and args.sin_descarga:
        parser.error("No hay nada que hacer: elija una salida o permita la descarga.")
    try:
        return actualizar(Path(args.base), variables, salidas, args.censo, not args.sin_descarga)
    except Exception as exc:
        log(f"\nERROR: {exc}")
        traceback.print_exc()
        return 1


if __name__ == "__main__":
    sys.exit(main())
