"""
Descarga CHIRTS-ERA5 mensual (Tmax/Tmin), recorta a Colombia y, de forma
opcional, calcula promedios zonales por municipio o departamento.

Fuente oficial:
  https://data.chc.ucsb.edu/experimental/CHIRTS-ERA5/

Los GeoTIFF mensuales representan:
  * Tmax: promedio mensual de las temperaturas máximas diarias.
  * Tmin: promedio mensual de las temperaturas mínimas diarias.

No son la temperatura máxima/mínima absoluta observada durante el mes.

Integración: pestaña Observatorio del Centro de Procesos USPL.
Las capas administrativas se toman siempre de config/shapefile; la interfaz
no solicita al usuario archivos de límites.
"""

from __future__ import annotations

import importlib.util
import os
import queue
import threading
import time
import traceback
import urllib.error
import urllib.request
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk


def configurar_entorno_geoespacial() -> None:
    """Aísla este subproceso de rutas PROJ/GDAL externas incompatibles.

    En algunos equipos PostgreSQL/PostGIS deja PROJ_LIB y GDAL_DATA globales
    apuntando a otra versión. Rasterio incluye bases compatibles dentro de su
    propio paquete; se usan solo en este proceso, sin cambiar Windows ni otros
    procesos que estén ejecutándose.
    """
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


# ---------------------------------------------------------------------------
# Producto y rutas incluidas con la aplicación
# ---------------------------------------------------------------------------
BASE_URL = "https://data.chc.ucsb.edu/experimental/CHIRTS-ERA5"
ANIO_MINIMO = 1980
ANIO_MAXIMO = datetime.now().year

DIRECTORIO_SCRIPT = Path(__file__).resolve().parent
DIRECTORIO_SHAPEFILES = DIRECTORIO_SCRIPT / "config" / "shapefile"
RUTA_COLOMBIA = DIRECTORIO_SHAPEFILES / "COLOMBIA.shp"
RUTA_MUNICIPIOS = DIRECTORIO_SHAPEFILES / "MGN_ADM_MPIO_GRAFICO.shp"
RUTA_DEPARTAMENTOS = DIRECTORIO_SHAPEFILES / "MGN_ADM_DPTO_POLITICO.shp"

VARIABLES = {
    "tmax": {
        "etiqueta": "Temperatura máxima mensual (Tmax)",
        "codigo_archivo": "Tmax",
        "subdirectorio": "tmax",
    },
    "tmin": {
        "etiqueta": "Temperatura mínima mensual (Tmin)",
        "codigo_archivo": "Tmin",
        "subdirectorio": "tmin",
    },
}

MESES = [
    ("01", "Enero"),
    ("02", "Febrero"),
    ("03", "Marzo"),
    ("04", "Abril"),
    ("05", "Mayo"),
    ("06", "Junio"),
    ("07", "Julio"),
    ("08", "Agosto"),
    ("09", "Septiembre"),
    ("10", "Octubre"),
    ("11", "Noviembre"),
    ("12", "Diciembre"),
]
NOMBRES_MESES = {numero: nombre.lower() for numero, nombre in MESES}

# Paleta institucional
AZUL_OSCURO = "#0B2239"
AZUL_PRIMARIO = "#004884"
AZUL_CLARO = "#3366CC"
FONDO = "#F4F6F8"
BLANCO = "#FFFFFF"
TEXTO = "#1C2B33"
TEXTO_SUAVE = "#5A6B75"
BORDE = "#D8DFE5"
BANDERA_AMARILLO = "#FCD116"
BANDERA_AZUL = "#003893"
BANDERA_ROJO = "#CE1126"


@dataclass(frozen=True)
class Tarea:
    variable: str
    anio: int
    mes: str


def nombre_archivo(variable: str, anio: int, mes: str) -> str:
    codigo = VARIABLES[variable]["codigo_archivo"]
    return f"CHIRTS-ERA5.monthly_{codigo}.{anio}.{mes}.tif"


def url_descarga(variable: str, anio: int, mes: str) -> str:
    datos = VARIABLES[variable]
    nombre = nombre_archivo(variable, anio, mes)
    return (
        f"{BASE_URL}/{datos['subdirectorio']}/tifs/monthly/{nombre}"
    )


def ruta_raster_salida(destino: Path, tarea: Tarea) -> Path:
    return (
        destino
        / "rasters_colombia"
        / tarea.variable
        / nombre_archivo(tarea.variable, tarea.anio, tarea.mes)
    )


def validar_capas_incluidas(nivel: str, calcular_estadisticas: bool) -> None:
    faltantes = []
    if not RUTA_COLOMBIA.exists():
        faltantes.append(RUTA_COLOMBIA)
    if calcular_estadisticas:
        administrativa = (
            RUTA_MUNICIPIOS if nivel == "municipio" else RUTA_DEPARTAMENTOS
        )
        if not administrativa.exists():
            faltantes.append(administrativa)
    if faltantes:
        rutas = "\n".join(str(ruta) for ruta in faltantes)
        raise FileNotFoundError(
            "No se encontraron las capas incluidas requeridas:\n" + rutas
        )


def descargar_archivo(
    url: str,
    destino_temporal: Path,
    cancelado,
    *,
    intentos: int = 3,
) -> None:
    """Descarga por bloques y reintenta errores transitorios.

    El archivo queda con un nombre temporal hasta que termina por completo.
    """
    destino_temporal.parent.mkdir(parents=True, exist_ok=True)
    ultimo_error: Exception | None = None

    for intento in range(1, intentos + 1):
        if cancelado():
            raise InterruptedError("Descarga cancelada.")
        try:
            solicitud = urllib.request.Request(
                url,
                headers={"User-Agent": "USPL-Observatorio-CHIRTS-ERA5/1.0"},
            )
            with urllib.request.urlopen(solicitud, timeout=180) as respuesta:
                with destino_temporal.open("wb") as archivo:
                    while True:
                        if cancelado():
                            raise InterruptedError("Descarga cancelada.")
                        bloque = respuesta.read(1024 * 1024)
                        if not bloque:
                            break
                        archivo.write(bloque)
            if destino_temporal.stat().st_size == 0:
                raise OSError("El servidor devolvió un archivo vacío.")
            return
        except urllib.error.HTTPError:
            # Un 404 significa que el mes todavía no existe; no se reintenta.
            raise
        except InterruptedError:
            raise
        except Exception as exc:
            ultimo_error = exc
            try:
                destino_temporal.unlink(missing_ok=True)
            except OSError:
                pass
            if intento < intentos:
                time.sleep(2 ** (intento - 1))

    if ultimo_error is not None:
        raise ultimo_error
    raise OSError("No fue posible descargar el archivo.")


def descargar_y_recortar(
    tarea: Tarea,
    destino: Path,
    bbox: tuple[float, float, float, float],
    cancelado,
) -> tuple[Path, dict]:
    """Descarga un GeoTIFF mundial, guarda el recorte y elimina el temporal."""
    from recorte_colombia import SUFIJO_TEMPORAL, recortar_raster

    salida = ruta_raster_salida(destino, tarea)
    salida.parent.mkdir(parents=True, exist_ok=True)
    temporal_global = salida.with_name(salida.name + ".global_descarga")
    temporal_recorte = salida.with_name(salida.name + SUFIJO_TEMPORAL)

    try:
        descargar_archivo(
            url_descarga(tarea.variable, tarea.anio, tarea.mes),
            temporal_global,
            cancelado,
        )
        if cancelado():
            raise InterruptedError("Proceso cancelado antes del recorte.")
        info = recortar_raster(
            temporal_global,
            temporal_recorte,
            bbox,
            verificar=True,
        )
        os.replace(temporal_recorte, salida)
        info["destino"] = str(salida)
        return salida, info
    finally:
        for temporal in (temporal_global, temporal_recorte):
            try:
                temporal.unlink(missing_ok=True)
            except OSError:
                pass


def cargar_unidades_administrativas(nivel: str):
    """Carga solo columnas de identificación y geometría de la capa incluida."""
    import geopandas as gpd

    if nivel == "municipio":
        ruta = RUTA_MUNICIPIOS
        columnas = [
            "dpto_ccdgo",
            "dpto_cnmbr",
            "mpio_cdpmp",
            "mpio_cnmbr",
            "geometry",
        ]
    else:
        ruta = RUTA_DEPARTAMENTOS
        columnas = ["dpto_ccdgo", "dpto_cnmbr", "geometry"]

    gdf = gpd.read_file(ruta, columns=columnas)
    if gdf.empty:
        raise ValueError(f"La capa administrativa está vacía: {ruta}")
    if gdf.crs is None:
        raise ValueError(f"La capa administrativa no tiene CRS: {ruta}")
    if not gdf.geometry.is_valid.all():
        gdf["geometry"] = gdf.geometry.buffer(0)
    return gdf


def calcular_estadisticas_zonales(
    raster: Path,
    unidades,
    nivel: str,
    tarea: Tarea,
):
    """Media espacial por unidad; rescata polígonos menores que un píxel.

    Se usa primero el criterio estándar de centro de píxel. Si una unidad no
    contiene ningún centro de píxel a 0,05°, se repite únicamente esa unidad
    con all_touched=True para no perder municipios pequeños.
    """
    import pandas as pd
    import rasterio
    from rasterstats import zonal_stats

    with rasterio.open(raster) as src:
        crs_raster = src.crs
        nodata = src.nodata
    if crs_raster is None:
        raise ValueError(f"El raster no tiene CRS: {raster}")

    zonas = unidades
    if unidades.crs != crs_raster:
        zonas = unidades.to_crs(crs_raster)

    kwargs = {
        "stats": ["mean", "count"],
        "all_touched": False,
    }
    if nodata is not None:
        kwargs["nodata"] = nodata
    estadisticas = zonal_stats(zonas.geometry, str(raster), **kwargs)

    medias = [fila.get("mean") for fila in estadisticas]
    conteos = [int(fila.get("count") or 0) for fila in estadisticas]
    metodos = [
        "centro_pixel" if media is not None and conteo > 0 else "sin_dato"
        for media, conteo in zip(medias, conteos)
    ]

    faltantes = [
        indice
        for indice, (media, conteo) in enumerate(zip(medias, conteos))
        if media is None or conteo == 0
    ]
    if faltantes:
        kwargs["all_touched"] = True
        rescate = zonal_stats(
            zonas.geometry.iloc[faltantes],
            str(raster),
            **kwargs,
        )
        for indice, fila in zip(faltantes, rescate):
            media = fila.get("mean")
            conteo = int(fila.get("count") or 0)
            if media is not None and conteo > 0:
                medias[indice] = media
                conteos[indice] = conteo
                metodos[indice] = "todos_pixeles_rescate"

    if nivel == "municipio":
        codigo_municipio = unidades["mpio_cdpmp"].fillna("").astype(str)
        municipio = unidades["mpio_cnmbr"].fillna("").astype(str)
    else:
        codigo_municipio = [""] * len(unidades)
        municipio = [""] * len(unidades)

    return pd.DataFrame(
        {
            "nivel": [nivel] * len(unidades),
            "codigo_departamento": unidades["dpto_ccdgo"].fillna("").astype(str),
            "departamento": unidades["dpto_cnmbr"].fillna("").astype(str),
            "codigo_municipio": codigo_municipio,
            "municipio": municipio,
            "variable": [tarea.variable] * len(unidades),
            "anio": pd.Series([tarea.anio] * len(unidades), dtype="int16"),
            "mes": pd.Series([int(tarea.mes)] * len(unidades), dtype="int8"),
            "periodo": [f"{tarea.anio}-{tarea.mes}"] * len(unidades),
            "temperatura_c": pd.Series(medias, dtype="float32"),
            "pixeles": pd.Series(conteos, dtype="int32"),
            "metodo_zonal": metodos,
            "raster": [raster.name] * len(unidades),
        }
    )


def nombre_columna_temperatura(anio: int, mes: int | str) -> str:
    """Devuelve el nombre AAAA_mes usado por las tablas anchas."""
    try:
        numero_mes = f"{int(mes):02d}"
    except (TypeError, ValueError) as exc:
        raise ValueError(f"Mes no válido para la tabla: {mes!r}") from exc
    if numero_mes not in NOMBRES_MESES:
        raise ValueError(f"Mes fuera del rango 1–12: {mes!r}")
    return f"{int(anio)}_{NOMBRES_MESES[numero_mes]}"


class EscritorEstadisticas:
    """Escribe las estadísticas con los meses como filas o como columnas.

    El formato largo se escribe incrementalmente para soportar históricos
    grandes. El formato ancho conserva en memoria únicamente una matriz
    pequeña por variable (unidades administrativas × meses).
    """

    COLUMNAS_IDENTIFICACION = [
        "nivel",
        "codigo_departamento",
        "departamento",
        "codigo_municipio",
        "municipio",
        "variable",
    ]

    def __init__(
        self,
        destino: Path,
        nivel: str,
        marca: str,
        formato_meses: str = "filas",
    ) -> None:
        formato_meses = (formato_meses or "filas").strip().lower()
        if formato_meses not in {"columnas", "filas"}:
            raise ValueError(
                "formato_meses debe ser 'columnas' o 'filas'. "
                f"Valor recibido: {formato_meses!r}"
            )
        self.formato_meses = formato_meses
        self.directorio = destino / "estadisticas"
        self.directorio.mkdir(parents=True, exist_ok=True)
        prefijo = f"chirts_era5_temperatura_{nivel}_{marca}"
        self.csv_final = self.directorio / f"{prefijo}.csv"
        self.parquet_final = self.directorio / f"{prefijo}.parquet"
        self.csv_temporal = self.directorio / f".{prefijo}.csv.part"
        self.parquet_temporal = self.directorio / f".{prefijo}.parquet.part"
        self._primera_tabla = True
        self._writer = None
        self._schema = None
        self._tablas_anchas: dict[str, object] = {}
        self._columnas_mes: list[str] = []

    def escribir(self, tabla) -> None:
        if self.formato_meses == "columnas":
            self._escribir_columnas(tabla)
        else:
            self._escribir_filas(tabla)

    def _escribir_filas(self, tabla) -> None:
        import pyarrow as pa
        import pyarrow.parquet as pq

        tabla.to_csv(
            self.csv_temporal,
            mode="w" if self._primera_tabla else "a",
            header=self._primera_tabla,
            index=False,
            sep=";",
            decimal=",",
            encoding="utf-8-sig" if self._primera_tabla else "utf-8",
        )

        arrow = pa.Table.from_pandas(tabla, preserve_index=False)
        if self._writer is None:
            self._schema = arrow.schema
            self._writer = pq.ParquetWriter(
                self.parquet_temporal,
                self._schema,
                compression="zstd",
            )
        elif arrow.schema != self._schema:
            arrow = arrow.cast(self._schema)
        self._writer.write_table(arrow)
        self._primera_tabla = False

    def _escribir_columnas(self, tabla) -> None:
        import pandas as pd

        if tabla.empty:
            return

        faltantes = [
            columna
            for columna in self.COLUMNAS_IDENTIFICACION
            + ["anio", "mes", "temperatura_c"]
            if columna not in tabla.columns
        ]
        if faltantes:
            raise ValueError(
                "Faltan columnas para construir la tabla de temperatura: "
                + ", ".join(faltantes)
            )

        variables = tabla["variable"].dropna().astype(str).unique()
        anios = tabla["anio"].dropna().unique()
        meses = tabla["mes"].dropna().unique()
        if len(variables) != 1 or len(anios) != 1 or len(meses) != 1:
            raise ValueError(
                "Cada bloque ancho debe corresponder a una variable y un mes."
            )

        variable = str(variables[0]).lower()
        columna_mes = nombre_columna_temperatura(
            int(anios[0]), int(meses[0])
        )
        identificacion = tabla[self.COLUMNAS_IDENTIFICACION].reset_index(
            drop=True
        )

        if variable not in self._tablas_anchas:
            self._tablas_anchas[variable] = identificacion.copy()
        else:
            actual = self._tablas_anchas[variable]
            if not actual[self.COLUMNAS_IDENTIFICACION].equals(identificacion):
                raise ValueError(
                    "Las unidades administrativas cambiaron durante la "
                    f"construcción de la tabla de {variable.upper()}."
                )

        actual = self._tablas_anchas[variable]
        actual[columna_mes] = pd.to_numeric(
            tabla["temperatura_c"], errors="coerce"
        ).astype("float32").to_numpy()
        if columna_mes not in self._columnas_mes:
            self._columnas_mes.append(columna_mes)
        self._primera_tabla = False

    def cerrar(self, *, completo: bool) -> tuple[Path | None, Path | None]:
        if self._writer is not None:
            self._writer.close()
            self._writer = None
        if self._primera_tabla:
            return None, None

        if completo:
            csv_destino = self.csv_final
            parquet_destino = self.parquet_final
        else:
            csv_destino = self.csv_final.with_name(
                self.csv_final.stem + "_PARCIAL" + self.csv_final.suffix
            )
            parquet_destino = self.parquet_final.with_name(
                self.parquet_final.stem + "_PARCIAL" + self.parquet_final.suffix
            )

        if self.formato_meses == "columnas":
            import pandas as pd

            tablas = []
            columnas = self.COLUMNAS_IDENTIFICACION + self._columnas_mes
            for tabla in self._tablas_anchas.values():
                tablas.append(tabla.reindex(columns=columnas))
            resultado = pd.concat(tablas, ignore_index=True)
            resultado.to_csv(
                self.csv_temporal,
                index=False,
                sep=";",
                decimal=",",
                encoding="utf-8-sig",
            )
            resultado.to_parquet(
                self.parquet_temporal,
                index=False,
                compression="zstd",
            )

        os.replace(self.csv_temporal, csv_destino)
        os.replace(self.parquet_temporal, parquet_destino)
        return csv_destino, parquet_destino


def escribir_metadatos(
    destino: Path,
    *,
    marca: str,
    nivel: str,
    variables: list[str],
    desde: int,
    hasta: int,
    meses: list[str],
    calcular_estadisticas: bool,
    formato_meses: str,
) -> Path:
    ruta = destino / f"LEAME_CHIRTS_ERA5_{marca}.txt"
    capa = (
        RUTA_MUNICIPIOS if nivel == "municipio" else RUTA_DEPARTAMENTOS
    )
    if formato_meses == "columnas":
        detalle_formato = (
            "una fila por unidad administrativa y variable (Tmax/Tmin); "
            "cada columna AAAA_mes contiene la temperatura en °C"
        )
    else:
        detalle_formato = (
            "una fila por unidad administrativa, variable y periodo; "
            "incluye temperatura_c, pixeles, metodo_zonal y raster"
        )
    contenido = f"""CHIRTS-ERA5 — descarga mensual recortada a Colombia

Fecha de ejecución: {datetime.now():%Y-%m-%d %H:%M:%S}
Fuente: {BASE_URL}/
Variables: {", ".join(variables)}
Años solicitados: {desde}–{hasta}
Meses solicitados: {", ".join(meses)}
Unidad de temperatura: grados Celsius (°C)

Interpretación:
- Tmax mensual es el promedio de las temperaturas máximas diarias del mes.
- Tmin mensual es el promedio de las temperaturas mínimas diarias del mes.
- No representan la máxima o mínima absoluta de un único día.

Recorte:
- Capa nacional incluida: {RUTA_COLOMBIA}
- Se conserva una ventana rectangular de Colombia con 0,25° de margen.
- No hay reproyección ni interpolación; se conservan los píxeles originales.

Resumen administrativo: {"sí" if calcular_estadisticas else "no"}
Nivel: {nivel if calcular_estadisticas else "no aplica"}
Capa administrativa incluida: {capa if calcular_estadisticas else "no aplica"}
Método: media zonal por centro de píxel; para polígonos sin centro de píxel
se usa todos_pixeles_rescate (all_touched=True).

Formato de salida:
- rasters_colombia/tmax y rasters_colombia/tmin: GeoTIFF mensuales.
- estadisticas: CSV y Parquet con meses en {formato_meses}, si se solicitó
  el resumen ({detalle_formato}).

Producto: CHIRTS-ERA5, Climate Hazards Center, UC Santa Barbara.
Resolución aproximada: 0,05° (~5 km).
Licencia indicada por el proveedor: Creative Commons Attribution 4.0.
"""
    ruta.write_text(contenido, encoding="utf-8")
    return ruta


class VentanaTemperaturaChirtsEra5:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title(
            "Temperatura CHIRTS-ERA5 — Observatorio · USPL / MADR"
        )
        self.root.geometry("980x900")
        self.root.minsize(880, 760)
        self.root.configure(bg=FONDO)

        self.cola: queue.Queue = queue.Queue()
        self._cancelar = False
        self._ejecutando = False

        self.var_anio_desde = tk.StringVar(value=str(ANIO_MAXIMO))
        self.var_anio_hasta = tk.StringVar(value=str(ANIO_MAXIMO))
        self.var_tmax = tk.BooleanVar(value=True)
        self.var_tmin = tk.BooleanVar(value=True)
        self.var_destino = tk.StringVar()
        self.var_omitir = tk.BooleanVar(value=True)
        self.var_estadisticas = tk.BooleanVar(value=True)
        self.var_nivel = tk.StringVar(value="municipio")
        self.var_formato_meses = tk.StringVar(value="columnas")
        self.vars_meses: dict[str, tk.BooleanVar] = {
            numero: tk.BooleanVar(value=True) for numero, _ in MESES
        }

        self._configurar_estilos()
        self._construir_ui()
        self._centrar()
        self.root.after(120, self._procesar_cola)
        self.root.protocol("WM_DELETE_WINDOW", self._al_cerrar)

    def _configurar_estilos(self) -> None:
        estilo = ttk.Style(self.root)
        try:
            estilo.theme_use("clam")
        except tk.TclError:
            pass
        estilo.configure("TFrame", background=FONDO)
        estilo.configure(
            "TLabel",
            background=FONDO,
            foreground=TEXTO,
            font=("Segoe UI", 9),
        )
        estilo.configure(
            "Sub.TLabel",
            background=FONDO,
            foreground=TEXTO_SUAVE,
            font=("Segoe UI", 9),
        )
        estilo.configure(
            "TLabelframe",
            background=BLANCO,
            foreground=AZUL_OSCURO,
        )
        estilo.configure(
            "TLabelframe.Label",
            background=BLANCO,
            foreground=AZUL_PRIMARIO,
            font=("Segoe UI", 9, "bold"),
        )
        estilo.configure(
            "TCheckbutton",
            background=BLANCO,
            foreground=TEXTO,
            font=("Segoe UI", 9),
        )
        estilo.configure(
            "TRadiobutton",
            background=BLANCO,
            foreground=TEXTO,
            font=("Segoe UI", 9),
        )
        estilo.configure("Primary.TButton", font=("Segoe UI", 10, "bold"))
        estilo.configure(
            "USPL.Horizontal.TProgressbar",
            troughcolor=BORDE,
            background=AZUL_PRIMARIO,
            lightcolor=AZUL_CLARO,
            darkcolor=AZUL_PRIMARIO,
            thickness=16,
        )

    def _franja_tricolor(self, parent) -> None:
        franja = tk.Frame(parent, height=4, bg=FONDO)
        franja.pack(fill=tk.X)
        franja.pack_propagate(False)
        tk.Frame(franja, bg=BANDERA_AMARILLO).pack(
            side=tk.LEFT, fill=tk.BOTH, expand=True
        )
        tk.Frame(franja, bg=BANDERA_AZUL).pack(
            side=tk.LEFT, fill=tk.BOTH, expand=True
        )
        tk.Frame(franja, bg=BANDERA_ROJO).pack(
            side=tk.LEFT, fill=tk.BOTH, expand=True
        )

    def _construir_ui(self) -> None:
        self._franja_tricolor(self.root)
        encabezado = tk.Frame(self.root, bg=BLANCO)
        encabezado.pack(fill=tk.X)
        tk.Frame(encabezado, bg=BORDE, height=1).pack(
            fill=tk.X, side=tk.BOTTOM
        )
        enc = tk.Frame(encabezado, bg=BLANCO, padx=22, pady=12)
        enc.pack(fill=tk.X)
        tk.Label(
            enc,
            text="Temperatura máxima y mínima · CHIRTS-ERA5",
            bg=BLANCO,
            fg=AZUL_OSCURO,
            font=("Segoe UI", 14, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            enc,
            text="GeoTIFF mensual · Colombia · Observatorio USPL / MADR",
            bg=BLANCO,
            fg=TEXTO_SUAVE,
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(fill=tk.X)

        contenedor = ttk.Frame(self.root, padding=14)
        contenedor.pack(fill=tk.BOTH, expand=True)
        ttk.Label(
            contenedor,
            text=(
                "Tmax mensual es el promedio de las máximas diarias y Tmin "
                "mensual el promedio de las mínimas diarias. Los GeoTIFF "
                "mundiales se borran después del recorte; solo quedan los "
                "rasters de Colombia y, si se solicita, la tabla administrativa."
            ),
            style="Sub.TLabel",
            wraplength=930,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(0, 9))

        fila_superior = ttk.Frame(contenedor)
        fila_superior.pack(fill=tk.X)

        card_variables = ttk.LabelFrame(
            fila_superior, text="  Variables  ", padding=10
        )
        card_variables.pack(
            side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5)
        )
        ttk.Checkbutton(
            card_variables,
            text=VARIABLES["tmax"]["etiqueta"],
            variable=self.var_tmax,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            card_variables,
            text=VARIABLES["tmin"]["etiqueta"],
            variable=self.var_tmin,
        ).pack(anchor="w", pady=2)

        card_anios = ttk.LabelFrame(
            fila_superior, text="  Años  ", padding=10
        )
        card_anios.pack(
            side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(5, 0)
        )
        fila_anios = ttk.Frame(card_anios)
        fila_anios.pack(fill=tk.X)
        ttk.Label(fila_anios, text="Desde:").pack(side=tk.LEFT)
        ttk.Entry(
            fila_anios, textvariable=self.var_anio_desde, width=7
        ).pack(side=tk.LEFT, padx=(5, 12))
        ttk.Label(fila_anios, text="Hasta:").pack(side=tk.LEFT)
        ttk.Entry(
            fila_anios, textvariable=self.var_anio_hasta, width=7
        ).pack(side=tk.LEFT, padx=(5, 0))
        ttk.Label(
            card_anios,
            text=f"Disponibilidad: {ANIO_MINIMO}–actual (meses publicados)",
            style="Sub.TLabel",
        ).pack(anchor="w", pady=(6, 0))
        atajos = ttk.Frame(card_anios)
        atajos.pack(fill=tk.X, pady=(7, 0))
        for texto, desde, hasta in (
            ("Actual", ANIO_MAXIMO, ANIO_MAXIMO),
            ("1991–2020", 1991, 2020),
            ("1981–actual", 1981, ANIO_MAXIMO),
        ):
            ttk.Button(
                atajos,
                text=texto,
                command=lambda d=desde, h=hasta: self._rango(d, h),
            ).pack(side=tk.LEFT, padx=(0, 6))

        card_meses = ttk.LabelFrame(
            contenedor, text="  Meses  ", padding=10
        )
        card_meses.pack(fill=tk.X, pady=(10, 0))
        acciones_meses = ttk.Frame(card_meses)
        acciones_meses.pack(fill=tk.X, pady=(0, 5))
        ttk.Button(
            acciones_meses,
            text="Todos",
            command=lambda: self._seleccionar_meses(True),
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            acciones_meses,
            text="Ninguno",
            command=lambda: self._seleccionar_meses(False),
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            acciones_meses,
            text="Ene–Jun",
            command=lambda: self._seleccionar_rango_meses(1, 6),
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            acciones_meses,
            text="Jul–Dic",
            command=lambda: self._seleccionar_rango_meses(7, 12),
        ).pack(side=tk.LEFT)
        rejilla = ttk.Frame(card_meses)
        rejilla.pack(fill=tk.X)
        for indice, (numero, nombre) in enumerate(MESES):
            ttk.Checkbutton(
                rejilla, text=nombre, variable=self.vars_meses[numero]
            ).grid(
                row=indice // 4,
                column=indice % 4,
                sticky="w",
                padx=8,
                pady=2,
            )

        card_admin = ttk.LabelFrame(
            contenedor, text="  Resumen administrativo incluido  ", padding=10
        )
        card_admin.pack(fill=tk.X, pady=(10, 0))
        ttk.Checkbutton(
            card_admin,
            text="Calcular temperatura media espacial para cada periodo",
            variable=self.var_estadisticas,
        ).pack(anchor="w")
        fila_nivel = ttk.Frame(card_admin)
        fila_nivel.pack(fill=tk.X, pady=(6, 2))
        ttk.Radiobutton(
            fila_nivel,
            text="Por municipio (1.121 unidades)",
            variable=self.var_nivel,
            value="municipio",
        ).pack(side=tk.LEFT, padx=(0, 20))
        ttk.Radiobutton(
            fila_nivel,
            text="Por departamento (33 unidades)",
            variable=self.var_nivel,
            value="departamento",
        ).pack(side=tk.LEFT)
        fila_formato = ttk.Frame(card_admin)
        fila_formato.pack(fill=tk.X, pady=(7, 2))
        ttk.Label(fila_formato, text="Formato del CSV/Parquet:").pack(
            side=tk.LEFT
        )
        ttk.Radiobutton(
            fila_formato,
            text="Columnas (2024_enero, 2024_febrero…)",
            variable=self.var_formato_meses,
            value="columnas",
        ).pack(side=tk.LEFT, padx=(12, 10))
        ttk.Radiobutton(
            fila_formato,
            text="Filas (anio, mes, temperatura_c)",
            variable=self.var_formato_meses,
            value="filas",
        ).pack(side=tk.LEFT)
        ttk.Label(
            card_admin,
            text=(
                "Las capas MGN se toman automáticamente de config/shapefile. "
                "En columnas queda una fila por unidad y variable; en filas "
                "se conservan también los detalles de píxeles y método zonal."
            ),
            style="Sub.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        card_destino = ttk.LabelFrame(
            contenedor, text="  Carpeta de destino  ", padding=10
        )
        card_destino.pack(fill=tk.X, pady=(10, 0))
        fila_destino = ttk.Frame(card_destino)
        fila_destino.pack(fill=tk.X)
        ttk.Entry(
            fila_destino, textvariable=self.var_destino
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(
            fila_destino, text="Examinar…", command=self._elegir_destino
        ).pack(side=tk.LEFT)
        ttk.Checkbutton(
            card_destino,
            text="Omitir GeoTIFF de Colombia que ya existen",
            variable=self.var_omitir,
        ).pack(anchor="w", pady=(6, 0))

        acciones = ttk.Frame(contenedor)
        acciones.pack(fill=tk.X, pady=(10, 6))
        self.btn_iniciar = ttk.Button(
            acciones,
            text="Descargar y procesar",
            style="Primary.TButton",
            command=self._iniciar,
        )
        self.btn_iniciar.pack(side=tk.LEFT)
        self.btn_cancelar = ttk.Button(
            acciones,
            text="Cancelar",
            command=self._solicitar_cancelacion,
            state=tk.DISABLED,
        )
        self.btn_cancelar.pack(side=tk.LEFT, padx=(8, 0))
        ttk.Button(
            acciones,
            text="Abrir carpeta",
            command=self._abrir_carpeta,
        ).pack(side=tk.LEFT, padx=(8, 0))

        self.barra = ttk.Progressbar(
            contenedor,
            style="USPL.Horizontal.TProgressbar",
            mode="determinate",
            maximum=100,
        )
        self.barra.pack(fill=tk.X)
        self.lbl_estado = ttk.Label(
            contenedor, text="Listo.", style="Sub.TLabel"
        )
        self.lbl_estado.pack(anchor="w", pady=(3, 0))

        self.log_box = scrolledtext.ScrolledText(
            contenedor,
            height=10,
            font=("Cascadia Mono", 9),
            bg="#10212F",
            fg="#D7E3EC",
            insertbackground="white",
            relief=tk.FLAT,
            wrap=tk.WORD,
        )
        self.log_box.pack(fill=tk.BOTH, expand=True, pady=(7, 0))
        self._log(
            f"Fuente: {BASE_URL}/\n"
            f"Recorte automático: {RUTA_COLOMBIA}\n"
            f"Municipios: {RUTA_MUNICIPIOS}\n"
            f"Departamentos: {RUTA_DEPARTAMENTOS}"
        )

    def _centrar(self) -> None:
        self.root.update_idletasks()
        ancho, alto = self.root.winfo_width(), self.root.winfo_height()
        x = max((self.root.winfo_screenwidth() - ancho) // 2, 0)
        y = max((self.root.winfo_screenheight() - alto) // 2, 0)
        self.root.geometry(f"+{x}+{y}")
        self.root.lift()
        try:
            self.root.attributes("-topmost", True)
            self.root.after(
                700, lambda: self.root.attributes("-topmost", False)
            )
        except tk.TclError:
            pass

    def _rango(self, desde: int, hasta: int) -> None:
        self.var_anio_desde.set(str(desde))
        self.var_anio_hasta.set(str(hasta))

    def _seleccionar_meses(self, valor: bool) -> None:
        for variable in self.vars_meses.values():
            variable.set(valor)

    def _seleccionar_rango_meses(self, desde: int, hasta: int) -> None:
        for indice, (numero, _) in enumerate(MESES, start=1):
            self.vars_meses[numero].set(desde <= indice <= hasta)

    def _elegir_destino(self) -> None:
        ruta = filedialog.askdirectory(
            title="Carpeta para temperatura CHIRTS-ERA5"
        )
        if ruta:
            self.var_destino.set(ruta)

    def _abrir_carpeta(self) -> None:
        destino = self.var_destino.get().strip()
        if not destino or not os.path.isdir(destino):
            messagebox.showwarning(
                "Carpeta",
                "Seleccione primero una carpeta de destino válida.",
            )
            return
        os.startfile(destino)  # noqa: S606

    def _log(self, mensaje: str) -> None:
        self.log_box.insert(
            tk.END, mensaje + ("" if mensaje.endswith("\n") else "\n")
        )
        self.log_box.see(tk.END)

    def _procesar_cola(self) -> None:
        try:
            while True:
                tipo, dato = self.cola.get_nowait()
                if tipo == "log":
                    self._log(dato)
                elif tipo == "progreso":
                    porcentaje, texto = dato
                    self.barra["value"] = porcentaje
                    self.lbl_estado.configure(text=texto)
                elif tipo == "fin":
                    self._ejecutando = False
                    self.btn_iniciar.configure(state=tk.NORMAL)
                    self.btn_cancelar.configure(state=tk.DISABLED)
                    estado, errores, cancelado, salidas = dato
                    self.lbl_estado.configure(text=estado)
                    if cancelado:
                        messagebox.showinfo(
                            "Proceso cancelado",
                            "Se conservan los rasters terminados. Si se alcanzó "
                            "a crear la tabla administrativa, lleva el sufijo "
                            "_PARCIAL.",
                        )
                    elif errores:
                        messagebox.showwarning(
                            "Proceso finalizado",
                            f"Terminó con {errores} archivo(s) no disponible(s) "
                            "o con error. Revise el registro.\n\n"
                            f"Salida: {salidas}",
                        )
                    else:
                        self.barra["value"] = 100
                        messagebox.showinfo(
                            "Proceso finalizado",
                            "Los GeoTIFF quedaron recortados a Colombia.\n\n"
                            f"Salida: {salidas}",
                        )
        except queue.Empty:
            pass
        self.root.after(120, self._procesar_cola)

    @staticmethod
    def _parse_anio(texto: str) -> int | None:
        texto = texto.strip()
        if not texto.isdigit():
            return None
        anio = int(texto)
        return anio if ANIO_MINIMO <= anio <= ANIO_MAXIMO else None

    def _iniciar(self) -> None:
        if self._ejecutando:
            return

        desde = self._parse_anio(self.var_anio_desde.get())
        hasta = self._parse_anio(self.var_anio_hasta.get())
        if desde is None or hasta is None:
            messagebox.showwarning(
                "Años",
                f"Ingrese años entre {ANIO_MINIMO} y {ANIO_MAXIMO}.",
            )
            return
        if desde > hasta:
            desde, hasta = hasta, desde

        variables = []
        if self.var_tmax.get():
            variables.append("tmax")
        if self.var_tmin.get():
            variables.append("tmin")
        if not variables:
            messagebox.showwarning(
                "Variables", "Seleccione Tmax, Tmin o ambas."
            )
            return

        meses = [
            mes for mes, variable in self.vars_meses.items() if variable.get()
        ]
        if not meses:
            messagebox.showwarning("Meses", "Seleccione al menos un mes.")
            return

        destino_texto = self.var_destino.get().strip()
        if not destino_texto:
            messagebox.showwarning(
                "Destino", "Seleccione una carpeta de destino."
            )
            return
        destino = Path(destino_texto)
        try:
            destino.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            messagebox.showerror(
                "Destino", f"No se pudo crear la carpeta:\n{exc}"
            )
            return

        nivel = self.var_nivel.get()
        calcular_estadisticas = self.var_estadisticas.get()
        formato_meses = self.var_formato_meses.get()
        try:
            validar_capas_incluidas(nivel, calcular_estadisticas)
            from recorte_colombia import bbox_colombia

            bbox = bbox_colombia(RUTA_COLOMBIA)
        except Exception as exc:
            messagebox.showerror(
                "Capas incluidas",
                f"No se pudo preparar el recorte o el resumen:\n\n{exc}",
            )
            return

        tareas_solicitadas = [
            Tarea(variable, anio, mes)
            for anio in range(desde, hasta + 1)
            for mes in sorted(meses)
            for variable in variables
        ]
        # Un mensual solo está completo después de terminar el mes. Evita pedir
        # por defecto meses futuros del año actual; si la fuente lleva algunos
        # días de retraso, el HTTP 404 de un mes cerrado se informa y se continúa.
        ahora = datetime.now()
        tareas = [
            tarea
            for tarea in tareas_solicitadas
            if tarea.anio < ahora.year or int(tarea.mes) < ahora.month
        ]
        futuras_omitidas = len(tareas_solicitadas) - len(tareas)
        if not tareas:
            messagebox.showwarning(
                "Periodos sin cerrar",
                "La selección solo contiene meses que todavía no han "
                "terminado. Seleccione al menos un mes ya cerrado.",
            )
            return
        if len(tareas) >= 240 and not messagebox.askyesno(
            "Descarga histórica",
            f"Se solicitaron {len(tareas):,} GeoTIFF. El proceso puede tardar "
            "varias horas, aunque solo conservará los recortes de Colombia.\n\n"
            "¿Desea continuar?",
        ):
            return

        self._cancelar = False
        self._ejecutando = True
        self.btn_iniciar.configure(state=tk.DISABLED)
        self.btn_cancelar.configure(state=tk.NORMAL)
        self.barra["value"] = 0
        self.log_box.delete("1.0", tk.END)
        self.lbl_estado.configure(text="Preparando…")

        omitir = self.var_omitir.get()
        marca = datetime.now().strftime("%Y%m%d_%H%M%S")

        def trabajador() -> None:
            escritor = None
            csv_salida = None
            parquet_salida = None
            completadas = 0
            descargadas = 0
            omitidas = 0
            errores = 0
            unidades = None
            total = len(tareas)

            try:
                if calcular_estadisticas:
                    self.cola.put(
                        (
                            "log",
                            f"Cargando límites de {nivel} desde "
                            "config/shapefile…",
                        )
                    )
                    unidades = cargar_unidades_administrativas(nivel)
                    escritor = EscritorEstadisticas(
                        destino,
                        nivel,
                        marca,
                        formato_meses=formato_meses,
                    )
                    self.cola.put(
                        (
                            "log",
                            f"Unidades administrativas: {len(unidades):,}.",
                        )
                    )
                    self.cola.put(
                        (
                            "log",
                            "Formato de la tabla: meses en "
                            f"{formato_meses.upper()}.",
                        )
                    )

                self.cola.put(
                    (
                        "log",
                        f"Iniciando {total:,} tarea(s), secuencialmente para "
                        "no saturar el equipo ni el servidor.",
                    )
                )
                if futuras_omitidas:
                    self.cola.put(
                        (
                            "log",
                            f"Meses aún no cerrados omitidos: "
                            f"{futuras_omitidas:,} tarea(s).",
                        )
                    )
                self.cola.put(
                    (
                        "log",
                        "El GeoTIFF mundial (~25 MB) se elimina después de "
                        "cada recorte.",
                    )
                )

                for indice, tarea in enumerate(tareas, start=1):
                    if self._cancelar:
                        self.cola.put(
                            ("log", "Cancelación solicitada por el usuario.")
                        )
                        break

                    salida = ruta_raster_salida(destino, tarea)
                    etiqueta = (
                        f"{tarea.variable.upper()} "
                        f"{tarea.anio}-{tarea.mes}"
                    )
                    self.cola.put(
                        (
                            "progreso",
                            (
                                100 * (indice - 1) / total,
                                f"[{indice}/{total}] {etiqueta}",
                            ),
                        )
                    )

                    try:
                        if omitir and salida.is_file():
                            omitidas += 1
                            self.cola.put(
                                (
                                    "log",
                                    f"[{indice}/{total}] Omitido (ya existe): "
                                    f"{salida.name}",
                                )
                            )
                        else:
                            self.cola.put(
                                (
                                    "log",
                                    f"[{indice}/{total}] Descargando y "
                                    f"recortando {etiqueta}…",
                                )
                            )
                            salida, info = descargar_y_recortar(
                                tarea,
                                destino,
                                bbox,
                                lambda: self._cancelar,
                            )
                            descargadas += 1
                            self.cola.put(
                                (
                                    "log",
                                    f"    ✓ {salida.name}: "
                                    f"{info['ancho']}×{info['alto']} px, "
                                    f"{info['bytes_destino'] / 1024:,.0f} KB",
                                )
                            )

                        if calcular_estadisticas and not self._cancelar:
                            self.cola.put(
                                (
                                    "log",
                                    f"    Calculando media por {nivel}…",
                                )
                            )
                            tabla = calcular_estadisticas_zonales(
                                salida, unidades, nivel, tarea
                            )
                            escritor.escribir(tabla)
                    except urllib.error.HTTPError as exc:
                        errores += 1
                        if exc.code == 404:
                            self.cola.put(
                                (
                                    "log",
                                    f"    ✗ No publicado por la fuente: "
                                    f"{etiqueta} (HTTP 404)",
                                )
                            )
                        else:
                            self.cola.put(
                                (
                                    "log",
                                    f"    ✗ Error HTTP {exc.code}: {etiqueta}",
                                )
                            )
                    except InterruptedError:
                        self._cancelar = True
                        self.cola.put(
                            ("log", "Tarea interrumpida por cancelación.")
                        )
                    except Exception as exc:
                        errores += 1
                        self.cola.put(
                            ("log", f"    ✗ Error en {etiqueta}: {exc}")
                        )
                        self.cola.put(
                            (
                                "log",
                                traceback.format_exc(limit=5),
                            )
                        )
                    finally:
                        completadas += 1
                        self.cola.put(
                            (
                                "progreso",
                                (
                                    100 * completadas / total,
                                    f"{completadas} / {total}",
                                ),
                            )
                        )
                    if self._cancelar:
                        break

                if escritor is not None:
                    csv_salida, parquet_salida = escritor.cerrar(
                        completo=not self._cancelar
                    )
                    escritor = None

                metadatos = escribir_metadatos(
                    destino,
                    marca=marca,
                    nivel=nivel,
                    variables=variables,
                    desde=desde,
                    hasta=hasta,
                    meses=meses,
                    calcular_estadisticas=calcular_estadisticas,
                    formato_meses=formato_meses,
                )
                self.cola.put(
                    (
                        "log",
                        f"\nResumen: {descargadas} descargados, "
                        f"{omitidas} reutilizados, {errores} con error.",
                    )
                )
                if csv_salida:
                    self.cola.put(("log", f"CSV: {csv_salida}"))
                if parquet_salida:
                    self.cola.put(("log", f"Parquet: {parquet_salida}"))
                self.cola.put(("log", f"Metadatos: {metadatos}"))
                estado = (
                    "Proceso cancelado"
                    if self._cancelar
                    else (
                        f"Finalizado con {errores} error(es)"
                        if errores
                        else "Proceso completado"
                    )
                )
                self.cola.put(
                    (
                        "fin",
                        (
                            estado,
                            errores,
                            self._cancelar,
                            str(destino),
                        ),
                    )
                )
            except Exception:
                errores += 1
                self.cola.put(
                    (
                        "log",
                        "ERROR GENERAL:\n" + traceback.format_exc(),
                    )
                )
                if escritor is not None:
                    try:
                        escritor.cerrar(completo=False)
                    except Exception:
                        self.cola.put(
                            (
                                "log",
                                "No se pudo cerrar la tabla parcial:\n"
                                + traceback.format_exc(),
                            )
                        )
                self.cola.put(
                    (
                        "fin",
                        (
                            "Proceso finalizado con error",
                            errores,
                            self._cancelar,
                            str(destino),
                        ),
                    )
                )

        threading.Thread(target=trabajador, daemon=True).start()

    def _solicitar_cancelacion(self) -> None:
        if self._ejecutando:
            self._cancelar = True
            self.lbl_estado.configure(text="Cancelando…")

    def _al_cerrar(self) -> None:
        if self._ejecutando:
            if not messagebox.askyesno(
                "Proceso en curso",
                "Hay una descarga en curso. ¿Cerrar de todas formas?",
            ):
                return
            self._cancelar = True
        self.root.destroy()

    def ejecutar(self) -> None:
        self.root.mainloop()


def main() -> int:
    VentanaTemperaturaChirtsEra5().ejecutar()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
