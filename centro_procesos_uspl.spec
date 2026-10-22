# -*- mode: python ; coding: utf-8 -*-
# Spec de PyInstaller para el Centro de Procesos USPL.
#
# Los scripts legados NO se compilan dentro del exe: viajan como archivos
# .py en la carpeta dist/<app>/scripts junto con config/. Por eso todas sus
# dependencias se declaran aquí como hiddenimports (PyInstaller no puede
# descubrirlas analizando run_app.py).

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

OCULTOS = [
    # Interfaz legada (Tkinter) usada por los scripts
    "tkinter",
    "tkinter.filedialog",
    "tkinter.messagebox",
    "tkinter.ttk",
    "tkinter.scrolledtext",
    "tkinter.simpledialog",
    "customtkinter",
    # Datos
    "pandas",
    "polars",
    "numpy",
    "scipy",
    "scipy.stats",
    "openpyxl",
    "xlsxwriter",
    "fuzzywuzzy",
    "fuzzywuzzy.fuzz",
    "psutil",
    # Geoespacial (inundaciones + Observatorio CHIRPS: descarga con recorte a
    # Colombia y extracción de precipitación)
    "geopandas",
    "shapely",
    "shapely.geometry",
    "pyogrio",
    "fiona",
    "pyproj",
    "rasterio",
    "rasterio.sample",
    "rasterio.vrt",
    "rasterio.windows",
    "rasterio.transform",
    "rasterstats",
    "affine",
    "pyarrow",
    "pyarrow.parquet",
    # Clima mensual: descarga de radiación solar ERA5-Land (Copernicus)
    "cdsapi",
    "ecmwf.datastores",
    "ecmwf.datastores.legacy_client",
    "requests",
    "tqdm",
    # Base de datos
    "psycopg2",
    "psycopg2.extras",
    "dotenv",
    # Excel COM (exportar acopio mensual)
    "win32com",
    "win32com.client",
    "pythoncom",
    "pywintypes",
]

OCULTOS += collect_submodules("rasterio")
OCULTOS += collect_submodules("ecmwf.datastores")

DATOS = [
    ("app/assets", "app/assets"),
]
DATOS += collect_data_files("customtkinter")
# GDAL/PROJ necesitan sus archivos de datos para abrir y georreferenciar los
# rasters CHIRPS dentro del ejecutable congelado.
DATOS += collect_data_files("rasterio")
DATOS += collect_data_files("pyproj")

a = Analysis(
    ["run_app.py"],
    pathex=[],
    binaries=[],
    datas=DATOS,
    hiddenimports=OCULTOS,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "PySide6.QtWebEngineCore",
        "PySide6.QtWebEngineWidgets",
        "PySide6.Qt3DCore",
        "PySide6.QtCharts",
        "PySide6.QtMultimedia",
        "matplotlib",
        "IPython",
    ],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="Centro de Procesos USPL",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    icon="app/assets/icono.ico",
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="Centro de Procesos USPL",
)
