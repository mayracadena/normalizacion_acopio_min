"""Registro central de procesos disponibles en la aplicación.

Cada proceso legado se describe aquí una sola vez: qué es, en qué pestaña
aparece, cómo se ejecuta y qué precauciones requiere. La interfaz se
construye automáticamente a partir de este registro.

Tipos de ejecución:
  - "ventana":     el script abre su propia ventana (Tkinter). Se lanza como
                   proceso independiente; la app principal lo supervisa.
  - "cli":         el script se ejecuta sin ventana, con argumentos. La app
                   le construye un formulario nativo.
  - "powershell":  script .ps1 (respaldo de base de datos).

`normalizador_periodo_liquidado.py` y `kobo_archivos.py` son módulos internos:
NO se registran como procesos ejecutables (el segundo se expone como
herramienta nativa en Utilidades, importando sus funciones directamente).
"""

from __future__ import annotations

from dataclasses import dataclass, field


CAT_NORMALIZACION = "Normalización"
CAT_CONSOLIDACION = "Consolidación"
CAT_CRUCES = "Cruces y validaciones"
CAT_REPORTES = "Reportes"
CAT_BASEDATOS = "Base de datos"
CAT_UTILIDADES = "Utilidades"
CAT_OBSERVATORIO = "Observatorio"
# Procesos con pestaña propia que no se listan como tarjetas en ninguna otra
CAT_CLIMA = "Clima mensual"
# La pestaña «Georreferenciación» lanza este proceso. No aparece como tarjeta.
CAT_GEORREFERENCIACION = "Georreferenciación"
# La pestaña «Cruce catastral» lanza este proceso. No aparece como tarjeta.
CAT_CRUCE_CATASTRO = "Cruce catastral"

CATEGORIAS_PROCESOS = [
    CAT_NORMALIZACION,
    CAT_CONSOLIDACION,
    CAT_CRUCES,
    CAT_REPORTES,
]


@dataclass(frozen=True)
class Proceso:
    id: str
    titulo: str
    descripcion: str
    categoria: str
    script: str
    tipo: str = "ventana"          # ventana | cli | powershell
    escribe_bd: bool = False       # exige confirmación obligatoria
    soporta_dry_run: bool = False  # ofrece simulación sin escribir en BD
    tablas_bd: tuple[str, ...] = ()
    entrada: str = ""              # qué debe preparar el usuario
    salida: str = ""               # qué produce el proceso
    notas: str = ""


REGISTRO: list[Proceso] = [
    # ------------------------------------------------------ Normalización
    Proceso(
        id="normalizar_liquidacion",
        titulo="Normalizar cabeceros de liquidación",
        descripcion=(
            "Estandariza los encabezados y fechas de los archivos Excel de "
            "liquidación de leche antes de consolidarlos."
        ),
        categoria=CAT_NORMALIZACION,
        script="normalizar_liquidacion_cabeceros.py",
        entrada="Carpeta con los archivos Excel de liquidación originales.",
        salida="Archivos normalizados y reporte de procesamiento.",
        notas="Usa los archivos de la pestaña Configuraciones (cabeceros_mapeo, fechas).",
    ),
    Proceso(
        id="normalizar_laboratorio",
        titulo="Normalizar cabeceros de laboratorio",
        descripcion=(
            "Estandariza los encabezados, fechas y valores numéricos de los "
            "archivos Excel de resultados de laboratorio."
        ),
        categoria=CAT_NORMALIZACION,
        script="normalizar_laboratorio_cabeceros.py",
        entrada="Carpeta con los archivos Excel de laboratorio originales.",
        salida="Archivos normalizados y reporte de procesamiento.",
    ),
    Proceso(
        id="generar_tipo_planta",
        titulo="Generar normalización de tipo de planta",
        descripcion=(
            "Regenera el archivo de configuración NormalizarTipoPlanta a "
            "partir de la base de plantas USP (hoja BD_PLANTAS)."
        ),
        categoria=CAT_NORMALIZACION,
        script="generar_normalizacion_tipo_planta.py",
        entrada="Archivo BASE DE PLANTAS USP (se solicita al iniciar).",
        salida="Excel de normalización actualizado.",
        notas="El resultado alimenta la carpeta de Configuraciones.",
    ),
    # ------------------------------------------------------ Consolidación
    Proceso(
        id="consolidado_liquidacion",
        titulo="Consolidado de liquidación",
        descripcion=(
            "Une todos los archivos normalizados de liquidación en un solo "
            "consolidado, aplicando normalizaciones de departamento, municipio, "
            "proveedor y planta."
        ),
        categoria=CAT_CONSOLIDACION,
        script="consolidado_liquidacion.py",
        entrada="Carpeta con archivos de liquidación normalizados.",
        salida="Excel consolidado (DATOS) + reporte de errores.",
    ),
    Proceso(
        id="consolidado_laboratorio",
        titulo="Consolidado de laboratorio",
        descripcion=(
            "Une los archivos de laboratorio normalizados en un consolidado, "
            "validando fechas, rangos y duplicados."
        ),
        categoria=CAT_CONSOLIDACION,
        script="consolidado_laboratorio.py",
        entrada="Carpeta con archivos de laboratorio normalizados.",
        salida="Excel consolidado + reporte multi-hoja.",
    ),
    Proceso(
        id="depurador_liquidacion",
        titulo="Depurador de liquidación",
        descripcion=(
            "Elimina filas duplicadas del consolidado y conserva la última "
            "versión cargada de cada archivo según el registro histórico."
        ),
        categoria=CAT_CONSOLIDACION,
        script="depurador_liquidacion.py",
        entrada="Excel consolidado de liquidación.",
        salida="Excel depurado + advertencias.",
        notas="Usa REGISTRO HISTORICO DE REPORTES.xlsm de Configuraciones.",
    ),
    # ------------------------------------------------------ Cruces
    Proceso(
        id="cruce_liquidacion_acopio",
        titulo="Cruce liquidación – acopio",
        descripcion=(
            "Cruza los datos de liquidación contra los de acopio y aplica las "
            "validaciones de negocio (coincidencias y no coincidencias)."
        ),
        categoria=CAT_CRUCES,
        script="cruce_liquidacion_acopio.py",
        entrada="Consolidado de liquidación y archivo de acopio para cruce.",
        salida="RESULTADO_CRUCE con hojas Coincidencias / No_Match.",
    ),
    Proceso(
        id="analizador_laboratorio",
        titulo="Analizador de calidad de leche (laboratorio)",
        descripcion=(
            "Análisis estadístico integral de resultados de laboratorio "
            "lácteo: valores atípicos, distribuciones y validaciones."
        ),
        categoria=CAT_CRUCES,
        script="leche_lab_analyzer_v1_6_corregido (1).py",
        entrada="Excel con resultados de laboratorio.",
        salida="Reporte analítico multi-hoja.",
    ),
    # ------------------------------------------------------ Reportes
    Proceso(
        id="reporte_diferencias",
        titulo="Reporte de diferencias liquidación – acopio",
        descripcion=(
            "Compara litros y número de comprobantes por planta y período "
            "entre los consolidados y el resultado del cruce."
        ),
        categoria=CAT_REPORTES,
        script="reporte_diferencias_liquidacion_acopio.py",
        entrada="Consolidado de liquidación, consolidado de acopio y RESULTADO_CRUCE.",
        salida="Reporte de diferencias con formato.",
    ),
    Proceso(
        id="reporte_errores",
        titulo="Generador de reportes de errores",
        descripcion=(
            "Convierte un Excel de errores en un reporte formateado listo "
            "para compartir."
        ),
        categoria=CAT_REPORTES,
        script="generador_reportes_errores.py",
        entrada="Excel de errores generado por otros procesos.",
        salida="Reporte de errores con formato institucional.",
    ),
    # ------------------------------------------------------ Base de datos
    Proceso(
        id="cargar_acopio",
        titulo="Cargar acopio",
        descripcion=(
            "Carga los volúmenes de acopio a la base de datos. Evita duplicar "
            "archivos ya cargados y registra la operación en el log de cargas."
        ),
        categoria=CAT_BASEDATOS,
        script="cargar_acopio.py",
        escribe_bd=True,
        tablas_bd=("reportes_usp.acopio", "reportes_usp.acopio_archivo", "reportes_usp.etl_carga_log"),
        entrada="Excel de acopio (hoja IDENTIFICADOR LIQUIDACION).",
        salida="Registros insertados + resumen en pantalla.",
    ),
    Proceso(
        id="cargar_liquidacion",
        titulo="Cargar liquidación",
        descripcion=(
            "Carga el consolidado de liquidación a la base de datos, "
            "comprobante por comprobante."
        ),
        categoria=CAT_BASEDATOS,
        script="cargar_liquidacion.py",
        escribe_bd=True,
        tablas_bd=("reportes_usp.liquidacion", "reportes_usp.liquidacion_comprobante", "reportes_usp.etl_carga_log"),
        entrada="Excel consolidado de liquidación.",
        salida="Registros insertados + resumen en pantalla.",
    ),
    Proceso(
        id="cargar_liquidacion_uspl",
        titulo="Cargar liquidación USPL (consolidada)",
        descripcion=(
            "Carga el consolidado a la tabla liquidacion_consolidada. No "
            "inserta claves ya existentes y completa columnas vacías."
        ),
        categoria=CAT_BASEDATOS,
        script="cargar_liquidacion_uspl.py",
        escribe_bd=True,
        tablas_bd=("reportes_usp.liquidacion_consolidada",),
        entrada="Excel consolidado (se solicita al iniciar).",
        salida="Resumen: insertados, actualizados, sin cambios, errores.",
        notas="El resumen aparece en el visor de logs de la app.",
    ),
    Proceso(
        id="cargar_fedegan",
        titulo="Cargar Fedegán (acopio mensual)",
        descripcion=(
            "Carga la información mensual de acopio de Fedegán al "
            "observatorio. Permite simulación (dry-run) antes de la carga real."
        ),
        categoria=CAT_BASEDATOS,
        script="cargar_fedegan.py",
        tipo="cli",
        escribe_bd=True,
        soporta_dry_run=True,
        tablas_bd=("observatorio.fedegan_acopio_mensual", "reportes_usp.etl_carga_log"),
        entrada="Excel de Fedegán y hoja a cargar.",
        salida="Resumen de registros leídos, insertados y omitidos.",
    ),
    Proceso(
        id="cargar_kobo_historico",
        titulo="Cargar Kobo histórico",
        descripcion=(
            "Actualiza la tabla kobo_historico desde el archivo REGISTRO "
            "HISTORICO DE REPORTES (inserta o actualiza cada registro)."
        ),
        categoria=CAT_BASEDATOS,
        script="cargar_kobo_historico.py",
        tipo="cli",
        escribe_bd=True,
        tablas_bd=("reportes_usp.kobo_historico",),
        entrada="REGISTRO HISTORICO DE REPORTES.xlsm (por defecto el de Configuraciones).",
        salida="Registros insertados/actualizados en la base.",
        notas="No dispone de simulación: la carga es siempre real.",
    ),
    # ------------------------------------------------------ Utilidades
    Proceso(
        id="organizar_liquidacion",
        titulo="Organizar liquidación por periodo",
        descripcion=(
            "Clasifica los Excel de liquidación en carpetas según la columna "
            "PERIODO REPORTE del registro histórico (ej. mayo 2026, junio 2026). "
            "Permite elegir la carpeta a procesar y genera un Excel de "
            "trazabilidad (origen → destino)."
        ),
        categoria=CAT_UTILIDADES,
        script="organizar_liquidacion_por_periodo.py",
        tipo="ventana",
        entrada=(
            "Carpeta de liquidación (raíz o un lote Liquidacion YYYY-MM-DD) "
            "y REGISTRO HISTORICO DE REPORTES."
        ),
        salida=(
            "Archivos movidos a carpetas por periodo + reporte Excel en logs "
            "(carpeta_origen → carpeta_destino)."
        ),
        notas=(
            "Por defecto solo procesa carpetas pendientes (omite las ya "
            "organizadas tipo 'mayo 2026'). Use simulación antes de mover."
        ),
    ),
    Proceso(
        id="backup_db",
        titulo="Respaldo de base de datos",
        descripcion=(
            "Genera un respaldo completo de la base de datos con pg_dump y "
            "mantiene la rotación semanal, mensual y anual."
        ),
        categoria=CAT_UTILIDADES,
        script="backup_db.ps1",
        tipo="powershell",
        entrada="Ninguna. Usa las credenciales del archivo .env.",
        salida="Archivo .backup en la carpeta de respaldos configurada.",
        notas="Requiere pg_dump instalado y accesible en el equipo.",
    ),
    Proceso(
        id="afectaciones_inundacion",
        titulo="Afectaciones por inundación (censo bovino y catastro)",
        descripcion=(
            "Cruza polígonos de inundación, predios catastrales y puntos del "
            "censo bovino. Calcula predios afectados, área inundada por predio, "
            "puntos y animales posiblemente impactados (incluye puntos en "
            "predios afectados aunque no caigan sobre el agua, y puntos en "
            "inundación sin cobertura catastral)."
        ),
        categoria=CAT_UTILIDADES,
        script="analisis_afectaciones_inundacion.py",
        tipo="ventana",
        entrada=(
            "Shapefile/GeoPackage de inundación, de censo bovino (puntos) y la "
            "capa catastral; carpeta de salida. Como catastro conviene usar "
            "RECOPILACION_BASE_CATASTRAL_COLOMBIA.gpkg y marcar sus dos capas."
        ),
        salida=(
            "GeoPackage de predios afectados, puntos bovinos afectados, "
            "intersección inundación–predio y Excel multi-hoja para jefatura."
        ),
        notas=(
            "Requiere geopandas, shapely y pyogrio. Del geopaquete solo se leen "
            "los predios que puede tocar la inundación: las dos capas se unen "
            "por «codigo», se deja un registro por predio (la base lo repite por "
            "cada derecho) y a los que solo traen código se les completa "
            "departamento y municipio por DIVIPOLA."
        ),
    ),
    Proceso(
        id="afectaciones_incendio",
        titulo="Afectaciones por incendio forestal (censo bovino y catastro)",
        descripcion=(
            "Mismo cruce que el de inundación, con áreas incendiadas: cicatrices "
            "de incendio, predios catastrales y puntos del censo bovino. Calcula "
            "predios afectados, área quemada por predio, puntos y animales "
            "posiblemente impactados, y resume la afectación por cicatriz "
            "(severidad, confianza y fechas)."
        ),
        categoria=CAT_UTILIDADES,
        script="analisis_afectaciones_incendio.py",
        tipo="ventana",
        entrada=(
            "Shapefile/GeoPackage de áreas incendiadas (p. ej. "
            "incendios_areas_colombia.shp), de censo bovino (puntos) y la capa "
            "catastral; carpeta de salida."
        ),
        salida=(
            "GeoPackage de predios afectados, puntos bovinos afectados, "
            "intersección incendio–predio y Excel multi-hoja con hoja de "
            "afectación por cicatriz."
        ),
        notas=(
            "Requiere geopandas, shapely y pyogrio. Mismas reglas que "
            "inundación: el punto en un predio afectado cuenta aunque no caiga "
            "sobre la cicatriz, y el punto sobre la cicatriz sin catastro cuenta "
            "sin predio vinculado."
        ),
    ),
    Proceso(
        id="afectaciones_sismo",
        titulo="Afectaciones por sismo (intensidad instrumental)",
        descripcion=(
            "Cruza la huella de intensidad instrumental del sismo (ShakeMap, "
            "mi.shp) con las secciones rurales y urbanas del DANE, los "
            "municipios, las plantas de leche, el censo bovino y el catastro. "
            "A cada elemento le asigna la banda de intensidad que aporta más "
            "área, su nivel en la escala de Mercalli y el daño potencial, y "
            "reparte la población del censo DANE por banda."
        ),
        categoria=CAT_UTILIDADES,
        script="analisis_afectaciones_sismo.py",
        tipo="ventana",
        entrada=(
            "Shapefile de intensidad instrumental del sismo (mi.shp del "
            "ShakeMap) y carpeta de salida. Opcionalmente las secciones "
            "rurales y urbanas del DANE, MGN_ADM_MPIO_GRAFICO.shp, los puntos "
            "del censo bovino y la capa catastral; la que se deje vacía "
            "simplemente no genera su producto. Las plantas se traen de la "
            "vista v_plantas_qgis de la base USPL."
        ),
        salida=(
            "Shapefiles de secciones rurales y urbanas afectadas (con sus "
            "piezas por banda), municipios, plantas de leche, predios del "
            "censo bovino y GeoPackage de predios catastrales. Cada capa lleva "
            "al lado un Excel de control del mismo nombre con su tabla de "
            "atributos, más el informe ejecutivo AFECTACION_SISMO: portada con "
            "cifras clave calculadas por fórmula, tablas coloreadas con la "
            "escala oficial del ShakeMap, metodología y diccionario de datos."
        ),
        notas=(
            "Requiere geopandas, shapely, pyogrio y psycopg2 para las plantas. "
            "A diferencia de incendio e inundación, un sismo cubre el "
            "territorio de forma continua: casi todo polígono dentro de la "
            "huella queda 100 % expuesto, así que lo que informa no es el "
            "porcentaje de área sino la banda (MMI_MAY, la de mayor área, y "
            "MMI_MAX, la más alta que lo toca). El catastro se recorre por una "
            "malla de 20 km y solo se exporta la geometría de los predios con "
            "punto del censo, salvo que se marque la casilla de capa completa."
        ),
    ),
    Proceso(
        id="afectaciones_sequia",
        titulo="Predios bovinos en zonas de sequía",
        descripcion=(
            "Cruza las zonas de sequía suavizadas del visor (shapefile de "
            "isobandas de percentil) con la base georreferenciada de predios "
            "bovinos, una fila por CODIGO_SIT. Para toda Colombia, un "
            "departamento o algunos municipios. Arma el Excel de predios "
            "afectados con su clase de sequía y los resúmenes por categoría, "
            "departamento y municipio."
        ),
        categoria=CAT_UTILIDADES,
        script="analisis_afectaciones_sequia.py",
        tipo="ventana",
        entrada=(
            "zonas_sequia_suavizadas.shp (o su .zip o su carpeta), "
            "georreferenciacion_censo_*.gpkg y carpeta de salida."
        ),
        salida=(
            "Predios_bovinos_afectacion_sequia_<ámbito>_<ciclo>_<fecha>.xlsx con "
            "el detalle y resúmenes calculados con fórmulas, y opcionalmente un "
            "GeoPackage del mismo nombre con los puntos afectados para QGIS."
        ),
        notas=(
            "Un predio está afectado si su punto cae dentro de un polígono, y "
            "toma la clase de ese polígono; si dos se solapan, gana la más "
            "severa. El filtro usa DEPARTAMENTO y MUNICIPIO de la base de "
            "predios, no la geometría. Para todo el país tarda cerca de minuto "
            "y medio y el Excel pesa unos 50 MB."
        ),
    ),
    Proceso(
        id="exportar_acopio_mensual",
        titulo="Exportar acopio por mes",
        descripcion=(
            "Parte el consolidado de acopio (tabla dinámica IDENTIFICADOR "
            "LIQUIDACION) en un Excel por mes de PERIODO REPORTE, por ejemplo "
            "acopio_junio_2026.xlsx. Útil cuando llega un consolidado nuevo y "
            "solo se necesitan uno o varios meses."
        ),
        categoria=CAT_UTILIDADES,
        script="exportar_acopio_mensual.py",
        tipo="cli",
        entrada=(
            "Consolidado de acopio con hoja IDENTIFICADOR LIQUIDACION y tabla "
            "dinámica; año(s) y mes(es) a exportar; carpeta de salida."
        ),
        salida="Uno o más archivos acopio_<mes>_<año>.xlsx (valores, sin pivot).",
        notas=(
            "Requiere Microsoft Excel instalado. El filtro es por periodo de "
            "reporte: un mayo reportado tarde sale en acopio_mayo_…, no en junio. "
            "Si el archivo de salida ya existe, se reescribe."
        ),
    ),
    # ------------------------------------------------------ Clima mensual
    #
    # Lo lanza la pestaña «Clima mensual» con sus propios argumentos; no tiene
    # tarjeta. Reúne descarga + Excel municipal/departamental/censo de las
    # cuatro variables, para no tener que abrir las ventanas de abajo cada mes.
    Proceso(
        id="clima_mensual",
        titulo="Clima mensual (descarga y Excel)",
        descripcion=(
            "Descarga los meses nuevos de precipitación CHIRPS, temperatura "
            "CHIRTS-ERA5 y radiación solar ERA5-Land y regenera los Excel "
            "municipal, departamental y del censo bovino."
        ),
        categoria=CAT_CLIMA,
        script="clima_mensual.py",
        tipo="cli",
        salida=(
            "Excel con nombre fijo en <carpeta base>/RESULTADOS CLIMA: último "
            "mes, serie mensual, normal 1991-2020 y anomalía."
        ),
    ),
    # La lanza la misma pestaña, con su propio botón, para que una descarga
    # larga de SWI no bloquee la de CHIRPS. Tampoco tiene tarjeta suelta.
    Proceso(
        id="sequia_mensual",
        titulo="Sequía mensual SWI040",
        descripcion=(
            "Descarga los días que falten del Soil Water Index SWI040, calcula "
            "la media del mes recortada a Colombia, el percentil del mismo mes "
            "desde 2007 y los polígonos suavizados de las zonas de sequía, y regenera el Excel municipal "
            "y departamental."
        ),
        categoria=CAT_CLIMA,
        script="sequia_mensual.py",
        tipo="cli",
        salida=(
            "GeoTIFF en <carpeta base>/tif sequia/rasters_colombia/{swi040,percentil,"
            "clases,dias}, Excel en RESULTADOS CLIMA/Municipal/sequia_municipal.xlsx y "
            "RESULTADOS CLIMA/Departamental/sequia_departamental.xlsx, y shapefile en "
            "RESULTADOS CLIMA/Shapefile sequia/AAAA-MM."
        ),
    ),
    # Lo abre la pestaña «Georreferenciación». No tiene tarjeta.
    Proceso(
        id="georreferenciacion_censo",
        titulo="Georreferenciación del censo de vacunación",
        descripcion=(
            "Arma un padrón de una fila por CODIGO_SIT con una coordenada dentro "
            "de Colombia y los animales del ciclo o de los ciclos elegidos."
        ),
        categoria=CAT_GEORREFERENCIACION,
        script="georreferenciacion_censo.py",
        tipo="cli",
        entrada="Parquet del censo de vacunación, con CODIGO_SIT y la columna ciclo.",
        salida=(
            "Excel, CSV, Parquet o una capa de puntos en WGS84: "
            "shapefile, GeoJSON, KML o geopaquete."
        ),
        notas=(
            "La coordenada sale del histórico completo y tiene que caer en el "
            "MGN 2024. Si la más reciente queda por fuera, se usa una anterior "
            "o se corrige el signo de la longitud contra el departamento o "
            "municipio del DANE. Los animales se suman por ciclo. No usa la "
            "columna entera CICLO para ordenar."
        ),
    ),
    # Lo abre la pestaña «Cruce catastral». No tiene tarjeta.
    Proceso(
        id="cruce_catastro",
        titulo="Cruce de puntos del censo con la base catastral",
        descripcion=(
            "Ubica cada CODIGO_SIT dentro de un solo predio catastral. "
            "Si los polígonos se solapan, se queda el de menor área de terreno."
        ),
        categoria=CAT_CRUCE_CATASTRO,
        script="cruce_catastro.py",
        tipo="cli",
        entrada="Puntos con CODIGO_SIT y el geopaquete catastral.",
        salida=(
            "Tabla con CODIGO_SIT y codigo_catastral en Parquet, Excel, CSV "
            "o una capa de puntos en WGS84."
        ),
        notas=(
            "La unión es por ubicación. Un predio puede contener varios puntos. "
            "Un punto no se asigna a más de un predio."
        ),
    ),
    # ------------------------------------------------------ Observatorio
    Proceso(
        id="analizar_temperatura_geotiff",
        titulo="Temperatura CHIRTS-ERA5 (Tmax/Tmin · Colombia)",
        descripcion=(
            "Analiza los GeoTIFF Tmax/Tmin de la carpeta y descarga solo los "
            "meses que falten. Permite ejecutar por separado departamento, "
            "municipio o una base de CODIGO SIT. Puede conservar cada periodo, "
            "la media climatológica mensual o la mediana climatológica "
            "mensual de los años seleccionados (un tipo por corrida)."
        ),
        categoria=CAT_OBSERVATORIO,
        script="analizar_temperatura_geotiff.py",
        tipo="ventana",
        entrada=(
            "Una sola carpeta base (lee de rasters_colombia/tmax y tmin, "
            "escribe en estadisticas), variables, rango de años y meses. Para "
            "CODIGO SIT: Excel/CSV con CODIGO SIT, departamento y municipio; "
            "latitud/longitud son opcionales, y las columnas se pueden elegir "
            "a mano si los encabezados no son los usuales."
        ),
        salida=(
            "CSV, Parquet y Excel por departamento o municipio, o los mismos "
            "formatos para CODIGO SIT, dentro de estadisticas. En modo híbrido "
            "usa el píxel si hay coordenadas y la media municipal si faltan. "
            "Las medias climatológicas no dejan GeoTIFF nuevos, salvo que se "
            "marque la casilla para guardarlos."
        ),
        notas=(
            "Fuente gratuita: CHIRTS-ERA5, Climate Hazards Center (UCSB), "
            "0,05° (~5 km), CC BY 4.0. Tmax mensual es el promedio de las "
            "máximas diarias, no el extremo absoluto del mes. La descarga de "
            "los meses faltantes se activa con una casilla dentro de la "
            "ventana y recorta a Colombia; los meses ya presentes no se "
            "vuelven a bajar. La media se calcula píxel a píxel; la mediana, "
            "sobre los valores ya extraídos (media_AAAA_AAAA_mes / "
            "mediana_AAAA_AAAA_mes). fuente_temperatura y match_municipio "
            "documentan el método usado para cada CODIGO SIT."
        ),
    ),
    Proceso(
        id="radiacion_solar_terraclimate",
        titulo="Radiación solar TerraClimate (srad · Colombia)",
        descripcion=(
            "Descarga la radiación solar mensual TerraClimate (onda corta "
            "descendente en superficie), conserva GeoTIFF recortados a Colombia "
            "y calcula medias por municipio o departamento. También analiza "
            "puntos, polígonos o bases híbridas de predios: píxel cuando hay "
            "coordenadas y media municipal cuando faltan. El resultado puede "
            "ser cada año y mes, la media climatológica o la mediana "
            "climatológica mensual."
        ),
        categoria=CAT_OBSERVATORIO,
        script="radiacion_solar_terraclimate.py",
        tipo="ventana",
        entrada=(
            "Rango de años y meses, métrica (W/m² o kWh/m²/mes), carpeta de "
            "destino y nivel administrativo. Opcionalmente, shapefile/GPKG de "
            "puntos o polígonos, o Excel/CSV con latitud, longitud, departamento "
            "y municipio para el modo híbrido."
        ),
        salida=(
            "GeoTIFF mensuales en rasters_colombia/srad; CSV y Parquet por "
            "municipio/departamento en formato ancho o largo; para un archivo "
            "adicional, GeoPackage, Parquet y CSV/Excel cuando el tamaño lo permite."
        ),
        notas=(
            "Fuente gratuita: TerraClimate (University of Idaho/NKN), variable "
            "srad, 1/24° (~4 km), W/m². La opción de energía aplica "
            "kWh/m²/mes = W/m² × 24 × días del mes / 1000. La descarga usa el "
            "servicio NCSS y solicita únicamente la ventana de Colombia; aplica "
            "scale_factor/offset antes de crear el GeoTIFF. TerraClimate es un "
            "producto climático interpolado y no sustituye mediciones de estación "
            "ni un estudio fotovoltaico de sitio."
        ),
    ),
    Proceso(
        id="precipitacion_chirps",
        titulo="Precipitación CHIRPS (mensual y acumulada)",
        descripcion=(
            "Extrae precipitación de rasters CHIRPS mensuales sobre polígonos "
            "(municipio/departamento), puntos de un shapefile/GeoPackage "
            "(predios, censo) o un Excel/CSV con latitud y longitud. "
            "Modo híbrido: si el predio tiene coords usa el punto; si no, el "
            "valor del municipio (p. ej. BASE_PREDIOS_2C), reutilizando un "
            "resultado municipal ya calculado o el shapefile DANE. Incluye "
            "columna de acumulado y filtra por años/meses. Permite entregar "
            "cada año y mes, la media climatológica (media_AAAA_AAAA_enero) o "
            "la mediana (mediana_AAAA_AAAA_enero), igual que temperatura y "
            "radiación."
        ),
        categoria=CAT_OBSERVATORIO,
        script="precipitacion_chirps.py",
        tipo="ventana",
        entrada=(
            "Una sola carpeta base (lee de rasters_colombia y sugiere "
            "estadisticas como salida) y el nivel: departamento o municipio "
            "con las capas DANE incluidas, sin pedir ningún shapefile. Para "
            "puntos o predios: shapefile/GPKG o Excel/CSV con lat/lon y "
            "depto/municipio; opcional, un resultado municipal ya calculado "
            "(Excel/Parquet con columnas AAAA_mes) para el respaldo híbrido."
        ),
        salida=(
            "GeoPackage (.gpkg) principal con geometría y precipitación "
            "mensual/acumulada; Parquet; CSV/Excel si caben. En híbrido: "
            "fuente_precip (punto|municipio|municipio_rescate|sin_dato), "
            "match_municipio (exacto|similitud|sin_match) y CSV de municipios "
            "sin match."
        ),
        notas=(
            "Los meses que falten en rasters_colombia se descargan de CHIRPS "
            "2.0 y se recortan a Colombia (casilla dentro de la ventana); los "
            "que ya están no se vuelven a bajar. "
            "Requiere geopandas, rasterio, rasterstats y pyarrow; python-calamine "
            "acelera mucho la lectura de Excel grandes. En puntos usa índices de "
            "píxel + procesos en paralelo por mes (configurable). "
            "Salida: .gpkg + .parquet (a gran escala los meses van en Parquet). "
            "Híbrido conserva todas las filas del Excel de predios; las filas sin "
            "lat/lon toman el valor municipal y quedan sin geometría. "
            "Millones de puntos × cientos de meses: reserve RAM (~5 GB por cada "
            "2M×560 float32) y use SSD. Polígonos: promedio zonal secuencial."
        ),
    ),
    # ------------------------------------ Observatorio · cargue de eventos
    #
    # Estos cuatro procesos llegaron del sitio web publico del Observatorio en
    # septiembre de 2026. Alli no debian estar: el sitio solo consulta la base,
    # y todo lo que escribe en ella vive en esta herramienta.
    #
    # Escriben en la base que LEE EL SITIO, que no siempre es la misma de los
    # demas procesos. Ver observatorio_bd.py y las variables OBS_DB_* del .env.
    Proceso(
        id="cargar_cicatrices",
        titulo="Incendios · cargar cicatrices de quema (shapefile)",
        descripcion=(
            "Carga en observatorio.incendios los poligonos de area quemada que "
            "produce el proceso de Google Earth Engine (S2_dNBR_NRT_v2). Es el "
            "PRIMER paso de la publicacion de un incendio: las hectareas que "
            "muestra el sitio salen de estos poligonos, no del Excel."
        ),
        categoria=CAT_OBSERVATORIO,
        script="cargar_cicatrices.py",
        tipo="cli",
        escribe_bd=True,
        tablas_bd=("observatorio.incendios",),
        entrada=(
            "Shapefile *_areas.shp del proceso GEE, la etiqueta de la ventana "
            "(p. ej. 1-17) y sus fechas de inicio y fin."
        ),
        salida="Filas nuevas en observatorio.incendios, reproyectadas a EPSG:9377.",
        notas=(
            "Requiere ogr2ogr, que viene con PostgreSQL o con QGIS. Si el "
            "departamento y las fechas ya estan cargados, se niega a duplicar "
            "salvo que se use --reemplazar. En operativos de varias ventanas se "
            "corre una vez por ventana."
        ),
    ),
    Proceso(
        id="cargar_incendios",
        titulo="Incendios · publicar afectacion por municipio (Excel)",
        descripcion=(
            "Lee el Excel del cruce predial y publica la afectacion agregada a "
            "municipio en las tablas de paso del Observatorio. El detalle "
            "predial NO se sube: son ubicaciones de fincas concretas. Es el "
            "SEGUNDO paso, despues de cargar las cicatrices."
        ),
        categoria=CAT_OBSERVATORIO,
        script="cargar_incendios.py",
        tipo="cli",
        escribe_bd=True,
        tablas_bd=(
            "observatorio.incendios_municipio",
            "observatorio.incendios_municipio_severidad",
        ),
        entrada=(
            "Excel del cruce predial, el identificador del evento "
            "(p. ej. incendios-narino-2026-08) y el codigo DANE del "
            "departamento. Reconoce dos formatos: el libro formateado del "
            "contrato y la salida directa del geoproceso."
        ),
        salida=(
            "Una fila por municipio y ventana, mas la ventana 'acumulado' sin "
            "doble conteo, y su apertura por severidad y rango."
        ),
        notas=(
            "Cada corrida reemplaza el evento completo, asi que se puede "
            "republicar una correccion sin borrar nada antes. Reglas de conteo "
            "en docs/LEEME-incendios.md."
        ),
    ),
    Proceso(
        id="cargar_inundaciones",
        titulo="Inundaciones · publicar reporte del Observatorio",
        descripcion=(
            "Publica en observatorio.reporte los bloques agregados que dibuja "
            "el tablero de inundaciones. La geometria no va en el archivo: la "
            "pone PostGIS al responder."
        ),
        categoria=CAT_OBSERVATORIO,
        script="cargar_inundaciones.py",
        tipo="cli",
        escribe_bd=True,
        tablas_bd=("observatorio.reporte",),
        entrada=(
            "JSON con un bloque por clave. Obligatorios: municipios_props "
            "(metricas por divipola) y departamentos."
        ),
        salida="Un renglon por bloque en observatorio.reporte.",
        notas=(
            "Cada corrida reemplaza los bloques del evento. Para que el sitio "
            "muestre un evento nuevo por defecto hay que cambiar "
            "EVENTO_INUNDACIONES en el .env del sitio y reiniciarlo."
        ),
    ),
    # "actualizar_afectaciones" se saco de este registro el 2026-09-10: el
    # script se movio a app/servicios/actualizar_afectaciones.py, DENTRO del
    # sitio (Pagina USP 2024), para que la tarea programada del servidor y
    # este Centro de Procesos no compitan por la misma copia. No toca la
    # base, asi que instalarlo ahi no rompe el sitio de solo lectura. Ver
    # [[kobo-afectaciones-pecuarias]] en la memoria de Claude.
]

_POR_ID = {p.id: p for p in REGISTRO}


def obtener(id_proceso: str) -> Proceso:
    return _POR_ID[id_proceso]


def por_categoria(categoria: str) -> list[Proceso]:
    return [p for p in REGISTRO if p.categoria == categoria]
