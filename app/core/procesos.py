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
            "Shapefile/GeoPackage de inundación, de censo bovino (puntos) y "
            "de predios catastrales; carpeta de salida."
        ),
        salida=(
            "GeoPackage de predios afectados, puntos bovinos afectados, "
            "intersección inundación–predio y Excel multi-hoja para jefatura."
        ),
        notas=(
            "Requiere geopandas, shapely y pyogrio. Capas grandes pueden "
            "tardar varios minutos; la ventana muestra barra de progreso."
        ),
    ),
]

_POR_ID = {p.id: p for p in REGISTRO}


def obtener(id_proceso: str) -> Proceso:
    return _POR_ID[id_proceso]


def por_categoria(categoria: str) -> list[Proceso]:
    return [p for p in REGISTRO if p.categoria == categoria]
