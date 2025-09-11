"""
SISTEMA DE PROCESAMIENTO INDIVIDUAL DE DATOS DE ACOPIO LÁCTEO - VERSIÓN MEJORADA
================================================================================

Módulo mejorado para procesamiento y normalización individual de datos de acopio de leche cruda.
Aplica normalizaciones a departamento, municipio y tipo proveedor, conservando columnas originales.
Genera un archivo Excel consolidado con logs detallados de errores y procesos.

MEJORAS EN ESTA VERSIÓN:
- Sistema de logs robusto con diferentes niveles
- Registro detallado de errores y procesos
- Pestaña adicional "LOGS_ERRORES" en el archivo consolidado
- Métricas de procesamiento y estadísticas
- Mejor manejo de excepciones

Autor: Sistema Mejorado con Logs
Versión: 9.0 (Logs Detallados y Gestión de Errores)
Fecha: 2025
"""

import os  # Módulo para interactuar con el sistema de archivos
import glob  # Módulo para encontrar archivos con un patrón
import ctypes  # Módulo para verificar atributos de archivos (por ejemplo, archivos ocultos)
import logging  # Módulo para registrar mensajes de log
import tkinter as tk  # Módulo para la interfaz gráfica
from tkinter import filedialog, ttk, messagebox  # Componentes de tkinter para diálogos y barra de progreso
import pandas as pd  # Módulo para manipulación de datos (DataFrames)
import unicodedata  # Módulo para normalizar texto (eliminar acentos)
import re  # Módulo para expresiones regulares
from concurrent.futures import ThreadPoolExecutor, as_completed  # Módulos para procesamiento paralelo
from dataclasses import dataclass, field  # Módulo para crear clases de configuración
from typing import List, Tuple, Dict, Optional  # Tipos para anotaciones de tipo
from datetime import datetime
import traceback  # Para capturar trazas completas de errores

# ============================================================================
# CONFIGURACIÓN DEL SISTEMA MEJORADA
# ============================================================================

@dataclass
class ConfiguracionAcopio:
    """
    Clase para almacenar la configuración del sistema.
    
    Atributos:
        MAX_WORKERS: Número máximo de hilos para procesamiento paralelo
        HOJA_OBJETIVO: Nombre de la hoja de Excel a procesar
        ARCHIVO_CONSOLIDADO: Nombre del archivo consolidado generado
        REQUIRED_HEADERS: Lista de columnas requeridas en los archivos
    """
    
    MAX_WORKERS: int = 4  # Número máximo de hilos para procesamiento paralelo
    
    HOJA_OBJETIVO: str = "REG. LIQUIDACIÓN LECHE"  # Nombre de la hoja de Excel a procesar
    fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
    ARCHIVO_CONSOLIDADO: str = f"consolidado_liquidacion_DepMunTprov_{fecha_actual}.xlsx"  # Nombre del archivo consolidado generado
    
    REQUIRED_HEADERS: List[str] = field(default=None)  # Lista de columnas requeridas en los archivos de entrada
    
    def __post_init__(self):
        """Inicializa las columnas requeridas después de crear la instancia"""
        # Define las columnas requeridas para los archivos Excel de entrada
        self.REQUIRED_HEADERS = [
            "COMPROBANTE DE PAGO",
            "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
            "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
            "DEPARTAMENTO DEL PREDIO",
            "MUNICIPIO DEL PREDIO",
            "VEREDA DEL PREDIO",
            "CÓDIGO DE PREDIO",
            "TIPO DE PROVEEDOR",
            "PERIODO LIQUIDADO",
            "FECHA DE LIQUIDACIÓN",
            "PROMEDIO MÓVIL % PROTEÍNA",
            "PROMEDIO MÓVIL % GRASA",
            "PROMEDIO MÓVIL % SOLIDOS TOTALES",
            "PROMEDIO MÓVIL % UFC/ML X 1000",
            "PROMEDIO MÓVIL % RCS/ML X 1000",
            "CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)",
            "CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)",
            "HATO CERTIFICADO EN BPG ($/LT)",
            "CERTIFICACIÓN NTC 6550 (SI/NO)",
            "CONCEPTO DE PAGO",
            "BONIFICACIÓN POR FRIO ($/LT)",
            "BONIFICACIONES HIGIÉNICAS ($/LT)",
            "BONIFICACIONES VOLUNTARIAS ($/LT)",
            "DESCUENTO POR TRANSPORTE ($/LT)",
            "PRECIO PAGADO CALIDAD COMPOSICIONAL POR LITRO DE LECHE CRUDA ($/LT)",
            "PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)",
            "NÚMERO TOTAL DE LITROS COMPRADOS",
            "CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993",
            "TOTAL A PAGAR ($)"
        ]

# ============================================================================
# GESTOR DE LOGS MEJORADO
# ============================================================================

class GestorLogs:
    """
    Clase mejorada para gestionar logs del sistema.
    
    Funcionalidades:
    - Registra logs en memoria y archivo
    - Clasifica errores por tipo y severidad
    - Genera estadísticas de procesamiento
    - Crea DataFrame de logs para exportar a Excel
    """
    
    def __init__(self):
        self.logs_procesamiento = []  # Lista para logs generales de procesamiento
        self.logs_errores = []  # Lista específica para errores
        self.estadisticas = {  # Diccionario para estadísticas del procesamiento
            'archivos_procesados': 0,
            'archivos_con_errores': 0,
            'total_registros_procesados': 0,
            'errores_validacion': 0,
            'errores_normalizacion': 0,
            'errores_lectura': 0,
            'tiempo_inicio': datetime.now(),
            'tiempo_fin': None
        }
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def registrar_evento(self, tipo: str, archivo: str, mensaje: str, 
                        severidad: str = "INFO", detalles: Optional[str] = None):
        """
        Registra un evento en el sistema de logs.
        
        Args:
            tipo: Tipo de evento (PROCESAMIENTO, ERROR, VALIDACION, etc.)
            archivo: Nombre del archivo relacionado con el evento
            mensaje: Descripción del evento
            severidad: Nivel de severidad (INFO, WARNING, ERROR, CRITICAL)
            detalles: Información adicional sobre el evento
        """
        evento = {
            'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            'tipo': tipo,
            'archivo': archivo,
            'mensaje': mensaje,
            'severidad': severidad,
            'detalles': detalles or ""
        }
        
        # Almacena el evento en la lista correspondiente
        self.logs_procesamiento.append(evento)
        
        # Si es un error, también lo almacena en logs_errores
        if severidad in ['ERROR', 'CRITICAL']:
            self.logs_errores.append(evento)
            self.estadisticas['archivos_con_errores'] += 1
        
        # Registra en el logger estándar
        log_msg = f"{tipo} - {archivo}: {mensaje}"
        if severidad == "INFO":
            self.logger.info(log_msg)
        elif severidad == "WARNING":
            self.logger.warning(log_msg)
        elif severidad == "ERROR":
            self.logger.error(log_msg)
        elif severidad == "CRITICAL":
            self.logger.critical(log_msg)
    
    def incrementar_contador_error(self, tipo_error: str):
        """Incrementa el contador específico de un tipo de error"""
        if tipo_error in self.estadisticas:
            self.estadisticas[tipo_error] += 1
    
    def actualizar_estadistica(self, clave: str, valor):
        """Actualiza una estadística específica"""
        self.estadisticas[clave] = valor
    
    def finalizar_procesamiento(self):
        """Marca el fin del procesamiento y calcula estadísticas finales"""
        self.estadisticas['tiempo_fin'] = datetime.now()
        duracion = self.estadisticas['tiempo_fin'] - self.estadisticas['tiempo_inicio']
        self.estadisticas['duracion_total'] = str(duracion)
        
        self.registrar_evento(
            "RESUMEN", 
            "SISTEMA", 
            f"Procesamiento finalizado. Duración: {duracion}",
            "INFO",
            f"Estadísticas: {self.estadisticas}"
        )
    
    def obtener_dataframe_logs(self) -> pd.DataFrame:
        """
        Convierte los logs en un DataFrame de pandas para exportar.
        
        Returns:
            DataFrame con todos los logs del procesamiento
        """
        if not self.logs_procesamiento:
            return pd.DataFrame(columns=['timestamp', 'tipo', 'archivo', 'mensaje', 'severidad', 'detalles'])
        
        df_logs = pd.DataFrame(self.logs_procesamiento)
        
        # Agrega estadísticas al final del DataFrame
        estadisticas_rows = []
        for clave, valor in self.estadisticas.items():
            estadisticas_rows.append({
                'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                'tipo': 'ESTADISTICA',
                'archivo': 'RESUMEN',
                'mensaje': f'{clave}: {valor}',
                'severidad': 'INFO',
                'detalles': 'Estadística del procesamiento'
            })
        
        if estadisticas_rows:
            df_estadisticas = pd.DataFrame(estadisticas_rows)
            df_logs = pd.concat([df_logs, df_estadisticas], ignore_index=True)
        
        return df_logs

# ============================================================================
# CONFIGURACIÓN DE LOGGING MEJORADA
# ============================================================================

def configurar_logging(archivo_log: Optional[str] = None) -> None:
    """
    Configura el sistema de logging mejorado.
    
    Args:
        archivo_log: Ruta opcional para guardar logs en archivo
    """
    # Configuración básica del logging
    log_format = '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
    
    handlers = [logging.StreamHandler()]  # Salida a consola
    
    # Si se especifica archivo, también guarda en archivo
    if archivo_log:
        handlers.append(logging.FileHandler(archivo_log, encoding='utf-8'))
    
    logging.basicConfig(
        level=logging.INFO,
        format=log_format,
        handlers=handlers
    )

# ============================================================================
# CLASES DE NORMALIZACIÓN MEJORADAS
# ============================================================================

class NormalizadorTexto:
    """Clase mejorada para normalizar texto"""
    
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
    
    @staticmethod
    def eliminar_acentos(texto: str) -> str:
        """Elimina acentos de un texto de manera robusta"""
        if pd.isna(texto):  # Maneja valores nulos
            return ""
        try:
            texto_nfd = unicodedata.normalize('NFD', str(texto))  # Normaliza a forma NFD
            return re.sub(r'[\u0300-\u036f]', '', texto_nfd)  # Elimina marcas diacríticas
        except Exception:
            return str(texto)  # En caso de error, retorna el texto original convertido a string
    
    def normalizar_texto_completo(self, texto: str) -> str:
        """Normaliza texto de manera completa y robusta"""
        if pd.isna(texto):  # Maneja valores nulos
            return ""
        try:
            # Convierte a string y elimina espacios al inicio y final
            texto = str(texto).strip()
            # Reemplaza guiones bajos y múltiples espacios
            texto = re.sub(r'[_\s]+', ' ', texto)
            # Elimina acentos
            texto = self.eliminar_acentos(texto)
            # Convierte a mayúsculas
            return texto.upper()
        except Exception as e:
            return str(texto).upper()  # Retorna versión básica en caso de error

class ValidadorEsquema:
    """Clase mejorada para validar esquemas de archivos"""
    
    def __init__(self, config: ConfiguracionAcopio, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def validar_columnas_requeridas(self, df: pd.DataFrame, archivo: str) -> List[str]:
        """Valida si el DataFrame tiene todas las columnas requeridas"""
        columnas_faltantes = [col for col in self.config.REQUIRED_HEADERS if col not in df.columns]
        
        if columnas_faltantes:
            mensaje = f"Faltan {len(columnas_faltantes)} columnas requeridas"
            detalles = f"Faltantes: {columnas_faltantes[:5]}..."  # Muestra solo las primeras 5
            
            self.gestor_logs.registrar_evento(
                "ERROR_VALIDACION", 
                archivo, 
                mensaje, 
                "ERROR",
                detalles
            )
            self.gestor_logs.incrementar_contador_error('errores_validacion')
        else:
            self.gestor_logs.registrar_evento(
                "VALIDACION_OK", 
                archivo, 
                "Todas las columnas requeridas están presentes", 
                "INFO"
            )
        
        return columnas_faltantes

class GestorArchivos:
    """Clase mejorada para manejar operaciones con archivos"""
    
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def es_archivo_oculto(self, ruta_archivo: str) -> bool:
        """Verifica si un archivo está oculto (multiplataforma)"""
        try:
            nombre_archivo = os.path.basename(ruta_archivo)
            
            # En sistemas Unix/Linux/Mac, archivos que empiezan con . son ocultos
            if nombre_archivo.startswith('.'):
                return True
            
            # En Windows, verifica atributos del archivo
            if os.name == 'nt':  # Windows
                attrs = ctypes.windll.kernel32.GetFileAttributesW(ruta_archivo)
                if attrs == -1:
                    return False
                return bool(attrs & 0x02)  # FILE_ATTRIBUTE_HIDDEN
                
            return False
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_ARCHIVO", 
                ruta_archivo, 
                f"Error verificando archivo oculto: {e}", 
                "WARNING"
            )
            return False
    
    def obtener_archivos_excel(self, directorio: str) -> List[str]:
        """Obtiene lista de archivos Excel válidos en un directorio"""
        self.gestor_logs.registrar_evento(
            "BUSQUEDA_ARCHIVOS", 
            directorio, 
            "Iniciando búsqueda de archivos Excel", 
            "INFO"
        )
        
        patron = os.path.join(directorio, "*.xlsx")
        archivos_encontrados = glob.glob(patron)
        
        archivos_validos = []
        archivos_excluidos = []
        
        for archivo in archivos_encontrados:
            if self.es_archivo_oculto(archivo):
                archivos_excluidos.append(archivo)
                continue
                
            # Verifica que el archivo sea legible
            if os.access(archivo, os.R_OK):
                archivos_validos.append(archivo)
            else:
                archivos_excluidos.append(archivo)
        
        # Registra resultados de la búsqueda
        self.gestor_logs.registrar_evento(
            "RESULTADO_BUSQUEDA", 
            directorio, 
            f"Encontrados {len(archivos_validos)} archivos válidos, {len(archivos_excluidos)} excluidos",
            "INFO"
        )
        
        return archivos_validos

class ProcesadorIdentificadores:
    """Clase mejorada para procesar identificadores (NIT/Cédula)"""
    
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
        self.errores_conversion = 0
    
    def limpiar_identificador(self, identificador: any) -> int:
        """Convierte un identificador a entero de manera robusta"""
        if pd.isna(identificador):
            return 0
            
        try:
            # Convierte a string y limpia
            id_str = str(identificador).strip()
            # Elimina caracteres no numéricos comunes
            id_limpio = re.sub(r'[,\-\s\.]', '', id_str)
            
            # Intenta conversión
            return int(float(id_limpio))
            
        except (ValueError, TypeError) as e:
            self.errores_conversion += 1
            if self.errores_conversion <= 5:  # Solo registra los primeros 5 errores para evitar spam
                self.gestor_logs.registrar_evento(
                    "ERROR_IDENTIFICADOR", 
                    "LIMPIEZA", 
                    f"Error convirtiendo identificador: {identificador}", 
                    "WARNING"
                )
            return 0
    
    def procesar_columnas_identificador(self, df: pd.DataFrame, archivo: str) -> pd.DataFrame:
        """Procesa todas las columnas de identificadores en un DataFrame"""
        columnas_nit = [
            "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
            "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
        ]
        
        for col in columnas_nit:
            if col in df.columns:
                valores_antes = df[col].nunique()
                df[col] = df[col].apply(self.limpiar_identificador)
                valores_despues = df[col].nunique()
                
                self.gestor_logs.registrar_evento(
                    "PROCESAMIENTO_ID", 
                    archivo, 
                    f"Columna {col}: {valores_antes} -> {valores_despues} valores únicos", 
                    "INFO"
                )
        
        return df

# ============================================================================
# PROCESADOR PRINCIPAL MEJORADO
# ============================================================================

class TransformadorArchivos:
    """Clase mejorada para transformar archivos individuales"""
    
    def __init__(self, config: ConfiguracionAcopio, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
        self.validador = ValidadorEsquema(config, gestor_logs)
        self.procesador_ids = ProcesadorIdentificadores(gestor_logs)
        self.normalizador = NormalizadorTexto(gestor_logs)
    
    def cargar_archivo_excel(self, ruta_archivo: str) -> pd.DataFrame:
        """Carga un archivo Excel con manejo robusto de errores"""
        nombre_archivo = os.path.basename(ruta_archivo)
        self.gestor_logs.registrar_evento(
            "CARGA_ARCHIVO", 
            nombre_archivo, 
            "Iniciando carga de archivo", 
            "INFO"
        )
        
        try:
            with pd.ExcelFile(ruta_archivo) as xls:
                # Verifica que la hoja objetivo existe
                if self.config.HOJA_OBJETIVO not in xls.sheet_names:
                    hojas_disponibles = ", ".join(xls.sheet_names)
                    raise Exception(f"La hoja '{self.config.HOJA_OBJETIVO}' no existe. Hojas disponibles: {hojas_disponibles}")
                
                # Carga los datos
                df = pd.read_excel(ruta_archivo, sheet_name=self.config.HOJA_OBJETIVO)
                
                self.gestor_logs.registrar_evento(
                    "CARGA_EXITOSA", 
                    nombre_archivo, 
                    f"Archivo cargado exitosamente: {len(df)} filas, {len(df.columns)} columnas", 
                    "INFO"
                )
                
                return df
                
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGA", 
                nombre_archivo, 
                f"Error cargando archivo: {str(e)}", 
                "ERROR",
                traceback.format_exc()
            )
            self.gestor_logs.incrementar_contador_error('errores_lectura')
            raise Exception(f"Error cargando {nombre_archivo}: {str(e)}")
    
    def crear_clave_geografica(self, df: pd.DataFrame, archivo: str) -> pd.DataFrame:
        """Crea clave geográfica combinada con validación mejorada"""
        try:
            # Procesa departamento
            dept_nulos_antes = df["DEPARTAMENTO DEL PREDIO"].isna().sum()
            df["DEPARTAMENTO DEL PREDIO"] = df["DEPARTAMENTO DEL PREDIO"].fillna("DESCONOCIDO").astype(str).str.strip().str.upper()
            
            # Procesa municipio
            mun_nulos_antes = df["MUNICIPIO DEL PREDIO"].isna().sum()
            df["MUNICIPIO DEL PREDIO"] = df["MUNICIPIO DEL PREDIO"].fillna("DESCONOCIDO").astype(str).str.strip().str.upper()
            
            # Crea clave combinada
            df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"] = df["DEPARTAMENTO DEL PREDIO"] + "/" + df["MUNICIPIO DEL PREDIO"]
            
            # Normaliza la clave
            df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"] = df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"].apply(
                self.normalizador.normalizar_texto_completo
            )
            
            # Registra estadísticas
            claves_unicas = df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"].nunique()
            
            self.gestor_logs.registrar_evento(
                "CLAVE_GEOGRAFICA", 
                archivo, 
                f"Clave geográfica creada: {claves_unicas} ubicaciones únicas", 
                "INFO",
                f"Departamentos nulos: {dept_nulos_antes}, Municipios nulos: {mun_nulos_antes}"
            )
            
            return df
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CLAVE_GEO", 
                archivo, 
                f"Error creando clave geográfica: {str(e)}", 
                "ERROR",
                traceback.format_exc()
            )
            raise
    
    def aplicar_normalizacion_departamentos(self, df: pd.DataFrame, norm_dept_df: pd.DataFrame, archivo: str) -> pd.DataFrame:
        """Aplica normalización de departamentos con validación mejorada"""
        if norm_dept_df.empty:
            raise Exception("Base de normalización departamental vacía")
        
        try:
            if "DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO" in norm_dept_df.columns:
                # Normaliza la clave en la base de normalización
                norm_dept_df["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"] = norm_dept_df["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"].astype(str).apply(self.normalizador.normalizar_texto_completo)
            
            filas_antes = len(df)  # Registra el número de filas antes del merge
            
            # Realiza el merge con la base de normalización
            df_merged = df.merge(norm_dept_df, left_on="DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO", right_on="DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO", how="left")
            filas_despues = len(df_merged)  # Registra el número de filas después del merge
            
            # Verifica coincidencias
            coincidencias = df_merged["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"].notna().sum()
            
            if filas_antes != filas_despues:  # Verifica si el merge generó filas adicionales
                self.gestor_logs.registrar_evento(
                    "WARNING_NORMALIZACION", 
                    archivo, 
                    f"Aumento de filas en normalización departamental: {filas_antes} -> {filas_despues}", 
                    "WARNING"
                )
                # Elimina filas duplicadas basadas en las columnas originales
                df_merged = df_merged.drop_duplicates(subset=df.columns, keep='first')
                self.gestor_logs.registrar_evento(
                    "CORRECCION_DUPLICADOS", 
                    archivo, 
                    f"Filas restauradas a {len(df_merged)} después de eliminar duplicados", 
                    "INFO"
                )
            
            self.gestor_logs.registrar_evento(
                "NORMALIZACION_DEPT", 
                archivo, 
                f"Normalización departamental: {coincidencias}/{filas_antes} coincidencias", 
                "INFO"
            )
            
            return df_merged
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_NORM_DEPT", 
                archivo, 
                f"Error en normalización departamental: {str(e)}", 
                "ERROR"
            )
            self.gestor_logs.incrementar_contador_error('errores_normalizacion')
            raise
    
    def aplicar_normalizacion_tipo_proveedor(self, df: pd.DataFrame, norm_tipo_df: pd.DataFrame, archivo: str) -> pd.DataFrame:
        """Aplica normalización de tipo de proveedor con validación mejorada"""
        if norm_tipo_df.empty:
            raise Exception("Base de normalización de tipos vacía")
        
        try:
            col_tipo = "TIPO DE PROVEEDOR"
            if col_tipo not in df.columns:
                raise Exception(f"Columna '{col_tipo}' no encontrada")
            
            df[col_tipo] = df[col_tipo].fillna("DESCONOCIDO").astype(str)
            filas_antes = len(df)
            
            # Realiza el merge con la base de normalización
            df_merged = df.merge(norm_tipo_df, on=col_tipo, how="left")
            filas_despues = len(df_merged)
            
            # Verifica coincidencias
            coincidencias = df_merged.iloc[:, -norm_tipo_df.shape[1]+1:].notna().any(axis=1).sum()
            
            if filas_antes != filas_despues:
                self.gestor_logs.registrar_evento(
                    "WARNING_NORMALIZACION", 
                    archivo, 
                    f"Aumento de filas en normalización tipo proveedor: {filas_antes} -> {filas_despues}", 
                    "WARNING"
                )
                # Elimina filas duplicadas basadas en las columnas originales
                df_merged = df_merged.drop_duplicates(subset=df.columns, keep='first')
                self.gestor_logs.registrar_evento(
                    "CORRECCION_DUPLICADOS", 
                    archivo, 
                    f"Filas restauradas a {len(df_merged)} después de eliminar duplicados", 
                    "INFO"
                )
            
            self.gestor_logs.registrar_evento(
                "NORMALIZACION_TIPO", 
                archivo, 
                f"Normalización tipo proveedor: {coincidencias}/{filas_antes} coincidencias", 
                "INFO"
            )
            
            return df_merged
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_NORM_TIPO", 
                archivo, 
                f"Error en normalización tipo proveedor: {str(e)}", 
                "ERROR"
            )
            self.gestor_logs.incrementar_contador_error('errores_normalizacion')
            raise
    
    def transformar_archivo(self, ruta_archivo: str, norm_dept_df: pd.DataFrame, norm_tipo_df: pd.DataFrame) -> pd.DataFrame:
        """Procesa un archivo individual aplicando todas las transformaciones"""
        nombre_archivo = os.path.basename(ruta_archivo)
        self.gestor_logs.registrar_evento(
            "INICIO_PROCESAMIENTO", 
            nombre_archivo, 
            "Iniciando procesamiento de archivo", 
            "INFO"
        )
        
        try:
            # Carga el archivo Excel
            df = self.cargar_archivo_excel(ruta_archivo)
            
            # Valida que el archivo tenga todas las columnas requeridas
            columnas_faltantes = self.validador.validar_columnas_requeridas(df, nombre_archivo)
            if columnas_faltantes:
                raise Exception(f"Faltan columnas requeridas: {columnas_faltantes}")
            
            # Agrega el nombre del archivo como columna
            df['Source.Name'] = nombre_archivo
            
            # Limpia identificadores
            df = self.procesador_ids.procesar_columnas_identificador(df, nombre_archivo)
            
            # Elimina filas completamente vacías
            filas_antes = len(df)
            df.dropna(how='all', inplace=True)
            filas_despues = len(df)
            
            if filas_antes != filas_despues:
                self.gestor_logs.registrar_evento(
                    "LIMPIEZA_DATOS", 
                    nombre_archivo, 
                    f"Eliminadas {filas_antes - filas_despues} filas vacías", 
                    "INFO"
                )
            
            # Crea la clave geográfica
            df = self.crear_clave_geografica(df, nombre_archivo)
            
            # Aplica normalización de departamentos/municipios
            df = self.aplicar_normalizacion_departamentos(df, norm_dept_df, nombre_archivo)
            
            # Aplica normalización de tipo de proveedor
            df = self.aplicar_normalizacion_tipo_proveedor(df, norm_tipo_df, nombre_archivo)
            
            # Actualiza estadísticas
            self.gestor_logs.actualizar_estadistica('archivos_procesados', 
                                                   self.gestor_logs.estadisticas['archivos_procesados'] + 1)
            self.gestor_logs.actualizar_estadistica('total_registros_procesados', 
                                                   self.gestor_logs.estadisticas['total_registros_procesados'] + len(df))
            
            self.gestor_logs.registrar_evento(
                "PROCESAMIENTO_EXITOSO", 
                nombre_archivo, 
                f"Archivo procesado exitosamente: {len(df)} registros finales", 
                "INFO"
            )
            
            return df
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_PROCESAMIENTO", 
                nombre_archivo, 
                f"Error procesando archivo: {str(e)}", 
                "ERROR",
                traceback.format_exc()
            )
            raise

# ============================================================================
# PROCESADOR DE DATOS MEJORADO
# ============================================================================

class ProcesadorDatos:
    """Clase mejorada para procesar múltiples archivos en paralelo"""
    
    def __init__(self, config: ConfiguracionAcopio, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
        self.transformador = TransformadorArchivos(config, gestor_logs)
        self.gestor_archivos = GestorArchivos(gestor_logs)
    
    def procesar_archivos_paralelo(self, archivos: List[str], norm_dept_df: pd.DataFrame, norm_tipo_df: pd.DataFrame) -> List[Tuple[str, pd.DataFrame]]:
        """Procesa múltiples archivos en paralelo usando hilos"""
        self.gestor_logs.registrar_evento(
            "INICIO_PROCESAMIENTO_PARALELO", 
            "SISTEMA", 
            f"Iniciando procesamiento paralelo de {len(archivos)} archivos", 
            "INFO"
        )
        
        resultados = []
        archivos_exitosos = 0
        archivos_con_error = 0
        
        with ThreadPoolExecutor(max_workers=self.config.MAX_WORKERS) as executor:
            # Asigna cada archivo a un hilo
            future_to_archivo = {
                executor.submit(self.transformador.transformar_archivo, archivo, norm_dept_df, norm_tipo_df): archivo 
                for archivo in archivos
            }
            
            for future in as_completed(future_to_archivo):
                archivo = future_to_archivo[future]
                nombre_archivo = os.path.basename(archivo)
                
                try:
                    df = future.result()  # Obtiene el DataFrame procesado
                    if df is not None and not df.empty:
                        resultados.append((archivo, df))
                        archivos_exitosos += 1
                        self.gestor_logs.registrar_evento(
                            "ARCHIVO_COMPLETADO", 
                            nombre_archivo, 
                            f"Procesamiento completado exitosamente", 
                            "INFO"
                        )
                    else:
                        archivos_con_error += 1
                        self.gestor_logs.registrar_evento(
                            "ARCHIVO_VACIO", 
                            nombre_archivo, 
                            "El archivo resultó vacío después del procesamiento", 
                            "WARNING"
                        )
                except Exception as e:
                    archivos_con_error += 1
                    self.gestor_logs.registrar_evento(
                        "ERROR_HILO", 
                        nombre_archivo, 
                        f"Error en hilo de procesamiento: {str(e)}", 
                        "ERROR"
                    )
        
        self.gestor_logs.registrar_evento(
            "RESUMEN_PROCESAMIENTO", 
            "SISTEMA", 
            f"Procesamiento paralelo completado: {archivos_exitosos} exitosos, {archivos_con_error} con errores", 
            "INFO"
        )
        
        return resultados

# ============================================================================
# GESTOR DE SALIDA MEJORADO
# ============================================================================

class GestorSalida:
    """Clase mejorada para generar el archivo consolidado con logs"""
    
    def __init__(self, config: ConfiguracionAcopio, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def guardar_consolidado(self, dfs: List[pd.DataFrame], directorio: str):
        """Genera un archivo Excel consolidado con todos los DataFrames procesados y logs"""
        if not dfs:
            self.gestor_logs.registrar_evento(
                "ERROR_CONSOLIDADO", 
                "SISTEMA", 
                "No hay datos para consolidar", 
                "WARNING"
            )
            return
        
        try:
            self.gestor_logs.registrar_evento(
                "INICIO_CONSOLIDACION", 
                "SISTEMA", 
                f"Iniciando consolidación de {len(dfs)} DataFrames", 
                "INFO"
            )
            
            # Concatena todos los DataFrames en uno solo, ignorando índices
            df_consolidado = pd.concat(dfs, ignore_index=True)
            
            # Define la ruta del archivo consolidado
            ruta_consolidado = os.path.join(directorio, self.config.ARCHIVO_CONSOLIDADO)
            
            # Obtiene el DataFrame de logs
            df_logs = self.gestor_logs.obtener_dataframe_logs()
            
            # Guarda el DataFrame consolidado y logs en un archivo Excel con múltiples pestañas
            with pd.ExcelWriter(ruta_consolidado, engine="openpyxl") as writer:
                # Pestaña principal con datos consolidados
                df_consolidado.to_excel(writer, sheet_name=self.config.HOJA_OBJETIVO, index=False)
                
                # Pestaña con logs y errores
                df_logs.to_excel(writer, sheet_name="LOGS_ERRORES", index=False)
                
                # Pestaña con resumen de estadísticas
                df_estadisticas = pd.DataFrame([
                    {'Métrica': k, 'Valor': v} for k, v in self.gestor_logs.estadisticas.items()
                ])
                df_estadisticas.to_excel(writer, sheet_name="ESTADISTICAS", index=False)
            
            self.gestor_logs.registrar_evento(
                "CONSOLIDACION_EXITOSA", 
                "SISTEMA", 
                f"Archivo consolidado generado exitosamente: {ruta_consolidado}", 
                "INFO",
                f"Total registros: {len(df_consolidado)}, Total logs: {len(df_logs)}"
            )
            
            self.logger.info(f"Archivo consolidado generado: {ruta_consolidado}")
            self.logger.info(f"  - Datos principales: {len(df_consolidado)} registros")
            self.logger.info(f"  - Logs del proceso: {len(df_logs)} eventos")
            self.logger.info(f"  - Estadísticas: {len(df_estadisticas)} métricas")
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_GUARDADO", 
                "SISTEMA", 
                f"Error guardando archivo consolidado: {str(e)}", 
                "CRITICAL",
                traceback.format_exc()
            )
            raise Exception(f"Error guardando archivo consolidado: {str(e)}")

# ============================================================================
# INTERFAZ DE USUARIO MEJORADA
# ============================================================================

class InterfazUsuario:
    """Clase para la interfaz gráfica mejorada con mejor feedback"""
    
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.root = tk.Tk()
        self.root.withdraw()  # Oculta la ventana principal
    
    def seleccionar_directorio(self, titulo: str) -> str:
        """Abre un diálogo para seleccionar un directorio"""
        directorio = filedialog.askdirectory(title=titulo)
        if directorio:
            self.gestor_logs.registrar_evento(
                "SELECCION_DIRECTORIO", 
                "INTERFAZ", 
                f"Directorio seleccionado: {directorio}", 
                "INFO"
            )
        return directorio
    
    def seleccionar_archivo_excel(self, titulo: str) -> str:
        """Abre un diálogo para seleccionar un archivo Excel"""
        archivo = filedialog.askopenfilename(title=titulo, filetypes=[("Archivos Excel", "*.xlsx")])
        if archivo:
            self.gestor_logs.registrar_evento(
                "SELECCION_ARCHIVO", 
                "INTERFAZ", 
                f"Archivo seleccionado: {os.path.basename(archivo)}", 
                "INFO"
            )
        return archivo
    
    def mostrar_progreso(self, total_archivos: int):
        """Muestra una ventana con una barra de progreso"""
        ventana = tk.Toplevel()
        ventana.title("Progreso del Procesamiento")
        ventana.geometry("400x150")
        ventana.resizable(False, False)
        
        # Centra la ventana
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (400 // 2)
        y = (ventana.winfo_screenheight() // 2) - (150 // 2)
        ventana.geometry(f"400x150+{x}+{y}")
        
        label = tk.Label(ventana, text="Procesando archivos...", font=('Arial', 10))
        label.pack(pady=10)
        
        barra = ttk.Progressbar(ventana, length=300, mode="determinate")
        barra.pack(pady=10)
        barra["maximum"] = total_archivos
        
        label_detalle = tk.Label(ventana, text="Iniciando...", font=('Arial', 8))
        label_detalle.pack(pady=5)
        
        return ventana, label, barra, label_detalle
    
    def actualizar_progreso(self, barra, label_detalle, ventana, actual: int, total: int, archivo_actual: str = ""):
        """Actualiza la barra de progreso"""
        barra["value"] = actual
        if archivo_actual:
            label_detalle.config(text=f"Procesando: {archivo_actual} ({actual}/{total})")
        else:
            label_detalle.config(text=f"Progreso: {actual}/{total}")
        ventana.update()
    
    def mostrar_mensaje(self, titulo: str, mensaje: str, tipo: str = "info"):
        """Muestra un mensaje en una ventana emergente"""
        if tipo == "info":
            messagebox.showinfo(titulo, mensaje)
        elif tipo == "warning":
            messagebox.showwarning(titulo, mensaje)
        elif tipo == "error":
            messagebox.showerror(titulo, mensaje)

# ============================================================================
# CONTROLADOR PRINCIPAL MEJORADO
# ============================================================================

def main():
    """Función principal mejorada que coordina el procesamiento con logs detallados"""
    # Configura logging básico
    configurar_logging()
    
    # Crea el gestor de logs
    gestor_logs = GestorLogs()
    logger = logging.getLogger("SistemaAcopioMejorado")
    
    gestor_logs.registrar_evento(
        "INICIO_SISTEMA", 
        "SISTEMA", 
        "Iniciando Sistema de Procesamiento de Acopio Lácteo v9.0", 
        "INFO"
    )
    
    try:
        # Crea instancias de las clases principales
        config = ConfiguracionAcopio()
        interfaz = InterfazUsuario(gestor_logs)
        procesador = ProcesadorDatos(config, gestor_logs)
        gestor_salida = GestorSalida(config, gestor_logs)
        gestor_archivos = GestorArchivos(gestor_logs)
        
        # Paso 1: Selecciona el directorio con los archivos a procesar
        directorio_archivos = interfaz.seleccionar_directorio("Selecciona carpeta de archivos de liquidación")
        if not directorio_archivos:
            gestor_logs.registrar_evento("CANCELACION", "USUARIO", "Usuario canceló selección de directorio", "INFO")
            return
        
        # Paso 2: Selecciona el archivo de normalización de departamentos/municipios
        ruta_norm_dept = interfaz.seleccionar_archivo_excel("Selecciona archivo de normalización Departamento/Municipio")
        if not ruta_norm_dept:
            gestor_logs.registrar_evento("CANCELACION", "USUARIO", "Usuario canceló selección de archivo normalización departamental", "INFO")
            return
        
        try:
            norm_dept_df = pd.read_excel(ruta_norm_dept)
            gestor_logs.registrar_evento(
                "CARGA_NORMALIZACION", 
                os.path.basename(ruta_norm_dept), 
                f"Archivo de normalización departamental cargado: {len(norm_dept_df)} registros", 
                "INFO"
            )
            
            # Elimina duplicados en la base de normalización departamental
            if "DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO" in norm_dept_df.columns:
                duplicados_antes = norm_dept_df.duplicated(subset=["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"]).sum()
                if duplicados_antes > 0:
                    norm_dept_df = norm_dept_df.drop_duplicates(subset=["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"], keep='first')
                    gestor_logs.registrar_evento(
                        "LIMPIEZA_DUPLICADOS", 
                        os.path.basename(ruta_norm_dept), 
                        f"Eliminados {duplicados_antes} duplicados", 
                        "WARNING"
                    )
        except Exception as e:
            interfaz.mostrar_mensaje("Error", f"Error cargando archivo de normalización departamental:\n{str(e)}", "error")
            return
        
        # Paso 3: Selecciona el archivo de normalización de tipo de proveedor
        ruta_norm_tipo = interfaz.seleccionar_archivo_excel("Selecciona archivo de normalización Tipo de Proveedor")
        if not ruta_norm_tipo:
            gestor_logs.registrar_evento("CANCELACION", "USUARIO", "Usuario canceló selección de archivo normalización tipo proveedor", "INFO")
            return
        
        try:
            norm_tipo_df = pd.read_excel(ruta_norm_tipo)
            gestor_logs.registrar_evento(
                "CARGA_NORMALIZACION", 
                os.path.basename(ruta_norm_tipo), 
                f"Archivo de normalización tipo proveedor cargado: {len(norm_tipo_df)} registros", 
                "INFO"
            )
            
            # Elimina duplicados en la base de normalización de tipos
            if "TIPO DE PROVEEDOR" in norm_tipo_df.columns:
                duplicados_antes = norm_tipo_df.duplicated(subset=["TIPO DE PROVEEDOR"]).sum()
                if duplicados_antes > 0:
                    norm_tipo_df = norm_tipo_df.drop_duplicates(subset=["TIPO DE PROVEEDOR"], keep='first')
                    gestor_logs.registrar_evento(
                        "LIMPIEZA_DUPLICADOS", 
                        os.path.basename(ruta_norm_tipo), 
                        f"Eliminados {duplicados_antes} duplicados", 
                        "WARNING"
                    )
        except Exception as e:
            interfaz.mostrar_mensaje("Error", f"Error cargando archivo de normalización tipo proveedor:\n{str(e)}", "error")
            return
        
        # Paso 4: Obtiene la lista de archivos Excel válidos
        archivos_excel = gestor_archivos.obtener_archivos_excel(directorio_archivos)
        if not archivos_excel:
            interfaz.mostrar_mensaje("Información", "No se encontraron archivos Excel válidos en el directorio seleccionado.", "info")
            return
        
        # Paso 5: Muestra la barra de progreso
        ventana, label, barra, label_detalle = interfaz.mostrar_progreso(len(archivos_excel))
        
        try:
            # Paso 6: Procesa los archivos en paralelo
            gestor_logs.registrar_evento(
                "INICIO_PROCESAMIENTO_MASIVO", 
                "SISTEMA", 
                f"Iniciando procesamiento de {len(archivos_excel)} archivos", 
                "INFO"
            )
            
            resultados = procesador.procesar_archivos_paralelo(archivos_excel, norm_dept_df, norm_tipo_df)
            dfs_procesados = [df for _, df in resultados]
            
            # Actualiza progreso
            interfaz.actualizar_progreso(barra, label_detalle, ventana, len(resultados), len(archivos_excel), "Finalizando...")
            
            # Paso 7: Guarda el archivo consolidado
            if dfs_procesados:
                gestor_salida.guardar_consolidado(dfs_procesados, directorio_archivos)
                
                # Finaliza el procesamiento y calcula estadísticas
                gestor_logs.finalizar_procesamiento()
                
                # Mensaje de éxito con estadísticas
                mensaje_exito = f"""Procesamiento completado exitosamente!

📁 Archivo generado: {config.ARCHIVO_CONSOLIDADO}
📊 Archivos procesados: {gestor_logs.estadisticas['archivos_procesados']}
📈 Total registros: {gestor_logs.estadisticas['total_registros_procesados']}
⚠️ Archivos con errores: {gestor_logs.estadisticas['archivos_con_errores']}
⏱️ Tiempo total: {gestor_logs.estadisticas.get('duracion_total', 'N/A')}

El archivo incluye:
• Pestaña '{config.HOJA_OBJETIVO}': Datos consolidados
• Pestaña 'LOGS_ERRORES': Registro detallado del proceso
• Pestaña 'ESTADISTICAS': Métricas del procesamiento"""
                
                interfaz.mostrar_mensaje("¡Proceso Completado!", mensaje_exito, "info")
            else:
                gestor_logs.registrar_evento(
                    "SIN_DATOS_PROCESADOS", 
                    "SISTEMA", 
                    "No se pudieron procesar datos válidos", 
                    "WARNING"
                )
                interfaz.mostrar_mensaje("Advertencia", "No se pudieron procesar archivos válidos. Revise los logs para más detalles.", "warning")
        
        finally:
            ventana.destroy()  # Cierra la ventana de progreso
    
    except Exception as e:
        gestor_logs.registrar_evento(
            "ERROR_SISTEMA", 
            "SISTEMA", 
            f"Error crítico en el sistema: {str(e)}", 
            "CRITICAL",
            traceback.format_exc()
        )
        logger.critical(f"Error crítico: {str(e)}")
        
        # Muestra mensaje de error al usuario
        try:
            interfaz.mostrar_mensaje("Error Crítico", f"Se produjo un error crítico:\n\n{str(e)}\n\nRevise los logs para más detalles.", "error")
        except:
            pass  # Si falla la interfaz, al menos los logs están guardados

if __name__ == "__main__":
    main()