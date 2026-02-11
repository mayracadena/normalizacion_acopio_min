"""
Analizador Integral de Datos de Laboratorio Lácteo
==================================================

Módulo especializado para el análisis comprehensivo de archivos Excel
conteniendo resultados de análisis de calidad de leche cruda.

Autor: Sistema de Análisis de Calidad Láctea
Versión: 1.3.0 - Versión Robusta
Dependencias: polars, openpyxl, tkinter, scipy, xlsxwriter, psutil
"""

import polars as pl
import pandas as pd
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox
import openpyxl
from openpyxl import load_workbook
import re
from typing import Dict, List, Tuple, Optional, Any
import numpy as np
from scipy import stats
import warnings
from datetime import datetime
import logging
from logging.handlers import MemoryHandler
import time
import hashlib
import psutil
import os

class CustomMemoryHandler(MemoryHandler):
    """Handler personalizado para optimizar escritura de logs con buffering inteligente."""
    
    def __init__(self, capacity=100, flushLevel=logging.ERROR, target=None, flushOnClose=True):
        super().__init__(capacity, flushLevel, target, flushOnClose)
        self.last_flush_time = time.time()
        self.flush_interval = 30  # Flush cada 30 segundos
    
    def shouldFlush(self, record):
        """Determina si debe hacer flush basado en nivel, capacidad o tiempo."""
        # Flush por nivel crítico
        if record.levelno >= self.flushLevel:
            return True
        
        # Flush por capacidad
        if len(self.buffer) >= self.capacity:
            return True
        
        # Flush por intervalo de tiempo
        current_time = time.time()
        if current_time - self.last_flush_time >= self.flush_interval:
            self.last_flush_time = current_time
            return True
            
        return False

class AnalizadorLaboratorioLacteo:
    """
    Clase principal para el análisis integral de datos de laboratorio lácteo.
    
    Esta clase proporciona funcionalidades completas para:
    - Validación estructural de archivos Excel
    - Análisis estadístico de patrones de datos
    - Detección de anomalías y outliers
    - Generación de reportes consolidados
    - Sistema de logging avanzado con métricas de rendimiento
    
    Attributes:
        COLUMNAS_ESPERADAS (List[str]): Esquema de columnas requerido
        HOJA_OBJETIVO (str): Nombre de la hoja de trabajo esperada
        COLUMNAS_NUMERICAS (List[str]): Columnas que deben contener solo números
        COLUMNAS_PORCENTAJE (List[str]): Columnas que deben contener porcentajes
        COLUMNAS_MIXTAS (List[str]): Columnas que pueden contener texto y números
        VERSION_ESQUEMA (str): Versión del esquema de datos utilizado
    """
    
    # Definición del esquema de datos esperado
    COLUMNAS_ESPERADAS = [
        "COMPROBANTE DE PAGO",
        "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
        "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
        "FECHA DE LIQUIDACIÓN",
        "NOMBRE DEL LABORATORIO",
        "FECHA DE TOMA DE LAS MUESTRAS",
        "CÓDIGO DE LA MUESTRA",
        "FECHA DEL ANÁLISIS DE CALIDAD COMPOSICIONAL E HIGIÉNICA",
        "CÓDIGO DEL RESULTADO DE LABORATORIO",
        "RESULTADOS ANÁLISIS DE CALIDAD PROTEÍNA (%)",
        "RESULTADOS ANÁLISIS DE CALIDAD GRASA (%)",
        "RESULTADOS ANÁLISIS DE CALIDAD SÓLIDOS TOTALES (%)",
        "RESULTADOS ANÁLISIS UFC/ML X 1000",
        "RECUENTO DE RCS/ML X 1000"
    ]
    
    HOJA_OBJETIVO = "REG. ANALISIS LAB"
    VERSION_ESQUEMA = "1.3.0-robusta"
    
    # Clasificación de columnas por tipo de dato esperado
    COLUMNAS_NUMERICAS = [
        "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
        "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
        "RECUENTO DE RCS/ML X 1000"
    ]
    
    COLUMNAS_PORCENTAJE = [
        "RESULTADOS ANÁLISIS DE CALIDAD PROTEÍNA (%)",
        "RESULTADOS ANÁLISIS DE CALIDAD GRASA (%)",
        "RESULTADOS ANÁLISIS DE CALIDAD SÓLIDOS TOTALES (%)",
        "RESULTADOS ANÁLISIS UFC/ML X 1000"
    ]
    
    COLUMNAS_MIXTAS = [
        "COMPROBANTE DE PAGO",
        "NOMBRE DEL LABORATORIO",
        "CÓDIGO DE LA MUESTRA",
        "CÓDIGO DEL RESULTADO DE LABORATORIO"
    ]
    
    def __init__(self, nivel_log: str = "INFO"):
        """
        Inicializa el analizador con configuraciones por defecto y sistema de logging mejorado.
        
        Args:
            nivel_log (str): Nivel de logging ('DEBUG', 'INFO', 'WARNING', 'ERROR')
        
        Establece estructuras de datos para almacenar resultados del análisis
        y configura parámetros de validación.
        """
        self.carpeta_trabajo = None
        self.archivos_validos = []
        self.archivos_invalidos = []
        self.datos_consolidados = None
        self.reporte_validacion = {}
        self.estadisticas_columnas = {}
        
        # Métricas de rendimiento
        self.tiempos_procesamiento = {}
        self.uso_memoria = {}
        self.metricas_archivos = {}
        self.patrones_error_globales = {}
        
        # Configuración de logging mejorado
        self._configurar_logging_avanzado(nivel_log)
        
        # Log de inicialización con información de sistema
        self._log_info_sistema()
        
        self.logger.info("="*80)
        self.logger.info("ANALIZADOR DE LABORATORIO LÁCTEO - VERSIÓN ROBUSTA")
        self.logger.info("="*80)
        self.logger.info(f"Versión del esquema: {self.VERSION_ESQUEMA}")
        self.logger.info(f"Columnas esperadas: {len(self.COLUMNAS_ESPERADAS)}")
        self.logger.info(f"Configuración de parámetros: {self._obtener_config_parametros()}")

    def _configurar_logging_avanzado(self, nivel_log: str):
        """
        Configura sistema de logging avanzado con rotación por sesión y buffering inteligente.
        
        Args:
            nivel_log (str): Nivel de logging a configurar
        """
        # Crear timestamp único para esta sesión
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nombre_archivo_log = f"analisis_laboratorio_{timestamp}.log"
        
        # Configurar logger principal
        self.logger = logging.getLogger(f"AnalizadorLaboratorio_{timestamp}")
        self.logger.setLevel(getattr(logging, nivel_log.upper()))
        
        # Limpiar handlers existentes
        self.logger.handlers.clear()
        
        # Formatter detallado
        formatter = logging.Formatter(
            '%(asctime)s | %(levelname)-8s | %(funcName)-25s | %(message)s',
            datefmt='%Y-%m-%d %H:%M:%S'
        )
        
        # Handler de archivo con buffering inteligente
        file_handler = logging.FileHandler(nombre_archivo_log, encoding='utf-8')
        file_handler.setLevel(logging.DEBUG)
        file_handler.setFormatter(formatter)
        
        # Memory handler para optimizar I/O
        memory_handler = CustomMemoryHandler(
            capacity=50,  # Buffer de 50 registros
            flushLevel=logging.WARNING,  # Flush inmediato para warnings y errores
            target=file_handler
        )
        
        # Handler de consola para feedback inmediato
        console_handler = logging.StreamHandler()
        console_handler.setLevel(getattr(logging, nivel_log.upper()))
        console_formatter = logging.Formatter('%(levelname)-8s | %(message)s')
        console_handler.setFormatter(console_formatter)
        
        # Agregar handlers
        self.logger.addHandler(memory_handler)
        self.logger.addHandler(console_handler)
        
        self.archivo_log_actual = nombre_archivo_log
        self.logger.info(f"Sistema de logging configurado - Archivo: {nombre_archivo_log}")

    def _log_info_sistema(self):
        """Registra información del sistema para trazabilidad completa."""
        proceso = psutil.Process()
        info_sistema = {
            'timestamp_inicio': datetime.now().isoformat(),
            'directorio_trabajo': os.getcwd(),
            'memoria_inicial_mb': round(proceso.memory_info().rss / 1024 / 1024, 2),
            'cpu_count': psutil.cpu_count(),
            'memoria_total_gb': round(psutil.virtual_memory().total / 1024**3, 2)
        }
        
        self.logger.debug(f"Información del sistema: {info_sistema}")
        self.uso_memoria['inicio'] = info_sistema['memoria_inicial_mb']

    def _obtener_config_parametros(self) -> Dict[str, Any]:
        """Obtiene configuración actual de parámetros para logging de trazabilidad."""
        return {
            'hoja_objetivo': self.HOJA_OBJETIVO,
            'total_columnas_esperadas': len(self.COLUMNAS_ESPERADAS),
            'columnas_numericas': len(self.COLUMNAS_NUMERICAS),
            'columnas_porcentaje': len(self.COLUMNAS_PORCENTAJE),
            'columnas_mixtas': len(self.COLUMNAS_MIXTAS),
            'nivel_logging': self.logger.level
        }

    def _calcular_hash_archivo(self, ruta_archivo: Path) -> str:
        """
        Calcula hash SHA-256 de un archivo para verificación de integridad.
        
        Args:
            ruta_archivo (Path): Ruta del archivo a procesar
            
        Returns:
            str: Hash SHA-256 del archivo
        """
        hash_sha256 = hashlib.sha256()
        try:
            with open(ruta_archivo, 'rb') as f:
                for chunk in iter(lambda: f.read(4096), b""):
                    hash_sha256.update(chunk)
            return hash_sha256.hexdigest()
        except Exception as e:
            self.logger.error(f"Error calculando hash para {ruta_archivo}: {str(e)}")
            return "ERROR_HASH"

    def _medir_uso_memoria(self, punto_medicion: str):
        """
        Mide y registra el uso actual de memoria.
        
        Args:
            punto_medicion (str): Identificador del punto de medición
        """
        try:
            proceso = psutil.Process()
            memoria_mb = round(proceso.memory_info().rss / 1024 / 1024, 2)
            self.uso_memoria[punto_medicion] = memoria_mb
            
            if len(self.uso_memoria) > 1:
                memoria_anterior = list(self.uso_memoria.values())[-2]
                diferencia = memoria_mb - memoria_anterior
                self.logger.debug(f"Memoria en {punto_medicion}: {memoria_mb} MB (Δ: {diferencia:+.2f} MB)")
            else:
                self.logger.debug(f"Memoria en {punto_medicion}: {memoria_mb} MB")
                
        except Exception as e:
            self.logger.warning(f"Error midiendo memoria en {punto_medicion}: {str(e)}")

    def seleccionar_carpeta(self) -> Optional[Path]:
        """
        Presenta interfaz gráfica para selección de carpeta de trabajo.
        
        Utiliza tkinter para mostrar un diálogo de selección de carpeta
        que permita al usuario especificar la ubicación de los archivos Excel.
        
        Returns:
            Optional[Path]: Ruta de la carpeta seleccionada o None si se cancela
            
        Raises:
            Exception: Si ocurre error en la interfaz gráfica
        """
        inicio_tiempo = time.time()
        self.logger.info("Iniciando selección de carpeta de trabajo")
        
        try:
            # Crear ventana root oculta para el diálogo
            root = tk.Tk()
            root.withdraw()  # Ocultar ventana principal
            root.attributes('-topmost', True)  # Mantener diálogo al frente
            
            # Mostrar diálogo de selección de carpeta
            carpeta_seleccionada = filedialog.askdirectory(
                title="Seleccione la carpeta con archivos Excel de laboratorio",
                mustexist=True
            )
            
            root.destroy()  # Limpiar recursos de tkinter
            
            tiempo_transcurrido = round(time.time() - inicio_tiempo, 2)
            
            if carpeta_seleccionada:
                self.carpeta_trabajo = Path(carpeta_seleccionada)
                ruta_absoluta = self.carpeta_trabajo.resolve()
                
                self.logger.info(f"Carpeta seleccionada exitosamente: {carpeta_seleccionada}")
                self.logger.info(f"Ruta absoluta: {ruta_absoluta}")
                self.logger.debug(f"Tiempo selección carpeta: {tiempo_transcurrido}s")
                
                return self.carpeta_trabajo
            else:
                self.logger.warning(f"Selección de carpeta cancelada por el usuario (tiempo: {tiempo_transcurrido}s)")
                return None
                
        except Exception as e:
            tiempo_transcurrido = round(time.time() - inicio_tiempo, 2)
            self.logger.error(f"Error en selección de carpeta después de {tiempo_transcurrido}s: {str(e)}")
            raise Exception(f"Error al seleccionar carpeta: {str(e)}")

    def validar_estructura_archivo(self, ruta_archivo: Path) -> Dict[str, Any]:
        """
        Valida la estructura de un archivo Excel individual con métricas detalladas.
        
        Verifica la existencia de la hoja de trabajo esperada y la presencia
        de las columnas requeridas según el esquema definido.
        
        Args:
            ruta_archivo (Path): Ruta del archivo Excel a validar
            
        Returns:
            Dict[str, Any]: Diccionario con resultados de validación conteniendo:
                - tiene_hoja_correcta (bool): Si existe la hoja esperada
                - columnas_encontradas (List[str]): Columnas presentes en el archivo
                - columnas_faltantes (List[str]): Columnas ausentes del esquema
                - es_valido (bool): Si el archivo cumple todos los criterios
                - error (str): Descripción de error si aplica
                - metricas_archivo (Dict): Métricas detalladas del archivo
        """
        inicio_tiempo = time.time()
        self.logger.debug(f"Iniciando validación de {ruta_archivo.name}")
        
        resultado_validacion = {
            'archivo': ruta_archivo.name,
            'ruta_absoluta': str(ruta_archivo.resolve()),
            'tiene_hoja_correcta': False,
            'columnas_encontradas': [],
            'columnas_faltantes': [],
            'es_valido': False,
            'error': None,
            'hash_archivo': None,
            'tamano_archivo_mb': 0,
            'metricas_archivo': {}
        }
        
        try:
            # Calcular hash para integridad
            resultado_validacion['hash_archivo'] = self._calcular_hash_archivo(ruta_archivo)
            
            # Obtener tamaño del archivo
            tamano_bytes = ruta_archivo.stat().st_size
            resultado_validacion['tamano_archivo_mb'] = round(tamano_bytes / 1024 / 1024, 2)
            
            self.logger.debug(f"Hash calculado para {ruta_archivo.name}: {resultado_validacion['hash_archivo'][:16]}...")
            self.logger.debug(f"Tamaño del archivo: {resultado_validacion['tamano_archivo_mb']} MB")
            
            # Cargar workbook para verificar hojas disponibles
            workbook = load_workbook(ruta_archivo, read_only=True)
            hojas_disponibles = workbook.sheetnames
            
            self.logger.debug(f"Hojas encontradas en {ruta_archivo.name}: {hojas_disponibles}")
            
            # Verificar existencia de hoja objetivo
            if self.HOJA_OBJETIVO in hojas_disponibles:
                resultado_validacion['tiene_hoja_correcta'] = True
                self.logger.info(f"✓ Hoja '{self.HOJA_OBJETIVO}' encontrada en {ruta_archivo.name}")
                
                # Leer primera fila para obtener encabezados
                df_headers = pd.read_excel(
                    ruta_archivo, 
                    sheet_name=self.HOJA_OBJETIVO, 
                    nrows=0,  # Solo encabezados
                    dtype=str
                )
                
                columnas_archivo = [col.strip() for col in df_headers.columns.tolist()]
                resultado_validacion['columnas_encontradas'] = columnas_archivo
                
                self.logger.debug(f"Columnas encontradas ({len(columnas_archivo)}): {columnas_archivo}")
                
                # Identificar columnas faltantes
                columnas_faltantes = [
                    col for col in self.COLUMNAS_ESPERADAS
                    if col not in columnas_archivo
                ]
                resultado_validacion['columnas_faltantes'] = columnas_faltantes

                # Identificar columnas extra
                columnas_extra = [col for col in columnas_archivo if col not in self.COLUMNAS_ESPERADAS]
                
                # Calcular métricas de completitud del esquema
                porcentaje_completitud_esquema = ((len(self.COLUMNAS_ESPERADAS) - len(columnas_faltantes)) / len(self.COLUMNAS_ESPERADAS)) * 100
                
                # Determinar si el archivo es válido
                if len(columnas_faltantes) == 0 and len(columnas_extra) == 0:
                    resultado_validacion['es_valido'] = True
                    self.logger.info(f"✓ Archivo {ruta_archivo.name} es VÁLIDO (100% esquema completo)")
                else:
                    self.logger.warning(f"⚠ Archivo {ruta_archivo.name} INCOMPLETO ({porcentaje_completitud_esquema:.1f}% esquema)")
                    self.logger.warning(f"Columnas faltantes ({len(columnas_faltantes)}): {columnas_faltantes}")
                
                # Obtener número total de registros para métricas
                try:
                    df_count = pd.read_excel(ruta_archivo, sheet_name=self.HOJA_OBJETIVO, usecols=[0])
                    total_registros = len(df_count) - 1  # Restar encabezado
                    resultado_validacion['metricas_archivo'] = {
                        'total_registros': total_registros,
                        'total_columnas': len(columnas_archivo),
                        'porcentaje_completitud_esquema': porcentaje_completitud_esquema,
                        'columnas_extra': [col for col in columnas_archivo if col not in self.COLUMNAS_ESPERADAS]
                    }
                    self.logger.debug(f"Registros de datos: {total_registros}")
                except Exception as e:
                    self.logger.warning(f"No se pudo obtener conteo de registros: {str(e)}")
                    
            else:
                resultado_validacion['error'] = f"Hoja '{self.HOJA_OBJETIVO}' no encontrada"
                self.logger.error(f"✗ Hoja '{self.HOJA_OBJETIVO}' NO encontrada en {ruta_archivo.name}")
                self.logger.error(f"Hojas disponibles: {hojas_disponibles}")
                
            workbook.close()
            
        except Exception as e:
            resultado_validacion['error'] = f"Error al procesar archivo: {str(e)}"
            self.logger.error(f"✗ Error crítico validando {ruta_archivo.name}: {str(e)}")
        
        # Registrar tiempo de procesamiento
        tiempo_transcurrido = round(time.time() - inicio_tiempo, 3)
        resultado_validacion['tiempo_validacion_segundos'] = tiempo_transcurrido
        self.logger.debug(f"Validación completada en {tiempo_transcurrido}s para {ruta_archivo.name}")
        
        return resultado_validacion

    def cargar_datos_archivo(self, ruta_archivo: Path) -> Optional[pl.DataFrame]:
        """
        Carga datos de un archivo Excel válido en un DataFrame de Polars con métricas detalladas.
        
        Lee la hoja de trabajo especificada y convierte todos los datos a texto
        para preservar información original y evitar conversiones automáticas.
        
        Args:
            ruta_archivo (Path): Ruta del archivo Excel a cargar
            
        Returns:
            Optional[pl.DataFrame]: DataFrame con los datos cargados o None si error
            
        Raises:
            Exception: Si ocurre error durante la carga de datos
        """
        inicio_tiempo = time.time()
        self.logger.info(f"Iniciando carga de datos desde {ruta_archivo.name}")
        
        try:
            # Medir memoria antes de carga
            self._medir_uso_memoria(f"antes_carga_{ruta_archivo.name}")
            
            # Leer datos con pandas primero (mayor compatibilidad Excel)
            df_pandas = pd.read_excel(
                ruta_archivo,
                sheet_name=self.HOJA_OBJETIVO,
                dtype=str,  # Forzar todo como texto
                na_filter=False  # No convertir valores a NaN
            )
            
            # Limpiar nombres de columnas (eliminar espacios extra)
            df_pandas.columns = [col.strip() for col in df_pandas.columns]
            
            # Convertir a Polars para procesamiento eficiente
            df_polars = pl.from_pandas(df_pandas)
            
            # Agregar columnas de trazabilidad
            df_polars = df_polars.with_columns([
                pl.lit(ruta_archivo.name).alias("archivo_origen"),
                pl.lit(str(ruta_archivo.resolve())).alias("ruta_absoluta"),
                pl.lit(datetime.now().isoformat()).alias("timestamp_carga")
            ])
            
            # Medir memoria después de carga
            self._medir_uso_memoria(f"despues_carga_{ruta_archivo.name}")
            
            # Calcular métricas detalladas del archivo
            metricas_archivo = self._calcular_metricas_archivo_detalladas(df_polars, ruta_archivo)
            self.metricas_archivos[ruta_archivo.name] = metricas_archivo
            
            tiempo_transcurrido = round(time.time() - inicio_tiempo, 3)
            velocidad_registros_seg = round(metricas_archivo['registros_datos'] / tiempo_transcurrido, 2) if tiempo_transcurrido > 0 else 0
            
            self.logger.info(f"✓ Datos cargados desde {ruta_archivo.name}")
            self.logger.info(f"  Registros: {metricas_archivo['registros_datos']}")
            self.logger.info(f"  Columnas: {metricas_archivo['total_columnas']}")
            self.logger.info(f"  Tiempo: {tiempo_transcurrido}s")
            self.logger.info(f"  Velocidad: {velocidad_registros_seg} registros/seg")
            self.logger.debug(f"  Completitud promedio: {metricas_archivo['completitud_promedio']:.1f}%")
            
            return df_polars
            
        except Exception as e:
            tiempo_transcurrido = round(time.time() - inicio_tiempo, 3)
            self.logger.error(f"✗ Error cargando {ruta_archivo.name} después de {tiempo_transcurrido}s: {str(e)}")
            return None

    def _calcular_metricas_archivo_detalladas(self, df: pl.DataFrame, ruta_archivo: Path) -> Dict[str, Any]:
        """
        Calcula métricas detalladas para un archivo individual.
        
        Args:
            df (pl.DataFrame): DataFrame cargado
            ruta_archivo (Path): Ruta del archivo original
            
        Returns:
            Dict[str, Any]: Métricas detalladas del archivo
        """
        metricas = {
            'archivo': ruta_archivo.name,
            'registros_datos': df.height,
            'total_columnas': df.width,
            'columnas_esquema_presentes': 0,
            'completitud_por_columna': {},
            'completitud_promedio': 0,
            'total_valores_nulos': 0,
            'distribucion_tipos_datos': {},
            'anomalias_detectadas': []
        }
        
        total_valores = df.height * df.width
        valores_nulos_total = 0
        completitudes = []
        
        # Analizar cada columna del esquema esperado
        for columna in self.COLUMNAS_ESPERADAS:
            if columna in df.columns:
                metricas['columnas_esquema_presentes'] += 1
                serie = df[columna]
                
                # Calcular completitud
                valores_nulos = serie.null_count()
                valores_vacios = (serie == "").sum()
                valores_faltantes = valores_nulos + valores_vacios
                completitud = ((df.height - valores_faltantes) / df.height) * 100 if df.height > 0 else 0
                
                metricas['completitud_por_columna'][columna] = completitud
                completitudes.append(completitud)
                valores_nulos_total += valores_faltantes
                
                # Detectar anomalías básicas
                if completitud < 50:
                    metricas['anomalias_detectadas'].append(f"Baja completitud en {columna}: {completitud:.1f}%")
                
                # Analizar distribución de tipos para columnas numéricas
                if columna in self.COLUMNAS_NUMERICAS or columna in self.COLUMNAS_PORCENTAJE:
                    tipos_datos = self._analizar_tipos_datos_columna(serie)
                    metricas['distribucion_tipos_datos'][columna] = tipos_datos
                    
                    if tipos_datos.get('valores_no_numericos', 0) > tipos_datos.get('valores_numericos', 0):
                        metricas['anomalias_detectadas'].append(f"Mayoría valores no numéricos en {columna}")
        
        # Calcular métricas globales
        metricas['completitud_promedio'] = sum(completitudes) / len(completitudes) if completitudes else 0
        metricas['total_valores_nulos'] = valores_nulos_total
        metricas['porcentaje_valores_nulos'] = (valores_nulos_total / total_valores) * 100 if total_valores > 0 else 0
        
        self.logger.debug(f"Métricas calculadas para {ruta_archivo.name}: {metricas['anomalias_detectadas']}")
        
        return metricas

    def _analizar_tipos_datos_columna(self, serie: pl.Series) -> Dict[str, int]:
        """
        Analiza la distribución de tipos de datos en una columna.
        
        Args:
            serie (pl.Series): Serie a analizar
            
        Returns:
            Dict[str, int]: Conteos por tipo de dato
        """
        tipos_datos = {
            'valores_numericos': 0,
            'valores_no_numericos': 0,
            'valores_vacios': 0,
            'valores_nulos': 0
        }
        
        patron_numerico = re.compile(r'^-?\d+\.?\d*$')
        
        for valor in serie.to_list():
            if valor is None:
                tipos_datos['valores_nulos'] += 1
            elif str(valor).strip() == "":
                tipos_datos['valores_vacios'] += 1
            elif patron_numerico.match(str(valor).strip()):
                tipos_datos['valores_numericos'] += 1
            else:
                tipos_datos['valores_no_numericos'] += 1
        
        return tipos_datos

    def analizar_patron_columna(self, serie: pl.Series, tipo_columna: str) -> Dict[str, Any]:
        """
        Analiza patrones estadísticos en una columna específica con métricas avanzadas.
        
        Realiza análisis comprehensivo de la distribución de datos,
        frecuencias, patrones de texto y detección de anomalías.
        
        Args:
            serie (pl.Series): Serie de datos a analizar
            tipo_columna (str): Tipo de columna ('numerica', 'porcentaje', 'mixta')
            
        Returns:
            Dict[str, Any]: Diccionario con estadísticas y patrones detectados
        """
        inicio_tiempo = time.time()
        nombre_columna = serie.name
        total_registros = len(serie)
        valores_unicos = serie.n_unique()
        valores_nulos = serie.null_count()
        
        self.logger.debug(f"Analizando patrones en columna: {nombre_columna} ({tipo_columna})")
        
        # Estadísticas básicas comunes a todos los tipos
        estadisticas = {
            'nombre_columna': nombre_columna,
            'tipo_columna': tipo_columna,
            'total_registros': total_registros,
            'valores_unicos': valores_unicos,
            'valores_nulos': valores_nulos,
            'porcentaje_completitud': ((total_registros - valores_nulos) / total_registros) * 100 if total_registros > 0 else 0,
            'frecuencias_valores': {},
            'patrones_detectados': [],
            'anomalias': [],
            'metricas_calidad': {}
        }
        
        # Obtener serie sin nulos para análisis
        serie_limpia = serie.drop_nulls()
        
        if len(serie_limpia) == 0:
            estadisticas['anomalias'].append("Columna completamente vacía")
            self.logger.warning(f"⚠ Columna {nombre_columna} está completamente vacía")
            return estadisticas
        
        # Análisis de frecuencias (top 10 valores más comunes)
        frecuencias = serie_limpia.value_counts().sort("count", descending=True).head(10)
        estadisticas['frecuencias_valores'] = {
            fila[0]: fila[1] for fila in frecuencias.rows()
        }
        
        # Calcular métricas de calidad de datos
        estadisticas['metricas_calidad'] = self._calcular_metricas_calidad_columna(serie_limpia, tipo_columna)
        
        # Análisis específico por tipo de columna
        if tipo_columna == 'numerica':
            estadisticas.update(self._analizar_columna_numerica(serie_limpia))
        elif tipo_columna == 'porcentaje':
            estadisticas.update(self._analizar_columna_porcentaje(serie_limpia))
        elif tipo_columna == 'mixta':
            estadisticas.update(self._analizar_columna_mixta(serie_limpia))
        
        # Detectar anomalías críticas
        anomalias_criticas = self._detectar_anomalias_criticas(estadisticas, tipo_columna)
        if anomalias_criticas:
            estadisticas['anomalias'].extend(anomalias_criticas)
            self.logger.warning(f"⚠ Anomalías críticas en {nombre_columna}: {len(anomalias_criticas)}")
            for anomalia in anomalias_criticas:
                self.logger.warning(f"  - {anomalia}")
        
        tiempo_transcurrido = round(time.time() - inicio_tiempo, 3)
        self.logger.debug(f"Análisis de {nombre_columna} completado en {tiempo_transcurrido}s")
        
        return estadisticas

    def _calcular_metricas_calidad_columna(self, serie: pl.Series, tipo_columna: str) -> Dict[str, Any]:
        """
        Calcula métricas específicas de calidad de datos para una columna.
        
        Args:
            serie (pl.Series): Serie de datos
            tipo_columna (str): Tipo de columna
            
        Returns:
            Dict[str, Any]: Métricas de calidad
        """
        total_valores = len(serie)
        metricas_calidad = {
            'cobertura_datos': (total_valores / len(serie)) * 100,
            'diversidad_valores': (serie.n_unique() / total_valores) * 100 if total_valores > 0 else 0,
            'patrones_error_frecuentes': {},
            'registros_validos': 0,
            'registros_invalidos': 0,
            'porcentaje_validez': 0
        }
        
        # Validación específica por tipo
        if tipo_columna == 'numerica':
            patron_valido = re.compile(r'^-?\d+\.?\d*$')
        elif tipo_columna == 'porcentaje':
            patron_valido = re.compile(r'^-?\d*\.?\d+%?$')
        else:
            patron_valido = re.compile(r'^.+$')  # Cualquier valor no vacío
        
        patrones_error = {}
        
        for valor in serie.to_list():
            valor_str = str(valor).strip()
            if patron_valido.match(valor_str):
                metricas_calidad['registros_validos'] += 1
            else:
                metricas_calidad['registros_invalidos'] += 1
                patron_error = self._identificar_patron_texto(valor_str)
                patrones_error[patron_error] = patrones_error.get(patron_error, 0) + 1
        
        metricas_calidad['porcentaje_validez'] = (metricas_calidad['registros_validos'] / total_valores) * 100 if total_valores > 0 else 0
        metricas_calidad['patrones_error_frecuentes'] = dict(sorted(patrones_error.items(), key=lambda x: x[1], reverse=True)[:5])
        
        # Actualizar patrones de error globales
        for patron, freq in patrones_error.items():
            if patron not in self.patrones_error_globales:
                self.patrones_error_globales[patron] = 0
            self.patrones_error_globales[patron] += freq
        
        return metricas_calidad

    def _detectar_anomalias_criticas(self, estadisticas: Dict[str, Any], tipo_columna: str) -> List[str]:
        """
        Detecta anomalías críticas basadas en las estadísticas calculadas.
        
        Args:
            estadisticas (Dict): Estadísticas de la columna
            tipo_columna (str): Tipo de columna
            
        Returns:
            List[str]: Lista de anomalías críticas detectadas
        """
        anomalias = []
        
        # Completitud muy baja
        if estadisticas['porcentaje_completitud'] < 50:
            anomalias.append(f"Completitud crítica: {estadisticas['porcentaje_completitud']:.1f}%")
        
        # Falta de diversidad en datos
        if estadisticas['valores_unicos'] == 1 and estadisticas['total_registros'] > 10:
            anomalias.append("Todos los valores son idénticos")
        
        # Métricas específicas por tipo
        if 'metricas_calidad' in estadisticas:
            porcentaje_validez = estadisticas['metricas_calidad'].get('porcentaje_validez', 100)
            if porcentaje_validez < 70:
                anomalias.append(f"Validez de datos baja: {porcentaje_validez:.1f}%")
        
        # Para columnas numéricas
        if tipo_columna == 'numerica' and 'valores_no_numericos' in estadisticas:
            total_valores = estadisticas.get('valores_numericos', 0) + estadisticas.get('valores_no_numericos', 0)
            if total_valores > 0:
                porcentaje_no_numericos = (estadisticas['valores_no_numericos'] / total_valores) * 100
                if porcentaje_no_numericos > 20:
                    anomalias.append(f"Alto porcentaje de valores no numéricos: {porcentaje_no_numericos:.1f}%")
        
        # Para outliers extremos
        if 'outliers' in estadisticas and len(estadisticas['outliers']) > 0:
            porcentaje_outliers = (len(estadisticas['outliers']) / estadisticas['total_registros']) * 100
            if porcentaje_outliers > 10:
                anomalias.append(f"Alto porcentaje de outliers: {porcentaje_outliers:.1f}%")
        
        return anomalias

    def _analizar_caracteres_especiales_numericos(self, serie: pl.Series, tipo_columna: str = 'numerica') -> Dict[str, Any]:
        """
        Análisis mejorado de caracteres especiales con detección contextual granular.
        
        Args:
            serie (pl.Series): Serie de datos a analizar
            tipo_columna (str): 'numerica' o 'porcentaje' para análisis específico
            
        Returns:
            Dict[str, Any]: Análisis detallado de caracteres especiales por categoría
        """
        try:
            # DEFINIR CONJUNTOS DE CARACTERES POR CONTEXTO
            caracteres_numericos_basicos = set('0123456789.-')
            caracteres_numericos_avanzados = set('0123456789.-+eE,')
            caracteres_porcentaje_estrictos = set('0123456789.-%')
            caracteres_porcentaje_permisivos = set('0123456789.-%+ ,')
            
            # CARACTERES PROBLEMÁTICOS ESPECÍFICOS
            caracteres_moneda = set('$€£¥₹¢')
            caracteres_texto_comunes = set('abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ')
            caracteres_puntuacion_problematica = set('!@#&*()[]{}|\\:";\'<>?/')
            caracteres_unicode_raros = set('￮※∞§¶•†‡°‰™®©')
            
            # INICIALIZAR ANÁLISIS DETALLADO
            analisis_detallado = {
                # Contadores básicos (compatibilidad con código existente)
                'caracteres_especiales_encontrados': [],
                'caracteres_especiales_cantidad_tipos': 0,
                'frecuencia_caracteres_especiales': {},
                'valores_con_caracteres_especiales': 0,
                'porcentaje_valores_contaminados': 0,
                
                # NUEVOS: Análisis granular por categoría
                'caracteres_moneda_encontrados': [],
                'valores_con_caracteres_moneda': 0,
                'caracteres_texto_encontrados': [],
                'valores_con_texto_mezclado': 0,
                'caracteres_puntuacion_encontrados': [],
                'valores_con_puntuacion_problematica': 0,
                'caracteres_unicode_raros_encontrados': [],
                'valores_con_unicode_raros': 0,
                
                # NUEVOS: Análisis de espacios específico
                'valores_con_espacios_internos': 0,
                'valores_con_espacios_iniciales': 0,
                'valores_con_espacios_finales': 0,
                'valores_con_multiples_espacios': 0,
                
                # NUEVOS: Análisis de signos
                'valores_con_signos_multiples': 0,
                'valores_con_signos_internos': 0,
                'valores_solo_signos': 0,
                
                # NUEVOS: Métricas de calidad
                'severidad_contaminacion': 'baja',
                'recomendacion_limpieza': '',
                'total_tipos_problemas_detectados': 0
            }
            
            # Elegir conjunto de caracteres válidos según contexto
            if tipo_columna == 'numerica':
                caracteres_validos_estrictos = caracteres_numericos_basicos
                self.logger.debug(f"🔢 Análisis numérico estricto para: {serie.name}")
            else:  # porcentaje
                caracteres_validos_estrictos = caracteres_porcentaje_estrictos
                self.logger.debug(f"📊 Análisis porcentaje estricto para: {serie.name}")
            
            total_valores = len(serie)
            valores_con_problemas = 0
            tipos_problemas_detectados = set()
            
            # ANALIZAR CADA VALOR
            for valor in serie.to_list():
                valor_original = str(valor)
                valor_str = valor_original.strip()
                
                # Flags para este valor específico
                tiene_problemas = False
                
                # =================================================================
                # ANÁLISIS 1: CARACTERES POR CATEGORÍA ESPECÍFICA
                # =================================================================
                
                # Detectar caracteres de moneda
                chars_moneda_en_valor = set(valor_str) & caracteres_moneda
                if chars_moneda_en_valor:
                    analisis_detallado['caracteres_moneda_encontrados'].extend(chars_moneda_en_valor)
                    analisis_detallado['valores_con_caracteres_moneda'] += 1
                    tipos_problemas_detectados.add('moneda')
                    tiene_problemas = True
                
                # Detectar texto mezclado (letras en números)
                chars_texto_en_valor = set(valor_str) & caracteres_texto_comunes
                if chars_texto_en_valor:
                    analisis_detallado['caracteres_texto_encontrados'].extend(chars_texto_en_valor)
                    analisis_detallado['valores_con_texto_mezclado'] += 1
                    tipos_problemas_detectados.add('texto_mezclado')
                    tiene_problemas = True
                
                # Detectar puntuación problemática
                chars_puntuacion_en_valor = set(valor_str) & caracteres_puntuacion_problematica
                if chars_puntuacion_en_valor:
                    analisis_detallado['caracteres_puntuacion_encontrados'].extend(chars_puntuacion_en_valor)
                    analisis_detallado['valores_con_puntuacion_problematica'] += 1
                    tipos_problemas_detectados.add('puntuacion_problematica')
                    tiene_problemas = True
                
                # Detectar caracteres Unicode raros
                chars_unicode_en_valor = set(valor_str) & caracteres_unicode_raros
                if chars_unicode_en_valor:
                    analisis_detallado['caracteres_unicode_raros_encontrados'].extend(chars_unicode_en_valor)
                    analisis_detallado['valores_con_unicode_raros'] += 1
                    tipos_problemas_detectados.add('unicode_raros')
                    tiene_problemas = True
                
                # =================================================================
                # ANÁLISIS 2: PROBLEMAS DE ESPACIOS (MUY IMPORTANTES)
                # =================================================================
                
                # Espacios internos (no al inicio/final)
                if ' ' in valor_str and valor_str != '':
                    analisis_detallado['valores_con_espacios_internos'] += 1
                    tipos_problemas_detectados.add('espacios_internos')
                    tiene_problemas = True
                
                # Espacios iniciales/finales
                if valor_original != valor_str:
                    if valor_original.startswith(' '):
                        analisis_detallado['valores_con_espacios_iniciales'] += 1
                        tipos_problemas_detectados.add('espacios_iniciales')
                    if valor_original.endswith(' '):
                        analisis_detallado['valores_con_espacios_finales'] += 1
                        tipos_problemas_detectados.add('espacios_finales')
                    tiene_problemas = True
                
                # Múltiples espacios consecutivos
                if '  ' in valor_original:  # Dos o más espacios
                    analisis_detallado['valores_con_multiples_espacios'] += 1
                    tipos_problemas_detectados.add('multiples_espacios')
                    tiene_problemas = True
                
                # =================================================================
                # ANÁLISIS 3: PROBLEMAS DE SIGNOS MATEMÁTICOS
                # =================================================================
                
                # Signos múltiples consecutivos
                if any(x in valor_str for x in ['++', '--', '+-', '-+']):
                    analisis_detallado['valores_con_signos_multiples'] += 1
                    tipos_problemas_detectados.add('signos_multiples')
                    tiene_problemas = True
                
                # Solo signos (sin números)
                if valor_str.strip() in ['+', '-', '++', '--', '+-', '-+']:
                    analisis_detallado['valores_solo_signos'] += 1
                    tipos_problemas_detectados.add('solo_signos')
                    tiene_problemas = True
                
                # Signos internos (no al inicio)
                if len(valor_str) > 1:
                    for i, char in enumerate(valor_str[1:], 1):
                        if char in '+-' and i < len(valor_str) - 1:
                            analisis_detallado['valores_con_signos_internos'] += 1
                            tipos_problemas_detectados.add('signos_internos')
                            tiene_problemas = True
                            break
                
                # =================================================================
                # ANÁLISIS 4: CARACTERES ESPECIALES GENERALES (CONTEXTO ESTRICTO)
                # =================================================================
                
                # Cualquier carácter no válido según contexto estricto
                chars_especiales_en_valor = set(valor_str) - caracteres_validos_estrictos
                if chars_especiales_en_valor:
                    for char in chars_especiales_en_valor:
                        analisis_detallado['frecuencia_caracteres_especiales'][char] = \
                            analisis_detallado['frecuencia_caracteres_especiales'].get(char, 0) + 1
                    analisis_detallado['caracteres_especiales_encontrados'].extend(chars_especiales_en_valor)
                    tipos_problemas_detectados.add('caracteres_especiales_generales')
                    tiene_problemas = True
                
                # Contar valor problemático
                if tiene_problemas:
                    valores_con_problemas += 1
            
            # =================================================================
            # FINALIZACIÓN Y CÁLCULO DE MÉTRICAS
            # =================================================================
            
            # Limpiar duplicados en listas
            analisis_detallado['caracteres_especiales_encontrados'] = \
                list(set(analisis_detallado['caracteres_especiales_encontrados']))
            analisis_detallado['caracteres_moneda_encontrados'] = \
                list(set(analisis_detallado['caracteres_moneda_encontrados']))
            analisis_detallado['caracteres_texto_encontrados'] = \
                list(set(analisis_detallado['caracteres_texto_encontrados']))
            analisis_detallado['caracteres_puntuacion_encontrados'] = \
                list(set(analisis_detallado['caracteres_puntuacion_encontrados']))
            analisis_detallado['caracteres_unicode_raros_encontrados'] = \
                list(set(analisis_detallado['caracteres_unicode_raros_encontrados']))
            
            # Calcular métricas finales
            analisis_detallado['caracteres_especiales_cantidad_tipos'] = \
                len(analisis_detallado['caracteres_especiales_encontrados'])
            analisis_detallado['valores_con_caracteres_especiales'] = valores_con_problemas
            analisis_detallado['porcentaje_valores_contaminados'] = \
                (valores_con_problemas / total_valores) * 100 if total_valores > 0 else 0
            analisis_detallado['total_tipos_problemas_detectados'] = len(tipos_problemas_detectados)
            
            # Determinar severidad basada en porcentaje y diversidad de problemas
            porcentaje_contaminacion = analisis_detallado['porcentaje_valores_contaminados']
            cantidad_tipos_problemas = len(tipos_problemas_detectados)
            
            if porcentaje_contaminacion > 50 or cantidad_tipos_problemas > 5:
                analisis_detallado['severidad_contaminacion'] = 'crítica'
                analisis_detallado['recomendacion_limpieza'] = 'Limpieza urgente requerida - Datos altamente contaminados'
            elif porcentaje_contaminacion > 25 or cantidad_tipos_problemas > 3:
                analisis_detallado['severidad_contaminacion'] = 'alta'
                analisis_detallado['recomendacion_limpieza'] = 'Limpieza prioritaria recomendada - Múltiples tipos de errores'
            elif porcentaje_contaminacion > 10 or cantidad_tipos_problemas > 1:
                analisis_detallado['severidad_contaminacion'] = 'media'
                analisis_detallado['recomendacion_limpieza'] = 'Revisar y limpiar datos - Problemas detectados'
            else:
                analisis_detallado['severidad_contaminacion'] = 'baja'
                analisis_detallado['recomendacion_limpieza'] = 'Datos en buen estado general'
            
            # Log de resultados para verificación
            self.logger.debug(f"✅ Análisis completado - Contaminación: {porcentaje_contaminacion:.2f}%")
            self.logger.debug(f"✅ Tipos de problemas: {list(tipos_problemas_detectados)}")
            self.logger.debug(f"✅ Severidad: {analisis_detallado['severidad_contaminacion']}")
            
            return analisis_detallado
            
        except Exception as e:
            self.logger.error(f"❌ Error en análisis mejorado de caracteres especiales: {str(e)}")
            return {
                'caracteres_especiales_encontrados': [],
                'caracteres_especiales_cantidad_tipos': 0,
                'frecuencia_caracteres_especiales': {},
                'valores_con_caracteres_especiales': 0,
                'porcentaje_valores_contaminados': 0,
                'error_analisis_caracteres': str(e),
                'severidad_contaminacion': 'error',
                'recomendacion_limpieza': 'Error en análisis - Revisar datos manualmente'
            }

    def _analizar_formatos_numericos_avanzado(self, serie: pl.Series) -> Dict[str, Any]:
        """
        Detecta inconsistencias en formato numérico que requieren normalización.
        
        Args:
            serie (pl.Series): Serie de datos numéricos a analizar
            
        Returns:
            Dict[str, Any]: Diccionario con análisis de formatos numéricos
        """
        formatos_numericos = {
            'valores_con_coma_decimal': 0,
            'valores_con_texto_numerico': 0,
            'valores_con_rangos': 0,
            'valores_con_simbolos_moneda': 0,
            'valores_excesivamente_largos': 0,
            'patron_error_mas_frecuente': '',
            'porcentaje_requiere_normalizacion': 0,
            'complejidad_normalizacion': 'simple',
            'valores_irrecuperables': 0
        }
        
        total_valores = len(serie)
        valores_problematicos = 0
        patrones_error = {}
        
        # Patrones de detección
        patron_coma_decimal = re.compile(r'\d+,\d+')
        patron_texto_numerico = re.compile(r'\d+[a-zA-Z]+')
        patron_rangos = re.compile(r'\d+[-–]\d+|^\d+\s*a\s*\d+$')
        patron_moneda = re.compile(r'[$€£¥₹]|\d+\s*(USD|EUR|COP|MXN)')
        
        for valor in serie.to_list():
            valor_str = str(valor).strip()
            errores_detectados = []
            
            # Detectar comas decimales
            if patron_coma_decimal.search(valor_str):
                formatos_numericos['valores_con_coma_decimal'] += 1
                errores_detectados.append('coma_decimal')
            
            # Detectar texto mezclado con números
            if patron_texto_numerico.search(valor_str):
                formatos_numericos['valores_con_texto_numerico'] += 1
                errores_detectados.append('texto_numerico')
            
            # Detectar rangos
            if patron_rangos.search(valor_str):
                formatos_numericos['valores_con_rangos'] += 1
                errores_detectados.append('rangos')
            
            # Detectar símbolos de moneda
            if patron_moneda.search(valor_str):
                formatos_numericos['valores_con_simbolos_moneda'] += 1
                errores_detectados.append('simbolos_moneda')
            
            # Detectar valores excesivamente largos
            if len(valor_str) > 15:
                formatos_numericos['valores_excesivamente_largos'] += 1
                errores_detectados.append('excesivamente_largo')
            
            # Contar errores por patrón
            if errores_detectados:
                valores_problematicos += 1
                patron_principal = errores_detectados[0]  # Primer error detectado
                patrones_error[patron_principal] = patrones_error.get(patron_principal, 0) + 1
                
                # Detectar valores irrecuperables (más de 2 tipos de error)
                if len(errores_detectados) > 2:
                    formatos_numericos['valores_irrecuperables'] += 1
        
        # Determinar patrón de error más frecuente
        if patrones_error:
            patron_mas_frecuente = max(patrones_error.items(), key=lambda x: x[1])
            formatos_numericos['patron_error_mas_frecuente'] = patron_mas_frecuente[0]
        
        # Calcular métricas de normalización
        formatos_numericos['porcentaje_requiere_normalizacion'] = \
            (valores_problematicos / total_valores) * 100 if total_valores > 0 else 0
        
        # Determinar complejidad de normalización
        if formatos_numericos['porcentaje_requiere_normalizacion'] > 50:
            formatos_numericos['complejidad_normalizacion'] = 'compleja'
        elif formatos_numericos['porcentaje_requiere_normalizacion'] > 20:
            formatos_numericos['complejidad_normalizacion'] = 'media'
        
        return formatos_numericos

    def _analizar_escalas_porcentaje_avanzado(self, serie: pl.Series) -> Dict[str, Any]:
        """
        Detecta inconsistencias en escalas y formatos de porcentajes.
        
        Args:
            serie (pl.Series): Serie de datos de porcentaje a analizar
            
        Returns:
            Dict[str, Any]: Diccionario con análisis de escalas de porcentaje
        """
        escalas_porcentaje = {
            'valores_escala_0_1': 0,
            'valores_escala_0_100': 0,
            'valores_con_texto_descriptivo': 0,
            'valores_con_aproximaciones': 0,
            'valores_porcentaje_imposible': 0,
            'valores_con_multiples_simbolos': 0,
            'escala_dominante_detectada': '',
            'patron_error_mas_frecuente': '',
            'porcentaje_requiere_normalizacion': 0,
            'complejidad_normalizacion': 'simple',
            'valores_irrecuperables': 0
        }
        
        total_valores = len(serie)
        valores_problematicos = 0
        patrones_error = {}
        
        # Patrones de detección para porcentajes
        patron_texto_descriptivo = re.compile(r'\b(alto|medio|bajo|grande|pequeño|mucho|poco)\b', re.IGNORECASE)
        patron_aproximaciones = re.compile(r'[~≈]|aprox|aproxim|cerca|alrededor|más o menos', re.IGNORECASE)
        patron_multiples_simbolos = re.compile(r'%.*%|%%')
        
        for valor in serie.to_list():
            valor_str = str(valor).strip()
            errores_detectados = []
            
            # Detectar texto descriptivo
            if patron_texto_descriptivo.search(valor_str):
                escalas_porcentaje['valores_con_texto_descriptivo'] += 1
                errores_detectados.append('texto_descriptivo')
            
            # Detectar aproximaciones
            if patron_aproximaciones.search(valor_str):
                escalas_porcentaje['valores_con_aproximaciones'] += 1
                errores_detectados.append('aproximaciones')
            
            # Detectar múltiples símbolos de porcentaje
            if patron_multiples_simbolos.search(valor_str):
                escalas_porcentaje['valores_con_multiples_simbolos'] += 1
                errores_detectados.append('multiples_simbolos')
            
            # Intentar extraer valor numérico para análisis de escala
            try:
                # Limpiar valor para extraer número
                valor_limpio = re.sub(r'[^\d.-]', '', valor_str)
                if valor_limpio:
                    valor_numerico = float(valor_limpio)
                    
                    # Detectar escala 0-1 vs 0-100
                    if 0 <= valor_numerico <= 1:
                        escalas_porcentaje['valores_escala_0_1'] += 1
                    elif 0 <= valor_numerico <= 100:
                        escalas_porcentaje['valores_escala_0_100'] += 1
                    else:
                        # Valores imposibles para porcentajes
                        escalas_porcentaje['valores_porcentaje_imposible'] += 1
                        errores_detectados.append('porcentaje_imposible')
                        
            except (ValueError, TypeError):
                errores_detectados.append('no_numerico')
            
            # Contar errores por patrón
            if errores_detectados:
                valores_problematicos += 1
                patron_principal = errores_detectados[0]
                patrones_error[patron_principal] = patrones_error.get(patron_principal, 0) + 1
                
                # Detectar valores irrecuperables
                if len(errores_detectados) > 2:
                    escalas_porcentaje['valores_irrecuperables'] += 1
        
        # Determinar escala dominante
        if escalas_porcentaje['valores_escala_0_1'] > escalas_porcentaje['valores_escala_0_100']:
            escalas_porcentaje['escala_dominante_detectada'] = '0-1'
        elif escalas_porcentaje['valores_escala_0_100'] > escalas_porcentaje['valores_escala_0_1']:
            escalas_porcentaje['escala_dominante_detectada'] = '0-100'
        else:
            escalas_porcentaje['escala_dominante_detectada'] = 'mixta'
        
        # Determinar patrón de error más frecuente
        if patrones_error:
            patron_mas_frecuente = max(patrones_error.items(), key=lambda x: x[1])
            escalas_porcentaje['patron_error_mas_frecuente'] = patron_mas_frecuente[0]
        
        # Calcular métricas de normalización
        escalas_porcentaje['porcentaje_requiere_normalizacion'] = \
            (valores_problematicos / total_valores) * 100 if total_valores > 0 else 0
        
        # Determinar complejidad de normalización
        if escalas_porcentaje['porcentaje_requiere_normalizacion'] > 50:
            escalas_porcentaje['complejidad_normalizacion'] = 'compleja'
        elif escalas_porcentaje['porcentaje_requiere_normalizacion'] > 20:
            escalas_porcentaje['complejidad_normalizacion'] = 'media'
        
        return escalas_porcentaje


    def _analizar_columna_numerica(self, serie: pl.Series) -> Dict[str, Any]:
        """
        Análisis especializado para columnas que deben contener solo números.
        Incluye detección avanzada de anomalías y caracteres especiales.
        
        Args:
            serie (pl.Series): Serie de datos numéricos
            
        Returns:
            Dict[str, Any]: Estadísticas específicas para datos numéricos
        """
        estadisticas_num = {
            'valores_numericos': 0,
            'valores_no_numericos': 0,
            'patrones_no_numericos': [],
            'estadisticas_descriptivas': {}
        }
        
        # Convertir a lista para análisis detallado
        valores = serie.to_list()
        valores_numericos = []
        valores_no_numericos = []
        
        # Clasificar valores como numéricos o no numéricos
        patron_numerico = re.compile(r'^-?\d+\.?\d*$')
        
        for valor in valores:
            valor_str = str(valor).strip()
            if patron_numerico.match(valor_str):
                try:
                    valores_numericos.append(float(valor_str))
                    estadisticas_num['valores_numericos'] += 1
                except ValueError:
                    valores_no_numericos.append(valor_str)
                    estadisticas_num['valores_no_numericos'] += 1
            else:
                valores_no_numericos.append(valor_str)
                estadisticas_num['valores_no_numericos'] += 1
        
        # Análisis de patrones no numéricos
        if valores_no_numericos:
            patrones_no_num = {}
            for valor in valores_no_numericos:
                patron = self._identificar_patron_texto(valor)
                patrones_no_num[patron] = patrones_no_num.get(patron, 0) + 1
            estadisticas_num['patrones_no_numericos'] = patrones_no_num
        
        # Estadísticas descriptivas para valores numéricos
        if valores_numericos:
            estadisticas_num['estadisticas_descriptivas'] = {
                'minimo': min(valores_numericos),
                'maximo': max(valores_numericos),
                'promedio': np.mean(valores_numericos),
                'mediana': np.median(valores_numericos),
                'desviacion_estandar': np.std(valores_numericos),
                'cuartil_25': np.percentile(valores_numericos, 25),
                'cuartil_75': np.percentile(valores_numericos, 75)
            }
            
            # Detección de outliers usando IQR
            q1 = np.percentile(valores_numericos, 25)
            q3 = np.percentile(valores_numericos, 75)
            iqr = q3 - q1
            limite_inferior = q1 - 1.5 * iqr
            limite_superior = q3 + 1.5 * iqr
            
            outliers = [v for v in valores_numericos if v < limite_inferior or v > limite_superior]
            if outliers:
                estadisticas_num['outliers'] = outliers
                estadisticas_num['cantidad_outliers'] = len(outliers)
        
        # === NUEVAS VARIABLES AGREGADAS ===
        # Análisis de caracteres especiales
        estadisticas_num.update(self._analizar_caracteres_especiales_numericos(serie, 'numerica'))
        
        # Análisis de formatos numéricos avanzado
        estadisticas_num.update(self._analizar_formatos_numericos_avanzado(serie))
        
        return estadisticas_num

    def _analizar_columna_porcentaje(self, serie: pl.Series) -> Dict[str, Any]:
        """
        Análisis especializado para columnas que deben contener porcentajes.
        Incluye detección de escalas mixtas y caracteres especiales.
        
        Args:
            serie (pl.Series): Serie de datos de porcentaje
            
        Returns:
            Dict[str, Any]: Estadísticas específicas para datos de porcentaje
        """
        estadisticas_pct = {
            'valores_con_simbolo_pct': 0,
            'valores_decimales': 0,
            'valores_invalidos': 0,
            'patrones_porcentaje': {},
            'rango_valores': {}
        }
        
        valores = serie.to_list()
        valores_numericos_normalizados = []
        
        # Patrones de reconocimiento de porcentajes
        patron_pct_simbolo = re.compile(r'^-?\d+\.?\d*\s*%$')
        patron_decimal = re.compile(r'^-?\d*\.?\d+$')
        
        for valor in valores:
            valor_str = str(valor).strip()
            
            if patron_pct_simbolo.match(valor_str):
                # Valor con símbolo de porcentaje
                estadisticas_pct['valores_con_simbolo_pct'] += 1
                try:
                    num_valor = float(valor_str.replace('%', '').strip())
                    valores_numericos_normalizados.append(num_valor)
                except ValueError:
                    estadisticas_pct['valores_invalidos'] += 1
                    
            elif patron_decimal.match(valor_str):
                # Valor decimal (posiblemente fracción)
                estadisticas_pct['valores_decimales'] += 1
                try:
                    num_valor = float(valor_str)
                    # Determinar si parece ser fracción (0-1) o porcentaje (0-100)
                    if 0 <= num_valor <= 1:
                        valores_numericos_normalizados.append(num_valor * 100)  # Convertir a porcentaje
                    else:
                        valores_numericos_normalizados.append(num_valor)
                except ValueError:
                    estadisticas_pct['valores_invalidos'] += 1
            else:
                estadisticas_pct['valores_invalidos'] += 1
                # Registrar patrón no reconocido
                patron = self._identificar_patron_texto(valor_str)
                if patron not in estadisticas_pct['patrones_porcentaje']:
                    estadisticas_pct['patrones_porcentaje'][patron] = 0
                estadisticas_pct['patrones_porcentaje'][patron] += 1
        
        # Análisis de rango y distribución
        if valores_numericos_normalizados:
            estadisticas_pct['rango_valores'] = {
                'minimo': min(valores_numericos_normalizados),
                'maximo': max(valores_numericos_normalizados),
                'promedio': np.mean(valores_numericos_normalizados),
                'valores_fuera_rango_0_100': len([v for v in valores_numericos_normalizados if v < 0 or v > 100])
            }
        
        # === NUEVAS VARIABLES AGREGADAS ===
        # Análisis de caracteres especiales
        estadisticas_pct.update(self._analizar_caracteres_especiales_numericos(serie, 'porcentaje'))
        
        # Análisis de escalas de porcentaje avanzado
        estadisticas_pct.update(self._analizar_escalas_porcentaje_avanzado(serie))
        
        return estadisticas_pct

    def _analizar_columna_mixta(self, serie: pl.Series) -> Dict[str, Any]:
        """
        Análisis especializado para columnas que pueden contener texto y números.
        
        Args:
            serie (pl.Series): Serie de datos mixtos
            
        Returns:
            Dict[str, Any]: Estadísticas específicas para datos mixtos
        """
        estadisticas_mixta = {
            'patrones_texto': {},
            'longitudes_promedio': {},
            'caracteres_especiales': {},
            'formatos_comunes': []
        }
        
        valores = serie.to_list()
        longitudes = []
        caracteres_especiales_set = set()
        
        for valor in valores:
            valor_str = str(valor).strip()
            longitudes.append(len(valor_str))
            
            # Identificar patrón de texto
            patron = self._identificar_patron_texto(valor_str)
            if patron not in estadisticas_mixta['patrones_texto']:
                estadisticas_mixta['patrones_texto'][patron] = 0
            estadisticas_mixta['patrones_texto'][patron] += 1
            
            # Recolectar caracteres especiales
            for char in valor_str:
                if not char.isalnum() and not char.isspace():
                    caracteres_especiales_set.add(char)
        
        # Estadísticas de longitudes
        if longitudes:
            estadisticas_mixta['longitudes_promedio'] = {
                'minima': min(longitudes),
                'maxima': max(longitudes),
                'promedio': np.mean(longitudes),
                'mediana': np.median(longitudes)
            }
        
        # Conteo de caracteres especiales
        estadisticas_mixta['caracteres_especiales'] = {
            'encontrados': list(caracteres_especiales_set),
            'cantidad_tipos': len(caracteres_especiales_set)
        }
        
        # Identificar formatos comunes basados en patrones más frecuentes
        patrones_ordenados = sorted(
            estadisticas_mixta['patrones_texto'].items(),
            key=lambda x: x[1],
            reverse=True
        )
        estadisticas_mixta['formatos_comunes'] = patrones_ordenados[:5]  # Top 5 patrones
        
        return estadisticas_mixta

    def _identificar_patron_texto(self, texto: str) -> str:
        """
        Identifica el patrón general de un texto específico.
        
        Args:
            texto (str): Texto a analizar
            
        Returns:
            str: Descripción del patrón identificado
        """
        if not texto:
            return "VACIO"
        
        # Patrones específicos con mayor prioridad
        if re.match(r'^\d+$', texto):
            return "SOLO_NUMEROS"
        elif re.match(r'^[A-Za-z]+$', texto):
            return "SOLO_LETRAS"
        elif re.match(r'^[A-Za-z0-9]+$', texto):
            return "ALFANUMERICO"
        elif re.match(r'^\d{4}-\d{2}-\d{2}$', texto):
            return "FECHA_ISO"
        elif re.match(r'^\d{1,2}/\d{1,2}/\d{4}$', texto):
            return "FECHA_SLASH"
        elif re.match(r'^[A-Z]{2,3}\d+$', texto):
            return "CODIGO_MIXTO"
        elif '-' in texto:
            return "CON_GUION"
        elif '_' in texto:
            return "CON_UNDERSCORE"
        elif '.' in texto:
            return "CON_PUNTO"
        elif ' ' in texto:
            return "CON_ESPACIOS"
        else:
            return "OTROS_CARACTERES"

    def procesar_todos_archivos(self) -> Dict[str, Any]:
        """
        Procesa todos los archivos Excel en la carpeta seleccionada con métricas completas.
        
        Ejecuta el pipeline completo de análisis incluyendo validación,
        carga de datos y análisis estadístico para todos los archivos.
        
        Returns:
            Dict[str, Any]: Reporte completo del procesamiento
        """
        inicio_tiempo_total = time.time()
        self.logger.info("="*60)
        self.logger.info("INICIANDO PROCESAMIENTO COMPLETO DE ARCHIVOS")
        self.logger.info("="*60)
        
        if not self.carpeta_trabajo:
            raise ValueError("Debe seleccionar una carpeta de trabajo primero")
        
        self._medir_uso_memoria("inicio_procesamiento")
        
        # Buscar archivos Excel en la carpeta
        archivos_excel = list(self.carpeta_trabajo.glob("*.xlsx"))
        if not archivos_excel:
            raise FileNotFoundError("No se encontraron archivos Excel (.xlsx) en la carpeta seleccionada")
        
        self.logger.info(f"📁 Archivos Excel encontrados: {len(archivos_excel)}")
        for archivo in archivos_excel:
            self.logger.debug(f"  - {archivo.name} ({round(archivo.stat().st_size / 1024 / 1024, 2)} MB)")
        
        # Fase 1: Validación estructural
        self.logger.info("\n🔍 FASE 1: VALIDACIÓN ESTRUCTURAL")
        inicio_validacion = time.time()
        self.tiempos_procesamiento['inicio_validacion'] = inicio_validacion
        
        resultados_validacion = []
        archivos_para_procesar = []
        
        for i, archivo in enumerate(archivos_excel, 1):
            self.logger.info(f"Validando archivo {i}/{len(archivos_excel)}: {archivo.name}")
            resultado = self.validar_estructura_archivo(archivo)
            resultados_validacion.append(resultado)
            
            if resultado['es_valido']:
                archivos_para_procesar.append(archivo)
                self.archivos_validos.append(resultado)
            else:
                self.archivos_invalidos.append(resultado)
        
        tiempo_validacion = round(time.time() - inicio_validacion, 2)
        self.tiempos_procesamiento['tiempo_validacion'] = tiempo_validacion
        velocidad_validacion = round(len(archivos_excel) / tiempo_validacion, 2) if tiempo_validacion > 0 else 0
        
        self.logger.info(f"✓ Validación completada en {tiempo_validacion}s")
        self.logger.info(f"  Velocidad: {velocidad_validacion} archivos/seg")
        self.logger.info(f"  Archivos válidos: {len(self.archivos_validos)}")
        self.logger.info(f"  Archivos inválidos: {len(self.archivos_invalidos)}")
        
        # Fase 2: Carga y consolidación de datos
        self.logger.info("\n📊 FASE 2: CARGA Y CONSOLIDACIÓN DE DATOS")
        inicio_carga = time.time()
        self.tiempos_procesamiento['inicio_carga'] = inicio_carga
        self._medir_uso_memoria("antes_consolidacion")
        
        dataframes_consolidar = []
        total_registros_cargados = 0
        
        for i, archivo in enumerate(archivos_para_procesar, 1):
            self.logger.info(f"Cargando archivo {i}/{len(archivos_para_procesar)}: {archivo.name}")
            df = self.cargar_datos_archivo(archivo)
            if df is not None:
                dataframes_consolidar.append(df)
                total_registros_cargados += df.height
        
        # Consolidar todos los DataFrames válidos
        if dataframes_consolidar:
            self.logger.info("🔄 Consolidando DataFrames...")
            self.datos_consolidados = pl.concat(dataframes_consolidar, how="diagonal")
            self._medir_uso_memoria("despues_consolidacion")
            
            tiempo_carga = round(time.time() - inicio_carga, 2)
            self.tiempos_procesamiento['tiempo_carga'] = tiempo_carga
            velocidad_carga = round(total_registros_cargados / tiempo_carga, 2) if tiempo_carga > 0 else 0
            
            self.logger.info(f"✓ Consolidación completada en {tiempo_carga}s")
            self.logger.info(f"  Registros consolidados: {self.datos_consolidados.shape[0]}")
            self.logger.info(f"  Archivos procesados: {len(dataframes_consolidar)}")
            self.logger.info(f"  Velocidad: {velocidad_carga} registros/seg")
        else:
            self.logger.error("✗ No se pudieron cargar datos de ningún archivo")
        
        # Fase 3: Análisis estadístico por columnas
        self.logger.info("\n📈 FASE 3: ANÁLISIS ESTADÍSTICO")
        inicio_analisis = time.time()
        self.tiempos_procesamiento['inicio_analisis'] = inicio_analisis
        
        if self.datos_consolidados is not None:
            self.estadisticas_columnas = self._analizar_todas_columnas()
            
            tiempo_analisis = round(time.time() - inicio_analisis, 2)
            self.tiempos_procesamiento['tiempo_analisis'] = tiempo_analisis
            
            self.logger.info(f"✓ Análisis estadístico completado en {tiempo_analisis}s")
            self.logger.info(f"  Columnas analizadas: {len(self.estadisticas_columnas)}")
        
        # Compilar reporte final con métricas completas
        tiempo_total = round(time.time() - inicio_tiempo_total, 2)
        self.tiempos_procesamiento['tiempo_total'] = tiempo_total
        self._medir_uso_memoria("fin_procesamiento")
        
        reporte_final = self._compilar_reporte_final(resultados_validacion, tiempo_total)
        
        self.logger.info("\n🎯 PROCESAMIENTO COMPLETADO")
        self.logger.info("="*60)
        self.logger.info(f"Tiempo total: {tiempo_total}s")
        self.logger.info(f"Archivos procesados: {len(archivos_para_procesar)}/{len(archivos_excel)}")
        self.logger.info(f"Registros consolidados: {reporte_final['resumen_procesamiento']['total_registros_consolidados']}")
        
        return reporte_final

    def _compilar_reporte_final(self, resultados_validacion: List[Dict], tiempo_total: float) -> Dict[str, Any]:
        """
        Compila el reporte final con todas las métricas calculadas.
        
        Args:
            resultados_validacion (List[Dict]): Resultados de validación
            tiempo_total (float): Tiempo total de procesamiento
            
        Returns:
            Dict[str, Any]: Reporte final completo
        """
        total_registros = self.datos_consolidados.shape[0] if self.datos_consolidados is not None else 0
        velocidad_global = round(total_registros / tiempo_total, 2) if tiempo_total > 0 else 0
        
        # Calcular estadísticas de memoria
        memoria_inicial = self.uso_memoria.get('inicio', 0)
        memoria_final = self.uso_memoria.get('fin_procesamiento', memoria_inicial)
        incremento_memoria = memoria_final - memoria_inicial
        
        reporte_final = {
            'resumen_procesamiento': {
                'total_archivos_encontrados': len(resultados_validacion),
                'archivos_con_hoja_correcta': len([r for r in resultados_validacion if r['tiene_hoja_correcta']]),
                'archivos_sin_hoja_correcta': len([r for r in resultados_validacion if not r['tiene_hoja_correcta']]),
                'archivos_validos_completos': len(self.archivos_validos),
                'archivos_invalidos': len(self.archivos_invalidos),
                'total_registros_consolidados': total_registros,
                'tiempo_procesamiento_total_segundos': tiempo_total,
                'velocidad_procesamiento_registros_por_segundo': velocidad_global,
                'version_esquema_utilizada': self.VERSION_ESQUEMA,
                'timestamp_procesamiento': datetime.now().isoformat()
            },
            'metricas_rendimiento': {
                'tiempos_por_fase': self.tiempos_procesamiento,
                'uso_memoria_mb': self.uso_memoria,
                'incremento_memoria_mb': incremento_memoria,
                'metricas_por_archivo': self.metricas_archivos
            },
            'metricas_calidad_datos': {
                'patrones_error_globales': dict(sorted(self.patrones_error_globales.items(), key=lambda x: x[1], reverse=True)[:10]),
                'distribucion_completitud': self._calcular_distribucion_completitud(),
                'cobertura_columnas_esquema': self._calcular_cobertura_esquema()
            },
            'detalle_validacion': resultados_validacion,
            'estadisticas_por_columna': self.estadisticas_columnas,
            'informacion_trazabilidad': {
                'archivo_log_generado': self.archivo_log_actual,
                'configuracion_parametros': self._obtener_config_parametros(),
                'rutas_archivos_procesados': [resultado['ruta_absoluta'] for resultado in resultados_validacion if resultado.get('es_valido', False)],
                'hashes_integridad': {resultado['archivo']: resultado.get('hash_archivo', 'N/A') for resultado in resultados_validacion}
            }
        }
        
        return reporte_final

    def _calcular_distribucion_completitud(self) -> Dict[str, int]:
        """Calcula la distribución de completitud de datos por rangos."""
        if not self.metricas_archivos:
            return {}
        
        rangos = {'0-25%': 0, '26-50%': 0, '51-75%': 0, '76-90%': 0, '91-100%': 0}
        
        for metricas in self.metricas_archivos.values():
            completitud = metricas.get('completitud_promedio', 0)
            if completitud <= 25:
                rangos['0-25%'] += 1
            elif completitud <= 50:
                rangos['26-50%'] += 1
            elif completitud <= 75:
                rangos['51-75%'] += 1
            elif completitud <= 90:
                rangos['76-90%'] += 1
            else:
                rangos['91-100%'] += 1
        
        return rangos

    def _calcular_cobertura_esquema(self) -> Dict[str, float]:
        """Calcula la cobertura de cada columna del esquema en los datos consolidados."""
        if self.datos_consolidados is None:
            return {}
        
        cobertura = {}
        total_registros = self.datos_consolidados.height
        
        for columna in self.COLUMNAS_ESPERADAS:
            if columna in self.datos_consolidados.columns:
                serie = self.datos_consolidados[columna]
                valores_no_nulos = total_registros - serie.null_count()
                valores_no_vacios = valores_no_nulos - (serie == "").sum()
                cobertura[columna] = (valores_no_vacios / total_registros) * 100 if total_registros > 0 else 0
            else:
                cobertura[columna] = 0.0
        
        return cobertura

    def _analizar_todas_columnas(self) -> Dict[str, Dict[str, Any]]:
        """
        Ejecuta análisis estadístico para todas las columnas del dataset consolidado con validación robusta.
        
        Returns:
            Dict[str, Dict[str, Any]]: Estadísticas completas por columna
        """
        estadisticas_todas = {}
        total_columnas = len(self.COLUMNAS_ESPERADAS)
        
        # VALIDACIÓN ROBUSTA DE DATOS CONSOLIDADOS
        if self.datos_consolidados is None:
            self.logger.error("❌ datos_consolidados es None - no se puede realizar análisis")
            return estadisticas_todas
        
        if self.datos_consolidados.is_empty():
            self.logger.warning("⚠ datos_consolidados está vacío - no hay datos para analizar")
            return estadisticas_todas
        
        self.logger.info(f"Analizando {total_columnas} columnas del esquema...")
        self.logger.debug(f"Datos consolidados: {self.datos_consolidados.shape[0]} registros x {self.datos_consolidados.shape[1]} columnas")
        
        columnas_encontradas = 0
        columnas_faltantes = []
        
        for i, columna in enumerate(self.COLUMNAS_ESPERADAS, 1):
            self.logger.debug(f"Procesando columna {i}/{total_columnas}: {columna}")
            
            try:
                if columna in self.datos_consolidados.columns:
                    columnas_encontradas += 1
                    serie = self.datos_consolidados[columna]
                    
                    # VALIDACIÓN ADICIONAL DE LA SERIE
                    if serie is None:
                        self.logger.warning(f"⚠ Serie para columna {columna} es None")
                        continue
                    
                    # Determinar tipo de columna para análisis específico
                    if columna in self.COLUMNAS_NUMERICAS:
                        tipo_columna = 'numerica'
                    elif columna in self.COLUMNAS_PORCENTAJE:
                        tipo_columna = 'porcentaje'
                    elif columna in self.COLUMNAS_MIXTAS:
                        tipo_columna = 'mixta'
                    else:
                        tipo_columna = 'fecha'  # Columnas de fecha
                    
                    # REALIZAR ANÁLISIS CON MANEJO DE ERRORES
                    try:
                        estadisticas_todas[columna] = self.analizar_patron_columna(serie, tipo_columna)
                        self.logger.debug(f"✓ Análisis completado para: {columna}")
                    except Exception as e:
                        self.logger.error(f"❌ Error analizando columna {columna}: {str(e)}")
                        # CREAR ENTRADA BÁSICA PARA COLUMNA CON ERROR
                        estadisticas_todas[columna] = {
                            'nombre_columna': columna,
                            'tipo_columna': tipo_columna,
                            'error_analisis': str(e),
                            'total_registros': len(serie) if serie is not None else 0,
                            'valores_unicos': 0,
                            'valores_nulos': len(serie) if serie is not None else 0,
                            'porcentaje_completitud': 0,
                            'anomalias': [f"Error en análisis: {str(e)}"]
                        }
                        continue
                        
                else:
                    columnas_faltantes.append(columna)
                    self.logger.warning(f"⚠ Columna no encontrada en datos consolidados: {columna}")
                    # CREAR ENTRADA PARA COLUMNA FALTANTE
                    estadisticas_todas[columna] = {
                        'nombre_columna': columna,
                        'tipo_columna': 'faltante',
                        'error_analisis': 'Columna no encontrada en datos',
                        'total_registros': 0,
                        'valores_unicos': 0,
                        'valores_nulos': 0,
                        'porcentaje_completitud': 0,
                        'anomalias': ['Columna completamente ausente']
                    }
                    
            except Exception as e:
                self.logger.error(f"❌ Error crítico procesando columna {columna}: {str(e)}")
                continue
        
        # LOG DE RESUMEN DEL ANÁLISIS
        self.logger.info(f"📊 Resumen del análisis de columnas:")
        self.logger.info(f"  - Columnas encontradas: {columnas_encontradas}/{total_columnas}")
        self.logger.info(f"  - Columnas faltantes: {len(columnas_faltantes)}")
        self.logger.info(f"  - Estadísticas generadas: {len(estadisticas_todas)}")
        
        if columnas_faltantes:
            self.logger.warning(f"  - Lista de columnas faltantes: {columnas_faltantes}")
        
        # VALIDACIÓN FINAL DEL RESULTADO
        if not estadisticas_todas:
            self.logger.error("❌ No se generaron estadísticas para ninguna columna")
        
        return estadisticas_todas

    def _convertir_estadisticas_formato_largo(self, estadisticas_columnas: Dict[str, Dict[str, Any]]) -> List[Dict[str, Any]]:
        """
        Convierte estadísticas de columnas a formato largo para análisis detallado.
        
        El formato largo estructura cada métrica como una observación individual,
        facilitando análisis exploratorios y visualizaciones dinámicas.
        
        Args:
            estadisticas_columnas (Dict[str, Dict[str, Any]]): Estadísticas agrupadas por columna
            
        Returns:
            List[Dict[str, Any]]: Lista de registros en formato largo
            
        Raises:
            TypeError: Si los datos de entrada no tienen el tipo esperado
            ValueError: Si los datos de entrada están malformados
        """
        self.logger.debug("Iniciando conversión a formato largo")
        
        # VALIDACIÓN ROBUSTA DE ENTRADA
        if not isinstance(estadisticas_columnas, dict):
            self.logger.error(f"Tipo de entrada inválido: {type(estadisticas_columnas)}")
            return []
        
        if not estadisticas_columnas:
            self.logger.warning("Diccionario de estadísticas vacío")
            return []
        
        registros_formato_largo = []
        columnas_procesadas = 0
        errores_procesamiento = 0
        
        try:
            # PROCESAR CADA COLUMNA CON MANEJO ROBUSTO DE ERRORES
            for nombre_columna, estadisticas in estadisticas_columnas.items():
                try:
                    if not isinstance(estadisticas, dict):
                        self.logger.warning(f"Estadísticas inválidas para columna {nombre_columna}")
                        errores_procesamiento += 1
                        continue
                    
                    # EXTRAER MÉTRICAS BÁSICAS CON VALORES POR DEFECTO
                    tipo_columna = estadisticas.get('tipo_columna', 'desconocido')
                    
                    # MÉTRICAS BÁSICAS GARANTIZADAS
                    metricas_seguras = {
                        'total_registros': estadisticas.get('total_registros', 0),
                        'valores_unicos': estadisticas.get('valores_unicos', 0),
                        'valores_nulos': estadisticas.get('valores_nulos', 0),
                        'porcentaje_completitud': estadisticas.get('porcentaje_completitud', 0.0)
                    }
                    
                    # CONVERTIR MÉTRICAS BÁSICAS A FORMATO LARGO
                    for metrica, valor in metricas_seguras.items():
                        if valor is not None:  # VALIDACIÓN ADICIONAL
                            registros_formato_largo.append({
                                'columna': nombre_columna,
                                'metrica': metrica,
                                'valor': valor,
                                'tipo_columna': tipo_columna,
                                'categoria_metrica': 'basica'
                            })
                    
                    # PROCESAR MÉTRICAS ESPECÍFICAS CON PROTECCIÓN
                    try:
                        if tipo_columna == 'numerica':
                            self._procesar_metricas_numericas(nombre_columna, estadisticas, registros_formato_largo)
                        elif tipo_columna == 'porcentaje':
                            self._procesar_metricas_porcentaje(nombre_columna, estadisticas, registros_formato_largo)
                        elif tipo_columna == 'mixta':
                            self._procesar_metricas_mixtas(nombre_columna, estadisticas, registros_formato_largo)
                    except Exception as e:
                        self.logger.warning(f"Error procesando métricas específicas para {nombre_columna}: {e}")
                        errores_procesamiento += 1
                        continue
                    
                    # PROCESAR MÉTRICAS DE CALIDAD (APLICABLES A TODOS LOS TIPOS)
                    try:
                        self._procesar_metricas_calidad(nombre_columna, estadisticas, registros_formato_largo)
                    except Exception as e:
                        self.logger.warning(f"Error procesando métricas de calidad para {nombre_columna}: {e}")
                    
                    # PROCESAR CONTEO DE ANOMALÍAS
                    try:
                        if 'anomalias' in estadisticas:
                            registros_formato_largo.append({
                                'columna': nombre_columna,
                                'metrica': 'total_anomalias',
                                'valor': len(estadisticas['anomalias']) if isinstance(estadisticas['anomalias'], list) else 0,
                                'tipo_columna': tipo_columna,
                                'categoria_metrica': 'anomalias'
                            })
                    except Exception as e:
                        self.logger.warning(f"Error procesando anomalías para {nombre_columna}: {e}")
                    
                    columnas_procesadas += 1
                    
                except Exception as e:
                    self.logger.warning(f"Error crítico procesando columna {nombre_columna}: {e}")
                    errores_procesamiento += 1
                    continue
                    
        except Exception as e:
            self.logger.error(f"Error crítico en conversión a formato largo: {e}")
            return []
        
        # REGISTRO DE RESULTADOS
        self.logger.info(f"✓ Conversión a formato largo completada:")
        self.logger.info(f"  - Columnas procesadas: {columnas_procesadas}")
        self.logger.info(f"  - Errores de procesamiento: {errores_procesamiento}")
        self.logger.info(f"  - Registros generados: {len(registros_formato_largo)}")
        
        return registros_formato_largo

    def _procesar_metricas_numericas(self, nombre_columna: str, estadisticas: Dict[str, Any], registros: List[Dict[str, Any]]):
        """
        Procesa métricas específicas de columnas numéricas para formato largo.
        
        Args:
            nombre_columna (str): Nombre de la columna
            estadisticas (Dict[str, Any]): Estadísticas de la columna
            registros (List[Dict[str, Any]]): Lista de registros donde agregar métricas
        """
        tipo_columna = estadisticas.get('tipo_columna', 'numerica')
        
        # MÉTRICAS ESPECÍFICAS NUMÉRICAS
        metricas_numericas = {
            'valores_numericos': estadisticas.get('valores_numericos', 0),
            'valores_no_numericos': estadisticas.get('valores_no_numericos', 0),
            'cantidad_outliers': estadisticas.get('cantidad_outliers', 0)
        }
        
        for metrica, valor in metricas_numericas.items():
            if valor is not None:
                registros.append({
                    'columna': nombre_columna,
                    'metrica': metrica,
                    'valor': valor,
                    'tipo_columna': tipo_columna,
                    'categoria_metrica': 'numerica_especifica'
                })
        
        # ESTADÍSTICAS DESCRIPTIVAS
        if 'estadisticas_descriptivas' in estadisticas and estadisticas['estadisticas_descriptivas']:
            for metrica, valor in estadisticas['estadisticas_descriptivas'].items():
                if valor is not None:
                    registros.append({
                        'columna': nombre_columna,
                        'metrica': f"descriptiva_{metrica}",
                        'valor': valor,
                        'tipo_columna': tipo_columna,
                        'categoria_metrica': 'descriptiva'
                    })

    def _procesar_metricas_porcentaje(self, nombre_columna: str, estadisticas: Dict[str, Any], registros: List[Dict[str, Any]]):
        """
        Procesa métricas específicas de columnas de porcentaje para formato largo.
        
        Args:
            nombre_columna (str): Nombre de la columna
            estadisticas (Dict[str, Any]): Estadísticas de la columna
            registros (List[Dict[str, Any]]): Lista de registros donde agregar métricas
        """
        tipo_columna = estadisticas.get('tipo_columna', 'porcentaje')
        
        # MÉTRICAS ESPECÍFICAS DE PORCENTAJE
        metricas_porcentaje = {
            'valores_con_simbolo_pct': estadisticas.get('valores_con_simbolo_pct', 0),
            'valores_decimales': estadisticas.get('valores_decimales', 0),
            'valores_invalidos': estadisticas.get('valores_invalidos', 0)
        }
        
        for metrica, valor in metricas_porcentaje.items():
            if valor is not None:
                registros.append({
                    'columna': nombre_columna,
                    'metrica': metrica,
                    'valor': valor,
                    'tipo_columna': tipo_columna,
                    'categoria_metrica': 'porcentaje_especifica'
                })
        
        # RANGO DE VALORES
        if 'rango_valores' in estadisticas and estadisticas['rango_valores']:
            for metrica, valor in estadisticas['rango_valores'].items():
                if valor is not None:
                    registros.append({
                        'columna': nombre_columna,
                        'metrica': f"rango_{metrica}",
                        'valor': valor,
                        'tipo_columna': tipo_columna,
                        'categoria_metrica': 'rango_porcentaje'
                    })

    def _procesar_metricas_mixtas(self, nombre_columna: str, estadisticas: Dict[str, Any], registros: List[Dict[str, Any]]):
        """
        Procesa métricas específicas de columnas mixtas para formato largo.
        
        Args:
            nombre_columna (str): Nombre de la columna
            estadisticas (Dict[str, Any]): Estadísticas de la columna
            registros (List[Dict[str, Any]]): Lista de registros donde agregar métricas
        """
        tipo_columna = estadisticas.get('tipo_columna', 'mixta')
        
        # ESTADÍSTICAS DE LONGITUDES
        if 'longitudes_promedio' in estadisticas and estadisticas['longitudes_promedio']:
            for metrica, valor in estadisticas['longitudes_promedio'].items():
                if valor is not None:
                    registros.append({
                        'columna': nombre_columna,
                        'metrica': f"longitud_{metrica}",
                        'valor': valor,
                        'tipo_columna': tipo_columna,
                        'categoria_metrica': 'longitudes'
                    })
        
        # CARACTERES ESPECIALES
        if 'caracteres_especiales' in estadisticas and estadisticas['caracteres_especiales']:
            cantidad_tipos = estadisticas['caracteres_especiales'].get('cantidad_tipos', 0)
            registros.append({
                'columna': nombre_columna,
                'metrica': 'tipos_caracteres_especiales',
                'valor': cantidad_tipos,
                'tipo_columna': tipo_columna,
                'categoria_metrica': 'caracteres_especiales'
            })

    def _procesar_metricas_calidad(self, nombre_columna: str, estadisticas: Dict[str, Any], registros: List[Dict[str, Any]]):
        """
        Procesa métricas de calidad de datos para formato largo.
        
        Args:
            nombre_columna (str): Nombre de la columna
            estadisticas (Dict[str, Any]): Estadísticas de la columna
            registros (List[Dict[str, Any]]): Lista de registros donde agregar métricas
        """
        tipo_columna = estadisticas.get('tipo_columna', 'desconocido')
        
        # MÉTRICAS DE CALIDAD
        if 'metricas_calidad' in estadisticas and estadisticas['metricas_calidad']:
            metricas_calidad = {
                'registros_validos': estadisticas['metricas_calidad'].get('registros_validos', 0),
                'registros_invalidos': estadisticas['metricas_calidad'].get('registros_invalidos', 0),
                'porcentaje_validez': estadisticas['metricas_calidad'].get('porcentaje_validez', 0),
                'diversidad_valores': estadisticas['metricas_calidad'].get('diversidad_valores', 0)
            }
            
            for metrica, valor in metricas_calidad.items():
                if valor is not None:
                    registros.append({
                        'columna': nombre_columna,
                        'metrica': f"calidad_{metrica}",
                        'valor': valor,
                        'tipo_columna': tipo_columna,
                        'categoria_metrica': 'calidad'
                    })

    def generar_reporte_excel(self, reporte_datos: Dict[str, Any], ruta_salida: Optional[Path] = None) -> Path:
        """
        Genera reporte comprehensivo en formato Excel con métricas avanzadas y validación robusta.
        
        Crea un archivo Excel multi-hoja con todos los resultados del análisis,
        incluyendo resúmenes ejecutivos, validaciones detalladas y estadísticas.
        
        Args:
            reporte_datos (Dict[str, Any]): Datos del reporte a exportar
            ruta_salida (Optional[Path]): Ruta de destino del archivo
            
        Returns:
            Path: Ruta del archivo Excel generado
        """
        inicio_tiempo = time.time()
        self.logger.info("\n📋 GENERANDO REPORTE EXCEL ROBUSTO")
        
        if ruta_salida is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            ruta_salida = self.carpeta_trabajo / f"Reporte_Analisis_Laboratorio_{timestamp}.xlsx"
        
        self._medir_uso_memoria("antes_reporte_excel")
        
        try:
            with pd.ExcelWriter(ruta_salida, engine='xlsxwriter') as writer:
                
                # Hoja 1: Resumen Ejecutivo
                self.logger.debug("Creando hoja: Resumen_Ejecutivo")
                try:
                    df_resumen = pd.DataFrame([reporte_datos['resumen_procesamiento']])
                    df_resumen.to_excel(writer, sheet_name='Resumen_Ejecutivo', index=False)
                except Exception as e:
                    self.logger.error(f"Error creando Resumen_Ejecutivo: {e}")
                    df_error = pd.DataFrame([{'error': f'Error en resumen: {str(e)}'}])
                    df_error.to_excel(writer, sheet_name='Resumen_Ejecutivo', index=False)
                
                # Hoja 2: Métricas de Rendimiento
                self.logger.debug("Creando hoja: Metricas_Rendimiento")
                try:
                    df_rendimiento = pd.DataFrame([reporte_datos['metricas_rendimiento']['tiempos_por_fase']])
                    df_rendimiento.to_excel(writer, sheet_name='Metricas_Rendimiento', index=False)
                except Exception as e:
                    self.logger.error(f"Error creando Metricas_Rendimiento: {e}")
                    df_error = pd.DataFrame([{'error': f'Error en métricas: {str(e)}'}])
                    df_error.to_excel(writer, sheet_name='Metricas_Rendimiento', index=False)
                
                # Hoja 3: Detalle de Validación
                self.logger.debug("Creando hoja: Validacion_Archivos")
                try:
                    df_validacion = pd.DataFrame(reporte_datos['detalle_validacion'])
                    df_validacion.to_excel(writer, sheet_name='Validacion_Archivos', index=False)
                except Exception as e:
                    self.logger.error(f"Error creando Validacion_Archivos: {e}")
                    df_error = pd.DataFrame([{'error': f'Error en validación: {str(e)}'}])
                    df_error.to_excel(writer, sheet_name='Validacion_Archivos', index=False)
                
                # Hoja 4: Estadísticas por Columna (Formato Largo) - VERSIÓN ROBUSTA
                self.logger.debug("Creando hoja: Estadisticas_Columnas")
                try:
                    # VALIDAR DATOS DE ENTRADA
                    if not reporte_datos.get('estadisticas_por_columna'):
                        self.logger.warning("No hay estadísticas de columnas disponibles")
                        estadisticas_formato_largo = []
                    else:
                        estadisticas_formato_largo = self._convertir_estadisticas_formato_largo(
                            reporte_datos['estadisticas_por_columna']
                        )
                    
                    # VALIDAR RESULTADO DE CONVERSIÓN
                    if estadisticas_formato_largo:
                        try:
                            df_estadisticas = pd.DataFrame(estadisticas_formato_largo)
                            
                            # VALIDAR DATAFRAME RESULTANTE
                            if df_estadisticas.empty:
                                self.logger.warning("DataFrame de estadísticas está vacío")
                                df_vacio = pd.DataFrame([{'mensaje': 'DataFrame de estadísticas vacío'}])
                                df_vacio.to_excel(writer, sheet_name='Estadisticas_Columnas', index=False)
                            else:
                                # ORDENAR PARA FACILITAR ANÁLISIS
                                if 'columna' in df_estadisticas.columns and 'metrica' in df_estadisticas.columns:
                                    df_estadisticas = df_estadisticas.sort_values(['columna', 'categoria_metrica', 'metrica'])
                                
                                df_estadisticas.to_excel(writer, sheet_name='Estadisticas_Columnas', index=False)
                                self.logger.info(f"✓ Hoja Estadisticas_Columnas creada con {len(df_estadisticas)} registros")
                                
                        except Exception as e:
                            self.logger.error(f"Error creando DataFrame de estadísticas: {e}")
                            # CREAR HOJA CON MENSAJE DE ERROR
                            df_error = pd.DataFrame([{'error': f'Error procesando estadísticas: {str(e)}'}])
                            df_error.to_excel(writer, sheet_name='Estadisticas_Columnas', index=False)
                    else:
                        self.logger.warning("No se generaron estadísticas en formato largo")
                        # CREAR HOJA VACÍA CON MENSAJE INFORMATIVO
                        df_vacio = pd.DataFrame([{'mensaje': 'No hay estadísticas disponibles para mostrar'}])
                        df_vacio.to_excel(writer, sheet_name='Estadisticas_Columnas', index=False)
                        
                except Exception as e:
                    self.logger.error(f"Error crítico procesando hoja Estadisticas_Columnas: {e}")
                    # GARANTIZAR QUE LA HOJA SE CREE AUNQUE SEA CON ERROR
                    df_error_critico = pd.DataFrame([{'error_critico': f'Fallo en procesamiento: {str(e)}'}])
                    df_error_critico.to_excel(writer, sheet_name='Estadisticas_Columnas', index=False)
                
                # Hoja 5: Datos Consolidados (muestra)
                self.logger.debug("Creando hoja: Datos_Muestra")
                try:
                    if self.datos_consolidados is not None and not self.datos_consolidados.is_empty():
                        df_muestra = self.datos_consolidados.head(1000).to_pandas()  # Primeros 1000 registros
                        df_muestra.to_excel(writer, sheet_name='Datos_Muestra', index=False)
                    else:
                        df_sin_datos = pd.DataFrame([{'mensaje': 'No hay datos consolidados disponibles'}])
                        df_sin_datos.to_excel(writer, sheet_name='Datos_Muestra', index=False)
                except Exception as e:
                    self.logger.error(f"Error creando Datos_Muestra: {e}")
                    df_error = pd.DataFrame([{'error': f'Error en datos muestra: {str(e)}'}])
                    df_error.to_excel(writer, sheet_name='Datos_Muestra', index=False)
                
                # Hoja 6: Frecuencias y Patrones
                self.logger.debug("Creando hoja: Frecuencias_Valores")
                try:
                    self._agregar_hoja_frecuencias(writer, reporte_datos.get('estadisticas_por_columna', {}))
                except Exception as e:
                    self.logger.error(f"Error creando Frecuencias_Valores: {e}")
                    df_error = pd.DataFrame([{'error': f'Error en frecuencias: {str(e)}'}])
                    df_error.to_excel(writer, sheet_name='Frecuencias_Valores', index=False)
                
                # Hoja 7: Métricas de Calidad
                self.logger.debug("Creando hoja: Metricas_Calidad")
                try:
                    df_calidad = pd.DataFrame([reporte_datos.get('metricas_calidad_datos', {})])
                    df_calidad.to_excel(writer, sheet_name='Metricas_Calidad', index=False)
                except Exception as e:
                    self.logger.error(f"Error creando Metricas_Calidad: {e}")
                    df_error = pd.DataFrame([{'error': f'Error en métricas calidad: {str(e)}'}])
                    df_error.to_excel(writer, sheet_name='Metricas_Calidad', index=False)
                
                # Hoja 8: Información de Trazabilidad
                self.logger.debug("Creando hoja: Trazabilidad")
                try:
                    df_trazabilidad = pd.DataFrame([reporte_datos.get('informacion_trazabilidad', {})])
                    df_trazabilidad.to_excel(writer, sheet_name='Trazabilidad', index=False)
                except Exception as e:
                    self.logger.error(f"Error creando Trazabilidad: {e}")
                    df_error = pd.DataFrame([{'error': f'Error en trazabilidad: {str(e)}'}])
                    df_error.to_excel(writer, sheet_name='Trazabilidad', index=False)
        
            tiempo_generacion = round(time.time() - inicio_tiempo, 2)
            self._medir_uso_memoria("despues_reporte_excel")
            
            self.logger.info(f"✓ Reporte Excel generado exitosamente en {tiempo_generacion}s")
            self.logger.info(f"📄 Archivo: {ruta_salida}")
            self.logger.info(f"📊 Hojas creadas: 8")
            
            return ruta_salida
            
        except Exception as e:
            self.logger.error(f"✗ Error crítico generando reporte Excel: {str(e)}")
            raise

    def _aplanar_estadisticas(self, stats_dict: Dict[str, Any]) -> Dict[str, Any]:
        """
        Aplana diccionario anidado de estadísticas para exportación Excel.
        
        Args:
            stats_dict (Dict[str, Any]): Diccionario de estadísticas
            
        Returns:
            Dict[str, Any]: Diccionario aplanado
        """
        resultado = {}
        
        for clave, valor in stats_dict.items():
            if isinstance(valor, dict):
                for sub_clave, sub_valor in valor.items():
                    resultado[f"{clave}_{sub_clave}"] = str(sub_valor) if not isinstance(sub_valor, (int, float)) else sub_valor
            elif isinstance(valor, list):
                resultado[clave] = str(valor)
            else:
                resultado[clave] = valor
        
        return resultado

    def _agregar_hoja_frecuencias(self, writer, estadisticas_columnas: Dict[str, Dict[str, Any]]):
        """
        Agrega hoja especializada con análisis de frecuencias y patrones.
        
        Args:
            writer: ExcelWriter object
            estadisticas_columnas: Estadísticas de todas las columnas
        """
        datos_frecuencias = []
        
        for columna, stats in estadisticas_columnas.items():
            for valor, frecuencia in stats.get('frecuencias_valores', {}).items():
                datos_frecuencias.append({
                    'columna': columna,
                    'valor': str(valor),
                    'frecuencia': frecuencia,
                    'tipo_columna': stats.get('tipo_columna', 'desconocido')
                })
        
        if datos_frecuencias:
            df_frecuencias = pd.DataFrame(datos_frecuencias)
            df_frecuencias.to_excel(writer, sheet_name='Frecuencias_Valores', index=False)
        else:
            df_sin_frecuencias = pd.DataFrame([{'mensaje': 'No hay datos de frecuencias disponibles'}])
            df_sin_frecuencias.to_excel(writer, sheet_name='Frecuencias_Valores', index=False)

def main():
    """
    Función principal para ejecutar el análisis integral con logging avanzado.
    
    Orquesta todo el proceso desde la selección de carpeta hasta
    la generación del reporte final con métricas completas de rendimiento.
    """
    try:
        # Inicializar analizador con nivel de log configurable
        nivel_log = "INFO"  # Cambiar a "DEBUG" para mayor detalle
        analizador = AnalizadorLaboratorioLacteo(nivel_log=nivel_log)
        
        # Seleccionar carpeta de trabajo
        carpeta = analizador.seleccionar_carpeta()
        if not carpeta:
            print("Análisis cancelado: No se seleccionó carpeta")
            analizador.logger.info("Análisis cancelado por el usuario")
            return
        
        print(f"Iniciando análisis de archivos en: {carpeta}")
        
        # Procesar todos los archivos
        reporte_completo = analizador.procesar_todos_archivos()
        
        # Mostrar resumen en consola
        resumen = reporte_completo['resumen_procesamiento']
        rendimiento = reporte_completo['metricas_rendimiento']
        
        print("\n" + "="*80)
        print("RESUMEN DE ANÁLISIS")
        print("="*80)
        print(f"Total archivos encontrados: {resumen['total_archivos_encontrados']}")
        print(f"Archivos con hoja correcta: {resumen['archivos_con_hoja_correcta']}")
        print(f"Archivos válidos completos: {resumen['archivos_validos_completos']}")
        print(f"Total registros consolidados: {resumen['total_registros_consolidados']:,}")
        print(f"Tiempo total de procesamiento: {resumen['tiempo_procesamiento_total_segundos']:.2f}s")
        print(f"Velocidad de procesamiento: {resumen['velocidad_procesamiento_registros_por_segundo']:,.2f} registros/seg")
        
        # Mostrar métricas de rendimiento
        print(f"\nIncrementó uso de memoria: {rendimiento['incremento_memoria_mb']:+.2f} MB")
        print(f"Archivo de log generado: {reporte_completo['informacion_trazabilidad']['archivo_log_generado']}")
        
        # Generar reporte Excel
        archivo_reporte = analizador.generar_reporte_excel(reporte_completo)
        print(f"\nReporte Excel generado: {archivo_reporte}")
        
        # Mostrar estadísticas destacadas
        print("\n" + "="*80)
        print("ESTADÍSTICAS DESTACADAS")
        print("="*80)
        
        for columna, stats in reporte_completo['estadisticas_por_columna'].items():
            print(f"\n{columna}:")
            print(f"  - Registros totales: {stats['total_registros']:,}")
            print(f"  - Valores únicos: {stats['valores_unicos']:,}")
            print(f"  - Completitud: {stats['porcentaje_completitud']:.1f}%")
            
            # Mostrar información específica según tipo
            if 'metricas_calidad' in stats:
                validez = stats['metricas_calidad'].get('porcentaje_validez', 0)
                print(f"  - Validez de datos: {validez:.1f}%")
            
            if stats.get('anomalias'):
                print(f"  - Anomalías detectadas: {len(stats['anomalias'])}")
        
        print(f"\nAnálisis completado exitosamente.")
        print(f"Consulte {archivo_reporte} para detalles completos.")
        print(f"Log detallado disponible en: {analizador.archivo_log_actual}")
        
        # Forzar flush final del log
        for handler in analizador.logger.handlers:
            if hasattr(handler, 'flush'):
                handler.flush()
        
    except Exception as e:
        print(f"Error durante el análisis: {str(e)}")
        if 'analizador' in locals():
            analizador.logger.error(f"Error crítico en ejecución principal: {str(e)}")
        raise

if __name__ == "__main__":
    main()