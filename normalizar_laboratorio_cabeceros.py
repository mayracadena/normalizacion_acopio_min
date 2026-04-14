"""
SISTEMA DE NORMALIZACIÓN DE ARCHIVOS DE LABORATORIO - VERSIÓN 3.3
Autor: Sistema de Optimización Técnica
Fecha: 2026-02-04

MEJORAS V3.3:
- Manejo de NITs igual que en liquidación: floats directos sin conversión a string
- Detección de tipo de valor (isinstance) antes de limpiar caracteres
- Manejo de valores especiales en columnas numéricas: '$', 'N/A', 'NA' → 0
- Previene error: "Invalid value '8600915365.0' for dtype 'str'" en columnas NIT

MEJORAS V3.2.1 (HOTFIX):
- Conversión selectiva de columnas de fecha a string (no todas las columnas)
- Manejo seguro de valores float en conversión a string (1094243152.0 -> "1094243152")
- Previene error: "Invalid value 'X' for dtype 'str'" con valores float

MEJORAS V3.2:
- Manejo robusto de Timestamps de pandas (fechas ya reconocidas por pandas)
- Patrones de fecha con texto en español: "15 de septiembre de 2025", "15-Sep-2025"
- Try-catch específico para errores de conversión int64/dtype
- Logging mejorado con detalles de errores de conversión
- Detección proactiva de columnas con valores mixtos (fechas y números)

MEJORAS V3.1:
- Validación de calidad de datos: detecta archivos con datos inútiles (N/A, 0, vacíos)
- Verificación de porcentaje mínimo de datos válidos en columnas críticas
- Detección de archivos sin datos numéricos reales en columnas de análisis
- Clasificación más estricta para archivos "no compatibles"
"""

import os
import glob
import logging
import pandas as pd
import numpy as np
import unicodedata
import re
import shutil
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Dict, Tuple, Optional
import threading
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
import traceback
from openpyxl import load_workbook
from fuzzywuzzy import fuzz

# ============================================================================
# CONFIGURACIÓN DEL SISTEMA
# ============================================================================

class ConfiguracionPreprocesamiento:
    MAX_WORKERS: int = 8
    HOJA_OBJETIVO: str = "REG. ANALISIS LAB"
    FECHA_ACTUAL = datetime.now()
    EXCEL_ROW_LIMIT: int = 1048000
    FUZZY_THRESHOLD: int = 80
    INCONSISTENCY_THRESHOLD: float = 0.9
    
    # Umbrales de calidad de datos (NUEVO)
    UMBRAL_DATOS_VALIDOS: float = 0.1  # Al menos 10% de filas con datos válidos
    
    # Nombres de subcarpetas
    CARPETA_NO_COMPATIBLES: str = "Archivos NO compatibles"
    CARPETA_INCONSISTENCIAS: str = "Inconsistencias"
    CARPETA_PROCESAMIENTO: str = "Procesamiento"
    
    # Archivos de configuración
    CONFIG_DIR: str = "config"
    MAPEO_CABECEROS_FILE: str = "cabeceros_mapeo.xlsx"
    VALIDACIONES_FILE: str = "validaciones_rangos.xlsx"
    EXCEPCIONES_FECHAS_FILE: str = "NORMALIZACION FECHA DE LIQUIDACION.xlsx"
    HOJA_EXCEPCIONES_FECHAS: str = "normalizacion_fecha"
    
    # Columnas obligatorias críticas
    COLUMNAS_CRITICAS = [
        "COMPROBANTE DE PAGO",
        "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
        "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
        "FECHA DE LIQUIDACIÓN"
    ]
    
    # Columnas de fechas a normalizar
    COLUMNAS_FECHAS = [
        "FECHA DE LIQUIDACIÓN",
        "FECHA DE TOMA DE LAS MUESTRAS",
        "FECHA DEL ANÁLISIS DE CALIDAD COMPOSICIONAL E HIGIÉNICA"
    ]
    
    # Columnas numéricas
    COLUMNAS_NUMERICAS = [
        "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
        "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
        "RESULTADOS ANÁLISIS DE CALIDAD PROTEÍNA (%)",
        "RESULTADOS ANÁLISIS DE CALIDAD GRASA (%)",
        "RESULTADOS ANÁLISIS DE CALIDAD SÓLIDOS TOTALES (%)",
        "RESULTADOS ANÁLISIS UFC/ML X 1000",
        "RECUENTO DE RCS/ML X 1000"
    ]
    
    # Columnas que son NITs/CÉDULAs
    COLUMNAS_NIT_CEDULA = [
        "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
        "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
    ]
    
    # Columnas de análisis (deben tener valores reales, no N/A ni 0)
    COLUMNAS_ANALISIS = [
        "RESULTADOS ANÁLISIS DE CALIDAD PROTEÍNA (%)",
        "RESULTADOS ANÁLISIS DE CALIDAD GRASA (%)",
        "RESULTADOS ANÁLISIS DE CALIDAD SÓLIDOS TOTALES (%)",
        "RESULTADOS ANÁLISIS UFC/ML X 1000",
        "RECUENTO DE RCS/ML X 1000"
    ]

# ============================================================================
# GESTOR DE LOGS (sin cambios)
# ============================================================================

class GestorLogs:
    def __init__(self, nombre_carpeta: str, carpeta_salida: str = ""):
        self.logs_procesamiento = []
        self.logs_errores = []
        self.filas_eliminadas = []
        self.estadisticas = {
            'archivos_procesados': 0,
            'archivos_con_errores': 0,
            'archivos_no_compatibles': 0,
            'archivos_inconsistencias': 0,
            'archivos_sin_datos_validos': 0,  # NUEVO
            'errores_encabezados': 0,
            'errores_columnas_numericas': 0,
            'errores_fechas': 0,
            'filas_eliminadas_vacias': 0,
            'filas_eliminadas_obligatorias': 0,
            'columnas_faltantes': 0,
            'columnas_sobrantes': 0,
            'errores_validacion': 0,
            'normalizaciones_fechas': 0,
            'normalizaciones_cabeceros': 0,
            'conversiones_numericas': 0,
            'errores_conversion_numerica': 0,
            'tiempo_inicio': datetime.now(),
            'tiempo_fin': None
        }

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nombre_log = f"logs_preprocesamiento_{nombre_carpeta}_{timestamp}.log"
        if carpeta_salida:
            self.archivo_log = os.path.join(carpeta_salida, nombre_log)
        else:
            self.archivo_log = nombre_log
        self.logger = self._configurar_logging()

    def _configurar_logging(self) -> logging.Logger:
        logger = logging.getLogger(self.__class__.__name__)
        logger.setLevel(logging.DEBUG)
        
        fh = logging.FileHandler(self.archivo_log, encoding='utf-8')
        fh.setLevel(logging.DEBUG)
        
        ch = logging.StreamHandler()
        ch.setLevel(logging.INFO)
        
        formatter = logging.Formatter('%(asctime)s - %(levelname)s - [%(funcName)s] - %(message)s')
        fh.setFormatter(formatter)
        ch.setFormatter(formatter)
        
        logger.addHandler(fh)
        logger.addHandler(ch)
        
        return logger

    def registrar_evento(self, tipo: str, archivo: str, mensaje: str, severidad: str = "INFO", detalles: str = None):
        evento = {
            'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            'tipo': tipo,
            'archivo': archivo,
            'mensaje': mensaje,
            'severidad': severidad,
            'detalles': detalles or ""
        }
        self.logs_procesamiento.append(evento)
        
        if severidad in ['ERROR', 'CRITICAL']:
            self.logs_errores.append(evento)
        
        log_msg = f"{tipo} - {archivo}: {mensaje}"
        if severidad == "INFO":
            self.logger.info(log_msg)
        elif severidad == "WARNING":
            self.logger.warning(log_msg)
        elif severidad == "ERROR":
            self.logger.error(log_msg)
        elif severidad == "CRITICAL":
            self.logger.critical(log_msg)

    def registrar_fila_eliminada(self, archivo: str, fila_idx: int, razon: str, detalles: str = ""):
        self.filas_eliminadas.append({
            'archivo': archivo,
            'fila': fila_idx,
            'razon': razon,
            'detalles': detalles
        })

    def incrementar_contador(self, clave: str, cantidad: int = 1):
        if clave in self.estadisticas:
            self.estadisticas[clave] += cantidad

    def finalizar_procesamiento(self):
        self.estadisticas['tiempo_fin'] = datetime.now()
        duracion = self.estadisticas['tiempo_fin'] - self.estadisticas['tiempo_inicio']
        self.estadisticas['duracion_total'] = str(duracion)
        self.registrar_evento(
            "RESUMEN",
            "SISTEMA",
            f"Procesamiento finalizado. Duración: {duracion}",
            "INFO"
        )

# ============================================================================
# NORMALIZADOR DE FECHAS AVANZADO V3.0 (sin cambios significativos)
# ============================================================================

class NormalizadorFechasAvanzado:
    """Normalizador de fechas con patrones múltiples y Excel de excepciones"""
    
    def __init__(self, excel_excepciones: Optional[str], hoja_excepciones: str, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.excepciones = self._cargar_excepciones(excel_excepciones, hoja_excepciones)
        self.stats = {'total': 0, 'normalizadas': 0, 'errores': 0}
        self.FECHA_MIN = datetime(2012, 1, 1)
        self.FECHA_MAX = datetime.now()
        
        gestor_logs.logger.info(f"Normalizador de fechas inicializado con {len(self.excepciones)} excepciones")

    def _cargar_excepciones(self, excel_path: Optional[str], hoja: str) -> Dict[str, str]:
        """Carga excepciones desde Excel"""
        if not excel_path or not os.path.exists(excel_path):
            self.gestor_logs.registrar_evento(
                "ADVERTENCIA_CONFIG",
                "SISTEMA",
                f"Excel de excepciones no encontrado: {excel_path}",
                "WARNING"
            )
            return {}
        
        try:
            df = pd.read_excel(excel_path, sheet_name=hoja)
            columna_error = 'Error Encontrado'
            columna_normalizado = 'Valor Normalizado (DD/MM/YYYY)'
            
            if columna_error not in df.columns or columna_normalizado not in df.columns:
                self.gestor_logs.registrar_evento(
                    "ERROR_EXCEL_EXCEPCIONES",
                    "SISTEMA",
                    f"El Excel no tiene las columnas requeridas en hoja '{hoja}'",
                    "ERROR"
                )
                return {}
            
            excepciones = {}
            for _, row in df.iterrows():
                error = str(row[columna_error]).strip()
                normalizado = str(row[columna_normalizado]).strip()
                
                if self._validar_formato_ddmmyyyy(normalizado):
                    excepciones[error] = normalizado
            
            self.gestor_logs.logger.info(f"Cargadas {len(excepciones)} excepciones de fechas desde Excel")
            return excepciones
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_EXCEPCIONES",
                "SISTEMA",
                f"Error al cargar Excel de excepciones: {e}",
                "ERROR"
            )
            return {}

    def _validar_formato_ddmmyyyy(self, fecha_str: str) -> bool:
        """Valida formato DD/MM/YYYY"""
        try:
            datetime.strptime(fecha_str, '%d/%m/%Y')
            return True
        except:
            return False

    def _patron_aaaa_mm_dd(self, valor: str) -> Optional[str]:
        """
        Convierte formato AAAA/MM/DD o AAAA-MM-DD a DD/MM/YYYY
        Soporta:
        - 2024/10/15 → 15/10/2024
        - 2024-10-15 → 15/10/2024
        - 2024/10/15 14:30:00 → 15/10/2024 (ignora hora)
        - 2024-10-15T14:30:00 → 15/10/2024 (formato ISO completo)
        """
        # Patrón 1: AAAA/MM/DD o AAAA-MM-DD con posible hora
        # Ejemplos: "2024/10/15", "2024-10-15", "2024/10/15 14:30:00"
        patron1 = r'^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$'
        match = re.match(patron1, valor.strip())
        
        if match:
            anio = match.group(1)
            mes = match.group(2).zfill(2)
            dia = match.group(3).zfill(2)
            
            resultado = f"{dia}/{mes}/{anio}"
            
            # Validar que la fecha sea válida
            try:
                datetime.strptime(resultado, '%d/%m/%Y')
                return resultado
            except:
                return None
        
        # Patrón 2: Formato ISO 8601 con T
        # Ejemplo: "2024-10-15T14:30:00"
        patron2 = r'^(\d{4})-(\d{2})-(\d{2})T\d{2}:\d{2}:\d{2}'
        match2 = re.match(patron2, valor.strip())
        
        if match2:
            anio = match2.group(1)
            mes = match2.group(2)
            dia = match2.group(3)
            
            resultado = f"{dia}/{mes}/{anio}"
            
            try:
                datetime.strptime(resultado, '%d/%m/%Y')
                return resultado
            except:
                return None
        
        return None

    def _es_fecha_valida(self, dia: int, mes: int, anio: int) -> bool:
        """Verifica si una fecha es válida"""
        try:
            datetime(anio, mes, dia)
            return True
        except:
            return False

    def normalizar(self, valor: any, archivo: str = "", fila: int = 0, columna: str = "") -> Dict[str, any]:
        """Normaliza una fecha usando excepciones y patrones"""
        self.stats['total'] += 1

        if pd.isna(valor) or valor == '' or valor is None:
            return {
                'normalizado': '',
                'metodo': 'Valor vacío',
                'patron': 'nulo',
                'valido': False
            }

        # NUEVO: Manejar Timestamps de pandas (fechas ya reconocidas por pandas)
        if isinstance(valor, pd.Timestamp):
            try:
                fecha_obj = valor.to_pydatetime()
                if self.FECHA_MIN <= fecha_obj <= self.FECHA_MAX:
                    resultado = fecha_obj.strftime('%d/%m/%Y')
                    self.stats['normalizadas'] += 1
                    self.gestor_logs.incrementar_contador('normalizaciones_fechas')
                    return {
                        'normalizado': resultado,
                        'metodo': 'Timestamp de pandas',
                        'patron': 'timestamp_pandas',
                        'valido': True
                    }
                else:
                    # Timestamp fuera de rango, pero aún lo convertimos
                    resultado = fecha_obj.strftime('%d/%m/%Y')
                    return {
                        'normalizado': resultado,
                        'metodo': 'Timestamp de pandas (fuera de rango)',
                        'patron': 'timestamp_pandas',
                        'valido': False
                    }
            except Exception as e:
                self.gestor_logs.registrar_evento(
                    "ERROR_TIMESTAMP_PANDAS",
                    archivo,
                    f"Error convirtiendo Timestamp en fila {fila+2}, columna {columna}: {str(e)}",
                    "WARNING"
                )

        valor_str = str(valor).strip()
        
        # 1. Verificar en excepciones Excel (prioridad máxima)
        if valor_str in self.excepciones:
            resultado = self.excepciones[valor_str]
            self.stats['normalizadas'] += 1
            self.gestor_logs.incrementar_contador('normalizaciones_fechas')
            
            return {
                'normalizado': resultado,
                'metodo': 'Excepción Excel',
                'patron': 'excepcion_excel',
                'valido': self._validar_fecha_contra_politicas(resultado)
            }
        
        # 2. Aplicar patrones automáticos
        patrones = [
            ('serial_excel', 'Serial de Excel', self._patron_serial_excel),
            ('aaaa_mm_dd', 'Formato AAAA/MM/DD o AAAA-MM-DD', self._patron_aaaa_mm_dd),
            ('fecha_texto_es', 'Fecha con texto en español', self._patron_fecha_texto_espanol),  # NUEVO
            ('fecha_mes_abreviado', 'Fecha con mes abreviado', self._patron_mes_abreviado),  # NUEVO
            ('dd_mm_aa_especial', 'Formato DD_ X _ MM X_ AA_XXXX', self._patron_dd_mm_aa_especial),
            ('dd_mm_aa', 'Formato DD XX MM YY AA YYYY', self._patron_dd_mm_aa),
            ('rango_espacios', 'Rango con espacios', self._patron_rango_espacios),
            ('rango_guion', 'Rango con guión', self._patron_rango_guion),
            ('rango_A', 'Rango con "A"', self._patron_rango_a),
            ('rango_AL', 'Rango con "AL"', self._patron_rango_al),
            ('rango_y', 'Rango con "y"', self._patron_rango_y),
            ('hora', 'Fecha con hora', self._patron_hora),
            ('parentesis', 'Paréntesis', self._patron_parentesis),
            ('formato_us', 'Formato US', self._patron_formato_us),
            ('iso8601', 'Formato ISO 8601', self._patron_iso8601),
            ('formato_estandar', 'Formato estándar', self._patron_formato_estandar),
        ]
        
        for nombre_patron, descripcion, funcion_patron in patrones:
            resultado = funcion_patron(valor_str)
            if resultado:
                self.stats['normalizadas'] += 1
                self.gestor_logs.incrementar_contador('normalizaciones_fechas')
                
                return {
                    'normalizado': resultado,
                    'metodo': descripcion,
                    'patron': nombre_patron,
                    'valido': self._validar_fecha_contra_politicas(resultado)
                }
        
        # No se pudo normalizar
        self.stats['errores'] += 1
        return {
            'normalizado': valor_str,
            'metodo': 'Sin cambios - no se pudo normalizar',
            'patron': 'error',
            'valido': False
        }

    def _patron_serial_excel(self, valor: str) -> Optional[str]:
        """Convierte serial de Excel a fecha"""
        try:
            if valor.isdigit():
                serial = int(valor)
                if 1 <= serial <= 73050:
                    fecha_base = datetime(1899, 12, 30)
                    fecha_calculada = fecha_base + timedelta(days=serial)
                    return fecha_calculada.strftime('%d/%m/%Y')
        except:
            pass
        return None

    def _patron_dd_mm_aa(self, valor: str) -> Optional[str]:
        """Convierte formato 'DD XX MM YY AA YYYY' a DD/MM/YYYY"""
        match = re.search(r'DD\s+(\d{1,2})\s+MM\s+(\d{1,2})\s+AA\s+(\d{4})', valor, re.IGNORECASE)
        if match:
            dia = match.group(1).zfill(2)
            mes = match.group(2).zfill(2)
            anio = match.group(3)
            resultado = f"{dia}/{mes}/{anio}"
            
            try:
                datetime.strptime(resultado, '%d/%m/%Y')
                return resultado
            except:
                return None
        return None
    
    def _patron_aaaa_mm_dd(self, valor: str) -> Optional[str]:
        """
        Convierte formato AAAA/MM/DD o AAAA-MM-DD a DD/MM/YYYY
        Soporta:
        - 2024/10/15 → 15/10/2024
        - 2024-10-15 → 15/10/2024
        - 2024/10/15 14:30:00 → 15/10/2024 (ignora hora)
        - 2024-10-15T14:30:00 → 15/10/2024 (formato ISO completo)
        - 2024/1/5 → 05/01/2024 (con dígitos simples)
        """
        # Patrón 1: AAAA/MM/DD o AAAA-MM-DD con posible hora
        # Ejemplos: "2024/10/15", "2024-10-15", "2024/10/15 14:30:00"
        patron1 = r'^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$'
        match = re.match(patron1, valor.strip())
        
        if match:
            anio = match.group(1)
            mes = match.group(2).zfill(2)
            dia = match.group(3).zfill(2)
            
            resultado = f"{dia}/{mes}/{anio}"
            
            # Validar que la fecha sea válida
            try:
                fecha_obj = datetime.strptime(resultado, '%d/%m/%Y')
                # Verificar que esté en rango permitido (2012-actual)
                if self.FECHA_MIN <= fecha_obj <= self.FECHA_MAX:
                    return resultado
            except:
                return None
        
        # Patrón 2: Formato ISO 8601 con T
        # Ejemplo: "2024-10-15T14:30:00"
        patron2 = r'^(\d{4})-(\d{2})-(\d{2})T\d{2}:\d{2}:\d{2}'
        match2 = re.match(patron2, valor.strip())
        
        if match2:
            anio = match2.group(1)
            mes = match2.group(2)
            dia = match2.group(3)
            
            resultado = f"{dia}/{mes}/{anio}"
            
            try:
                fecha_obj = datetime.strptime(resultado, '%d/%m/%Y')
                if self.FECHA_MIN <= fecha_obj <= self.FECHA_MAX:
                    return resultado
            except:
                return None
        
        return None    
    
    def _patron_dd_mm_aa_especial(self, valor: str) -> Optional[str]:
        """
        Convierte formato 'DD_ X _ MM X_ AA_XXXX' a DD/MM/YYYY
        
        Ejemplos:
        - DD_ 18 _ MM 12_ AA_2023 → 18/12/2023
        - DD_05_MM 3_AA_2024 → 05/03/2024
        - DD_ 1 _ MM 1_ AA_2025 → 01/01/2025
        
        Soporta variaciones con/sin espacios y diferentes separadores
        """
        # Patrón flexible que captura el formato con variaciones de espacios
        # DD seguido de _ y/o espacios, luego dígitos, etc.
        patron = r'DD[_\s]*(\d{1,2})[_\s]*MM[_\s]*(\d{1,2})[_\s]*AA[_\s]*(\d{4})'
        
        match = re.search(patron, valor, re.IGNORECASE)
        
        if match:
            dia = match.group(1).zfill(2)   # Agregar cero a la izquierda si es necesario
            mes = match.group(2).zfill(2)   # Agregar cero a la izquierda si es necesario
            anio = match.group(3)
            
            resultado = f"{dia}/{mes}/{anio}"
            
            # Validar que la fecha sea válida
            try:
                fecha_obj = datetime.strptime(resultado, '%d/%m/%Y')
                # Verificar que esté en el rango permitido
                if self.FECHA_MIN <= fecha_obj <= self.FECHA_MAX:
                    return resultado
            except:
                return None
        
        return None

    def _patron_fecha_texto_espanol(self, valor: str) -> Optional[str]:
        """
        Convierte fechas en formato texto español a DD/MM/YYYY

        Ejemplos:
        - "15 de septiembre de 2025" → 15/09/2025
        - "1 de enero de 2024" → 01/01/2024
        - "31 de diciembre del 2023" → 31/12/2023
        """
        meses_es = {
            'enero': '01', 'febrero': '02', 'marzo': '03', 'abril': '04',
            'mayo': '05', 'junio': '06', 'julio': '07', 'agosto': '08',
            'septiembre': '09', 'octubre': '10', 'noviembre': '11', 'diciembre': '12'
        }

        # Patrón: "15 de septiembre de 2025" o "15 de septiembre del 2025"
        patron = r'(\d{1,2})\s+de\s+(\w+)\s+de[l]?\s+(\d{4})'
        match = re.search(patron, valor.lower())

        if match:
            dia = match.group(1).zfill(2)
            mes_texto = match.group(2)
            anio = match.group(3)

            if mes_texto in meses_es:
                mes = meses_es[mes_texto]
                resultado = f"{dia}/{mes}/{anio}"

                try:
                    fecha_obj = datetime.strptime(resultado, '%d/%m/%Y')
                    if self.FECHA_MIN <= fecha_obj <= self.FECHA_MAX:
                        return resultado
                except:
                    return None

        return None

    def _patron_mes_abreviado(self, valor: str) -> Optional[str]:
        """
        Convierte fechas con mes abreviado a DD/MM/YYYY

        Ejemplos:
        - "15-Sep-2025" → 15/09/2025
        - "15/Sep/2025" → 15/09/2025
        - "15 Sep 2025" → 15/09/2025
        - "15-Ene-2024" → 15/01/2024
        """
        meses_abrev = {
            'ene': '01', 'feb': '02', 'mar': '03', 'abr': '04',
            'may': '05', 'jun': '06', 'jul': '07', 'ago': '08',
            'sep': '09', 'oct': '10', 'nov': '11', 'dic': '12',
            'jan': '01', 'feb': '02', 'mar': '03', 'apr': '04',
            'may': '05', 'jun': '06', 'jul': '07', 'aug': '08',
            'sep': '09', 'oct': '10', 'nov': '11', 'dec': '12'
        }

        # Patrón: "15-Sep-2025" o "15/Sep/2025" o "15 Sep 2025"
        patron = r'(\d{1,2})[\s/-]([a-zA-Z]{3})[\s/-](\d{4})'
        match = re.search(patron, valor)

        if match:
            dia = match.group(1).zfill(2)
            mes_texto = match.group(2).lower()
            anio = match.group(3)

            if mes_texto in meses_abrev:
                mes = meses_abrev[mes_texto]
                resultado = f"{dia}/{mes}/{anio}"

                try:
                    fecha_obj = datetime.strptime(resultado, '%d/%m/%Y')
                    if self.FECHA_MIN <= fecha_obj <= self.FECHA_MAX:
                        return resultado
                except:
                    return None

        return None

    def _extraer_fechas_de_rango(self, valor: str) -> List[str]:
        """Extrae todas las fechas de un rango y retorna la última válida"""
        patron_fecha = r'\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4}'
        fechas_encontradas = re.findall(patron_fecha, valor)
        
        fechas_normalizadas = []
        for fecha in fechas_encontradas:
            fecha_norm = self._normalizar_ddmmyyyy_flexible(fecha)
            if fecha_norm:
                try:
                    partes = fecha_norm.split('/')
                    if len(partes) == 3:
                        dia, mes, anio = int(partes[0]), int(partes[1]), int(partes[2])
                        if self._es_fecha_valida(dia, mes, anio):
                            fechas_normalizadas.append(fecha_norm)
                except:
                    pass
        
        return fechas_normalizadas[-1] if fechas_normalizadas else None

    def _patron_rango_espacios(self, valor: str) -> Optional[str]:
        """Extrae fecha final de rango separado por espacios"""
        match = re.search(r'(\d{1,2}/\d{1,2}/\d{2,4})\s+(\d{1,2}/\d{1,2}/\d{2,4})$', valor)
        if match:
            return self._extraer_fechas_de_rango(valor)
        return None

    def _patron_rango_guion(self, valor: str) -> Optional[str]:
        """Extrae fecha final de rango separado por guión"""
        match = re.search(r'(\d{1,2}/\d{1,2}/\d{2,4})\s*-\s*(\d{1,2}/\d{1,2}/\d{2,4})', valor)
        if match:
            return self._extraer_fechas_de_rango(valor)
        return None

    def _patron_rango_a(self, valor: str) -> Optional[str]:
        """Extrae fecha final de rango separado por A"""
        match = re.search(r'(\d{1,2}/\d{1,2}/\d{2,4})\s+[aA]\s+(\d{1,2}/\d{1,2}/\d{2,4})', valor, re.IGNORECASE)
        if match:
            return self._extraer_fechas_de_rango(valor)
        return None

    def _patron_rango_al(self, valor: str) -> Optional[str]:
        """Extrae fecha final de rango separado por AL"""
        match = re.search(r'(\d{1,2}/\d{1,2}/\d{2,4})\s+[aA][lL]\s+(\d{1,2}/\d{1,2}/\d{2,4})', valor, re.IGNORECASE)
        if match:
            return self._extraer_fechas_de_rango(valor)
        return None

    def _patron_rango_y(self, valor: str) -> Optional[str]:
        """Extrae fecha final de rango separado por y"""
        match = re.search(r'(\d{1,2}/\d{1,2}/\d{2,4})\s+y\s+(\d{1,2}/\d{1,2}/\d{2,4})', valor, re.IGNORECASE)
        if match:
            return self._extraer_fechas_de_rango(valor)
        return None

    def _patron_hora(self, valor: str) -> Optional[str]:
        """Extrae solo la fecha ignorando la hora"""
        match = re.match(r'(\d{1,2}/\d{1,2}/\d{2,4})\s+\d{1,2}:\d{2}', valor)
        if match:
            fecha = match.group(1)
            return self._normalizar_ddmmyyyy_flexible(fecha)
        return None

    def _patron_parentesis(self, valor: str) -> Optional[str]:
        """Extrae fecha dentro de paréntesis"""
        match = re.match(r'\((\d{1,2}/\d{1,2}/\d{2,4})\)', valor)
        if match:
            fecha = match.group(1)
            return self._normalizar_ddmmyyyy_flexible(fecha)
        return None

    def _patron_formato_us(self, valor: str) -> Optional[str]:
        """Detecta y convierte formato MM/DD/YYYY a DD/MM/YYYY"""
        match = re.match(r'(\d{1,2})/(\d{1,2})/(\d{4})$', valor)
        if match:
            parte1 = int(match.group(1))
            parte2 = int(match.group(2))
            anio = match.group(3)
            
            if parte1 <= 12 and parte2 > 12:
                mes = str(parte1).zfill(2)
                dia = str(parte2).zfill(2)
                return f"{dia}/{mes}/{anio}"
        return None

    def _patron_iso8601(self, valor: str) -> Optional[str]:
        """Convierte formato ISO 8601 (YYYY-MM-DD) a DD/MM/YYYY"""
        patterns = [
            r'(\d{4})-(\d{2})-(\d{2})',
            r'(\d{4})(\d{2})(\d{2})$'
        ]
        
        for pattern in patterns:
            match = re.match(pattern, valor)
            if match:
                anio = match.group(1)
                mes = match.group(2)
                dia = match.group(3)
                return f"{dia}/{mes}/{anio}"
        return None

    def _patron_formato_estandar(self, valor: str) -> Optional[str]:
        """Normaliza formatos estándar con diferentes separadores"""
        separadores = r'[/\-\\\.]'
        match = re.match(rf'^(\d{{1,2}}){separadores}(\d{{1,2}}){separadores}(\d{{2,4}})$', valor)
        
        if match:
            dia = match.group(1).zfill(2)
            mes = match.group(2).zfill(2)
            anio = match.group(3)
            
            if len(anio) == 2:
                anio_int = int(anio)
                anio = '20' + anio if anio_int <= 30 else '19' + anio
            
            resultado = f"{dia}/{mes}/{anio}"
            
            try:
                datetime.strptime(resultado, '%d/%m/%Y')
                return resultado
            except:
                return None
        return None

    def _normalizar_ddmmyyyy_flexible(self, fecha: str) -> str:
        """Normaliza formato DD/MM/YYYY asegurando ceros a la izquierda y años completos"""
        separadores = r'[/\-\\\.]'
        match = re.match(rf'^(\d{{1,2}}){separadores}(\d{{1,2}}){separadores}(\d{{2,4}})$', fecha)
        
        if match:
            dia = match.group(1).zfill(2)
            mes = match.group(2).zfill(2)
            anio = match.group(3)
            
            if len(anio) == 2:
                anio_int = int(anio)
                anio = '20' + anio if anio_int <= 30 else '19' + anio
            
            return f"{dia}/{mes}/{anio}"
        return fecha

    def _validar_fecha_contra_politicas(self, fecha_str: str) -> bool:
        """Valida que la fecha esté en el rango permitido (2012-actual)"""
        try:
            fecha = datetime.strptime(fecha_str, '%d/%m/%Y')
            return self.FECHA_MIN <= fecha <= self.FECHA_MAX
        except:
            return False

# ============================================================================
# VALIDADOR Y CONVERTIDOR NUMÉRICO (sin cambios)
# ============================================================================

class ValidadorNumerico:
    """Valida y convierte valores numéricos con limpieza de caracteres especiales"""
    
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.stats = {'total': 0, 'convertidos': 0, 'errores': 0}

    def limpiar_y_convertir(self, valor: any, es_nit_cedula: bool = False) -> Tuple[Optional[float], str]:
        """
        Intenta convertir un valor a numérico
        Retorna: (valor_numerico, tipo_error)
        """
        self.stats['total'] += 1
        
        if pd.isna(valor) or valor == '' or valor is None:
            return None, ""
        
        valor_str = str(valor).strip()
        
        if es_nit_cedula:
            valor_limpio = re.sub(r'[^\d]', '', valor_str)
            
            if valor_limpio:
                try:
                    valor_numerico = float(valor_limpio)
                    self.stats['convertidos'] += 1
                    self.gestor_logs.incrementar_contador('conversiones_numericas')
                    return valor_numerico, ""
                except:
                    self.stats['errores'] += 1
                    return None, "no_numerico"
            else:
                self.stats['errores'] += 1
                return None, "no_numerico"
        
        try:
            valor_numerico = float(valor_str)
            return valor_numerico, ""
        except:
            self.stats['errores'] += 1
            return None, "no_numerico"

# ============================================================================
# CARGADOR DE CONFIGURACIONES (sin cambios)
# ============================================================================

class CargadorConfiguraciones:
    """Carga y valida archivos de configuración"""
    
    def __init__(self, config_dir: str, gestor_logs: GestorLogs):
        self.config_dir = config_dir
        self.gestor_logs = gestor_logs
        self.mapeo_cabeceros = {}
        self.validaciones = {}
        self.excepciones_fechas_path = None

    def validar_existencia_config(self) -> Tuple[bool, List[str]]:
        """Valida que existan todos los archivos de configuración necesarios"""
        archivos_faltantes = []
        
        if not os.path.exists(self.config_dir):
            return False, [f"Carpeta '{self.config_dir}' no existe"]
        
        archivos_requeridos = [
            ConfiguracionPreprocesamiento.MAPEO_CABECEROS_FILE,
            ConfiguracionPreprocesamiento.VALIDACIONES_FILE,
            ConfiguracionPreprocesamiento.EXCEPCIONES_FECHAS_FILE
        ]
        
        for archivo in archivos_requeridos:
            path_completo = os.path.join(self.config_dir, archivo)
            if not os.path.exists(path_completo):
                archivos_faltantes.append(archivo)
        
        if archivos_faltantes:
            return False, archivos_faltantes
        
        return True, []

    def cargar_mapeo_cabeceros(self) -> bool:
        """Carga el mapeo de cabeceros desde Excel"""
        archivo_mapeo = os.path.join(self.config_dir, ConfiguracionPreprocesamiento.MAPEO_CABECEROS_FILE)
        
        try:
            df = pd.read_excel(archivo_mapeo, sheet_name='mapeo_cabeceros_laboratorio')
            
            if 'Nombre Original' not in df.columns or 'Cabecero Normalizado' not in df.columns:
                self.gestor_logs.registrar_evento(
                    "ERROR_CONFIG",
                    "MAPEO_CABECEROS",
                    "El archivo no tiene las columnas requeridas",
                    "ERROR"
                )
                return False
            
            for _, row in df.iterrows():
                original = str(row['Nombre Original']).strip()
                normalizado = str(row['Cabecero Normalizado']).strip()
                if original and normalizado:
                    self.mapeo_cabeceros[original.upper()] = normalizado
            
            self.gestor_logs.logger.info(f"Cargados {len(self.mapeo_cabeceros)} mapeos de cabeceros")
            return True
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_MAPEO",
                "SISTEMA",
                f"Error cargando mapeo: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            return False

    def cargar_validaciones(self) -> bool:
        """Carga las reglas de validación desde Excel"""
        archivo_validaciones = os.path.join(self.config_dir, ConfiguracionPreprocesamiento.VALIDACIONES_FILE)
        
        try:
            df = pd.read_excel(archivo_validaciones, sheet_name='laboratorio')
            
            columnas_requeridas = ['Columna', 'Valor_Minimo', 'Valor_Maximo', 'Permitir_Cero', 'Activa']
            if not all(col in df.columns for col in columnas_requeridas):
                self.gestor_logs.registrar_evento(
                    "ERROR_CONFIG",
                    "VALIDACIONES",
                    "El archivo no tiene las columnas requeridas",
                    "ERROR"
                )
                return False
            
            for _, row in df.iterrows():
                if str(row['Activa']).upper() == 'SI':
                    columna = str(row['Columna']).strip()
                    self.validaciones[columna] = {
                        'min': float(row['Valor_Minimo']),
                        'max': float(row['Valor_Maximo']),
                        'permitir_cero': str(row['Permitir_Cero']).upper() == 'SI'
                    }
            
            self.gestor_logs.logger.info(f"Cargadas {len(self.validaciones)} reglas de validación")
            return True
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_VALIDACIONES",
                "SISTEMA",
                f"Error cargando validaciones: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            return False

    def obtener_path_excepciones_fechas(self) -> str:
        """Retorna la ruta del archivo de excepciones de fechas"""
        return os.path.join(self.config_dir, ConfiguracionPreprocesamiento.EXCEPCIONES_FECHAS_FILE)

# ============================================================================
# NORMALIZADOR DE CABECEROS (sin cambios)
# ============================================================================

class NormalizadorCabeceros:
    """Normaliza cabeceros usando mapeo configurable y fuzzy matching"""
    
    def __init__(self, mapeo: Dict[str, str], gestor_logs: GestorLogs):
        self.mapeo = mapeo
        self.gestor_logs = gestor_logs
        self.fuzzy_threshold = ConfiguracionPreprocesamiento.FUZZY_THRESHOLD

    @staticmethod
    def eliminar_acentos(texto: str) -> str:
        """Elimina acentos de un texto"""
        if pd.isna(texto):
            return ""
        try:
            texto_nfd = unicodedata.normalize('NFD', str(texto))
            return re.sub(r'[\u0300-\u036f]', '', texto_nfd)
        except Exception:
            return str(texto)

    def normalizar_texto(self, texto: str) -> str:
        """Normaliza texto eliminando caracteres especiales y acentos"""
        if pd.isna(texto):
            return ""
        try:
            texto = str(texto).strip()
            texto = re.sub(r'[_\s]+', ' ', texto)
            texto = self.eliminar_acentos(texto)
            return texto.upper()
        except Exception:
            return str(texto).upper()

    def buscar_mejor_coincidencia(self, cabecero: str) -> Tuple[Optional[str], int, str]:
        """Busca la mejor coincidencia usando fuzzy matching"""
        cabecero_norm = self.normalizar_texto(cabecero)
        
        if cabecero_norm in self.mapeo:
            return self.mapeo[cabecero_norm], 100, "Coincidencia exacta"
        
        mejor_match = None
        mejor_score = 0
        
        for original, normalizado in self.mapeo.items():
            score = fuzz.ratio(cabecero_norm, original)
            if score > mejor_score:
                mejor_score = score
                mejor_match = normalizado
        
        if mejor_score >= self.fuzzy_threshold:
            return mejor_match, mejor_score, f"Coincidencia inteligente ({mejor_score}%)"
        
        return None, 0, "Sin coincidencia"

    def normalizar_cabeceros(self, cabeceros: List[str], archivo: str) -> Tuple[List[str], List[Dict]]:
        """Normaliza una lista de cabeceros"""
        cabeceros_normalizados = []
        errores = []
        
        for idx, cabecero in enumerate(cabeceros):
            normalizado, score, metodo = self.buscar_mejor_coincidencia(cabecero)
            
            if normalizado:
                cabeceros_normalizados.append(normalizado)
                
                if score < 100:
                    self.gestor_logs.registrar_evento(
                        "NORMALIZACION_CABECERO",
                        archivo,
                        f"Columna {idx+1}: '{cabecero}' → '{normalizado}' ({metodo})",
                        "INFO"
                    )
                    self.gestor_logs.incrementar_contador('normalizaciones_cabeceros')
            else:
                cabeceros_normalizados.append(cabecero)
                errores.append({
                    'archivo': archivo,
                    'columna_original': cabecero,
                    'posicion': idx + 1,
                    'error': 'No se encontró coincidencia en el mapeo'
                })
                self.gestor_logs.registrar_evento(
                    "ERROR_CABECERO",
                    archivo,
                    f"Columna {idx+1}: '{cabecero}' no tiene coincidencia",
                    "WARNING"
                )
        
        return cabeceros_normalizados, errores

# ============================================================================
# PROCESADOR DE ARCHIVOS (MEJORADO CON VALIDACIÓN DE CALIDAD)
# ============================================================================

class ProcesadorArchivos:
    def __init__(self, config: ConfiguracionPreprocesamiento, gestor_logs: GestorLogs, 
                 configuraciones: CargadorConfiguraciones):
        self.config = config
        self.gestor_logs = gestor_logs
        self.configuraciones = configuraciones
        
        self.normalizador_cabeceros = NormalizadorCabeceros(
            configuraciones.mapeo_cabeceros, 
            gestor_logs
        )
        self.normalizador_fechas = NormalizadorFechasAvanzado(
            configuraciones.obtener_path_excepciones_fechas(),
            config.HOJA_EXCEPCIONES_FECHAS,
            gestor_logs
        )
        self.validador_numerico = ValidadorNumerico(gestor_logs)

    def limpiar_columnas_sobrantes(self, data: pd.DataFrame, file_name: str) -> Tuple[pd.DataFrame, str]:
        """
        Elimina columnas no reconocidas (Unnamed, sin nombre) y columnas duplicadas.
        Mantiene únicamente la PRIMERA ocurrencia de cada nombre de columna.
        Retorna (data_limpio, mensaje_descriptivo).
        Si no hay nada que limpiar, el mensaje es vacío.
        """
        columnas_todas = data.columns.tolist()

        # 1. Identificar columnas no reconocidas
        columnas_no_reconocidas = []
        for c in columnas_todas:
            nombre = str(c).strip()
            if nombre == '' or nombre.lower().startswith('unnamed:') or c is None:
                columnas_no_reconocidas.append(c)

        # 2. Identificar columnas duplicadas (excluyendo las no reconocidas)
        vistas = set()
        columnas_duplicadas = []
        for c in columnas_todas:
            if c in columnas_no_reconocidas:
                continue
            if c in vistas:
                columnas_duplicadas.append(c)
            else:
                vistas.add(c)

        if not columnas_no_reconocidas and not columnas_duplicadas:
            return data, ""

        # 3. Construir mensaje descriptivo
        partes = []
        if columnas_no_reconocidas:
            nombres = ', '.join(str(c) for c in columnas_no_reconocidas)
            partes.append(f"{len(columnas_no_reconocidas)} columna(s) sin nombre reconocido ({nombres})")
        if columnas_duplicadas:
            unicas = list(dict.fromkeys(columnas_duplicadas))
            partes.append(f"{len(columnas_duplicadas)} columna(s) duplicada(s) ({', '.join(unicas)})")
        mensaje = "COLUMNAS EXTRAS ELIMINADAS — " + " | ".join(partes)

        # 4. Reconstruir DataFrame: primera aparición de cada columna, sin no-reconocidas
        indices_a_mantener = []
        vistas2 = set()
        for i, c in enumerate(columnas_todas):
            if str(c).strip() == '' or str(c).strip().lower().startswith('unnamed:'):
                continue  # eliminar no reconocidas
            if c not in vistas2:
                indices_a_mantener.append(i)
                vistas2.add(c)
            # else: omitir duplicada

        data = data.iloc[:, indices_a_mantener].copy()

        self.gestor_logs.registrar_evento(
            "COLUMNAS_EXTRA_ELIMINADAS",
            file_name,
            mensaje,
            "WARNING"
        )
        return data, mensaje

    def _es_valor_util(self, valor: any) -> bool:
        """
        Determina si un valor es útil (no es N/A, vacío, o cero en contextos inapropiados)
        """
        if pd.isna(valor) or valor == '' or valor is None:
            return False
        
        valor_str = str(valor).strip().upper()
        
        # Valores explícitamente inválidos
        valores_invalidos = ['N/A', 'NA', 'N / A', 'N /A', 'N/ A', 'NULL', 'NONE', '-']
        if valor_str in valores_invalidos:
            return False
        
        return True

    def convertir_columnas_fecha_a_string(self, data: pd.DataFrame, archivo: str) -> pd.DataFrame:
        """
        NUEVO V3.2.1: Convierte columnas de fecha a string de manera segura
        Maneja Timestamps, floats, y otros tipos que puedan existir
        """
        for columna in self.config.COLUMNAS_FECHAS:
            if columna not in data.columns:
                continue

            try:
                # Convertir cada valor de la columna a string de manera segura
                data[columna] = data[columna].apply(lambda x: self._valor_a_string_seguro(x))

                self.gestor_logs.registrar_evento(
                    "CONVERSION_FECHA_STRING",
                    archivo,
                    f"Columna '{columna}' convertida a string para procesamiento de fechas",
                    "DEBUG"
                )

            except Exception as e:
                self.gestor_logs.registrar_evento(
                    "ERROR_CONVERSION_STRING",
                    archivo,
                    f"Error convirtiendo columna '{columna}' a string: {str(e)}",
                    "WARNING",
                    traceback.format_exc()
                )

        return data

    def _valor_a_string_seguro(self, valor: any) -> str:
        """
        Convierte cualquier valor a string de manera segura
        Maneja: Timestamp, float, int, str, None, NaN
        """
        if pd.isna(valor) or valor is None:
            return ''

        if isinstance(valor, pd.Timestamp):
            # Timestamp de pandas -> string DD/MM/YYYY
            return valor.strftime('%d/%m/%Y')

        if isinstance(valor, (int, float)):
            # Números (incluidos seriales de Excel) -> string sin decimales innecesarios
            if isinstance(valor, float):
                # Si es un float entero (como 1094243152.0), quitar .0
                if valor == int(valor):
                    return str(int(valor))
            return str(valor)

        # Ya es string u otro tipo -> convertir normalmente
        return str(valor).strip()

    def detectar_columnas_mixtas(self, data: pd.DataFrame, archivo: str) -> List[Dict]:
        """
        NUEVO: Detecta columnas que contienen valores mixtos (fechas y números)
        Esto ayuda a identificar problemas de formato antes de procesar
        """
        columnas_problematicas = []

        for columna in data.columns:
            if columna not in self.config.COLUMNAS_FECHAS and columna not in self.config.COLUMNAS_NUMERICAS:
                continue

            tipos_encontrados = set()
            muestras = []

            for idx, valor in data[columna].items():
                if pd.isna(valor) or valor == '':
                    continue

                valor_str = str(valor).strip()

                # Detectar si parece fecha
                if re.search(r'\d{1,2}[/-]\d{1,2}[/-]\d{2,4}', valor_str):
                    tipos_encontrados.add('fecha')
                    if len(muestras) < 3:
                        muestras.append(('fecha', valor_str, idx+2))

                # Detectar si es solo numérico
                elif valor_str.replace('.', '').replace(',', '').replace('-', '').isdigit():
                    tipos_encontrados.add('numero')
                    if len(muestras) < 3:
                        muestras.append(('numero', valor_str, idx+2))

                # Detectar si es texto
                elif not valor_str.isdigit():
                    tipos_encontrados.add('texto')
                    if len(muestras) < 3:
                        muestras.append(('texto', valor_str, idx+2))

            # Si hay más de un tipo de dato en la columna, es problemática
            if len(tipos_encontrados) > 1:
                tipos_str = ', '.join(tipos_encontrados)
                muestras_str = ' | '.join([f"Fila {fila}: '{valor}' ({tipo})" for tipo, valor, fila in muestras])

                self.gestor_logs.registrar_evento(
                    "ADVERTENCIA_COLUMNA_MIXTA",
                    archivo,
                    f"Columna '{columna}' contiene valores mixtos: {tipos_str}. Muestras: {muestras_str}",
                    "WARNING"
                )

                columnas_problematicas.append({
                    'columna': columna,
                    'tipos': list(tipos_encontrados),
                    'muestras': muestras
                })

        return columnas_problematicas

    def validar_calidad_datos(self, data: pd.DataFrame, file_name: str) -> Tuple[bool, str]:
        """
        NUEVA FUNCIÓN: Valida que el archivo tenga datos útiles y de calidad
        Retorna: (es_valido, mensaje_error)
        """
        
        # 1. Verificar columnas críticas tienen suficientes valores válidos
        for columna in self.config.COLUMNAS_CRITICAS:
            if columna not in data.columns:
                continue
            
            valores_validos = 0
            for valor in data[columna]:
                if self._es_valor_util(valor):
                    valores_validos += 1
            
            porcentaje_valido = valores_validos / len(data) if len(data) > 0 else 0
            
            if porcentaje_valido < self.config.UMBRAL_DATOS_VALIDOS:
                mensaje = f"Columna crítica '{columna}' tiene solo {porcentaje_valido*100:.1f}% de valores válidos (mínimo requerido: {self.config.UMBRAL_DATOS_VALIDOS*100}%)"
                self.gestor_logs.registrar_evento(
                    "VALIDACION_CALIDAD",
                    file_name,
                    mensaje,
                    "WARNING"
                )
                return False, mensaje
        
        # 2. Verificar que haya datos numéricos reales en columnas de análisis
        filas_con_datos_analisis = 0
        
        for idx in data.index:
            tiene_datos_analisis = False
            
            for columna in self.config.COLUMNAS_ANALISIS:
                if columna not in data.columns:
                    continue
                
                valor = data.at[idx, columna]
                
                if not self._es_valor_util(valor):
                    continue
                
                try:
                    float(valor)  # basta con que sea numérico, incluido el cero
                    tiene_datos_analisis = True
                    break
                except:
                    continue
            
            if tiene_datos_analisis:
                filas_con_datos_analisis += 1
        
        porcentaje_con_analisis = filas_con_datos_analisis / len(data) if len(data) > 0 else 0
        
        if porcentaje_con_analisis < self.config.UMBRAL_DATOS_VALIDOS:
            mensaje = f"Solo {porcentaje_con_analisis*100:.1f}% de las filas tienen datos válidos de análisis (mínimo requerido: {self.config.UMBRAL_DATOS_VALIDOS*100}%)"
            self.gestor_logs.registrar_evento(
                "VALIDACION_CALIDAD",
                file_name,
                mensaje,
                "WARNING"
            )
            return False, mensaje
        
        # 3. Verificar NITs/Cédulas válidos
        for columna in self.config.COLUMNAS_NIT_CEDULA:
            if columna not in data.columns:
                continue
            
            valores_validos_nit = 0
            for valor in data[columna]:
                if not self._es_valor_util(valor):
                    continue
                
                # Intentar limpiar y convertir
                valor_limpio = re.sub(r'[^\d]', '', str(valor).strip())
                if valor_limpio and len(valor_limpio) >= 5:  # Al menos 5 dígitos para ser válido
                    valores_validos_nit += 1
            
            porcentaje_valido_nit = valores_validos_nit / len(data) if len(data) > 0 else 0
            
            if porcentaje_valido_nit < self.config.UMBRAL_DATOS_VALIDOS:
                mensaje = f"Columna '{columna}' tiene solo {porcentaje_valido_nit*100:.1f}% de valores válidos (mínimo requerido: {self.config.UMBRAL_DATOS_VALIDOS*100}%)"
                self.gestor_logs.registrar_evento(
                    "VALIDACION_CALIDAD",
                    file_name,
                    mensaje,
                    "WARNING"
                )
                return False, mensaje
        
        return True, ""

    def limpiar_filas(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[Dict]]:
        """Elimina filas vacías y con columnas obligatorias faltantes"""
        original_rows = len(data)
        
        data_clean = data.dropna(how='all').reset_index(drop=True)
        eliminated_vacias = original_rows - len(data_clean)
        
        if eliminated_vacias > 0:
            self.gestor_logs.incrementar_contador('filas_eliminadas_vacias', eliminated_vacias)
            for i in range(eliminated_vacias):
                self.gestor_logs.registrar_fila_eliminada(
                    archivo,
                    i + 2,
                    "Fila completamente vacía"
                )
        
        obligatorias_presentes = [col for col in self.config.COLUMNAS_CRITICAS if col in data_clean.columns]
        indices_a_eliminar = []
        
        if obligatorias_presentes:
            for idx in data_clean.index:
                row = data_clean.loc[idx]
                vacias = [col for col in obligatorias_presentes 
                         if pd.isna(row.get(col)) or str(row.get(col, '')).strip() == '']
                
                if len(vacias) == len(obligatorias_presentes):
                    indices_a_eliminar.append(idx)
                    self.gestor_logs.registrar_fila_eliminada(
                        archivo,
                        idx + 2,
                        "Todas las columnas obligatorias están vacías",
                        f"Columnas vacías: {', '.join(vacias)}"
                    )
            
            data_clean = data_clean.drop(indices_a_eliminar).reset_index(drop=True)
            self.gestor_logs.incrementar_contador('filas_eliminadas_obligatorias', len(indices_a_eliminar))
        
        total_eliminadas = eliminated_vacias + len(indices_a_eliminar)
        if total_eliminadas > 0:
            self.gestor_logs.registrar_evento(
                "LIMPIEZA_FILAS",
                archivo,
                f"Se eliminaron {total_eliminadas} filas",
                "INFO"
            )
        
        return data_clean, []

    def normalizar_fechas_columnas(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[Dict]]:
        """Normaliza todas las columnas de fecha del DataFrame"""
        errores_fechas = []

        for columna in self.config.COLUMNAS_FECHAS:
            if columna not in data.columns:
                continue

            for idx, valor in data[columna].items():
                if pd.isna(valor) or valor == '':
                    continue

                try:
                    # Intentar normalizar la fecha
                    resultado = self.normalizador_fechas.normalizar(valor, archivo, idx, columna)

                    if resultado['normalizado'] != str(valor):
                        data.at[idx, columna] = resultado['normalizado']

                    if not resultado['valido']:
                        error_msg = 'Fecha fuera de rango' if resultado['normalizado'] else 'No se pudo normalizar'

                        # Logging mejorado
                        self.gestor_logs.registrar_evento(
                            "ERROR_FECHA_NO_NORMALIZADA",
                            archivo,
                            f"Columna '{columna}', Fila {idx+2}: '{valor}' → '{resultado['normalizado']}' | Método: {resultado['metodo']} | Error: {error_msg}",
                            "WARNING"
                        )

                        errores_fechas.append({
                            'archivo': archivo,
                            'columna': columna,
                            'fila': idx + 2,
                            'valor_original': str(valor),
                            'valor_normalizado': resultado['normalizado'],
                            'metodo': resultado['metodo'],
                            'patron': resultado.get('patron', 'desconocido'),
                            'error': error_msg
                        })

                except Exception as e:
                    # Capturar errores inesperados durante normalización
                    error_tipo = type(e).__name__
                    self.gestor_logs.registrar_evento(
                        "ERROR_EXCEPCION_FECHA",
                        archivo,
                        f"Excepción al normalizar fecha en columna '{columna}', fila {idx+2}: {error_tipo} - {str(e)}",
                        "ERROR",
                        traceback.format_exc()
                    )

                    errores_fechas.append({
                        'archivo': archivo,
                        'columna': columna,
                        'fila': idx + 2,
                        'valor_original': str(valor),
                        'valor_normalizado': str(valor),
                        'metodo': 'Error de excepción',
                        'patron': 'error',
                        'error': f"{error_tipo}: {str(e)}"
                    })

        return data, errores_fechas

    def convertir_y_validar_numericas(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[Dict], List[Dict]]:
        """Convierte y valida todas las columnas numéricas"""
        errores_conversion = []
        errores_validacion = []

        for columna in self.config.COLUMNAS_NUMERICAS:
            if columna not in data.columns:
                continue

            es_nit_cedula = columna in self.config.COLUMNAS_NIT_CEDULA

            for idx, valor in data[columna].items():
                if pd.isna(valor) or valor == '':
                    continue

                valor_original = valor
                valor_convertido = None
                error_occurred = False

                try:
                    # MEJORADO V3.3: Manejo de NITs igual que en liquidación
                    # Maneja correctamente floats del Excel (8600915365.0) sin convertir a string primero
                    if es_nit_cedula:
                        # Si es string, limpiar caracteres no numéricos (guiones, puntos, espacios)
                        if isinstance(valor, str):
                            cleaned_value = re.sub(r'[^\d]', '', str(valor))
                            if cleaned_value:
                                valor_convertido = float(cleaned_value)
                                data.at[idx, columna] = valor_convertido
                            else:
                                error_occurred = True
                        else:
                            # Si es float/int directo del Excel, usar tal cual
                            # Ejemplo: 8600915365.0 → 8600915365.0 (sin pasar por string)
                            valor_convertido = float(valor)
                            data.at[idx, columna] = valor_convertido
                    else:
                        # Para otras columnas numéricas
                        if isinstance(valor, str):
                            cleaned_value = str(valor).strip()
                            # Valores especiales se convierten a 0
                            if cleaned_value in ['$', '-', '$-', '-$', '$ -', 'NO', ' $ -   ', 'N/A', 'NA']:
                                valor_convertido = 0
                                data.at[idx, columna] = valor_convertido
                            else:
                                valor_convertido = float(valor)
                                data.at[idx, columna] = valor_convertido
                        else:
                            valor_convertido = float(valor)
                            data.at[idx, columna] = valor_convertido

                except (ValueError, TypeError) as e:
                    error_occurred = True
                    # Logging mejorado
                    self.gestor_logs.registrar_evento(
                        "ERROR_CONVERSION_NUMERICA",
                        archivo,
                        f"Columna '{columna}', Fila {idx+2}: No se pudo convertir '{valor_original}' a numérico - {str(e)}",
                        "WARNING"
                    )

                except Exception as e:
                    # Capturar errores inesperados
                    error_occurred = True
                    error_tipo = type(e).__name__
                    self.gestor_logs.registrar_evento(
                        "ERROR_EXCEPCION_CONVERSION",
                        archivo,
                        f"Excepción al convertir valor en columna '{columna}', fila {idx+2}: {error_tipo} - {str(e)}",
                        "ERROR",
                        traceback.format_exc()
                    )

                # Si hubo error, registrarlo
                if error_occurred:
                    errores_conversion.append({
                        'archivo': archivo,
                        'columna': columna,
                        'fila': idx + 2,
                        'valor_original': str(valor_original),
                        'tipo_error': 'No numérico'
                    })
                    self.gestor_logs.incrementar_contador('errores_conversion_numerica')
                    continue

                # Validar rangos si corresponde
                if columna in self.configuraciones.validaciones and valor_convertido is not None:
                    reglas = self.configuraciones.validaciones[columna]

                    if valor_convertido == 0:
                        if not reglas['permitir_cero']:
                            errores_validacion.append({
                                'archivo': archivo,
                                'columna': columna,
                                'fila': idx + 2,
                                'valor': valor_convertido,
                                'tipo_error': 'Cero no permitido',
                                'error': 'El valor cero no está permitido'
                            })
                    else:
                        if not (reglas['min'] <= valor_convertido <= reglas['max']):
                            errores_validacion.append({
                                'archivo': archivo,
                                'columna': columna,
                                'fila': idx + 2,
                                'valor': valor_convertido,
                                'tipo_error': 'Fuera de rango',
                                'error': f"Valor fuera de rango: {reglas['min']} - {reglas['max']}"
                            })
        
        return data, errores_conversion, errores_validacion

    def calcular_porcentaje_inconsistencias(self, errores_validacion: List[Dict], total_filas: int) -> float:
        """Calcula el porcentaje de filas con inconsistencias"""
        if total_filas == 0:
            return 0.0
        
        filas_con_errores = set()
        for error in errores_validacion:
            filas_con_errores.add(error['fila'])
        
        return len(filas_con_errores) / total_filas

    def procesar_archivo(self, file_path: str) -> Dict:
        """Procesa un archivo Excel completo"""
        file_name = os.path.basename(file_path)
        resultado = {
            'file_name': file_name,
            'file_path': file_path,
            'procesado': False,
            'categoria': None,
            'error_encabezados': [],
            'error_conversion_numerica': [],
            'error_fechas': [],
            'error_validaciones': [],
            'filas_eliminadas': [],
            'cabeceros_originales': [],
            'cabeceros_normalizados': [],
            'total_filas': 0,
            'porcentaje_inconsistencias': 0.0,
            'error_general': None,
            'columnas_extra_eliminadas': None
        }
        
        try:
            file_extension = os.path.splitext(file_name)[1]
            if file_extension.lower() != ".xlsx":
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = f"Formato no compatible: {file_extension}"
                return resultado
            
            with pd.ExcelFile(file_path) as xls:
                if self.config.HOJA_OBJETIVO not in xls.sheet_names:
                    resultado['categoria'] = 'no_compatibles'
                    resultado['error_general'] = f"Hoja '{self.config.HOJA_OBJETIVO}' no encontrada"
                    return resultado

            # MEJORADO V3.2.1: Leer Excel sin forzar tipos globales
            # dtype=str causaba error con valores float existentes en Excel
            # En su lugar, convertiremos columnas específicas después
            data = pd.read_excel(
                file_path,
                sheet_name=self.config.HOJA_OBJETIVO,
                engine='openpyxl'
                # No usamos dtype=str para evitar: "Invalid value '1094243152.0' for dtype 'str'"
            )
            data = data.dropna(how='all').reset_index(drop=True)
            
            if len(data) == 0:
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = "Archivo sin datos válidos"
                return resultado
            
            resultado['total_filas'] = len(data)
            resultado['cabeceros_originales'] = data.columns.tolist()
            
            cabeceros_normalizados, errores_cabeceros = self.normalizador_cabeceros.normalizar_cabeceros(
                data.columns.tolist(),
                file_name
            )
            data.columns = cabeceros_normalizados
            resultado['cabeceros_normalizados'] = cabeceros_normalizados
            resultado['error_encabezados'] = errores_cabeceros

            # NUEVO V3.3: Eliminar columnas no reconocidas y duplicadas antes de cualquier conversión
            # Esto resuelve el error "truth value of a Series is ambiguous" causado por
            # archivos que traen dos bloques de datos pegados horizontalmente (columnas duplicadas)
            # o columnas extras sin nombre (Unnamed: X). Se eliminan silenciosamente y se registra
            # el aviso en el log para trazabilidad.
            data, msg_cols_extra = self.limpiar_columnas_sobrantes(data, file_name)
            if msg_cols_extra:
                resultado['columnas_extra_eliminadas'] = msg_cols_extra

            # NUEVO V3.2.1: Convertir columnas de fecha a string de manera segura
            # Esto previene errores de conversión con valores float/Timestamp
            data = self.convertir_columnas_fecha_a_string(data, file_name)

            # NUEVO: Detectar columnas con valores mixtos
            columnas_mixtas = self.detectar_columnas_mixtas(data, file_name)
            if columnas_mixtas:
                self.gestor_logs.registrar_evento(
                    "ADVERTENCIA_DATOS_MIXTOS",
                    file_name,
                    f"Se detectaron {len(columnas_mixtas)} columnas con valores mixtos que pueden causar errores de conversión",
                    "WARNING"
                )

            columnas_faltantes = [col for col in self.config.COLUMNAS_CRITICAS if col not in data.columns]
            if columnas_faltantes:
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = f"Faltan columnas críticas: {', '.join(columnas_faltantes)}"
                return resultado
            
            data, _ = self.limpiar_filas(data, file_name)
            
            if len(data) == 0:
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = "Todas las filas fueron eliminadas"
                return resultado
            
            # NUEVA VALIDACIÓN: Verificar calidad de datos
            es_valido, mensaje_error = self.validar_calidad_datos(data, file_name)
            if not es_valido:
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = f"Datos insuficientes o inválidos: {mensaje_error}"
                self.gestor_logs.incrementar_contador('archivos_sin_datos_validos')
                return resultado
            
            data, errores_fechas = self.normalizar_fechas_columnas(data, file_name)
            resultado['error_fechas'] = errores_fechas
            
            data, errores_conversion, errores_validacion = self.convertir_y_validar_numericas(data, file_name)
            resultado['error_conversion_numerica'] = errores_conversion
            resultado['error_validaciones'] = errores_validacion
            
            porcentaje = self.calcular_porcentaje_inconsistencias(errores_validacion, len(data))
            resultado['porcentaje_inconsistencias'] = porcentaje
            
            if porcentaje > self.config.INCONSISTENCY_THRESHOLD:
                resultado['categoria'] = 'inconsistencias'
            else:
                resultado['categoria'] = 'procesamiento'
            
            with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                data.to_excel(writer, sheet_name=self.config.HOJA_OBJETIVO, index=False)
            
            resultado['procesado'] = True
            self.gestor_logs.registrar_evento(
                "ARCHIVO_PROCESADO",
                file_name,
                f"Procesado exitosamente - Categoría: {resultado['categoria']}",
                "INFO"
            )
            
        except ValueError as e:
            # Capturar específicamente errores de conversión de tipo (int64, float, etc)
            error_msg = str(e)
            if 'dtype' in error_msg.lower() or 'int64' in error_msg.lower() or 'float64' in error_msg.lower():
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = f"Error de conversión de tipos: {error_msg}. Posiblemente hay valores de texto en columnas numéricas o fechas mal formateadas."
                self.gestor_logs.registrar_evento(
                    "ERROR_CONVERSION_TIPO",
                    file_name,
                    f"Error de conversión: {error_msg}",
                    "ERROR",
                    f"Detalles: Es posible que haya una columna con valores mixtos (fechas y números) o fechas en columnas numéricas.\n{traceback.format_exc()}"
                )
            else:
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = f"Error de valor: {error_msg}"
                self.gestor_logs.registrar_evento(
                    "ERROR_PROCESAMIENTO",
                    file_name,
                    f"Error: {error_msg}",
                    "ERROR",
                    traceback.format_exc()
                )

        except Exception as e:
            resultado['categoria'] = 'no_compatibles'
            resultado['error_general'] = f"Error crítico: {str(e)}"
            self.gestor_logs.registrar_evento(
                "ERROR_PROCESAMIENTO",
                file_name,
                f"Error: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )

        return resultado

# ============================================================================
# RESTO DEL CÓDIGO SIN CAMBIOS
# ============================================================================

class GestorArchivos:
    """Gestiona la organización de archivos en subcarpetas"""
    
    def __init__(self, directorio_base: str, gestor_logs: GestorLogs):
        self.directorio_base = directorio_base
        self.gestor_logs = gestor_logs
        self.config = ConfiguracionPreprocesamiento()
        self._crear_subcarpetas()

    def _crear_subcarpetas(self):
        carpetas = [
            self.config.CARPETA_NO_COMPATIBLES,
            self.config.CARPETA_INCONSISTENCIAS,
            self.config.CARPETA_PROCESAMIENTO
        ]
        
        for carpeta in carpetas:
            path = os.path.join(self.directorio_base, carpeta)
            if not os.path.exists(path):
                os.makedirs(path)

    def mover_archivo(self, file_path: str, categoria: str) -> bool:
        try:
            file_name = os.path.basename(file_path)
            
            if categoria == 'no_compatibles':
                destino = os.path.join(self.directorio_base, self.config.CARPETA_NO_COMPATIBLES, file_name)
            elif categoria == 'inconsistencias':
                destino = os.path.join(self.directorio_base, self.config.CARPETA_INCONSISTENCIAS, file_name)
            elif categoria == 'procesamiento':
                destino = os.path.join(self.directorio_base, self.config.CARPETA_PROCESAMIENTO, file_name)
            else:
                return False
            
            shutil.move(file_path, destino)
            
            self.gestor_logs.registrar_evento(
                "ARCHIVO_MOVIDO",
                file_name,
                f"Movido a: {categoria}",
                "INFO"
            )
            
            return True
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_MOVER_ARCHIVO",
                file_name,
                f"Error: {str(e)}",
                "ERROR"
            )
            return False

class GeneradorReportes:
    """Genera reportes de errores en Excel o CSV"""
    
    def __init__(self, directorio_base: str, nombre_carpeta: str, gestor_logs: GestorLogs):
        self.directorio_base = directorio_base
        self.nombre_carpeta = nombre_carpeta
        self.gestor_logs = gestor_logs
        self.config = ConfiguracionPreprocesamiento()
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.nombre_archivo = f"PREPROCESAMIENTO_ERRORES_LABORATORIO_{nombre_carpeta}_{timestamp}.xlsx"
        self.ruta_completa = os.path.join(directorio_base, self.nombre_archivo)

    def generar_reporte(self, resultados: List[Dict]):
        try:
            errores_cabeceros = []
            errores_conversion_numerica = []
            errores_fechas = []
            errores_validaciones = []
            filas_eliminadas = []
            resumen_archivos = []
            
            for resultado in resultados:
                file_name = resultado['file_name']
                
                resumen_archivos.append({
                    'Archivo': file_name,
                    'Categoría': self._traducir_categoria(resultado['categoria']),
                    'Total Filas': resultado['total_filas'],
                    '% Inconsistencias': f"{resultado['porcentaje_inconsistencias']*100:.2f}%",
                    'Errores Cabeceros': len(resultado['error_encabezados']),
                    'Errores Conversión Numérica': len(resultado['error_conversion_numerica']),
                    'Errores Fechas': len(resultado['error_fechas']),
                    'Errores Validación': len(resultado['error_validaciones']),
                    'Procesado': 'Sí' if resultado['procesado'] else 'No',
                    'Error General': resultado['error_general'] or 'Ninguno',
                    'Columnas Extra Eliminadas': resultado.get('columnas_extra_eliminadas') or 'Ninguna'
                })
                
                for error in resultado['error_encabezados']:
                    errores_cabeceros.append({
                        'Archivo': file_name,
                        'Columna Original': error['columna_original'],
                        'Posición': error['posicion'],
                        'Problema': error['error']
                    })
                
                for error in resultado['error_conversion_numerica']:
                    errores_conversion_numerica.append({
                        'Archivo': file_name,
                        'Columna': error['columna'],
                        'Fila': error['fila'],
                        'Valor Original': error['valor_original'],
                        'Tipo de Error': error['tipo_error']
                    })
                
                for error in resultado['error_fechas']:
                    errores_fechas.append({
                        'Archivo': file_name,
                        'Columna': error['columna'],
                        'Fila': error['fila'],
                        'Valor Original': error['valor_original'],
                        'Valor Normalizado': error['valor_normalizado'],
                        'Método Aplicado': error['metodo'],
                        'Problema': error['error']
                    })
                
                for error in resultado['error_validaciones']:
                    errores_validaciones.append({
                        'Archivo': file_name,
                        'Columna': error['columna'],
                        'Fila': error['fila'],
                        'Valor': error['valor'],
                        'Tipo de Error': error['tipo_error'],
                        'Problema': error['error']
                    })
            
            for fila_elim in self.gestor_logs.filas_eliminadas:
                filas_eliminadas.append({
                    'Archivo': fila_elim['archivo'],
                    'Fila': fila_elim['fila'],
                    'Razón': fila_elim['razon'],
                    'Detalles': fila_elim['detalles']
                })
            
            total_filas = sum([len(errores_cabeceros), len(errores_conversion_numerica), 
                              len(errores_fechas), len(errores_validaciones), len(filas_eliminadas)])
            
            if total_filas > self.config.EXCEL_ROW_LIMIT:
                self._generar_csv(resumen_archivos, errores_cabeceros, errores_conversion_numerica,
                                 errores_fechas, errores_validaciones, filas_eliminadas)
            else:
                self._generar_excel(resumen_archivos, errores_cabeceros, errores_conversion_numerica,
                                   errores_fechas, errores_validaciones, filas_eliminadas)
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_GENERAR_REPORTE",
                "SISTEMA",
                f"Error: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )

    def _generar_excel(self, resumen, cabeceros, conversion_numerica, fechas, validaciones, eliminadas):
        try:
            with pd.ExcelWriter(self.ruta_completa, engine="openpyxl") as writer:
                if resumen:
                    pd.DataFrame(resumen).to_excel(writer, sheet_name="RESUMEN", index=False)
                
                if cabeceros:
                    pd.DataFrame(cabeceros).to_excel(writer, sheet_name="ERRORES CABECEROS", index=False)
                
                if conversion_numerica:
                    pd.DataFrame(conversion_numerica).to_excel(writer, sheet_name="ERRORES CONVERSION NUMERICA", index=False)
                
                if fechas:
                    pd.DataFrame(fechas).to_excel(writer, sheet_name="ERRORES FECHAS", index=False)
                
                if validaciones:
                    pd.DataFrame(validaciones).to_excel(writer, sheet_name="ERRORES VALIDACION", index=False)
                
                if eliminadas:
                    pd.DataFrame(eliminadas).to_excel(writer, sheet_name="FILAS ELIMINADAS", index=False)
                
                stats_df = pd.DataFrame([self.gestor_logs.estadisticas])
                stats_df.to_excel(writer, sheet_name="ESTADISTICAS", index=False)
            
            self.gestor_logs.registrar_evento(
                "REPORTE_GENERADO",
                "SISTEMA",
                f"Reporte Excel generado: {self.nombre_archivo}",
                "INFO"
            )
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_EXCEL",
                "SISTEMA",
                f"Error: {str(e)}",
                "ERROR"
            )

    def _generar_csv(self, resumen, cabeceros, conversion_numerica, fechas, validaciones, eliminadas):
        base_name = self.nombre_archivo.replace('.xlsx', '')
        
        try:
            if resumen:
                pd.DataFrame(resumen).to_csv(f"{base_name}_RESUMEN.csv", index=False, encoding='utf-8-sig')
            
            if cabeceros:
                pd.DataFrame(cabeceros).to_csv(f"{base_name}_ERRORES_CABECEROS.csv", index=False, encoding='utf-8-sig')
            
            if conversion_numerica:
                pd.DataFrame(conversion_numerica).to_csv(f"{base_name}_ERRORES_CONVERSION_NUMERICA.csv", index=False, encoding='utf-8-sig')
            
            if fechas:
                pd.DataFrame(fechas).to_csv(f"{base_name}_ERRORES_FECHAS.csv", index=False, encoding='utf-8-sig')
            
            if validaciones:
                pd.DataFrame(validaciones).to_csv(f"{base_name}_ERRORES_VALIDACION.csv", index=False, encoding='utf-8-sig')
            
            if eliminadas:
                pd.DataFrame(eliminadas).to_csv(f"{base_name}_FILAS_ELIMINADAS.csv", index=False, encoding='utf-8-sig')
            
            self.gestor_logs.registrar_evento(
                "REPORTES_CSV_GENERADOS",
                "SISTEMA",
                "Reportes CSV generados",
                "WARNING"
            )
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CSV",
                "SISTEMA",
                f"Error: {str(e)}",
                "ERROR"
            )

    def _traducir_categoria(self, categoria: str) -> str:
        traducciones = {
            'no_compatibles': 'No Compatible',
            'inconsistencias': 'Con Inconsistencias',
            'procesamiento': 'Procesado Exitosamente'
        }
        return traducciones.get(categoria, categoria)

class InterfazUsuario:
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.root = tk.Tk()
        self.root.withdraw()
        self.cancel_event = threading.Event()

    def seleccionar_directorio(self, titulo: str) -> str:
        directorio = filedialog.askdirectory(title=titulo)
        if directorio:
            self.gestor_logs.registrar_evento(
                "SELECCION_DIRECTORIO",
                "INTERFAZ",
                f"Directorio: {directorio}",
                "INFO"
            )
        return directorio

    def mostrar_error_configuracion(self, archivos_faltantes: List[str]):
        mensaje = "⚠️ FALTAN ARCHIVOS DE CONFIGURACIÓN\n\n"
        mensaje += "No se encontraron:\n\n"
        for archivo in archivos_faltantes:
            mensaje += f"  • {archivo}\n"
        
        messagebox.showerror("Error de Configuración", mensaje)

    def mostrar_progreso(self, total_archivos: int):
        ventana = tk.Toplevel()
        ventana.title("Procesamiento de Archivos")
        ventana.geometry("600x250")
        ventana.resizable(False, False)
        ventana.protocol("WM_DELETE_WINDOW", lambda: None)
        
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (600 // 2)
        y = (ventana.winfo_screenheight() // 2) - (250 // 2)
        ventana.geometry(f"600x250+{x}+{y}")

        label = tk.Label(ventana, text="Procesando archivos...", font=('Arial', 12, 'bold'))
        label.pack(pady=10)

        barra = ttk.Progressbar(ventana, length=500, mode="determinate")
        barra.pack(pady=10)
        barra["maximum"] = total_archivos

        label_detalle = tk.Label(ventana, text="Preparando...", font=('Arial', 9))
        label_detalle.pack(pady=5)

        label_porcentaje = tk.Label(ventana, text="0%", font=('Arial', 10))
        label_porcentaje.pack(pady=5)

        log_frame = tk.Frame(ventana)
        log_frame.pack(pady=5, fill=tk.BOTH, expand=True)
        
        log_text = tk.Text(log_frame, height=6, width=70, font=('Courier', 8))
        log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=log_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        log_text['yscrollcommand'] = scrollbar.set
        log_text.config(state='disabled')

        btn_cancelar = ttk.Button(ventana, text="Cancelar", command=self.cancelar_procesamiento)
        btn_cancelar.pack(pady=5)

        ventana.update()
        return ventana, label, barra, label_detalle, log_text, label_porcentaje

    def actualizar_progreso(self, barra, label_detalle, log_text, label_porcentaje, ventana, 
                           actual: int, total: int, archivo_actual: str = "", log_msg: str = None):
        barra["value"] = actual
        porcentaje = (actual / total) * 100
        label_porcentaje.config(text=f"{porcentaje:.1f}%")
        
        if archivo_actual:
            label_detalle.config(text=f"[{actual}/{total}] {archivo_actual}")
        
        if log_msg:
            log_text.config(state='normal')
            log_text.insert(tk.END, f"{log_msg}\n")
            log_text.see(tk.END)
            log_text.config(state='disabled')
        
        ventana.update_idletasks()
        ventana.update()

    def cancelar_procesamiento(self):
        self.cancel_event.set()
        self.gestor_logs.registrar_evento(
            "CANCELACION_USUARIO",
            "INTERFAZ",
            "Usuario canceló",
            "WARNING"
        )

    def mostrar_mensaje_final(self, stats: Dict, nombre_reporte: str):
        mensaje = f"""✅ PROCESAMIENTO COMPLETADO

📊 RESUMEN:
• Archivos procesados: {stats['archivos_procesados']}
• Archivos con errores: {stats['archivos_con_errores']}
• Archivos no compatibles: {stats['archivos_no_compatibles']}
• Archivos sin datos válidos: {stats['archivos_sin_datos_validos']}
• Archivos con inconsistencias: {stats['archivos_inconsistencias']}

🔧 NORMALIZACIONES:
• Fechas normalizadas: {stats['normalizaciones_fechas']}
• Cabeceros normalizados: {stats['normalizaciones_cabeceros']}
• Conversiones numéricas: {stats['conversiones_numericas']}

⚠️ ERRORES:
• Errores de cabeceros: {stats['errores_encabezados']}
• Errores de conversión: {stats['errores_conversion_numerica']}
• Errores de fechas: {stats['errores_fechas']}
• Errores de validación: {stats['errores_validacion']}

🗑️ FILAS ELIMINADAS:
• Filas vacías: {stats['filas_eliminadas_vacias']}
• Filas sin datos obligatorios: {stats['filas_eliminadas_obligatorias']}

⏱️ Tiempo: {stats['duracion_total']}

📄 Reporte: {nombre_reporte}
"""
        messagebox.showinfo("Proceso Completado", mensaje)

class ProcesadorParalelo:
    def __init__(self, config: ConfiguracionPreprocesamiento, gestor_logs: GestorLogs, 
                 configuraciones: CargadorConfiguraciones):
        self.config = config
        self.gestor_logs = gestor_logs
        self.configuraciones = configuraciones

    def procesar_archivos(self, archivos: List[str], interfaz: InterfazUsuario, 
                         ventana_progreso) -> List[Dict]:
        resultados = []
        procesados = 0
        
        ventana, label, barra, label_detalle, log_text, label_porcentaje = ventana_progreso
        
        with ThreadPoolExecutor(max_workers=self.config.MAX_WORKERS) as executor:
            procesador = ProcesadorArchivos(self.config, self.gestor_logs, self.configuraciones)
            
            future_to_archivo = {
                executor.submit(procesador.procesar_archivo, archivo): archivo
                for archivo in archivos
            }
            
            for future in as_completed(future_to_archivo):
                if interfaz.cancel_event.is_set():
                    break
                
                archivo = future_to_archivo[future]
                nombre_archivo = os.path.basename(archivo)
                procesados += 1
                
                try:
                    resultado = future.result()
                    resultados.append(resultado)
                    
                    if resultado['categoria'] == 'no_compatibles':
                        self.gestor_logs.incrementar_contador('archivos_no_compatibles')
                    elif resultado['categoria'] == 'inconsistencias':
                        self.gestor_logs.incrementar_contador('archivos_inconsistencias')
                    
                    if resultado['procesado']:
                        self.gestor_logs.incrementar_contador('archivos_procesados')
                    
                    if resultado['error_encabezados']:
                        self.gestor_logs.incrementar_contador('errores_encabezados', len(resultado['error_encabezados']))
                    if resultado['error_conversion_numerica']:
                        self.gestor_logs.incrementar_contador('errores_conversion_numerica', len(resultado['error_conversion_numerica']))
                    if resultado['error_fechas']:
                        self.gestor_logs.incrementar_contador('errores_fechas', len(resultado['error_fechas']))
                    if resultado['error_validaciones']:
                        self.gestor_logs.incrementar_contador('errores_validacion', len(resultado['error_validaciones']))
                    
                    log_msg = f"✓ {nombre_archivo} → {resultado['categoria']}"
                    interfaz.actualizar_progreso(barra, label_detalle, log_text, label_porcentaje, 
                                                ventana, procesados, len(archivos), nombre_archivo, log_msg)
                    
                except Exception as e:
                    self.gestor_logs.registrar_evento(
                        "ERROR_PARALELO",
                        nombre_archivo,
                        f"Error: {str(e)}",
                        "ERROR"
                    )
                    log_msg = f"✗ {nombre_archivo} → ERROR"
                    interfaz.actualizar_progreso(barra, label_detalle, log_text, label_porcentaje,
                                                ventana, procesados, len(archivos), nombre_archivo, log_msg)
        
        return resultados

def main():
    try:
        root = tk.Tk()
        root.withdraw()
        
        directorio = filedialog.askdirectory(title="Seleccione carpeta con archivos")
        if not directorio:
            root.destroy()
            return
        
        nombre_carpeta = os.path.basename(directorio)
        
        gestor_logs = GestorLogs(nombre_carpeta, directorio)
        gestor_logs.registrar_evento(
            "INICIO_SISTEMA",
            "SISTEMA",
            "Sistema V3.3 - Manejo de NITs igual que liquidación",
            "INFO"
        )
        
        interfaz = InterfazUsuario(gestor_logs)
        
        config = ConfiguracionPreprocesamiento()
        cargador_config = CargadorConfiguraciones(config.CONFIG_DIR, gestor_logs)
        
        config_valida, archivos_faltantes = cargador_config.validar_existencia_config()
        
        if not config_valida:
            gestor_logs.registrar_evento(
                "ERROR_CONFIGURACION",
                "SISTEMA",
                f"Faltan archivos: {archivos_faltantes}",
                "ERROR"
            )
            interfaz.mostrar_error_configuracion(archivos_faltantes)
            root.destroy()
            return
        
        if not cargador_config.cargar_mapeo_cabeceros():
            messagebox.showerror("Error", "No se pudo cargar mapeo")
            root.destroy()
            return

        if not cargador_config.cargar_validaciones():
            messagebox.showerror("Error", "No se pudo cargar validaciones")
            root.destroy()
            return
        
        archivos_excel = glob.glob(os.path.join(directorio, "*.xlsx"))
        if not archivos_excel:
            messagebox.showinfo("Información", "No se encontraron archivos Excel")
            root.destroy()
            return
        
        gestor_logs.logger.info(f"Encontrados {len(archivos_excel)} archivos")
        
        ventana_progreso = interfaz.mostrar_progreso(len(archivos_excel))
        
        procesador_paralelo = ProcesadorParalelo(config, gestor_logs, cargador_config)
        resultados = procesador_paralelo.procesar_archivos(archivos_excel, interfaz, ventana_progreso)
        
        ventana_progreso[0].destroy()
        
        gestor_archivos = GestorArchivos(directorio, gestor_logs)
        for resultado in resultados:
            if resultado['categoria']:
                gestor_archivos.mover_archivo(resultado['file_path'], resultado['categoria'])
        
        generador_reportes = GeneradorReportes(directorio, nombre_carpeta, gestor_logs)
        generador_reportes.generar_reporte(resultados)
        
        gestor_logs.finalizar_procesamiento()

        interfaz.mostrar_mensaje_final(gestor_logs.estadisticas, generador_reportes.nombre_archivo)

        # Cerrar ventana de tkinter para evitar que se quede colgada
        root.destroy()

    except Exception as e:
        if 'gestor_logs' in locals():
            gestor_logs.registrar_evento(
                "ERROR_CRITICO",
                "SISTEMA",
                f"Error: {str(e)}",
                "CRITICAL",
                traceback.format_exc()
            )
        messagebox.showerror("Error Crítico", f"Error:\n\n{str(e)}")
        if 'root' in locals():
            root.destroy()

if __name__ == "__main__":
    main()