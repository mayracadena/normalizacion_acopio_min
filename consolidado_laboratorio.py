"""
SISTEMA DE CONSOLIDACIÓN DE ARCHIVOS DE LABORATORIO - VERSIÓN 3.0
Autor: Sistema de Optimización Técnica
Fecha: 2025-10-11

CARACTERÍSTICAS V3.0:
- Arquitectura modular similar al normalizador V3.0
- Normalización avanzada de fechas con NORMALIZACION FECHA DE LIQUIDACION.xlsx
- Validación numérica con limpieza de caracteres especiales
- Distinción clara: CRÍTICA (eliminar) vs ADVERTENCIA (consolidar)
- Configuración completa desde Excel (columnas_obligatorias_lab)
- Reporte multi-hoja detallado con tipos de errores específicos
- Columnas EXTRACT del nombre del archivo
- Eliminación inteligente de duplicados
- Manejo robusto con Polars para alto rendimiento
"""

import os
import glob
import logging
import pandas as pd
import polars as pl
from polars import col, when
import numpy as np
import unicodedata
import re
import shutil
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Dict, Tuple, Optional
import threading
import tkinter as tk
from tkinter import filedialog, ttk, messagebox, scrolledtext
import traceback
import queue
import time

# ============================================================================
# CONFIGURACIÓN DEL SISTEMA
# ============================================================================
class ConfiguracionConsolidacion:
    """Configuración centralizada del sistema"""
    
    # Archivos de configuración
    CONFIG_DIR: str = "config"
    MAPEO_CABECEROS_FILE: str = "cabeceros_mapeo.xlsx"
    VALIDACIONES_RANGOS_FILE: str = "validaciones_rangos.xlsx"
    EXCEPCIONES_FECHAS_FILE: str = "NORMALIZACION FECHA DE LIQUIDACION.xlsx"
    HOJA_EXCEPCIONES_FECHAS: str = "normalizacion_fecha"
    HOJA_COLUMNAS_OBLIGATORIAS: str = "columnas_obligatorias_lab"
    
    # Hoja requerida en archivos Excel
    HOJA_REQUERIDA: str = "REG. ANALISIS LAB"
    
    # Límites de procesamiento
    MAX_WORKERS: int = 8
    LIMITE_FILAS_EXCEL: int = 1000000
    UMBRAL_INCONSISTENCIAS: float = 0.9
    
    # Validación de fechas
    ANIO_MINIMO_FECHAS: int = 2012
    FECHA_MAX = datetime.now()
    
    # Columnas de fechas
    COLUMNAS_FECHAS = [
        "FECHA DE LIQUIDACIÓN",
        "FECHA DE TOMA DE LAS MUESTRAS",
        "FECHA DEL ANÁLISIS DE CALIDAD COMPOSICIONAL E HIGIÉNICA"
    ]
    
    # Columnas de resultados (al menos una >0)
    COLUMNAS_RESULTADOS = [
        "RESULTADOS ANÁLISIS DE CALIDAD PROTEÍNA (%)",
        "RESULTADOS ANÁLISIS DE CALIDAD GRASA (%)",
        "RESULTADOS ANÁLISIS DE CALIDAD SÓLIDOS TOTALES (%)",
        "RESULTADOS ANÁLISIS UFC/ML X 1000",
        "RECUENTO DE RCS/ML X 1000"
    ]
    
    # Columnas numéricas (NITs/CÉDULAs)
    COLUMNAS_NUMERICAS = [
        "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
        "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
    ]
    
    # Todas las columnas esperadas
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
    
    # Columnas EXTRACT que se crean del nombre del archivo
    COLUMNAS_EXTRACT = [
        "Extracted_NIT",
        "Extracted_divipola",
        "Extracted_usp_codigo",
        "Extracted_fecha_inicio",
        "Extracted_fecha_final",
        "periodo-archivo_BUSQ",
        "PLANTA_BUSQ",
        "Source.Name",
        "BUSQ_laboratorio"
    ]
    
    # Columnas finales para consolidado (esperadas + extract)
    COLUMNAS_CONSOLIDADO = COLUMNAS_ESPERADAS + COLUMNAS_EXTRACT

# ============================================================================
# GESTOR DE LOGS
# ============================================================================

class GestorLogs:
    """Gestiona logs detallados del proceso de consolidación"""
    
    def __init__(self, nombre_carpeta: str, directorio_salida: str = None):
        self.logs_procesamiento = []
        self.logs_errores = []
        self.filas_eliminadas = []
        self.advertencias = []

        self.estadisticas = {
            'archivos_totales': 0,
            'archivos_procesados': 0,
            'archivos_descartados': 0,
            'registros_totales_leidos': 0,
            'registros_consolidados': 0,
            'filas_eliminadas_criticas': 0,
            'filas_eliminadas_fechas': 0,
            'filas_eliminadas_numericas': 0,
            'filas_eliminadas_resultados_cero': 0,
            'filas_con_advertencias': 0,
            'errores_conversion_numerica': 0,
            'errores_fechas': 0,
            'errores_rangos': 0,
            'fechas_normalizadas': 0,
            'conversiones_numericas': 0,
            'duplicados_eliminados': 0,
            'tiempo_inicio': datetime.now(),
            'tiempo_fin': None
        }

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nombre_log = f"CONSOLIDACION_LABORATORIO_LOG_{timestamp}.log"
        if directorio_salida:
            os.makedirs(directorio_salida, exist_ok=True)
            self.archivo_log = os.path.join(directorio_salida, nombre_log)
        else:
            self.archivo_log = nombre_log
        self.logger = self._configurar_logging()
    
    def _configurar_logging(self) -> logging.Logger:
        """Configura el sistema de logging"""
        logger = logging.getLogger(self.__class__.__name__)
        logger.setLevel(logging.DEBUG)
        
        fh = logging.FileHandler(self.archivo_log, encoding='utf-8')
        fh.setLevel(logging.DEBUG)
        
        ch = logging.StreamHandler()
        ch.setLevel(logging.INFO)
        
        formatter = logging.Formatter(
            '%(asctime)s - %(levelname)s - [%(funcName)s] - %(message)s'
        )
        fh.setFormatter(formatter)
        ch.setFormatter(formatter)
        
        logger.addHandler(fh)
        logger.addHandler(ch)
        
        return logger
    
    def registrar_evento(self, tipo: str, archivo: str, mensaje: str, 
                        severidad: str = "INFO", detalles: str = None):
        """Registra un evento en el log"""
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
    
    def registrar_fila_eliminada(self, archivo: str, fila_idx: int, razon: str, 
                                 tipo_eliminacion: str, columnas_clave: Dict = None):
        """Registra una fila eliminada con tipo específico"""
        self.filas_eliminadas.append({
            'archivo': archivo,
            'fila_excel': fila_idx + 2,
            'tipo_eliminacion': tipo_eliminacion,  # CRITICA, FECHA, NUMERICA, RESULTADOS_CERO
            'razon': razon,
            'comprobante': columnas_clave.get('COMPROBANTE DE PAGO', '') if columnas_clave else '',
            'fecha_liquidacion': columnas_clave.get('FECHA DE LIQUIDACIÓN', '') if columnas_clave else '',
            'nit_agente': columnas_clave.get('NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA', '') if columnas_clave else '',
            'nit_proveedor': columnas_clave.get('NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA', '') if columnas_clave else ''
        })
    
    def registrar_advertencia(self, archivo: str, fila_idx: int, columna: str, 
                             mensaje: str, valor_encontrado: str = ""):
        """Registra una advertencia (fila consolidada pero con issues)"""
        self.advertencias.append({
            'archivo': archivo,
            'fila_excel': fila_idx + 2,
            'columna': columna,
            'mensaje': mensaje,
            'valor_encontrado': valor_encontrado
        })
    
    def incrementar_contador(self, clave: str, cantidad: int = 1):
        """Incrementa un contador de estadísticas"""
        if clave in self.estadisticas:
            self.estadisticas[clave] += cantidad
    
    def finalizar_procesamiento(self):
        """Finaliza el procesamiento y calcula estadísticas finales"""
        self.estadisticas['tiempo_fin'] = datetime.now()
        duracion = self.estadisticas['tiempo_fin'] - self.estadisticas['tiempo_inicio']
        self.estadisticas['duracion_total'] = str(duracion)
        self.estadisticas['duracion_segundos'] = duracion.total_seconds()
        
        self.registrar_evento(
            "FINALIZACION",
            "SISTEMA",
            f"Proceso completado. Duración: {duracion}",
            "INFO"
        )

# ============================================================================
# NORMALIZADOR DE FECHAS AVANZADO V3.0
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
            ('dd_mm_aa_especial', 'Formato DD_ X _ MM X_ AA_XXXX', self._patron_dd_mm_aa_especial),  # ← NUEVO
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
# VALIDADOR Y CONVERTIDOR NUMÉRICO
# ============================================================================

class ValidadorNumerico:
    """Valida y convierte valores numéricos con limpieza de caracteres especiales"""
    
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.stats = {'total': 0, 'convertidos': 0, 'errores': 0}
        
        # Valores especiales que deben eliminarse
        self.valores_especiales = [
            'N/D', 'N/A', 'NA', '#N/A', 'n/d', 'n/a', 'na',
            'ND', 'nd', 'N.D.', 'N.A.', '#N/D', '#NA',
            'N D', 'n d', 'N-D', 'n-d',
            '-', '--', '---',
            'NO APLICA', 'No aplica', 'no aplica',
            'SIN DATO', 'Sin dato', 'sin dato',
            'SIN INFORMACIÓN', 'Sin información', 'sin información',
            'NO REPORTADO', 'No reportado', 'no reportado',
            '#REF!', '#VALUE!', '#DIV/0!',
            'N', 'n'
        ]

    def es_valor_especial(self, valor: any) -> bool:
        """Verifica si el valor es un valor especial que debe rechazarse"""
        if pd.isna(valor) or valor == '' or valor is None:
            return False
        
        valor_str = str(valor).strip()
        return valor_str in self.valores_especiales

    def limpiar_y_convertir(self, valor: any) -> Tuple[Optional[float], str]:
        """
        Intenta convertir un valor a numérico
        Retorna: (valor_numerico, tipo_error)
        tipo_error puede ser: "", "valor_especial", "no_numerico"
        """
        self.stats['total'] += 1
        
        if pd.isna(valor) or valor == '' or valor is None:
            return None, ""
        
        # Verificar valores especiales
        if self.es_valor_especial(valor):
            self.stats['errores'] += 1
            return None, "valor_especial"
        
        valor_str = str(valor).strip()
        
        # Limpiar caracteres especiales (puntos, guiones, espacios, comas)
        valor_limpio = re.sub(r'[.\-\s,]', '', valor_str)
        
        # Verificar que solo contenga dígitos
        if not valor_limpio.isdigit():
            self.stats['errores'] += 1
            return None, "no_numerico"
        
        try:
            valor_numerico = float(valor_limpio)
            self.stats['convertidos'] += 1
            return valor_numerico, ""
        except:
            self.stats['errores'] += 1
            return None, "no_numerico"

# ============================================================================
# CARGADOR DE CONFIGURACIONES
# ============================================================================

class CargadorConfiguraciones:
    """Carga archivos de configuración desde Excel"""
    
    def __init__(self, config_dir: str, gestor_logs: GestorLogs):
        self.config_dir = config_dir
        self.gestor_logs = gestor_logs
        self.validaciones_rangos = {}
        self.columnas_obligatorias = {}  # {columna: {'severidad': 'CRITICA', 'accion': 'ELIMINAR_FILA'}}
    
    def verificar_archivos_config(self) -> Tuple[bool, List[str]]:
        """Verifica existencia de archivos de configuración"""
        if not os.path.exists(self.config_dir):
            return False, [f"Carpeta '{self.config_dir}' no existe"]
        
        archivos_requeridos = [
            ConfiguracionConsolidacion.MAPEO_CABECEROS_FILE,
            ConfiguracionConsolidacion.VALIDACIONES_RANGOS_FILE,
            ConfiguracionConsolidacion.EXCEPCIONES_FECHAS_FILE
        ]
        
        faltantes = []
        for archivo in archivos_requeridos:
            path_completo = os.path.join(self.config_dir, archivo)
            if not os.path.exists(path_completo):
                faltantes.append(archivo)
        
        return (len(faltantes) == 0, faltantes)
    
    def cargar_columnas_obligatorias(self) -> bool:
        """Carga definición de columnas obligatorias desde cabeceros_mapeo.xlsx"""
        archivo_path = os.path.join(
            self.config_dir,
            ConfiguracionConsolidacion.MAPEO_CABECEROS_FILE
        )
        
        try:
            df = pd.read_excel(
                archivo_path,
                sheet_name=ConfiguracionConsolidacion.HOJA_COLUMNAS_OBLIGATORIAS
            )
            
            columnas_req = ['Columna', 'Severidad', 'Accion_Si_Vacia']
            if not all(col in df.columns for col in columnas_req):
                self.gestor_logs.registrar_evento(
                    "ERROR_CONFIG",
                    "cabeceros_mapeo.xlsx",
                    f"Faltan columnas requeridas en hoja '{ConfiguracionConsolidacion.HOJA_COLUMNAS_OBLIGATORIAS}'",
                    "ERROR"
                )
                return False
            
            for _, row in df.iterrows():
                columna = str(row['Columna']).strip()
                severidad = str(row['Severidad']).strip().upper()
                accion = str(row['Accion_Si_Vacia']).strip().upper()
                
                self.columnas_obligatorias[columna] = {
                    'severidad': severidad,
                    'accion': accion
                }
            
            self.gestor_logs.logger.info(
                f"Cargadas {len(self.columnas_obligatorias)} columnas obligatorias"
            )
            return True
        
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_COLUMNAS_OBLIGATORIAS",
                "cabeceros_mapeo.xlsx",
                f"Error: {str(e)}",
                "ERROR"
            )
            return False
    
    def cargar_validaciones_rangos(self) -> bool:
        """Carga validaciones de rangos desde validaciones_rangos.xlsx"""
        archivo_path = os.path.join(
            self.config_dir,
            ConfiguracionConsolidacion.VALIDACIONES_RANGOS_FILE
        )
        
        try:
            df = pd.read_excel(archivo_path, sheet_name='laboratorio')
            
            columnas_req = ['Columna', 'Valor_Minimo', 'Valor_Maximo', 'Permitir_Cero', 'Activa']
            if not all(col in df.columns for col in columnas_req):
                self.gestor_logs.registrar_evento(
                    "ERROR_CONFIG",
                    "validaciones_rangos.xlsx",
                    "Faltan columnas requeridas en hoja 'laboratorio'",
                    "ERROR"
                )
                return False
            
            for _, row in df.iterrows():
                if str(row['Activa']).upper() == 'SI':
                    columna = str(row['Columna']).strip()
                    self.validaciones_rangos[columna] = {
                        'min': float(row['Valor_Minimo']),
                        'max': float(row['Valor_Maximo']),
                        'permitir_cero': str(row['Permitir_Cero']).upper() == 'SI'
                    }
            
            self.gestor_logs.logger.info(
                f"Cargadas {len(self.validaciones_rangos)} validaciones de rangos"
            )
            return True
        
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_VALIDACIONES",
                "validaciones_rangos.xlsx",
                f"Error: {str(e)}",
                "ERROR"
            )
            return False
    
    def obtener_path_excepciones_fechas(self) -> str:
        """Retorna path del archivo de excepciones de fechas"""
        return os.path.join(
            self.config_dir,
            ConfiguracionConsolidacion.EXCEPCIONES_FECHAS_FILE
        )
    
    def obtener_columnas_criticas(self) -> List[str]:
        """Retorna lista de columnas con severidad CRITICA"""
        return [
            col for col, info in self.columnas_obligatorias.items()
            if info['severidad'] == 'CRITICA'
        ]
    
    def obtener_columnas_advertencia(self) -> List[str]:
        """Retorna lista de columnas con severidad ADVERTENCIA"""
        return [
            col for col, info in self.columnas_obligatorias.items()
            if info['severidad'] == 'ADVERTENCIA'
        ]

# ============================================================================
# PROCESADOR DE ARCHIVOS
# ============================================================================

class ProcesadorArchivos:
    """Procesa archivos Excel aplicando todas las validaciones"""
    
    def __init__(self, configuraciones: CargadorConfiguraciones, gestor_logs: GestorLogs):
        self.config = ConfiguracionConsolidacion()
        self.configuraciones = configuraciones
        self.gestor_logs = gestor_logs
        
        # Obtener columnas desde configuración
        self.columnas_criticas = configuraciones.obtener_columnas_criticas()
        self.columnas_advertencia = configuraciones.obtener_columnas_advertencia()
        
        # Inicializar normalizadores
        self.normalizador_fechas = NormalizadorFechasAvanzado(
            configuraciones.obtener_path_excepciones_fechas(),
            self.config.HOJA_EXCEPCIONES_FECHAS,
            gestor_logs
        )
        self.validador_numerico = ValidadorNumerico(gestor_logs)
    
    def verificar_hoja_requerida(self, filepath: str) -> Tuple[bool, str]:
        """Verifica si el archivo contiene la hoja requerida"""
        try:
            xls = pd.ExcelFile(filepath)
            hojas = xls.sheet_names
            
            variaciones = [
                self.config.HOJA_REQUERIDA,
                "REG.ANALISIS LAB",
                "REG ANALISIS LAB"
            ]
            
            for hoja in hojas:
                hoja_norm = " ".join(hoja.split()).upper()
                for variacion in variaciones:
                    if hoja_norm == variacion.upper():
                        return True, hoja
            
            return False, ""
        except:
            return False, ""
    
    def procesar_archivo(self, filepath: str) -> Dict:
        """Procesa un archivo Excel completo"""
        filename = os.path.basename(filepath)
        
        resultado = {
            'filename': filename,
            'filepath': filepath,
            'procesado': False,
            'registros_leidos': 0,
            'registros_validos': 0,
            'filas_eliminadas': 0,
            'advertencias': 0,
            'errores_conversion_numerica': [],
            'errores_fechas': [],
            'errores_validacion': [],
            'dataframe': None
        }
        
        try:
            # 1. Verificar hoja requerida
            tiene_hoja, nombre_hoja = self.verificar_hoja_requerida(filepath)
            if not tiene_hoja:
                resultado['errores_conversion_numerica'].append({
                    'tipo': 'HOJA_NO_ENCONTRADA',
                    'mensaje': f"No contiene la hoja '{self.config.HOJA_REQUERIDA}'"
                })
                return resultado
            
            # 2. Leer archivo como string
            df_pandas = pd.read_excel(
                filepath,
                sheet_name=nombre_hoja,
                dtype=str,
                na_values=[''],
                keep_default_na=False
            )
            
            # Eliminar filas completamente vacías
            df_pandas = df_pandas.dropna(how='all')
            
            if df_pandas.empty:
                resultado['errores_conversion_numerica'].append({
                    'tipo': 'ARCHIVO_VACIO',
                    'mensaje': 'El archivo no contiene datos'
                })
                return resultado
            
            resultado['registros_leidos'] = len(df_pandas)
            self.gestor_logs.incrementar_contador('registros_totales_leidos', len(df_pandas))
            
            # 3. Convertir a Polars
            try:
                df = pl.from_pandas(df_pandas)
            except Exception as e:
                self.gestor_logs.logger.error(f"Error convirtiendo a Polars: {str(e)}")
                df_pandas_str = df_pandas.astype(str)
                df = pl.from_pandas(df_pandas_str)
            
            # 4. Validar columnas críticas presentes
            columnas_faltantes = [
                col for col in self.columnas_criticas
                if col not in df.columns
            ]
            
            if columnas_faltantes:
                resultado['errores_conversion_numerica'].append({
                    'tipo': 'COLUMNAS_CRITICAS_FALTANTES',
                    'mensaje': f"Faltan columnas críticas: {', '.join(columnas_faltantes)}"
                })
                return resultado
            
            # 5. Validar y convertir columnas numéricas (ELIMINA FILAS)
            df, errores_numericos = self._validar_y_convertir_numericas(df, filename)
            resultado['errores_conversion_numerica'].extend(errores_numericos)
            resultado['filas_eliminadas'] += len(errores_numericos)
            
            if df.is_empty():
                return resultado
            
            # 6. Normalizar fechas (ELIMINA FILAS si críticas)
            df, errores_fechas = self._normalizar_fechas(df, filename)
            resultado['errores_fechas'].extend(errores_fechas)
            
            if df.is_empty():
                return resultado
            
            # 7. Validar columnas críticas NO vacías (ELIMINA FILAS)
            df = self._validar_columnas_criticas(df, filename)
            
            if df.is_empty():
                return resultado
            
            # 8. Validar resultados (al menos 1 >0) (ELIMINA FILAS)
            df = self._validar_resultados(df, filename)
            
            if df.is_empty():
                return resultado
            
            # 9. Validar columnas advertencia (CONSOLIDA con warning)
            advertencias = self._validar_columnas_advertencia(df, filename)
            resultado['advertencias'] = len(advertencias)
            
            # 10. Validar rangos numéricos (CONSOLIDA con error de validación)
            errores_rangos = self._validar_rangos(df, filename)
            resultado['errores_validacion'].extend(errores_rangos)
            
            # 11. Agregar columnas EXTRACT del nombre del archivo
            df = self._agregar_columnas_extract(df, filename)
            
            # Éxito
            resultado['procesado'] = True
            resultado['registros_validos'] = len(df)
            resultado['dataframe'] = df
            
            self.gestor_logs.incrementar_contador('archivos_procesados')
            self.gestor_logs.registrar_evento(
                "ARCHIVO_PROCESADO",
                filename,
                f"Procesado: {len(df)} registros válidos de {resultado['registros_leidos']} leídos",
                "INFO"
            )
            
        except Exception as e:
            resultado['errores_conversion_numerica'].append({
                'tipo': 'ERROR_PROCESAMIENTO',
                'archivo': filename,
                'mensaje': f"Error crítico: {str(e)}"
            })
            self.gestor_logs.registrar_evento(
                "ERROR_CRITICO",
                filename,
                f"Error: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
        
        return resultado
    
    def _validar_y_convertir_numericas(self, df: pl.DataFrame, filename: str) -> Tuple[pl.DataFrame, List[Dict]]:
        """Valida y convierte columnas numéricas, ELIMINA filas con valores no convertibles"""
        errores = []
        indices_eliminar = set()
        
        for col in self.config.COLUMNAS_NUMERICAS:
            if col not in df.columns:
                continue
            
            for idx in range(len(df)):
                valor = df[col][idx]
                
                if pd.isna(valor) or str(valor).strip() == '':
                    # Vacío se maneja en validación de críticas
                    continue
                
                # Intentar convertir
                valor_numerico, tipo_error = self.validador_numerico.limpiar_y_convertir(valor)
                
                if tipo_error:
                    # No se pudo convertir - ELIMINAR FILA
                    indices_eliminar.add(idx)
                    
                    try:
                        row_data = dict(zip(df.columns, df.row(idx)))
                    except:
                        row_data = {}
                    
                    self.gestor_logs.registrar_fila_eliminada(
                        filename,
                        idx,
                        f"Valor no numérico en '{col}': '{valor}'",
                        "NUMERICA",
                        row_data
                    )
                    
                    errores.append({
                        'tipo': 'NO_NUMERICO',
                        'archivo': filename,
                        'fila': idx + 2,
                        'columna': col,
                        'valor_original': str(valor),
                        'mensaje': 'Valor contiene texto o caracteres especiales no convertibles'
                    })
                    
                    self.gestor_logs.incrementar_contador('errores_conversion_numerica')
                    self.gestor_logs.incrementar_contador('filas_eliminadas_numericas')
        
        # Eliminar filas problemáticas
        if indices_eliminar:
            mask = [i not in indices_eliminar for i in range(len(df))]
            df = df.filter(pl.Series(mask))
            self.gestor_logs.logger.info(
                f"Eliminadas {len(indices_eliminar)} filas por valores no numéricos en {filename}"
            )
        
        # Limpiar columnas numéricas restantes
        for col in self.config.COLUMNAS_NUMERICAS:
            if col in df.columns:
                try:
                    df = df.with_columns(
                        pl.col(col)
                        .cast(pl.Utf8)
                        .str.replace_all(r'[.\-\s,]', '')
                        .alias(col)
                    )
                    self.gestor_logs.incrementar_contador('conversiones_numericas', len(df))
                except:
                    pass
        
        return df, errores
    
    def _normalizar_fechas(self, df: pl.DataFrame, filename: str) -> Tuple[pl.DataFrame, List[Dict]]:
        """Normaliza fechas, ELIMINA filas si FECHA DE LIQUIDACIÓN no se puede normalizar"""
        errores = []
        indices_eliminar = set()
        
        for col_fecha in self.config.COLUMNAS_FECHAS:
            if col_fecha not in df.columns:
                continue
            
            es_critica = (col_fecha == "FECHA DE LIQUIDACIÓN")
            
            for idx in range(len(df)):
                if idx in indices_eliminar:
                    continue
                
                valor = df[col_fecha][idx]
                
                if pd.isna(valor) or str(valor).strip() == '':
                    if es_critica:
                        indices_eliminar.add(idx)
                        try:
                            row_data = dict(zip(df.columns, df.row(idx)))
                        except:
                            row_data = {}
                        
                        self.gestor_logs.registrar_fila_eliminada(
                            filename,
                            idx,
                            "FECHA DE LIQUIDACIÓN vacía",
                            "FECHA",
                            row_data
                        )
                    continue
                
                # Intentar normalizar
                resultado_norm = self.normalizador_fechas.normalizar(valor)
                
                if resultado_norm['valido']:
                    # Actualizar con fecha normalizada
                    df = df.with_columns(
                        pl.when(pl.arange(0, len(df)) == idx)
                        .then(pl.lit(resultado_norm['normalizado']))
                        .otherwise(pl.col(col_fecha))
                        .alias(col_fecha)
                    )
                    
                    self.gestor_logs.incrementar_contador('fechas_normalizadas')
                else:
                    # No se pudo normalizar
                    if es_critica:
                        # ELIMINAR FILA
                        indices_eliminar.add(idx)
                        
                        try:
                            row_data = dict(zip(df.columns, df.row(idx)))
                        except:
                            row_data = {}
                        
                        self.gestor_logs.registrar_fila_eliminada(
                            filename,
                            idx,
                            f"FECHA DE LIQUIDACIÓN no válida: '{valor}'",
                            "FECHA",
                            row_data
                        )
                    
                    errores.append({
                        'tipo': 'FECHA_INVALIDA',
                        'archivo': filename,
                        'fila': idx + 2,
                        'columna': col_fecha,
                        'valor_original': str(valor),
                        'metodo_aplicado': resultado_norm['metodo'],
                        'mensaje': 'No se pudo normalizar o está fuera de rango (2012-actual)'
                    })
                    
                    self.gestor_logs.incrementar_contador('errores_fechas')
                    if es_critica:
                        self.gestor_logs.incrementar_contador('filas_eliminadas_fechas')
        
        # Eliminar filas con fechas críticas inválidas
        if indices_eliminar:
            mask = [i not in indices_eliminar for i in range(len(df))]
            df = df.filter(pl.Series(mask))
            self.gestor_logs.logger.info(
                f"Eliminadas {len(indices_eliminar)} filas por fechas inválidas en {filename}"
            )
        
        return df, errores
    
    def _validar_columnas_criticas(self, df: pl.DataFrame, filename: str) -> pl.DataFrame:
        """Valida columnas críticas NO vacías, ELIMINA filas con vacíos"""
        indices_eliminar = set()
        
        for idx in range(len(df)):
            try:
                row_data = dict(zip(df.columns, df.row(idx)))
            except:
                row_data = {}
            
            columnas_vacias = []
            
            for col_critica in self.columnas_criticas:
                if col_critica not in df.columns:
                    continue
                
                valor = row_data.get(col_critica)
                if pd.isna(valor) or str(valor).strip() == '':
                    columnas_vacias.append(col_critica)
            
            if columnas_vacias:
                indices_eliminar.add(idx)
                self.gestor_logs.registrar_fila_eliminada(
                    filename,
                    idx,
                    f"Columnas críticas vacías: {', '.join(columnas_vacias)}",
                    "CRITICA",
                    row_data
                )
                self.gestor_logs.incrementar_contador('filas_eliminadas_criticas')
        
        if indices_eliminar:
            mask = [i not in indices_eliminar for i in range(len(df))]
            df = df.filter(pl.Series(mask))
            self.gestor_logs.logger.info(
                f"Eliminadas {len(indices_eliminar)} filas por columnas críticas vacías en {filename}"
            )
        
        return df
    
    def _validar_resultados(self, df: pl.DataFrame, filename: str) -> pl.DataFrame:
        """Valida que al menos 1 columna de resultados >0, ELIMINA filas con todas=0"""
        
        # Convertir columnas de resultados a Float64
        for col in self.config.COLUMNAS_RESULTADOS:
            if col in df.columns:
                try:
                    df = df.with_columns(
                        pl.col(col).cast(pl.Float64, strict=False).fill_null(0).alias(col)
                    )
                except:
                    df = df.with_columns(pl.lit(0.0).alias(col))
        
        # Crear máscara: al menos 1 >0
        try:
            mask_valido = pl.any_horizontal([
                (pl.col(col) > 0)
                for col in self.config.COLUMNAS_RESULTADOS
                if col in df.columns
            ])
        except:
            mask_valido = pl.lit(True)
        
        # Identificar filas a eliminar
        df_invalido = df.filter(~mask_valido)
        
        for idx in range(len(df_invalido)):
            try:
                row_data = dict(zip(df_invalido.columns, df_invalido.row(idx)))
            except:
                row_data = {}
            
            self.gestor_logs.registrar_fila_eliminada(
                filename,
                idx,
                "Todos los resultados de análisis = 0 o vacíos",
                "RESULTADOS_CERO",
                row_data
            )
        
        filas_eliminadas = len(df_invalido)
        if filas_eliminadas > 0:
            self.gestor_logs.incrementar_contador('filas_eliminadas_resultados_cero', filas_eliminadas)
            self.gestor_logs.logger.info(
                f"Eliminadas {filas_eliminadas} filas por resultados=0 en {filename}"
            )
        
        # Conservar solo válidas
        df = df.filter(mask_valido)
        
        # Rellenar con 0 las columnas que no sean >0
        for col in self.config.COLUMNAS_RESULTADOS:
            if col in df.columns:
                try:
                    df = df.with_columns(
                        when(pl.col(col) <= 0)
                        .then(pl.lit(0.0))
                        .otherwise(pl.col(col))
                        .alias(col)
                    )
                except:
                    pass
        
        return df
    
    def _validar_columnas_advertencia(self, df: pl.DataFrame, filename: str) -> List[Dict]:
        """Valida columnas advertencia (CONSOLIDA con warning, no elimina)"""
        advertencias = []
        
        for col_adv in self.columnas_advertencia:
            if col_adv not in df.columns:
                continue
            
            for idx in range(len(df)):
                valor = df[col_adv][idx]
                
                if pd.isna(valor) or str(valor).strip() == '':
                    self.gestor_logs.registrar_advertencia(
                        filename,
                        idx,
                        col_adv,
                        f"Columna '{col_adv}' está vacía",
                        ""
                    )
                    
                    advertencias.append({
                        'tipo': 'COLUMNA_VACIA_ADVERTENCIA',
                        'archivo': filename,
                        'fila': idx + 2,
                        'columna': col_adv,
                        'mensaje': 'Campo vacío (consolidado con advertencia)'
                    })
                    
                    self.gestor_logs.incrementar_contador('filas_con_advertencias')
        
        return advertencias
    
    def _validar_rangos(self, df: pl.DataFrame, filename: str) -> List[Dict]:
        """Valida rangos numéricos (CONSOLIDA con error, no elimina)"""
        errores = []
        
        for columna, reglas in self.configuraciones.validaciones_rangos.items():
            if columna not in df.columns:
                continue
            
            for idx in range(len(df)):
                valor = df[columna][idx]
                
                if pd.isna(valor):
                    continue
                
                try:
                    valor_float = float(valor)
                    
                    fuera_rango = False
                    mensaje_error = ""
                    
                    if valor_float == 0:
                        if not reglas['permitir_cero']:
                            fuera_rango = True
                            mensaje_error = "Valor cero no permitido"
                    else:
                        if not (reglas['min'] <= valor_float <= reglas['max']):
                            fuera_rango = True
                            mensaje_error = f"Fuera de rango [{reglas['min']}, {reglas['max']}]"
                    
                    if fuera_rango:
                        errores.append({
                            'tipo': 'RANGO_INVALIDO',
                            'archivo': filename,
                            'fila': idx + 2,
                            'columna': columna,
                            'valor': valor_float,
                            'mensaje': mensaje_error,
                            'rango_esperado': f"{reglas['min']} - {reglas['max']}"
                        })
                        
                        self.gestor_logs.incrementar_contador('errores_rangos')
                
                except (ValueError, TypeError):
                    errores.append({
                        'tipo': 'TIPO_DATO_INVALIDO',
                        'archivo': filename,
                        'fila': idx + 2,
                        'columna': columna,
                        'valor': str(valor),
                        'mensaje': 'Valor no numérico'
                    })
        
        return errores
    
    def _agregar_columnas_extract(self, df: pl.DataFrame, filename: str) -> pl.DataFrame:
        """Agrega columnas EXTRACT del nombre del archivo"""
        
        # Patrón: NIT-DIVIPOLA-USP-Descripcion-FECHA_INICIO-FECHA_FINAL
        # Permitir cualquier carácter en descripción (incluyendo espacios, acentos, etc.)
        # Se usa \s*-\s* para tolerar espacios alrededor de guiones en los primeros campos
        patron = r"^(?P<NIT>\d+)\s*-\s*(?P<DIVIPOLA>\d+)\s*-\s*(?P<USP>\d+[^-]*?)\s*-\s*(.+?)-(?P<FECHA_INICIO>\d{4}-\d{2}-\d{2})-(?P<FECHA_FINAL>\d{4}-\d{2}-\d{2})"
        m = re.match(patron, filename)
        
        if m:
            # Patrón coincide - extraer información
            df = df.with_columns([
                pl.lit(m['NIT']).alias('Extracted_NIT'),
                pl.lit(m['DIVIPOLA']).alias('Extracted_divipola'),
                pl.lit(m['USP']).alias('Extracted_usp_codigo'),
                pl.lit(m['FECHA_INICIO']).alias('Extracted_fecha_inicio'),
                pl.lit(m['FECHA_FINAL']).alias('Extracted_fecha_final'),
                pl.lit(f"{m['FECHA_INICIO']}-{m['FECHA_FINAL']}").alias('periodo-archivo_BUSQ'),
                pl.lit(f"{m['NIT']}-{m['DIVIPOLA']}-{m['USP']}").alias('PLANTA_BUSQ')
            ])
            
            self.gestor_logs.logger.debug(
                f"✓ Columnas EXTRACT creadas para {filename}: "
                f"NIT={m['NIT']}, DIVIPOLA={m['DIVIPOLA']}, USP={m['USP']}"
            )
        else:
            # Patrón no coincide - valores None
            self.gestor_logs.logger.warning(
                f"⚠️ Nombre de archivo '{filename}' no coincide con patrón esperado. "
                f"Columnas EXTRACT tendrán valores NULL"
            )
            
            for col in ['Extracted_NIT', 'Extracted_divipola', 'Extracted_usp_codigo',
                       'Extracted_fecha_inicio', 'Extracted_fecha_final',
                       'periodo-archivo_BUSQ', 'PLANTA_BUSQ']:
                df = df.with_columns(
                    pl.lit(None).cast(pl.Utf8, strict=False).alias(col)
                )
        
        # Agregar nombre archivo fuente (SIEMPRE)
        df = df.with_columns(pl.lit(filename).alias('Source.Name'))
        
        # Crear columna BUSQ_laboratorio (combinación de columnas clave)
        columnas_busq = [
            "COMPROBANTE DE PAGO",
            "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
            "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
            "FECHA DE LIQUIDACIÓN"
        ]
        
        # Verificar que todas las columnas existan
        columnas_existentes = [col for col in columnas_busq if col in df.columns]
        
        if len(columnas_existentes) == len(columnas_busq):
            try:
                df = df.with_columns([
                    pl.concat_str([
                        pl.col(col).cast(pl.Utf8, strict=False).fill_null("")
                        for col in columnas_existentes
                    ], separator='|').alias("BUSQ_laboratorio")
                ])
            except Exception as e:
                self.gestor_logs.logger.warning(
                    f"⚠️ Error creando BUSQ_laboratorio: {str(e)}"
                )
                df = df.with_columns(pl.lit("").alias("BUSQ_laboratorio"))
        else:
            # Faltan columnas clave
            self.gestor_logs.logger.warning(
                f"⚠️ No se puede crear BUSQ_laboratorio: faltan columnas clave"
            )
            df = df.with_columns(pl.lit("").alias("BUSQ_laboratorio"))
        
        # VERIFICAR que todas las columnas EXTRACT existan
        columnas_extract_requeridas = self.config.COLUMNAS_EXTRACT
        columnas_actuales = df.columns
        
        for col_extract in columnas_extract_requeridas:
            if col_extract not in columnas_actuales:
                self.gestor_logs.logger.error(
                    f"❌ ERROR: Columna EXTRACT '{col_extract}' no fue creada en {filename}"
                )
                # Crear con valor NULL para evitar errores
                df = df.with_columns(
                    pl.lit(None).cast(pl.Utf8, strict=False).alias(col_extract)
                )
        
        return df

# ============================================================================
# VENTANA DE PROGRESO
# ============================================================================

class VentanaProgreso:
    """Ventana de progreso cancelable"""
    
    def __init__(self, total_archivos: int):
        self.window = tk.Toplevel()
        self.window.title("📄 Consolidación de Laboratorio V3.0")
        self.window.geometry("700x500")
        self.window.resizable(False, False)
        
        # Centrar
        self.window.update_idletasks()
        x = (self.window.winfo_screenwidth() // 2) - 350
        y = (self.window.winfo_screenheight() // 2) - 250
        self.window.geometry(f"700x500+{x}+{y}")
        
        self.window.protocol("WM_DELETE_WINDOW", self.on_cancel)
        
        self.total = total_archivos
        self.current = 0
        self.registros_count = 0
        self.start_time = time.time()
        self.cancelled = False
        self.complete = False
        
        self.update_queue = queue.Queue()
        
        self._build_ui()
        self.window.after(50, self._check_queue)
    
    def _build_ui(self):
        """Construye la interfaz"""
        main_frame = tk.Frame(self.window, padx=20, pady=20, bg="#f5f5f5")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Título
        title_label = tk.Label(
            main_frame,
            text="Consolidando Datos de Laboratorio V3.0",
            font=("Arial", 14, "bold"),
            bg="#f5f5f5"
        )
        title_label.pack(pady=(0, 15))
        
        # Barra de progreso
        self.progress = ttk.Progressbar(
            main_frame,
            length=660,
            mode='determinate',
            maximum=self.total
        )
        self.progress.pack()
        
        # Porcentaje
        self.percent_label = tk.Label(
            main_frame,
            text="0% completado",
            font=("Arial", 10, "bold"),
            bg="#f5f5f5"
        )
        self.percent_label.pack(pady=(5, 10))
        
        # Estadísticas
        stats_frame = tk.Frame(main_frame, bg="#f5f5f5")
        stats_frame.pack(pady=(0, 10), fill=tk.X)
        
        stats_frame.columnconfigure(0, weight=1)
        stats_frame.columnconfigure(1, weight=1)
        stats_frame.columnconfigure(2, weight=1)
        
        self.stat_procesados = self._create_stat_box(stats_frame, "📁 Archivos", "0/0", 0, 0)
        self.stat_registros = self._create_stat_box(stats_frame, "📊 Registros", "0", 0, 1)
        self.stat_tiempo = self._create_stat_box(stats_frame, "⏱️ Tiempo", "0s", 0, 2)
        
        # Archivo actual
        current_frame = tk.LabelFrame(
            main_frame,
            text="Archivo Actual",
            font=("Arial", 9, "bold"),
            padx=10,
            pady=5,
            bg="#f5f5f5"
        )
        current_frame.pack(fill=tk.X, pady=(10, 10))
        
        self.current_file_label = tk.Label(
            current_frame,
            text="Iniciando...",
            font=("Arial", 8),
            anchor="w",
            wraplength=640,
            bg="#f5f5f5"
        )
        self.current_file_label.pack(fill=tk.X)
        
        # Log
        log_frame = tk.LabelFrame(
            main_frame,
            text="Log de Actividad",
            font=("Arial", 9, "bold"),
            padx=5,
            pady=5,
            bg="#f5f5f5"
        )
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=10,
            width=82,
            font=("Courier New", 8),
            bg="#2d2d2d",
            fg="#00ff00",
            wrap=tk.WORD,
            state=tk.DISABLED
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
        # Botón cancelar
        self.cancel_button = tk.Button(
            main_frame,
            text="❌ Cancelar Proceso",
            command=self.on_cancel,
            bg="#f44336",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=20,
            pady=10
        )
        self.cancel_button.pack(fill=tk.X)
    
    def _create_stat_box(self, parent, label, value, row, col):
        """Crea caja de estadística"""
        frame = tk.Frame(parent, relief=tk.RIDGE, borderwidth=1, padx=8, pady=8, bg="white")
        frame.grid(row=row, column=col, padx=5, pady=5, sticky="nsew")
        
        label_widget = tk.Label(frame, text=label, font=("Arial", 8), fg="#666", bg="white")
        label_widget.pack()
        
        value_widget = tk.Label(frame, text=value, font=("Arial", 11, "bold"), bg="white")
        value_widget.pack()
        
        return value_widget
    
    def _check_queue(self):
        """Verifica cola de actualizaciones"""
        try:
            while True:
                msg = self.update_queue.get_nowait()
                
                if msg['type'] == 'update':
                    self._update_ui(
                        msg['filename'],
                        msg['current'],
                        msg['registros_nuevos']
                    )
                elif msg['type'] == 'complete':
                    self.complete = True
                    self._on_complete()
                    return
                elif msg['type'] == 'cancelled':
                    self._on_cancelled()
                    return
        except queue.Empty:
            pass
        
        if not self.cancelled and not self.complete:
            self.window.after(50, self._check_queue)
    
    def _update_ui(self, filename, current, registros_nuevos):
        """Actualiza UI"""
        self.current = current
        self.registros_count += registros_nuevos
        
        self.progress['value'] = current
        percentage = int((current / self.total) * 100)
        self.percent_label.config(text=f"{percentage}% completado")
        
        self.stat_procesados.config(text=f"{current}/{self.total}")
        self.stat_registros.config(text=f"{self.registros_count:,}")
        
        elapsed = int(time.time() - self.start_time)
        mins, secs = divmod(elapsed, 60)
        self.stat_tiempo.config(text=f"{mins}m {secs}s")
        
        self.current_file_label.config(text=filename)
        
        timestamp = time.strftime("%H:%M:%S")
        self._add_log_entry(f"[{timestamp}] ✓ {filename} ({registros_nuevos:,} registros)")
        
        self.window.update_idletasks()
    
    def _add_log_entry(self, text):
        """Agrega entrada al log"""
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, text + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
    
    def on_cancel(self):
        """Maneja cancelación"""
        if self.complete:
            self.window.destroy()
            return
        
        response = messagebox.askyesno(
            "Confirmar Cancelación",
            "¿Está seguro que desea cancelar?\n\nEl progreso actual se guardará.",
            parent=self.window
        )
        
        if response:
            self.cancelled = True
            self.cancel_button.config(text="⏳ Cancelando...", state=tk.DISABLED, bg="#999")
            self._add_log_entry("\n⚠️ CANCELACIÓN SOLICITADA...")
    
    def _on_complete(self):
        """Finalización exitosa"""
        self.complete = True
        self.cancel_button.config(text="✅ Completado", bg="#4caf50", state=tk.DISABLED)
        self._add_log_entry("\n✅ PROCESO COMPLETADO EXITOSAMENTE")
        self.window.after(1500, lambda: self._destruir_ventana())
    
    def _destruir_ventana(self):
        """Destruye la ventana de forma segura"""
        try:
            if self.window.winfo_exists():
                self.window.quit()  # Salir del mainloop
                self.window.destroy()  # Destruir ventana
        except:
            pass
    
    def _on_cancelled(self):
        """Proceso cancelado"""
        self._add_log_entry("❌ PROCESO CANCELADO")
        self.window.after(1000, self.window.destroy)
    
    def update_from_thread(self, filename, current, registros_nuevos=0):
        """Actualiza desde thread"""
        self.update_queue.put({
            'type': 'update',
            'filename': filename,
            'current': current,
            'registros_nuevos': registros_nuevos
        })
    
    def mark_complete(self):
        """Marca como completado"""
        self.update_queue.put({'type': 'complete'})
    
    def mark_cancelled(self):
        """Marca como cancelado"""
        self.update_queue.put({'type': 'cancelled'})
    
    def is_cancelled(self):
        """Verifica si fue cancelado"""
        return self.cancelled

# ============================================================================
# GENERADOR DE REPORTES
# ============================================================================

class GeneradorReportes:
    """Genera reportes detallados"""
    
    def __init__(self, directorio_salida: str, nombre_base: str, gestor_logs: GestorLogs):
        self.directorio_salida = directorio_salida
        self.nombre_base = nombre_base
        self.gestor_logs = gestor_logs
        self.config = ConfiguracionConsolidacion()
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.nombre_datos = f"{nombre_base}_DATOS_{timestamp}"
        self.nombre_reporte = f"{nombre_base}_REPORTE_{timestamp}"
    
    def generar_archivos_salida(self, df_consolidado: pl.DataFrame, resultados_procesamiento: List[Dict]):
        """Genera archivos de salida"""
        
        archivos_generados = []
        num_registros = len(df_consolidado)
        
        self.gestor_logs.logger.info(
            f"📁 Generando archivos de salida para {num_registros:,} registros..."
        )
        
        # 1. DATOS CONSOLIDADOS
        if num_registros > self.config.LIMITE_FILAS_EXCEL:
            # CSV
            self.gestor_logs.logger.info(
                f"⚠️ Archivo grande ({num_registros:,} filas) - Generando CSV..."
            )
            csv_path = os.path.join(self.directorio_salida, f"{self.nombre_datos}.csv")
            # include_bom=True para que Excel reconozca acentos correctamente
            df_consolidado.write_csv(csv_path, separator=';', include_bom=True)
            archivos_generados.append(('CSV Datos', csv_path))
            self.gestor_logs.logger.info(f"✓ CSV generado (UTF-8 BOM): {os.path.basename(csv_path)}")
        else:
            # Excel
            self.gestor_logs.logger.info(
                f"📊 Generando archivo Excel con {num_registros:,} registros..."
            )
            excel_path = os.path.join(self.directorio_salida, f"{self.nombre_datos}.xlsx")
            df_pandas = df_consolidado.to_pandas()
            
            self.gestor_logs.logger.info("   • Convirtiendo a pandas...")
            self.gestor_logs.logger.info("   • Escribiendo Excel (esto puede tomar 10-30 segundos)...")
            
            df_pandas.to_excel(excel_path, index=False, sheet_name="DATOS_CONSOLIDADOS")
            archivos_generados.append(('Excel Datos', excel_path))
            self.gestor_logs.logger.info(f"✓ Excel generado: {os.path.basename(excel_path)}")
        
        # 2. REPORTE MULTI-HOJA
        self.gestor_logs.logger.info("📋 Generando reporte de errores y estadísticas...")
        self._generar_reporte_completo(resultados_procesamiento, archivos_generados)
        
        return archivos_generados
    
    def _generar_reporte_completo(self, resultados: List[Dict], archivos_generados: List):
        """Genera reporte completo con todas las hojas"""
        
        excel_reporte = os.path.join(self.directorio_salida, f"{self.nombre_reporte}.xlsx")
        
        self.gestor_logs.logger.info("   • Consolidando errores de todos los archivos...")
        
        # Consolidar errores de todos los archivos
        todos_errores_numericos = []
        todos_errores_fechas = []
        todos_errores_validacion = []
        resumen_archivos = []
        
        for r in resultados:
            # Resumen
            resumen_archivos.append({
                'Archivo': r['filename'],
                'Procesado': 'Sí' if r['procesado'] else 'No',
                'Registros Leídos': r['registros_leidos'],
                'Registros Válidos': r['registros_validos'],
                'Filas Eliminadas': r['filas_eliminadas'],
                'Advertencias': r['advertencias'],
                'Errores Conversión': len(r['errores_conversion_numerica']),
                'Errores Fechas': len(r['errores_fechas']),
                'Errores Validación': len(r['errores_validacion'])
            })
            
            # Errores numéricos
            todos_errores_numericos.extend(r['errores_conversion_numerica'])
            
            # Errores fechas
            todos_errores_fechas.extend(r['errores_fechas'])
            
            # Errores validación
            todos_errores_validacion.extend(r['errores_validacion'])
        
        self.gestor_logs.logger.info(
            f"   • Preparando hojas del reporte "
            f"({len(todos_errores_numericos)} errores numéricos, "
            f"{len(todos_errores_fechas)} errores fechas)..."
        )
        
        # DataFrames
        df_resumen = pd.DataFrame(resumen_archivos)
        df_errores_numericos = pd.DataFrame(todos_errores_numericos)
        df_errores_fechas = pd.DataFrame(todos_errores_fechas)
        df_errores_validacion = pd.DataFrame(todos_errores_validacion)
        df_advertencias = pd.DataFrame(self.gestor_logs.advertencias)
        df_eliminadas = pd.DataFrame(self.gestor_logs.filas_eliminadas)
        df_estadisticas = pd.DataFrame([self.gestor_logs.estadisticas])
        
        # Escribir Excel
        self.gestor_logs.logger.info("   • Escribiendo Excel con 7 hojas (puede tomar 10-20 segundos)...")
        
        try:
            with pd.ExcelWriter(excel_reporte, engine='xlsxwriter') as writer:
                self.gestor_logs.logger.info("     - Hoja RESUMEN...")
                df_resumen.to_excel(writer, sheet_name="RESUMEN", index=False)
                
                self.gestor_logs.logger.info("     - Hoja ERRORES CONVERSION NUMERICA...")
                df_errores_numericos.to_excel(writer, sheet_name="ERRORES CONVERSION NUMERICA", index=False)
                
                self.gestor_logs.logger.info("     - Hoja ERRORES FECHAS...")
                df_errores_fechas.to_excel(writer, sheet_name="ERRORES FECHAS", index=False)
                
                self.gestor_logs.logger.info("     - Hoja ERRORES VALIDACION...")
                df_errores_validacion.to_excel(writer, sheet_name="ERRORES VALIDACION", index=False)
                
                self.gestor_logs.logger.info("     - Hoja ADVERTENCIAS...")
                df_advertencias.to_excel(writer, sheet_name="ADVERTENCIAS", index=False)
                
                self.gestor_logs.logger.info("     - Hoja FILAS ELIMINADAS...")
                df_eliminadas.to_excel(writer, sheet_name="FILAS ELIMINADAS", index=False)
                
                self.gestor_logs.logger.info("     - Hoja ESTADISTICAS...")
                df_estadisticas.to_excel(writer, sheet_name="ESTADISTICAS", index=False)
            
            archivos_generados.append(('Excel Reporte', excel_reporte))
            self.gestor_logs.logger.info(f"✓ Reporte generado: {os.path.basename(excel_reporte)}")
        
        except Exception as e:
            self.gestor_logs.logger.error(f"❌ Error generando reporte: {str(e)}")

# ============================================================================
# CONSOLIDADOR PRINCIPAL
# ============================================================================

class ConsolidadorLaboratorio:
    """Clase principal que orquesta la consolidación"""
    
    def __init__(self, carpeta_entrada: str, archivo_salida: str):
        self.carpeta_entrada = carpeta_entrada
        self.archivo_salida = archivo_salida
        self.nombre_carpeta = os.path.basename(carpeta_entrada)

        self.config = ConfiguracionConsolidacion()
        directorio_salida = os.path.dirname(archivo_salida)
        self.gestor_logs = GestorLogs(self.nombre_carpeta, directorio_salida)
        
        # Cargar configuraciones
        self.configuraciones = CargadorConfiguraciones(
            self.config.CONFIG_DIR,
            self.gestor_logs
        )
        
        # Verificar config
        config_ok, faltantes = self.configuraciones.verificar_archivos_config()
        if not config_ok:
            raise FileNotFoundError(f"Faltan archivos de configuración: {faltantes}")
        
        # Cargar columnas obligatorias
        if not self.configuraciones.cargar_columnas_obligatorias():
            raise Exception("Error cargando columnas obligatorias")
        
        # Cargar validaciones
        if not self.configuraciones.cargar_validaciones_rangos():
            raise Exception("Error cargando validaciones de rangos")
        
        # Procesador
        self.procesador = ProcesadorArchivos(self.configuraciones, self.gestor_logs)
    
    def _filtrar_archivos_correcciones(self, archivos: List[str]) -> List[str]:
        """
        **NUEVA FUNCIÓN V3.1**
        Filtra archivos para quedarse solo con versiones de corrección cuando existan.
        Si existe un archivo de corrección, descarta el original.
        Retorna lista de archivos a procesar (sin duplicados originales).
        """
        
        # Palabras clave de corrección (case-insensitive)
        palabras_correccion = ['CORRECCION', 'CORRECCIÓN', 'CORRECION', 'CORREGIDO']
        
        def extraer_prefijo(filepath: str) -> str:
            """
            Extrae el prefijo común del nombre del archivo.
            Patrón: NIT-DIVIPOLA-USP-NOMBRE-FECHA_INICIO-FECHA_FINAL
            """
            filename = os.path.basename(filepath)
            
            # Buscar hasta las dos últimas fechas YYYY-MM-DD
            # Patrón: cualquier cosa hasta -YYYY-MM-DD-YYYY-MM-DD
            match = re.match(r'^(.+-\d{4}-\d{2}-\d{2}-\d{4}-\d{2}-\d{2})', filename)
            if match:
                return match.group(1)
            
            # Fallback: usar todo excepto la parte final después del último guion
            # y la extensión
            partes = filename.rsplit('-', 1)
            if len(partes) == 2:
                return partes[0]
            
            # Si no se puede determinar, usar el nombre completo sin extensión
            return os.path.splitext(filename)[0]
        
        def es_correccion(filepath: str) -> bool:
            """Verifica si el archivo es una corrección"""
            filename_upper = os.path.basename(filepath).upper()
            return any(palabra in filename_upper for palabra in palabras_correccion)
        
        # Agrupar archivos por prefijo común
        grupos = {}
        for archivo in archivos:
            prefijo = extraer_prefijo(archivo)
            if prefijo not in grupos:
                grupos[prefijo] = []
            grupos[prefijo].append(archivo)
        
        # Filtrar: priorizar correcciones
        archivos_filtrados = []
        archivos_descartados = []
        
        for prefijo, lista_archivos in grupos.items():
            # Separar correcciones de originales
            correcciones = [f for f in lista_archivos if es_correccion(f)]
            originales = [f for f in lista_archivos if not es_correccion(f)]
            
            if correcciones:
                # Hay corrección(es) - tomar la primera corrección encontrada
                archivo_seleccionado = correcciones[0]
                archivos_filtrados.append(archivo_seleccionado)
                
                # Descartar todos los demás (originales y correcciones adicionales)
                descartados = [f for f in lista_archivos if f != archivo_seleccionado]
                
                if descartados:
                    archivos_descartados.extend(descartados)
                    
                    self.gestor_logs.registrar_evento(
                        "FILTRADO_CORRECCION",
                        os.path.basename(archivo_seleccionado),
                        f"✓ Archivo de CORRECCIÓN seleccionado. Descartados: {len(descartados)} archivo(s) original(es)",
                        "INFO"
                    )
                    
                    for desc in descartados:
                        self.gestor_logs.registrar_evento(
                            "ARCHIVO_DESCARTADO",
                            os.path.basename(desc),
                            "Descartado porque existe versión de CORRECCIÓN",
                            "WARNING"
                        )
            else:
                # No hay correcciones - procesar todos los archivos del grupo
                archivos_filtrados.extend(lista_archivos)
        
        # Log de resumen
        if archivos_descartados:
            self.gestor_logs.logger.info(
                f"🔄 FILTRADO DE CORRECCIONES: {len(archivos_descartados)} archivo(s) descartado(s) "
                f"por existir versiones de corrección"
            )
            self.gestor_logs.logger.info(
                f"✓ Archivos a procesar: {len(archivos_filtrados)} de {len(archivos)} total"
            )
        else:
            self.gestor_logs.logger.info(
                f"ℹ️ No se encontraron duplicados con correcciones. "
                f"Procesando todos los {len(archivos)} archivos"
            )
        
        return archivos_filtrados
    
    def ejecutar_consolidacion(self):
        """Ejecuta el proceso completo de consolidación"""
        
        self.gestor_logs.registrar_evento(
            "INICIO",
            "SISTEMA",
            f"Iniciando consolidación: {self.carpeta_entrada}",
            "INFO"
        )
        
        # Buscar archivos
        archivos_excel = glob.glob(os.path.join(self.carpeta_entrada, "*.xlsx"))
        
        # Filtrar archivos de laboratorio
        archivos_laboratorio = [
            f for f in archivos_excel
            if not any(excl in os.path.basename(f).upper()
                      for excl in ['COMPILADO', 'CONSOLIDADO', 'REPORTE'])
        ]
        
        self.gestor_logs.logger.info(f"📁 Archivos encontrados: {len(archivos_laboratorio)}")
        
        if len(archivos_laboratorio) == 0:
            messagebox.showwarning(
                "Sin Archivos",
                "No se encontraron archivos de laboratorio para procesar."
            )
            return
        
        # **NUEVO V3.1: Filtrar correcciones antes de procesar**
        self.gestor_logs.logger.info("=" * 70)
        self.gestor_logs.logger.info("🔍 FILTRANDO ARCHIVOS DE CORRECCIÓN")
        self.gestor_logs.logger.info("=" * 70)
        
        archivos_a_procesar = self._filtrar_archivos_correcciones(archivos_laboratorio)
        
        self.gestor_logs.incrementar_contador('archivos_totales', len(archivos_a_procesar))
        
        self.gestor_logs.logger.info("=" * 70)
        self.gestor_logs.logger.info(f"✓ Archivos finales a procesar: {len(archivos_a_procesar)}")
        self.gestor_logs.logger.info("=" * 70)
        
        # Ventana de progreso
        ventana_progreso = VentanaProgreso(len(archivos_a_procesar))
        
        # Variable para capturar excepciones del thread
        error_en_thread = {'error': None}
        
        # Procesar en thread
        def worker():
            try:
                self._procesar_archivos(archivos_a_procesar, ventana_progreso)
            except Exception as e:
                self.gestor_logs.logger.error(f"Error en worker: {str(e)}")
                error_en_thread['error'] = str(e)
                ventana_progreso.mark_cancelled()
        
        thread = threading.Thread(target=worker, daemon=False)
        thread.start()
        
        ventana_progreso.window.mainloop()
    
        # ✅ CAMBIO 3: Esperar a que el thread termine
        thread.join(timeout=5.0)  # Esperar máximo 5 segundos
        
        # ✅ CAMBIO 4: Si hay error, mostrarlo
        if error_en_thread['error']:
            messagebox.showerror(
                "Error en Procesamiento",
                f"Ocurrió un error:\n{error_en_thread['error']}"
            )
        
    def _procesar_archivos(self, archivos: List[str], ventana: VentanaProgreso):
        """Procesa todos los archivos"""
        
        dataframes_validos = []
        resultados_procesamiento = []
        
        for idx, archivo in enumerate(archivos, 1):
            if ventana.is_cancelled():
                self.gestor_logs.logger.warning("Proceso cancelado por usuario")
                ventana.mark_cancelled()
                return
            
            filename = os.path.basename(archivo)
            
            # Procesar archivo
            resultado = self.procesador.procesar_archivo(archivo)
            resultados_procesamiento.append(resultado)
            
            # Log
            if resultado['procesado']:
                self.gestor_logs.logger.info(
                    f"✓ {filename}: {resultado['registros_validos']} registros válidos"
                )
            else:
                self.gestor_logs.logger.warning(f"✗ {filename}: NO procesado")
                self.gestor_logs.incrementar_contador('archivos_descartados')
            
            # Actualizar ventana
            registros = resultado['registros_validos'] if resultado['procesado'] else 0
            ventana.update_from_thread(filename, idx, registros)
            
            # Recopilar DataFrames válidos
            if resultado['procesado'] and resultado['dataframe'] is not None:
                dataframes_validos.append(resultado['dataframe'])
        
        if len(dataframes_validos) == 0:
            self.gestor_logs.logger.error("❌ NO HAY DATOS VÁLIDOS PARA CONSOLIDAR")
            self.gestor_logs.finalizar_procesamiento()
            ventana.mark_complete()
            
            messagebox.showerror(
                "Sin Datos Válidos",
                f"❌ No se pudo consolidar ningún archivo.\n\n"
                f"Revise el archivo de log para detalles:\n{self.gestor_logs.archivo_log}"
            )
            return
        
        # Consolidar
        self.gestor_logs.logger.info(f"Consolidando {len(dataframes_validos)} DataFrames...")
        
        # ARMONIZAR COLUMNAS antes de concatenar
        df_consolidado = self._armonizar_y_concatenar_dataframes(dataframes_validos)
        
        # Eliminar duplicados (usando SOLO columnas esperadas, no EXTRACT)
        filas_antes = len(df_consolidado)
        df_consolidado = df_consolidado.unique(
            subset=self.config.COLUMNAS_ESPERADAS,
            keep='first'
        )
        duplicados = filas_antes - len(df_consolidado)
        
        if duplicados > 0:
            self.gestor_logs.incrementar_contador('duplicados_eliminados', duplicados)
            self.gestor_logs.logger.info(f"Duplicados eliminados: {duplicados}")
        
        self.gestor_logs.incrementar_contador('registros_consolidados', len(df_consolidado))
        
        # Finalizar
        self.gestor_logs.finalizar_procesamiento()
        
        # Generar salidas
        self.gestor_logs.logger.info("=" * 70)
        self.gestor_logs.logger.info("GENERANDO ARCHIVOS DE SALIDA")
        self.gestor_logs.logger.info("=" * 70)
        
        directorio_salida = os.path.dirname(self.archivo_salida)
        nombre_base = os.path.splitext(os.path.basename(self.archivo_salida))[0]
        
        generador = GeneradorReportes(directorio_salida, nombre_base, self.gestor_logs)
        archivos_generados = generador.generar_archivos_salida(
            df_consolidado,
            resultados_procesamiento
        )
        
        self.gestor_logs.logger.info("=" * 70)
        self.gestor_logs.logger.info("✓ TODOS LOS ARCHIVOS GENERADOS EXITOSAMENTE")
        self.gestor_logs.logger.info("=" * 70)
        
        ventana.mark_complete()
        
        # Mensaje final
        self._mostrar_resumen_final(archivos_generados)
    
    def _armonizar_y_concatenar_dataframes(self, dataframes: List[pl.DataFrame]) -> pl.DataFrame:
        """
        Selecciona solo las COLUMNAS_CONSOLIDADO (esperadas + EXTRACT) de cada DataFrame
        antes de concatenar, ignorando columnas adicionales
        """
        
        self.gestor_logs.logger.info(
            f"Armonizando {len(dataframes)} DataFrames con {len(self.config.COLUMNAS_CONSOLIDADO)} columnas"
        )
        
        dataframes_armonizados = []
        columnas_faltantes_global = set()
        
        for idx, df in enumerate(dataframes):
            # Identificar qué columnas tiene este DataFrame
            columnas_actuales = set(df.columns)
            columnas_requeridas = set(self.config.COLUMNAS_CONSOLIDADO)
            
            # Columnas que faltan
            columnas_faltantes = columnas_requeridas - columnas_actuales
            
            # Columnas extra que se ignorarán
            columnas_extra = columnas_actuales - columnas_requeridas
            
            if columnas_faltantes:
                columnas_faltantes_global.update(columnas_faltantes)
                
                # Log de columnas faltantes
                if 'Source.Name' in df.columns:
                    filename = df['Source.Name'][0]
                else:
                    filename = f"DataFrame_{idx}"
                
                self.gestor_logs.logger.warning(
                    f"⚠️ {filename}: faltan {len(columnas_faltantes)} columnas"
                )
                self.gestor_logs.logger.debug(
                    f"   Columnas faltantes: {', '.join(sorted(columnas_faltantes))}"
                )
                
                # Agregar columnas faltantes con NULL
                for col_faltante in columnas_faltantes:
                    df = df.with_columns(
                        pl.lit(None).cast(pl.Utf8, strict=False).alias(col_faltante)
                    )
            
            if columnas_extra:
                self.gestor_logs.logger.debug(
                    f"   Ignorando {len(columnas_extra)} columnas extra: {', '.join(sorted(list(columnas_extra)[:5]))}"
                    + ("..." if len(columnas_extra) > 5 else "")
                )
            
            # Asegurar que todas las columnas sean String para evitar conflictos de tipos
            columnas_a_convertir = {}
            for col_name in self.config.COLUMNAS_CONSOLIDADO:
                if col_name in df.columns:
                    columnas_a_convertir[col_name] = pl.col(col_name).cast(pl.Utf8, strict=False)

            if columnas_a_convertir:
                df = df.with_columns(**columnas_a_convertir)

            # Seleccionar SOLO las columnas consolidado en el orden correcto
            df_seleccionado = df.select(self.config.COLUMNAS_CONSOLIDADO)
            
            dataframes_armonizados.append(df_seleccionado)
        
        # Log de resumen
        if columnas_faltantes_global:
            self.gestor_logs.logger.warning(
                f"⚠️ Columnas faltantes en algunos archivos: {', '.join(sorted(columnas_faltantes_global))}"
            )
        
        # Concatenar DataFrames armonizados
        self.gestor_logs.logger.info("Concatenando DataFrames armonizados...")
        
        try:
            df_consolidado = pl.concat(dataframes_armonizados, how='vertical')
            self.gestor_logs.logger.info(
                f"✓ Consolidación exitosa: {len(df_consolidado):,} registros, "
                f"{len(df_consolidado.columns)} columnas"
            )
            return df_consolidado
        
        except Exception as e:
            self.gestor_logs.logger.error(f"❌ Error concatenando DataFrames: {str(e)}")
            raise
    
    def _mostrar_resumen_final(self, archivos_generados: List[Tuple]):
        """Muestra resumen final"""
        
        stats = self.gestor_logs.estadisticas
        
        mensaje_archivos = "\n".join([
            f"  • {tipo}: {os.path.basename(path)}"
            for tipo, path in archivos_generados
        ])
        
        mensaje = f"""✅ CONSOLIDACIÓN COMPLETADA

📊 ESTADÍSTICAS:
  • Archivos procesados: {stats['archivos_procesados']}/{stats['archivos_totales']}
  • Archivos descartados: {stats['archivos_descartados']}
  • Registros consolidados: {stats['registros_consolidados']:,}
  • Duplicados eliminados: {stats['duplicados_eliminados']:,}

🗑️ FILAS ELIMINADAS:
  • Por columnas críticas vacías: {stats['filas_eliminadas_criticas']}
  • Por fechas inválidas: {stats['filas_eliminadas_fechas']}
  • Por valores no numéricos: {stats['filas_eliminadas_numericas']}
  • Por resultados = 0: {stats['filas_eliminadas_resultados_cero']}

⚠️ VALIDACIONES:
  • Filas con advertencias: {stats['filas_con_advertencias']}
  • Errores conversión numérica: {stats['errores_conversion_numerica']}
  • Errores de fechas: {stats['errores_fechas']}
  • Fechas normalizadas: {stats['fechas_normalizadas']}
  • Errores de rangos: {stats['errores_rangos']}

⏱️ Tiempo: {stats['duracion_total']}

📁 ARCHIVOS GENERADOS:
{mensaje_archivos}
"""
        
        messagebox.showinfo("Consolidación Completada", mensaje)

# ============================================================================
# FUNCIÓN PRINCIPAL
# ============================================================================

def main():
    """Función principal"""
    
    root = tk.Tk()
    root.withdraw()
    
    try:
        # Seleccionar carpeta
        carpeta = filedialog.askdirectory(
            title="Seleccione carpeta con archivos de laboratorio"
        )
        
        if not carpeta:
            return
        
        # Nombre sugerido
        timestamp = datetime.now().strftime("%Y%m%d")
        nombre_sugerido = f"CONSOLIDADO_LABORATORIO_{timestamp}.xlsx"
        
        # Archivo de salida
        archivo_salida = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=nombre_sugerido,
            filetypes=[("Excel files", "*.xlsx"), ("CSV files", "*.csv")],
            title="Guardar consolidado como"
        )
        
        if not archivo_salida:
            return
        
        # Ejecutar
        consolidador = ConsolidadorLaboratorio(carpeta, archivo_salida)
        consolidador.ejecutar_consolidacion()
    
    except FileNotFoundError as e:
        messagebox.showerror(
            "Error de Configuración",
            f"Archivos de configuración faltantes:\n\n{str(e)}"
        )
    
    except Exception as e:
        messagebox.showerror(
            "Error Crítico",
            f"Error inesperado:\n\n{str(e)}\n\nRevise el archivo .log para detalles."
        )
    
    finally:
        # ✅ CAMBIO: Cerrar root y salir explícitamente
        try:
            root.destroy()
        except:
            pass
        
        # ✅ Salir del programa limpiamente
        import sys
        sys.exit(0)

if __name__ == "__main__":
    main()