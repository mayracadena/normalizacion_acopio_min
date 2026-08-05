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
from normalizador_periodo_liquidado import NormalizadorPeriodoLiquidado
# ============================================================================
# CONFIGURACIÓN DEL SISTEMA
# ============================================================================
class ConfiguracionPreprocesamiento:
    MAX_WORKERS: int = 8
    NOMBRES_HOJA_OBJETIVO: list = ["REG. LIQUIDACIÓN LECHE", "REG. LIQUIDACION LECHE"]
    FECHA_ACTUAL = datetime.now()
    EXCEL_ROW_LIMIT: int = 1048000
    FUZZY_THRESHOLD: int = 80
    INCONSISTENCY_THRESHOLD: float = 0.9
    
    # Umbrales de calidad de datos
    UMBRAL_DATOS_VALIDOS: float = 0.1  # Al menos 10% de filas con datos válidos

    # Nombres de subcarpetas (las inconsistencias van a Procesamiento;
    # se identifican en la columna Categoría del reporte de PREPROCESAMIENTO)
    CARPETA_NO_COMPATIBLES: str = "Archivos NO compatibles"
    CARPETA_PROCESAMIENTO: str = "Procesamiento"

    # Archivos de configuración
    CONFIG_DIR: str = "config"
    MAPEO_CABECEROS_FILE: str = "cabeceros_mapeo.xlsx"
    VALIDACIONES_FILE: str = "validaciones_rangos.xlsx"
    EXCEPCIONES_FECHAS_FILE: str = "NORMALIZACION FECHA DE LIQUIDACION.xlsx"
    CONCEPTO_PAGO_FILE: str = "normalizacion_concepto_pago.xlsx"
    HOJA_EXCEPCIONES_FECHAS: str = "normalizacion_fecha"
    HOJA_VALIDACIONES: str = "liquidacion"

    # Columnas obligatorias críticas
    COLUMNAS_CRITICAS = [
        "COMPROBANTE DE PAGO",
        "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
        "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
        "FECHA DE LIQUIDACIÓN",
        "NÚMERO TOTAL DE LITROS COMPRADOS",
    ]

    # Columnas de fechas a normalizar
    COLUMNAS_FECHAS = [
        "FECHA DE LIQUIDACIÓN"
    ]

    # Columnas numéricas
    COLUMNAS_NUMERICAS = [
        "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
        "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
        "PROMEDIO MÓVIL % PROTEÍNA",
        "PROMEDIO MÓVIL % GRASA",
        "PROMEDIO MÓVIL % SOLIDOS TOTALES",
        "PROMEDIO MÓVIL % UFC/ML X 1000",
        "PROMEDIO MÓVIL % RCS/ML X 1000",
        "CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)",
        "CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)",
        "HATO CERTIFICADO EN BPG ($/LT)",
        "BONIFICACIÓN POR FRIO ($/LT)",
        "BONIFICACIONES HIGIÉNICAS ($/LT) ",
        "BONIFICACIONES VOLUNTARIAS ($/LT) ",
        "DESCUENTO POR TRANSPORTE ($/LT)",
        "PRECIO PAGADO CALIDAD COMPOSICIONAL POR LITRO DE LECHE CRUDA ($/LT)",
        "PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)",
        "NÚMERO TOTAL DE LITROS COMPRADOS",
        "CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993",
        "TOTAL A PAGAR ($)"
    ]

    # Columnas que son NITs/CÉDULAs
    COLUMNAS_NIT_CEDULA = [
        "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
        "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
    ]

    # Columnas de análisis (deben tener valores reales, no N/A ni 0)
    COLUMNAS_ANALISIS = [
        "PROMEDIO MÓVIL % PROTEÍNA",
        "PROMEDIO MÓVIL % GRASA",
        "PROMEDIO MÓVIL % SOLIDOS TOTALES",
        "NÚMERO TOTAL DE LITROS COMPRADOS",
        "TOTAL A PAGAR ($)"
    ]
    
    REFERENCE_HEADERS = [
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
    "BONIFICACIONES HIGIÉNICAS ($/LT) ",
    "BONIFICACIONES VOLUNTARIAS ($/LT) ",
    "DESCUENTO POR TRANSPORTE ($/LT)",
    "PRECIO PAGADO CALIDAD COMPOSICIONAL POR LITRO DE LECHE CRUDA ($/LT)",
    "PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)",
    "NÚMERO TOTAL DE LITROS COMPRADOS",
    "CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993",
    "TOTAL A PAGAR ($)"
    ]
# ============================================================================
# GESTOR DE LOGS
# ============================================================================
class GestorLogs:
    def __init__(self, nombre_carpeta: str, directorio_base: str = None):
        self.logs_procesamiento = []
        self.logs_errores = []
        self.filas_eliminadas = []
        self.estadisticas = {
        'archivos_procesados': 0,
        'archivos_con_errores': 0,
        'archivos_no_compatibles': 0,
        'archivos_inconsistencias': 0,
        'archivos_hoja_no_estandar': 0,
        'archivos_sin_datos_validos': 0,
        'archivos_descartados_correccion': 0,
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
        nombre_log = f"logs_preprocesamiento_liquidacion_{nombre_carpeta}_{timestamp}.log"

        # Si se proporciona directorio_base, guardar ahí; si no, en el directorio actual
        if directorio_base:
            self.archivo_log = os.path.join(directorio_base, nombre_log)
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

    # Métodos de patrones (idénticos al código de laboratorio)
    def _patron_serial_excel(self, valor: str) -> Optional[str]:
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
        patron1 = r'^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$'
        match = re.match(patron1, valor.strip())
        
        if match:
            anio = match.group(1)
            mes = match.group(2).zfill(2)
            dia = match.group(3).zfill(2)
            resultado = f"{dia}/{mes}/{anio}"
            try:
                fecha_obj = datetime.strptime(resultado, '%d/%m/%Y')
                if self.FECHA_MIN <= fecha_obj <= self.FECHA_MAX:
                    return resultado
            except:
                return None
        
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
        patron = r'DD[_\s]*(\d{1,2})[_\s]*MM[_\s]*(\d{1,2})[_\s]*AA[_\s]*(\d{4})'
        match = re.search(patron, valor, re.IGNORECASE)
        
        if match:
            dia = match.group(1).zfill(2)
            mes = match.group(2).zfill(2)
            anio = match.group(3)
            resultado = f"{dia}/{mes}/{anio}"
            try:
                fecha_obj = datetime.strptime(resultado, '%d/%m/%Y')
                if self.FECHA_MIN <= fecha_obj <= self.FECHA_MAX:
                    return resultado
            except:
                return None
        return None

    def _extraer_fechas_de_rango(self, valor: str) -> Optional[str]:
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
        match = re.search(r'(\d{1,2}/\d{1,2}/\d{2,4})\s+(\d{1,2}/\d{1,2}/\d{2,4})$', valor)
        if match:
            return self._extraer_fechas_de_rango(valor)
        return None

    def _patron_rango_guion(self, valor: str) -> Optional[str]:
        match = re.search(r'(\d{1,2}/\d{1,2}/\d{2,4})\s*-\s*(\d{1,2}/\d{1,2}/\d{2,4})', valor)
        if match:
            return self._extraer_fechas_de_rango(valor)
        return None

    def _patron_rango_a(self, valor: str) -> Optional[str]:
        match = re.search(r'(\d{1,2}/\d{1,2}/\d{2,4})\s+[aA]\s+(\d{1,2}/\d{1,2}/\d{2,4})', valor, re.IGNORECASE)
        if match:
            return self._extraer_fechas_de_rango(valor)
        return None

    def _patron_rango_al(self, valor: str) -> Optional[str]:
        match = re.search(r'(\d{1,2}/\d{1,2}/\d{2,4})\s+[aA][lL]\s+(\d{1,2}/\d{1,2}/\d{2,4})', valor, re.IGNORECASE)
        if match:
            return self._extraer_fechas_de_rango(valor)
        return None

    def _patron_rango_y(self, valor: str) -> Optional[str]:
        match = re.search(r'(\d{1,2}/\d{1,2}/\d{2,4})\s+y\s+(\d{1,2}/\d{1,2}/\d{2,4})', valor, re.IGNORECASE)
        if match:
            return self._extraer_fechas_de_rango(valor)
        return None

    def _patron_hora(self, valor: str) -> Optional[str]:
        match = re.match(r'(\d{1,2}/\d{1,2}/\d{2,4})\s+\d{1,2}:\d{2}', valor)
        if match:
            fecha = match.group(1)
            return self._normalizar_ddmmyyyy_flexible(fecha)
        return None

    def _patron_parentesis(self, valor: str) -> Optional[str]:
        match = re.match(r'\((\d{1,2}/\d{1,2}/\d{2,4})\)', valor)
        if match:
            fecha = match.group(1)
            return self._normalizar_ddmmyyyy_flexible(fecha)
        return None

    def _patron_formato_us(self, valor: str) -> Optional[str]:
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
        try:
            fecha = datetime.strptime(fecha_str, '%d/%m/%Y')
            return self.FECHA_MIN <= fecha <= self.FECHA_MAX
        except:
            return False
        
# ============================================================================
# NORMALIZADOR DE TEXTO
# ============================================================================
class NormalizadorTexto:
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
        
    @staticmethod
    def eliminar_acentos(texto: str) -> str:
        if pd.isna(texto):
            return ""
        try:
            texto_nfd = unicodedata.normalize('NFD', str(texto))
            return re.sub(r'[\u0300-\u036f]', '', texto_nfd)
        except Exception:
            return str(texto)

    def normalizar_texto_completo(self, texto: str) -> str:
        if pd.isna(texto):
            return ""
        try:
            texto = str(texto).strip()
            texto = re.sub(r'[_\s]+', ' ', texto)
            texto = self.eliminar_acentos(texto)
            return texto.upper()
        except Exception as e:
            return str(texto).upper()

    def normalizar_encabezado(self, header: str) -> str:
        """Normaliza encabezados, asegurando espacio antes de ($/LT)."""
        header = self.normalizar_texto_completo(header)
        
        # Mapeo específico de encabezados
        mapeos = {
            "BONIFICACIONES HIGIENICAS ($/LT)": "BONIFICACIONES HIGIÉNICAS ($/LT) ",
            "BONIFICACIONES VOLUNTARIAS ($/LT)": "BONIFICACIONES VOLUNTARIAS ($/LT) ",
            "PRECIO FINAL POR LITRO DE LECHE CRUDA ($/LT)": "PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)",
            "PRECIO RESOLUCIÓN 017 DE 2012 POR LITRO DE LECHE CRUDA ($/LT)": "PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)",
            "TIPO DE PROVEEDOR DE LECHE CRUDA": "TIPO DE PROVEEDOR",
            "CUOTA FOMENTO GANADERO Y LECHERO": "CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993",
            "PERIODO DE LIQUIDACION": "PERIODO LIQUIDADO",
        }
        
        for key, value in mapeos.items():
            if key in header:
                return value
                
        return header
    
# ============================================================================
# CARGADOR DE CONFIGURACIONES
# ============================================================================
class CargadorConfiguraciones:
    """Carga archivos de configuración desde Excel"""
    def __init__(self, config_dir: str, gestor_logs: GestorLogs):
        self.config_dir = config_dir
        self.gestor_logs = gestor_logs
        self.mapeo_cabeceros = {}
        self.validaciones = {}
        self.columnas_criticas = []
        self.columnas_eliminar_si_vacias = []
        self.excepciones_fechas_path = None
        self.mapeo_concepto_pago = {}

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
            # Intentar cargar hoja específica de liquidación
            try:
                df = pd.read_excel(archivo_mapeo, sheet_name='mapeo_cabeceros_liquidacion')
            except:
                # Fallback a hoja genérica
                df = pd.read_excel(archivo_mapeo, sheet_name='mapeo_cabeceros')
            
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
                normalizado = str(row['Cabecero Normalizado'])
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
            df = pd.read_excel(archivo_validaciones, sheet_name=ConfiguracionPreprocesamiento.HOJA_VALIDACIONES)
            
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

    def cargar_columnas_obligatorias(self) -> bool:
        """Carga columnas obligatorias desde la hoja columnas_obligatorias_liq del cabeceros_mapeo.xlsx"""
        archivo_mapeo = os.path.join(self.config_dir, ConfiguracionPreprocesamiento.MAPEO_CABECEROS_FILE)

        try:
            df = pd.read_excel(archivo_mapeo, sheet_name='columnas_obligatorias_liq')

            if 'Columna' not in df.columns:
                self.gestor_logs.registrar_evento(
                    "ERROR_CONFIG", "COLUMNAS_OBLIGATORIAS",
                    "La hoja 'columnas_obligatorias_liq' no tiene la columna 'Columna'",
                    "ERROR"
                )
                return False

            self.columnas_criticas = df['Columna'].dropna().str.strip().tolist()

            if 'Accion_Si_Vacia' in df.columns:
                self.columnas_eliminar_si_vacias = (
                    df[df['Accion_Si_Vacia'].str.strip().str.upper() == 'ELIMINAR_FILA']['Columna']
                    .dropna().str.strip().tolist()
                )
            else:
                self.columnas_eliminar_si_vacias = list(self.columnas_criticas)

            self.gestor_logs.logger.info(
                f"Cargadas {len(self.columnas_criticas)} columnas obligatorias de liquidación "
                f"({len(self.columnas_eliminar_si_vacias)} con acción ELIMINAR_FILA)"
            )
            return True

        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_OBLIGATORIAS", "SISTEMA",
                f"Error cargando columnas obligatorias: {str(e)}",
                "ERROR", traceback.format_exc()
            )
            return False

    def obtener_path_excepciones_fechas(self) -> str:
        """Retorna la ruta del archivo de excepciones de fechas"""
        return os.path.join(self.config_dir, ConfiguracionPreprocesamiento.EXCEPCIONES_FECHAS_FILE)

    @staticmethod
    def _normalizar_clave_concepto(texto: str) -> str:
        """Normaliza un texto para usarlo como clave de búsqueda (sin tildes, mayúsculas, sin guiones bajos)."""
        try:
            texto = str(texto).strip()
            texto = re.sub(r'[_]+', ' ', texto)
            texto = re.sub(r'\s+', ' ', texto)
            texto_nfd = unicodedata.normalize('NFD', texto)
            texto = re.sub(r'[̀-ͯ]', '', texto_nfd)
            return texto.upper()
        except Exception:
            return str(texto).upper()

    def _crear_config_concepto_pago(self, ruta: str):
        """Crea el archivo de configuración con variaciones iniciales conocidas."""
        variaciones_default = [
            ("Proteina y Grasa",         "Proteina y Grasa"),
            ("Proteína y Grasa",         "Proteina y Grasa"),
            ("PROTEINA Y GRASA",         "Proteina y Grasa"),
            ("PROTEINA_GRASA",           "Proteina y Grasa"),
            ("proteina y grasa",         "Proteina y Grasa"),
            ("Proteína y grasa",         "Proteina y Grasa"),
            ("Solidos Totales",          "Solidos Totales"),
            ("Sólidos Totales",          "Solidos Totales"),
            ("SOLIDOS TOTALES",          "Solidos Totales"),
            ("SOLIDOS_TOTALES",          "Solidos Totales"),
            ("solidos totales",          "Solidos Totales"),
            ("Sólidos totales",          "Solidos Totales"),
            ("Precio Promedio Nacional", "Precio Promedio Nacional"),
            ("PRECIO PROMEDIO NACIONAL", "Precio Promedio Nacional"),
            ("precio promedio nacional", "Precio Promedio Nacional"),
            ("Precio promedio Nacional", "Precio Promedio Nacional"),
            ("Precio Promedio nacional", "Precio Promedio Nacional"),
            ("PRECIO_PROMEDIO_NACIONAL", "Precio Promedio Nacional"),
        ]
        df = pd.DataFrame(variaciones_default, columns=["Variacion", "Valor Correcto"])
        os.makedirs(os.path.dirname(ruta), exist_ok=True)
        df.to_excel(ruta, index=False)
        self.gestor_logs.logger.info(f"Archivo de configuración creado con valores por defecto: {ruta}")

    def cargar_mapeo_concepto_pago(self) -> bool:
        """Carga el mapeo de concepto de pago desde Excel. Crea el archivo si no existe."""
        ruta = os.path.join(self.config_dir, ConfiguracionPreprocesamiento.CONCEPTO_PAGO_FILE)

        if not os.path.exists(ruta):
            self.gestor_logs.logger.warning(
                f"Archivo '{ConfiguracionPreprocesamiento.CONCEPTO_PAGO_FILE}' no encontrado. "
                "Creando con variaciones por defecto..."
            )
            self._crear_config_concepto_pago(ruta)

        try:
            df = pd.read_excel(ruta)

            if 'Variacion' not in df.columns or 'Valor Correcto' not in df.columns:
                self.gestor_logs.registrar_evento(
                    "ERROR_CONFIG", "CONCEPTO_PAGO",
                    "El archivo de concepto de pago no tiene las columnas requeridas: 'Variacion' y 'Valor Correcto'",
                    "ERROR"
                )
                return False

            for _, row in df.iterrows():
                variacion = str(row['Variacion']).strip()
                valor_correcto = str(row['Valor Correcto']).strip()
                if variacion and valor_correcto and variacion != 'nan' and valor_correcto != 'nan':
                    clave = self._normalizar_clave_concepto(variacion)
                    self.mapeo_concepto_pago[clave] = valor_correcto

            self.gestor_logs.logger.info(
                f"Cargados {len(self.mapeo_concepto_pago)} mapeos de concepto de pago"
            )
            return True

        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_CONCEPTO_PAGO", "SISTEMA",
                f"Error cargando mapeo concepto de pago: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            return False

# ============================================================================
# NORMALIZADOR DE CABECEROS
# ============================================================================
class NormalizadorCabeceros:
    """Normaliza cabeceros usando mapeo configurable y fuzzy matching"""
    def __init__(self, mapeo: Dict[str, str], gestor_logs: GestorLogs):
        self.mapeo = mapeo
        self.gestor_logs = gestor_logs
        self.normalizador_texto = NormalizadorTexto(gestor_logs)
        self.fuzzy_threshold = ConfiguracionPreprocesamiento.FUZZY_THRESHOLD

    def buscar_mejor_coincidencia(self, cabecero: str) -> Tuple[Optional[str], int, str]:
        """Busca la mejor coincidencia usando fuzzy matching"""
        cabecero_norm = self.normalizador_texto.normalizar_texto_completo(cabecero)
        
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
        """Normaliza una lista de cabeceros y evita nombres duplicados.

        Dos nombres originales distintos pueden apuntar por configuración o por
        coincidencia difusa al mismo cabecero oficial. Pandas permite asignar esos
        nombres duplicados, pero luego ``data[columna]`` devuelve un DataFrame en
        vez de una Series y provoca el error "truth value of a Series is
        ambiguous". La columna cuyo nombre original coincide exactamente con el
        oficial conserva el nombre canónico; las demás se preservan con un nombre
        único y quedan registradas como advertencia.
        """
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

        # Resolver colisiones producidas por el propio mapeo. Se hace después de
        # normalizar toda la lista para poder priorizar el cabecero original que
        # ya coincide exactamente con el nombre oficial.
        grupos = {}
        for idx, normalizado in enumerate(cabeceros_normalizados):
            grupos.setdefault(normalizado, []).append(idx)

        nombres_unicos = list(cabeceros_normalizados)
        usados = {
            nombre for nombre, indices in grupos.items()
            if len(indices) == 1
        }

        for nombre_normalizado, indices in grupos.items():
            if len(indices) == 1:
                continue

            nombre_oficial_norm = self.normalizador_texto.normalizar_texto_completo(nombre_normalizado)
            indice_principal = next(
                (
                    idx for idx in indices
                    if self.normalizador_texto.normalizar_texto_completo(cabeceros[idx])
                    == nombre_oficial_norm
                ),
                indices[0]
            )
            nombres_unicos[indice_principal] = nombre_normalizado
            usados.add(nombre_normalizado)

            numero_duplicada = 2
            for idx in indices:
                if idx == indice_principal:
                    continue

                original = str(cabeceros[idx]).strip()
                candidato = original
                if not candidato or candidato in usados or candidato == nombre_normalizado:
                    while True:
                        candidato = f"{nombre_normalizado}__DUPLICADA_{numero_duplicada}"
                        numero_duplicada += 1
                        if candidato not in usados:
                            break

                nombres_unicos[idx] = candidato
                usados.add(candidato)

                detalle = (
                    f"El cabecero '{original}' también se normalizaba como "
                    f"'{nombre_normalizado}'. Se conservó como '{candidato}' para evitar columnas duplicadas"
                )
                errores.append({
                    'archivo': archivo,
                    'columna_original': original,
                    'posicion': idx + 1,
                    'error': detalle
                })
                self.gestor_logs.registrar_evento(
                    "CABECERO_NORMALIZADO_DUPLICADO",
                    archivo,
                    detalle,
                    "WARNING"
                )
        
        return nombres_unicos, errores
    
# ============================================================================
# GESTOR DE ARCHIVOS (con filtrado CORRECCION)
# ============================================================================
class GestorArchivos:
    """Gestiona archivos y filtra versiones CORRECCION"""
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs

    def extraer_nombre_base(self, nombre_archivo: str) -> str:
        """Extrae el nombre base del archivo hasta la fecha final (inclusive)"""
        # Patrón: NIT-DIVIPOLA-USP-LIQUID-FECHAINICIO-FECHAFINAL
        patron = r'^(\d+)-(\d+)-(\d+)-LIQUID-(\d{4}-\d{2}-\d{2})-(\d{4}-\d{2}-\d{2})'
        match = re.match(patron, nombre_archivo)
        if match:
            return match.group(0)
        
        # Fallback
        return nombre_archivo.split('-LIQUID-')[0] if '-LIQUID-' in nombre_archivo else nombre_archivo

    def tiene_correccion(self, nombre_archivo: str) -> bool:
        """Verifica si el archivo contiene la palabra CORRECCION"""
        nombre_normalizado = nombre_archivo.upper()
        variaciones = ['CORREGIDO', 'CORRECCION', 'CORRECION']
        return any(variacion in nombre_normalizado for variacion in variaciones)

    def filtrar_archivos_corregidos(self, archivos: List[str]) -> Tuple[List[str], List[Dict]]:
        """
        Filtra archivos priorizando versiones CORREGIDO.
        Retorna: (archivos_a_procesar, info_archivos_descartados)
        """
        # Agrupar archivos por nombre base
        grupos = {}
        for archivo in archivos:
            nombre = os.path.basename(archivo)
            nombre_base = self.extraer_nombre_base(nombre)
            if nombre_base not in grupos:
                grupos[nombre_base] = []
            grupos[nombre_base].append(archivo)
        
        archivos_a_procesar = []
        info_descartados = []
        
        for nombre_base, lista_archivos in grupos.items():
            # Separar corregidos y no corregidos
            corregidos = [a for a in lista_archivos if self.tiene_correccion(os.path.basename(a))]
            no_corregidos = [a for a in lista_archivos if not self.tiene_correccion(os.path.basename(a))]
            
            if corregidos:
                # Si hay corregidos, usar solo esos
                archivos_a_procesar.extend(corregidos)
                
                # Registrar información de archivos descartados
                for archivo_descartado in no_corregidos:
                    info_descartados.append({
                        'Nombre_Base': nombre_base,
                        'Archivo_Descartado': os.path.basename(archivo_descartado),
                        'Ruta_Completa': archivo_descartado,
                        'Archivo_Corregido_Usado': ', '.join([os.path.basename(c) for c in corregidos]),
                        'Motivo': 'Existe versión CORREGIDO'
                    })
                
                if no_corregidos:
                    self.gestor_logs.registrar_evento(
                        "PRIORIZACION_CORREGIDO",
                        nombre_base,
                        f"Descartando {len(no_corregidos)} archivo(s) no corregido(s), usando {len(corregidos)} corregido(s)",
                        "INFO"
                    )
                    self.gestor_logs.incrementar_contador('archivos_descartados_correccion', len(no_corregidos))
            else:
                # Si no hay corregidos, usar los no corregidos
                archivos_a_procesar.extend(no_corregidos)
        
        return archivos_a_procesar, info_descartados

# ============================================================================
# PROCESADOR DE ARCHIVOS (con validación de calidad)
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
        self.normalizador_texto = NormalizadorTexto(gestor_logs)
        self.normalizador_periodo = NormalizadorPeriodoLiquidado()

    def _es_valor_util(self, valor: any) -> bool:
        """
        Determina si un valor es útil (no es N/A, vacío, o cero en contextos inapropiados)
        """
        if pd.isna(valor) or valor == '' or valor is None:
            return False
        
        valor_str = str(valor).strip().upper()
        
        # Valores explícitamente inválidos
        valores_invalidos = ['N/A', 'NA', 'N / A', 'N /A', 'N/ A', 'NULL', 'NONE', '-', 'ND', 'N.D.']
        if valor_str in valores_invalidos:
            return False
        
        return True

    def _es_reporte_sin_compras(self, data: pd.DataFrame) -> bool:
        """Detecta si el archivo es un reporte de cero compras (NIT proveedor == 0 en todas las filas)"""
        col_proveedor = "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
        if col_proveedor not in data.columns:
            return False
        nits = data[col_proveedor].dropna().astype(str).str.strip().str.replace(r'[^\d]', '', regex=True)
        return len(nits) > 0 and (nits == "0").all()

    def validar_calidad_datos(self, data: pd.DataFrame, file_name: str) -> Tuple[bool, str]:
        """
        Valida que el archivo tenga datos útiles y de calidad
        Retorna: (es_valido, mensaje_error)
        """

        # Detectar reporte sin compras (NIT proveedor = 0): se omiten validaciones
        # de datos de análisis y de longitud del NIT proveedor
        es_sin_compras = self._es_reporte_sin_compras(data)
        if es_sin_compras:
            self.gestor_logs.registrar_evento(
                "REPORTE_SIN_COMPRAS",
                file_name,
                "Archivo detectado como reporte de cero compras (NIT proveedor = 0). Validaciones de análisis omitidas.",
                "INFO"
            )
            return True, ""

        # 1. Verificar columnas críticas tienen suficientes valores válidos
        for columna in self.configuraciones.columnas_criticas:
            if columna not in data.columns:
                continue
            
            valores_validos = 0
            for valor in data[columna]:
                # COMPROBANTE DE PAGO puede ser N/A legítimamente (ej. pago sin número)
                if columna == "COMPROBANTE DE PAGO" and not (pd.isna(valor) or valor == '' or valor is None):
                    valores_validos += 1
                elif columna != "COMPROBANTE DE PAGO" and self._es_valor_util(valor):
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
                    valor_num = float(valor)
                    # Para datos de análisis, queremos valores > 0
                    if valor_num > 0:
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
        filas_eliminadas = []
        original_rows = len(data)

        # Eliminar filas completamente vacías
        data_clean = data.dropna(how='all').reset_index(drop=True)
        eliminated_vacias = original_rows - len(data_clean)
        
        if eliminated_vacias > 0:
            self.gestor_logs.incrementar_contador('filas_eliminadas_vacias', eliminated_vacias)
            for i in range(eliminated_vacias):
                filas_eliminadas.append({
                    'archivo': archivo,
                    'razon': 'fila_completamente_vacia',
                    'fila_idx': f'múltiples',
                    'detalles': f'Total de {eliminated_vacias} filas vacías eliminadas'
                })

        # Eliminar filas con obligatorias vacías
        obligatorias_presentes = [col for col in self.configuraciones.columnas_criticas if col in data_clean.columns]
        indices_a_eliminar = []
        
        if obligatorias_presentes:
            for idx in data_clean.index:
                row = data_clean.loc[idx]
                vacias = [col for col in obligatorias_presentes 
                        if pd.isna(row.get(col)) or str(row.get(col, '')).strip() == '']
                
                # Si TODAS las obligatorias están vacías, eliminar
                if len(vacias) == len(obligatorias_presentes):
                    indices_a_eliminar.append(idx)
                    filas_eliminadas.append({
                        'archivo': archivo,
                        'razon': 'obligatorias_todas_vacias',
                        'fila_idx': idx + 2,
                        'detalles': f"Todas las columnas obligatorias vacías: {', '.join(vacias)}"
                    })
            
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
        
        return data_clean, filas_eliminadas

    def normalizar_fechas_columnas(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[Dict]]:
        """Normaliza todas las columnas de fecha del DataFrame"""
        errores_fechas = []
        
        for columna in self.config.COLUMNAS_FECHAS:
            if columna not in data.columns:
                continue
            
            for idx, valor in data[columna].items():
                if pd.isna(valor) or valor == '':
                    continue
                
                resultado = self.normalizador_fechas.normalizar(valor, archivo, idx, columna)
                
                if resultado['normalizado'] != str(valor):
                    data.at[idx, columna] = resultado['normalizado']
                
                if not resultado['valido']:
                    errores_fechas.append({
                        'archivo': archivo,
                        'columna': columna,
                        'fila': idx + 2,
                        'valor_original': str(valor),
                        'valor_normalizado': resultado['normalizado'],
                        'metodo': resultado['metodo'],
                        'error': 'Fecha fuera de rango' if resultado['normalizado'] else 'No se pudo normalizar'
                    })
        
        return data, errores_fechas

    def normalizar_periodo_liquidado(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[Dict]]:
        """Normaliza la columna PERIODO LIQUIDADO al formato: dd/mm/aaaa a dd/mm/aaaa"""
        errores_periodo = []

        if 'PERIODO LIQUIDADO' not in data.columns:
            return data, errores_periodo

        self.gestor_logs.logger.info(f"   Normalizando columna PERIODO LIQUIDADO...")

        # Normalizar la columna
        data = self.normalizador_periodo.normalizar_columna(data, columna='PERIODO LIQUIDADO')

        # Recopilar errores
        for idx, row in data.iterrows():
            if row.get('PERIODO LIQUIDADO_ERROR') == 'SI':
                errores_periodo.append({
                    'archivo': archivo,
                    'fila': idx + 2,  # +2 porque Excel empieza en 1 y hay fila de encabezado
                    'valor_original': str(row.get('PERIODO LIQUIDADO', '')),
                    'valor_normalizado': str(row.get('PERIODO LIQUIDADO', '')),
                    'tipo_error': str(row.get('PERIODO LIQUIDADO_TIPO_ERROR', '')),
                    'descripcion': str(row.get('PERIODO LIQUIDADO_DESCRIPCION_ERROR', ''))
                })

        # Eliminar columnas auxiliares
        columnas_auxiliares = [
            'PERIODO LIQUIDADO_ERROR',
            'PERIODO LIQUIDADO_TIPO_ERROR',
            'PERIODO LIQUIDADO_DESCRIPCION_ERROR',
            'PERIODO LIQUIDADO_NORMALIZADO'
        ]

        for col in columnas_auxiliares:
            if col in data.columns:
                data.drop(columns=[col], inplace=True)

        if errores_periodo:
            self.gestor_logs.logger.info(f"   ⚠️  {len(errores_periodo)} errores en PERIODO LIQUIDADO")
        else:
            self.gestor_logs.logger.info(f"   ✓ PERIODO LIQUIDADO normalizado sin errores")

        return data, errores_periodo

    def normalizar_concepto_pago(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[Dict]]:
        """Normaliza la columna CONCEPTO DE PAGO usando el mapeo de config.
        Deja el valor original intacto si no se encuentra en el mapeo y reporta la anomalía."""
        anomalias = []
        columna = "CONCEPTO DE PAGO"

        if columna not in data.columns or not self.configuraciones.mapeo_concepto_pago:
            return data, anomalias

        self.gestor_logs.logger.info(f"   Normalizando columna CONCEPTO DE PAGO...")

        for idx, valor in data[columna].items():
            valor_str = str(valor).strip()
            if pd.isna(valor) or valor_str == '' or valor_str == 'nan':
                continue

            clave = CargadorConfiguraciones._normalizar_clave_concepto(valor_str)

            if clave in self.configuraciones.mapeo_concepto_pago:
                valor_correcto = self.configuraciones.mapeo_concepto_pago[clave]
                if valor_str != valor_correcto:
                    data.at[idx, columna] = valor_correcto
            else:
                anomalias.append({
                    'archivo': archivo,
                    'fila': idx + 2,
                    'valor_original': valor_str,
                })

        if anomalias:
            self.gestor_logs.registrar_evento(
                "ANOMALIAS_CONCEPTO_PAGO",
                archivo,
                f"{len(anomalias)} valor(es) de CONCEPTO DE PAGO no encontrados en configuración — valor original conservado",
                "WARNING"
            )
        else:
            self.gestor_logs.logger.info(f"   ✓ CONCEPTO DE PAGO normalizado sin anomalías")

        return data, anomalias

    def convertir_y_validar_numericas(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[Dict], List[Dict]]:
        """Convierte y valida todas las columnas numéricas"""
        errores_conversion = []
        errores_validacion = []

        # Limpiar caracteres especiales de CÓDIGO DE PREDIO
        if "CÓDIGO DE PREDIO" in data.columns:
            for idx, valor in data["CÓDIGO DE PREDIO"].items():
                if pd.isna(valor) or valor == '':
                    continue
                try:
                    # Eliminar caracteres especiales, dejar solo alfanuméricos y espacios
                    valor_limpio = re.sub(r'[^A-Za-z0-9\s]', '', str(valor))
                    data.at[idx, "CÓDIGO DE PREDIO"] = valor_limpio.strip()
                except Exception:
                    pass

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
                    # Si es una columna de NIT/CÉDULA, limpiar caracteres especiales
                    if es_nit_cedula:
                        if isinstance(valor, str):
                            cleaned_value = re.sub(r'[^\d]', '', str(valor))
                            if cleaned_value:
                                valor_convertido = float(cleaned_value)
                                data.at[idx, columna] = valor_convertido
                            else:
                                error_occurred = True
                        else:
                            valor_convertido = float(valor)
                            data.at[idx, columna] = valor_convertido
                    else:
                        # Para otras columnas numéricas
                        if isinstance(valor, str):
                            cleaned_value = str(valor).strip()
                            if cleaned_value in ['$', '-', '$-', '-$', '$ -', 'NO', ' $ -   ', 'N/A', 'NA']:
                                valor_convertido = 0
                                data.at[idx, columna] = valor_convertido
                            else:
                                # Limpiar formato monetario: quitar $, espacios y separadores de miles (,)
                                # pero conservar punto decimal y signo negativo
                                cleaned_value = re.sub(r'[\$\s,]', '', cleaned_value)
                                valor_convertido = float(cleaned_value)
                                data.at[idx, columna] = valor_convertido
                        else:
                            valor_convertido = float(valor)
                            data.at[idx, columna] = valor_convertido
                            
                except (ValueError, TypeError):
                    error_occurred = True
                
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

    def _hoja_tiene_columnas_criticas(self, xls: pd.ExcelFile, nombre_hoja: str) -> bool:
        """
        Verifica si una hoja contiene todas las columnas críticas
        (tras normalizar sus cabeceros), sin importar el nombre de la hoja.
        """
        try:
            df_head = pd.read_excel(xls, sheet_name=nombre_hoja, nrows=0)
        except Exception:
            return False

        if len(df_head.columns) == 0:
            return False

        columnas_normalizadas = set()
        for cabecero in df_head.columns:
            normalizado, _, _ = self.normalizador_cabeceros.buscar_mejor_coincidencia(str(cabecero))
            columnas_normalizadas.add(normalizado if normalizado else str(cabecero))

        columnas_criticas = self.configuraciones.columnas_criticas or self.config.COLUMNAS_CRITICAS
        return all(col in columnas_normalizadas for col in columnas_criticas)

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
            'error_periodo_liquidado': [],
            'anomalias_concepto_pago': [],
            'error_validaciones': [],
            'filas_eliminadas': [],
            'cabeceros_originales': [],
            'cabeceros_normalizados': [],
            'total_filas': 0,
            'total_litros_comprados': 0.0,
            'porcentaje_inconsistencias': 0.0,
            'observacion_hoja': None,
            'error_general': None
        }
        
        try:
            file_extension = os.path.splitext(file_name)[1]
            if file_extension.lower() != ".xlsx":
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = f"Formato no compatible: {file_extension}"
                return resultado

            # Validar que el archivo no esté corrupto
            hoja_encontrada = None
            hoja_no_estandar = False
            try:
                with pd.ExcelFile(file_path) as xls:
                    for nombre_hoja in self.config.NOMBRES_HOJA_OBJETIVO:
                        if nombre_hoja in xls.sheet_names:
                            hoja_encontrada = nombre_hoja
                            break
                    if hoja_encontrada is None:
                        # Plan B: buscar una hoja que, aunque no tenga el nombre estándar,
                        # contenga las columnas críticas de liquidación.
                        # Se prueban primero las hojas cuyo nombre contiene "LIQUID"
                        # para no elegir otra hoja del libro por accidente.
                        hojas_candidatas = sorted(
                            xls.sheet_names,
                            key=lambda h: 0 if 'LIQUID' in self.normalizador_texto.normalizar_texto_completo(h) else 1
                        )
                        for nombre_hoja in hojas_candidatas:
                            if self._hoja_tiene_columnas_criticas(xls, nombre_hoja):
                                hoja_encontrada = nombre_hoja
                                hoja_no_estandar = True
                                break
                    if hoja_encontrada is None:
                        resultado['categoria'] = 'no_compatibles'
                        resultado['error_general'] = (
                            f"Hoja de liquidación no encontrada (buscadas: {', '.join(self.config.NOMBRES_HOJA_OBJETIVO)}) "
                            f"y ninguna hoja del archivo tiene las columnas requeridas"
                        )
                        return resultado
            except Exception as e:
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = f"Archivo Excel corrupto o dañado: {str(e)}"
                self.gestor_logs.registrar_evento(
                    "ARCHIVO_CORRUPTO",
                    file_name,
                    f"No se pudo abrir el archivo: {str(e)}",
                    "ERROR"
                )
                return resultado

            if hoja_no_estandar:
                resultado['observacion_hoja'] = (
                    f"Hoja '{hoja_encontrada}' no tiene el nombre estándar "
                    f"({', '.join(self.config.NOMBRES_HOJA_OBJETIVO)}); se procesó por tener las columnas requeridas"
                )
                self.gestor_logs.registrar_evento(
                    "HOJA_NO_ESTANDAR",
                    file_name,
                    resultado['observacion_hoja'],
                    "WARNING"
                )
                self.gestor_logs.incrementar_contador('archivos_hoja_no_estandar')

            # Leer datos del Excel con dtype=str para preservar ceros iniciales (ej: COMPROBANTE DE PAGO)
            try:
                data = pd.read_excel(file_path, sheet_name=hoja_encontrada, engine='openpyxl',
                                     dtype=str, na_values=[''], keep_default_na=False)
            except Exception as e:
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = f"Error al leer datos del Excel: {str(e)}"
                self.gestor_logs.registrar_evento(
                    "ERROR_LECTURA_EXCEL",
                    file_name,
                    f"No se pudieron leer los datos: {str(e)}",
                    "ERROR"
                )
                return resultado
            data = data.dropna(how='all').reset_index(drop=True)

            # Un formato sin registros también es un reporte válido: puede indicar
            # que la empresa no compró leche cruda durante el período. La
            # compatibilidad se determina por los cabeceros, no por la cantidad de
            # filas. Se consideran vacías también las filas que solo contienen
            # celdas en blanco o espacios.
            archivo_sin_registros = data.empty or not any(
                not pd.isna(valor) and str(valor).strip()
                for valor in data.to_numpy().ravel()
            )
            
            resultado['total_filas'] = len(data)
            resultado['cabeceros_originales'] = data.columns.tolist()
            
            # Normalizar cabeceros
            cabeceros_normalizados, errores_cabeceros = self.normalizador_cabeceros.normalizar_cabeceros(
                data.columns.tolist(),
                file_name
            )
            data.columns = cabeceros_normalizados
            resultado['cabeceros_normalizados'] = cabeceros_normalizados
            resultado['error_encabezados'] = errores_cabeceros

            # Validar columnas críticas presentes
            columnas_faltantes = [col for col in self.configuraciones.columnas_criticas if col not in data.columns]
            if columnas_faltantes:
                resultado['categoria'] = 'no_compatibles'
                resultado['error_general'] = f"Faltan columnas críticas: {', '.join(columnas_faltantes)}"
                return resultado

            # Calcular suma de litros desde datos crudos.
            # Se hace aquí (después de confirmar que la columna existe) para que los archivos
            # clasificados como no compatibles por validaciones posteriores también tengan el valor.
            # Para archivos compatibles, el cálculo al final del proceso sobreescribirá este valor.
            try:
                total_litros_raw = pd.to_numeric(
                    data['NÚMERO TOTAL DE LITROS COMPRADOS'], errors='coerce'
                ).sum()
                resultado['total_litros_comprados'] = float(total_litros_raw) if pd.notna(total_litros_raw) else 0.0
            except Exception:
                resultado['total_litros_comprados'] = 0.0

            # Limpiar filas
            data, filas_elim = self.limpiar_filas(data, file_name)
            resultado['filas_eliminadas'] = filas_elim
            
            if len(data) == 0:
                if not archivo_sin_registros:
                    resultado['categoria'] = 'no_compatibles'
                    resultado['error_general'] = "Todas las filas fueron eliminadas"
                    return resultado

                self.gestor_logs.registrar_evento(
                    "ARCHIVO_SIN_REGISTROS",
                    file_name,
                    "Archivo sin registros y con columnas obligatorias válidas; se enviará a Procesamiento",
                    "INFO"
                )
            
            # La validación de calidad aplica solamente cuando existen registros.
            # En un formato vacío no hay valores que validar.
            if len(data) > 0:
                es_valido, mensaje_error = self.validar_calidad_datos(data, file_name)
                if not es_valido:
                    resultado['categoria'] = 'no_compatibles'
                    resultado['error_general'] = f"Datos insuficientes o inválidos: {mensaje_error}"
                    self.gestor_logs.incrementar_contador('archivos_sin_datos_validos')
                    return resultado
            
            # Normalizar fechas
            data, errores_fechas = self.normalizar_fechas_columnas(data, file_name)
            resultado['error_fechas'] = errores_fechas

            # Normalizar período liquidado
            data, errores_periodo = self.normalizar_periodo_liquidado(data, file_name)
            resultado['error_periodo_liquidado'] = errores_periodo

            # Normalizar concepto de pago
            data, anomalias_concepto = self.normalizar_concepto_pago(data, file_name)
            resultado['anomalias_concepto_pago'] = anomalias_concepto

            # Convertir y validar numéricas
            data, errores_conversion, errores_validacion = self.convertir_y_validar_numericas(data, file_name)
            resultado['error_conversion_numerica'] = errores_conversion
            resultado['error_validaciones'] = errores_validacion
            
            # Calcular porcentaje de inconsistencias
            porcentaje = self.calcular_porcentaje_inconsistencias(errores_validacion, len(data))
            resultado['porcentaje_inconsistencias'] = porcentaje

            # Calcular suma de litros comprados
            if 'NÚMERO TOTAL DE LITROS COMPRADOS' in data.columns:
                try:
                    total_litros = data['NÚMERO TOTAL DE LITROS COMPRADOS'].sum()
                    resultado['total_litros_comprados'] = float(total_litros) if pd.notna(total_litros) else 0.0
                except Exception as e:
                    resultado['total_litros_comprados'] = 0.0
                    self.gestor_logs.registrar_evento(
                        "ADVERTENCIA_CALCULO_LITROS",
                        file_name,
                        f"No se pudo calcular suma de litros: {str(e)}",
                        "WARNING"
                    )

            # Clasificar según inconsistencias
            if porcentaje > self.config.INCONSISTENCY_THRESHOLD:
                resultado['categoria'] = 'inconsistencias'
            else:
                resultado['categoria'] = 'procesamiento'

            # Asegurar que las fechas se mantengan como strings en formato dd/mm/aaaa
            for columna in self.config.COLUMNAS_FECHAS:
                if columna in data.columns:
                    data[columna] = data[columna].astype(str)

            # Asegurar COMPROBANTE DE PAGO como texto (preservar ceros iniciales al escribir)
            # y quitar espacios al inicio/final conservando los espacios internos.
            # Ej: " 545    456  " -> "545    456"
            # Los valores reales se conservan tal cual (incluido el texto literal
            # "nan" o "N/A"); solo las celdas realmente vacías quedan como "".
            if 'COMPROBANTE DE PAGO' in data.columns:
                mask_con_valor = data['COMPROBANTE DE PAGO'].notna()
                data.loc[mask_con_valor, 'COMPROBANTE DE PAGO'] = (
                    data.loc[mask_con_valor, 'COMPROBANTE DE PAGO'].astype(str).str.strip()
                )
                data['COMPROBANTE DE PAGO'] = data['COMPROBANTE DE PAGO'].fillna('')

            # Guardar archivo procesado. Si la hoja no tenía el nombre estándar,
            # se guarda con el nombre estándar y se elimina la hoja original para
            # que los pasos posteriores (ej. consolidado) la encuentren por nombre.
            hoja_destino = self.config.NOMBRES_HOJA_OBJETIVO[0] if hoja_no_estandar else hoja_encontrada
            with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                if hoja_no_estandar and hoja_encontrada in writer.book.sheetnames:
                    del writer.book[hoja_encontrada]
                data.to_excel(writer, sheet_name=hoja_destino, index=False)

            if hoja_no_estandar:
                resultado['observacion_hoja'] += f"; guardada con el nombre estándar '{hoja_destino}'"
                self.gestor_logs.registrar_evento(
                    "HOJA_RENOMBRADA",
                    file_name,
                    f"Hoja '{hoja_encontrada}' renombrada a '{hoja_destino}' al guardar",
                    "INFO"
                )
            
            resultado['procesado'] = True
            self.gestor_logs.registrar_evento(
                "ARCHIVO_PROCESADO",
                file_name,
                f"Procesado exitosamente - Categoría: {resultado['categoria']}",
                "INFO"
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

        # GARANTÍA: Si por alguna razón no tiene categoría, asignar 'no_compatibles'
        if resultado['categoria'] is None:
            resultado['categoria'] = 'no_compatibles'
            if not resultado['error_general']:
                resultado['error_general'] = 'Archivo sin categoría asignada (error desconocido)'
            self.gestor_logs.registrar_evento(
                "ARCHIVO_SIN_CATEGORIA",
                file_name,
                "Archivo sin categoría detectado, clasificado como NO compatible",
                "WARNING"
            )

        return resultado
    
# ============================================================================
# GESTOR DE SUBCARPETAS
# ============================================================================
class GestorSubcarpetas:
    """Gestiona la organización de archivos en subcarpetas""" 
    def __init__(self, directorio_base: str, gestor_logs: GestorLogs):
        self.directorio_base = directorio_base
        self.gestor_logs = gestor_logs
        self.config = ConfiguracionPreprocesamiento()
        self._crear_subcarpetas()

    def _crear_subcarpetas(self):
        carpetas = [
            self.config.CARPETA_NO_COMPATIBLES,
            self.config.CARPETA_PROCESAMIENTO
        ]
        
        for carpeta in carpetas:
            path = os.path.join(self.directorio_base, carpeta)
            if not os.path.exists(path):
                os.makedirs(path)

    def mover_archivo(self, file_path: str, categoria: str) -> bool:
        file_name = os.path.basename(file_path)

        try:
            # Verificar que el archivo existe
            if not os.path.exists(file_path):
                self.gestor_logs.registrar_evento(
                    "ERROR_ARCHIVO_NO_EXISTE",
                    file_name,
                    f"El archivo no existe: {file_path}",
                    "ERROR"
                )
                return False

            # Determinar carpeta de destino
            if categoria == 'no_compatibles':
                destino = os.path.join(self.directorio_base, self.config.CARPETA_NO_COMPATIBLES, file_name)
            elif categoria in ('inconsistencias', 'procesamiento'):
                destino = os.path.join(self.directorio_base, self.config.CARPETA_PROCESAMIENTO, file_name)
            else:
                # Si la categoría no es válida, usar 'no_compatibles' por defecto
                self.gestor_logs.registrar_evento(
                    "CATEGORIA_INVALIDA",
                    file_name,
                    f"Categoría inválida '{categoria}', usando 'no_compatibles'",
                    "WARNING"
                )
                destino = os.path.join(self.directorio_base, self.config.CARPETA_NO_COMPATIBLES, file_name)

            # Verificar que la carpeta destino existe
            carpeta_destino = os.path.dirname(destino)
            if not os.path.exists(carpeta_destino):
                os.makedirs(carpeta_destino)

            # Mover archivo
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
                f"Error moviendo archivo: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            return False

# ============================================================================
# GENERADOR DE REPORTES
# ============================================================================
class GeneradorReportes:
    """Genera reportes de errores en Excel"""
    def __init__(self, directorio_base: str, nombre_carpeta: str, gestor_logs: GestorLogs):
        self.directorio_base = directorio_base
        self.nombre_carpeta = nombre_carpeta
        self.gestor_logs = gestor_logs
        self.config = ConfiguracionPreprocesamiento()
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.nombre_archivo = f"PREPROCESAMIENTO_ERRORES_LIQUIDACION_{nombre_carpeta}_{timestamp}.xlsx"
        self.ruta_completa = os.path.join(directorio_base, self.nombre_archivo)

    def generar_reporte(self, resultados: List[Dict], info_descartados: List[Dict]):
        try:
            errores_cabeceros = []
            errores_conversion_numerica = []
            errores_fechas = []
            errores_periodo_liquidado = []
            anomalias_concepto_pago = []
            errores_validaciones = []
            filas_eliminadas = []
            resumen_archivos = []
            
            for resultado in resultados:
                file_name = resultado['file_name']
                
                resumen_archivos.append({
                    'Archivo': file_name,
                    'Categoría': self._traducir_categoria(resultado['categoria']),
                    'NÚMERO TOTAL DE LITROS COMPRADOS': resultado.get('total_litros_comprados', 0.0),
                    'Total Filas': resultado['total_filas'],
                    '% Inconsistencias': f"{resultado['porcentaje_inconsistencias']*100:.2f}%",
                    'Errores Cabeceros': len(resultado['error_encabezados']),
                    'Errores Conversión Numérica': len(resultado['error_conversion_numerica']),
                    'Errores Fechas': len(resultado['error_fechas']),
                    'Errores Periodo Liquidado': len(resultado['error_periodo_liquidado']),
                    'Errores Validación': len(resultado['error_validaciones']),
                    'Procesado': 'Sí' if resultado['procesado'] else 'No',
                    'Observación Hoja': resultado.get('observacion_hoja') or 'Ninguna',
                    'Error General': resultado['error_general'] or 'Ninguno'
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

                for error in resultado['error_periodo_liquidado']:
                    errores_periodo_liquidado.append({
                        'Archivo': file_name,
                        'Fila': error['fila'],
                        'Valor Original': error['valor_original'],
                        'Valor Normalizado': error['valor_normalizado'],
                        'Tipo de Error': error['tipo_error'],
                        'Descripción': error['descripcion']
                    })

                for anomalia in resultado.get('anomalias_concepto_pago', []):
                    anomalias_concepto_pago.append({
                        'Archivo': file_name,
                        'Fila': anomalia['fila'],
                        'Valor Original (sin normalizar)': anomalia['valor_original'],
                        'Acción requerida': f"Agregar al archivo {ConfiguracionPreprocesamiento.CONCEPTO_PAGO_FILE}"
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
                
                for fila_elim in resultado['filas_eliminadas']:
                    filas_eliminadas.append({
                        'Archivo': fila_elim['archivo'],
                        'Fila': fila_elim['fila_idx'],
                        'Razón': fila_elim['razon'],
                        'Detalles': fila_elim['detalles']
                    })
            
            # DataFrames
            df_resumen = pd.DataFrame(resumen_archivos)
            df_errores_cabeceros = pd.DataFrame(errores_cabeceros)
            df_errores_numericos = pd.DataFrame(errores_conversion_numerica)
            df_errores_fechas = pd.DataFrame(errores_fechas)
            df_errores_periodo = pd.DataFrame(errores_periodo_liquidado)
            df_anomalias_concepto = pd.DataFrame(anomalias_concepto_pago)
            df_errores_validacion = pd.DataFrame(errores_validaciones)
            df_eliminadas = pd.DataFrame(filas_eliminadas)
            df_estadisticas = pd.DataFrame([self.gestor_logs.estadisticas])
            df_descartados = pd.DataFrame(info_descartados) if info_descartados else pd.DataFrame()
            
            # Escribir Excel
            self.gestor_logs.logger.info("   • Escribiendo Excel con reportes...")
            
            try:
                with pd.ExcelWriter(self.ruta_completa, engine='xlsxwriter') as writer:
                    self.gestor_logs.logger.info("     - Hoja RESUMEN...")
                    df_resumen.to_excel(writer, sheet_name="RESUMEN", index=False)
                    
                    if not df_errores_cabeceros.empty:
                        self.gestor_logs.logger.info("     - Hoja ERRORES CABECEROS...")
                        df_errores_cabeceros.to_excel(writer, sheet_name="ERRORES CABECEROS", index=False)
                    
                    if not df_errores_numericos.empty:
                        self.gestor_logs.logger.info("     - Hoja ERRORES CONVERSION NUMERICA...")
                        df_errores_numericos.to_excel(writer, sheet_name="ERRORES CONVERSION NUMERICA", index=False)
                    
                    if not df_errores_fechas.empty:
                        self.gestor_logs.logger.info("     - Hoja ERRORES FECHAS...")
                        df_errores_fechas.to_excel(writer, sheet_name="ERRORES FECHAS", index=False)

                    if not df_errores_periodo.empty:
                        self.gestor_logs.logger.info("     - Hoja ERRORES PERIODO LIQUIDADO...")
                        df_errores_periodo.to_excel(writer, sheet_name="ERRORES PERIODO LIQUIDADO", index=False)

                    if not df_anomalias_concepto.empty:
                        self.gestor_logs.logger.info("     - Hoja ANOMALIAS CONCEPTO PAGO...")
                        df_anomalias_concepto.to_excel(writer, sheet_name="ANOMALIAS CONCEPTO PAGO", index=False)

                    if not df_errores_validacion.empty:
                        self.gestor_logs.logger.info("     - Hoja ERRORES VALIDACION...")
                        df_errores_validacion.to_excel(writer, sheet_name="ERRORES VALIDACION", index=False)
                    
                    if not df_eliminadas.empty:
                        self.gestor_logs.logger.info("     - Hoja FILAS ELIMINADAS...")
                        df_eliminadas.to_excel(writer, sheet_name="FILAS ELIMINADAS", index=False)
                    
                    if not df_descartados.empty:
                        self.gestor_logs.logger.info("     - Hoja ARCHIVOS DESCARTADOS...")
                        df_descartados.to_excel(writer, sheet_name="ARCHIVOS DESCARTADOS", index=False)
                    
                    self.gestor_logs.logger.info("     - Hoja ESTADISTICAS...")
                    df_estadisticas.to_excel(writer, sheet_name="ESTADISTICAS", index=False)
                
                self.gestor_logs.logger.info(f"✓ Reporte generado: {os.path.basename(self.ruta_completa)}")
            
            except Exception as e:
                self.gestor_logs.logger.error(f"❌ Error generando reporte: {str(e)}")
                
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_GENERAR_REPORTE",
                "SISTEMA",
                f"Error: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )

    def _traducir_categoria(self, categoria: str) -> str:
        traducciones = {
            'no_compatibles': 'No Compatible',
            'inconsistencias': 'Con Inconsistencias',
            'procesamiento': 'Procesado Exitosamente'
        }
        return traducciones.get(categoria, categoria)
    
#     ============================================================================
# INTERFAZ DE USUARIO
# ============================================================================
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
        
        
# ============================================================================
# PROCESADOR PARALELO
# ============================================================================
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
    
# ============================================================================
# FUNCIÓN PRINCIPAL
# ============================================================================
def main():
    try:
        root = tk.Tk()
        root.withdraw()
        directorio = filedialog.askdirectory(title="Seleccione carpeta con archivos de liquidación")
        if not directorio:
            return
        
        nombre_carpeta = os.path.basename(directorio)

        gestor_logs = GestorLogs(nombre_carpeta, directorio)
        gestor_logs.registrar_evento(
            "INICIO_SISTEMA",
            "SISTEMA",
            "Sistema de Normalización V3.1",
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
            return
        
        if not cargador_config.cargar_mapeo_cabeceros():
            messagebox.showerror("Error", "No se pudo cargar mapeo")
            return
        
        if not cargador_config.cargar_validaciones():
            messagebox.showerror("Error", "No se pudo cargar validaciones")
            return

        if not cargador_config.cargar_columnas_obligatorias():
            messagebox.showerror("Error", "No se pudo cargar columnas obligatorias desde 'columnas_obligatorias_liq'")
            return

        cargador_config.cargar_mapeo_concepto_pago()

        archivos_excel = glob.glob(os.path.join(directorio, "*.xlsx"))
        archivos_liquidacion = [
            f for f in archivos_excel
            if not any(excl in os.path.basename(f).upper()
                    for excl in ['COMPILADO', 'CONSOLIDADO', 'REPORTE', 'ERRORES', 'PREPROCESAMIENTO'])
        ]
        
        if not archivos_liquidacion:
            messagebox.showinfo("Información", "No se encontraron archivos Excel de liquidación")
            return
        
        gestor_logs.logger.info(f"📁 Archivos encontrados: {len(archivos_liquidacion)}")
        
        # **Filtrar archivos corregidos** - DESACTIVADO
        # gestor_logs.logger.info("=" * 70)
        # gestor_logs.logger.info("🔍 FILTRANDO ARCHIVOS DE CORRECCIÓN")
        # gestor_logs.logger.info("=" * 70)
        #
        # gestor_archivos = GestorArchivos(gestor_logs)
        # archivos_finales, info_descartados = gestor_archivos.filtrar_archivos_corregidos(archivos_liquidacion)
        #
        # gestor_logs.logger.info("=" * 70)
        # gestor_logs.logger.info(f"✓ Archivos finales a procesar: {len(archivos_finales)}")
        # gestor_logs.logger.info(f"✓ Archivos descartados (tienen versión CORREGIDA): {len(info_descartados)}")
        # gestor_logs.logger.info("=" * 70)
        #
        # # Crear carpeta para archivos descartados y moverlos ahí
        # if info_descartados:
        #     carpeta_descartados = os.path.join(directorio, "Archivos DESCARTADOS (existe version corregida)")
        #     if not os.path.exists(carpeta_descartados):
        #         os.makedirs(carpeta_descartados)
        #
        #     gestor_logs.logger.info("📦 Moviendo archivos descartados a carpeta especial...")
        #     for descartado in info_descartados:
        #         try:
        #             archivo_path = descartado['Ruta_Completa']
        #             archivo_nombre = os.path.basename(archivo_path)
        #             destino = os.path.join(carpeta_descartados, archivo_nombre)
        #
        #             if os.path.exists(archivo_path):
        #                 shutil.move(archivo_path, destino)
        #                 gestor_logs.logger.info(f"   ✓ Movido: {archivo_nombre}")
        #                 gestor_logs.registrar_evento(
        #                     "ARCHIVO_DESCARTADO_MOVIDO",
        #                     archivo_nombre,
        #                     f"Movido a carpeta de descartados (existe versión corregida)",
        #                     "INFO"
        #                 )
        #         except Exception as e:
        #             gestor_logs.logger.error(f"   ✗ Error moviendo {archivo_nombre}: {str(e)}")

        # Ahora todos los archivos pasan por el mismo proceso de validación
        info_descartados = []  # Lista vacía ya que no se descartan archivos por corrección
        ventana_progreso = interfaz.mostrar_progreso(len(archivos_liquidacion))
        
        procesador_paralelo = ProcesadorParalelo(config, gestor_logs, cargador_config)
        resultados = procesador_paralelo.procesar_archivos(archivos_liquidacion, interfaz, ventana_progreso)
        
        ventana_progreso[0].destroy()
        
        # Mover archivos a subcarpetas
        gestor_subcarpetas = GestorSubcarpetas(directorio, gestor_logs)
        archivos_no_movidos = []

        for resultado in resultados:
            categoria = resultado.get('categoria')

            # GARANTÍA: Si no tiene categoría, asignar 'no_compatibles'
            if not categoria:
                categoria = 'no_compatibles'
                gestor_logs.registrar_evento(
                    "ARCHIVO_SIN_CATEGORIA_MAIN",
                    resultado['file_name'],
                    "Archivo sin categoría en main(), moviendo a NO compatibles",
                    "WARNING"
                )
                if not resultado.get('error_general'):
                    resultado['error_general'] = 'Sin categoría asignada'

            # Intentar mover el archivo
            movido = gestor_subcarpetas.mover_archivo(resultado['file_path'], categoria)

            if not movido:
                archivos_no_movidos.append({
                    'archivo': resultado['file_name'],
                    'categoria': categoria,
                    'error': resultado.get('error_general', 'Desconocido')
                })
                gestor_logs.registrar_evento(
                    "ERROR_MOVER_ARCHIVO_MAIN",
                    resultado['file_name'],
                    f"No se pudo mover a categoría: {categoria}",
                    "ERROR"
                )

        # Registrar archivos no movidos
        if archivos_no_movidos:
            gestor_logs.logger.warning(f"⚠️ {len(archivos_no_movidos)} archivo(s) no se pudieron mover")
            for item in archivos_no_movidos:
                gestor_logs.logger.warning(f"   - {item['archivo']} (categoría: {item['categoria']})")
        
        # Generar reportes
        generador_reportes = GeneradorReportes(directorio, nombre_carpeta, gestor_logs)
        generador_reportes.generar_reporte(resultados, info_descartados)
        
        gestor_logs.finalizar_procesamiento()
        
        interfaz.mostrar_mensaje_final(gestor_logs.estadisticas, generador_reportes.nombre_archivo)
        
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
        
if __name__ == "__main__":
    main()
