"""
SISTEMA DE CONSOLIDACIÓN DE LIQUIDACIÓN LÁCTEA - VERSIÓN POLARS OPTIMIZADA
================================================================================
Procesamiento ultrarrápido con Polars + Normalizaciones completas
- Departamento/Municipio
- Tipo de Proveedor
- Tipo de Planta
- Columnas derivadas (agente_provedor_comprador, TIPO DE PROVEEDOR FINAL)
- Archivos separados: DATOS y REPORTE
- Configuración automática desde carpeta config/

Versión: 10.1
Fecha: Octubre 2025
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
from decimal import Decimal, InvalidOperation, ROUND_DOWN
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Dict, Tuple, Optional
import threading
import tkinter as tk
from tkinter import filedialog, ttk, messagebox, scrolledtext
import traceback
import queue
import time

# Códigos DIVIPOLA (DANE) de departamento: 2 primeros dígitos del código
# municipal de 5 dígitos presente en el nombre del archivo reportado
# (NIT-DIVIPOLA-CODUSP-...). Permiten ubicar la planta que reporta a nivel de
# departamento aunque no exista la hoja DIVIPOLA en regiones2026.xlsx.
DIVIPOLA_DEPARTAMENTOS = {
    '05': 'ANTIOQUIA',
    '08': 'ATLANTICO',
    '11': 'BOGOTA D.C.',
    '13': 'BOLIVAR',
    '15': 'BOYACA',
    '17': 'CALDAS',
    '18': 'CAQUETA',
    '19': 'CAUCA',
    '20': 'CESAR',
    '23': 'CORDOBA',
    '25': 'CUNDINAMARCA',
    '27': 'CHOCO',
    '41': 'HUILA',
    '44': 'LA GUAJIRA',
    '47': 'MAGDALENA',
    '50': 'META',
    '52': 'NARIÑO',
    '54': 'NORTE DE SANTANDER',
    '63': 'QUINDIO',
    '66': 'RISARALDA',
    '68': 'SANTANDER',
    '70': 'SUCRE',
    '73': 'TOLIMA',
    '76': 'VALLE DEL CAUCA',
    '81': 'ARAUCA',
    '85': 'CASANARE',
    '86': 'PUTUMAYO',
    '88': 'SAN ANDRES Y PROVIDENCIA',
    '91': 'AMAZONAS',
    '94': 'GUAINIA',
    '95': 'GUAVIARE',
    '97': 'VAUPES',
    '99': 'VICHADA',
}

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
    
    # ARCHIVOS DE NORMALIZACIÓN (NUEVOS - INTEGRADOS)
    NORMALIZADOR_DEPT_MUN_FILE: str = "normalización de departamentos y municipios (NormalizarDeptMun).xlsx"
    NORMALIZADOR_TIPO_PROVEEDOR_FILE: str = "normalización de proveedores (NormalizarTipoProveedor).xlsx"
    NORMALIZADOR_TIPO_PLANTA_FILE: str = "normalización de proveedores (NormalizarTipoPlanta) julio 2026.xlsx"

    # Archivo de regiones con la hoja opcional DIVIPOLA (código → depto/municipio)
    REGIONES_FILE: str = "regiones2026.xlsx"
    HOJA_DIVIPOLA: str = "DIVIPOLA"

    HOJA_COLUMNAS_OBLIGATORIAS: str = "columnas_obligatorias_liq"
    HOJA_VALIDACIONES: str = "liquidacion"
    
    # Hoja requerida en archivos Excel
    HOJA_REQUERIDA: str = "REG. LIQUIDACIÓN LECHE"
    
    # Límites de procesamiento
    MAX_WORKERS: int = 8
    LIMITE_FILAS_EXCEL: int = 1000000
    UMBRAL_INCONSISTENCIAS: float = 0.9
    
    # NIT especial que indica "sin proveedor" (empresa reporta cero compras)
    NIT_SIN_PROVEEDOR: str = "0"

    # Validación de fechas
    ANIO_MINIMO_FECHAS: int = 2012
    FECHA_MAX = datetime.now()
    
    # Columnas de fechas
    COLUMNAS_FECHAS = [
        "FECHA DE LIQUIDACIÓN"
    ]
    
    # Columnas numéricas (NITs/CÉDULAS)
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
        "BONIFICACIONES HIGIÉNICAS ($/LT)",
        "BONIFICACIONES VOLUNTARIAS ($/LT)",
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
    
    # Todas las columnas esperadas
    COLUMNAS_ESPERADAS = [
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
    
    # Columnas EXTRACT que se crean del nombre del archivo
    COLUMNAS_EXTRACT = [
        "Extracted_NIT",
        "Extracted_divipola",
        "Extracted_usp_codigo",
        "Extracted_fecha_inicio",
        "Extracted_fecha_final",
        "Extracted_periodo_liquidacion_archivo",
        "Source.Name"
    ]
    
    # Columnas finales permitidas en el consolidado.
    # Solo estas columnas aparecen en el archivo de salida; cualquier columna extra
    # que provenga de los archivos de entrada (ej. DCTO DIAN) se descarta automáticamente.
    COLUMNAS_CONSOLIDADO = COLUMNAS_ESPERADAS + COLUMNAS_EXTRACT + [
        "DEPARTAMENTO",
        "MUNICIPIO",
        "tipo de planta usp",
        "agente_provedor_comprador",
        "TIPO DE PLANTA",
        "CREACION_TIPO_PROVEEDOR_FINAL",
        "TIPO DE PROVEEDOR FINAL",
        "duplicado",
        "Identificacion Acopio",
        "Identificacion Liquidacion",
        "clave_duplicacion",
        "duplicado_segun_clave",
        "Fecha Inicio Periodo Validada",
        "Fecha Fin Periodo Validada",
        "CIERRE DE REPORTES",
        "PERIODO REPORTE",
        "END - Fecha",
        "END - Hora",
    ]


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
        self.errores_dept_mun = []
        self.errores_tipo_proveedor = []
        self.errores_tipo_planta = []
        self.errores_nit_comprador = []
        self.errores_usp_no_encontrado = []

        self.estadisticas = {
            'archivos_totales': 0,
            'archivos_procesados': 0,
            'archivos_sin_compras': 0,
            'archivos_descartados': 0,
            'archivos_descartados_correccion': 0,
            'registros_totales_leidos': 0,
            'registros_consolidados': 0,
            'filas_eliminadas_criticas': 0,
            'filas_eliminadas_fechas': 0,
            'filas_eliminadas_numericas': 0,
            'filas_con_advertencias': 0,
            'errores_conversion_numerica': 0,
            'errores_fechas': 0,
            'errores_rangos': 0,
            'fechas_normalizadas': 0,
            'conversiones_numericas': 0,
            'duplicados_eliminados': 0,
            'normalizaciones_departamento': 0,
            'normalizaciones_municipio': 0,
            'normalizaciones_tipo_proveedor': 0,
            'nit_proveedor_completados': 0,
            'errores_normalizacion_dept_mun': 0,
            'errores_normalizacion_tipo_proveedor': 0,
            'errores_normalizacion_tipo_planta': 0,
            'errores_nit_comprador': 0,
            'errores_usp_no_encontrado': 0,
            'coincidencias_agente_proveedor': 0,
            'tiempo_inicio': datetime.now(),
            'tiempo_fin': None
        }

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        nombre_archivo_log = f"CONSOLIDACION_LIQUIDACION_LOG_{timestamp}.log"

        # Si se proporciona directorio de salida, guardar el log ahí
        if directorio_salida:
            self.archivo_log = os.path.join(directorio_salida, nombre_archivo_log)
        else:
            self.archivo_log = nombre_archivo_log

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
            'tipo_eliminacion': tipo_eliminacion,  # CRITICA, FECHA, NUMERICA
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
# NORMALIZADOR DE TEXTO
# ============================================================================
class NormalizadorTexto:
    """Normaliza texto eliminando acentos y caracteres especiales"""
    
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
    
    @staticmethod
    def normalizar_texto_completo(texto: str) -> str:
        """Normaliza texto: elimina acentos, convierte a mayúsculas, limpia espacios"""
        if pd.isna(texto) or texto == "":
            return ""
        try:
            texto = str(texto).strip()
            texto = re.sub(r'[_\s]+', ' ', texto)
            texto = NormalizadorTexto.eliminar_acentos(texto)
            return texto.upper()
        except Exception:
            return str(texto).upper()


# ============================================================================
# NORMALIZADOR DE IDENTIFICACIONES (NIT / CÉDULA)
# ============================================================================
# Patrón de número "limpio" (entero, decimal o notación científica)
PATRON_NUMERO_TEXTO = re.compile(r'[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$')


def normalizar_identificacion_numerica(valor) -> str:
    """
    Devuelve un NIT/cédula como texto de dígitos, sin notación científica.

    Excel entrega los NITs largos como flotantes ('8.078507933186771e+18'), así que
    quitar los caracteres no numéricos con regex los mutilaba ('807850793318677118')
    y en las llaves de identificación salía la notación científica cruda. Aquí el
    valor se expande con Decimal para conservar la magnitud completa; los valores
    que no son numéricos siguen limpiándose dígito a dígito.
    """
    if valor is None:
        return ""

    try:
        if pd.isna(valor):
            return ""
    except (TypeError, ValueError):
        pass

    texto = str(valor).strip()
    if texto == "" or texto.lower() in ("nan", "none", "nat", "<na>"):
        return ""

    if PATRON_NUMERO_TEXTO.match(texto):
        try:
            entero = Decimal(texto).to_integral_value(rounding=ROUND_DOWN)
            return format(abs(entero), 'f')
        except (InvalidOperation, ValueError, OverflowError):
            pass

    return re.sub(r'\D', '', texto)


def expr_identificacion_digitos(columna: str) -> pl.Expr:
    """Expresión Polars que deja un NIT/cédula como texto de dígitos (sin notación científica)."""
    return (
        pl.col(columna)
        .cast(pl.Utf8)
        .map_elements(normalizar_identificacion_numerica, return_dtype=pl.Utf8)
    )


# ============================================================================
# NORMALIZADOR DE FECHAS AVANZADO
# ============================================================================
# ============================================================================
# NORMALIZADOR DE FECHAS AVANZADO - VERSIÓN COMPLETA (IGUAL A LABORATORIO)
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
            self.gestor_logs.incrementar_contador('fechas_normalizadas')
            
            return {
                'normalizado': resultado,
                'metodo': 'Excepción Excel',
                'patron': 'excepcion_excel',
                'valido': self._validar_fecha_contra_politicas(resultado)
            }
        
        # 2. Aplicar patrones automáticos (COMPLETOS - 16 PATRONES)
        patrones = [
            ('serial_excel', 'Serial de Excel', self._patron_serial_excel),
            ('aaaa_mm_dd', 'Formato AAAA/MM/DD o AAAA-MM-DD', self._patron_aaaa_mm_dd),
            ('fecha_texto_es', 'Fecha con texto en español', self._patron_fecha_texto_espanol),
            ('fecha_mes_abreviado', 'Fecha con mes abreviado', self._patron_mes_abreviado),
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
                self.gestor_logs.incrementar_contador('fechas_normalizadas')
                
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
    
    # ========================================================================
    # MÉTODOS DE PATRONES (COMPLETOS - 16 PATRONES)
    # ========================================================================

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
        
        # Patrón 2: Formato ISO 8601 con T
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
        """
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
            'jan': '01', 'apr': '04', 'aug': '08', 'dec': '12'
        }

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

    def _extraer_fechas_de_rango(self, valor: str) -> Optional[str]:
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
            
            # Si parte1 <= 12 y parte2 > 12, es formato US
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
    
    def _normalizar_ddmmyyyy_flexible(self, fecha: str) -> Optional[str]:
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
# VALIDADOR NUMÉRICO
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
        tipo_error puede ser: "", "no_numerico"
        """
        self.stats['total'] += 1

        if pd.isna(valor) or valor == '' or valor is None:
            return None, ""

        valor_str = str(valor).strip()

        # Para NITs/Cédulas, reemplazar "ND" por "0" y limpiar caracteres especiales
        if es_nit_cedula:
            # Reemplazar "ND" (case-insensitive) por "0"
            if valor_str.upper() == "ND":
                valor_str = "0"

            valor_limpio = normalizar_identificacion_numerica(valor_str)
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

        # Para otras columnas numéricas
        try:
            valor_numerico = float(valor_str)
            self.stats['convertidos'] += 1
            self.gestor_logs.incrementar_contador('conversiones_numericas')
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
        self.columnas_obligatorias = {}
        
        # DataFrames de normalización
        self.norm_dept_mun_df = pd.DataFrame()
        self.norm_tipo_proveedor_df = pd.DataFrame()
        self.norm_tipo_planta_df = pd.DataFrame()
        self.mapa_nit_proveedor_completo = {}

        # Diccionario DIVIPOLA: código 5 dígitos → (DEPARTAMENTO, MUNICIPIO)
        self.divipola_dict = {}
    
    def verificar_archivos_config(self) -> Tuple[bool, List[str]]:
        """Verifica existencia de archivos de configuración"""
        if not os.path.exists(self.config_dir):
            return False, [f"❌ ERROR CRÍTICO: Carpeta '{self.config_dir}' no existe"]
        
        archivos_requeridos = [
            ConfiguracionConsolidacion.MAPEO_CABECEROS_FILE,
            ConfiguracionConsolidacion.VALIDACIONES_RANGOS_FILE,
            ConfiguracionConsolidacion.EXCEPCIONES_FECHAS_FILE,
            ConfiguracionConsolidacion.NORMALIZADOR_DEPT_MUN_FILE,
            ConfiguracionConsolidacion.NORMALIZADOR_TIPO_PROVEEDOR_FILE,
            ConfiguracionConsolidacion.NORMALIZADOR_TIPO_PLANTA_FILE
        ]
        
        faltantes = []
        for archivo in archivos_requeridos:
            path_completo = os.path.join(self.config_dir, archivo)
            if not os.path.exists(path_completo):
                faltantes.append(f"❌ ERROR: Falta archivo: {archivo}")
        
        return (len(faltantes) == 0, faltantes)
    
    def cargar_normalizacion_dept_mun(self) -> bool:
        """Carga normalización de departamentos y municipios"""
        archivo_path = os.path.join(
            self.config_dir,
            ConfiguracionConsolidacion.NORMALIZADOR_DEPT_MUN_FILE
        )
        
        try:
            self.norm_dept_mun_df = pd.read_excel(archivo_path)
            
            # Verificar columnas requeridas (nombres reales del archivo)
            columnas_req = ['DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO', 'DEPARTAMENTO_predio_norm', 'MUNICIPIO_predio_norm']
            if not all(col in self.norm_dept_mun_df.columns for col in columnas_req):
                self.gestor_logs.registrar_evento(
                    "ERROR_CONFIG",
                    ConfiguracionConsolidacion.NORMALIZADOR_DEPT_MUN_FILE,
                    f"Faltan columnas requeridas: {columnas_req}. Columnas encontradas: {list(self.norm_dept_mun_df.columns)}",
                    "ERROR"
                )
                return False

            # Renombrar columnas a los nombres esperados por el código
            self.norm_dept_mun_df = self.norm_dept_mun_df.rename(columns={
                'DEPARTAMENTO_predio_norm': 'DEPARTAMENTO_NORMALIZADO',
                'MUNICIPIO_predio_norm': 'MUNICIPIO_NORMALIZADO'
            })
            
            # Normalizar clave de búsqueda
            self.norm_dept_mun_df['DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO'] = (
                self.norm_dept_mun_df['DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO']
                .astype(str)
                .apply(NormalizadorTexto.normalizar_texto_completo)
            )
            
            self.gestor_logs.logger.info(
                f"✅ Cargadas {len(self.norm_dept_mun_df)} normalizaciones de departamento/municipio"
            )
            return True
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_DEPT_MUN",
                ConfiguracionConsolidacion.NORMALIZADOR_DEPT_MUN_FILE,
                f"Error: {str(e)}",
                "ERROR"
            )
            return False

    def cargar_divipola(self) -> bool:
        """Carga la hoja opcional DIVIPOLA de regiones2026.xlsx (código → depto/municipio).
        Es opcional: si falta el archivo o la hoja, el fallback DIVIPOLA resuelve
        solo el departamento con los códigos DANE internos."""
        self.divipola_dict = {}
        archivo_path = os.path.join(self.config_dir, ConfiguracionConsolidacion.REGIONES_FILE)

        try:
            if not os.path.exists(archivo_path):
                self.gestor_logs.logger.warning(
                    f"⚠️ No existe {ConfiguracionConsolidacion.REGIONES_FILE}: el fallback "
                    f"DIVIPOLA resolverá solo el departamento"
                )
                return True

            excel_file = pd.ExcelFile(archivo_path)
            if ConfiguracionConsolidacion.HOJA_DIVIPOLA not in excel_file.sheet_names:
                self.gestor_logs.logger.warning(
                    f"⚠️ {ConfiguracionConsolidacion.REGIONES_FILE} no tiene hoja "
                    f"'{ConfiguracionConsolidacion.HOJA_DIVIPOLA}': el fallback DIVIPOLA "
                    f"resolverá solo el departamento"
                )
                return True

            df_div = pd.read_excel(
                archivo_path,
                sheet_name=ConfiguracionConsolidacion.HOJA_DIVIPOLA,
                dtype=str
            )

            col_codigo = col_dept = col_muni = None
            for col_nombre in df_div.columns:
                col_upper = str(col_nombre).strip().upper()
                if col_codigo is None and ('DIVIPOLA' in col_upper or 'CODIGO' in col_upper or 'CÓDIGO' in col_upper):
                    col_codigo = col_nombre
                elif col_dept is None and 'DEPARTAMENTO' in col_upper:
                    col_dept = col_nombre
                elif col_muni is None and 'MUNICIPIO' in col_upper:
                    col_muni = col_nombre

            if not col_codigo or not col_dept:
                self.gestor_logs.logger.warning(
                    "⚠️ Hoja DIVIPOLA sin columnas reconocibles (DIVIPOLA, DEPARTAMENTO, MUNICIPIO); se ignora"
                )
                return True

            for _, row in df_div.iterrows():
                codigo = self._normalizar_codigo_divipola(row[col_codigo])
                if not codigo:
                    continue
                dept = NormalizadorTexto.normalizar_texto_completo(row[col_dept])
                muni = NormalizadorTexto.normalizar_texto_completo(row[col_muni]) if col_muni is not None else ""
                self.divipola_dict[codigo] = (dept or None, muni or None)

            self.gestor_logs.logger.info(f"✅ Cargados {len(self.divipola_dict)} códigos DIVIPOLA")
            return True

        except Exception as e:
            self.gestor_logs.logger.warning(f"⚠️ Advertencia al cargar hoja DIVIPOLA: {str(e)}")
            return True

    @staticmethod
    def _normalizar_codigo_divipola(valor):
        """Convierte el código DIVIPOLA a texto de 5 dígitos (ej. 5001 → '05001')."""
        if valor is None or pd.isna(valor):
            return None
        texto = str(valor).strip()
        if texto.endswith('.0'):
            texto = texto[:-2]
        if not texto.isdigit() or len(texto) > 5 or int(texto) == 0:
            return None
        return texto.zfill(5)

    def ubicacion_divipola(self, filename: str):
        """
        Devuelve (departamento, municipio) de la planta que reporta, según el
        código DIVIPOLA del nombre del archivo (patrón NIT-DIVIPOLA-CODUSP-...).
        Sin hoja DIVIPOLA solo se resuelve el departamento (códigos DANE internos).
        Los valores se devuelven normalizados (sin tildes, mayúsculas).
        """
        match = re.match(r'^\s*(\d+)-(\d+)-', str(filename))
        codigo = self._normalizar_codigo_divipola(match.group(2)) if match else None
        if not codigo:
            return (None, None)

        if codigo in self.divipola_dict:
            return self.divipola_dict[codigo]

        dept = DIVIPOLA_DEPARTAMENTOS.get(codigo[:2])
        return (NormalizadorTexto.normalizar_texto_completo(dept) if dept else None, None)

    def cargar_normalizacion_tipo_proveedor(self) -> bool:
        """Carga normalización de tipo de proveedor"""
        archivo_path = os.path.join(
            self.config_dir,
            ConfiguracionConsolidacion.NORMALIZADOR_TIPO_PROVEEDOR_FILE
        )
        
        try:
            self.norm_tipo_proveedor_df = pd.read_excel(archivo_path)
            
            # Verificar columnas requeridas
            columnas_req = ['TIPO DE PROVEEDOR DE LECHE CRUDA', 'CORECCION TIPO DE PROVEEDOR']
            if not all(col in self.norm_tipo_proveedor_df.columns for col in columnas_req):
                self.gestor_logs.registrar_evento(
                    "ERROR_CONFIG",
                    ConfiguracionConsolidacion.NORMALIZADOR_TIPO_PROVEEDOR_FILE,
                    f"Faltan columnas requeridas: {columnas_req}",
                    "ERROR"
                )
                return False
            
            # Normalizar clave de búsqueda
            self.norm_tipo_proveedor_df['TIPO DE PROVEEDOR DE LECHE CRUDA'] = (
                self.norm_tipo_proveedor_df['TIPO DE PROVEEDOR DE LECHE CRUDA']
                .astype(str)
                .apply(NormalizadorTexto.normalizar_texto_completo)
            )
            
            self.gestor_logs.logger.info(
                f"✅ Cargadas {len(self.norm_tipo_proveedor_df)} normalizaciones de tipo proveedor"
            )
            return True
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_TIPO_PROV",
                ConfiguracionConsolidacion.NORMALIZADOR_TIPO_PROVEEDOR_FILE,
                f"Error: {str(e)}",
                "ERROR"
            )
            return False
    
    def cargar_normalizacion_tipo_planta(self) -> bool:
        """Carga normalización de tipo de planta (cruce por NIT y NIT COMPLETO)"""
        archivo_path = os.path.join(
            self.config_dir,
            ConfiguracionConsolidacion.NORMALIZADOR_TIPO_PLANTA_FILE
        )

        try:
            self.norm_tipo_planta_df = pd.read_excel(archivo_path)

            # Verificar columnas requeridas
            columnas_req = ['NIT', 'NIT COMPLETO', 'TIPO DE PLANTA']
            if not all(col in self.norm_tipo_planta_df.columns for col in columnas_req):
                self.gestor_logs.registrar_evento(
                    "ERROR_CONFIG",
                    ConfiguracionConsolidacion.NORMALIZADOR_TIPO_PLANTA_FILE,
                    f"Faltan columnas requeridas: {columnas_req}",
                    "ERROR"
                )
                return False

            # Limpiar NITs (solo dígitos)
            self.norm_tipo_planta_df['NIT'] = (
                self.norm_tipo_planta_df['NIT']
                .astype(str)
                .str.replace(r'[^\d]', '', regex=True)
            )
            self.norm_tipo_planta_df['NIT COMPLETO'] = (
                self.norm_tipo_planta_df['NIT COMPLETO']
                .astype(str)
                .str.replace(r'[^\d]', '', regex=True)
            )

            self.mapa_nit_proveedor_completo = {}
            nit_completo_inconsistente = 0
            for _, fila in self.norm_tipo_planta_df.iterrows():
                nit = str(fila.get('NIT', '') or '').strip()
                nit_completo = str(fila.get('NIT COMPLETO', '') or '').strip()
                if (
                    nit and nit_completo and
                    nit != nit_completo and
                    len(nit_completo) > len(nit) and
                    nit_completo.startswith(nit)
                ):
                    self.mapa_nit_proveedor_completo[nit] = nit_completo
                elif nit and nit_completo and nit != nit_completo:
                    nit_completo_inconsistente += 1

            self.gestor_logs.logger.info(
                f"✅ Cargadas {len(self.norm_tipo_planta_df)} normalizaciones de tipo planta (NIT / NIT COMPLETO)"
            )
            self.gestor_logs.logger.info(
                f"   • Mapa NIT proveedor incompleto -> completo: {len(self.mapa_nit_proveedor_completo)} equivalencias"
            )
            if nit_completo_inconsistente:
                self.gestor_logs.logger.warning(
                    f"   ⚠️ {nit_completo_inconsistente} filas omitidas del mapa porque NIT COMPLETO no inicia con NIT"
                )
            return True

        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_TIPO_PLANTA",
                ConfiguracionConsolidacion.NORMALIZADOR_TIPO_PLANTA_FILE,
                f"Error: {str(e)}",
                "ERROR"
            )
            return False
    
    def cargar_columnas_obligatorias(self) -> bool:
        """Carga definición de columnas obligatorias desde cabeceros_mapeo.xlsx"""
        archivo_path = os.path.join(
            self.config_dir,
            ConfiguracionConsolidacion.MAPEO_CABECEROS_FILE
        )

        defaults = {
            'COMPROBANTE DE PAGO': {'severidad': 'ADVERTENCIA', 'accion': 'ADVERTENCIA'},
            'NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA': {'severidad': 'CRITICA', 'accion': 'ELIMINAR_FILA'},
            'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA': {'severidad': 'CRITICA', 'accion': 'ELIMINAR_FILA'},
            'FECHA DE LIQUIDACIÓN': {'severidad': 'CRITICA', 'accion': 'ELIMINAR_FILA'},
            'TOTAL A PAGAR ($)': {'severidad': 'ADVERTENCIA', 'accion': 'ADVERTENCIA'}
        }

        try:
            if not os.path.exists(archivo_path):
                raise FileNotFoundError(f"No existe: {archivo_path}")

            df_config = pd.read_excel(
                archivo_path,
                sheet_name=ConfiguracionConsolidacion.HOJA_COLUMNAS_OBLIGATORIAS,
                dtype=str
            )

            columnas_requeridas = {'Columna', 'Severidad', 'Accion_Si_Vacia'}
            if not columnas_requeridas.issubset(set(df_config.columns)):
                raise ValueError(
                    f"La hoja '{ConfiguracionConsolidacion.HOJA_COLUMNAS_OBLIGATORIAS}' "
                    f"debe tener columnas: {columnas_requeridas}"
                )

            df_config = df_config.dropna(subset=['Columna'])

            self.columnas_obligatorias = {
                row['Columna'].strip(): {
                    'severidad': str(row['Severidad']).strip().upper(),
                    'accion': str(row['Accion_Si_Vacia']).strip().upper()
                }
                for _, row in df_config.iterrows()
                if str(row['Columna']).strip()
            }

            # TOTAL A PAGAR no está en el Excel — se agrega como advertencia si no viene
            if 'TOTAL A PAGAR ($)' not in self.columnas_obligatorias:
                self.columnas_obligatorias['TOTAL A PAGAR ($)'] = {
                    'severidad': 'ADVERTENCIA', 'accion': 'ADVERTENCIA'
                }

            self.gestor_logs.logger.info(
                f"Cargadas {len(self.columnas_obligatorias)} columnas obligatorias "
                f"desde '{ConfiguracionConsolidacion.HOJA_COLUMNAS_OBLIGATORIAS}' "
                f"en {ConfiguracionConsolidacion.MAPEO_CABECEROS_FILE}"
            )
            return True

        except Exception as e:
            self.gestor_logs.logger.warning(
                f"No se pudo leer columnas obligatorias desde Excel ({e}). "
                f"Usando configuración por defecto."
            )
            self.gestor_logs.registrar_evento(
                "ERROR_CARGAR_COLUMNAS_OBLIGATORIAS",
                "cabeceros_mapeo.xlsx",
                f"Error: {str(e)}",
                "WARNING"
            )
            self.columnas_obligatorias = defaults
            return True
    
    def cargar_validaciones_rangos(self) -> bool:
        """Carga validaciones de rangos desde validaciones_rangos.xlsx"""
        # Por simplicidad, usar configuración por defecto
        self.validaciones_rangos = {}
        self.gestor_logs.logger.info("Validaciones de rangos: usando configuración por defecto (sin validaciones)")
        return True
    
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
            # Cerrar explícitamente el libro evita que quede bloqueado en Windows.
            with pd.ExcelFile(filepath) as xls:
                hojas = list(xls.sheet_names)

            def normalizar_nombre_hoja(nombre: str) -> str:
                nombre = NormalizadorTexto.eliminar_acentos(str(nombre))
                nombre = re.sub(r'[.\s]+', ' ', nombre)
                return nombre.strip().upper()

            variaciones = [
                self.config.HOJA_REQUERIDA,
                "REG.LIQUIDACIÓN LECHE",
                "REG LIQUIDACION LECHE",
                "REG. LIQUIDACION LECHE"
            ]
            variaciones_norm = {normalizar_nombre_hoja(v) for v in variaciones}
            
            for hoja in hojas:
                if normalizar_nombre_hoja(hoja) in variaciones_norm:
                    return True, hoja
            
            return False, ""
        except:
            return False, ""

    def _completar_nit_proveedor_desde_tipo_planta(self, df: pl.DataFrame, filename: str) -> Tuple[pl.DataFrame, int]:
        """
        Completa el NIT del proveedor con dígito de verificación usando NormalizarTipoPlanta.

        Se ejecuta temprano para que las normalizaciones posteriores y las llaves
        Identificacion Acopio / Liquidacion usen el mismo NIT completo.
        """
        col_nit_proveedor = "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
        mapa = getattr(self.configuraciones, "mapa_nit_proveedor_completo", {})

        if not mapa or col_nit_proveedor not in df.columns:
            return df, 0

        col_limpio = "_NIT_PROVEEDOR_LIMPIO_CONFIG"
        col_completo = "_NIT_PROVEEDOR_COMPLETO_CONFIG"

        df = df.with_columns([
            expr_identificacion_digitos(col_nit_proveedor)
            .fill_null("")
            .alias(col_limpio)
        ])

        df = df.with_columns([
            pl.col(col_limpio).map_elements(
                lambda nit: mapa.get(nit, nit) if nit and nit != self.config.NIT_SIN_PROVEEDOR else nit,
                return_dtype=pl.Utf8
            ).alias(col_completo)
        ])

        completados = df.filter(
            (pl.col(col_limpio) != "") &
            (pl.col(col_limpio) != self.config.NIT_SIN_PROVEEDOR) &
            (pl.col(col_completo) != pl.col(col_limpio))
        ).height

        df = df.with_columns([
            pl.when(
                pl.col(col_completo).is_not_null() &
                (pl.col(col_completo).str.strip_chars() != "")
            )
            .then(pl.col(col_completo))
            .otherwise(pl.col(col_nit_proveedor))
            .alias(col_nit_proveedor)
        ]).drop([col_limpio, col_completo])

        if completados:
            self.gestor_logs.incrementar_contador('nit_proveedor_completados', completados)
            self.gestor_logs.logger.info(
                f"   ✅ NIT proveedor completado con dígito de verificación: {completados} filas en {filename}"
            )

        return df, completados
    
    def procesar_archivo(self, filepath: str, tipo_relacion: str = "") -> Dict:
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
            'errores_dept_mun': 0,
            'errores_tipo_proveedor': 0,
            'errores_tipo_planta': 0,
            'errores_nit_comprador': 0,
            'nit_proveedor_completados': 0,
            'dataframe': None,
            'es_reporte_sin_compras': False,
            'tipo_relacion': tipo_relacion  # Nueva información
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
            
            # 2. Leer archivo
            df_pandas = pd.read_excel(
                filepath,
                sheet_name=nombre_hoja,
                dtype=str,
                na_values=[''],
                keep_default_na=False
            )

            # Una plantilla sin registros puede ser un reporte válido de cero
            # compras. Se distingue de un archivo con filas incompletas: aquí no
            # debe existir ninguna celda con contenido (se ignoran espacios).
            archivo_sin_registros = df_pandas.empty or not any(
                not pd.isna(valor) and str(valor).strip()
                for valor in df_pandas.to_numpy().ravel()
            )
            
            # Eliminar filas completamente vacías
            df_pandas = df_pandas.dropna(how='all')

            # Eliminar columnas con nombres numéricos (ej: 0, 0.1, 0.2) o 'Unnamed'
            # Estas columnas se crean cuando el Excel tiene columnas sin encabezado
            columnas_antes = len(df_pandas.columns)
            columnas_a_mantener = []

            for col in df_pandas.columns:
                col_str = str(col)
                # Verificar si la columna es numérica (ej: 0, 0.1, 0.2) o empieza con 'Unnamed'
                if re.match(r'^\d+(\.\d+)?$', col_str) or col_str.startswith('Unnamed'):
                    continue  # Saltar esta columna
                columnas_a_mantener.append(col)

            df_pandas = df_pandas[columnas_a_mantener]

            columnas_despues = len(df_pandas.columns)
            if columnas_antes > columnas_despues:
                self.gestor_logs.logger.info(f"   • Columnas sin nombre eliminadas: {columnas_antes - columnas_despues}")

            if not archivo_sin_registros:
                resultado['registros_leidos'] = len(df_pandas)
                self.gestor_logs.incrementar_contador('registros_totales_leidos', len(df_pandas))

            # 2.5 Normalizar nombres de columnas (eliminar espacios al inicio/final)
            df_pandas.columns = df_pandas.columns.str.strip()
            self.gestor_logs.logger.debug(f"   • Nombres de columnas normalizados (espacios eliminados)")

            # 2.6 Deduplicar columnas con el mismo nombre base
            # Cuando el Excel tiene columnas duplicadas, pandas las renombra agregando un número
            # al final: col, col.1, col.2, ... (con punto) o col1, col2, ... (sin punto).
            # Estrategia: para cada columna, intentar quitar el sufijo numérico final y verificar
            # que el nombre resultante exista como OTRA columna en el DataFrame.
            # Así se evitan falsos positivos como "PROMEDIO MÓVIL % RCS/ml X 1000"
            # donde el 1000 es parte del nombre real, no un sufijo.
            all_col_strs = set(str(c) for c in df_pandas.columns)
            grupos_cols = {}  # base -> [base, variante1, variante2, ...]

            for col in df_pandas.columns:
                col_str = str(col)
                # Intentar quitar sufijo numérico final (con o sin punto antes del número)
                candidato_base = re.sub(r'\.?\d+$', '', col_str)
                if (candidato_base               # no quedó vacío
                        and candidato_base != col_str   # sí se quitó algo
                        and candidato_base in all_col_strs):  # la base existe como columna real
                    if candidato_base not in grupos_cols:
                        grupos_cols[candidato_base] = [candidato_base]
                    if col_str not in grupos_cols[candidato_base]:
                        grupos_cols[candidato_base].append(col_str)

            duplicados = {base: cols for base, cols in grupos_cols.items() if len(cols) > 1}

            if duplicados:
                for base, cols in duplicados.items():
                    # Coalescer: primer valor no nulo entre todas las columnas duplicadas
                    df_pandas[base] = df_pandas[cols[0]]
                    for col_dup in cols[1:]:
                        df_pandas[base] = df_pandas[base].fillna(df_pandas[col_dup])
                    # Eliminar las columnas con sufijo numerado (.1, .2, 1, 2, ...)
                    df_pandas = df_pandas.drop(columns=[c for c in cols if c != base])

                detalle_dup = ', '.join(
                    f'"{base}" ({len(cols)} veces)' for base, cols in duplicados.items()
                )
                self.gestor_logs.logger.warning(
                    f"   ⚠ Columnas duplicadas consolidadas: {detalle_dup}"
                )

            # Para un reporte realmente vacío se exige la estructura completa.
            # Solo entonces se crea una fila técnica que permite conservar la
            # evidencia del reporte sin inventar datos de compra.
            if archivo_sin_registros:
                columnas_faltantes_formato = [
                    col for col in self.config.COLUMNAS_ESPERADAS
                    if col not in df_pandas.columns
                ]
                if columnas_faltantes_formato:
                    resultado['errores_conversion_numerica'].append({
                        'tipo': 'COLUMNAS_FORMATO_FALTANTES_ARCHIVO_VACIO',
                        'mensaje': (
                            'El archivo está vacío y no tiene todas las columnas del formato: '
                            + ', '.join(columnas_faltantes_formato)
                        )
                    })
                    return resultado

                fila_control = {col: '' for col in df_pandas.columns}
                fila_control['COMPROBANTE DE PAGO'] = '0'
                fila_control['NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA'] = self.config.NIT_SIN_PROVEEDOR
                fila_control['NÚMERO TOTAL DE LITROS COMPRADOS'] = '0'
                df_pandas = pd.DataFrame([fila_control], columns=df_pandas.columns)
                resultado['es_reporte_sin_compras'] = True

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
            
            # 5. Validar y convertir columnas numéricas
            df, errores_numericos = self._validar_y_convertir_numericas(df, filename)
            resultado['errores_conversion_numerica'].extend(errores_numericos)
            resultado['filas_eliminadas'] += len(errores_numericos)
            
            if df.is_empty():
                return resultado

            # 5.5 Completar NIT proveedor con dígito de verificación desde NormalizarTipoPlanta
            df, nit_completados = self._completar_nit_proveedor_desde_tipo_planta(df, filename)
            resultado['nit_proveedor_completados'] = nit_completados
            
            # 6. Normalizar fechas. La fila de control no tiene una fecha de
            # liquidación real; el período se obtiene del nombre del archivo.
            if archivo_sin_registros:
                errores_fechas = []
            else:
                df, errores_fechas = self._normalizar_fechas(df, filename)
                resultado['errores_fechas'].extend(errores_fechas)
            
            if df.is_empty():
                return resultado
            
            # 7. Validar columnas críticas NO vacías. La fila de control es la
            # única excepción: sus campos reales permanecen vacíos deliberadamente.
            if not archivo_sin_registros:
                df = self._validar_columnas_criticas(df, filename)
            
            if df.is_empty():
                return resultado
            
            # 8. Agregar columnas EXTRACT del nombre del archivo
            df = self._agregar_columnas_extract(df, filename)

            if archivo_sin_registros and df['Extracted_NIT'][0] is None:
                resultado['errores_conversion_numerica'].append({
                    'tipo': 'NOMBRE_ARCHIVO_INVALIDO_REPORTE_VACIO',
                    'mensaje': (
                        'No se pudo extraer NIT, DIVIPOLA, código USP y período del nombre; '
                        'no se genera la fila de control para evitar una llave ambigua'
                    )
                })
                return resultado

            # 9. Aplicar normalizaciones de liquidación
            if archivo_sin_registros:
                # Los datos de ubicación pertenecen a la planta reportante y se
                # calculan desde la DIVIPOLA del nombre. No se normalizan campos de
                # proveedor/predio inexistentes.
                dept_planta, muni_planta = self.configuraciones.ubicacion_divipola(filename)
                df = df.with_columns([
                    pl.lit(dept_planta).cast(pl.Utf8).alias('DEPARTAMENTO'),
                    pl.lit(muni_planta).cast(pl.Utf8).alias('MUNICIPIO'),
                    pl.lit('SIN PROVEEDOR').alias('tipo de planta usp'),
                    pl.lit(None).cast(pl.Utf8).alias('TIPO DE PLANTA')
                ])
                errores_norm = {
                    'dept_mun': 0,
                    'tipo_proveedor': 0,
                    'tipo_planta': 0,
                    'nit_comprador': 0
                }
            else:
                df, errores_norm = self._aplicar_normalizaciones_liquidacion(df, filename)
            resultado['errores_dept_mun'] = errores_norm['dept_mun']
            resultado['errores_tipo_proveedor'] = errores_norm['tipo_proveedor']
            resultado['errores_tipo_planta'] = errores_norm['tipo_planta']
            resultado['errores_nit_comprador'] = errores_norm['nit_comprador']

            # Agregar columna 'duplicado' con información de relación archivo original/corregido
            df = df.with_columns([
                pl.lit(tipo_relacion).alias("duplicado")
            ])

            # Éxito
            resultado['procesado'] = True
            resultado['registros_validos'] = len(df)
            resultado['dataframe'] = df

            if archivo_sin_registros:
                self.gestor_logs.incrementar_contador('archivos_sin_compras')
                self.gestor_logs.registrar_evento(
                    'REPORTE_SIN_COMPRAS_GENERADO',
                    filename,
                    'Plantilla vacía con estructura válida: se generó una fila de control con comprobante=0, proveedor=0 y litros=0',
                    'INFO'
                )
            
            self.gestor_logs.incrementar_contador('archivos_procesados')
            self.gestor_logs.registrar_evento(
                "ARCHIVO_PROCESADO",
                filename,
                (
                    "Procesado como reporte sin compras: 1 fila de control"
                    if archivo_sin_registros
                    else f"Procesado: {len(df)} registros válidos de {resultado['registros_leidos']} leídos"
                ),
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
        """
        Valida y convierte columnas numéricas.
        MEJORADO: Solo elimina filas si hay error en columnas CRÍTICAS (NITs).
        Para columnas no críticas, mantiene el valor original y reporta.
        """
        errores = []
        indices_eliminar = set()

        for col in self.config.COLUMNAS_NUMERICAS:
            if col not in df.columns:
                continue

            es_nit_cedula = col in self.config.COLUMNAS_NIT_CEDULA
            es_columna_critica = es_nit_cedula  # Solo NITs/Cédulas son críticas

            for idx in range(len(df)):
                valor = df[col][idx]

                if pd.isna(valor) or str(valor).strip() == '':
                    continue

                # Normalizar valor (quitar espacios al inicio/final)
                valor_normalizado = str(valor).strip()

                # Intentar convertir
                valor_numerico, tipo_error = self.validador_numerico.limpiar_y_convertir(valor_normalizado, es_nit_cedula)

                if tipo_error:
                    if es_columna_critica:
                        # Columna CRÍTICA (NIT/Cédula) - ELIMINAR FILA
                        indices_eliminar.add(idx)

                        try:
                            row_data = dict(zip(df.columns, df.row(idx)))
                        except:
                            row_data = {}

                        self.gestor_logs.registrar_fila_eliminada(
                            filename,
                            idx,
                            f"Valor no numérico en columna crítica '{col}': '{valor}'",
                            "NUMERICA_CRITICA",
                            row_data
                        )

                        self.gestor_logs.incrementar_contador('filas_eliminadas_numericas')

                    # Registrar error (tanto para críticas como no críticas)
                    errores.append({
                        'tipo': 'NO_NUMERICO' if es_columna_critica else 'NO_NUMERICO_NO_CRITICO',
                        'archivo': filename,
                        'fila': idx + 2,
                        'columna': col,
                        'valor_original': str(valor),
                        'mensaje': f"Valor no convertible a numérico. {'Fila eliminada (columna crítica)' if es_columna_critica else 'Valor preservado tal cual'}",
                        'accion': 'FILA_ELIMINADA' if es_columna_critica else 'VALOR_PRESERVADO'
                    })

                    self.gestor_logs.incrementar_contador('errores_conversion_numerica')

        # Eliminar solo filas con problemas en columnas CRÍTICAS
        if indices_eliminar:
            mask = [i not in indices_eliminar for i in range(len(df))]
            df = df.filter(pl.Series(mask))

            self.gestor_logs.logger.info(
                f"Eliminadas {len(indices_eliminar)} filas por valores no numéricos en columnas CRÍTICAS (NITs/Cédulas) en {filename}"
            )

        # Reemplazar "ND" por "0" en columnas de NITs/Cédulas
        for col in self.config.COLUMNAS_NIT_CEDULA:
            if col in df.columns:
                try:
                    df = df.with_columns(
                        pl.when(pl.col(col).cast(pl.Utf8).str.to_uppercase().str.strip_chars() == "ND")
                        .then(pl.lit("0"))
                        .otherwise(pl.col(col))
                        .alias(col)
                    )
                except:
                    pass

        # Limpiar columnas numéricas restantes (NITs principalmente).
        # Se expande la notación científica antes de descartar los no dígitos: si no,
        # '8.07e+18' quedaría como '807e18' → '80718' y el NIT cambiaría de magnitud.
        for col in self.config.COLUMNAS_NIT_CEDULA:
            if col in df.columns:
                try:
                    df = df.with_columns(
                        expr_identificacion_digitos(col).alias(col)
                    )
                    self.gestor_logs.incrementar_contador('conversiones_numericas', len(df))
                except:
                    pass

        return df, errores
    
    def _normalizar_fechas(self, df: pl.DataFrame, filename: str) -> Tuple[pl.DataFrame, List[Dict]]:
        """Normaliza fechas - MODIFICADO: Ya NO elimina filas por fechas inválidas"""
        errores = []
        # CAMBIO: Ya no se eliminan filas por problemas de fecha
        # indices_eliminar = set()

        for col_fecha in self.config.COLUMNAS_FECHAS:
            if col_fecha not in df.columns:
                continue

            es_critica = (col_fecha == "FECHA DE LIQUIDACIÓN")

            for idx in range(len(df)):
                valor = df[col_fecha][idx]

                # Si está vacía, solo registrar advertencia (NO eliminar)
                if pd.isna(valor) or str(valor).strip() == '':
                    if es_critica:
                        # CAMBIO: Registrar advertencia en lugar de eliminar
                        self.gestor_logs.registrar_advertencia(
                            filename,
                            idx,
                            col_fecha,
                            "FECHA DE LIQUIDACIÓN vacía - Se consolida de todas formas",
                            valor_encontrado=""
                        )
                        self.gestor_logs.incrementar_contador('filas_con_advertencias')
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
                    # CAMBIO: No se pudo normalizar - Registrar advertencia pero NO eliminar
                    if es_critica:
                        # Registrar advertencia (NO eliminar)
                        self.gestor_logs.registrar_advertencia(
                            filename,
                            idx,
                            col_fecha,
                            f"FECHA DE LIQUIDACIÓN no válida o fuera de rango - Se consolida de todas formas",
                            valor_encontrado=str(valor)
                        )

                        errores.append({
                            'tipo': 'FECHA_INVALIDA',
                            'archivo': filename,
                            'fila': idx + 2,
                            'columna': col_fecha,
                            'valor_original': str(valor),
                            'metodo_aplicado': resultado_norm['metodo'],
                            'mensaje': 'No se pudo normalizar o está fuera de rango (2012-actual) - CONSOLIDADO DE TODAS FORMAS'
                        })

                        self.gestor_logs.incrementar_contador('errores_fechas')
                        self.gestor_logs.incrementar_contador('filas_con_advertencias')
                        # CAMBIO: Ya NO incrementa 'filas_eliminadas_fechas'

        # CAMBIO: Ya no se eliminan filas por problemas de fecha
        # if indices_eliminar:
        #     mask = [i not in indices_eliminar for i in range(len(df))]
        #     df = df.filter(pl.Series(mask))
        #
        #     self.gestor_logs.logger.info(
        #         f"Eliminadas {len(indices_eliminar)} filas por fechas inválidas en {filename}"
        #     )

        return df, errores
    
    def _validar_columnas_criticas(self, df: pl.DataFrame, filename: str) -> pl.DataFrame:
        """Valida que columnas críticas no estén vacías"""
        indices_eliminar = set()
        
        for col in self.columnas_criticas:
            if col not in df.columns:
                continue
            
            for idx in range(len(df)):
                if idx in indices_eliminar:
                    continue
                
                valor = df[col][idx]

                # Permitir NIT_SIN_PROVEEDOR (0) como valor válido para reportes sin compras
                if col == 'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA':
                    valor_str = str(valor).strip().lstrip('0') if not pd.isna(valor) else ''
                    if valor_str == '' or str(valor).strip() == self.config.NIT_SIN_PROVEEDOR:
                        continue

                if pd.isna(valor) or str(valor).strip() == '':
                    indices_eliminar.add(idx)
                    
                    try:
                        row_data = dict(zip(df.columns, df.row(idx)))
                    except:
                        row_data = {}
                    
                    self.gestor_logs.registrar_fila_eliminada(
                        filename,
                        idx,
                        f"Columna crítica '{col}' está vacía",
                        "CRITICA",
                        row_data
                    )
                    
                    self.gestor_logs.incrementar_contador('filas_eliminadas_criticas')
        
        # Eliminar filas
        if indices_eliminar:
            mask = [i not in indices_eliminar for i in range(len(df))]
            df = df.filter(pl.Series(mask))
            
            self.gestor_logs.logger.info(
                f"Eliminadas {len(indices_eliminar)} filas por columnas críticas vacías en {filename}"
            )
        
        return df
    
    def _agregar_columnas_extract(self, df: pl.DataFrame, filename: str) -> pl.DataFrame:
        """Agrega columnas EXTRACT del nombre del archivo"""
        # Patrón: NIT-DIVIPOLA-CODUSP-TIPO-FECHAINICIO-FECHAFINAL
        patron = r'^(\d+)-(\d+)-(\d+[^-]*)-([A-Z]+)-(\d{4}-\d{2}-\d{2})-(\d{4}-\d{2}-\d{2})'
        match = re.match(patron, filename)
        
        if match:
            df = df.with_columns([
                pl.lit(match.group(1)).alias("Extracted_NIT"),
                pl.lit(match.group(2)).alias("Extracted_divipola"),
                pl.lit(match.group(3)).alias("Extracted_usp_codigo"),
                pl.lit(match.group(5)).alias("Extracted_fecha_inicio"),
                pl.lit(match.group(6)).alias("Extracted_fecha_final"),
                pl.lit(f"{match.group(5)}-{match.group(6)}").alias("Extracted_periodo_liquidacion_archivo"),
                pl.lit(filename).alias("Source.Name")
            ])
        else:
            # Valores por defecto
            df = df.with_columns([
                pl.lit(None).alias("Extracted_NIT"),
                pl.lit(None).alias("Extracted_divipola"),
                pl.lit(None).alias("Extracted_usp_codigo"),
                pl.lit(None).alias("Extracted_fecha_inicio"),
                pl.lit(None).alias("Extracted_fecha_final"),
                pl.lit(None).alias("Extracted_periodo_liquidacion_archivo"),
                pl.lit(filename).alias("Source.Name")
            ])
        
        return df
    
    def _aplicar_normalizaciones_liquidacion(self, df: pl.DataFrame, filename: str) -> Tuple[pl.DataFrame, Dict]:
        """
        Aplica normalizaciones específicas de liquidación:
        1. Departamento/Municipio
        2. Tipo de Proveedor
        3. Tipo de Planta (cruce por NIT)
        
        Retorna: (df_normalizado, dict_errores)
        """
        errores = {
            'dept_mun': 0,
            'tipo_proveedor': 0,
            'tipo_planta': 0,
            'nit_comprador': 0
        }
        
        # 1. Crear clave geográfica
        df = df.with_columns([
            (pl.col("DEPARTAMENTO DEL PREDIO").fill_null("DESCONOCIDO").cast(pl.Utf8).str.strip_chars().str.to_uppercase() +
             pl.lit("/") +
             pl.col("MUNICIPIO DEL PREDIO").fill_null("DESCONOCIDO").cast(pl.Utf8).str.strip_chars().str.to_uppercase())
            .alias("CLAVE_GEO")
        ])
        
        # Normalizar clave geográfica (quitar acentos, mayúsculas)
        df = df.with_columns([
            pl.col("CLAVE_GEO").map_elements(
                lambda x: NormalizadorTexto.normalizar_texto_completo(x) if x else "",
                return_dtype=pl.Utf8
            ).alias("CLAVE_GEO")
        ])
        
        # 2. Normalización Departamento/Municipio
        df, errores_dept_mun = self._normalizar_departamento_municipio(df, filename)
        errores['dept_mun'] = errores_dept_mun
        
        # 3. Normalización Tipo de Proveedor
        df, errores_tipo_prov = self._normalizar_tipo_proveedor(df, filename)
        errores['tipo_proveedor'] = errores_tipo_prov
        
        # 4. Normalización Tipo de Planta (cruce por NIT)
        df, errores_tipo_planta = self._normalizar_tipo_planta(df, filename)
        errores['tipo_planta'] = errores_tipo_planta
        
        return df, errores
    
    def _normalizar_departamento_municipio(self, df: pl.DataFrame, filename: str) -> Tuple[pl.DataFrame, int]:
        """Normaliza departamento y municipio mediante cruce con base de normalización"""
        norm_df = self.configuraciones.norm_dept_mun_df
        
        if norm_df.empty:
            self.gestor_logs.logger.warning("⚠️ Base de normalización Dept/Mun vacía, saltando normalización")
            df = df.with_columns([
                pl.lit(None).alias("DEPARTAMENTO"),
                pl.lit(None).alias("MUNICIPIO")
            ])
            return df, 0
        
        # Convertir base de normalización a Polars
        norm_pl = pl.from_pandas(norm_df)
        
        # Join
        df = df.join(
            norm_pl.select([
                "DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO",
                "DEPARTAMENTO_NORMALIZADO",
                "MUNICIPIO_NORMALIZADO"
            ]),
            left_on="CLAVE_GEO",
            right_on="DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO",
            how="left"
        )
        
        # Renombrar columnas y eliminar CLAVE_GEO (ya no se necesita)
        df = df.rename({
            "DEPARTAMENTO_NORMALIZADO": "DEPARTAMENTO",
            "MUNICIPIO_NORMALIZADO": "MUNICIPIO"
        })
        if "CLAVE_GEO" in df.columns:
            df = df.drop("CLAVE_GEO")
        
        # Registrar filas sin cruce en la base de normalización
        errores_dept_mun = df.filter(pl.col("DEPARTAMENTO").is_null())
        num_sin_match = len(errores_dept_mun)

        # Fallback DIVIPOLA: si la base no resolvió, usar la ubicación de la
        # planta que reporta (código DIVIPOLA del nombre del archivo)
        dept_planta, muni_planta = self.configuraciones.ubicacion_divipola(filename)
        resueltos_divipola = 0
        if num_sin_match > 0 and dept_planta:
            resueltos_divipola = num_sin_match
            df = df.with_columns([
                pl.when(pl.col("DEPARTAMENTO").is_null())
                .then(pl.lit(dept_planta))
                .otherwise(pl.col("DEPARTAMENTO"))
                .alias("DEPARTAMENTO")
            ])
            if muni_planta:
                df = df.with_columns([
                    pl.when(pl.col("MUNICIPIO").is_null())
                    .then(pl.lit(muni_planta))
                    .otherwise(pl.col("MUNICIPIO"))
                    .alias("MUNICIPIO")
                ])
            self.gestor_logs.logger.info(
                f"✓ {resueltos_divipola} registros sin cruce Dept/Mun resueltos con la DIVIPOLA "
                f"de la planta ({dept_planta}/{muni_planta or 'sin municipio'}) en {filename}"
            )

        num_errores = num_sin_match - resueltos_divipola

        if num_sin_match > 0:
            if num_errores > 0:
                self.gestor_logs.logger.warning(
                    f"⚠️ {num_errores} registros sin normalización Dept/Mun en {filename}"
                )
                self.gestor_logs.incrementar_contador('errores_normalizacion_dept_mun', num_errores)

            # Guardar en el reporte todas las filas sin cruce en la base,
            # indicando si la DIVIPOLA de la planta las resolvió
            for idx in range(min(num_sin_match, 1000)):
                row = errores_dept_mun.row(idx, named=True)
                self.gestor_logs.errores_dept_mun.append({
                    'Archivo': filename,
                    'DEPARTAMENTO DEL PREDIO': row.get('DEPARTAMENTO DEL PREDIO', ''),
                    'MUNICIPIO DEL PREDIO': row.get('MUNICIPIO DEL PREDIO', ''),
                    'Resuelto con DIVIPOLA': 'SÍ' if resueltos_divipola else 'NO',
                    'DEPARTAMENTO DIVIPOLA': dept_planta or '',
                    'MUNICIPIO DIVIPOLA': muni_planta or ''
                })
        
        # Si no hubo cruce en la base de normalizacion, conservar el valor original
        # para evitar que el consolidado quede vacio. El error ya quedo registrado.
        dept_original = pl.col("DEPARTAMENTO DEL PREDIO").fill_null("").cast(pl.Utf8).str.strip_chars()
        muni_original = pl.col("MUNICIPIO DEL PREDIO").fill_null("").cast(pl.Utf8).str.strip_chars()
        
        df = df.with_columns([
            pl.when(pl.col("DEPARTAMENTO").is_null() & (dept_original != ""))
            .then(
                dept_original.map_elements(
                    lambda x: NormalizadorTexto.normalizar_texto_completo(x) if x else "",
                    return_dtype=pl.Utf8
                )
            )
            .otherwise(pl.col("DEPARTAMENTO"))
            .alias("DEPARTAMENTO"),
            pl.when(pl.col("MUNICIPIO").is_null() & (muni_original != ""))
            .then(
                muni_original.map_elements(
                    lambda x: NormalizadorTexto.normalizar_texto_completo(x) if x else "",
                    return_dtype=pl.Utf8
                )
            )
            .otherwise(pl.col("MUNICIPIO"))
            .alias("MUNICIPIO")
        ])
        
        self.gestor_logs.incrementar_contador('normalizaciones_departamento', len(df) - num_errores)
        self.gestor_logs.incrementar_contador('normalizaciones_municipio', len(df) - num_errores)
        
        return df, num_errores
    
    def _normalizar_tipo_proveedor(self, df: pl.DataFrame, filename: str) -> Tuple[pl.DataFrame, int]:
        """Normaliza tipo de proveedor mediante cruce con base de normalización"""
        norm_df = self.configuraciones.norm_tipo_proveedor_df
        
        if norm_df.empty:
            self.gestor_logs.logger.warning("⚠️ Base de normalización Tipo Proveedor vacía, saltando normalización")
            df = df.with_columns([
                pl.lit(None).alias("TIPO DE PLANTA")
            ])
            return df, 0
        
        # Normalizar columna TIPO DE PROVEEDOR
        df = df.with_columns([
            pl.col("TIPO DE PROVEEDOR").map_elements(
                lambda x: NormalizadorTexto.normalizar_texto_completo(x) if x else "",
                return_dtype=pl.Utf8
            ).alias("TIPO_PROV_NORMALIZADO")
        ])
        
        # Convertir base de normalización a Polars
        norm_pl = pl.from_pandas(norm_df)
        
        # Join
        df = df.join(
            norm_pl.select([
                "TIPO DE PROVEEDOR DE LECHE CRUDA",
                "CORECCION TIPO DE PROVEEDOR"
            ]),
            left_on="TIPO_PROV_NORMALIZADO",
            right_on="TIPO DE PROVEEDOR DE LECHE CRUDA",
            how="left"
        )
        
        # Renombrar columna
        df = df.rename({
            "CORECCION TIPO DE PROVEEDOR": "TIPO DE PLANTA"
        })
        
        # Rellenar valores sin coincidencia con "SIN IDENTIFICAR"
        df = df.with_columns([
            pl.col("TIPO DE PLANTA").fill_null("SIN IDENTIFICAR")
        ])
        
        # Registrar errores
        errores_tipo_prov = df.filter(pl.col("TIPO DE PLANTA") == "SIN IDENTIFICAR")
        num_errores = len(errores_tipo_prov)
        
        if num_errores > 0:
            self.gestor_logs.logger.warning(
                f"⚠️ {num_errores} registros sin normalización Tipo Proveedor en {filename}"
            )
            self.gestor_logs.incrementar_contador('errores_normalizacion_tipo_proveedor', num_errores)
            
            # Guardar errores para reporte
            for idx in range(min(num_errores, 1000)):
                row = errores_tipo_prov.row(idx, named=True)
                self.gestor_logs.errores_tipo_proveedor.append({
                    'Archivo': filename,
                    'TIPO DE PROVEEDOR Original': row.get('TIPO DE PROVEEDOR', '')
                })
        
        self.gestor_logs.incrementar_contador('normalizaciones_tipo_proveedor', len(df) - num_errores)
        
        # Limpiar columna temporal
        df = df.drop("TIPO_PROV_NORMALIZADO")
        
        return df, num_errores
    
    def _normalizar_tipo_planta(self, df: pl.DataFrame, filename: str) -> Tuple[pl.DataFrame, int]:
        """Normaliza tipo de planta mediante cruce de NIT proveedor con base de normalización.

        Estrategia de búsqueda:
          PASO 1 - Buscar NIT del proveedor contra columna 'NIT COMPLETO' (con dígito de verificación).
          PASO 2 - Si no encontró, buscar el mismo NIT contra columna 'NIT' (sin dígito de verificación).
        """
        norm_df = self.configuraciones.norm_tipo_planta_df

        if norm_df.empty:
            self.gestor_logs.logger.warning("⚠️ Base de normalización Tipo Planta vacía, saltando normalización")
            df = df.with_columns([
                pl.lit(None).alias("tipo de planta usp")
            ])
            return df, 0

        # Convertir base de normalización a Polars
        norm_pl = pl.from_pandas(norm_df)

        # Limpiar NIT proveedor (solo dígitos)
        df = df.with_columns([
            expr_identificacion_digitos("NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA")
            .alias("NIT_PROVEEDOR_LIMPIO")
        ])

        # Identificar filas sin proveedor (NIT == "0") antes de los joins
        nit_placeholder = ConfiguracionConsolidacion.NIT_SIN_PROVEEDOR
        num_sin_proveedor = df.filter(pl.col("NIT_PROVEEDOR_LIMPIO") == nit_placeholder).height
        if num_sin_proveedor > 0:
            self.gestor_logs.logger.info(
                f"ℹ️ {num_sin_proveedor} filas con NIT proveedor=0 (reporte sin compras) en {filename}"
            )

        # PASO 1: Join contra 'NIT COMPLETO' (NIT con dígito de verificación)
        df = df.join(
            norm_pl.select(["NIT COMPLETO", "TIPO DE PLANTA"]),
            left_on="NIT_PROVEEDOR_LIMPIO",
            right_on="NIT COMPLETO",
            how="left"
        )

        if "TIPO DE PLANTA_right" in df.columns:
            df = df.rename({"TIPO DE PLANTA_right": "tipo de planta usp"})
        else:
            df = df.with_columns([
                pl.lit(None).alias("tipo de planta usp")
            ])

        # PASO 2: Para los no encontrados, buscar contra 'NIT' (sin dígito de verificación)
        sin_coincidencia = df.filter(pl.col("tipo de planta usp").is_null())

        if len(sin_coincidencia) > 0:
            sin_coincidencia_con_match = sin_coincidencia.join(
                norm_pl.select(["NIT", "TIPO DE PLANTA"]),
                left_on="NIT_PROVEEDOR_LIMPIO",
                right_on="NIT",
                how="left"
            )

            encontrados_paso2 = sin_coincidencia_con_match.filter(
                pl.col("TIPO DE PLANTA_right").is_not_null()
            )
            num_encontrados_paso2 = len(encontrados_paso2)

            if num_encontrados_paso2 > 0:
                self.gestor_logs.logger.info(
                    f"🔍 Búsqueda por NIT (sin dígito verificación): {num_encontrados_paso2} NITs encontrados en {filename}"
                )

                for row in encontrados_paso2.iter_rows(named=True):
                    nit_limpio = row["NIT_PROVEEDOR_LIMPIO"]
                    tipo_planta = row["TIPO DE PLANTA_right"]

                    df = df.with_columns([
                        pl.when(
                            (pl.col("NIT_PROVEEDOR_LIMPIO") == nit_limpio) &
                            (pl.col("tipo de planta usp").is_null())
                        )
                        .then(pl.lit(tipo_planta))
                        .otherwise(pl.col("tipo de planta usp"))
                        .alias("tipo de planta usp")
                    ])

        # Restaurar "SIN PROVEEDOR" para filas con NIT=0 (el join las dejó en null)
        df = df.with_columns([
            pl.when(pl.col("NIT_PROVEEDOR_LIMPIO") == nit_placeholder)
            .then(pl.lit("SIN PROVEEDOR"))
            .otherwise(pl.col("tipo de planta usp"))
            .alias("tipo de planta usp")
        ])

        # Registrar errores (NITs no encontrados, excluyendo los SIN PROVEEDOR)
        errores_tipo_planta = df.filter(
            pl.col("tipo de planta usp").is_null()
        )
        num_errores = len(errores_tipo_planta)

        if num_errores > 0:
            self.gestor_logs.logger.warning(
                f"⚠️ {num_errores} NITs de proveedor no encontrados en NormalizarTipoPlanta en {filename}"
            )
            self.gestor_logs.incrementar_contador('errores_normalizacion_tipo_planta', num_errores)

            for idx in range(min(num_errores, 1000)):
                row = errores_tipo_planta.row(idx, named=True)
                self.gestor_logs.errores_tipo_planta.append({
                    'Archivo': filename,
                    'NIT Proveedor': row.get('NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA', '')
                })

        # Limpiar columna temporal
        df = df.drop("NIT_PROVEEDOR_LIMPIO")

        return df, num_errores


# ============================================================================
# CONSOLIDADOR
# ============================================================================
class Consolidador:
    """Consolida múltiples DataFrames de Polars en uno solo"""
    
    def __init__(self, procesador: ProcesadorArchivos, gestor_logs: GestorLogs):
        self.procesador = procesador
        self.gestor_logs = gestor_logs
        self.config = ConfiguracionConsolidacion()
    
    def consolidar_dataframes(self, resultados: List[Dict]) -> pl.DataFrame:
        """Consolida los DataFrames procesados en uno solo"""
        dataframes_armonizados = []
        
        # Filtrar solo resultados exitosos
        resultados_exitosos = [r for r in resultados if r['procesado'] and r['dataframe'] is not None]
        
        if not resultados_exitosos:
            raise Exception("No hay DataFrames válidos para consolidar")
        
        self.gestor_logs.logger.info(f"🔗 Consolidando {len(resultados_exitosos)} DataFrames...")
        
        # Determinar columnas finales (unión de todas las columnas)
        todas_las_columnas = set()
        for resultado in resultados_exitosos:
            todas_las_columnas.update(resultado['dataframe'].columns)
        
        columnas_a_usar = sorted(list(todas_las_columnas))
        
        self.gestor_logs.logger.info(f"📊 Total de columnas únicas: {len(columnas_a_usar)}")
        
        # Armonizar cada DataFrame
        for resultado in resultados_exitosos:
            df = resultado['dataframe']
            
            # Agregar columnas faltantes con None
            columnas_faltantes = set(columnas_a_usar) - set(df.columns)
            
            if columnas_faltantes:
                for col in columnas_faltantes:
                    df = df.with_columns(pl.lit(None).alias(col))
            
            # Asegurar que todas las columnas sean String
            columnas_a_convertir = {}
            for col in columnas_a_usar:
                if col in df.columns:
                    columnas_a_convertir[col] = pl.col(col).cast(pl.Utf8, strict=False)
            
            if columnas_a_convertir:
                df = df.with_columns(**columnas_a_convertir)
            
            # Seleccionar SOLO las columnas finales en el orden correcto
            df_seleccionado = df.select(columnas_a_usar)
            dataframes_armonizados.append(df_seleccionado)
        
        # Concatenar DataFrames armonizados
        self.gestor_logs.logger.info("🔗 Concatenando DataFrames armonizados...")
        
        try:
            df_consolidado = pl.concat(dataframes_armonizados, how='vertical')

            self.gestor_logs.logger.info(
                f"✅ Consolidación exitosa: {len(df_consolidado):,} registros, "
                f"{len(df_consolidado.columns)} columnas"
            )

            # Eliminar filas completamente idénticas en todas las columnas
            registros_antes = len(df_consolidado)
            df_consolidado = df_consolidado.unique(keep='first')
            registros_despues = len(df_consolidado)
            duplicados_eliminados = registros_antes - registros_despues
            if duplicados_eliminados > 0:
                self.gestor_logs.logger.info(
                    f"🗑️ Duplicados eliminados: {duplicados_eliminados:,} registros "
                    f"({registros_despues:,} registros únicos restantes)"
                )
            else:
                self.gestor_logs.logger.info("✅ No se encontraron duplicados")

            # Agregar columnas derivadas
            df_consolidado = self._agregar_columnas_derivadas(df_consolidado)

            return df_consolidado
            
        except Exception as e:
            self.gestor_logs.logger.error(f"❌ Error concatenando DataFrames: {str(e)}")
            self.gestor_logs.logger.error(f"   Detalles técnicos: {traceback.format_exc()}")
            raise
    
    def _agregar_columnas_derivadas(self, df_consolidado: pl.DataFrame) -> pl.DataFrame:
        """
        Agrega columnas derivadas después de la consolidación:
        - agente_provedor_comprador
        - TIPO DE PROVEEDOR FINAL
        - CREACION_TIPO_PROVEEDOR_FINAL
        """
        self.gestor_logs.logger.info("🔧 Agregando columnas derivadas...")
        
        # Los NITs en dígitos se materializan una sola vez: la limpieza expande la
        # notación científica en Python y se reutiliza en varias expresiones.
        df_consolidado = df_consolidado.with_columns([
            expr_identificacion_digitos("NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA")
            .alias("_NIT_COMPRADOR_DIGITOS"),
            expr_identificacion_digitos("NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA")
            .alias("_NIT_PROVEEDOR_DIGITOS"),
        ])

        # 1. COLUMNA: agente_provedor_comprador
        # Un proveedor solo es agente comprador si su NIT aparece como comprador
        # y ese comprador reporto compras reales (litros > 0) en el consolidado.
        nit_comprador_limpio = pl.col("_NIT_COMPRADOR_DIGITOS")
        nit_proveedor_limpio = pl.col("_NIT_PROVEEDOR_DIGITOS")
        litros_comprados = pl.col("NÚMERO TOTAL DE LITROS COMPRADOS").cast(pl.Float64, strict=False).fill_null(0)

        compradores_con_litros = (
            df_consolidado
            .with_columns([
                nit_comprador_limpio.alias("_NIT_COMPRADOR_LIMPIO"),
                litros_comprados.alias("_LITROS_COMPRADOS_VALIDACION")
            ])
            .group_by("_NIT_COMPRADOR_LIMPIO")
            .agg(pl.col("_LITROS_COMPRADOS_VALIDACION").sum().alias("_TOTAL_LITROS_REPORTADOS"))
            .filter(
                (pl.col("_NIT_COMPRADOR_LIMPIO").is_not_null()) &
                (pl.col("_NIT_COMPRADOR_LIMPIO").str.strip_chars() != "") &
                (pl.col("_TOTAL_LITROS_REPORTADOS") > 0)
            )
            .select("_NIT_COMPRADOR_LIMPIO")
            .to_series()
            .to_list()
        )
        compradores_con_litros_equivalentes = set(compradores_con_litros)

        # La base de plantas permite emparejar NIT con y sin digito de verificacion.
        # Solo se usa como tabla de equivalencias; no convierte por si sola a agente comprador.
        norm_tipo_planta_df = getattr(
            getattr(getattr(self, "procesador", None), "configuraciones", None),
            "norm_tipo_planta_df",
            pd.DataFrame()
        )
        if (
            not norm_tipo_planta_df.empty and
            "NIT" in norm_tipo_planta_df.columns and
            "NIT COMPLETO" in norm_tipo_planta_df.columns
        ):
            for _, row in norm_tipo_planta_df.iterrows():
                nit_sin_dv = str(row.get("NIT", "")).strip()
                nit_con_dv = str(row.get("NIT COMPLETO", "")).strip()
                valores_equivalentes = {nit for nit in [nit_sin_dv, nit_con_dv] if nit}
                if compradores_con_litros_equivalentes.intersection(valores_equivalentes):
                    compradores_con_litros_equivalentes.update(valores_equivalentes)

        compradores_con_litros = list(compradores_con_litros_equivalentes)

        # Verificar si el NIT del proveedor esta entre los compradores con litros > 0.
        # Excluir filas sin proveedor real (NIT == "0").
        nit_placeholder = ConfiguracionConsolidacion.NIT_SIN_PROVEEDOR
        proveedor_es_comprador_con_litros = (
            (nit_proveedor_limpio != nit_placeholder) &
            nit_proveedor_limpio.is_in(compradores_con_litros)
        )
        proveedor_en_base_plantas = (
            pl.col("tipo de planta usp").is_not_null() &
            (pl.col("tipo de planta usp").cast(pl.Utf8).str.strip_chars() != "") &
            (pl.col("tipo de planta usp") != "SIN PROVEEDOR")
        )
        df_consolidado = df_consolidado.with_columns([
            pl.when(proveedor_es_comprador_con_litros)
            .then(pl.lit("AGENTE COMPRADOR"))
            .otherwise(None)
            .alias("agente_provedor_comprador")
        ])
        
        # Contar coincidencias
        coincidencias = df_consolidado.filter(pl.col("agente_provedor_comprador").is_not_null()).height
        self.gestor_logs.incrementar_contador('coincidencias_agente_proveedor', coincidencias)
        self.gestor_logs.logger.info(f"   ✅ agente_provedor_comprador: {coincidencias} coincidencias")
        
        # 2. COLUMNA: TIPO DE PROVEEDOR FINAL
        # Lógica (prioridad):
        # 1. El proveedor tambien reporto como comprador y con litros > 0 -> 'AGENTE COMPRADOR'
        # 2. Esta en base de plantas, pero no reporto con litros > 0 -> INDIRECTO
        # 3. 'TIPO DE PLANTA' tiene valor valido -> DIRECTO / INDIRECTO
        # 4. 'tipo de planta usp' == "SIN PROVEEDOR" y TIPO DE PLANTA sin valor -> 'SIN PROVEEDOR'
        # 5. Sin datos en ninguna fuente -> vacio
        tipo_planta_expr = (
            pl.when(pl.col("TIPO DE PLANTA") == "DIRECTO")
            .then(pl.lit("DIRECTO"))
            .when(pl.col("TIPO DE PLANTA") == "INDIRECTO")
            .then(pl.lit("INDIRECTO"))
            .when(pl.col("TIPO DE PLANTA") == "SIN IDENTIFICAR")
            .then(pl.lit("INDIRECTO"))
            .when(pl.col("TIPO DE PLANTA").is_not_null())
            .then(pl.lit("INDIRECTO"))
            .otherwise(None)
        )
        df_consolidado = df_consolidado.with_columns([
            pl.when(proveedor_es_comprador_con_litros)
            .then(pl.lit("AGENTE COMPRADOR"))
            .when(proveedor_en_base_plantas)
            .then(pl.lit("INDIRECTO"))
            .when(pl.col("TIPO DE PLANTA").is_not_null() & (pl.col("TIPO DE PLANTA").cast(pl.Utf8).str.strip_chars() != ""))
            .then(tipo_planta_expr)
            .when(pl.col("tipo de planta usp") == "SIN PROVEEDOR")
            .then(pl.lit("SIN PROVEEDOR"))
            .otherwise(None)
            .alias("TIPO DE PROVEEDOR FINAL")
        ])
        
        self.gestor_logs.logger.info("   ✅ TIPO DE PROVEEDOR FINAL creada")
        
        # 3. COLUMNA: CREACION_TIPO_PROVEEDOR_FINAL
        # Indica el origen del valor en TIPO DE PROVEEDOR FINAL
        # - "TIPO_PLANTA_USP" si vino de comprador con litros > 0 o de base plantas
        # - "TIPO_PLANTA" si vino de 'TIPO DE PLANTA'
        df_consolidado = df_consolidado.with_columns([
            pl.when(proveedor_es_comprador_con_litros | proveedor_en_base_plantas)
            .then(pl.lit("TIPO_PLANTA_USP"))
            .otherwise(pl.lit("TIPO_PLANTA"))
            .alias("CREACION_TIPO_PROVEEDOR_FINAL")
        ])

        self.gestor_logs.logger.info("   ✅ CREACION_TIPO_PROVEEDOR_FINAL creada")

        # 4. COLUMNA: clave_duplicacion
        # Clave compuesta por columnas específicas separadas por |
        # Formato: COMPROBANTE|NIT_COMPRADOR|NIT_PROVEEDOR|DEPARTAMENTO|MUNICIPIO|PERIODO|LITROS
        # Usa las columnas normalizadas DEPARTAMENTO y MUNICIPIO en lugar de las originales
        # Si PERIODO LIQUIDADO está vacío (como en una fila de control), usa el
        # período extraído del nombre para no confundir reportes de meses distintos.
        periodo_clave = (
            pl.when(
                pl.col("PERIODO LIQUIDADO").is_null() |
                (pl.col("PERIODO LIQUIDADO").cast(pl.Utf8).str.strip_chars() == "")
            )
            .then(pl.col("Extracted_periodo_liquidacion_archivo").fill_null("").cast(pl.Utf8))
            .otherwise(pl.col("PERIODO LIQUIDADO").cast(pl.Utf8))
        )
        df_consolidado = df_consolidado.with_columns([
            (
                pl.col("COMPROBANTE DE PAGO").fill_null("").cast(pl.Utf8) + pl.lit("|") +
                pl.col("NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA").fill_null("").cast(pl.Utf8) + pl.lit("|") +
                pl.col("NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA").fill_null("").cast(pl.Utf8) + pl.lit("|") +
                pl.col("DEPARTAMENTO").fill_null("").cast(pl.Utf8) + pl.lit("|") +
                pl.col("MUNICIPIO").fill_null("").cast(pl.Utf8) + pl.lit("|") +
                periodo_clave + pl.lit("|") +
                pl.col("NÚMERO TOTAL DE LITROS COMPRADOS").fill_null("").cast(pl.Utf8) + pl.lit("|") +
                pl.col("Extracted_NIT").fill_null("").cast(pl.Utf8) + pl.lit("-") +
                pl.col("Extracted_divipola").fill_null("").cast(pl.Utf8) + pl.lit("-") +
                pl.col("Extracted_usp_codigo").fill_null("").cast(pl.Utf8)
            ).alias("clave_duplicacion")
        ])

        self.gestor_logs.logger.info("   ✅ clave_duplicacion creada")

        # 5. COLUMNA: Identificacion Liquidacion
        # Formato: COMPROBANTE|NIT-divipola-usp_codigo|NIT_PROVEEDOR|PERIODO
        # Igual a Identificacion Acopio pero sin NÚMERO TOTAL DE LITROS COMPRADOS
        df_consolidado = df_consolidado.with_columns([
            (
                pl.when(
                    pl.col("COMPROBANTE DE PAGO").is_null() |
                    (pl.col("COMPROBANTE DE PAGO").cast(pl.Utf8).str.strip_chars() == "")
                )
                .then(pl.lit("nan"))
                .otherwise(pl.col("COMPROBANTE DE PAGO").cast(pl.Utf8)) +
                pl.lit("|") +
                pl.col("Extracted_NIT").fill_null("").cast(pl.Utf8) + pl.lit("-") +
                pl.col("Extracted_divipola").fill_null("").cast(pl.Utf8) + pl.lit("-") +
                pl.col("Extracted_usp_codigo").fill_null("").cast(pl.Utf8) +
                pl.lit("|") +
                # El NIT va como texto de dígitos: pasar por Float64 perdía precisión
                # arriba de 15 cifras y dejaba notación científica en la llave.
                pl.when(pl.col("_NIT_PROVEEDOR_DIGITOS").fill_null("") != "")
                .then(pl.col("_NIT_PROVEEDOR_DIGITOS"))
                .otherwise(pl.col("NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA").fill_null("").cast(pl.Utf8)) +
                pl.lit("|") +
                pl.col("Extracted_periodo_liquidacion_archivo").fill_null("").cast(pl.Utf8)
            ).alias("Identificacion Liquidacion")
        ])

        self.gestor_logs.logger.info("   ✅ Identificacion Liquidacion creada")

        # 6. COLUMNA: duplicado_segun_clave
        # Marca como "Duplicado" si la clave aparece más de una vez en el consolidado
        # Primero contar cuántas veces aparece cada clave
        df_consolidado = df_consolidado.with_columns([
            pl.col("clave_duplicacion").count().over("clave_duplicacion").alias("_conteo_clave")
        ])

        # Marcar como "Duplicado" si el conteo es > 1
        df_consolidado = df_consolidado.with_columns([
            pl.when(pl.col("_conteo_clave") > 1)
            .then(pl.lit("Duplicado"))
            .otherwise(pl.lit(""))
            .alias("duplicado_segun_clave")
        ])

        # Eliminar columna temporal de conteo
        df_consolidado = df_consolidado.drop("_conteo_clave")

        # Contar duplicados
        num_duplicados = df_consolidado.filter(pl.col("duplicado_segun_clave") == "Duplicado").height
        self.gestor_logs.logger.info(f"   ✅ duplicado_segun_clave creada ({num_duplicados} registros duplicados)")


        # 7. COLUMNAS: Fecha Inicio Periodo Validada / Fecha Fin Periodo Validada
        # Extrae las fechas de PERIODO LIQUIDADO (solo formato "DD/MM/YYYY a DD/MM/YYYY").
        # Valida coherencia: inicio < fin, ambas entre 01/01/2022 y la fecha actual.
        # Si no es válido, usa Extracted_fecha_inicio / Extracted_fecha_final (yyyy-mm-dd → dd/mm/yyyy).
        # Si el fallback tampoco pasa validación, deja el valor del Extracted convertido tal cual.
        df_consolidado = self._agregar_fechas_periodo_validadas(df_consolidado)
        self.gestor_logs.logger.info("   ✅ Fecha Inicio Periodo Validada / Fecha Fin Periodo Validada creadas")

        df_consolidado = df_consolidado.drop(
            ["_NIT_COMPRADOR_DIGITOS", "_NIT_PROVEEDOR_DIGITOS"], strict=False
        )

        return df_consolidado

    def _agregar_fechas_periodo_validadas(self, df: pl.DataFrame) -> pl.DataFrame:
        """
        Crea las columnas 'Fecha Inicio Periodo Validada' y 'Fecha Fin Periodo Validada'.

        Reglas:
        1. Parsear PERIODO LIQUIDADO con formato 'DD/MM/YYYY a DD/MM/YYYY' (a/A).
           Validar: inicio < fin, ambas entre 01/01/2022 y hoy.
        2. Si falla, convertir Extracted_fecha_inicio / Extracted_fecha_final (yyyy-mm-dd)
           a dd/mm/yyyy y aplicar la misma validación.
        3. Si el fallback tampoco pasa, usar el valor Extracted convertido sin validar.
        """
        import re as _re
        from datetime import datetime as _dt, date as _date

        FECHA_MIN = _date(2022, 1, 1)
        FECHA_MAX = _dt.now().date()
        _PATRON_PERIODO = _re.compile(
            r'^(\d{2}/\d{2}/\d{4})\s+[aA]\s+(\d{2}/\d{2}/\d{4})$'
        )

        def _parse_ddmmyyyy(s: str):
            try:
                return _dt.strptime(s.strip(), '%d/%m/%Y').date()
            except Exception:
                return None

        def _parse_yyyymmdd(s: str):
            try:
                return _dt.strptime(s.strip(), '%Y-%m-%d').date()
            except Exception:
                return None

        def _fmt(d) -> str:
            return d.strftime('%d/%m/%Y') if d else ''

        def _es_valida(d) -> bool:
            return d is not None and FECHA_MIN <= d <= FECHA_MAX

        def _calcular(row: dict) -> dict:
            periodo   = str(row.get('PERIODO LIQUIDADO') or '')
            ext_ini   = str(row.get('Extracted_fecha_inicio') or '')
            ext_fin   = str(row.get('Extracted_fecha_final') or '')

            # ── Intento 1: parsear PERIODO LIQUIDADO ──────────────────────────
            inicio, fin = None, None
            m = _PATRON_PERIODO.match(periodo.strip())
            if m:
                inicio = _parse_ddmmyyyy(m.group(1))
                fin    = _parse_ddmmyyyy(m.group(2))

            if _es_valida(inicio) and _es_valida(fin) and inicio < fin:
                return {'inicio': _fmt(inicio), 'fin': _fmt(fin)}

            # ── Intento 2: Extracted (yyyy-mm-dd → dd/mm/yyyy) + validación ──
            ini_ext = _parse_yyyymmdd(ext_ini) if ext_ini not in ('', 'nan', 'None', 'null') else None
            fin_ext = _parse_yyyymmdd(ext_fin) if ext_fin not in ('', 'nan', 'None', 'null') else None

            if _es_valida(ini_ext) and _es_valida(fin_ext) and ini_ext < fin_ext:
                return {'inicio': _fmt(ini_ext), 'fin': _fmt(fin_ext)}

            # ── Fallback: Extracted convertido sin validar ────────────────────
            return {
                'inicio': _fmt(ini_ext) if ini_ext else ext_ini,
                'fin':    _fmt(fin_ext) if fin_ext else ext_fin,
            }

        # Verificar que las columnas fuente existen
        cols_necesarias = ['PERIODO LIQUIDADO', 'Extracted_fecha_inicio', 'Extracted_fecha_final']
        for col in cols_necesarias:
            if col not in df.columns:
                df = df.with_columns([
                    pl.lit(None).cast(pl.Utf8).alias(col)
                ])

        resultado = df.select([
            pl.struct(cols_necesarias)
            .map_elements(_calcular, return_dtype=pl.Struct({
                'inicio': pl.Utf8,
                'fin':    pl.Utf8,
            }))
            .alias('_fechas_struct')
        ])

        df = df.with_columns([
            resultado['_fechas_struct'].struct.field('inicio').alias('Fecha Inicio Periodo Validada'),
            resultado['_fechas_struct'].struct.field('fin').alias('Fecha Fin Periodo Validada'),
        ])

        return df

    def _eliminar_duplicados(self, df_consolidado: pl.DataFrame) -> pl.DataFrame:
        """
        Elimina duplicados basándose en las columnas clave de liquidación.
        Prioriza la versión más reciente ("Versión más reciente") sobre las antiguas
        ("Versión antigua"), determinadas por END - Fecha y END - Hora.
        """
        # Definir columnas para identificar duplicados
        columnas_clave = [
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

        # Filtrar solo las columnas que existen en el DataFrame
        columnas_existentes = [col for col in columnas_clave if col in df_consolidado.columns]

        if not columnas_existentes:
            self.gestor_logs.logger.warning(
                "⚠️ No se encontraron columnas clave para eliminar duplicados. Se omite la eliminación."
            )
            return df_consolidado

        self.gestor_logs.logger.info(
            f"🔍 Eliminando duplicados basándose en {len(columnas_existentes)} columnas clave..."
        )

        # Priorizar versión más reciente antes de deduplicar:
        # prioridad=1 → se conserva ("Versión más reciente")
        # prioridad=2 → se descarta si existe un duplicado con prioridad=1
        valores_prioritarios = ["Versión más reciente"]
        col_duplicado = "duplicado"

        if col_duplicado in df_consolidado.columns:
            df_consolidado = df_consolidado.with_columns(
                pl.when(pl.col(col_duplicado).is_in(valores_prioritarios))
                  .then(pl.lit(1))
                  .otherwise(pl.lit(2))
                  .alias("_prioridad_dedup")
            ).sort("_prioridad_dedup")

            df_sin_duplicados = df_consolidado.unique(subset=columnas_existentes, keep='first')
            df_sin_duplicados = df_sin_duplicados.drop("_prioridad_dedup")
        else:
            # Sin columna 'duplicado', mantener primera ocurrencia como antes
            df_sin_duplicados = df_consolidado.unique(subset=columnas_existentes, keep='first')

        return df_sin_duplicados


# ============================================================================
# GENERADOR DE REPORTES
# ============================================================================
class GeneradorReportes:
    """Genera reportes en Excel con múltiples hojas"""
    
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
    
    def generar_archivos_salida(self, df_consolidado: pl.DataFrame, resultados_procesamiento: List[Dict],
                                info_archivos_descartados: List[Dict], directorio_salida: str, nombre_base: str) -> Tuple[str, str]:
        """
        Genera 2 archivos Excel separados:
        1. DATOS: Solo la hoja de consolidado
        2. REPORTE: Múltiples hojas con errores y estadísticas
        
        Retorna: (ruta_datos, ruta_reporte)
        """
        
        # Timestamp para ambos archivos
        fecha_consolidado = datetime.now().strftime("%Y%m%d")
        fecha_datos = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        # Nombres de archivos
        nombre_datos = f"{nombre_base}_DATOS_{fecha_datos}.xlsx"
        nombre_reporte = f"{nombre_base}_REPORTE_{fecha_datos}.xlsx"
        
        ruta_datos = os.path.join(directorio_salida, nombre_datos)
        ruta_reporte = os.path.join(directorio_salida, nombre_reporte)
        
        self.gestor_logs.logger.info("=" * 70)
        self.gestor_logs.logger.info("📁 GENERANDO ARCHIVOS DE SALIDA")
        self.gestor_logs.logger.info("=" * 70)
        
        # 1. GENERAR ARCHIVO DE DATOS
        self.gestor_logs.logger.info(f"📊 Generando archivo de DATOS: {nombre_datos}")
        self._generar_archivo_datos(df_consolidado, ruta_datos)
        
        # 2. GENERAR ARCHIVO DE REPORTE
        self.gestor_logs.logger.info(f"📋 Generando archivo de REPORTE: {nombre_reporte}")
        self._generar_archivo_reporte(resultados_procesamiento, info_archivos_descartados, ruta_reporte)
        
        self.gestor_logs.logger.info("=" * 70)
        self.gestor_logs.logger.info("✅ ARCHIVOS GENERADOS EXITOSAMENTE")
        self.gestor_logs.logger.info("=" * 70)

        return ruta_datos, ruta_reporte

    def _aplicar_formato_numerico(self, writer, sheet_name: str, df: pd.DataFrame, formato_decimal, formato_entero):
        """Aplica formato numérico a columnas numéricas de una hoja Excel"""
        if sheet_name not in writer.sheets:
            return

        worksheet = writer.sheets[sheet_name]

        # Aplicar formato a columnas numéricas
        for idx, col in enumerate(df.columns):
            if df[col].dtype in ['float64', 'float32']:
                # Para columnas con decimales
                worksheet.set_column(idx, idx, None, formato_decimal)
            elif df[col].dtype in ['int64', 'int32']:
                # Para columnas enteras
                worksheet.set_column(idx, idx, None, formato_entero)

    def _generar_archivo_datos(self, df_consolidado: pl.DataFrame, ruta_archivo: str):
        """Genera archivo Excel con solo los datos consolidados"""
        try:
            self.gestor_logs.logger.info("Convirtiendo a pandas...")
            df_pandas = df_consolidado.to_pandas()

            # Eliminar columnas con nombres numéricos o 'Unnamed' (filtro de seguridad adicional)
            self.gestor_logs.logger.info("Eliminando columnas no deseadas...")
            columnas_antes_final = len(df_pandas.columns)
            columnas_a_mantener_final = []

            for col in df_pandas.columns:
                col_str = str(col)
                # Verificar si la columna es numérica (ej: 0, 0.1, 0.2) o empieza con 'Unnamed'
                if re.match(r'^\d+(\.\d+)?$', col_str) or col_str.startswith('Unnamed'):
                    self.gestor_logs.logger.warning(f"   ⚠️ Columna sin nombre eliminada del consolidado: '{col_str}'")
                    continue  # Saltar esta columna
                columnas_a_mantener_final.append(col)

            df_pandas = df_pandas[columnas_a_mantener_final]

            columnas_despues_final = len(df_pandas.columns)
            if columnas_antes_final > columnas_despues_final:
                self.gestor_logs.logger.info(f"   ✅ Columnas sin nombre eliminadas del consolidado: {columnas_antes_final - columnas_despues_final}")

            # Los NITs/cédulas se quedan como TEXTO de dígitos: como float64 no caben
            # los NITs de más de 15 cifras y el consolidado salía en notación
            # científica (8.078507933186771e+18) tanto en la columna como en las llaves.
            self.gestor_logs.logger.info("Normalizando NITs/cédulas como texto de dígitos...")
            for col in ConfiguracionConsolidacion.COLUMNAS_NIT_CEDULA:
                if col in df_pandas.columns:
                    df_pandas[col] = df_pandas[col].map(normalizar_identificacion_numerica)

            # ⭐ AGREGAR ESTE BLOQUE AQUÍ ⭐
            # Convertir columnas numéricas explícitamente a float
            self.gestor_logs.logger.info("Convirtiendo columnas numéricas a tipo numérico...")
            for col in ConfiguracionConsolidacion.COLUMNAS_NUMERICAS:
                if col in ConfiguracionConsolidacion.COLUMNAS_NIT_CEDULA:
                    continue  # ya quedaron como texto de dígitos
                if col in df_pandas.columns:
                    # DEBUG: Guardar valores antes de la conversión
                    valores_antes = df_pandas[col].copy()

                    # Convertir a numérico
                    df_pandas[col] = pd.to_numeric(df_pandas[col], errors='coerce')

                    # DEBUG: Detectar valores que se convirtieron a NaN
                    if col in ["BONIFICACIONES HIGIÉNICAS ($/LT)", "BONIFICACIONES VOLUNTARIAS ($/LT)"]:
                        # Contar valores convertidos a NaN
                        perdidos = valores_antes[df_pandas[col].isna() & valores_antes.notna()]

                        # Contar valores que son cero
                        ceros = (df_pandas[col] == 0).sum()

                        # Contar valores que tienen datos válidos (no cero, no NaN)
                        valores_validos = ((df_pandas[col] != 0) & df_pandas[col].notna()).sum()

                        self.gestor_logs.logger.info(f"📊 Columna '{col}':")
                        self.gestor_logs.logger.info(f"   - Valores válidos (no cero): {valores_validos}")
                        self.gestor_logs.logger.info(f"   - Valores iguales a cero: {ceros}")
                        self.gestor_logs.logger.info(f"   - Valores vacíos/NaN: {df_pandas[col].isna().sum()}")

                        if not perdidos.empty:
                            self.gestor_logs.logger.warning(f"   ⚠️  {len(perdidos)} valores no pudieron convertirse a numérico")
                            self.gestor_logs.logger.warning(f"   Ejemplos de valores perdidos: {perdidos.head(10).tolist()}")

            # Asegurar COMPROBANTE DE PAGO como texto sin decimales (preservar ceros iniciales)
            if 'COMPROBANTE DE PAGO' in df_pandas.columns:
                df_pandas['COMPROBANTE DE PAGO'] = (
                    df_pandas['COMPROBANTE DE PAGO']
                    .astype(str)
                    .str.replace(r'\.0$', '', regex=True)
                    .replace('nan', '')
                )

            # Crear columna "Identificacion Acopio"
            self.gestor_logs.logger.info("Creando columna 'Identificacion Acopio'...")

            # Verificar que todas las columnas necesarias existan
            columnas_requeridas = [
                'COMPROBANTE DE PAGO',
                'Extracted_NIT',
                'Extracted_divipola',
                'Extracted_usp_codigo',
                'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA',
                'Extracted_periodo_liquidacion_archivo',
                'NÚMERO TOTAL DE LITROS COMPRADOS'
            ]

            columnas_faltantes = [col for col in columnas_requeridas if col not in df_pandas.columns]
            if columnas_faltantes:
                self.gestor_logs.logger.warning(f"   ⚠️ Columnas faltantes para 'Identificacion Acopio': {columnas_faltantes}")

            # Crear el segundo segmento concatenando las tres columnas con '-'
            segundo_segmento = (
                df_pandas['Extracted_NIT'].fillna('').astype(str) + '-' +
                df_pandas['Extracted_divipola'].fillna('').astype(str) + '-' +
                df_pandas['Extracted_usp_codigo'].fillna('').astype(str)
            )

            # Crear la columna final concatenando todos los segmentos con '|'
            df_pandas['Identificacion Acopio'] = (
                df_pandas['COMPROBANTE DE PAGO'].apply(lambda x: 'nan' if (x == '' or x != x or x is None or str(x).strip() == '') else str(x)) + '|' +
                segundo_segmento + '|' +
                df_pandas['NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA'].map(normalizar_identificacion_numerica) + '|' +
                df_pandas['Extracted_periodo_liquidacion_archivo'].fillna('').astype(str) + '|' +
                df_pandas['NÚMERO TOTAL DE LITROS COMPRADOS'].fillna('').apply(lambda x: str(int(float(x))) if x != '' else '')
            )

            self.gestor_logs.logger.info("   ✅ Columna 'Identificacion Acopio' creada exitosamente")

            # Definir orden de columnas según la lista permitida completa.
            # Columnas extra provenientes de los archivos de entrada (no en la lista)
            # son descartadas automáticamente del archivo de salida.
            columnas_permitidas = ConfiguracionConsolidacion.COLUMNAS_CONSOLIDADO
            orden_final = [col for col in columnas_permitidas if col in df_pandas.columns]

            cols_descartadas = [col for col in df_pandas.columns if col not in columnas_permitidas]
            if cols_descartadas:
                self.gestor_logs.logger.info(
                    f"   ℹ️ Columnas extra descartadas del consolidado ({len(cols_descartadas)}): "
                    f"{', '.join(cols_descartadas)}"
                )

            # Reordenar el DataFrame
            df_pandas = df_pandas[orden_final]

            # Redondear columnas numéricas a máximo 4 decimales
            self.gestor_logs.logger.info("   • Redondeando valores numéricos a máximo 4 decimales...")
            for col in df_pandas.columns:
                if df_pandas[col].dtype in ['float64', 'float32']:
                    df_pandas[col] = df_pandas[col].round(4)

            self.gestor_logs.logger.info(f"   • Escribiendo Excel ({len(df_pandas):,} registros)...")

            with pd.ExcelWriter(ruta_archivo, engine='openpyxl') as writer:
                df_pandas.to_excel(writer, sheet_name="consolidado liquidacion", index=False)
                worksheet = writer.sheets["consolidado liquidacion"]
                
                # ✅ AQUÍ VA TU CÓDIGO DE FORMATO
                # Aplicar formato con coma decimal a columnas numéricas
                for idx, col_name in enumerate(df_pandas.columns, start=1):
                    if df_pandas[col_name].dtype in ['float64', 'float32']:
                        for row in range(2, len(df_pandas) + 2):
                            cell = worksheet.cell(row=row, column=idx)
                            valor = cell.value

                            # Si el valor es None o NaN, saltar
                            if valor is None or (isinstance(valor, float) and pd.isna(valor)):
                                continue

                            # Si el valor es un entero (sin decimales), formato sin decimales
                            if isinstance(valor, (int, float)) and valor == int(valor):
                                cell.number_format = '0;-0;0'  # Entero sin coma (muestra 0 cuando es cero)
                            else:
                                cell.number_format = '0.####'  # Decimal con hasta 2 decimales

                    elif df_pandas[col_name].dtype in ['int64', 'int32']:
                        for row in range(2, len(df_pandas) + 2):
                            cell = worksheet.cell(row=row, column=idx)
                            cell.number_format = '0;-0;0'  # Enteros sin decimales (muestra 0 cuando es cero)
            
            self.gestor_logs.logger.info(f"Archivo DATOS generado: {os.path.basename(ruta_archivo)}")


            self.gestor_logs.logger.info(f"✅ Archivo DATOS generado: {os.path.basename(ruta_archivo)}")

        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_GENERAR_DATOS",
                ruta_archivo,
                f"Error: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            raise
    
    def _generar_archivo_reporte(self, resultados: List[Dict], info_archivos_descartados: List[Dict], ruta_archivo: str):
        """Genera archivo Excel con reporte completo de errores y estadísticas"""
        try:
            # 1. CREAR HOJA RESUMEN
            self.gestor_logs.logger.info("   • Creando hoja RESUMEN...")
            resumen_archivos = []
            
            for r in resultados:
                registros_leidos = r.get('registros_leidos', 0)
                registros_validos = r.get('registros_validos', 0)
                filas_eliminadas = r.get('filas_eliminadas', 0)
                
                # Calcular porcentaje de error
                if registros_leidos > 0:
                    porcentaje_error = round((filas_eliminadas / registros_leidos) * 100, 2)
                else:
                    porcentaje_error = 0.0
                
                resumen_archivos.append({
                    'Archivo': r['filename'],
                    'Procesado': 'Sí' if r['procesado'] else 'No',
                    'Reporte sin compras': 'Sí' if r.get('es_reporte_sin_compras') else 'No',
                    'Registros Leídos': registros_leidos,
                    'Registros Válidos': registros_validos,
                    'Filas Eliminadas': filas_eliminadas,
                    'Advertencias': r.get('advertencias', 0),
                    'Errores Conversión': len(r.get('errores_conversion_numerica', [])),
                    'Errores Fechas': len(r.get('errores_fechas', [])),
                    'Errores Validación': len(r.get('errores_validacion', [])),
                    'Errores Dept/Mun': r.get('errores_dept_mun', 0),
                    'Errores Tipo Proveedor': r.get('errores_tipo_proveedor', 0),
                    'Errores Tipo Planta': r.get('errores_tipo_planta', 0),
                    'Errores NIT Comprador': r.get('errores_nit_comprador', 0),
                    'Porcentaje Error (%)': porcentaje_error
                })
            
            df_resumen = pd.DataFrame(resumen_archivos)
            
            # 2. PREPARAR OTRAS HOJAS
            self.gestor_logs.logger.info("   • Preparando hojas de errores...")
            
            # Consolidar errores de fechas de todos los archivos
            todos_errores_fechas = []
            for r in resultados:
                todos_errores_fechas.extend(r.get('errores_fechas', []))
            
            # Consolidar errores numéricos
            todos_errores_numericos = []
            for r in resultados:
                todos_errores_numericos.extend(r.get('errores_conversion_numerica', []))
            
            # Consolidar errores de validación
            todos_errores_validacion = []
            for r in resultados:
                todos_errores_validacion.extend(r.get('errores_validacion', []))
            
            # Crear DataFrames
            df_errores_fechas = pd.DataFrame(todos_errores_fechas) if todos_errores_fechas else pd.DataFrame()
            df_errores_numericos = pd.DataFrame(todos_errores_numericos) if todos_errores_numericos else pd.DataFrame()
            df_errores_validacion = pd.DataFrame(todos_errores_validacion) if todos_errores_validacion else pd.DataFrame()
            
            # Errores dept/mun
            df_errores_dept_mun = pd.DataFrame(self.gestor_logs.errores_dept_mun) if self.gestor_logs.errores_dept_mun else pd.DataFrame()
            
            # Errores tipo proveedor
            df_errores_tipo_prov = pd.DataFrame(self.gestor_logs.errores_tipo_proveedor) if self.gestor_logs.errores_tipo_proveedor else pd.DataFrame()

            # Filas eliminadas
            df_filas_eliminadas = pd.DataFrame(self.gestor_logs.filas_eliminadas) if self.gestor_logs.filas_eliminadas else pd.DataFrame()
            
            # Relaciones de archivos (originales/corregidos)
            df_relaciones_archivos = pd.DataFrame(info_archivos_descartados) if info_archivos_descartados else pd.DataFrame()
            
            # Advertencias
            df_advertencias = pd.DataFrame(self.gestor_logs.advertencias) if self.gestor_logs.advertencias else pd.DataFrame()
            
            # Estadísticas
            df_estadisticas = pd.DataFrame([self.gestor_logs.estadisticas])
            
            # 3. ESCRIBIR EXCEL CON TODAS LAS HOJAS
            self.gestor_logs.logger.info("   • Escribiendo Excel con múltiples hojas...")

            with pd.ExcelWriter(ruta_archivo, engine='xlsxwriter') as writer:
                workbook = writer.book

                # Crear formatos numéricos con coma decimal (formato español) y punto separador de miles
                # Formato para decimales variables: máximo 4 decimales, muestra solo los necesarios
                # Ejemplo: 1.234,5678 (con miles), 123,45 (sin miles), 1.234 (entero con miles)
                formato_decimal = workbook.add_format({'num_format': '0.0###'})
                # Formato para enteros con separador de miles
                formato_entero = workbook.add_format({'num_format': '0'})

                # Hoja 1: RESUMEN
                df_resumen.to_excel(writer, sheet_name="RESUMEN", index=False)
                self._aplicar_formato_numerico(writer, "RESUMEN", df_resumen, formato_decimal, formato_entero)
                self.gestor_logs.logger.info(f"     ✓ Hoja RESUMEN: {len(df_resumen)} archivos")

                # Hoja 2: ERRORES FECHAS (NUEVA)
                if not df_errores_fechas.empty:
                    df_errores_fechas.to_excel(writer, sheet_name="ERRORES FECHAS", index=False)
                    self._aplicar_formato_numerico(writer, "ERRORES FECHAS", df_errores_fechas, formato_decimal, formato_entero)
                    self.gestor_logs.logger.info(f"     ✓ Hoja ERRORES FECHAS: {len(df_errores_fechas)} registros")

                # Hoja 3: ERRORES CONVERSION NUMERICA
                if not df_errores_numericos.empty:
                    df_errores_numericos.to_excel(writer, sheet_name="ERRORES CONVERSION NUMERICA", index=False)
                    self._aplicar_formato_numerico(writer, "ERRORES CONVERSION NUMERICA", df_errores_numericos, formato_decimal, formato_entero)
                    self.gestor_logs.logger.info(f"     ✓ Hoja ERRORES CONVERSION NUMERICA: {len(df_errores_numericos)} registros")

                # Hoja 4: ERRORES VALIDACION
                if not df_errores_validacion.empty:
                    df_errores_validacion.to_excel(writer, sheet_name="ERRORES VALIDACION", index=False)
                    self._aplicar_formato_numerico(writer, "ERRORES VALIDACION", df_errores_validacion, formato_decimal, formato_entero)
                    self.gestor_logs.logger.info(f"     ✓ Hoja ERRORES VALIDACION: {len(df_errores_validacion)} registros")

                # Hoja 5: error departamento-municipio
                if not df_errores_dept_mun.empty:
                    df_errores_dept_mun.to_excel(writer, sheet_name="error departamento-municipio", index=False)
                    self._aplicar_formato_numerico(writer, "error departamento-municipio", df_errores_dept_mun, formato_decimal, formato_entero)
                    self.gestor_logs.logger.info(f"     ✓ Hoja error departamento-municipio: {len(df_errores_dept_mun)} registros")

                # Hoja 6: error tipo de proveedor
                if not df_errores_tipo_prov.empty:
                    df_errores_tipo_prov.to_excel(writer, sheet_name="error tipo de proveedor", index=False)
                    self._aplicar_formato_numerico(writer, "error tipo de proveedor", df_errores_tipo_prov, formato_decimal, formato_entero)
                    self.gestor_logs.logger.info(f"     ✓ Hoja error tipo de proveedor: {len(df_errores_tipo_prov)} registros")

                # Hoja 7: filas eliminadas
                if not df_filas_eliminadas.empty:
                    df_filas_eliminadas.to_excel(writer, sheet_name="filas eliminadas", index=False)
                    self._aplicar_formato_numerico(writer, "filas eliminadas", df_filas_eliminadas, formato_decimal, formato_entero)
                    self.gestor_logs.logger.info(f"     ✓ Hoja filas eliminadas: {len(df_filas_eliminadas)} registros")

                # Hoja 9: relaciones archivos (originales/corregidos)
                if not df_relaciones_archivos.empty:
                    df_relaciones_archivos.to_excel(writer, sheet_name="relaciones archivos", index=False)
                    self._aplicar_formato_numerico(writer, "relaciones archivos", df_relaciones_archivos, formato_decimal, formato_entero)
                    self.gestor_logs.logger.info(f"     ✓ Hoja relaciones archivos: {len(df_relaciones_archivos)} registros")

                # Hoja 10: advertencias
                if not df_advertencias.empty:
                    df_advertencias.to_excel(writer, sheet_name="advertencias", index=False)
                    self._aplicar_formato_numerico(writer, "advertencias", df_advertencias, formato_decimal, formato_entero)
                    self.gestor_logs.logger.info(f"     ✓ Hoja advertencias: {len(df_advertencias)} registros")

                # Hoja 11: estadisticas
                df_estadisticas.to_excel(writer, sheet_name="estadisticas", index=False)
                self._aplicar_formato_numerico(writer, "estadisticas", df_estadisticas, formato_decimal, formato_entero)
                self.gestor_logs.logger.info("     ✓ Hoja estadisticas creada")
            
            self.gestor_logs.logger.info(f"✅ Archivo REPORTE generado: {os.path.basename(ruta_archivo)}")
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_GENERAR_REPORTE",
                ruta_archivo,
                f"Error: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            raise


# ============================================================================
# GESTOR DE ARCHIVOS
# ============================================================================
class GestorArchivos:
    """Gestiona búsqueda y filtrado de archivos Excel"""
    
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
    
    def obtener_archivos_excel(self, directorio: str) -> Tuple[List[str], List[Dict], Dict[str, str]]:
        """Obtiene archivos Excel del directorio y analiza relaciones entre originales/corregidos"""
        patron = os.path.join(directorio, "*.xlsx")
        archivos_encontrados = glob.glob(patron)

        # Filtrar archivos ocultos y temporales
        archivos_validos = [
            f for f in archivos_encontrados
            if not os.path.basename(f).startswith(('~', '.'))
        ]

        self.gestor_logs.logger.info(f"📂 Encontrados {len(archivos_validos)} archivos Excel en {directorio}")

        # Aplicar filtro de archivos corregidos (ahora retorna también el mapa de relaciones)
        archivos_finales, info_relaciones, mapa_relaciones = self._filtrar_archivos_corregidos(archivos_validos)

        self.gestor_logs.logger.info(
            f"📊 Archivos a procesar: {len(archivos_finales)} "
            f"(relaciones detectadas: {len(info_relaciones)})"
        )

        return archivos_finales, info_relaciones, mapa_relaciones
    
    def _filtrar_archivos_corregidos(self, archivos: List[str]) -> Tuple[List[str], List[Dict], Dict[str, str]]:
        """
        Retorna todos los archivos para procesar sin pre-clasificar.
        La detección de duplicados se realiza en post-consolidación usando
        las columnas END - Fecha y END - Hora.
        """
        return archivos.copy(), [], {}
    
    def _extraer_nombre_base(self, nombre_archivo: str) -> str:
        """
        Extrae el nombre base del archivo hasta la fecha final.
        Maneja separadores flexibles (- o _) después de la fecha final.
        """
        # Patrón: NIT-DIVIPOLA-CODUSP-TIPO-FECHAINICIO-FECHAFINAL
        # La tercera parte usa [^-]* para tolerar caracteres especiales (ej: 00011¿)
        # igual que _agregar_columnas_extract
        patron = r'^(\d+)-(\d+)-(\d+[^-]*)-([A-Z]+)-(\d{4}-\d{2}-\d{2})-(\d{4}-\d{2}-\d{2})'
        match = re.match(patron, nombre_archivo)

        if match:
            return match.group(0)

        # Fallback 1: Buscar hasta antes de "CORREGIDO" (todas las variaciones)
        # Búsqueda case-insensitive
        nombre_upper = nombre_archivo.upper()
        variaciones = ['CORREGIDO', 'CORRECCION', 'CORRECION', 'CORECCIÓN', 'CORRECCIÓN', 'CORRECIÓN']

        for variacion in variaciones:
            if variacion in nombre_upper:
                pos = nombre_upper.index(variacion)
                # Remover CORRECCION y todo lo que viene antes (timestamps, separadores, etc.)
                nombre_base = nombre_archivo[:pos].rstrip(' -_')
                # Si termina con un timestamp, removerlo también
                nombre_base = re.sub(r'[-_]\d{1,2}_\d{1,2}_\d{1,2}$', '', nombre_base)
                return nombre_base

        # Fallback 2: Si no tiene CORRECCION, remover el timestamp final
        patron_sin_correccion = r'^(.+?)[-_]\d{1,2}_\d{1,2}_\d{1,2}\.xlsx$'
        match_sin_corr = re.match(patron_sin_correccion, nombre_archivo)

        if match_sin_corr:
            return match_sin_corr.group(1)

        return nombre_archivo
    


# ============================================================================
# VENTANA DE PROGRESO
# ============================================================================
class VentanaProgreso:
    """Ventana de progreso con estadísticas en tiempo real"""
    
    def __init__(self, total_archivos: int):
        self.window = tk.Toplevel()
        self.window.title("🔄 Consolidación de Liquidación V10.1")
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
            text="Consolidando Datos de Liquidación V10.1",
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
                self.window.quit()
                self.window.destroy()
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
# ORQUESTADOR PRINCIPAL
# ============================================================================
class OrquestadorPrincipal:
    """Coordina todo el proceso de consolidación"""
    
    def __init__(self):
        self.gestor_logs = None
        self.configuraciones = None
        self.procesador = None
        self.consolidador = None
        self.generador_reportes = None
        self.gestor_archivos = None
        self.interfaz = None
    
    def ejecutar(self):
        """Ejecuta el proceso completo de consolidación"""
        root = tk.Tk()
        root.withdraw()
        
        try:
            # 1. Seleccionar carpeta de archivos de liquidación
            carpeta_entrada = filedialog.askdirectory(
                title="Seleccione la carpeta con los archivos Excel de liquidación"
            )

            if not carpeta_entrada:
                messagebox.showinfo("Cancelado", "No se seleccionó carpeta de entrada")
                return

            # 2. Seleccionar dónde guardar el consolidado (estilo laboratorio)
            carpeta_padre = os.path.basename(os.path.dirname(carpeta_entrada))
            nombre_sugerido = f"CONSOLIDADO_LIQUIDACION_{carpeta_padre}.xlsx"
            
            archivo_salida = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                initialfile=nombre_sugerido,
                filetypes=[("Excel files", "*.xlsx")],
                title="Guardar consolidado como"
            )

            if not archivo_salida:
                messagebox.showinfo("Cancelado", "No se seleccionó archivo de salida")
                return

            # Extraer directorio y nombre base
            directorio_salida = os.path.dirname(archivo_salida)
            nombre_base_completo = os.path.basename(archivo_salida)
            nombre_base = os.path.splitext(nombre_base_completo)[0]

            # 3. Carpeta de configuración: buscar en el directorio del script
            script_dir = os.path.dirname(os.path.abspath(__file__))
            config_dir = os.path.join(script_dir, "config")
            archivo_registro_historico = os.path.join(config_dir, "REGISTRO HISTORICO DE REPORTES.xlsm")

            # 4. Inicializar gestor de logs (se guardará en el mismo directorio de salida)
            self.gestor_logs = GestorLogs(carpeta_entrada, directorio_salida)
            self.gestor_logs.logger.info("="*80)
            self.gestor_logs.logger.info("INICIANDO SISTEMA DE CONSOLIDACIÓN DE LIQUIDACIÓN")
            self.gestor_logs.logger.info("="*80)
            self.gestor_logs.logger.info(f"📂 Carpeta configuración: {config_dir}")
            self.gestor_logs.logger.info(f"📂 Carpeta entrada: {carpeta_entrada}")
            self.gestor_logs.logger.info(f"📂 Carpeta salida: {directorio_salida}")
            self.gestor_logs.logger.info(f"📄 Nombre base: {nombre_base}")

            # 5. Cargar configuraciones
            self.gestor_logs.logger.info("\n📋 Cargando configuraciones...")

            self.configuraciones = CargadorConfiguraciones(config_dir, self.gestor_logs)
            
            # Verificar archivos de config
            config_ok, mensajes = self.configuraciones.verificar_archivos_config()
            
            if not config_ok:
                mensaje_error = "\n".join(mensajes)
                self.gestor_logs.logger.error(f"❌ ERROR: Archivos de configuración faltantes:\n{mensaje_error}")
                messagebox.showerror(
                    "Error de Configuración",
                    f"Faltan archivos de configuración en carpeta 'config/':\n\n{mensaje_error}"
                )
                return
            
            # Cargar todos los archivos de configuración
            if not self.configuraciones.cargar_columnas_obligatorias():
                messagebox.showerror("Error", "No se pudieron cargar columnas obligatorias")
                return
            
            if not self.configuraciones.cargar_validaciones_rangos():
                messagebox.showerror("Error", "No se pudieron cargar validaciones de rangos")
                return
            
            if not self.configuraciones.cargar_normalizacion_dept_mun():
                messagebox.showerror("Error", "No se pudo cargar normalización Dept/Mun")
                return

            # Hoja DIVIPOLA (opcional): fallback de ubicación por planta
            self.configuraciones.cargar_divipola()

            if not self.configuraciones.cargar_normalizacion_tipo_proveedor():
                messagebox.showerror("Error", "No se pudo cargar normalización Tipo Proveedor")
                return
            
            if not self.configuraciones.cargar_normalizacion_tipo_planta():
                messagebox.showerror("Error", "No se pudo cargar normalización Tipo Planta")
                return
            
            self.gestor_logs.logger.info("✅ Todas las configuraciones cargadas correctamente")
            
            # 6. Inicializar componentes
            self.procesador = ProcesadorArchivos(self.configuraciones, self.gestor_logs)
            self.consolidador = Consolidador(self.procesador, self.gestor_logs)
            self.generador_reportes = GeneradorReportes(self.gestor_logs)
            self.gestor_archivos = GestorArchivos(self.gestor_logs)
            
            # 7. Obtener archivos Excel
            self.gestor_logs.logger.info("\n📂 Buscando archivos Excel...")

            archivos, info_relaciones, mapa_relaciones = self.gestor_archivos.obtener_archivos_excel(carpeta_entrada)

            if not archivos:
                messagebox.showwarning(
                    "Sin archivos",
                    "No se encontraron archivos Excel (.xlsx) en la carpeta seleccionada"
                )
                return

            self.gestor_logs.estadisticas['archivos_totales'] = len(archivos)
            self.gestor_logs.estadisticas['archivos_con_relaciones'] = len(info_relaciones)
            
            # 8. Procesar archivos con ventana de progreso
            self.gestor_logs.logger.info(f"\n⚙️ Procesando {len(archivos)} archivos...")
            
            ventana_progreso = VentanaProgreso(len(archivos))
            
            # Variable para capturar excepciones del thread
            error_en_thread = {'error': None}
            
            # Procesar en thread
            def worker():
                try:
                    self._procesar_archivos(
                        archivos,
                        info_relaciones,
                        mapa_relaciones,
                        directorio_salida,
                        nombre_base,
                        ventana_progreso,
                        archivo_registro_historico
                    )
                except Exception as e:
                    self.gestor_logs.logger.error(f"Error en worker: {str(e)}")
                    error_en_thread['error'] = str(e)
                    ventana_progreso.mark_cancelled()
            
            thread = threading.Thread(target=worker, daemon=False)
            thread.start()
            
            ventana_progreso.window.mainloop()
        
            # Esperar a que el thread termine
            thread.join(timeout=5.0)
            
            # Si hay error, mostrarlo
            if error_en_thread['error']:
                messagebox.showerror(
                    "Error en Procesamiento",
                    f"Ocurrió un error:\n{error_en_thread['error']}"
                )
            
        except Exception as e:
            mensaje_error = f"Error crítico en el proceso:\n\n{str(e)}\n\nRevise el archivo de log para más detalles."
            
            if self.gestor_logs:
                self.gestor_logs.registrar_evento(
                    "ERROR_CRITICO",
                    "SISTEMA",
                    f"Error crítico: {str(e)}",
                    "ERROR",
                    traceback.format_exc()
                )
            
            messagebox.showerror("Error Crítico", mensaje_error)
            
            if self.gestor_logs:
                self.gestor_logs.logger.error("\n" + "="*80)
                self.gestor_logs.logger.error("PROCESO FINALIZADO CON ERRORES")
                self.gestor_logs.logger.error("="*80)
        
        finally:
            try:
                root.destroy()
            except:
                pass
    
    def _procesar_archivos(self, archivos: List[str], info_relaciones: List[Dict],
                          mapa_relaciones: Dict[str, str], directorio_salida: str,
                          nombre_base: str, ventana: VentanaProgreso,
                          archivo_registro_historico: str = None):
        """Procesa todos los archivos"""

        resultados_procesamiento = []

        for idx, archivo in enumerate(archivos, 1):
            if ventana.is_cancelled():
                self.gestor_logs.logger.warning("Proceso cancelado por usuario")
                ventana.mark_cancelled()
                return

            filename = os.path.basename(archivo)

            # Obtener tipo de relación del archivo (si existe)
            tipo_relacion = mapa_relaciones.get(filename, "")

            # Procesar archivo con información de relación
            resultado = self.procesador.procesar_archivo(archivo, tipo_relacion)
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
        
        # Verificar si hay resultados exitosos
        resultados_exitosos = [r for r in resultados_procesamiento if r['procesado']]
        
        if not resultados_exitosos:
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
        self.gestor_logs.logger.info(f"Consolidando {len(resultados_exitosos)} DataFrames...")
        
        df_consolidado = self.consolidador.consolidar_dataframes(resultados_exitosos)

        self.gestor_logs.estadisticas['registros_consolidados'] = len(df_consolidado)

        # Enriquecer con columnas del REGISTRO HISTORICO DE REPORTES
        if archivo_registro_historico:
            df_consolidado = self._agregar_columnas_registro_historico(
                df_consolidado, archivo_registro_historico
            )

        # Determinar columna 'duplicado' usando END - Fecha y END - Hora
        df_consolidado, info_relaciones = self._determinar_columna_duplicado(df_consolidado)

        # Finalizar
        self.gestor_logs.finalizar_procesamiento()
        
        # Generar salidas (DATOS y REPORTE separados)
        self.gestor_logs.logger.info("=" * 70)
        self.gestor_logs.logger.info("GENERANDO ARCHIVOS DE SALIDA")
        self.gestor_logs.logger.info("=" * 70)
        
        ruta_datos, ruta_reporte = self.generador_reportes.generar_archivos_salida(
            df_consolidado,
            resultados_procesamiento,
            info_relaciones,
            directorio_salida,
            nombre_base
        )
        
        self.gestor_logs.logger.info("=" * 70)
        self.gestor_logs.logger.info("✅ TODOS LOS ARCHIVOS GENERADOS EXITOSAMENTE")
        self.gestor_logs.logger.info("=" * 70)
        
        ventana.mark_complete()
        
        # Mensaje final
        self._mostrar_resumen_final(ruta_datos, ruta_reporte)

    def _determinar_columna_duplicado(self, df_consolidado: pl.DataFrame) -> Tuple[pl.DataFrame, List[Dict]]:
        """
        Determina la columna 'duplicado' comparando END - Fecha y END - Hora
        entre archivos que comparten la misma clave base:
        NIT-DIVIPOLA-CODUSP-LIQUID-YYYY-MM-DD-YYYY-MM-DD

        Valores asignados por archivo:
        - "Versión más reciente" : archivo con el END más reciente del grupo
        - "Versión antigua"      : archivos con END anterior al más reciente
        - "sin información"      : archivos sin datos válidos en END - Fecha/Hora
        - ""                     : archivo único en su grupo (sin duplicados)
        """
        self.gestor_logs.logger.info("\n📋 Determinando columna 'duplicado' por END - Fecha/Hora...")

        df_pd = df_consolidado.to_pandas()

        # Extraer clave base de cada Source.Name para agrupar archivos del mismo periodo/planta
        df_pd['_base_key'] = df_pd['Source.Name'].astype(str).apply(
            lambda x: self.gestor_archivos._extraer_nombre_base(os.path.basename(x.strip()))
        )

        # Parsear END - Fecha + END - Hora como datetime combinado
        def parse_end_dt(fecha_str, hora_str):
            try:
                fecha = str(fecha_str).strip() if pd.notna(fecha_str) else ""
                hora = str(hora_str).strip() if pd.notna(hora_str) else ""
                if not fecha or not hora or fecha == "nan" or hora == "nan":
                    return pd.NaT
                # END - Fecha: "2026-03-13 00:00:00" → tomar solo la parte de fecha
                fecha_clean = fecha.split(' ')[0]
                # Combinar con END - Hora: "16:27:41.196000"
                return pd.to_datetime(f"{fecha_clean} {hora}", errors='coerce')
            except Exception:
                return pd.NaT

        df_pd['_end_dt'] = df_pd.apply(
            lambda row: parse_end_dt(row.get('END - Fecha'), row.get('END - Hora')), axis=1
        )

        # Por archivo: tomar el primer valor END (todos los registros del mismo archivo tienen el mismo END)
        end_por_archivo = (
            df_pd.groupby('Source.Name', sort=False)['_end_dt']
            .first()
            .rename('_end_dt_archivo')
        )
        df_pd = df_pd.join(end_por_archivo, on='Source.Name')

        # Para cada grupo de archivos con la misma clave base, clasificar cuál es el más reciente
        mapa_duplicado = {}
        info_relaciones = []

        archivos_unicos = (
            df_pd[['Source.Name', '_base_key', '_end_dt_archivo']]
            .drop_duplicates(subset='Source.Name')
        )

        for base_key, grupo in archivos_unicos.groupby('_base_key', sort=False):
            if len(grupo) == 1:
                # Archivo único en su grupo: no hay duplicados, dejar vacío
                continue

            con_end = grupo[grupo['_end_dt_archivo'].notna()]
            sin_end = grupo[grupo['_end_dt_archivo'].isna()]

            # Archivos sin información END
            for _, row in sin_end.iterrows():
                mapa_duplicado[row['Source.Name']] = "sin información"

            if not con_end.empty:
                # El archivo con el END más reciente es la versión que se conserva
                idx_max = con_end['_end_dt_archivo'].idxmax()
                archivo_reciente = con_end.loc[idx_max, 'Source.Name']

                for _, row in con_end.iterrows():
                    if row['Source.Name'] == archivo_reciente:
                        mapa_duplicado[row['Source.Name']] = "Versión más reciente"
                    else:
                        mapa_duplicado[row['Source.Name']] = "Versión antigua"

                archivos_viejos = [
                    r['Source.Name'] for _, r in con_end.iterrows()
                    if r['Source.Name'] != archivo_reciente
                ]
                archivos_sin_info = [r['Source.Name'] for _, r in sin_end.iterrows()]

                info_relaciones.append({
                    'Nombre_Base': base_key,
                    'Archivos_Versión_Antigua': ', '.join(archivos_viejos) if archivos_viejos else '',
                    'Archivos_Sin_Información': ', '.join(archivos_sin_info) if archivos_sin_info else '',
                    'Archivo_Versión_Más_Reciente': archivo_reciente,
                    'Total_Archivos': len(grupo),
                    'Observacion': f'{len(archivos_viejos)} versión(es) antigua(s) + 1 versión más reciente'
                })

                self.gestor_logs.logger.info(
                    f"   📋 Grupo '{base_key}': "
                    f"{len(archivos_viejos)} antigua(s), 1 más reciente ({os.path.basename(archivo_reciente)})"
                )

        # Aplicar clasificación a la columna duplicado
        df_pd['duplicado'] = df_pd['Source.Name'].map(mapa_duplicado).fillna('')

        # Limpiar columnas temporales
        df_pd = df_pd.drop(columns=['_base_key', '_end_dt', '_end_dt_archivo'])

        num_recientes = sum(1 for v in mapa_duplicado.values() if v == "Versión más reciente")
        num_antiguas = sum(1 for v in mapa_duplicado.values() if v == "Versión antigua")
        num_sin_info = sum(1 for v in mapa_duplicado.values() if v == "sin información")
        self.gestor_logs.logger.info(
            f"   ✅ Columna 'duplicado' actualizada: "
            f"{num_recientes} más reciente(s), {num_antiguas} antigua(s), {num_sin_info} sin información"
        )

        return pl.from_pandas(df_pd), info_relaciones

    def _agregar_columnas_registro_historico(self, df_consolidado: pl.DataFrame, archivo_registro_historico: str) -> pl.DataFrame:
        """
        Lee el archivo REGISTRO HISTORICO DE REPORTES y enriquece el consolidado
        con las columnas CIERRE DE REPORTES y PERIODO REPORTE.
        Clave de cruce: Source.Name == 'Archivo de liqidación de leche cruda' (typo original).
        Las columnas siempre se agregan; sin coincidencia quedan vacías.
        """
        HOJA = "REGISTRO HISTORICO DE REPORTES"
        COL_ARCHIVO = "Archivo de liqidación de leche cruda"  # typo original en el archivo fuente
        COLS_TRAER = ["CIERRE DE REPORTES", "PERIODO REPORTE", "END - Fecha", "END - Hora"]

        self.gestor_logs.logger.info(f"\n📋 Enriqueciendo con REGISTRO HISTORICO DE REPORTES...")

        def clave_archivo(valor) -> str:
            if valor is None or pd.isna(valor):
                return ""
            nombre = str(valor).strip().replace("\\", "/").rsplit("/", 1)[-1]
            return nombre.casefold()

        # Construir diccionarios de lookup: {nombre_archivo_normalizado → valor}
        mapa_cierre = {}
        mapa_periodo = {}
        mapa_end_fecha = {}
        mapa_end_hora = {}

        try:
            if not os.path.isfile(archivo_registro_historico):
                self.gestor_logs.logger.error(f"❌ Archivo no encontrado: {archivo_registro_historico}")
            else:
                df_hist = pd.read_excel(
                    archivo_registro_historico,
                    sheet_name=HOJA,
                    dtype=str,
                    engine="openpyxl"
                )
                self.gestor_logs.logger.info(f"   📊 Filas en registro histórico: {len(df_hist)}")

                cols_faltantes = [c for c in [COL_ARCHIVO] + COLS_TRAER if c not in df_hist.columns]
                if cols_faltantes:
                    self.gestor_logs.logger.warning(f"⚠️ Columnas no encontradas: {cols_faltantes}")
                else:
                    # El mismo nombre puede aparecer varias veces en Kobo. Se
                    # conserva el registro más reciente, igual que el depurador
                    # y la vista v_kobo_liquidacion_vigente de PostgreSQL.
                    df_hist = df_hist.copy()
                    df_hist["_clave_archivo"] = df_hist[COL_ARCHIVO].map(clave_archivo)
                    df_hist["_orden_historico"] = range(len(df_hist))
                    df_hist["_end_at"] = pd.to_datetime(
                        df_hist["END - Fecha"].fillna("").astype(str).str.strip()
                        + " "
                        + df_hist["END - Hora"].fillna("").astype(str).str.strip(),
                        errors="coerce",
                    )
                    df_hist = df_hist.loc[df_hist["_clave_archivo"] != ""]
                    df_hist = df_hist.sort_values(
                        ["_clave_archivo", "_end_at", "_orden_historico"],
                        kind="stable",
                        na_position="first",
                    ).drop_duplicates("_clave_archivo", keep="last")

                    for _, row in df_hist.iterrows():
                        clave = row["_clave_archivo"]
                        mapa_cierre[clave] = str(row["CIERRE DE REPORTES"]).strip() if pd.notna(row["CIERRE DE REPORTES"]) else ""
                        mapa_periodo[clave] = str(row["PERIODO REPORTE"]).strip() if pd.notna(row["PERIODO REPORTE"]) else ""
                        mapa_end_fecha[clave] = str(row["END - Fecha"]).strip() if pd.notna(row["END - Fecha"]) else ""
                        mapa_end_hora[clave] = str(row["END - Hora"]).strip() if pd.notna(row["END - Hora"]) else ""

                    self.gestor_logs.logger.info(f"   🔑 Entradas válidas en registro: {len(mapa_cierre)}")
                    muestra = list(mapa_cierre.keys())[:3]
                    self.gestor_logs.logger.info(f"   🔑 Muestra claves registro: {muestra}")

        except Exception as e:
            self.gestor_logs.logger.error(
                f"❌ Error leyendo REGISTRO HISTORICO: {str(e)}\n{traceback.format_exc()}"
            )

        # Aplicar el mapeo via pandas (método más robusto, siempre se ejecuta)
        try:
            df_pd = df_consolidado.to_pandas()

            muestra_src = df_pd["Source.Name"].dropna().head(3).tolist()
            self.gestor_logs.logger.info(f"   🔑 Muestra Source.Name consolidado: {muestra_src}")
            claves_source = df_pd["Source.Name"].map(clave_archivo)

            df_pd["CIERRE DE REPORTES"] = (
                claves_source.map(mapa_cierre)
            )
            df_pd["PERIODO REPORTE"] = (
                claves_source.map(mapa_periodo)
            )
            df_pd["END - Fecha"] = (
                claves_source.map(mapa_end_fecha)
            )
            df_pd["END - Hora"] = (
                claves_source.map(mapa_end_hora)
            )

            coincidencias = df_pd["CIERRE DE REPORTES"].notna().sum()
            self.gestor_logs.logger.info(
                f"   ✅ Coincidencias encontradas: {coincidencias} de {len(df_pd)}"
            )

            df_consolidado = pl.from_pandas(df_pd)

        except Exception as e:
            self.gestor_logs.logger.error(
                f"❌ Error aplicando mapeo de registro histórico: {str(e)}\n{traceback.format_exc()}"
            )
            # Agregar columnas vacías para que siempre existan en la salida
            if "CIERRE DE REPORTES" not in df_consolidado.columns:
                df_consolidado = df_consolidado.with_columns(pl.lit(None).cast(pl.Utf8).alias("CIERRE DE REPORTES"))
            if "PERIODO REPORTE" not in df_consolidado.columns:
                df_consolidado = df_consolidado.with_columns(pl.lit(None).cast(pl.Utf8).alias("PERIODO REPORTE"))
            if "END - Fecha" not in df_consolidado.columns:
                df_consolidado = df_consolidado.with_columns(pl.lit(None).cast(pl.Utf8).alias("END - Fecha"))
            if "END - Hora" not in df_consolidado.columns:
                df_consolidado = df_consolidado.with_columns(pl.lit(None).cast(pl.Utf8).alias("END - Hora"))

        return df_consolidado

    def _mostrar_resumen_final(self, ruta_datos: str, ruta_reporte: str):
        """Muestra resumen final"""
        
        stats = self.gestor_logs.estadisticas
        
        mensaje = f"""✅ CONSOLIDACIÓN COMPLETADA

📊 ESTADÍSTICAS:
  • Archivos procesados: {stats['archivos_procesados']}/{stats['archivos_totales']}
  • Reportes sin compras: {stats['archivos_sin_compras']}
  • Archivos descartados: {stats['archivos_descartados']}
  • Registros consolidados: {stats['registros_consolidados']:,}
  • Duplicados eliminados: {stats['duplicados_eliminados']:,}

🗑️ FILAS ELIMINADAS:
  • Por columnas críticas vacías: {stats['filas_eliminadas_criticas']}
  • Por fechas inválidas: {stats['filas_eliminadas_fechas']}
  • Por valores no numéricos: {stats['filas_eliminadas_numericas']}

✅ NORMALIZACIONES:
  • Departamento/Municipio: {stats['normalizaciones_departamento']}
  • Tipo de Proveedor: {stats['normalizaciones_tipo_proveedor']}
  • NIT proveedor completado: {stats['nit_proveedor_completados']}
  • Coincidencias agente/proveedor: {stats['coincidencias_agente_proveedor']}

⚠️ ERRORES DE NORMALIZACIÓN:
  • Dept/Mun sin normalizar: {stats['errores_normalizacion_dept_mun']}
  • Tipo Proveedor sin normalizar: {stats['errores_normalizacion_tipo_proveedor']}
  • NITs no encontrados: {stats['errores_normalizacion_tipo_planta']}

⏱️ Tiempo: {stats['duracion_total']}

📁 ARCHIVOS GENERADOS:
  • DATOS: {os.path.basename(ruta_datos)}
  • REPORTE: {os.path.basename(ruta_reporte)}
  • LOG: {self.gestor_logs.archivo_log}
"""
        
        messagebox.showinfo("Consolidación Completada", mensaje)


# ============================================================================
# PUNTO DE ENTRADA
# ============================================================================
def main():
    """Función principal"""
    print("="*80)
    print("SISTEMA DE CONSOLIDACIÓN DE LIQUIDACIÓN LÁCTEA - VERSIÓN POLARS OPTIMIZADA")
    print("="*80)
    print("\nCaracterísticas:")
    print("  ✅ Procesamiento ultrarrápido con Polars")
    print("  ✅ Normalización automática de Departamento/Municipio")
    print("  ✅ Normalización automática de Tipo de Proveedor")
    print("  ✅ Normalización automática de Tipo de Planta (por NIT)")
    print("  ✅ Columnas derivadas: agente_provedor_comprador, TIPO DE PROVEEDOR FINAL")
    print("  ✅ Configuración automática desde carpeta config/")
    print("  ✅ Archivos separados: DATOS y REPORTE con múltiples hojas")
    print("  ✅ Interfaz gráfica para selección de carpetas")
    print("  ✅ Ventana de progreso con estadísticas en tiempo real")
    print("\n" + "="*80)
    print("\nIniciando aplicación...\n")
    
    try:
        orquestador = OrquestadorPrincipal()
        orquestador.ejecutar()
    except Exception as e:
        print(f"\n❌ Error fatal en la aplicación: {str(e)}")
        print(f"\nDetalles técnicos:\n{traceback.format_exc()}")
        input("\nPresione ENTER para salir...")


if __name__ == "__main__":
    main()
