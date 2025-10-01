"""
SISTEMA DE PROCESAMIENTO INDIVIDUAL DE DATOS DE ACOPIO LÁCTEO - VERSIÓN MEJORADA
================================================================================

Módulo mejorado para procesamiento y normalización individual de datos de acopio de leche cruda.
Aplica normalizaciones a departamento, municipio y tipo proveedor, conservando columnas originales.
Genera un archivo Excel consolidado con logs detallados de errores y procesos en un archivo .log separado.
Formatea la columna 'FECHA DE LIQUIDACIÓN' al formato DD/MM/YYYY.
Registra errores de normalización de departamentos/municipios, archivos con columnas faltantes y errores de tipo de proveedor en hojas separadas.

MEJORAS EN ESTA VERSIÓN:
- Sistema de logs robusto con diferentes niveles
- Registro detallado de errores y procesos
- Logs y estadísticas guardados en archivo .log
- Métricas de procesamiento y estadísticas
- Mejor manejo de excepciones
- Formateo de 'FECHA DE LIQUIDACIÓN' a DD/MM/YYYY
- Normalización de tipo de proveedor basada en tipo de planta con NO fallback (deja vacío si no hay coincidencia)
- Nueva columna 'agente_provedor_comprador': Si NIT proveedor == Extracted_NIT (NIT comprador del archivo), usa valor de 'TIPO DE PLANTA'; sino, deja vacío
- Hojas de errores: 'error departamento-municipio', 'Errores_archivos', 'error tipo de proveedor', 'nit proveedor no encontrado'
- Cambio en fallback: 'SIN IDENTIFICAR' en 'TIPO DE PLANTA' ya no se convierte a 'INDIRECTO' en 'tipo de planta usp'
- Cruce directo de 'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA' con 'NIT' de NormalizarTipoPlanta, dejando vacío si no hay coincidencia

Autor: Sistema Mejorado con Logs, Formateo de Fecha y Hojas de Errores
Versión: 9.9
Fecha: 2025
"""

import os
import glob
import ctypes
import logging
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
import pandas as pd
import unicodedata
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from typing import List, Tuple, Dict, Optional
from datetime import datetime
import traceback
import numpy as np
import threading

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
        ARCHIVO_LOGS: Nombre del archivo de logs generado
        REQUIRED_HEADERS: Lista de columnas requeridas en los archivos
    """
    
    MAX_WORKERS: int = 4
    HOJA_OBJETIVO: str = "REG. LIQUIDACIÓN LECHE"
    fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
    ARCHIVO_CONSOLIDADO: str = f"consolidado_liquidacion_DepMunTprov_{fecha_actual}.xlsx"
    ARCHIVO_LOGS: str = f"logs_procesamiento_{fecha_actual}.log"
    REQUIRED_HEADERS: List[str] = field(default=None)
    
    def __post_init__(self):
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
# GESTOR DE LOGS MEJORADO
# ============================================================================

class GestorLogs:
    def __init__(self):
        self.logs_procesamiento = []
        self.logs_errores = []
        self.estadisticas = {
            'archivos_procesados': 0,
            'archivos_con_errores': 0,
            'total_registros_procesados': 0,
            'errores_validacion': 0,
            'errores_normalizacion': 0,
            'errores_lectura': 0,
            'errores_fecha': 0,
            'errores_tipo_proveedor': 0,
            'duplicados_encontrados': 0,
            'errores_nit_comprador': 0,
            'errores_usp_no_encontrado': 0,
            'coincidencias_agente_proveedor': 0,
            'tiempo_inicio': datetime.now(),
            'tiempo_fin': None
        }
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def registrar_evento(self, tipo: str, archivo: str, mensaje: str, 
                        severidad: str = "INFO", detalles: Optional[str] = None):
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
            self.estadisticas['archivos_con_errores'] += 1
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
        if tipo_error in self.estadisticas:
            self.estadisticas[tipo_error] += 1
    
    def actualizar_estadistica(self, clave: str, valor):
        self.estadisticas[clave] = valor
    
    def finalizar_procesamiento(self):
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
    
    def guardar_logs_a_archivo(self, ruta_archivo: str):
        try:
            with open(ruta_archivo, 'w', encoding='utf-8') as f:
                f.write("=== LOGS DE PROCESAMIENTO ===\n\n")
                for evento in self.logs_procesamiento:
                    f.write(f"[{evento['timestamp']}] {evento['severidad']} - {evento['tipo']} - {evento['archivo']}: {evento['mensaje']}\n")
                    if evento['detalles']:
                        f.write(f"Detalles: {evento['detalles']}\n")
                    f.write("\n")
                f.write("\n=== LOGS DE ERRORES ===\n\n")
                for evento in self.logs_errores:
                    f.write(f"[{evento['timestamp']}] {evento['severidad']} - {evento['tipo']} - {evento['archivo']}: {evento['mensaje']}\n")
                    if evento['detalles']:
                        f.write(f"Detalles: {evento['detalles']}\n")
                    f.write("\n")
                f.write("\n=== ESTADÍSTICAS ===\n\n")
                for clave, valor in self.estadisticas.items():
                    f.write(f"{clave}: {valor}\n")
            self.registrar_evento(
                "GUARDADO_LOGS", 
                "SISTEMA", 
                f"Logs guardados en: {ruta_archivo}", 
                "INFO"
            )
        except Exception as e:
            self.registrar_evento(
                "ERROR_GUARDADO_LOGS", 
                "SISTEMA", 
                f"Error guardando logs: {str(e)}", 
                "ERROR"
            )

# ============================================================================
# CONFIGURACIÓN DE LOGGING MEJORADA
# ============================================================================

def configurar_logging(archivo_log: Optional[str] = None) -> None:
    log_format = '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
    handlers = [logging.StreamHandler()]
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

class ValidadorEsquema:
    def __init__(self, config: ConfiguracionAcopio, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def validar_columnas_requeridas(self, df: pd.DataFrame, archivo: str) -> Dict[str, any]:
        columnas_faltantes = [col for col in self.config.REQUIRED_HEADERS if col not in df.columns]
        resultado = {
            'columnas_faltantes': columnas_faltantes,
            'error_info': None
        }
        if columnas_faltantes:
            mensaje = f"Faltan {len(columnas_faltantes)} columnas requeridas"
            detalles = f"Faltantes: {columnas_faltantes}"
            resultado['error_info'] = {
                'Archivo': os.path.basename(archivo),
                'Cantidad Columnas Faltantes': len(columnas_faltantes),
                'Columnas Faltantes': ', '.join(columnas_faltantes)
            }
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
        return resultado

class GestorArchivos:
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def es_archivo_oculto(self, ruta_archivo: str) -> bool:
        try:
            nombre_archivo = os.path.basename(ruta_archivo)
            if nombre_archivo.startswith('.'):
                return True
            if os.name == 'nt':
                attrs = ctypes.windll.kernel32.GetFileAttributesW(ruta_archivo)
                if attrs == -1:
                    return False
                return bool(attrs & 0x02)
            return False
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_ARCHIVO", 
                ruta_archivo, 
                f"Error verificando archivo oculto: {e}", 
                "WARNING"
            )
            return False
    
    def extraer_nombre_base(self, nombre_archivo: str) -> str:
        """Extrae el nombre base del archivo hasta la fecha final (inclusive)"""
        # Patrón: NIT-DIVIPOLA-CODUSP-TIPO-FECHAINICIO-FECHAFINAL
        # Ejemplo: 900432454-18247-00086-LIQUID-2025-08-01-2025-08-31
        patron = r'^(\d+)-(\d+)-(\d+)-([A-Z]+)-(\d{4}-\d{2}-\d{2})-(\d{4}-\d{2}-\d{2})'
        match = re.match(patron, nombre_archivo)
        if match:
            return match.group(0)
        
        # Si no coincide el patrón, intentar extraer manualmente hasta encontrar la segunda fecha
        # Buscar patrón de dos fechas: YYYY-MM-DD seguidas
        patron_fechas = r'^(.*?)(\d{4}-\d{2}-\d{2})-(\d{4}-\d{2}-\d{2})'
        match_fechas = re.match(patron_fechas, nombre_archivo)
        if match_fechas:
            # Retornar todo hasta la segunda fecha (inclusive)
            return nombre_archivo[:match_fechas.end(3)]
        
        # Fallback: buscar hasta antes de variaciones de "corrección"
        normalizador = NormalizadorTexto(self.gestor_logs)
        nombre_normalizado = normalizador.normalizar_texto_completo(nombre_archivo)
        variaciones = ['CORREGIDO', 'CORRECCION', 'CORRECION']
        for variacion in variaciones:
            if variacion in nombre_normalizado:
                # Encontrar la posición en el nombre original
                pos = nombre_normalizado.index(variacion)
                # Retornar todo antes de esa posición, quitando espacios/guiones finales
                return nombre_archivo[:pos].rstrip(' -_')
        
        return nombre_archivo
    
    def tiene_corregido(self, nombre_archivo: str) -> bool:
        """Verifica si el archivo contiene la palabra CORREGIDO (en cualquier variación)"""
        # Normalizar el nombre a mayúsculas y sin acentos para comparación
        nombre_normalizado = self.gestor_logs.logger.__class__.__bases__[0].__name__  # Dummy para usar normalizador
        normalizador = NormalizadorTexto(self.gestor_logs)
        nombre_sin_acentos = normalizador.normalizar_texto_completo(nombre_archivo)
        
        # Buscar variaciones de "corrección/corregido"
        # Incluye: CORREGIDO, CORRECCIÓN, CORRECION (mal escrito)
        variaciones = ['CORREGIDO', 'CORRECCION', 'CORRECION']
        return any(variacion in nombre_sin_acentos for variacion in variaciones)
    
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
            corregidos = [a for a in lista_archivos if self.tiene_corregido(os.path.basename(a))]
            no_corregidos = [a for a in lista_archivos if not self.tiene_corregido(os.path.basename(a))]
            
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
            else:
                # Si no hay corregidos, usar los no corregidos
                archivos_a_procesar.extend(no_corregidos)
        
        return archivos_a_procesar, info_descartados
    
    def obtener_archivos_excel(self, directorio: str) -> Tuple[List[str], List[Dict]]:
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
            if os.access(archivo, os.R_OK):
                archivos_validos.append(archivo)
            else:
                archivos_excluidos.append(archivo)
        
        # Aplicar filtro de archivos corregidos
        archivos_finales, info_descartados = self.filtrar_archivos_corregidos(archivos_validos)
        
        self.gestor_logs.registrar_evento(
            "RESULTADO_BUSQUEDA", 
            directorio, 
            f"Encontrados {len(archivos_finales)} archivos a procesar, {len(archivos_excluidos)} excluidos, {len(info_descartados)} descartados por priorización CORREGIDO",
            "INFO"
        )
        return archivos_finales, info_descartados

class ProcesadorIdentificadores:
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
        self.errores_conversion = 0
    
    def limpiar_identificador(self, identificador: any) -> int:
        if pd.isna(identificador):
            return 0
        try:
            id_str = str(identificador).strip()
            id_limpio = re.sub(r'[,\-\s\.]', '', id_str)
            return int(float(id_limpio))
        except (ValueError, TypeError) as e:
            self.errores_conversion += 1
            if self.errores_conversion <= 5:
                self.gestor_logs.registrar_evento(
                    "ERROR_IDENTIFICADOR", 
                    "LIMPIEZA", 
                    f"Error convirtiendo identificador: {identificador}", 
                    "WARNING"
                )
            return 0
        
    def extraer_variables_nombre_archivo(self, nombre_archivo: str) -> dict:
        """
        Extrae variables del nombre del archivo con formato:
        NIT-DIVIPOLA-CODUSP-TIPO-FECHAINICIO-FECHAFINAL
        Ejemplo: 900432454-18247-00086-LIQUID-2025-08-01-2025-08-31
        """
        resultado = {
            'Extracted_NIT': pd.NA,
            'Extracted_divipola': pd.NA,
            'Extracted_usp_codigo': pd.NA,
            'Extracted_fecha_inicio': pd.NA,
            'Extracted_fecha_final': pd.NA,
            'Extracted_periodo_liquidacion_archivo': pd.NA
        }
        
        try:
            # Patrón: NIT-DIVIPOLA-CODUSP-TIPO-FECHAINICIO-FECHAFINAL
            patron = r'^(\d+)-(\d+)-(\d+)-([A-Z]+)-(\d{4}-\d{2}-\d{2})-(\d{4}-\d{2}-\d{2})'
            match = re.match(patron, nombre_archivo)
            
            if match:
                resultado['Extracted_NIT'] = int(match.group(1))
                resultado['Extracted_divipola'] = int(match.group(2))
                resultado['Extracted_usp_codigo'] = match.group(3)
                resultado['Extracted_fecha_inicio'] = match.group(5)
                resultado['Extracted_fecha_final'] = match.group(6)
                resultado['Extracted_periodo_liquidacion_archivo'] = f"{match.group(5)} a {match.group(6)}"
            else:
                # Extracción manual por partes
                partes = nombre_archivo.split('-')
                if len(partes) >= 9:
                    resultado['Extracted_NIT'] = int(partes[0])
                    resultado['Extracted_divipola'] = int(partes[1])
                    resultado['Extracted_usp_codigo'] = partes[2]
                    resultado['Extracted_fecha_inicio'] = f"{partes[4]}-{partes[5]}-{partes[6]}"
                    resultado['Extracted_fecha_final'] = f"{partes[7]}-{partes[8]}-{partes[9]}"
                    resultado['Extracted_periodo_liquidacion_archivo'] = f"{resultado['Extracted_fecha_inicio']} a {resultado['Extracted_fecha_final']}"
                        
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_EXTRACCION_VARIABLES",
                nombre_archivo,
                f"Error extrayendo variables: {str(e)}",
                "ERROR"
            )
        
        return resultado
    
    def procesar_columnas_identificador(self, df: pd.DataFrame, archivo: str) -> pd.DataFrame:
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
    def __init__(self, config: ConfiguracionAcopio, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
        self.validador = ValidadorEsquema(config, gestor_logs)
        self.procesador_ids = ProcesadorIdentificadores(gestor_logs)
        self.normalizador = NormalizadorTexto(gestor_logs)
    
    def cargar_archivo_excel(self, ruta_archivo: str) -> pd.DataFrame:
        nombre_archivo = os.path.basename(ruta_archivo)
        self.gestor_logs.registrar_evento(
            "CARGA_ARCHIVO", 
            nombre_archivo, 
            "Iniciando carga de archivo", 
            "INFO"
        )
        try:
            with pd.ExcelFile(ruta_archivo) as xls:
                if self.config.HOJA_OBJETIVO not in xls.sheet_names:
                    hojas_disponibles = ", ".join(xls.sheet_names)
                    raise Exception(f"La hoja '{self.config.HOJA_OBJETIVO}' no existe. Hojas disponibles: {hojas_disponibles}")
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
    
    def formatear_fecha_liquidacion(self, df: pd.DataFrame, archivo: str) -> pd.DataFrame:
        col_fecha = "FECHA DE LIQUIDACIÓN"
        if col_fecha not in df.columns:
            return df

        try:
            col = df[col_fecha]
            col = col.replace(r"^\s*$", np.nan, regex=True)
            as_num = pd.to_numeric(col, errors='coerce')
            mask_excel_num = as_num.notna() & (as_num > 0) & (as_num <= 2_958_465)
            fechas_desde_excel = pd.to_datetime(
                as_num.where(mask_excel_num),
                unit='d',
                origin='1899-12-30',
                errors='coerce'
            )
            mask_pending = ~mask_excel_num
            texto = col.where(mask_pending)
            fechas_texto = pd.to_datetime(texto, errors='coerce', dayfirst=True, cache=True)
            still_nat = fechas_texto.isna() & texto.notna()
            if still_nat.any():
                formatos_extra = ['%Y-%m-%d', '%d-%m-%Y', '%Y/%m/%d', '%d/%m/%Y']
                aux = fechas_texto.copy()
                pendientes = texto[still_nat]
                for fmt in formatos_extra:
                    parsed = pd.to_datetime(pendientes, format=fmt, errors='coerce')
                    aux.loc[parsed.notna()] = parsed.loc[parsed.notna()]
                    pendientes = pendientes[aux.loc[pendientes.index].isna()]
                    if pendientes.empty:
                        break
                fechas_texto = aux
            fechas_final = fechas_desde_excel.combine_first(fechas_texto)
            formateada = fechas_final.dt.strftime('%d-%m-%Y')
            formateada = formateada.where(fechas_final.notna(), other=pd.NA)
            df[col_fecha] = formateada
            nulos_despues = df[col_fecha].isna().sum()
            if nulos_despues > 0:
                self.gestor_logs.registrar_evento(
                    "WARNING_FORMATO_FECHA",
                    archivo,
                    f"{nulos_despues} valores no pudieron formatearse en {col_fecha}",
                    "WARNING"
                )
                self.gestor_logs.incrementar_contador_error('errores_fecha')
            self.gestor_logs.registrar_evento(
                "FORMATO_FECHA",
                archivo,
                f"Columna {col_fecha} formateada a 'DD-MM-YYYY' (números Excel y texto)",
                "INFO"
            )
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_FORMATO_FECHA",
                archivo,
                f"Error formateando {col_fecha}: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            self.gestor_logs.incrementar_contador_error('errores_fecha')
        return df
    
    def crear_clave_geografica(self, df: pd.DataFrame, archivo: str) -> pd.DataFrame:
        try:
            dept_nulos_antes = df["DEPARTAMENTO DEL PREDIO"].isna().sum()
            df["DEPARTAMENTO DEL PREDIO"] = df["DEPARTAMENTO DEL PREDIO"].fillna("DESCONOCIDO").astype(str).str.strip().str.upper()
            mun_nulos_antes = df["MUNICIPIO DEL PREDIO"].isna().sum()
            df["MUNICIPIO DEL PREDIO"] = df["MUNICIPIO DEL PREDIO"].fillna("DESCONOCIDO").astype(str).str.strip().str.upper()
            df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"] = df["DEPARTAMENTO DEL PREDIO"] + "/" + df["MUNICIPIO DEL PREDIO"]
            df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"] = df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"].apply(
                self.normalizador.normalizar_texto_completo
            )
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
    
    def aplicar_normalizacion_departamentos(self, df: pd.DataFrame, norm_dept_df: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, pd.DataFrame]:
        if norm_dept_df.empty:
            raise Exception("Base de normalización departamental vacía")
        try:
            if "DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO" in norm_dept_df.columns:
                norm_dept_df["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"] = norm_dept_df["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"].astype(str).apply(self.normalizador.normalizar_texto_completo)
            filas_antes = len(df)
            df_merged = df.merge(norm_dept_df, left_on="DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO", right_on="DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO", how="left")
            filas_despues = len(df_merged)
            no_coincidencias = df_merged["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"].isna()
            errores_dept_mun = pd.DataFrame({
                'Archivo': os.path.basename(archivo),
                'Fila en DataFrame': df_merged[no_coincidencias].index,
                'Fila en Archivo Original': df_merged[no_coincidencias].index + 2,
                'DEPARTAMENTO DEL PREDIO': df_merged[no_coincidencias]["DEPARTAMENTO DEL PREDIO"],
                'MUNICIPIO DEL PREDIO': df_merged[no_coincidencias]["MUNICIPIO DEL PREDIO"]
            })
            if not errores_dept_mun.empty:
                self.gestor_logs.registrar_evento(
                    "ERROR_NORM_DEPT_MUN",
                    archivo,
                    f"{len(errores_dept_mun)} filas sin coincidencia en normalización departamental",
                    "WARNING",
                    f"Detalles registrados en hoja 'error departamento-municipio'"
                )
            coincidencias = len(df_merged) - len(errores_dept_mun)
            if filas_antes != filas_despues:
                self.gestor_logs.registrar_evento(
                    "WARNING_NORMALIZACION", 
                    archivo, 
                    f"Aumento de filas en normalización departamental: {filas_antes} -> {filas_despues}", 
                    "WARNING"
                )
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
            return df_merged, errores_dept_mun
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_NORM_DEPT", 
                archivo, 
                f"Error en normalización departamental: {str(e)}", 
                "ERROR",
                traceback.format_exc()
            )
            self.gestor_logs.incrementar_contador_error('errores_normalizacion')
            raise
    
    def aplicar_normalizacion_planta(self, df: pd.DataFrame, norm_tipo_df: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, pd.DataFrame]:
        if norm_tipo_df.empty:
            raise Exception("Base de normalización de tipos vacía")
        try:
            norm_tipo_df = norm_tipo_df.copy()
            norm_tipo_df["TIPO DE PROVEEDOR DE LECHE CRUDA"] = norm_tipo_df["TIPO DE PROVEEDOR DE LECHE CRUDA"].apply(
                self.normalizador.normalizar_texto_completo
            )
            df["TIPO DE PROVEEDOR_NORMALIZADO"] = df["TIPO DE PROVEEDOR"].apply(self.normalizador.normalizar_texto_completo)
            filas_antes = len(df)
            df_merged = df.merge(
                norm_tipo_df,
                left_on="TIPO DE PROVEEDOR_NORMALIZADO",
                right_on="TIPO DE PROVEEDOR DE LECHE CRUDA",
                how="left"
            )
            filas_despues = len(df_merged)
            # Asumimos que "CORECCION TIPO DE PROVEEDOR" contiene "DIRECTO" o "INDIRECTO"
            df_merged["TIPO DE PLANTA"] = df_merged["CORECCION TIPO DE PROVEEDOR"].fillna("SIN IDENTIFICAR")
            no_coincidencias = df_merged["TIPO DE PLANTA"] == "SIN IDENTIFICAR"
            errores_tipo_planta = pd.DataFrame({
                'Archivo': os.path.basename(archivo),
                'Fila en DataFrame': df_merged[no_coincidencias].index,
                'Fila en Archivo Original': df_merged[no_coincidencias].index + 2,
                'TIPO DE PROVEEDOR Original': df_merged[no_coincidencias]["TIPO DE PROVEEDOR"]
            })
            if not errores_tipo_planta.empty:
                self.gestor_logs.registrar_evento(
                    "ERROR_NORM_TIPO_PLANTA",
                    archivo,
                    f"{len(errores_tipo_planta)} filas sin coincidencia en normalización tipo planta (SIN IDENTIFICAR)",
                    "WARNING",
                    f"Detalles registrados en hoja 'error tipo de proveedor'"
                )
                self.gestor_logs.incrementar_contador_error('errores_tipo_proveedor')
            coincidencias = len(df_merged) - len(errores_tipo_planta)
            if filas_antes != filas_despues:
                self.gestor_logs.registrar_evento(
                    "WARNING_NORMALIZACION",
                    archivo,
                    f"Aumento de filas en normalización tipo planta: {filas_antes} -> {filas_despues}",
                    "WARNING"
                )
                df_merged = df_merged.drop_duplicates(subset=df.columns, keep='first')
                self.gestor_logs.registrar_evento(
                    "CORRECCION_DUPLICADOS",
                    archivo,
                    f"Filas restauradas a {len(df_merged)} después de eliminar duplicados",
                    "INFO"
                )
            self.gestor_logs.registrar_evento(
                "NORMALIZACION_PLANTA",
                archivo,
                f"Normalización tipo planta: {coincidencias}/{filas_antes} coincidencias (DIRECTO/INDIRECTO/SIN IDENTIFICAR)",
                "INFO"
            )
            # Drop columnas temporales
            df_merged = df_merged.drop(columns=["TIPO DE PROVEEDOR_NORMALIZADO", "TIPO DE PROVEEDOR DE LECHE CRUDA", "CORECCION TIPO DE PROVEEDOR"], errors='ignore')
            return df_merged, errores_tipo_planta
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_NORM_PLANTA",
                archivo,
                f"Error en normalización tipo planta: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            self.gestor_logs.incrementar_contador_error('errores_normalizacion')
            raise
        
    def crear_columna_tipo_proveedor_final(self, df: pd.DataFrame, archivo: str) -> pd.DataFrame:
        """
        Crea la columna 'TIPO DE PROVEEDOR FINAL' según la lógica especificada:
        - Si agente_provedor_comprador está vacío:
            * DIRECTO → DIRECTO
            * INDIRECTO → INDIRECTO
            * SIN IDENTIFICAR → INDIRECTO
        - Si agente_provedor_comprador tiene algún valor, mantener ese valor
        - Si TIPO DE PLANTA es nulo/vacío, dejar vacío también en TIPO DE PROVEEDOR FINAL
        """
        try:
            col_tipo_planta = 'TIPO DE PLANTA'
            col_agente = 'agente_provedor_comprador'
            col_final = 'TIPO DE PROVEEDOR FINAL'
            
            # Verificar que las columnas existen
            if col_tipo_planta not in df.columns:
                self.gestor_logs.registrar_evento(
                    "ERROR_COLUMNA_FALTANTE",
                    archivo,
                    f"Columna '{col_tipo_planta}' no encontrada para crear TIPO DE PROVEEDOR FINAL",
                    "WARNING"
                )
                return df
            
            if col_agente not in df.columns:
                self.gestor_logs.registrar_evento(
                    "ERROR_COLUMNA_FALTANTE",
                    archivo,
                    f"Columna '{col_agente}' no encontrada para crear TIPO DE PROVEEDOR FINAL",
                    "WARNING"
                )
                return df
            
            # Inicializar la nueva columna con valores vacíos
            df[col_final] = pd.NA
            
            # Contadores para estadísticas
            registros_procesados = 0
            valores_desde_agente = 0
            valores_desde_tipo_planta = 0
            valores_vacios = 0
            
            # Iterar sobre cada fila para aplicar la lógica
            for idx, row in df.iterrows():
                tipo_planta = row[col_tipo_planta]
                agente_valor = row[col_agente]
                
                # Si TIPO DE PLANTA es nulo/vacío, dejar vacío TIPO DE PROVEEDOR FINAL
                if pd.isna(tipo_planta) or str(tipo_planta).strip() == '':
                    df.loc[idx, col_final] = pd.NA
                    valores_vacios += 1
                    continue
                
                # Si agente_provedor_comprador tiene algún valor (no vacío), usar ese valor
                if pd.notna(agente_valor) and str(agente_valor).strip() != '':
                    df.loc[idx, col_final] = agente_valor
                    valores_desde_agente += 1
                else:
                    # Si agente_provedor_comprador está vacío, aplicar lógica según TIPO DE PLANTA
                    tipo_planta_str = str(tipo_planta).strip().upper()
                    if tipo_planta_str == 'DIRECTO':
                        df.loc[idx, col_final] = 'DIRECTO'
                    elif tipo_planta_str == 'INDIRECTO':
                        df.loc[idx, col_final] = 'INDIRECTO'
                    elif tipo_planta_str == 'SIN IDENTIFICAR':
                        df.loc[idx, col_final] = 'INDIRECTO'
                    else:
                        # Valor no reconocido en TIPO DE PLANTA, dejar vacío
                        df.loc[idx, col_final] = pd.NA
                        valores_vacios += 1
                        continue
                    valores_desde_tipo_planta += 1
                
                registros_procesados += 1
            
            # Registrar estadísticas
            self.gestor_logs.actualizar_estadistica('registros_tipo_proveedor_final', registros_procesados)
            self.gestor_logs.registrar_evento(
                "CREACION_TIPO_PROVEEDOR_FINAL",
                archivo,
                f"Columna '{col_final}' creada exitosamente",
                "INFO",
                f"Total procesados: {registros_procesados}, Desde agente: {valores_desde_agente}, "
                f"Desde tipo planta: {valores_desde_tipo_planta}, Vacíos: {valores_vacios}"
            )
            
            return df
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CREACION_TIPO_PROVEEDOR_FINAL",
                archivo,
                f"Error creando columna TIPO DE PROVEEDOR FINAL: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            return df
    
    def transformar_archivo(self, ruta_archivo: str, norm_dept_df: pd.DataFrame, norm_tipo_df: pd.DataFrame) -> Tuple[Optional[pd.DataFrame], Optional[pd.DataFrame], Optional[pd.DataFrame], Optional[Dict], Optional[pd.DataFrame]]:
        nombre_archivo = os.path.basename(ruta_archivo)
        self.gestor_logs.registrar_evento(
            "INICIO_PROCESAMIENTO", 
            nombre_archivo, 
            "Iniciando procesamiento de archivo", 
            "INFO"
        )
        try:
            df = self.cargar_archivo_excel(ruta_archivo)
            # Eliminar filas que no tengan las 3 columnas clave llenas
            key_columns = [
                "COMPROBANTE DE PAGO",
                "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
                "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
            ]
            if all(col in df.columns for col in key_columns):
                filas_antes_filtrado = len(df)
                mask = df[key_columns].notna().all(axis=1)
                df = df[mask]
                filas_eliminadas = filas_antes_filtrado - len(df)
                if filas_eliminadas > 0:
                    self.gestor_logs.registrar_evento(
                        "LIMPIEZA_FILAS_CLAVE", 
                        nombre_archivo, 
                        f"Eliminadas {filas_eliminadas} filas sin valores en columnas clave: {key_columns}", 
                        "INFO"
                    )
            else:
                self.gestor_logs.registrar_evento(
                    "WARNING_LIMPIEZA_CLAVE", 
                    nombre_archivo, 
                    f"No se pudo filtrar filas clave porque faltan columnas: {set(key_columns) - set(df.columns)}", 
                    "WARNING"
                )
            validacion = self.validador.validar_columnas_requeridas(df, nombre_archivo)
            if validacion['columnas_faltantes']:
                return None, None, None, validacion['error_info'], None
            df['Source.Name'] = nombre_archivo
            df = self.procesador_ids.procesar_columnas_identificador(df, nombre_archivo)
            # Extraer TODAS las variables del nombre del archivo usando la función existente
            try:
                variables_extraidas = self.procesador_ids.extraer_variables_nombre_archivo(nombre_archivo)
                
                # Agregar todas las columnas extraídas al DataFrame
                df['Extracted_NIT'] = variables_extraidas['Extracted_NIT']
                df['Extracted_divipola'] = variables_extraidas['Extracted_divipola']
                df['Extracted_usp_codigo'] = variables_extraidas['Extracted_usp_codigo']
                df['Extracted_fecha_inicio'] = variables_extraidas['Extracted_fecha_inicio']
                df['Extracted_fecha_final'] = variables_extraidas['Extracted_fecha_final']
                df['Extracted_periodo_liquidacion_archivo'] = variables_extraidas['Extracted_periodo_liquidacion_archivo']
                
                extracted_nit = variables_extraidas['Extracted_NIT']
                
                self.gestor_logs.registrar_evento(
                    "EXTRACCION_VARIABLES_SOURCE",
                    nombre_archivo,
                    f"Extraídas variables del nombre: NIT={extracted_nit}, DIVIPOLA={variables_extraidas['Extracted_divipola']}, USP={variables_extraidas['Extracted_usp_codigo']}",
                    "INFO"
                )
            except Exception as e:
                self.gestor_logs.registrar_evento(
                    "ERROR_EXTRACCION_VARIABLES",
                    nombre_archivo,
                    f"Error extrayendo variables de Source.Name: {str(e)}",
                    "ERROR"
                )
                extracted_nit = None
                df['Extracted_NIT'] = pd.NA
                df['Extracted_divipola'] = pd.NA
                df['Extracted_usp_codigo'] = pd.NA
                df['Extracted_fecha_inicio'] = pd.NA
                df['Extracted_fecha_final'] = pd.NA
                df['Extracted_periodo_liquidacion_archivo'] = pd.NA

            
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
            df = self.formatear_fecha_liquidacion(df, nombre_archivo)
            df = self.crear_clave_geografica(df, nombre_archivo)
            df, errores_dept_mun = self.aplicar_normalizacion_departamentos(df, norm_dept_df, nombre_archivo)
            df, errores_tipo_planta = self.aplicar_normalizacion_planta(df, norm_tipo_df, nombre_archivo)
            
            # Verificar discrepancias entre NIT comprador y Extracted_NIT
            errores_nit_comprador = pd.DataFrame()
            if extracted_nit is not None and 'NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA' in df.columns:
                col_nit = 'NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA'
                mask_discrepancia = df[col_nit] != extracted_nit
                if mask_discrepancia.any():
                    errores_nit_comprador = pd.DataFrame({
                        'Archivo': nombre_archivo,
                        'Fila en DataFrame': df[mask_discrepancia].index,
                        'Fila en Archivo Original': df[mask_discrepancia].index + 2,
                        'NIT_Comprador': df[mask_discrepancia][col_nit],
                        'Extracted_From_Source': extracted_nit
                    })
                    num_errores = len(errores_nit_comprador)
                    self.gestor_logs.registrar_evento(
                        "ERROR_NIT_COMPRADOR",
                        nombre_archivo,
                        f"{num_errores} filas con discrepancia en NIT comprador vs Source.Name",
                        "WARNING",
                        f"Detalles registrados en hoja 'nits indirectos'"   
                    )
                    self.gestor_logs.incrementar_contador_error('errores_nit_comprador')
            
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
            return df, errores_dept_mun, errores_tipo_planta, None, errores_nit_comprador
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_PROCESAMIENTO", 
                nombre_archivo, 
                f"Error procesando archivo: {str(e)}", 
                "ERROR",
                traceback.format_exc()
            )
            return None, None, None, None, None

# ============================================================================
# PROCESADOR DE DATOS MEJORADO
# ============================================================================

class ProcesadorDatos:
    def __init__(self, config: ConfiguracionAcopio, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
        self.transformador = TransformadorArchivos(config, gestor_logs)
        self.gestor_archivos = GestorArchivos(gestor_logs)

    def procesar_archivos_paralelo(self, archivos: List[str], norm_dept_df: pd.DataFrame, norm_tipo_df: pd.DataFrame,
                                  ventana=None, barra=None, label_detalle=None, log_text=None, cancel_event=None, interfaz=None) -> Tuple[List[Tuple[str, pd.DataFrame]], List[pd.DataFrame], List[pd.DataFrame], List[Dict], List[pd.DataFrame]]:
        self.gestor_logs.registrar_evento(
            "INICIO_PROCESAMIENTO_PARALELO", 
            "SISTEMA", 
            f"Iniciando procesamiento paralelo de {len(archivos)} archivos", 
            "INFO"
        )
        resultados = []
        errores_dept_mun = []
        errores_tipo_planta = []
        errores_archivos = []
        errores_nit_comprador = []
        archivos_exitosos = 0
        archivos_con_error = 0
        total_archivos = len(archivos)
        processed = 0
        UPDATE_EVERY = 10  # Actualizar UI cada 10 archivos para >1000 archivos

        with ThreadPoolExecutor(max_workers=self.config.MAX_WORKERS) as executor:
            future_to_archivo = {
                executor.submit(self.transformador.transformar_archivo, archivo, norm_dept_df, norm_tipo_df): archivo 
                for archivo in archivos
            }
            for future in as_completed(future_to_archivo):
                if cancel_event and cancel_event.is_set():
                    self.gestor_logs.registrar_evento(
                        "CANCELACION", 
                        "SISTEMA", 
                        "Procesamiento cancelado por el usuario", 
                        "INFO"
                    )
                    break
                archivo = future_to_archivo[future]
                nombre_archivo = os.path.basename(archivo)
                processed += 1
                try:
                    df, error_dept_mun, error_tipo_planta, error_archivo, error_nit_comprador = future.result()
                    log_msg = None
                    if df is not None and not df.empty:
                        resultados.append((archivo, df))
                        if not error_dept_mun.empty:
                            errores_dept_mun.append(error_dept_mun)
                        if not error_tipo_planta.empty:
                            errores_tipo_planta.append(error_tipo_planta)
                        if not error_nit_comprador.empty:
                            errores_nit_comprador.append(error_nit_comprador)
                        archivos_exitosos += 1
                        log_msg = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] ARCHIVO_COMPLETADO - {nombre_archivo}: Procesamiento completado exitosamente"
                    else:
                        archivos_con_error += 1
                        if error_archivo:
                            errores_archivos.append(error_archivo)
                            log_msg = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] ARCHIVO_NO_PROCESADO - {nombre_archivo}: Archivo no procesado por columnas faltantes"
                        else:
                            log_msg = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] ARCHIVO_VACIO - {nombre_archivo}: El archivo resultó vacío o falló el procesamiento"
                    # Actualizar UI solo cada UPDATE_EVERY archivos o al final
                    if processed % UPDATE_EVERY == 0 or processed == total_archivos:
                        if ventana and barra and label_detalle and log_text and interfaz:
                            self.gestor_logs.registrar_evento(
                                "PROGRESO", 
                                nombre_archivo, 
                                f"Progresando: {processed}/{total_archivos}", 
                                "INFO"
                            )
                            interfaz.actualizar_progreso(barra, label_detalle, log_text, ventana, processed, total_archivos, nombre_archivo, log_msg)
                except Exception as e:
                    archivos_con_error += 1
                    log_msg = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] ERROR_HILO - {nombre_archivo}: Error en hilo de procesamiento: {str(e)}"
                    self.gestor_logs.registrar_evento(
                        "ERROR_HILO", 
                        nombre_archivo, 
                        f"Error en hilo de procesamiento: {str(e)}", 
                        "ERROR"
                    )
                    if ventana and barra and label_detalle and log_text and interfaz:
                        if processed % UPDATE_EVERY == 0 or processed == total_archivos:
                            interfaz.actualizar_progreso(barra, label_detalle, log_text, ventana, processed, total_archivos, nombre_archivo, log_msg)
        self.gestor_logs.registrar_evento(
            "RESUMEN_PROCESAMIENTO", 
            "SISTEMA", 
            f"Procesamiento paralelo completado: {archivos_exitosos} exitosos, {archivos_con_error} con errores", 
            "INFO"
        )
        return resultados, errores_dept_mun, errores_tipo_planta, errores_archivos, errores_nit_comprador

# ============================================================================
# GESTOR DE SALIDA MEJORADO
# ============================================================================

class GestorSalida:
    def __init__(self, config: ConfiguracionAcopio, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.logger = logging.getLogger(self.__class__.__name__)
        self.procesador_ids = ProcesadorIdentificadores(gestor_logs)
    
    def guardar_consolidado(self, dfs: List[pd.DataFrame], errores_dept_mun: List[pd.DataFrame], 
                       errores_tipo_planta: List[pd.DataFrame], errores_archivos: List[Dict], 
                       errores_nit_comprador: List[pd.DataFrame], norm_planta_df: pd.DataFrame, 
                       directorio: str, info_archivos_descartados: List[Dict] = None):
        if not dfs and not errores_dept_mun and not errores_tipo_planta and not errores_archivos and not errores_nit_comprador:
            self.gestor_logs.registrar_evento(
                "ERROR_CONSOLIDADO", 
                "SISTEMA", 
                "No hay datos ni errores para consolidar", 
                "WARNING"
            )
            return
        try:
            self.gestor_logs.registrar_evento(
                "INICIO_CONSOLIDACION", 
                "SISTEMA", 
                f"Iniciando consolidación de {len(dfs)} DataFrames, {len(errores_dept_mun)} errores dept/mun, {len(errores_tipo_planta)} errores tipo planta, {len(errores_archivos)} errores archivos, {len(errores_nit_comprador)} errores nit comprador", 
                "INFO"
            )
            ruta_consolidado = os.path.join(directorio, self.config.ARCHIVO_CONSOLIDADO)
            with pd.ExcelWriter(ruta_consolidado, engine="openpyxl") as writer:
                if dfs:
                    df_consolidado = pd.concat(dfs, ignore_index=True)
                    # Manejo de duplicados en el consolidado
                    filas_antes_duplicados = len(df_consolidado)
                    duplicados_mask = df_consolidado.duplicated(subset=self.config.REQUIRED_HEADERS, keep=False)
                    df_duplicados = df_consolidado[duplicados_mask].copy()
                    df_consolidado = df_consolidado.drop_duplicates(subset=self.config.REQUIRED_HEADERS, keep='first')
                    duplicados_encontrados = len(df_duplicados)
                    if duplicados_encontrados > 0:
                        self.gestor_logs.registrar_evento(
                            "DUPLICADOS_CONSOLIDADO", 
                            "SISTEMA", 
                            f"Encontrados {duplicados_encontrados} registros duplicados en consolidado. Eliminados {filas_antes_duplicados - len(df_consolidado)} duplicados, manteniendo primeros.", 
                            "WARNING"
                        )
                        self.gestor_logs.actualizar_estadistica('duplicados_encontrados', duplicados_encontrados)
                        df_duplicados.to_excel(writer, sheet_name="error duplicados", index=False)
                    
                    # Agregar columna 'tipo de planta usp' basada en cruce directo con norm_planta_df
                    if not norm_planta_df.empty and 'NIT' in norm_planta_df.columns and 'TIPO DE PLANTA' in norm_planta_df.columns:
                        norm_planta_df = norm_planta_df.copy()
                        norm_planta_df['NIT'] = norm_planta_df['NIT'].apply(self.procesador_ids.limpiar_identificador)
                        mapeo_planta = norm_planta_df.set_index('NIT')['TIPO DE PLANTA'].to_dict()
                        col_proveedor = 'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA'
                        col_planta = 'TIPO DE PLANTA'
                        df_consolidado['tipo de planta usp'] = pd.NA
                        if col_proveedor in df_consolidado.columns and col_planta in df_consolidado.columns:
                            # Mapear directamente NIT proveedor a TIPO DE PLANTA desde norm_planta_df
                            mask_valid_nit = df_consolidado[col_proveedor].notna()
                            df_consolidado.loc[mask_valid_nit, 'tipo de planta usp'] = df_consolidado.loc[mask_valid_nit, col_proveedor].map(mapeo_planta)
                            coincidencias = df_consolidado['tipo de planta usp'].notna().sum()
                            # Para los no coincidentes, dejar la celda vacía (pd.NA)
                            mask_no_coincide = df_consolidado['tipo de planta usp'].isna()
                            # Registrar filas donde NIT no fue encontrado en norm_planta_df
                            mask_no_encontrado = mask_valid_nit & df_consolidado['tipo de planta usp'].isna()
                            if mask_no_encontrado.any():
                                errores_usp = df_consolidado[mask_no_encontrado][['Source.Name', col_proveedor]].reset_index()
                                errores_usp.columns = ['Fila en Consolidado', 'Archivo', 'NIT_Proveedor']
                                num_errores = len(errores_usp)
                                self.gestor_logs.registrar_evento(
                                    "ERROR_USP_NO_ENCONTRADO",
                                    "SISTEMA",
                                    f"{num_errores} NIT proveedores no encontrados en NormalizarTipoPlanta",
                                    "WARNING",
                                    f"Detalles registrados en hoja 'nit proveedor no encontrado'"
                                )
                                self.gestor_logs.incrementar_contador_error('errores_usp_no_encontrado')
                                errores_usp.to_excel(writer, sheet_name="nit proveedor no encontrado", index=False)
                            self.gestor_logs.registrar_evento(
                                "NORMALIZACION_USP", 
                                "SISTEMA", 
                                f"Agregada columna 'tipo de planta usp' para {coincidencias} filas con coincidencia en NIT proveedor", 
                                "INFO"
                            )
                            self.gestor_logs.registrar_evento(
                                "FALLBACK_USP", 
                                "SISTEMA", 
                                f"Dejadas vacías {mask_no_coincide.sum()} filas sin coincidencia en 'tipo de planta usp'", 
                                "INFO"
                            )
                    else:
                        self.gestor_logs.registrar_evento(
                            "ERROR_NORMALIZACION_USP", 
                            "SISTEMA", 
                            "Base NormalizarTipoPlanta vacía o faltan columnas requeridas", 
                            "WARNING"
                        )
                    
                    # Nueva columna 'agente_provedor_comprador': Si NIT proveedor == Extracted_NIT, usa 'TIPO DE PLANTA'; sino, pd.NA
                    if 'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA' in df_consolidado.columns and 'Extracted_NIT' in df_consolidado.columns and 'TIPO DE PLANTA' in df_consolidado.columns:
                        col_proveedor_nit = 'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA'
                        col_extracted = 'Extracted_NIT'
                        col_tipo_planta = 'TIPO DE PLANTA'
                        df_consolidado['agente_provedor_comprador'] = pd.NA
                        mask_coincidencia = df_consolidado[col_proveedor_nit] == df_consolidado[col_extracted]
                        num_coincidencias = mask_coincidencia.sum()
                        df_consolidado.loc[mask_coincidencia, 'agente_provedor_comprador'] = df_consolidado.loc[mask_coincidencia, col_tipo_planta]
                        self.gestor_logs.actualizar_estadistica('coincidencias_agente_proveedor', num_coincidencias)
                        self.gestor_logs.registrar_evento(
                            "NUEVA_COLUMNA_AGENTE", 
                            "SISTEMA", 
                            f"Agregada columna 'agente_provedor_comprador' con {num_coincidencias} coincidencias (NIT proveedor == Extracted_NIT)", 
                            "INFO"
                        )
                        self.gestor_logs.registrar_evento(
                            "FILAS_VACIAS_AGENTE", 
                            "SISTEMA", 
                            f"Dejadas vacías {len(df_consolidado) - num_coincidencias} filas sin coincidencia en 'agente_provedor_comprador'", 
                            "INFO"
                        )
                    else:
                        self.gestor_logs.registrar_evento(
                            "ERROR_COLUMNA_AGENTE", 
                            "SISTEMA", 
                            "Columnas requeridas no encontradas para crear 'agente_provedor_comprador'", 
                            "WARNING"
                        )
                    
                    def aplicar_tipo_proveedor_final(row):
                        tipo_planta = row['TIPO DE PLANTA']
                        agente = row['agente_provedor_comprador']
                        
                        # Si agente tiene contenido, retornar 'AGENTE COMPRADOR'
                        if pd.notna(agente) and str(agente).strip() != '':
                            return 'AGENTE COMPRADOR'
                        
                        # Si agente está vacío, aplicar lógica según TIPO DE PLANTA
                        if tipo_planta == 'DIRECTO':
                            return 'DIRECTO'
                        elif tipo_planta == 'INDIRECTO':
                            return 'INDIRECTO'
                        elif tipo_planta == 'SIN IDENTIFICAR':
                            return 'INDIRECTO'
                        else:  # Cualquier otro valor
                            return 'INDIRECTO'

                    df_consolidado['TIPO DE PROVEEDOR FINAL'] = df_consolidado.apply(aplicar_tipo_proveedor_final, axis=1)
                    
                    df_consolidado.to_excel(writer, sheet_name="consolidado liquidacion", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_DATOS", 
                        "SISTEMA", 
                        f"Datos principales consolidados: {len(df_consolidado)} registros", 
                        "INFO"
                    )
                if errores_dept_mun:
                    df_errores_dept_mun = pd.concat(errores_dept_mun, ignore_index=True)
                    df_errores_dept_mun.to_excel(writer, sheet_name="error departamento-municipio", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_DEPT", 
                        "SISTEMA", 
                        f"Errores departamento/municipio registrados: {len(df_errores_dept_mun)} filas", 
                        "INFO"
                    )
                if errores_tipo_planta:
                    df_errores_tipo_planta = pd.concat(errores_tipo_planta, ignore_index=True)
                    df_errores_tipo_planta.to_excel(writer, sheet_name="error tipo de proveedor", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_TIPO_PLANTA", 
                        "SISTEMA", 
                        f"Errores tipo planta registrados: {len(df_errores_tipo_planta)} filas", 
                        "INFO"
                    )
                if errores_archivos:
                    df_errores_archivos = pd.DataFrame(errores_archivos)
                    df_errores_archivos.to_excel(writer, sheet_name="Errores_archivos", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_ARCHIVOS", 
                        "SISTEMA", 
                        f"Errores de archivos registrados: {len(df_errores_archivos)} archivos", 
                        "INFO"
                    )
                if errores_nit_comprador:
                    df_errores_nit_comprador = pd.concat(errores_nit_comprador, ignore_index=True)
                    df_errores_nit_comprador.to_excel(writer, sheet_name="nits indirectos", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_NIT_COMPRADOR", 
                        "SISTEMA", 
                        f"Errores NIT comprador registrados: {len(df_errores_nit_comprador)} filas", 
                        "INFO"
                    )
                    
                if info_archivos_descartados:
                    df_descartados = pd.DataFrame(info_archivos_descartados)
                    df_descartados.to_excel(writer, sheet_name="archivos descartados", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_DESCARTADOS",
                        "SISTEMA",
                        f"Archivos descartados registrados: {len(df_descartados)} archivos",
                        "INFO"
                    )
            self.gestor_logs.registrar_evento(
                "CONSOLIDACION_EXITOSA", 
                "SISTEMA", 
                f"Archivo consolidado generado exitosamente: {ruta_consolidado}", 
                "INFO",
                f"Total registros: {len(df_consolidado) if dfs else 0}"
            )
            self.logger.info(f"Archivo consolidado generado: {ruta_consolidado}")
            self.logger.info(f"  - Datos principales: {len(df_consolidado) if dfs else 0} registros")
            self.logger.info(f"  - Errores dept/mun: {len(pd.concat(errores_dept_mun, ignore_index=True)) if errores_dept_mun else 0} filas")
            self.logger.info(f"  - Errores tipo planta: {len(pd.concat(errores_tipo_planta, ignore_index=True)) if errores_tipo_planta else 0} filas")
            self.logger.info(f"  - Errores archivos: {len(errores_archivos)} archivos")
            self.logger.info(f"  - Duplicados: {duplicados_encontrados if dfs else 0} registros")
            self.logger.info(f"  - Errores NIT comprador: {len(pd.concat(errores_nit_comprador, ignore_index=True)) if errores_nit_comprador else 0} filas")
            self.logger.info(f"  - Errores USP no encontrado: {self.gestor_logs.estadisticas['errores_usp_no_encontrado']}")
            self.logger.info(f"  - Coincidencias agente_proveedor: {self.gestor_logs.estadisticas['coincidencias_agente_proveedor']}")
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
    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.root = tk.Tk()
        self.root.withdraw()
        self.cancel_event = threading.Event()  # Evento para señal de cancelación

    def seleccionar_directorio(self, titulo: str) -> str:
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
        ventana = tk.Toplevel()
        ventana.title("Progreso del Procesamiento")
        ventana.geometry("500x300")  # Más grande para el textbox
        ventana.resizable(False, False)
        ventana.protocol("WM_DELETE_WINDOW", lambda: None)  # Deshabilitar cerrar con 'X'
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (500 // 2)
        y = (ventana.winfo_screenheight() // 2) - (300 // 2)
        ventana.geometry(f"500x300+{x}+{y}")

        label = tk.Label(ventana, text="Procesando archivos...", font=('Arial', 10))
        label.pack(pady=5)

        barra = ttk.Progressbar(ventana, length=400, mode="determinate")
        barra.pack(pady=5)
        barra["maximum"] = total_archivos

        label_detalle = tk.Label(ventana, text="Iniciando...", font=('Arial', 8))
        label_detalle.pack(pady=5)

        # Textbox para logs
        log_frame = tk.Frame(ventana)
        log_frame.pack(pady=5, fill=tk.BOTH, expand=True)
        log_text = tk.Text(log_frame, height=8, width=60, font=('Arial', 8))
        log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=log_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        log_text['yscrollcommand'] = scrollbar.set
        log_text.config(state='disabled')  # Solo lectura

        # Botón Cancelar
        btn_cancelar = ttk.Button(ventana, text="Cancelar", command=self.cancelar_procesamiento)
        btn_cancelar.pack(pady=5)

        ventana.update()  # Forzar visibilidad
        return ventana, label, barra, label_detalle, log_text

    def cancelar_procesamiento(self):
        self.cancel_event.set()  # Señalar cancelación
        self.gestor_logs.registrar_evento(
            "CANCELACION_USUARIO", 
            "INTERFAZ", 
            "Usuario solicitó cancelar el procesamiento", 
            "INFO"
        )

    def actualizar_progreso(self, barra, label_detalle, log_text, ventana, actual: int, total: int, archivo_actual: str = "", log_msg: str = None):
        barra["value"] = actual
        if archivo_actual:
            label_detalle.config(text=f"Procesando: {archivo_actual} ({actual}/{total})")
        else:
            label_detalle.config(text=f"Progreso: {actual}/{total}")
        if log_msg:
            log_text.config(state='normal')
            log_text.insert(tk.END, f"{log_msg}\n")
            log_text.see(tk.END)  # Auto-scroll
            log_text.config(state='disabled')
        ventana.update_idletasks()
        ventana.update()

    def mostrar_mensaje(self, titulo: str, mensaje: str, tipo: str = "info"):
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
    configurar_logging()
    gestor_logs = GestorLogs()
    logger = logging.getLogger("SistemaAcopioMejorado")
    gestor_logs.registrar_evento(
        "INICIO_SISTEMA", 
        "SISTEMA", 
        "Iniciando Sistema de Procesamiento de Acopio Lácteo v9.9", 
        "INFO"
    )
    try:
        config = ConfiguracionAcopio()
        interfaz = InterfazUsuario(gestor_logs)
        procesador = ProcesadorDatos(config, gestor_logs)
        gestor_salida = GestorSalida(config, gestor_logs)
        gestor_archivos = GestorArchivos(gestor_logs)
        
        directorio_archivos = interfaz.seleccionar_directorio("Selecciona carpeta de archivos de liquidación")
        if not directorio_archivos:
            gestor_logs.registrar_evento("CANCELACION", "USUARIO", "Usuario canceló selección de directorio", "INFO")
            return
        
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
            if "TIPO DE PROVEEDOR DE LECHE CRUDA" in norm_tipo_df.columns:
                duplicados_antes = norm_tipo_df.duplicated(subset=["TIPO DE PROVEEDOR DE LECHE CRUDA"]).sum()
                if duplicados_antes > 0:
                    norm_tipo_df = norm_tipo_df.drop_duplicates(subset=["TIPO DE PROVEEDOR DE LECHE CRUDA"], keep='first')
                    gestor_logs.registrar_evento(
                        "LIMPIEZA_DUPLICADOS", 
                        os.path.basename(ruta_norm_tipo), 
                        f"Eliminados {duplicados_antes} duplicados", 
                        "WARNING"
                    )
        except Exception as e:
            interfaz.mostrar_mensaje("Error", f"Error cargando archivo de normalización tipo proveedor:\n{str(e)}", "error")
            return
        
        ruta_norm_planta = interfaz.seleccionar_archivo_excel("Selecciona archivo de normalización Tipo de Planta")
        if not ruta_norm_planta:
            gestor_logs.registrar_evento("CANCELACION", "USUARIO", "Usuario canceló selección de archivo normalización tipo planta", "INFO")
            return
        try:
            norm_planta_df = pd.read_excel(ruta_norm_planta)
            gestor_logs.registrar_evento(
                "CARGA_NORMALIZACION", 
                os.path.basename(ruta_norm_planta), 
                f"Archivo de normalización tipo planta cargado: {len(norm_planta_df)} registros", 
                "INFO"
            )
            if "NIT" in norm_planta_df.columns:
                duplicados_antes = norm_planta_df.duplicated(subset=["NIT"]).sum()
                if duplicados_antes > 0:
                    norm_planta_df = norm_planta_df.drop_duplicates(subset=["NIT"], keep='first')
                    gestor_logs.registrar_evento(
                        "LIMPIEZA_DUPLICADOS", 
                        os.path.basename(ruta_norm_planta), 
                        f"Eliminados {duplicados_antes} duplicados", 
                        "WARNING"
                    )
        except Exception as e:
            interfaz.mostrar_mensaje("Error", f"Error cargando archivo de normalización tipo planta:\n{str(e)}", "error")
            return
        
        # Desempaquetar directamente la tupla
        archivos_excel, info_archivos_descartados = gestor_archivos.obtener_archivos_excel(directorio_archivos)

        # Ahora archivos_excel es una lista y se puede verificar normalmente
        if not archivos_excel:
            interfaz.mostrar_mensaje("Información", "No se encontraron archivos Excel válidos...")
            return
        
        ventana, label, barra, label_detalle, log_text = interfaz.mostrar_progreso(len(archivos_excel))
        try:
            gestor_logs.registrar_evento(
                "INICIO_PROCESAMIENTO_MASIVO", 
                "SISTEMA", 
                f"Iniciando procesamiento de {len(archivos_excel)} archivos", 
                "INFO"
            )
            resultados, errores_dept_mun, errores_tipo_planta, errores_archivos, errores_nit_comprador = procesador.procesar_archivos_paralelo(
                archivos_excel, norm_dept_df, norm_tipo_df,
                ventana=ventana, barra=barra, label_detalle=label_detalle, log_text=log_text, 
                cancel_event=interfaz.cancel_event, interfaz=interfaz
            )
            dfs_procesados = [df for _, df in resultados]
            if dfs_procesados or errores_dept_mun or errores_tipo_planta or errores_archivos or errores_nit_comprador:
                gestor_salida.guardar_consolidado(dfs_procesados, errores_dept_mun, errores_tipo_planta, 
                                   errores_archivos, errores_nit_comprador, norm_planta_df, 
                                   directorio_archivos, info_archivos_descartados)

                gestor_logs.finalizar_procesamiento()
                ruta_logs = os.path.join(directorio_archivos, config.ARCHIVO_LOGS)
                gestor_logs.guardar_logs_a_archivo(ruta_logs)
                mensaje_exito = f"""Procesamiento completado {'exitosamente' if not interfaz.cancel_event.is_set() else 'con cancelación'}!

📁 Archivo generado: {config.ARCHIVO_CONSOLIDADO}
📁 Logs generados: {config.ARCHIVO_LOGS}
📊 Archivos procesados: {gestor_logs.estadisticas['archivos_procesados']}
📈 Total registros: {gestor_logs.estadisticas['total_registros_procesados']}
⚠️ Archivos con errores: {gestor_logs.estadisticas['archivos_con_errores']}
📅 Errores en formato de fecha: {gestor_logs.estadisticas['errores_fecha']}
📍 Errores dept/mun: {len(pd.concat(errores_dept_mun, ignore_index=True)) if errores_dept_mun else 0}
❌ Errores tipo proveedor: {gestor_logs.estadisticas['errores_tipo_proveedor']}
📂 Archivos no procesados: {len(errores_archivos)}
🔁 Duplicados encontrados: {gestor_logs.estadisticas['duplicados_encontrados']}
❌ Errores NIT comprador: {gestor_logs.estadisticas['errores_nit_comprador']}
❌ Errores USP no encontrado: {gestor_logs.estadisticas['errores_usp_no_encontrado']}
🔗 Coincidencias agente_proveedor: {gestor_logs.estadisticas['coincidencias_agente_proveedor']}

El archivo Excel incluye datos consolidados en '{config.HOJA_OBJETIVO}', errores en 'error departamento-municipio', 'error tipo de proveedor', 'Errores_archivos', 'error duplicados', 'nits indirectos' y 'nit proveedor no encontrado' si aplica.
Los logs y estadísticas están en el archivo .log."""
                interfaz.mostrar_mensaje("¡Proceso Completado!", mensaje_exito, "info")
            else:
                gestor_logs.registrar_evento(
                    "SIN_DATOS_PROCESADOS", 
                    "SISTEMA", 
                    "No se pudieron procesar datos válidos ni registrar errores", 
                    "WARNING"
                )
                interfaz.mostrar_mensaje("Advertencia", "No se pudieron procesar archivos válidos ni registrar errores. Revise los logs.", "warning")
        finally:
            ventana.destroy()
    except Exception as e:
        gestor_logs.registrar_evento(
            "ERROR_SISTEMA", 
            "SISTEMA", 
            f"Error crítico en el sistema: {str(e)}", 
            "CRITICAL",
            traceback.format_exc()
        )
        logger.critical(f"Error crítico: {str(e)}")
        try:
            interfaz.mostrar_mensaje("Error Crítico", f"Se produjo un error crítico:\n\n{str(e)}\n\nRevise los logs para más detalles.", "error")
        except:
            pass

if __name__ == "__main__":
    main()