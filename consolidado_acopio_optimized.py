"""
SISTEMA DE CONSOLIDACIÓN DE DATOS DE ACOPIO LÁCTEO - VERSIÓN OPTIMIZADA
====================================================================

Módulo optimizado para consolidación y normalización de datos de acopio de leche cruda.
Implementa arquitectura modular, gestión eficiente de memoria y logging estructurado.

Autor: Sistema Optimizado
Versión: 8.0 (Optimizada)
Fecha: 2025
"""

import os
import glob
import ctypes
import logging
import pickle
from pathlib import Path
from typing import List, Dict, Optional, Tuple, Any
from dataclasses import dataclass
from concurrent.futures import ThreadPoolExecutor, as_completed
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
import pandas as pd
import unicodedata
import re
from datetime import datetime

# ============================================================================
# CONFIGURACIÓN DEL SISTEMA
# ============================================================================

@dataclass
class ConfiguracionAcopio:
    """Configuración centralizada del sistema de consolidación"""
    
    # Límites de procesamiento
    MAX_EXCEL_ROWS: int = 1048576
    CHUNK_SIZE: int = 10000
    MAX_WORKERS: int = 4
    
    # Configuración de archivos
    HOJA_OBJETIVO: str = "REG. LIQUIDACIÓN LECHE"
    ENCODING_DEFAULT: str = "utf-8"
    
    # Atributos de sistema Windows
    FILE_ATTRIBUTE_HIDDEN: int = 0x02
    
    # Columnas requeridas del esquema
    REQUIRED_HEADERS: List[str] = None
    
    def __post_init__(self):
        """Inicialización de columnas requeridas con codificación correcta"""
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
# CONFIGURACIÓN DE LOGGING
# ============================================================================

def configurar_logging(log_dir: str = "logs") -> None:
    """
    Configura el sistema de logging estructurado
    
    Args:
        log_dir: Directorio para almacenar logs
    """
    os.makedirs(log_dir, exist_ok=True)
    
    log_filename = f"consolidacion_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
    log_path = os.path.join(log_dir, log_filename)
    
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(log_path, encoding='utf-8'),
            logging.StreamHandler()
        ]
    )

# ============================================================================
# CLASES DE NORMALIZACIÓN
# ============================================================================

class NormalizadorTexto:
    """Clase especializada para normalización de texto y caracteres"""
    
    @staticmethod
    def eliminar_acentos(texto: str) -> str:
        """
        Elimina acentos utilizando normalización Unicode NFD
        
        Args:
            texto: Cadena de texto a normalizar
            
        Returns:
            Texto sin acentos
        """
        if pd.isna(texto):
            return ""
        
        # Normalización NFD (Canonical Decomposition)
        texto_nfd = unicodedata.normalize('NFD', str(texto))
        # Eliminar caracteres de combinación (acentos)
        return re.sub(r'[\u0300-\u036f]', '', texto_nfd)
    
    @staticmethod
    def normalizar_texto_completo(texto: str) -> str:
        """
        Normalización completa: elimina guiones bajos, acentos y convierte a mayúsculas
        
        Args:
            texto: Texto a normalizar
            
        Returns:
            Texto normalizado
        """
        if pd.isna(texto):
            return ""
        
        texto = str(texto).strip()
        texto = texto.replace('_', ' ')
        texto = NormalizadorTexto.eliminar_acentos(texto)
        return texto.upper()

class NormalizadorCodigos:
    """
    Clase especializada para normalización de códigos numéricos
    Elimina el problema del ".0" en conversiones de pandas
    """
    
    def __init__(self):
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def convertir_codigo_limpio(self, valor: Any) -> str:
        """
        Convierte valores numéricos a string eliminando decimales innecesarios
        
        Args:
            valor: Valor a convertir (puede ser str, int, float, o NaN)
            
        Returns:
            String limpio sin ".0" innecesario
        """
        # Manejar valores nulos o vacíos
        if pd.isna(valor) or valor == '' or valor is None:
            return ""
        
        # Convertir a string para análisis
        valor_str = str(valor).strip()
        
        # Si ya es string sin ".0", retornar tal como está
        if not valor_str.endswith('.0'):
            return valor_str
        
        try:
            # Intentar conversión numérica para verificar si es entero
            valor_numerico = float(valor_str)
            
            # Si es un número entero (sin parte decimal significativa)
            if valor_numerico.is_integer():
                return str(int(valor_numerico))
            else:
                # Si tiene decimales significativos, mantener formato original
                return valor_str
                
        except (ValueError, TypeError):
            # Si no es convertible a número, retornar string original sin ".0"
            if valor_str.endswith('.0'):
                return valor_str[:-2]  # Eliminar ".0"
            return valor_str
    
    def limpiar_columna_codigos(self, serie: pd.Series) -> pd.Series:
        """
        Limpia una serie completa de códigos eliminando ".0" innecesarios
        
        Args:
            serie: Serie de pandas con códigos a limpiar
            
        Returns:
            Serie con códigos normalizados
        """
        return serie.apply(self.convertir_codigo_limpio)


class ValidadorEsquema:
    """Validador de esquemas de datos y tipos"""
    
    def __init__(self, config: ConfiguracionAcopio):
        self.config = config
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def validar_columnas_requeridas(self, df: pd.DataFrame, archivo: str) -> List[str]:
        """
        Valida que todas las columnas requeridas estén presentes
        
        Args:
            df: DataFrame a validar
            archivo: Nombre del archivo para logging
            
        Returns:
            Lista de columnas faltantes
        """
        columnas_faltantes = [
            col for col in self.config.REQUIRED_HEADERS 
            if col not in df.columns
        ]
        
        if columnas_faltantes:
            self.logger.warning(
                f"Archivo {archivo}: Faltan columnas {columnas_faltantes}"
            )
        
        return columnas_faltantes
    
    def validar_tipos_datos(self, df: pd.DataFrame) -> Dict[str, Any]:
        """
        Valida y reporta tipos de datos en columnas críticas
        
        Args:
            df: DataFrame a validar
            
        Returns:
            Diccionario con estadísticas de validación
        """
        validaciones = {}
        
        # Validar columnas numéricas
        columnas_numericas = [
            'NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA',
            'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA',
            'Vol. Recibido DE LECHE CRUDA (Lts)'
        ]
        
        for col in columnas_numericas:
            if col in df.columns:
                valores_numericos = pd.to_numeric(df[col], errors='coerce')
                valores_nulos = valores_numericos.isna().sum()
                validaciones[col] = {
                    'total_filas': len(df),
                    'valores_nulos': valores_nulos,
                    'porcentaje_validos': ((len(df) - valores_nulos) / len(df)) * 100
                }
        
        return validaciones

class GestorArchivos:
    """Gestor especializado para operaciones de archivos"""
    
    def __init__(self):
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def es_archivo_oculto(self, ruta_archivo: str) -> bool:
        """
        Verifica si un archivo está marcado como oculto (Windows)
        
        Args:
            ruta_archivo: Ruta completa del archivo
            
        Returns:
            True si el archivo está oculto
        """
        try:
            attrs = ctypes.windll.kernel32.GetFileAttributesW(ruta_archivo)
            if attrs == -1:
                return False
            return bool(attrs & ConfiguracionAcopio.FILE_ATTRIBUTE_HIDDEN)
        except Exception as e:
            self.logger.error(f"Error verificando archivo oculto {ruta_archivo}: {e}")
            return False
    
    def obtener_archivos_excel(self, directorio: str) -> List[str]:
        """
        Obtiene lista de archivos Excel válidos en el directorio
        
        Args:
            directorio: Ruta del directorio a escanear
            
        Returns:
            Lista de rutas de archivos Excel válidos
        """
        patron = os.path.join(directorio, "*.xlsx")
        archivos = glob.glob(patron)
        
        # Filtrar archivos ocultos
        archivos_validos = [
            archivo for archivo in archivos 
            if not self.es_archivo_oculto(archivo)
        ]
        
        self.logger.info(f"Encontrados {len(archivos_validos)} archivos válidos en {directorio}")
        return archivos_validos

class ProcesadorIdentificadores:
    """Procesador especializado para normalización de identificadores"""
    
    def __init__(self):
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def limpiar_identificador(self, identificador: Any) -> int:
        """
        Limpia y normaliza identificadores numéricos
        
        Args:
            identificador: Valor del identificador (puede ser str, int, float)
            
        Returns:
            Identificador como entero limpio
        """
        if pd.isna(identificador):
            return 0
        
        # Convertir a string y limpiar caracteres especiales
        id_str = str(identificador).strip()
        id_limpio = re.sub(r'[,\-\s]', '', id_str)
        
        # Convertir a numérico
        try:
            return int(float(id_limpio))
        except (ValueError, TypeError):
            self.logger.warning(f"No se pudo convertir identificador: {identificador}")
            return 0
    
    def procesar_columnas_identificador(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Procesa todas las columnas de identificador en el DataFrame
        
        Args:
            df: DataFrame a procesar
            
        Returns:
            DataFrame con identificadores normalizados
        """
        columnas_nit = [
            "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
            "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
        ]
        
        for col in columnas_nit:
            if col in df.columns:
                df[col] = df[col].apply(self.limpiar_identificador)
                self.logger.debug(f"Procesada columna de identificador: {col}")
        
        return df

# ============================================================================
# PROCESADOR PRINCIPAL DE TRANSFORMACIÓN
# ============================================================================

class TransformadorArchivos:
    """Clase principal para transformación de archivos Excel"""
    
    def __init__(self, config: ConfiguracionAcopio):
        self.config = config
        self.logger = logging.getLogger(self.__class__.__name__)
        self.validador = ValidadorEsquema(config)
        self.procesador_ids = ProcesadorIdentificadores()
        self.normalizador = NormalizadorTexto()
    
    def cargar_archivo_excel(self, ruta_archivo: str) -> pd.DataFrame:
        """
        Carga archivo Excel con manejo robusto de errores
        
        Args:
            ruta_archivo: Ruta del archivo Excel
            
        Returns:
            DataFrame cargado
            
        Raises:
            Exception: Si no se puede cargar el archivo o falta la hoja objetivo
        """
        try:
            with pd.ExcelFile(ruta_archivo) as xls:
                if self.config.HOJA_OBJETIVO not in xls.sheet_names:
                    raise Exception(f"La hoja '{self.config.HOJA_OBJETIVO}' no existe")
                
                df = pd.read_excel(ruta_archivo, sheet_name=self.config.HOJA_OBJETIVO)
                self.logger.debug(f"Cargado {ruta_archivo}: {df.shape[0]} filas, {df.shape[1]} columnas")
                return df
                
        except Exception as e:
            raise Exception(f"Error cargando {ruta_archivo}: {str(e)}")
    
    def normalizar_volumen(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Normaliza la columna de volumen de leche
        
        Args:
            df: DataFrame a procesar
            
        Returns:
            DataFrame con columna de volumen normalizada
        """
        vol_original = "Vol. Recibido DE LECHE CRUDA\n(Lts)"
        vol_objetivo = "Vol. Recibido DE LECHE CRUDA (Lts)"
        
        if vol_original in df.columns:
            df.rename(columns={vol_original: vol_objetivo}, inplace=True)
        elif vol_objetivo not in df.columns:
            raise Exception("No se encontró la columna de volumen")
        
        # Convertir a numérico
        df[vol_objetivo] = pd.to_numeric(df[vol_objetivo], errors='coerce').fillna(0)
        
        return df
    
    def crear_clave_geografica(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Crea clave compuesta geográfica normalizada
        
        Args:
            df: DataFrame a procesar
            
        Returns:
            DataFrame con clave geográfica
        """
        # Normalizar departamento y municipio
        df["DEPARTAMENTO DEL PREDIO"] = (
            df["DEPARTAMENTO DEL PREDIO"]
            .astype(str)
            .str.strip()
            .str.upper()
        )
        df["MUNICIPIO DEL PREDIO"] = (
            df["MUNICIPIO DEL PREDIO"]
            .astype(str)
            .str.strip()
            .str.upper()
        )
        
        # Crear clave compuesta
        df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"] = (
            df["DEPARTAMENTO DEL PREDIO"] + "/" + df["MUNICIPIO DEL PREDIO"]
        )
        
        # Normalizar clave
        df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"] = (
            df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"]
            .apply(self.normalizador.normalizar_texto_completo)
        )
        
        return df
    
    def aplicar_normalizacion_departamentos(self, df: pd.DataFrame, 
                                          norm_dept_df: pd.DataFrame) -> pd.DataFrame:
        """
        Aplica normalización de departamentos y municipios
        
        Args:
            df: DataFrame principal
            norm_dept_df: DataFrame de normalización departamental
            
        Returns:
            DataFrame con normalización aplicada
        """
        if norm_dept_df.empty:
            raise Exception("Base de normalización departamental vacía")
        
        # Normalizar clave en base de normalización
        if "DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO" in norm_dept_df.columns:
            norm_dept_df["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"] = (
                norm_dept_df["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"]
                .astype(str)
                .apply(self.normalizador.normalizar_texto_completo)
            )
        
        # Realizar merge
        df_merged = df.merge(
            norm_dept_df,
            left_on="DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO",
            right_on="DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO",
            how="left"
        )
        
        # Auditar resultado del merge
        self._auditar_merge(df, df_merged, "normalización departamental")
        
        return df_merged
    
    def aplicar_normalizacion_tipo_proveedor(self, df: pd.DataFrame,
                                           norm_tipo_df: pd.DataFrame) -> pd.DataFrame:
        """
        Aplica normalización de tipo de proveedor
        
        Args:
            df: DataFrame principal
            norm_tipo_df: DataFrame de normalización de tipos
            
        Returns:
            DataFrame con normalización aplicada
        """
        if norm_tipo_df.empty:
            raise Exception("Base de normalización de tipos vacía")
        
        col_tipo = "TIPO DE PROVEEDOR"
        if col_tipo not in df.columns:
            raise Exception(f"Columna '{col_tipo}' no encontrada")
        
        df_merged = df.merge(norm_tipo_df, on=col_tipo, how="left")
        self._auditar_merge(df, df_merged, "normalización tipo proveedor")
        
        return df_merged
    
    def crear_identificador_compuesto(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Crea identificador compuesto para normalización
        
        Args:
            df: DataFrame a procesar
            
        Returns:
            DataFrame con identificador compuesto
        """
        df["IDGANADERO|GANADERO|NOMBRE DELPREDIO|DEMARTAMENTO|MUNICIPIO"] = (
            df.get("NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA", 0).astype(str) + "|" +
            df["NOMBRE Ó RAZÓN SOCIAL DEL PROVEEDOR DE LECHE CRUDA"].astype(str) + "|" +
            df["NOMBRE DEL PREDIO"].astype(str) + "|" +
            df.get("DEPARTAMENTO_predio_norm", "").astype(str) + "|" +
            df.get("MUNICIPIO_predio_norm", "").astype(str)
        )
        
        return df
    
    def aplicar_normalizacion_planta(self, df: pd.DataFrame,
                                   norm_planta_df: pd.DataFrame) -> pd.DataFrame:
        """
        Aplica normalización por tipo de planta
        
        Args:
            df: DataFrame principal
            norm_planta_df: DataFrame de normalización de plantas
            
        Returns:
            DataFrame con normalización aplicada
        """
        if norm_planta_df.empty:
            raise Exception("Base de normalización de plantas vacía")
        
        # Validar columnas requeridas
        cols_requeridas = ['NIT', 'TIPO DE PLANTA']
        for col in cols_requeridas:
            if col not in norm_planta_df.columns:
                raise Exception(f"Columna '{col}' faltante en normalización de plantas")
        
        # Normalizar NITs
        norm_planta_df['NIT'] = norm_planta_df['NIT'].apply(
            self.procesador_ids.limpiar_identificador
        )
        
        # Crear mapeo
        mapeo_planta = norm_planta_df.set_index('NIT')['TIPO DE PLANTA']
        
        # Aplicar mapeo
        col_nit = "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
        if 'CORECCION TIPO DE PROVEEDOR' not in df.columns:
            df['CORECCION TIPO DE PROVEEDOR'] = ''
        
        df['CORECCION TIPO DE PROVEEDOR'] = (
            df[col_nit].map(mapeo_planta).fillna(df['CORECCION TIPO DE PROVEEDOR'])
        )
        
        return df
    
    def calcular_nombre_archivo(self, nombre_fuente: str) -> str:
        """
        Calcula nombre de archivo normalizado
        
        Args:
            nombre_fuente: Nombre original del archivo
            
        Returns:
            Nombre normalizado
        """
        # Limpiar nombre
        nombre_limpio = nombre_fuente.replace("CORRECCIÓN", "")
        nombre_sin_ext = os.path.splitext(nombre_limpio)[0]
        
        # Dividir en partes
        partes = nombre_sin_ext.split("-")
        if len(partes) >= 10:
            primera_parte = "-".join(partes[0:4])
            segunda_parte = "-".join(partes[4:10])
            nombre_calculado = f"{primera_parte}-{segunda_parte}.xlsx"
        else:
            nombre_calculado = nombre_fuente
        
        return nombre_calculado
    
    def _auditar_merge(self, df_antes: pd.DataFrame, df_despues: pd.DataFrame, 
                      operacion: str) -> None:
        """
        Audita resultados de operaciones merge
        
        Args:
            df_antes: DataFrame antes del merge
            df_despues: DataFrame después del merge
            operacion: Descripción de la operación
        """
        filas_antes = len(df_antes)
        filas_despues = len(df_despues)
        
        if filas_antes != filas_despues:
            self.logger.warning(
                f"Cambio en número de filas durante {operacion}: "
                f"{filas_antes} → {filas_despues}"
            )
    
    def transformar_archivo(self, ruta_archivo: str, norm_dept_df: pd.DataFrame,
                          norm_tipo_df: pd.DataFrame, norm_planta_df: pd.DataFrame) -> pd.DataFrame:
        """
        Método principal de transformación de archivo
        
        Args:
            ruta_archivo: Ruta del archivo a transformar
            norm_dept_df: Base de normalización departamental
            norm_tipo_df: Base de normalización de tipos
            norm_planta_df: Base de normalización de plantas
            
        Returns:
            DataFrame transformado
            
        Raises:
            Exception: Si hay errores en la transformación
        """
        nombre_archivo = os.path.basename(ruta_archivo)
        self.logger.info(f"Iniciando transformación: {nombre_archivo}")
        
        try:
            # 1. Cargar archivo
            df = self.cargar_archivo_excel(ruta_archivo)
            
            # 2. Validar esquema
            columnas_faltantes = self.validador.validar_columnas_requeridas(df, nombre_archivo)
            if columnas_faltantes:
                raise Exception(f"Faltan columnas requeridas: {columnas_faltantes}")
            
            # 3. Agregar metadatos
            df['Source.Name'] = nombre_archivo
            
            # 4. Procesar identificadores
            df = self.procesador_ids.procesar_columnas_identificador(df)
            
            # # 5. Normalizar volumen
            # df = self.normalizar_volumen(df)
            
            # 6. Eliminar filas vacías
            df.dropna(how='all', inplace=True)
            
            # 7. Crear clave geográfica
            df = self.crear_clave_geografica(df)
            
            # 8. Aplicar normalizaciones
            df = self.aplicar_normalizacion_departamentos(df, norm_dept_df)
            df = self.aplicar_normalizacion_tipo_proveedor(df, norm_tipo_df)
            # df = self.crear_identificador_compuesto(df)
            # df = self.aplicar_normalizacion_planta(df, norm_planta_df)
            
            # 9. Calcular nombre archivo
            df["Nombre_Archivo"] = self.calcular_nombre_archivo(nombre_archivo)
            
            # 10. Reordenar columnas
            df = self._reordenar_columnas(df)
            
            # 11. Validar tipos de datos
            stats_validacion = self.validador.validar_tipos_datos(df)
            self.logger.debug(f"Estadísticas de validación: {stats_validacion}")
            
            self.logger.info(f"Transformación completada: {nombre_archivo} - {df.shape[0]} filas")
            return df
            
        except Exception as e:
            self.logger.error(f"Error transformando {nombre_archivo}: {str(e)}")
            raise
    
    def _reordenar_columnas(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Reordena columnas colocando metadatos al inicio
        
        Args:
            df: DataFrame a reordenar
            
        Returns:
            DataFrame con columnas reordenadas
        """
        columnas = list(df.columns)
        columnas_meta = ["Source.Name", "Nombre_Archivo"]
        
        # Remover columnas meta de la lista
        for col in columnas_meta:
            if col in columnas:
                columnas.remove(col)
        
        # Nuevo orden: metadatos + resto
        nuevo_orden = columnas_meta + columnas
        return df[nuevo_orden]

# ============================================================================
# CONSOLIDADOR PRINCIPAL
# ============================================================================

class ConsolidadorDatos:
    """Clase principal para consolidación de múltiples archivos"""
    
    def __init__(self, config: ConfiguracionAcopio):
        self.config = config
        self.logger = logging.getLogger(self.__class__.__name__)
        self.transformador = TransformadorArchivos(config)
        self.gestor_archivos = GestorArchivos()
        self.normalizador_codigos = NormalizadorCodigos()  # ← LÍNEA AGREGADA
    
    def procesar_archivos_paralelo(self, archivos: List[str], bases_normalizacion: Tuple) -> Tuple[List[pd.DataFrame], List[str]]:
        """
        Procesa archivos en paralelo para mejorar performance
        
        Args:
            archivos: Lista de rutas de archivos
            bases_normalizacion: Tupla con bases de normalización
            
        Returns:
            Tupla con (lista de DataFrames procesados, lista de errores)
        """
        norm_dept_df, norm_tipo_df, norm_planta_df = bases_normalizacion
        dataframes_procesados = []
        errores = []
        
        with ThreadPoolExecutor(max_workers=self.config.MAX_WORKERS) as executor:
            # Enviar tareas
            future_to_archivo = {
                executor.submit(
                    self.transformador.transformar_archivo,
                    archivo, norm_dept_df, norm_tipo_df, norm_planta_df
                ): archivo
                for archivo in archivos
            }
            
            # Recopilar resultados
            for future in as_completed(future_to_archivo):
                archivo = future_to_archivo[future]
                try:
                    df_resultado = future.result()
                    if df_resultado is not None and not df_resultado.empty:
                        dataframes_procesados.append(df_resultado)
                except Exception as e:
                    error_msg = f"{os.path.basename(archivo)} -> {str(e)}"
                    errores.append(error_msg)
                    self.logger.error(f"Error procesando {archivo}: {e}")
        
        self.logger.info(f"Procesamiento paralelo completado: {len(dataframes_procesados)} exitosos, {len(errores)} errores")
        return dataframes_procesados, errores
    
    def consolidar_dataframes(self, dataframes: List[pd.DataFrame]) -> pd.DataFrame:
        """
        Consolida lista de DataFrames de manera eficiente
        
        Args:
            dataframes: Lista de DataFrames a consolidar
            
        Returns:
            DataFrame consolidado
        """
        if not dataframes:
            raise Exception("No hay DataFrames para consolidar")
        
        self.logger.info(f"Consolidando {len(dataframes)} DataFrames")
        
        # Consolidación eficiente por chunks si hay muchos DataFrames
        if len(dataframes) > 10:
            resultado = pd.DataFrame()
            chunk_size = 10
            
            for i in range(0, len(dataframes), chunk_size):
                chunk = dataframes[i:i + chunk_size]
                df_chunk = pd.concat(chunk, ignore_index=True)
                resultado = pd.concat([resultado, df_chunk], ignore_index=True)
                
                self.logger.debug(f"Procesado chunk {i//chunk_size + 1}")
        else:
            resultado = pd.concat(dataframes, ignore_index=True)
        
        self.logger.info(f"Consolidación completada: {resultado.shape[0]} filas totales")
        return resultado
    
    def aplicar_normalizacion_identificador(self, df: pd.DataFrame, 
                                      norm_ident_df: pd.DataFrame) -> pd.DataFrame:
        """
        Aplica normalización de identificadores de manera vectorizada
        VERSIÓN CORREGIDA: Elimina el problema del .0 en códigos
    
        Args:
            df: DataFrame consolidado
            norm_ident_df: Base de normalización de identificadores
        
        Returns:
        DataFrame con normalización de identificadores aplicada
        """
        if norm_ident_df.empty:
            raise Exception("Base de normalización de identificadores vacía")
    
        # Validar columnas requeridas
        cols_requeridas = ["BUSQ_IDENTIFICADOR", "REF_CODIGO_SIT", "REF_DEPARTAMENTO", "REF_MUNICIPIO"]
        for col in cols_requeridas:
            if col not in norm_ident_df.columns:
                raise Exception(f"Columna '{col}' faltante en normalización de identificadores")
    
        # CORRECCIÓN: Crear copia y limpiar códigos ANTES de convertir a string
            norm_ident_df_corregido = norm_ident_df.copy()
    
        # Limpiar específicamente REF_CODIGO_SIT para eliminar .0
            norm_ident_df_corregido["REF_CODIGO_SIT"] = self.normalizador_codigos.limpiar_columna_codigos(
            norm_ident_df_corregido["REF_CODIGO_SIT"]
        )
    
        # También limpiar CÓDIGO DE PREDIO en el DataFrame principal
            if "CÓDIGO DE PREDIO" in df.columns:
                df["CÓDIGO DE PREDIO"] = self.normalizador_codigos.limpiar_columna_codigos(
                    df["CÓDIGO DE PREDIO"]
                )
    
        # Convertir a string DESPUÉS de la limpieza
            for col in cols_requeridas:
                norm_ident_df_corregido[col] = norm_ident_df_corregido[col].astype(str)
    
        # Realizar merge
        clave_identificador = "IDGANADERO|GANADERO|NOMBRE DELPREDIO|DEMARTAMENTO|MUNICIPIO"
        df_merged = df.merge(
            norm_ident_df_corregido,
            how="left",
            left_on=clave_identificador,
            right_on="BUSQ_IDENTIFICADOR",
            suffixes=("", "_normident")
        )
    
        # Aplicar normalizaciones con fallback (ahora sin .0)
        df_merged["CÓDIGO DE PREDIO NormalizarIdentificador"] = (
            df_merged["REF_CODIGO_SIT"].fillna(df_merged["CÓDIGO DE PREDIO"])
        )
        df_merged["DEPARTAMENTO_predio_norm NormalizarIdentificador"] = (
            df_merged["REF_DEPARTAMENTO"].fillna(df_merged["DEPARTAMENTO_predio_norm"])
        )
        df_merged["MUNICIPIO_predio_norm NormalizarIdentificador"] = (
            df_merged["REF_MUNICIPIO"].fillna(df_merged["MUNICIPIO_predio_norm"])
        )
    
        # Limpiar columnas auxiliares
        columnas_limpiar = ["BUSQ_IDENTIFICADOR", "REF_CODIGO_SIT", "REF_DEPARTAMENTO", "REF_MUNICIPIO"]
        df_merged.drop(columns=columnas_limpiar, inplace=True, errors='ignore')
    
        self.logger.info("Normalización de identificadores aplicada (códigos corregidos)")
        return df_merged
    
    

# ============================================================================
# GESTOR DE SALIDA
# ============================================================================

class GestorSalida:
    """Gestor para escritura de archivos de salida"""
    
    def __init__(self, config: ConfiguracionAcopio):
        self.config = config
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def guardar_resultados(self, df_principal: pd.DataFrame, 
                          df_duplicados: pd.DataFrame, 
                          directorio_salida: str, 
                          nombre_base: str) -> str:
        """
        Guarda resultados en formato óptimo según tamaño
        
        Args:
            df_principal: DataFrame principal sin duplicados
            df_duplicados: DataFrame con duplicados eliminados
            directorio_salida: Directorio de salida
            nombre_base: Nombre base para archivos
            
        Returns:
            Mensaje con información de archivos generados
        """
        fecha_str = datetime.now().strftime("%Y%m%d")
        
        if len(df_principal) > self.config.MAX_EXCEL_ROWS:
            return self._guardar_como_csv(df_principal, df_duplicados, directorio_salida, nombre_base, fecha_str)
        else:
            return self._guardar_como_excel(df_principal, df_duplicados, directorio_salida, nombre_base, fecha_str)
    
    def _guardar_como_excel(self, df_principal: pd.DataFrame, 
                           df_duplicados: pd.DataFrame,
                           directorio: str, nombre_base: str, fecha: str) -> str:
        """Guarda resultados en formato Excel"""
        archivo_salida = os.path.join(directorio, f"{nombre_base}_consolidado_{fecha}.xlsx")
        
        with pd.ExcelWriter(archivo_salida, engine="openpyxl") as writer:
            df_principal.to_excel(writer, sheet_name="Consolidado", index=False)
            df_duplicados.to_excel(writer, sheet_name="DuplicadosEliminados", index=False)
        
        mensaje = f"Resultado consolidado guardado en Excel:\n{archivo_salida}\n\n"
        mensaje += "Los duplicados eliminados se encuentran en la hoja 'DuplicadosEliminados'."
        
        self.logger.info(f"Archivo Excel guardado: {archivo_salida}")
        return mensaje
    
    def _guardar_como_csv(self, df_principal: pd.DataFrame, 
                         df_duplicados: pd.DataFrame,
                         directorio: str, nombre_base: str, fecha: str) -> str:
        """Guarda resultados en formato CSV"""
        archivo_principal = os.path.join(directorio, f"{nombre_base}_consolidado_{fecha}.csv")
        archivo_duplicados = os.path.join(directorio, f"{nombre_base}_duplicados_eliminados_{fecha}.csv")
        
        df_principal.to_csv(archivo_principal, sep="|", index=False, quoting=1, encoding='utf-8')
        df_duplicados.to_csv(archivo_duplicados, sep="|", index=False, quoting=1, encoding='utf-8')
        
        mensaje = f"El resultado excede el límite de Excel. Guardado como CSV:\n{archivo_principal}\n\n"
        mensaje += f"Duplicados eliminados guardados en:\n{archivo_duplicados}"
        
        self.logger.info(f"Archivos CSV guardados: {archivo_principal}, {archivo_duplicados}")
        return mensaje
    
    def guardar_log_errores(self, errores: List[str], directorio: str, nombre_base: str) -> Optional[str]:
        """
        Guarda log de errores si existen
        
        Args:
            errores: Lista de mensajes de error
            directorio: Directorio de salida
            nombre_base: Nombre base para archivo
            
        Returns:
            Ruta del archivo de errores o None
        """
        if not errores:
            return None
        
        fecha_str = datetime.now().strftime("%Y%m%d")
        archivo_errores = os.path.join(directorio, f"{nombre_base}_errores_consolidacion_{fecha_str}.txt")
        
        with open(archivo_errores, "w", encoding="utf-8") as f:
            for error in errores:
                f.write(error + "\n")
        
        self.logger.info(f"Log de errores guardado: {archivo_errores}")
        return archivo_errores

# ============================================================================
# INTERFAZ DE USUARIO
# ============================================================================

class InterfazUsuario:
    """Interfaz gráfica optimizada para el sistema"""
    
    def __init__(self):
        self.root = tk.Tk()
        self.root.withdraw()
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def seleccionar_directorio(self, titulo: str) -> str:
        """
        Selecciona directorio mediante diálogo
        
        Args:
            titulo: Título del diálogo
            
        Returns:
            Ruta del directorio seleccionado
        """
        directorio = filedialog.askdirectory(title=titulo)
        if directorio:
            self.logger.info(f"Directorio seleccionado: {directorio}")
        return directorio
    
    def seleccionar_archivo_excel(self, titulo: str) -> str:
        """
        Selecciona archivo Excel mediante diálogo
        
        Args:
            titulo: Título del diálogo
            
        Returns:
            Ruta del archivo seleccionado
        """
        archivo = filedialog.askopenfilename(
            title=titulo,
            filetypes=[("Archivos Excel", "*.xlsx")]
        )
        if archivo:
            self.logger.info(f"Archivo seleccionado: {os.path.basename(archivo)}")
        return archivo
    
    def mostrar_progreso(self, total_archivos: int):
        """
        Crea ventana de progreso
        
        Args:
            total_archivos: Número total de archivos a procesar
            
        Returns:
            Tupla con (ventana, label, progressbar)
        """
        ventana_progreso = tk.Toplevel()
        ventana_progreso.title("Progreso de Consolidación")
        ventana_progreso.geometry("400x120")
        
        label_progreso = tk.Label(ventana_progreso, text="Iniciando consolidación...")
        label_progreso.pack(padx=10, pady=10)
        
        barra_progreso = ttk.Progressbar(
            ventana_progreso, 
            orient="horizontal", 
            length=350, 
            mode="determinate"
        )
        barra_progreso.pack(padx=10, pady=10)
        barra_progreso["maximum"] = total_archivos
        
        return ventana_progreso, label_progreso, barra_progreso
    
    def mostrar_mensaje(self, titulo: str, mensaje: str, tipo: str = "info"):
        """
        Muestra mensaje al usuario
        
        Args:
            titulo: Título del mensaje
            mensaje: Contenido del mensaje
            tipo: Tipo de mensaje (info, warning, error)
        """
        if tipo == "error":
            messagebox.showerror(titulo, mensaje)
        elif tipo == "warning":
            messagebox.showwarning(titulo, mensaje)
        else:
            messagebox.showinfo(titulo, mensaje)

# ============================================================================
# CONTROLADOR PRINCIPAL
# ============================================================================

def main():
    """Función principal del sistema de consolidación optimizado"""
    
    # Configurar logging
    configurar_logging()
    logger = logging.getLogger("SistemaConsolidacion")
    
    try:
        logger.info("=== INICIANDO SISTEMA DE CONSOLIDACIÓN OPTIMIZADO ===")
        
        # Inicializar componentes
        config = ConfiguracionAcopio()
        interfaz = InterfazUsuario()
        consolidador = ConsolidadorDatos(config)
        gestor_salida = GestorSalida(config)
        gestor_archivos = GestorArchivos()
        
        # 1. Seleccionar directorio de archivos
        directorio_archivos = interfaz.seleccionar_directorio(
            "Selecciona la carpeta de archivos a consolidar"
        )
        if not directorio_archivos:
            interfaz.mostrar_mensaje("Error", "No se seleccionó carpeta.", "error")
            return
        
        # 2. Cargar bases de normalización
        logger.info("Cargando bases de normalización...")
        
        # Base departamental
        ruta_norm_dept = interfaz.seleccionar_archivo_excel(
            "Selecciona la base de NormalizarDeptMun"
        )
        if not ruta_norm_dept:
            interfaz.mostrar_mensaje("Error", "No se seleccionó base departamental.", "error")
            return
        norm_dept_df = pd.read_excel(ruta_norm_dept)
        
        # Base tipo proveedor
        ruta_norm_tipo = interfaz.seleccionar_archivo_excel(
            "Selecciona la base de NormalizarTipoProveedor"
        )
        if not ruta_norm_tipo:
            interfaz.mostrar_mensaje("Error", "No se seleccionó base de tipos.", "error")
            return
        norm_tipo_df = pd.read_excel(ruta_norm_tipo)
        
        # Base tipo planta
        ruta_norm_planta = interfaz.seleccionar_archivo_excel(
            "Selecciona la base de NormalizarTipoPlanta"
        )
        if not ruta_norm_planta:
            interfaz.mostrar_mensaje("Error", "No se seleccionó base de plantas.", "error")
            return
        norm_planta_df = pd.read_excel(ruta_norm_planta)
        
              
        # 3. Obtener archivos a procesar
        archivos_excel = gestor_archivos.obtener_archivos_excel(directorio_archivos)
        if not archivos_excel:
            interfaz.mostrar_mensaje("Información", "No se encontraron archivos Excel válidos.")
            return
        
        # 4. Configurar interfaz de progreso
        ventana_progreso, label_progreso, barra_progreso = interfaz.mostrar_progreso(len(archivos_excel))
        
        try:
            # 5. Procesar archivos en paralelo
            label_progreso.config(text="Procesando archivos...")
            ventana_progreso.update()
            
            bases_normalizacion = (norm_dept_df, norm_tipo_df, norm_planta_df)
            dataframes_procesados, errores = consolidador.procesar_archivos_paralelo(
                archivos_excel, bases_normalizacion
            )
            
            if not dataframes_procesados:
                interfaz.mostrar_mensaje("Información", "No se procesaron archivos válidos.")
                return
            
            # 6. Consolidar DataFrames
            label_progreso.config(text="Consolidando datos...")
            ventana_progreso.update()
            
            df_consolidado = consolidador.consolidar_dataframes(dataframes_procesados)
            
            # 7. Reemplazar columnas originales por las normalizadas
            campos_reemplazo = [
                ("DEPARTAMENTO DEL PREDIO", "DEPARTAMENTO_predio_norm"),
                ("MUNICIPIO DEL PREDIO", "MUNICIPIO_predio_norm"),
                ("TIPO DE PROVEEDOR", "TIPO DE PROVEEDOR_norm")  # Ajusta el nombre si es diferente
            ]

            for original, normalizado in campos_reemplazo:
                if normalizado in df_consolidado.columns:
                    df_consolidado[original] = df_consolidado[normalizado]


            # 9. Guardar resultados
            label_progreso.config(text="Guardando resultados...")
            ventana_progreso.update()
            
            nombre_carpeta = os.path.basename(directorio_archivos)
            
            
            # 10. Guardar log de errores si existen
            archivo_errores = gestor_salida.guardar_log_errores(
                errores, directorio_archivos, nombre_carpeta
            )
            
            if archivo_errores:
                mensaje_salida += f"\n\nSe encontraron errores en {len(errores)} archivo(s). "
                mensaje_salida += f"Consulta el log:\n{archivo_errores}"
            
            # 11. Mostrar resultado final
            interfaz.mostrar_mensaje("Proceso Finalizado", mensaje_salida)
            
            logger.info(f"=== CONSOLIDACIÓN COMPLETADA EXITOSAMENTE ===")
            logger.info(f"Archivos procesados: {len(dataframes_procesados)}")
            logger.info(f"Filas consolidadas: {len(df_final)}")
            logger.info(f"Duplicados eliminados: {len(df_eliminados)}")
            
        finally:
            ventana_progreso.destroy()
            
    except Exception as e:
        logger.error(f"Error crítico en el sistema: {str(e)}", exc_info=True)
        messagebox.showerror("Error Crítico", f"Error inesperado: {str(e)}")
    
    finally:
        logger.info("=== FINALIZANDO SISTEMA DE CONSOLIDACIÓN ===")

if __name__ == "__main__":
    main()
