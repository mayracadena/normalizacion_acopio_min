"""
SISTEMA DE PROCESAMIENTO INDIVIDUAL DE DATOS DE ACOPIO LÁCTEO - VERSIÓN SIMPLIFICADA
====================================================================

Módulo simplificado para procesamiento y normalización individual de datos de acopio de leche cruda.
Solo aplica normalizaciones a departamento, municipio y tipo proveedor.
Sobrescribe archivos originales, elimina columnas especificadas, y corrige aumento de filas.

Autor: Sistema Simplificado
Versión: 8.5 (Procesamiento Individual con Corrección de Filas Duplicadas)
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
from dataclasses import dataclass
from typing import List, Tuple

# ============================================================================
# CONFIGURACIÓN DEL SISTEMA
# ============================================================================

@dataclass
class ConfiguracionAcopio:
    """Configuración simplificada del sistema"""
    
    MAX_WORKERS: int = 4
    HOJA_OBJETIVO: str = "REG. LIQUIDACIÓN LECHE"
    
    REQUIRED_HEADERS: List[str] = None
    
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
# CONFIGURACIÓN DE LOGGING SIMPLIFICADA
# ============================================================================

def configurar_logging() -> None:
    """Configura logging simplificado solo a consola"""
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[logging.StreamHandler()]
    )

# ============================================================================
# CLASES DE NORMALIZACIÓN
# ============================================================================

class NormalizadorTexto:
    """Clase para normalización de texto"""
    
    @staticmethod
    def eliminar_acentos(texto: str) -> str:
        if pd.isna(texto):
            return ""
        texto_nfd = unicodedata.normalize('NFD', str(texto))
        return re.sub(r'[\u0300-\u036f]', '', texto_nfd)
    
    @staticmethod
    def normalizar_texto_completo(texto: str) -> str:
        if pd.isna(texto):
            return ""
        texto = str(texto).strip().replace('_', ' ')
        texto = NormalizadorTexto.eliminar_acentos(texto)
        return texto.upper()

class ValidadorEsquema:
    """Validador simplificado de esquemas"""
    
    def __init__(self, config: ConfiguracionAcopio):
        self.config = config
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def validar_columnas_requeridas(self, df: pd.DataFrame, archivo: str) -> List[str]:
        columnas_faltantes = [col for col in self.config.REQUIRED_HEADERS if col not in df.columns]
        if columnas_faltantes:
            self.logger.warning(f"Archivo {archivo}: Faltan columnas {columnas_faltantes}")
        return columnas_faltantes

class GestorArchivos:
    """Gestor simplificado para archivos"""
    
    def __init__(self):
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def es_archivo_oculto(self, ruta_archivo: str) -> bool:
        try:
            attrs = ctypes.windll.kernel32.GetFileAttributesW(ruta_archivo)
            if attrs == -1:
                return False
            return bool(attrs & 0x02)  # FILE_ATTRIBUTE_HIDDEN
        except Exception as e:
            self.logger.error(f"Error verificando archivo oculto {ruta_archivo}: {e}")
            return False
    
    def obtener_archivos_excel(self, directorio: str) -> List[str]:
        patron = os.path.join(directorio, "*.xlsx")
        archivos = glob.glob(patron)
        archivos_validos = [archivo for archivo in archivos if not self.es_archivo_oculto(archivo)]
        self.logger.info(f"Encontrados {len(archivos_validos)} archivos válidos")
        return archivos_validos

class ProcesadorIdentificadores:
    """Procesador para identificadores"""
    
    def __init__(self):
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def limpiar_identificador(self, identificador: any) -> int:
        if pd.isna(identificador):
            return 0
        id_str = str(identificador).strip()
        id_limpio = re.sub(r'[,\-\s]', '', id_str)
        try:
            return int(float(id_limpio))
        except (ValueError, TypeError):
            self.logger.warning(f"No se pudo convertir identificador: {identificador}")
            return 0
    
    def procesar_columnas_identificador(self, df: pd.DataFrame) -> pd.DataFrame:
        columnas_nit = [
            "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
            "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
        ]
        for col in columnas_nit:
            if col in df.columns:
                df[col] = df[col].apply(self.limpiar_identificador)
        return df

# ============================================================================
# PROCESADOR PRINCIPAL
# ============================================================================

class TransformadorArchivos:
    """Transformador simplificado para archivos individuales"""
    
    def __init__(self, config: ConfiguracionAcopio):
        self.config = config
        self.logger = logging.getLogger(self.__class__.__name__)
        self.validador = ValidadorEsquema(config)
        self.procesador_ids = ProcesadorIdentificadores()
        self.normalizador = NormalizadorTexto()
    
    def cargar_archivo_excel(self, ruta_archivo: str) -> pd.DataFrame:
        try:
            with pd.ExcelFile(ruta_archivo) as xls:
                if self.config.HOJA_OBJETIVO not in xls.sheet_names:
                    raise Exception(f"La hoja '{self.config.HOJA_OBJETIVO}' no existe")
                df = pd.read_excel(ruta_archivo, sheet_name=self.config.HOJA_OBJETIVO)
                return df
        except Exception as e:
            raise Exception(f"Error cargando {ruta_archivo}: {str(e)}")
    
    def crear_clave_geografica(self, df: pd.DataFrame) -> pd.DataFrame:
        df["DEPARTAMENTO DEL PREDIO"] = df["DEPARTAMENTO DEL PREDIO"].fillna("DESCONOCIDO").astype(str).str.strip().str.upper()
        df["MUNICIPIO DEL PREDIO"] = df["MUNICIPIO DEL PREDIO"].fillna("DESCONOCIDO").astype(str).str.strip().str.upper()
        df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"] = df["DEPARTAMENTO DEL PREDIO"] + "/" + df["MUNICIPIO DEL PREDIO"]
        df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"] = df["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"].apply(self.normalizador.normalizar_texto_completo)
        return df
    
    def aplicar_normalizacion_departamentos(self, df: pd.DataFrame, norm_dept_df: pd.DataFrame) -> pd.DataFrame:
        if norm_dept_df.empty:
            raise Exception("Base de normalización departamental vacía")
        if "DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO" in norm_dept_df.columns:
            norm_dept_df["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"] = norm_dept_df["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"].astype(str).apply(self.normalizador.normalizar_texto_completo)
        
        filas_antes = len(df)
        df_merged = df.merge(norm_dept_df, left_on="DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO", right_on="DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO", how="left")
        filas_despues = len(df_merged)
        
        if filas_antes != filas_despues:
            # Identificar claves que generan múltiples coincidencias
            claves_multiples = df_merged[df_merged.duplicated(subset=df.columns, keep=False)]["DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO"].unique()
            self.logger.warning(f"Aumento de filas en normalización departamental: {filas_antes} -> {filas_despues}. Claves problemáticas: {claves_multiples}")
            # Mantener solo la primera coincidencia para cada fila original
            df_merged = df_merged.drop_duplicates(subset=df.columns, keep='first')
            self.logger.info(f"Filas restauradas a {len(df_merged)} después de eliminar duplicados post-merge")
        
        return df_merged
    
    def aplicar_normalizacion_tipo_proveedor(self, df: pd.DataFrame, norm_tipo_df: pd.DataFrame) -> pd.DataFrame:
        if norm_tipo_df.empty:
            raise Exception("Base de normalización de tipos vacía")
        col_tipo = "TIPO DE PROVEEDOR"
        if col_tipo not in df.columns:
            raise Exception(f"Columna '{col_tipo}' no encontrada")
        df[col_tipo] = df[col_tipo].fillna("DESCONOCIDO").astype(str)
        filas_antes = len(df)
        df_merged = df.merge(norm_tipo_df, on=col_tipo, how="left")
        filas_despues = len(df_merged)
        
        if filas_antes != filas_despues:
            # Identificar claves que generan múltiples coincidencias
            claves_multiples = df_merged[df_merged.duplicated(subset=df.columns, keep=False)][col_tipo].unique()
            self.logger.warning(f"Aumento de filas en normalización tipo proveedor: {filas_antes} -> {filas_despues}. Claves problemáticas: {claves_multiples}")
            # Mantener solo la primera coincidencia para cada fila original
            df_merged = df_merged.drop_duplicates(subset=df.columns, keep='first')
            self.logger.info(f"Filas restauradas a {len(df_merged)} después de eliminar duplicados post-merge")
        
        return df_merged
    
    def transformar_archivo(self, ruta_archivo: str, norm_dept_df: pd.DataFrame, norm_tipo_df: pd.DataFrame) -> pd.DataFrame:
        nombre_archivo = os.path.basename(ruta_archivo)
        self.logger.info(f"Procesando: {nombre_archivo}")
        try:
            df = self.cargar_archivo_excel(ruta_archivo)
            columnas_faltantes = self.validador.validar_columnas_requeridas(df, nombre_archivo)
            if columnas_faltantes:
                raise Exception(f"Faltan columnas: {columnas_faltantes}")
            df['Source.Name'] = nombre_archivo
            df = self.procesador_ids.procesar_columnas_identificador(df)
            df.dropna(how='all', inplace=True)
            df = self.crear_clave_geografica(df)
            df = self.aplicar_normalizacion_departamentos(df, norm_dept_df)
            df = self.aplicar_normalizacion_tipo_proveedor(df, norm_tipo_df)
            
            # Reemplazar columnas originales por normalizadas
            campos_reemplazo = [
                ("DEPARTAMENTO DEL PREDIO", "DEPARTAMENTO_predio_norm"),
                ("MUNICIPIO DEL PREDIO", "MUNICIPIO_predio_norm"),
                ("TIPO DE PROVEEDOR", "TIPO DE PROVEEDOR_norm")
            ]
            for original, normalizado in campos_reemplazo:
                if normalizado in df.columns:
                    df[original] = df[normalizado]
            
            # Eliminar columnas especificadas
            columnas_eliminar = [
                "Source.Name",
                "DEPARTAMENTO PREDIO/ MUNICIPIO PREDIO",
                "DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO",
                "Códdvpola DEPARTAMENTO",
                "DEPARTAMENTO_predio_norm",
                "Códdvpola MUNICIPIO",
                "MUNICIPIO_predio_norm",
                "Tipo_municipio",
                "CORECCION TIPO DE PROVEEDOR"
            ]
            df = df.drop(columns=columnas_eliminar, errors='ignore')
            
            return df
        except Exception as e:
            self.logger.error(f"Error en {nombre_archivo}: {str(e)}")
            raise

# ============================================================================
# PROCESADOR DE DATOS
# ============================================================================

class ProcesadorDatos:
    """Procesador simplificado para archivos individuales"""
    
    def __init__(self, config: ConfiguracionAcopio):
        self.config = config
        self.logger = logging.getLogger(self.__class__.__name__)
        self.transformador = TransformadorArchivos(config)
        self.gestor_archivos = GestorArchivos()
    
    def procesar_archivos_paralelo(self, archivos: List[str], norm_dept_df: pd.DataFrame, norm_tipo_df: pd.DataFrame) -> List[Tuple[str, pd.DataFrame]]:
        resultados = []
        with ThreadPoolExecutor(max_workers=self.config.MAX_WORKERS) as executor:
            future_to_archivo = {executor.submit(self.transformador.transformar_archivo, archivo, norm_dept_df, norm_tipo_df): archivo for archivo in archivos}
            for future in as_completed(future_to_archivo):
                archivo = future_to_archivo[future]
                try:
                    df = future.result()
                    if df is not None and not df.empty:
                        resultados.append((archivo, df))
                except Exception:
                    pass  # Ignorar errores, continuar
        return resultados

# ============================================================================
# GESTOR DE SALIDA SIMPLIFICADO
# ============================================================================

class GestorSalida:
    """Gestor para sobrescribir archivos"""
    
    def __init__(self, config: ConfiguracionAcopio):
        self.config = config
        self.logger = logging.getLogger(self.__class__.__name__)
    
    def sobrescribir_archivo(self, df: pd.DataFrame, ruta_archivo: str):
        with pd.ExcelWriter(ruta_archivo, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df.to_excel(writer, sheet_name=self.config.HOJA_OBJETIVO, index=False)
        self.logger.info(f"Sobrescrito: {os.path.basename(ruta_archivo)}")

# ============================================================================
# INTERFAZ DE USUARIO SIMPLIFICADA
# ============================================================================

class InterfazUsuario:
    """Interfaz gráfica simplificada"""
    
    def __init__(self):
        self.root = tk.Tk()
        self.root.withdraw()
    
    def seleccionar_directorio(self, titulo: str) -> str:
        return filedialog.askdirectory(title=titulo)
    
    def seleccionar_archivo_excel(self, titulo: str) -> str:
        return filedialog.askopenfilename(title=titulo, filetypes=[("Archivos Excel", "*.xlsx")])
    
    def mostrar_progreso(self, total_archivos: int):
        ventana = tk.Toplevel()
        ventana.title("Progreso")
        ventana.geometry("300x100")
        label = tk.Label(ventana, text="Procesando...")
        label.pack(pady=10)
        barra = ttk.Progressbar(ventana, length=250, mode="determinate")
        barra.pack(pady=10)
        barra["maximum"] = total_archivos
        return ventana, label, barra
    
    def mostrar_mensaje(self, titulo: str, mensaje: str):
        messagebox.showinfo(titulo, mensaje)

# ============================================================================
# CONTROLADOR PRINCIPAL
# ============================================================================

def main():
    configurar_logging()
    logger = logging.getLogger("SistemaSimplificado")
    try:
        config = ConfiguracionAcopio()
        interfaz = InterfazUsuario()
        procesador = ProcesadorDatos(config)
        gestor_salida = GestorSalida(config)
        gestor_archivos = GestorArchivos()
        
        directorio_archivos = interfaz.seleccionar_directorio("Selecciona carpeta de archivos")
        if not directorio_archivos:
            return
        
        ruta_norm_dept = interfaz.seleccionar_archivo_excel("Selecciona NormalizarDeptMun")
        if not ruta_norm_dept:
            return
        norm_dept_df = pd.read_excel(ruta_norm_dept)
        # Validar y eliminar duplicados en la base de normalización de departamentos
        if "DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO" in norm_dept_df.columns:
            value_counts = norm_dept_df["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"].value_counts()
            duplicados = value_counts[value_counts > 1]
            if not duplicados.empty:
                logger.warning(f"Duplicados en norm_dept_df: {duplicados.to_dict()}")
                norm_dept_df = norm_dept_df.drop_duplicates(subset=["DEPARTAMEN_PREDIO/MUNICIPIO_PREDIO"], keep='first')
                logger.info(f"Eliminados duplicados en norm_dept_df. Filas restantes: {len(norm_dept_df)}")
        
        ruta_norm_tipo = interfaz.seleccionar_archivo_excel("Selecciona NormalizarTipoProveedor")
        if not ruta_norm_tipo:
            return
        norm_tipo_df = pd.read_excel(ruta_norm_tipo)
        # Validar y eliminar duplicados en la base de normalización de tipo proveedor
        if "TIPO DE PROVEEDOR" in norm_tipo_df.columns:
            value_counts = norm_tipo_df["TIPO DE PROVEEDOR"].value_counts()
            duplicados = value_counts[value_counts > 1]
            if not duplicados.empty:
                logger.warning(f"Duplicados en norm_tipo_df: {duplicados.to_dict()}")
                norm_tipo_df = norm_tipo_df.drop_duplicates(subset=["TIPO DE PROVEEDOR"], keep='first')
                logger.info(f"Eliminados duplicados en norm_tipo_df. Filas restantes: {len(norm_tipo_df)}")
        
        archivos_excel = gestor_archivos.obtener_archivos_excel(directorio_archivos)
        if not archivos_excel:
            interfaz.mostrar_mensaje("Información", "No hay archivos Excel válidos.")
            return
        
        ventana, label, barra = interfaz.mostrar_progreso(len(archivos_excel))
        
        try:
            resultados = procesador.procesar_archivos_paralelo(archivos_excel, norm_dept_df, norm_tipo_df)
            
            for i, (ruta, df) in enumerate(resultados):
                gestor_salida.sobrescribir_archivo(df, ruta)
                barra["value"] = i + 1
                ventana.update()
            
            interfaz.mostrar_mensaje("Finalizado", "Procesamiento completado.")
        
        finally:
            ventana.destroy()
    
    except Exception as e:
        logger.error(f"Error: {str(e)}")

if __name__ == "__main__":
    main()