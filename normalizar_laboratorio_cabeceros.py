import os
import glob
import logging
import pandas as pd
import unicodedata
import re
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
from typing import List, Dict, Tuple
import traceback
from openpyxl import load_workbook


# Encabezados de referencia (sin cambios)
REFERENCE_HEADERS = [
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

# Columnas obligatorias para filas
COLUMNAS_OBLIGATORIAS = [
    "COMPROBANTE DE PAGO",
    "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
    "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
    "RECUENTO DE RCS/ML X 1000"
]

def validar_columnas_condiciones(data: pd.DataFrame, archivo: str):
    """Validación de rangos y condiciones específicas de columnas."""
    errores = []
    
    # Rango permitido para cada columna, con tolerancia al 0.
    rangos = {
        'RESULTADOS ANÁLISIS DE CALIDAD PROTEÍNA (%)': (2.7, 4.2),
        'RESULTADOS ANÁLISIS DE CALIDAD GRASA (%)': (2.9, 4.4),
        'RESULTADOS ANÁLISIS DE CALIDAD SÓLIDOS TOTALES (%)': (9.9, 15.5),
        'RESULTADOS ANÁLISIS UFC/ML X 1000': (0, 40000),
        'RECUENTO DE RCS/ML X 1000': (0, 1000)
    }

    for col, (minv, maxv) in rangos.items():
        if col in data.columns:
            for idx, v in data[col].items():
                if pd.isna(v): 
                    continue
                try:
                    v_float = float(v)
                    if v_float != 0 and not (minv <= v_float <= maxv):
                        errores.append((archivo, col, f'Fila {idx + 2}', f'Valor {v_float} fuera del rango permitido: 0 o entre {minv} y {maxv}'))
                except (ValueError, TypeError):
                    errores.append((archivo, col, f'Fila {idx + 2}', f'Valor no numérico: {v}'))

    # cert_cols = [
    #     'CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)',
    #     'CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)',
    #     'HATO CERTIFICADO EN BPG ($/LT)',
        
    # ]
    
    # for col in cert_cols:
    #     if col in data.columns:
    #         for idx, v in data[col].items():
    #             if pd.isna(v): 
    #                 continue
    #             try:
    #                 v_float = float(v)
    #                 if v_float != 0 and v_float < 14.5:
    #                     errores.append((archivo, col, f'Fila {idx + 2}', f'Valor {v_float} inválido. Debe ser 0 o mayor o igual a 14.5'))
    #             except (ValueError, TypeError):
    #                 errores.append((archivo, col, f'Fila {idx + 2}', f'Valor no numérico: {v}'))

    
    return errores

# FUNCIÓN ADICIONAL para normalizar fechas individuales (agregar al código):
def normalizar_periodo_liquidado(data: pd.DataFrame, archivo: str, gestor_logs) -> tuple:
    """
    Normaliza el campo PERIODO LIQUIDADO a formato: dd-mm-aaaa a dd-mm-aaaa
    """
    errores_periodo = []
    columna = 'PERIODO LIQUIDADO'
    
    if columna not in data.columns:
        return data, errores_periodo
    
    def normalizar_fecha_individual(fecha_str: str) -> str:
        """Normaliza una fecha individual a formato dd-mm-aaaa"""
        if not fecha_str:
            return ""
        
        # Limpiar espacios extra
        fecha_str = fecha_str.strip()
        fecha_str = re.sub(r'[().]', '', str(fecha_str))
        # Patrones de fecha posibles
        patrones = [
            r'(\d{1,2})[/-](\d{1,2})[/-](\d{4})',  # d/m/aaaa o dd/mm/aaaa o d-m-aaaa
            r'(\d{1,2})[/-](\d{1,2})[/-](\d{2})',  # d/m/aa o dd/mm/aa (año de 2 dígitos)
            r'(\d{4})[/-](\d{1,2})[/-](\d{1,2})',  # aaaa/mm/dd o aaaa-mm-dd    
        ]
        
        for patron in patrones:
            match = re.match(patron, fecha_str)
            if match:
                grupos = match.groups()
                
                # Si el primer grupo tiene 4 dígitos, es el año (formato aaaa-mm-dd)
                if len(grupos[0]) == 4:
                    año, mes, dia = grupos
                else:
                    # Formato normal dd/mm/aaaa o dd/mm/aa
                    dia, mes, año = grupos
                    
                    # Si el año tiene solo 2 dígitos, convertir a 4 dígitos
                    if len(año) == 2:
                        año_int = int(año)
                        # Asumimos que años 00-30 son 2000-2030, y 31-99 son 1931-1999
                        if año_int <= 30:
                            año = f"20{año}"
                        else:
                            año = f"19{año}"
                
                # Validar que sea una fecha válida
                try:
                    datetime(int(año), int(mes), int(dia))
                    return f"{dia.zfill(2)}-{mes.zfill(2)}-{año}"
                except ValueError:
                    continue
        
        return ""
    
    def normalizar_periodo_completo(valor: str) -> tuple:
        """Normaliza un período completo"""
        if pd.isna(valor) or not isinstance(valor, str):
            return "", True
        
        valor = str(valor).strip()
        
        # Patrones para diferentes formatos de período (en orden de especificidad)
        patrones_periodo = [
             # Formato específico: dd-mm-aaaa-A-dd-mm-aaaa
            r'(\d{1,2}-\d{1,2}-\d{4})\s*-\s*[aA]\s*-\s*(\d{1,2}-\d{1,2}-\d{4})',
            # Formato: aaaa/m/d - aaaa/m/d (con guión como separador)
            r'(\d{4}/\d{1,2}/\d{1,2})\s*-\s*(\d{4}/\d{1,2}/\d{1,2})',
            # Formato: fecha-A-fecha (con guiones como separadores)
            r'([^-A]+?)-[aA]-([^-A]+)',
            # Formato: fecha A/AL fecha (más genérico)
            r'([^aA]+?)\s+[aA][lL]?\s+([^aA]+)',
            # Formato: fecha-fecha (sin separador explícito 'a')
            r'(\d{1,2}[/-]\d{1,2}[/-]\d{4})\s*-\s*(\d{1,2}[/-]\d{1,2}[/-]\d{4})',
        ]
        
        for patron in patrones_periodo:
            match = re.search(patron, valor, re.IGNORECASE)
            if match:
                fecha1_str = match.group(1).strip()
                fecha2_str = match.group(2).strip()
                
                fecha1_norm = normalizar_fecha_individual(fecha1_str)
                fecha2_norm = normalizar_fecha_individual(fecha2_str)
                
                if fecha1_norm and fecha2_norm:
                    # Verificar que la fecha inicial sea menor que la final
                    try:
                        fecha1_dt = datetime.strptime(fecha1_norm, '%d-%m-%Y')
                        fecha2_dt = datetime.strptime(fecha2_norm, '%d-%m-%Y')
                        
                        if fecha1_dt > fecha2_dt:
                            return "", False  # Error: fecha inicial mayor que final
                        
                        return f"{fecha1_norm} a {fecha2_norm}", True
                    except ValueError:
                        continue
        
        return "", False  # No se pudo normalizar
    
    # Procesar cada fila
    for idx, valor in data[columna].items():
        if pd.isna(valor):
            continue
            
        valor_original = str(valor)
        valor_normalizado, es_valido = normalizar_periodo_completo(valor_original)
        
        if es_valido and valor_normalizado:
            # Actualizar el valor en el DataFrame
            data.at[idx, columna] = valor_normalizado
            
            # Log si hubo cambio
            if valor_normalizado != valor_original.strip():
                gestor_logs.registrar_evento(
                    "NORMALIZACION_PERIODO",
                    archivo,
                    f"Período normalizado en fila {idx + 2}: '{valor_original}' → '{valor_normalizado}'",
                    "INFO"
                )
        else:
            # Error en normalización
            errores_periodo.append((
                archivo, 
                columna, 
                f'Fila {idx + 2}', 
                f'No se pudo normalizar el período: {valor_original}'
            ))
            gestor_logs.registrar_evento(
                "ERROR_NORMALIZACION_PERIODO",
                archivo,
                f"Error normalizando período en fila {idx + 2}: {valor_original}",
                "WARNING"
            )
    
    return data, errores_periodo


def validar_periodo_liquidado(data: pd.DataFrame, archivo: str) -> list:
    """Valida que el período liquidado tenga el formato correcto y fechas válidas"""
    errores = []
    col = 'PERIODO LIQUIDADO'
    
    if col not in data.columns:
        return errores
    
    # Patrón esperado: dd-mm-aaaa a dd-mm-aaaa
    patron_correcto = r'^(\d{2}-\d{2}-\d{4})\s+a\s+(\d{2}-\d{2}-\d{4})$'
    
    for idx, valor in data[col].items():
        if pd.isna(valor) or not isinstance(valor, str):
            continue
            
        match = re.match(patron_correcto, valor.strip())
        if not match:
            errores.append((archivo, col, f'Fila {idx + 2}', f'Formato incorrecto: {valor}'))
        else:
            # Validar fechas y orden
            fecha1_str, fecha2_str = match.groups()
            try:
                fecha1 = datetime.strptime(fecha1_str, '%d-%m-%Y')
                fecha2 = datetime.strptime(fecha2_str, '%d-%m-%Y')
                
                if fecha1 > fecha2:
                    errores.append((archivo, col, f'Fila {idx + 2}', f'Fecha inicial mayor que fecha final: {valor}'))
                    
            except ValueError:
                errores.append((archivo, col, f'Fila {idx + 2}', f'Fechas inválidas: {valor}'))
    
    return errores

# Configuración del sistema
class ConfiguracionPreprocesamiento:
    MAX_WORKERS: int = 8
    HOJA_OBJETIVO: str = "REG. ANALISIS LAB"
    fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
    ARCHIVO_ERRORES: str = f"PREPROCESAMIENTO_ERRORES_LIQUIDACION_{fecha_actual}.xlsx"
    ARCHIVO_LOGS: str = f"logs_preprocesamiento_{fecha_actual}.log"

# Gestor de logs
class GestorLogs:
    def __init__(self):
        self.logs_procesamiento = []
        self.logs_errores = []
        self.estadisticas = {
            'archivos_procesados': 0,
            'archivos_con_errores': 0,
            'errores_encabezados': 0,
            'errores_columnas_numericas': 0,
            'errores_num_columnas': 0,
            'errores_fechas': 0,
            'archivos_incompatibles': 0,
            'filas_eliminadas_vacias': 0,
            'filas_eliminadas_obligatorias': 0,
            'columnas_faltantes': 0,
            'columnas_sobrantes': 0,
            'errores_validacion': 0,
            'tiempo_inicio': datetime.now(),
            'tiempo_fin': None
        }
        self.logger = logging.getLogger(self.__class__.__name__)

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

    def incrementar_contador_error(self, tipo_error: str, cantidad: int = 1):
        if tipo_error in self.estadisticas:
            self.estadisticas[tipo_error] += cantidad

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
                f.write("=== LOGS DE PREPROCESAMIENTO ===\n\n")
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

# Configuración de logging
def configurar_logging(archivo_log: str = None) -> None:
    log_format = '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
    handlers = [logging.StreamHandler()]
    if archivo_log:
        handlers.append(logging.FileHandler(archivo_log, encoding='utf-8'))
    logging.basicConfig(
        level=logging.INFO,
        format=log_format,
        handlers=handlers
    )

# Normalizador de texto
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

# Procesador de archivos
class ProcesadorArchivos:
    def __init__(self, config: ConfiguracionPreprocesamiento, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.normalizador = NormalizadorTexto(gestor_logs)
        self.logger = logging.getLogger(self.__class__.__name__)

    def limpiar_filas(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[Dict]]:
        """Elimina filas adicionales vacías y con obligatorias faltantes."""
        filas_eliminadas = []
        original_rows = len(data)

        # Eliminar cualquier fila vacía adicional (por si acaso)
        data_clean = data.dropna(how='all').reset_index(drop=True)
        eliminated_vacias = original_rows - len(data_clean)
        
        if eliminated_vacias > 0:
            self.gestor_logs.incrementar_contador_error('filas_eliminadas_vacias', eliminated_vacias)
            for i in range(eliminated_vacias):
                filas_eliminadas.append({
                    'archivo': archivo,
                    'razon': 'fila_completamente_vacia_adicional',
                    'fila_idx': f'posterior',
                    'detalles': 'Fila vacía encontrada durante procesamiento'
                })
             

        # Eliminar filas con obligatorias vacías
        obligatorias_presentes = [col for col in COLUMNAS_OBLIGATORIAS if col in data_clean.columns]
        indices_a_eliminar = []
        
        if obligatorias_presentes:
            for idx in data_clean.index:
                row = data_clean.loc[idx]
                vacias = [col for col in obligatorias_presentes if pd.isna(row.get(col, pd.NaT)) or str(row.get(col, '')).strip() == '']
                llenas = [col for col in obligatorias_presentes if not (pd.isna(row.get(col, pd.NaT)) or str(row.get(col, '')).strip() == '')]
                if vacias:
                    # Si hay al menos una columna obligatoria con datos, NO eliminar, solo registrar el error
                    if llenas:
                        filas_eliminadas.append({
                            'archivo': archivo,
                            'razon': 'obligatorias_faltantes_con_datos',
                            'fila_idx': idx + 2,
                            'detalles': ', '.join([f"{col}: {row.get(col, 'NaN')}" for col in vacias])
                        })
                    else:
                        # Si todas las obligatorias están vacías, eliminar la fila
                        indices_a_eliminar.append(idx)
                        filas_eliminadas.append({
                            'archivo': archivo,
                            'razon': 'obligatorias_faltantes_todas_vacias',
                            'fila_idx': idx + 2,
                            'detalles': ', '.join([f"{col}: {row.get(col, 'NaN')}" for col in vacias])
                        })
            
            data_clean = data_clean.drop(indices_a_eliminar).reset_index(drop=True)
            self.gestor_logs.incrementar_contador_error('filas_eliminadas_obligatorias', len(indices_a_eliminar))

        self.gestor_logs.registrar_evento(
            "LIMPIEZA_FILAS",
            archivo,
            f"Eliminadas {len(filas_eliminadas)} filas (vacías: {eliminated_vacias}, obligatorias: {len(indices_a_eliminar)})",
            "INFO"
        )
        return data_clean, filas_eliminadas

    def corregir_fechas(self, data: pd.DataFrame, archivo: str, date_column: str) -> Tuple[pd.DataFrame, List[Tuple]]:
        """Corrige formatos de fecha a objetos datetime para Excel."""
        errores_fechas = []
        if date_column not in data.columns:
            return data, errores_fechas

        formatos_posibles = ['%d/%m/%Y', '%d-%m-%Y', '%d/%m/%y', '%d-%m-%y', '%Y-%m-%d', '%m/%d/%Y', '%Y/%m/%d', '%Y-%d-%m', '%Y/%d/%m']

        for idx, value in data[date_column].items():
            if pd.isna(value):
                continue
            
            corrected = None
            
            # Limpia espacios antes/después de la fecha
            if isinstance(value, str):
                value = value.strip()

            # Manejo de serial Excel
            if isinstance(value, (int, float)):
                try:
                    base_date = datetime(1899, 12, 30)
                    delta = timedelta(days=value)
                    corrected = base_date + delta
                except (ValueError, OverflowError):
                    pass
            # Si ya es un objeto datetime de pandas (Timestamp)
            elif isinstance(value, pd.Timestamp):
                corrected = value.to_pydatetime()
            # Si es un objeto datetime de Python
            elif isinstance(value, datetime):
                corrected = value
            else:
                # Intentar parseo con formatos posibles
                for fmt in formatos_posibles:
                    try:
                        corrected = pd.to_datetime(value, format=fmt, errors='raise')
                        break
                    except (ValueError, Exception):
                        continue

            if corrected is not None:
                # Guardar como objeto datetime (no como string)
                # Excel aplicará el formato DD-MM-YYYY automáticamente
                data.at[idx, date_column] = corrected
            else:
                errores_fechas.append((archivo, f"{date_column} (fila {idx + 2})", str(value), "Formato inválido, no corregible"))
                self.gestor_logs.registrar_evento(
                    "ERROR_FECHA",
                    archivo,
                    f"Formato de fecha inválido en {date_column} (fila {idx + 2}): {value}",
                    "WARNING"
                )
                self.gestor_logs.incrementar_contador_error('errores_fechas')

        return data, errores_fechas

    def correct_headers(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[str], List[str], List[str]]:
        """Corrige encabezados con match exacto post-normalización."""
        try:
            headers = data.columns.tolist()
            headers_normalizados = [self.normalizador.normalizar_encabezado(h) for h in headers]
            reference_norm = [self.normalizador.normalizar_encabezado(rh) for rh in REFERENCE_HEADERS]

            # Detectar faltantes y sobrantes
            faltantes = [rh for rh in REFERENCE_HEADERS if self.normalizador.normalizar_encabezado(rh) not in headers_normalizados]
            sobrantes = [h for h in headers if self.normalizador.normalizar_encabezado(h) not in reference_norm]

            if faltantes:
                self.gestor_logs.registrar_evento(
                    "COLUMNAS_FALTANTES",
                    archivo,
                    f"Faltan columnas: {', '.join(faltantes)}",
                    "WARNING"
                )
                self.gestor_logs.incrementar_contador_error('columnas_faltantes', len(faltantes))

            if sobrantes:
                self.gestor_logs.registrar_evento(
                    "COLUMNAS_SOBRANTES",
                    archivo,
                    f"Sobran columnas: {', '.join(sobrantes)}",
                    "WARNING"
                )
                self.gestor_logs.incrementar_contador_error('columnas_sobrantes', len(sobrantes))

            # Crear mapeo de renombrado
            header_mapping = {}
            for i, h_norm in enumerate(headers_normalizados):
                for j, r_norm in enumerate(reference_norm):
                    if h_norm == r_norm:
                        header_mapping[headers[i]] = REFERENCE_HEADERS[j]
                        break

            corrected_data = data.rename(columns=header_mapping)

            self.gestor_logs.registrar_evento(
                "CORRECCION_ENCABEZADOS",
                archivo,
                f"Encabezados corregidos. Falt: {len(faltantes)}, Sobr: {len(sobrantes)}",
                "INFO"
            )
            return corrected_data, headers_normalizados, faltantes, sobrantes
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CORRECCION_ENCABEZADOS",
                archivo,
                f"Error corrigiendo encabezados: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            raise

    def procesar_archivo(self, file_path: str) -> Tuple:
        """Procesa un archivo Excel y registra errores."""
        file_name = os.path.basename(file_path)
        error_data = []
        numeric_column_errors = []
        column_count_errors = []
        date_errors = []
        incompatible_files = []
        normalized_headers = []
        filas_eliminadas = []
        faltantes_all = []
        sobrantes_all = []
        validation_errors = []
        
        try:
            # Verificar que la hoja existe
            with pd.ExcelFile(file_path) as xls:
                if self.config.HOJA_OBJETIVO not in xls.sheet_names:
                    self.gestor_logs.registrar_evento(
                        "ERROR_HOJA",
                        file_name,
                        f"La hoja '{self.config.HOJA_OBJETIVO}' no existe",
                        "ERROR"
                    )
                    error_data.append([file_name, f"Hoja '{self.config.HOJA_OBJETIVO}' no encontrada"])
                    return None, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas, faltantes_all, sobrantes_all, validation_errors

            # Leer datos normalmente (primera fila como encabezados)
            data = pd.read_excel(file_path, sheet_name=self.config.HOJA_OBJETIVO, engine='openpyxl')
            
            # Contar filas originales para tracking
            filas_originales = len(data)
            
            # Eliminar TODAS las filas completamente vacías (antes y después de los datos)
            data = data.dropna(how='all').reset_index(drop=True)
            
            filas_vacias_eliminadas = filas_originales - len(data)
            
            if filas_vacias_eliminadas > 0:
                self.gestor_logs.registrar_evento(
                    "LIMPIEZA_FILAS_VACIAS",
                    file_name,
                    f"Eliminadas {filas_vacias_eliminadas} filas completamente vacías",
                    "INFO"
                )
                self.gestor_logs.incrementar_contador_error('filas_eliminadas_vacias', filas_vacias_eliminadas)
                
                # Registrar las filas eliminadas
                for i in range(filas_vacias_eliminadas):
                    filas_eliminadas.append({
                        'archivo': file_name,
                        'razon': 'fila_completamente_vacia',
                        'fila_idx': f'múltiples filas vacías',
                        'detalles': f'Total de {filas_vacias_eliminadas} filas vacías eliminadas'
                    })
            
            # Verificar que quedaron datos
            if len(data) == 0:
                error_data.append([file_name, "Archivo sin datos válidos después de eliminar filas vacías"])
                return None, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas, faltantes_all, sobrantes_all, validation_errors
            
            headers = data.columns.tolist()

            # Verificar número de columnas
            if len(data.columns) != len(REFERENCE_HEADERS):
                missing_cols = [h for h in REFERENCE_HEADERS if h not in headers]
                extra_cols = [h for h in headers if h not in REFERENCE_HEADERS]
                error_msg = []
                if missing_cols:
                    error_msg.append(f"Columnas faltantes: {', '.join(missing_cols)}")
                if extra_cols:
                    error_msg.append(f"Columnas sobrantes: {', '.join(extra_cols)}")
                column_count_errors.append([
                    file_name,
                    "; ".join(error_msg) if error_msg else f"Número de columnas incorrecto: {len(data.columns)} (esperado: {len(REFERENCE_HEADERS)})"
                ])
                self.gestor_logs.incrementar_contador_error('errores_num_columnas')

            # Registrar errores de encabezados
            reference_norm = [self.normalizador.normalizar_encabezado(rh) for rh in REFERENCE_HEADERS]
            header_errors = [h for h in headers if self.normalizador.normalizar_encabezado(h) not in reference_norm]
            for header in header_errors:
                error_data.append([file_name, header])
                self.gestor_logs.incrementar_contador_error('errores_encabezados')

            # Limpiar filas
            data, filas_eliminadas_temp = self.limpiar_filas(data, file_name)
            filas_eliminadas.extend(filas_eliminadas_temp)

            # Corregir headers
            corrected_data, headers_normalizados, faltantes, sobrantes = self.correct_headers(data, file_name)
            faltantes_all.append(faltantes)
            sobrantes_all.append(sobrantes)
            normalized_headers.append([file_name, ", ".join(headers_normalizados)])

            # Verificar columnas numéricas
            numeric_columns = [
                "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
                "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA"
                "RESULTADOS ANÁLISIS DE CALIDAD PROTEÍNA (%)",
                "RESULTADOS ANÁLISIS DE CALIDAD GRASA (%)",
                "RESULTADOS ANÁLISIS DE CALIDAD SÓLIDOS TOTALES (%)",
                "RESULTADOS ANÁLISIS UFC/ML X 1000",
                "RECUENTO DE RCS/ML X 1000"
            ]
            
            nit_columns = [
                "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
                "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
            ]
            
            # cert_si_columns = [
            #     "CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)",
            #     "CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)",
            #     "HATO CERTIFICADO EN BPG ($/LT)",
            # ]

            for column in numeric_columns:
                if column in corrected_data.columns:
                    for idx, value in corrected_data[column].items():
                        if pd.isna(value):
                            continue
                        
                        original_value = value
                        converted_value = None
                        error_occurred = False
                        
                        try:
                            # Si es una columna de NIT/CÉDULA, limpiar caracteres especiales
                            if column in nit_columns:
                                if isinstance(value, str):
                                    # Eliminar caracteres especiales como -, /, \, espacios, etc.
                                    cleaned_value = re.sub(r'[^\d]', '', str(value))
                                    if cleaned_value:
                                        converted_value = float(cleaned_value)
                                        # Actualizar el valor en el DataFrame con el valor limpio
                                        corrected_data.at[idx, column] = converted_value
                                    else:
                                        error_occurred = True
                                else:
                                    converted_value = float(value)
                                    corrected_data.at[idx, column] = converted_value
                            # Si es una columna de certificación y tiene "SI", poner 14.5
                            # elif column in cert_si_columns:
                            #     if isinstance(value, str) and value.strip().upper() == "SI":
                            #         converted_value = 14.5
                            #         corrected_data.at[idx, column] = converted_value
                            #     elif isinstance(value, str):
                            #         # Si contiene solo "$", "-" o combinaciones, convertir a 0
                            #         cleaned_value = str(value).strip()
                            #         if cleaned_value in ['$', '-', '$-', '-$', '$ -', 'NO', ' $ -   ']:
                            #             converted_value = 0
                            #             corrected_data.at[idx, column] = converted_value
                            #         else:
                            #             # Intentar convertir directamente
                            #             converted_value = float(value)
                            #             corrected_data.at[idx, column] = converted_value
                            #     else:
                            #         # Intentar convertir directamente
                            #         converted_value = float(value)
                            #         corrected_data.at[idx, column] = converted_value

                            # Para las demás columnas numéricas
                            else:
                                if isinstance(value, str):
                                    # Si contiene solo "$", "-" o combinaciones, convertir a 0
                                    cleaned_value = str(value).strip()
                                    if cleaned_value in ['$', '-', '$-', '-$', '$ -', 'NO', ' $ -   ']:
                                        converted_value = 0
                                        corrected_data.at[idx, column] = converted_value
                                    else:
                                        # Intentar convertir directamente
                                        converted_value = float(value)
                                        corrected_data.at[idx, column] = converted_value
                                else:
                                    converted_value = float(value)
                                    corrected_data.at[idx, column] = converted_value
                                    
                        except (ValueError, TypeError):
                            error_occurred = True
                        
                        # Si hubo error, registrarlo con la nueva estructura
                        if error_occurred:
                            numeric_column_errors.append([
                                file_name, 
                                column,
                                f"fila {idx + 2}",
                                str(original_value)
                            ])
                            self.gestor_logs.incrementar_contador_error('errores_columnas_numericas')

            # Corregir fechas
            corrected_data, date_errors_temp = self.corregir_fechas(corrected_data, file_name, "FECHA DE LIQUIDACIÓN")
            date_errors.extend(date_errors_temp)
            
            #FECHA DEL ANÁLISIS DE CALIDAD COMPOSICIONAL E HIGIÉNICA
            
            # ...existing code...
            # Corregir fechas en FECHA DEL ANÁLISIS DE CALIDAD COMPOSICIONAL E HIGIÉNICA
            corrected_data, date_errors_temp = self.corregir_fechas(corrected_data, file_name, "FECHA DEL ANÁLISIS DE CALIDAD COMPOSICIONAL E HIGIÉNICA")
            date_errors.extend(date_errors_temp)

            # Normalizar PERIODO LIQUIDADO
            # corrected_data, periodo_errors = normalizar_periodo_liquidado(corrected_data, file_name, self.gestor_logs)
            # validation_errors.extend([(err[0], err[1], err[2], err[3]) for err in periodo_errors])
            
            # Validación de condiciones
            validation_errors_temp = validar_columnas_condiciones(corrected_data, file_name)
            for err in validation_errors_temp:
                self.gestor_logs.incrementar_contador_error('errores_validacion')
            validation_errors.extend(validation_errors_temp)

            # Guardar archivo corregido
            with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                corrected_data.to_excel(writer, sheet_name=self.config.HOJA_OBJETIVO, index=False)
                 # Obtener la hoja de trabajo
                workbook = writer.book
                worksheet = writer.sheets[self.config.HOJA_OBJETIVO]
                
                # Encontrar el índice de la columna FECHA DE LIQUIDACIÓN
                fecha_col_idx = None
                fecha_ana_idx = None
                for idx, col in enumerate(corrected_data.columns, 1):
                    if col == "FECHA DE LIQUIDACIÓN":
                        fecha_col_idx = idx
                    if col == "FECHA DEL ANÁLISIS DE CALIDAD COMPOSICIONAL E HIGIÉNICA":
                        fecha_ana_idx = idx
                        break
                
                # Aplicar formato personalizado DD-MM-YYYY a toda la columna de fechas
                if fecha_col_idx:
                    col_letter = chr(64 + fecha_col_idx)  # Convertir número a letra (1=A, 2=B, etc.)
                    
                    # Aplicar formato a todas las celdas de datos (no al encabezado)
                    for row in range(2, len(corrected_data) + 2):
                        cell = worksheet[f'{col_letter}{row}']
                        # Aplicar formato personalizado DD-MM-YYYY
                        cell.number_format = 'DD-MM-YYYY'
                if fecha_ana_idx:
                    col_letter = chr(64 + fecha_ana_idx)  # Convertir número a letra (1=A, 2=B, etc.)
                    
                    # Aplicar formato a todas las celdas de datos (no al encabezado)
                    for row in range(2, len(corrected_data) + 2):
                        cell = worksheet[f'{col_letter}{row}']
                        # Aplicar formato personalizado DD-MM-YYYY
                        cell.number_format = 'DD-MM-YYYY'
            
            
            self.gestor_logs.registrar_evento(
                "ARCHIVO_PROCESADO",
                file_name,
                f"Archivo procesado exitosamente: {len(corrected_data)} filas",
                "INFO"
            )
            self.gestor_logs.incrementar_contador_error('archivos_procesados')
            
            return corrected_data, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas, faltantes_all, sobrantes_all, validation_errors

        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_PROCESAMIENTO",
                file_name,
                f"Error procesando archivo: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            error_data.append([file_name, str(e)])
            return None, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas, faltantes_all, sobrantes_all, validation_errors
        
    
# Interfaz de usuario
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
                f"Directorio seleccionado: {directorio}",
                "INFO"
            )
        return directorio

    def mostrar_progreso(self, total_archivos: int):
        ventana = tk.Toplevel()
        ventana.title("Progreso del Preprocesamiento")
        ventana.geometry("500x300")
        ventana.resizable(False, False)
        ventana.protocol("WM_DELETE_WINDOW", lambda: None)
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

        log_frame = tk.Frame(ventana)
        log_frame.pack(pady=5, fill=tk.BOTH, expand=True)
        log_text = tk.Text(log_frame, height=8, width=60, font=('Arial', 8))
        log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=log_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        log_text['yscrollcommand'] = scrollbar.set
        log_text.config(state='disabled')

        btn_cancelar = ttk.Button(ventana, text="Cancelar", command=self.cancelar_procesamiento)
        btn_cancelar.pack(pady=5)

        ventana.update()
        return ventana, label, barra, label_detalle, log_text

    def cancelar_procesamiento(self):
        self.cancel_event.set()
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
            log_text.see(tk.END)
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

# Procesador paralelo
class ProcesadorParalelo:
    def __init__(self, config: ConfiguracionPreprocesamiento, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.procesador = ProcesadorArchivos(config, gestor_logs)

    def procesar_archivos_paralelo(self, archivos: List[str], interfaz: 'InterfazUsuario', ventana=None, barra=None, label_detalle=None, log_text=None) -> Tuple:
        self.gestor_logs.registrar_evento(
            "INICIO_PROCESAMIENTO_PARALELO",
            "SISTEMA",
            f"Iniciando procesamiento paralelo de {len(archivos)} archivos",
            "INFO"
        )
        
        resultados = []
        error_data = []
        numeric_column_errors = []
        column_count_errors = []
        date_errors = []
        incompatible_files = []
        normalized_headers = []
        filas_eliminadas_all = []
        faltantes_all = []
        sobrantes_all = []
        validation_errors = []
        processed = 0
        UPDATE_EVERY = 10

        with ThreadPoolExecutor(max_workers=self.config.MAX_WORKERS) as executor:
            future_to_archivo = {
                executor.submit(self.procesador.procesar_archivo, archivo): archivo
                for archivo in archivos
            }
            
            for future in as_completed(future_to_archivo):
                if interfaz.cancel_event.is_set():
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
                    result = future.result()
                    data, err_data, num_err, col_err, date_err, inc_files, norm_headers, filas_el, falt, sobr, valid_err = result
                    
                    log_msg = None
                    if data is not None:
                        resultados.append((archivo, data))
                        log_msg = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] ARCHIVO_PROCESADO - {nombre_archivo}: Procesamiento completado exitosamente"
                    
                    error_data.extend(err_data)
                    numeric_column_errors.extend(num_err)
                    column_count_errors.extend(col_err)
                    date_errors.extend(date_err)
                    incompatible_files.extend(inc_files)
                    normalized_headers.extend(norm_headers)
                    filas_eliminadas_all.extend(filas_el)
                    faltantes_all.extend(falt)
                    sobrantes_all.extend(sobr)
                    validation_errors.extend(valid_err)
                    
                    if processed % UPDATE_EVERY == 0 or processed == len(archivos):
                        if ventana and barra and label_detalle and log_text:
                            interfaz.actualizar_progreso(barra, label_detalle, log_text, ventana, processed, len(archivos), nombre_archivo, log_msg)
                            
                except Exception as e:
                    log_msg = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] ERROR_HILO - {nombre_archivo}: Error en hilo de procesamiento: {str(e)}"
                    self.gestor_logs.registrar_evento(
                        "ERROR_HILO",
                        nombre_archivo,
                        f"Error en hilo de procesamiento: {str(e)}",
                        "ERROR",
                        traceback.format_exc()
                    )
                    if processed % UPDATE_EVERY == 0 or processed == len(archivos):
                        if ventana and barra and label_detalle and log_text:
                            interfaz.actualizar_progreso(barra, label_detalle, log_text, ventana, processed, len(archivos), nombre_archivo, log_msg)
        
        return resultados, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas_all, faltantes_all, sobrantes_all, validation_errors

# Gestor de salida
class GestorSalida:
    def __init__(self, config: ConfiguracionPreprocesamiento, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs

    def guardar_errores(self, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas_all, faltantes_all, sobrantes_all, validation_errors, directorio: str):
        ruta_errores = os.path.join(directorio, self.config.ARCHIVO_ERRORES)
        try:
            with pd.ExcelWriter(ruta_errores, engine="openpyxl") as writer:
                
                # Hoja de errores de encabezados
                if error_data:
                    error_df = pd.DataFrame(error_data, columns=["NOMBRE DEL ARCHIVO", "ENCABEZADO CON ERROR"])
                    error_df.to_excel(writer, sheet_name="ERROR ENCABEZADO", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES",
                        "SISTEMA",
                        f"Errores de encabezados registrados: {len(error_data)}",
                        "INFO"
                    )
                
                # Hoja de errores en columnas numéricas
                if numeric_column_errors:
                    numeric_df = pd.DataFrame(numeric_column_errors, columns=[
                        "NOMBRE DEL ARCHIVO", 
                        "NOMBRE DE LA COLUMNA", 
                        "NÚMERO DE FILA", 
                        "VALOR CON ERROR"
                    ])
                    numeric_df.to_excel(writer, sheet_name="ERROR EN COLUMNAS NUMERICAS", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_NUM",
                        "SISTEMA",
                        f"Errores en columnas numéricas registrados: {len(numeric_column_errors)}",
                        "INFO"
                    )
                                
                # Hoja de errores en número de columnas
                if column_count_errors:
                    column_count_df = pd.DataFrame(column_count_errors, columns=["NOMBRE DEL ARCHIVO", "ERRORES EN COLUMNAS"])
                    column_count_df.to_excel(writer, sheet_name="ERRORES COLUMNAS", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_COL",
                        "SISTEMA",
                        f"Errores en número de columnas registrados: {len(column_count_errors)}",
                        "INFO"
                    )
                
                # Hoja de errores de fechas
                if date_errors:
                    date_df = pd.DataFrame(date_errors, columns=["NOMBRE DEL ARCHIVO", "CELDA", "VALOR", "TIPO DE ERROR"])
                    date_df.to_excel(writer, sheet_name="ERRORES FECHAS", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_FECHAS",
                        "SISTEMA",
                        f"Errores en fechas registrados: {len(date_errors)}",
                        "INFO"
                    )
                
                # Hoja de archivos incompatibles
                if incompatible_files:
                    incompatible_df = pd.DataFrame(incompatible_files, columns=["NOMBRE DEL ARCHIVO", "FORMATO"])
                    incompatible_df.to_excel(writer, sheet_name="ARCHIVOS INCOMPATIBLES", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_INCOMPATIBLES",
                        "SISTEMA",
                        f"Archivos incompatibles registrados: {len(incompatible_files)}",
                        "INFO"
                    )
                
                # Hoja de encabezados normalizados
                if normalized_headers:
                    normalized_df = pd.DataFrame(normalized_headers, columns=["NOMBRE DEL ARCHIVO", "ENCABEZADOS NORMALIZADOS"])
                    normalized_df.to_excel(writer, sheet_name="ENCABEZADOS NORMALIZADOS", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_NORMALIZADOS",
                        "SISTEMA",
                        f"Encabezados normalizados registrados: {len(normalized_headers)}",
                        "INFO"
                    )
                
                # Hoja de filas eliminadas
                if filas_eliminadas_all:
                    filas_df = pd.DataFrame(filas_eliminadas_all)
                    filas_df.to_excel(writer, sheet_name="FILAS_ELIMINADAS", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_FILAS_ELIM",
                        "SISTEMA",
                        f"Filas eliminadas registradas: {len(filas_eliminadas_all)}",
                        "INFO"
                    )
                
                # Hoja de errores de columnas detallada
                col_err_data = []
                for i, (falt, sobr) in enumerate(zip(faltantes_all, sobrantes_all)):
                    col_err_data.append({
                        'archivo': normalized_headers[i][0] if i < len(normalized_headers) else 'N/A',
                        'faltantes': ', '.join(falt),
                        'sobrantes': ', '.join(sobr)
                    })
                if col_err_data:
                    col_err_df = pd.DataFrame(col_err_data)
                    col_err_df.to_excel(writer, sheet_name="ERRORES_COLUMNAS_DETALLE", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_COL_DETALLE",
                        "SISTEMA",
                        f"Detalles de columnas registradas: {len(col_err_data)}",
                        "INFO"
                    )
                
                # Hoja de errores de validación
                if validation_errors:
                    validation_df = pd.DataFrame(validation_errors, columns=["NOMBRE DEL ARCHIVO", "COLUMNA", "UBICACION", "DETALLE DEL ERROR"])
                    validation_df.to_excel(writer, sheet_name="ERRORES VALIDACION", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_VALIDACION",
                        "SISTEMA",
                        f"Errores de validación registrados: {len(validation_errors)}",
                        "INFO"
                    )
                
                # Crear una hoja de resumen si no hay errores específicos
                if not any([error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, validation_errors]):
                    resumen_df = pd.DataFrame([{
                        'MENSAJE': 'No se encontraron errores en los archivos procesados',
                        'ARCHIVOS_PROCESADOS': len(normalized_headers),
                        'TIMESTAMP': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    }])
                    resumen_df.to_excel(writer, sheet_name="RESUMEN", index=False)
                
            self.gestor_logs.registrar_evento(
                "GUARDADO_ERRORES",
                "SISTEMA",
                f"Archivo de errores generado: {ruta_errores}",
                "INFO"
            )
            
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_GUARDADO_ERRORES",
                "SISTEMA",
                f"Error guardando archivo de errores: {str(e)}",
                "CRITICAL",
                traceback.format_exc()
            )
            raise

# Función principal
def main():
    configurar_logging()
    gestor_logs = GestorLogs()
    logger = logging.getLogger("SistemaPreprocesamiento")
    gestor_logs.registrar_evento(
        "INICIO_SISTEMA",
        "SISTEMA",
        "Iniciando Sistema de Preprocesamiento de Liquidación v1.2 Corregido",
        "INFO"
    )

    try:
        config = ConfiguracionPreprocesamiento()
        interfaz = InterfazUsuario(gestor_logs)
        procesador = ProcesadorParalelo(config, gestor_logs)
        gestor_salida = GestorSalida(config, gestor_logs)

        # Selección de directorio
        directorio_archivos = interfaz.seleccionar_directorio("Selecciona carpeta de archivos de liquidación")
        if not directorio_archivos:
            gestor_logs.registrar_evento("CANCELACION", "USUARIO", "Usuario canceló selección de directorio", "INFO")
            return

        # Buscar archivos Excel
        archivos_excel = glob.glob(os.path.join(directorio_archivos, "*.xlsx"))
        if not archivos_excel:
            interfaz.mostrar_mensaje("Información", "No se encontraron archivos Excel válidos en el directorio seleccionado.", "info")
            return

        # Mostrar ventana de progreso
        ventana, label, barra, label_detalle, log_text = interfaz.mostrar_progreso(len(archivos_excel))

        try:
            gestor_logs.registrar_evento(
                "INICIO_PROCESAMIENTO_MASIVO",
                "SISTEMA",
                f"Iniciando procesamiento de {len(archivos_excel)} archivos",
                "INFO"
            )

            # Procesar archivos
            resultado_procesamiento = procesador.procesar_archivos_paralelo(
                archivos_excel, interfaz, ventana, barra, label_detalle, log_text
            )
            
            resultados, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas_all, faltantes_all, sobrantes_all, validation_errors = resultado_procesamiento

            # Debugging
            print(f"Errores detectados: Encabezados={len(error_data)}, Numéricos={len(numeric_column_errors)}, Validación={len(validation_errors)}, Filas eliminadas={len(filas_eliminadas_all)}")

            # Guardar errores (siempre se ejecuta)
            gestor_salida.guardar_errores(
                error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files,
                normalized_headers, filas_eliminadas_all, faltantes_all, sobrantes_all, validation_errors,
                directorio_archivos
            )

            # Finalizar procesamiento
            gestor_logs.finalizar_procesamiento()
            ruta_logs = os.path.join(directorio_archivos, config.ARCHIVO_LOGS)
            gestor_logs.guardar_logs_a_archivo(ruta_logs)

            # Mensaje de finalización
            mensaje_exito = f"""Preprocesamiento completado {'exitosamente' if not interfaz.cancel_event.is_set() else 'con cancelación'}!

📁 Archivo de errores: {config.ARCHIVO_ERRORES}
📁 Logs generados: {config.ARCHIVO_LOGS}
📊 Archivos procesados: {gestor_logs.estadisticas['archivos_procesados']}
⚠️ Archivos con errores: {gestor_logs.estadisticas['archivos_con_errores']}
📋 Errores de encabezados: {gestor_logs.estadisticas['errores_encabezados']}
🔢 Errores en columnas numéricas: {gestor_logs.estadisticas['errores_columnas_numericas']}
📏 Errores en número de columnas: {gestor_logs.estadisticas['errores_num_columnas']}
📅 Errores en fechas: {gestor_logs.estadisticas['errores_fechas']}
📂 Archivos incompatibles: {gestor_logs.estadisticas['archivos_incompatibles']}
🗑️ Filas eliminadas vacías: {gestor_logs.estadisticas['filas_eliminadas_vacias']}
🗑️ Filas eliminadas por obligatorias: {gestor_logs.estadisticas['filas_eliminadas_obligatorias']}
📝 Columnas faltantes: {gestor_logs.estadisticas['columnas_faltantes']}
📝 Columnas sobrantes: {gestor_logs.estadisticas['columnas_sobrantes']}
⚠️ Errores de validación: {gestor_logs.estadisticas['errores_validacion']}

El archivo Excel de errores incluye hojas detalladas con información de todos los tipos de errores encontrados."""

            interfaz.mostrar_mensaje("¡Proceso Completado!", mensaje_exito, "info")

        finally:
            if 'ventana' in locals():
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