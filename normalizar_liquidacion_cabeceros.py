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
from openpyxl import load_workbook  # Para eficiencia en escritura, pero mantenemos pandas para simplicidad

# Encabezados de referencia (sin cambios)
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

# Columnas obligatorias para filas
COLUMNAS_OBLIGATORIAS = [
    "COMPROBANTE DE PAGO",
    "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
    "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
    "NÚMERO TOTAL DE LITROS COMPRADOS"
]

def validar_columnas_condiciones(data: pd.DataFrame, archivo: str):
        errores = []

        # Rango permitido para cada columna, con tolerancia al 0.
        rangos = {
            'PROMEDIO MÓVIL % PROTEÍNA': (2.7, 4.2),
            'PROMEDIO MÓVIL % GRASA': (2.9, 4.4),
            'PROMEDIO MÓVIL % SOLIDOS TOTALES': (9.9, 15.5)
        }

        for col, (minv, maxv) in rangos.items():
            if col in data.columns:
                for idx, v in data[col].items():
                    if pd.isna(v): continue
                    if v != 0 and not (minv <= v <= maxv):
                        errores.append((archivo, col, f'Fila {idx + 2}', f'Valor {v} fuera del rango permitido: 0 o entre {minv} y {maxv}'))

        cert_cols = [
            'CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)',
            'CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)',
            'HATO CERTIFICADO EN BPG ($/LT)'
        ]
        for col in cert_cols:
            if col in data.columns:
                for idx, v in data[col].items():
                    if pd.isna(v): continue
                    if v != 0 and v < 14.5:
                        errores.append((archivo, col, f'Fila {idx + 2}', f'Valor {v} inválido. Debe ser 0 o mayor o igual a 14.5'))

        # Validación formato y orden fechas en PERIODO LIQUIDADO
        col = 'PERIODO LIQUIDADO'
        if col in data.columns:
            for idx, valor in data[col].items():
                if pd.isna(valor) or not isinstance(valor, str):
                    continue
                match = re.match(r"(\\d{2}[-/]\\d{2}[-/]\\d{4})\\s*[aA]\\s*(\\d{2}[-/]\\d{2}[-/]\\d{4})", valor)
                if not match:
                    errores.append((archivo, col, f'Fila {idx + 2}', f'Formato incorrecto: {valor}'))
                else:
                    f1, f2 = [d.replace('/', '-') for d in match.groups()]
                    try:
                        ini = datetime.strptime(f1, '%d-%m-%Y')
                        fin = datetime.strptime(f2, '%d-%m-%Y')
                        if ini > fin:
                            errores.append((archivo, col, f'Fila {idx + 2}', f'Fecha inicial mayor que fecha final: {valor}'))
                    except Exception:
                        errores.append((archivo, col, f'Fila {idx + 2}', f'No se pudo analizar fechas: {valor}'))

        return errores


# Configuración del sistema (aumentar workers para >1000 archivos)
class ConfiguracionPreprocesamiento:
    MAX_WORKERS: int = 8  # Aumentado para más paralelismo en I/O
    HOJA_OBJETIVO: str = "REG. LIQUIDACIÓN LECHE"
    fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
    ARCHIVO_ERRORES: str = f"PREPROCESAMIENTO_ERRORES_LIQUIDACION_{fecha_actual}.xlsx"
    ARCHIVO_LOGS: str = f"logs_preprocesamiento_{fecha_actual}.log"

# Gestor de logs (agregados contadores para filas y columnas)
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

# Normalizador de texto (sin fuzzy, exact match post-normalización)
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
        if "BONIFICACIONES HIGIENICAS ($/LT)" in header:
            return "BONIFICACIONES HIGIÉNICAS ($/LT) "
        if "BONIFICACIONES VOLUNTARIAS ($/LT)" in header:
            return "BONIFICACIONES VOLUNTARIAS ($/LT) "
        if "PRECIO FINAL POR LITRO DE LECHE CRUDA ($/lt)" in header:
            return "PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)"
        if "TIPO DE PROVEEDOR DE LECHE CRUDA" in header:
            return "TIPO DE PROVEEDOR"
        if "CUOTA FOMENTO  GANADERO Y LECHERO" in header:
            return "CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993"        
        return header

# Procesador de archivos (optimizado con limpieza y corrección de fechas)
class ProcesadorArchivos:
    def __init__(self, config: ConfiguracionPreprocesamiento, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.normalizador = NormalizadorTexto(gestor_logs)
        self.logger = logging.getLogger(self.__class__.__name__)

    def limpiar_filas(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[Dict]]:
        """Elimina filas completamente vacías y con obligatorias faltantes."""
        filas_eliminadas = []  # Para reporte
        original_rows = len(data)

        # Eliminar filas completamente vacías
        data_clean = data.dropna(how='all').reset_index(drop=True)
        eliminated_vacias = original_rows - len(data_clean)
        self.gestor_logs.incrementar_contador_error('filas_eliminadas_vacias', eliminated_vacias)
        for i in range(original_rows - eliminated_vacias, original_rows):
            filas_eliminadas.append({
                'archivo': archivo,
                'razon': 'fila_completamente_vacia',
                'fila_idx': i + 2,
                'detalles': 'Todas las celdas NaN o vacías'
            })

        # Eliminar filas con obligatorias vacías (después de normalizar nombres si es necesario)
        obligatorias_presentes = [col for col in COLUMNAS_OBLIGATORIAS if col in data_clean.columns]
        if obligatorias_presentes:
            indices_a_eliminar = []
            for idx in data_clean.index:
                row = data_clean.loc[idx]
                if any(pd.isna(row.get(col, pd.NaT)) or str(row.get(col, '')).strip() == '' for col in obligatorias_presentes):
                    indices_a_eliminar.append(idx)
                    filas_eliminadas.append({
                        'archivo': archivo,
                        'razon': 'obligatorias_faltantes',
                        'fila_idx': idx + 2,
                        'detalles': ', '.join([f"{col}: {row.get(col, 'NaN')}" for col in obligatorias_presentes if pd.isna(row.get(col, pd.NaT)) or str(row.get(col, '')).strip() == ''])
                    })
            data_clean = data_clean.drop(indices_a_eliminar).reset_index(drop=True)
            self.gestor_logs.incrementar_contador_error('filas_eliminadas_obligatorias', len(indices_a_eliminar))

        self.gestor_logs.registrar_evento(
            "LIMPIEZA_FILAS",
            archivo,
            f"Eliminadas {len(filas_eliminadas)} filas (vacías: {eliminated_vacias}, obligatorias: {len(indices_a_eliminar) if 'indices_a_eliminar' in locals() else 0})",
            "INFO"
        )
        return data_clean, filas_eliminadas

    def corregir_fechas(self, data: pd.DataFrame, archivo: str, date_column: str) -> Tuple[pd.DataFrame, List[Tuple]]:
        """Corrige formatos de fecha a DD-MM-YYYY, maneja serial de Excel y formatos con años de dos dígitos."""
        errores_fechas = []
        if date_column not in data.columns:
            return data, errores_fechas

        formatos_posibles = ['%d/%m/%Y', '%d-%m-%Y', '%d/%m/%y', '%d-%m-%y']  # Formatos a intentar

        for idx, value in data[date_column].items():
            if pd.isna(value):
                continue
            corrected = None
            if isinstance(value, (int, float)):  # Manejo de serial Excel
                try:
                    base_date = datetime(1899, 12, 30)
                    delta = timedelta(days=value)
                    corrected = base_date + delta
                except (ValueError, OverflowError):
                    pass
            else:  # Intentar parseo con formatos posibles
                for fmt in formatos_posibles:
                    try:
                        corrected = pd.to_datetime(value, format=fmt, errors='raise')
                        break
                    except ValueError:
                        continue

            if corrected is not None:
                data.at[idx, date_column] = corrected.strftime('%d-%m-%Y')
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
        """Corrige encabezados con match exacto post-normalización, reporta falt/sobr."""
        try:
            headers = data.columns.tolist()
            headers_normalizados = [self.normalizador.normalizar_encabezado(h) for h in headers]
            reference_norm = [self.normalizador.normalizar_encabezado(rh) for rh in REFERENCE_HEADERS]

            # Detectar faltantes y sobrantes basados en normalizados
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

            # Renombrar solo si match exacto post-normalización
            header_mapping = {}
            for i, h_norm in enumerate(headers_normalizados):
                for j, r_norm in enumerate(reference_norm):
                    if h_norm == r_norm:
                        header_mapping[headers[i]] = REFERENCE_HEADERS[j]
                        break

            corrected_data = data.rename(columns=header_mapping)
            # No agregar/eliminar columnas, solo renombrar lo que match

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

    

    def procesar_archivo(self, file_path: str) -> Tuple[pd.DataFrame, List, List, List, List, List, List, List[Dict], List[str], List[str]]:
        """Procesa un archivo Excel y registra errores. Optimizado para eficiencia."""
        file_name = os.path.basename(file_path)
        error_data = []  # Errores de encabezados
        numeric_column_errors = []  # Errores en columnas numéricas
        column_count_errors = []  # Errores en número de columnas
        date_errors = []  # Errores en fechas (corregidas)
        incompatible_files = []  # Archivos no .xlsx
        normalized_headers = []  # Encabezados normalizados
        filas_eliminadas = []  # Filas eliminadas
        faltantes_all = []  # Faltantes por archivo
        sobrantes_all = []  # Sobrantes por archivo
        validation_errors = [] # Nuevos errores de validación
        
        
        file_extension = os.path.splitext(file_name)[1]
        if file_extension.lower() != ".xlsx":
            incompatible_files.append([file_name, file_extension])
            self.gestor_logs.registrar_evento(
                "ARCHIVO_INCOMPATIBLE",
                file_name,
                f"Archivo no es .xlsx: {file_extension}",
                "WARNING"
            )
            self.gestor_logs.incrementar_contador_error('archivos_incompatibles')
            return None, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas, faltantes_all, sobrantes_all

        try:
            with pd.ExcelFile(file_path) as xls:
                if self.config.HOJA_OBJETIVO not in xls.sheet_names:
                    self.gestor_logs.registrar_evento(
                        "ERROR_HOJA",
                        file_name,
                        f"La hoja '{self.config.HOJA_OBJETIVO}' no existe",
                        "ERROR"
                    )
                    error_data.append([file_name, f"Hoja '{self.config.HOJA_OBJETIVO}' no encontrada"])
                    return None, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas, faltantes_all, sobrantes_all

            # Lectura eficiente: usa engine='openpyxl' implícito en pandas
            data = pd.read_excel(file_path, sheet_name=self.config.HOJA_OBJETIVO, engine='openpyxl')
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
                self.gestor_logs.registrar_evento(
                    "ERROR_NUM_COLUMNAS",
                    file_name,
                    f"Número de columnas incorrecto: {len(data.columns)} (esperado: {len(REFERENCE_HEADERS)})",
                    "WARNING"
                )
                self.gestor_logs.incrementar_contador_error('errores_num_columnas')

            # Registrar errores de encabezados (exactos post-normal)
            reference_norm = [self.normalizador.normalizar_encabezado(rh) for rh in REFERENCE_HEADERS]
            header_errors = [h for h in headers if self.normalizador.normalizar_encabezado(h) not in reference_norm]
            for header in header_errors:
                error_data.append([file_name, header])
                self.gestor_logs.registrar_evento(
                    "ERROR_ENCABEZADO",
                    file_name,
                    f"Encabezado no coincide: {header}",
                    "WARNING"
                )
                self.gestor_logs.incrementar_contador_error('errores_encabezados')

            # Limpiar filas
            data, filas_eliminadas_temp = self.limpiar_filas(data, file_name)
            filas_eliminadas.extend(filas_eliminadas_temp)

            # Corregir headers
            corrected_data, headers_normalizados, faltantes, sobrantes = self.correct_headers(data, file_name)
            faltantes_all.append(faltantes)
            sobrantes_all.append(sobrantes)
            normalized_headers.append([file_name, ", ".join(headers_normalizados)])

            # Verificar columnas numéricas (sin cambios mayores)
            numeric_columns = [
                "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
                "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
                "CÓDIGO DE PREDIO",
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
            for column in numeric_columns:
                if column in corrected_data.columns:
                    for idx, value in corrected_data[column].items():
                        if pd.isna(value):
                            continue
                        try:
                            float(value)
                        except (ValueError, TypeError):
                            cell_location = f"{column} (fila {idx + 2})"
                            numeric_column_errors.append([file_name, cell_location, str(value)])
                            self.gestor_logs.registrar_evento(
                                "ERROR_COLUMNA_NUMERICA",
                                file_name,
                                f"Valor no numérico en {cell_location}: {value}",
                                "WARNING"
                            )
                            self.gestor_logs.incrementar_contador_error('errores_columnas_numericas')

            # Corregir y validar fechas
            corrected_data, date_errors_temp = self.corregir_fechas(corrected_data, file_name, "FECHA DE LIQUIDACIÓN")
            date_errors.extend(date_errors_temp)
            
            # Nueva validación de condiciones (agregada aquí)
            validation_errors_temp = validar_columnas_condiciones(corrected_data, file_name)
            # Registra los errores (similar a cómo haces con otros)
            for err in validation_errors_temp:
                self.gestor_logs.registrar_evento(
                    "ERROR_VALIDACION",
                    file_name,
                    f"Error de validación: {err[1]} {err[2]} - {err[3]}",
                    "WARNING"
                )
                self.gestor_logs.incrementar_contador_error('errores_validacion')  # Asegúrate de que este contador exista en GestorLogs
            validation_errors.extend(validation_errors_temp)

            self.gestor_logs.registrar_evento("DEBUG_GUARDADO", file_name, "Iniciando guardado de archivo corregido", "INFO")

            # Guardar archivo corregido (sobrescribe hoja con openpyxl para eficiencia)
            with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                corrected_data.to_excel(writer, sheet_name=self.config.HOJA_OBJETIVO, index=False)
            self.gestor_logs.registrar_evento("DEBUG_GUARDADO", file_name, "Guardado completado exitosamente", "INFO")
            self.gestor_logs.registrar_evento(
                "ARCHIVO_PROCESADO",
                file_name,
                f"Archivo procesado exitosamente: {len(corrected_data)} filas",
                "INFO"
            )
            self.gestor_logs.incrementar_contador_error('archivos_procesados')
            return corrected_data, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas, faltantes_all, sobrantes_all

        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_PROCESAMIENTO",
                file_name,
                f"Error procesando archivo: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            error_data.append([file_name, str(e)])
            return None, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas, faltantes_all, sobrantes_all, validationerrors

# Interfaz de usuario (sin cambios)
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

# Procesador paralelo (sin cambios mayores, pero maneja nuevos returns)
class ProcesadorParalelo:
    def __init__(self, config: ConfiguracionPreprocesamiento, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.procesador = ProcesadorArchivos(config, gestor_logs)

    def procesar_archivos_paralelo(self, archivos: List[str], interfaz: 'InterfazUsuario', ventana=None, barra=None, label_detalle=None, log_text=None) -> Tuple[List, List, List, List, List, List, List[Dict], List[List[str]], List[List[str]]]:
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
        UPDATE_EVERY = 10  # Actualizar GUI cada 10 para eficiencia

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
                    data, err_data, num_err, col_err, date_err, inc_files, norm_headers, filas_el, falt, sobr,valid_err = future.result()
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
                            self.gestor_logs.registrar_evento(
                                "PROGRESO",
                                nombre_archivo,
                                f"Progresando: {processed}/{len(archivos)}",
                                "INFO"
                            )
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

# Gestor de salida (agregadas hojas para filas eliminadas y columnas)
class GestorSalida:
    def __init__(self, config: ConfiguracionPreprocesamiento, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs

    def guardar_errores(self, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas_all, faltantes_all, sobrantes_all, validation_errors, directorio: str):
        ruta_errores = os.path.join(directorio, self.config.ARCHIVO_ERRORES)
        try:
            with pd.ExcelWriter(ruta_errores, engine="openpyxl") as writer:
                if error_data:
                    error_df = pd.DataFrame(error_data, columns=["NOMBRE DEL ARCHIVO", "ENCABEZADO CON ERROR"])
                    error_df.to_excel(writer, sheet_name="ERROR ENCABEZADO", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES",
                        "SISTEMA",
                        f"Errores de encabezados registrados: {len(error_data)}",
                        "INFO"
                    )
                if numeric_column_errors:
                    numeric_df = pd.DataFrame(numeric_column_errors, columns=["NOMBRE DEL ARCHIVO", "NUMERO DE LA CELDA", "ERROR ENCONTRADO"])
                    numeric_df.to_excel(writer, sheet_name="ERROR EN COLUMNAS NUMERICAS", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_NUM",
                        "SISTEMA",
                        f"Errores en columnas numéricas registrados: {len(numeric_column_errors)}",
                        "INFO"
                    )
                if column_count_errors:
                    column_count_df = pd.DataFrame(column_count_errors, columns=["NOMBRE DEL ARCHIVO", "ERRORES EN COLUMNAS"])
                    column_count_df.to_excel(writer, sheet_name="ERRORES COLUMNAS", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_COL",
                        "SISTEMA",
                        f"Errores en número de columnas registrados: {len(column_count_errors)}",
                        "INFO"
                    )
                if date_errors:
                    date_df = pd.DataFrame(date_errors, columns=["NOMBRE DEL ARCHIVO", "CELDA", "VALOR", "TIPO DE ERROR"])
                    date_df.to_excel(writer, sheet_name="ERRORES FECHAS", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_FECHAS",
                        "SISTEMA",
                        f"Errores en fechas registrados: {len(date_errors)}",
                        "INFO"
                    )
                if incompatible_files:
                    incompatible_df = pd.DataFrame(incompatible_files, columns=["NOMBRE DEL ARCHIVO", "FORMATO"])
                    incompatible_df.to_excel(writer, sheet_name="ARCHIVOS INCOMPATIBLES", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_INCOMPATIBLES",
                        "SISTEMA",
                        f"Archivos incompatibles registrados: {len(incompatible_files)}",
                        "INFO"
                    )
                if normalized_headers:
                    normalized_df = pd.DataFrame(normalized_headers, columns=["NOMBRE DEL ARCHIVO", "ENCABEZADOS NORMALIZADOS"])
                    normalized_df.to_excel(writer, sheet_name="ENCABEZADOS NORMALIZADOS", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_NORMALIZADOS",
                        "SISTEMA",
                        f"Encabezados normalizados registrados: {len(normalized_headers)}",
                        "INFO"
                    )
                if filas_eliminadas_all:
                    filas_df = pd.DataFrame(filas_eliminadas_all)
                    filas_df.to_excel(writer, sheet_name="FILAS_ELIMINADAS", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_FILAS_ELIM",
                        "SISTEMA",
                        f"Filas eliminadas registradas: {len(filas_eliminadas_all)}",
                        "INFO"
                    )
                if validation_errors:  # Nueva hoja agregada
                    validation_df = pd.DataFrame(validation_errors, columns=["NOMBRE DEL ARCHIVO", "COLUMNA", "UBICACION", "DETALLE DEL ERROR"])
                    validation_df.to_excel(writer, sheet_name="ERRORES VALIDACION", index=False)
                    self.gestor_logs.registrar_evento(
                        "CONSOLIDACION_ERRORES_VALIDACION",
                        "SISTEMA",
                        f"Errores de validación registrados: {len(validation_errors)}",
                        "INFO"
                    )

                # Hoja para faltantes y sobrantes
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

# Función principal (actualizada para nuevos params)
def main():
    configurar_logging()
    gestor_logs = GestorLogs()
    logger = logging.getLogger("SistemaPreprocesamiento")
    gestor_logs.registrar_evento(
        "INICIO_SISTEMA",
        "SISTEMA",
        "Iniciando Sistema de Preprocesamiento de Liquidación v1.1 Optimizado",
        "INFO"
    )
    try:
        config = ConfiguracionPreprocesamiento()
        interfaz = InterfazUsuario(gestor_logs)
        procesador = ProcesadorParalelo(config, gestor_logs)
        gestor_salida = GestorSalida(config, gestor_logs)

        directorio_archivos = interfaz.seleccionar_directorio("Selecciona carpeta de archivos de liquidación")
        if not directorio_archivos:
            gestor_logs.registrar_evento("CANCELACION", "USUARIO", "Usuario canceló selección de directorio", "INFO")
            return

        archivos_excel = glob.glob(os.path.join(directorio_archivos, "*.xlsx"))
        if not archivos_excel:
            interfaz.mostrar_mensaje("Información", "No se encontraron archivos Excel válidos en el directorio seleccionado.", "info")
            return

        ventana, label, barra, label_detalle, log_text = interfaz.mostrar_progreso(len(archivos_excel))
        try:
            gestor_logs.registrar_evento(
                "INICIO_PROCESAMIENTO_MASIVO",
                "SISTEMA",
                f"Iniciando procesamiento de {len(archivos_excel)} archivos",
                "INFO"
            )
            resultados, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas_all, faltantes_all, sobrantes_all, validation_errors = procesador.procesar_archivos_paralelo(
        archivos_excel, interfaz, ventana, barra, label_detalle, log_text
        )
            
            if any([error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas_all, faltantes_all, sobrantes_all, validation_errors]):
                gestor_salida.guardar_errores(error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, filas_eliminadas_all, faltantes_all, sobrantes_all,validation_errors, directorio_archivos)
            gestor_logs.finalizar_procesamiento()
            ruta_logs = os.path.join(directorio_archivos, config.ARCHIVO_LOGS)
            gestor_logs.guardar_logs_a_archivo(ruta_logs)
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
    📐 Columnas faltantes: {gestor_logs.estadisticas['columnas_faltantes']}
    📐 Columnas sobrantes: {gestor_logs.estadisticas['columnas_sobrantes']}
    ⚠️ Errores de validación: {gestor_logs.estadisticas['errores_validacion']} 

El archivo Excel de errores incluye hojas actualizadas con detalles de filas eliminadas y columnas faltantes/sobrantes."""
            interfaz.mostrar_mensaje("¡Proceso Completado!", mensaje_exito, "info")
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