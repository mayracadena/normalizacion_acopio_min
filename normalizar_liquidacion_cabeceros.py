
import os
import glob
import logging
import pandas as pd
import unicodedata
import re
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
from typing import List, Dict, Tuple
import traceback

# Encabezados de referencia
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

# Configuración del sistema

class ConfiguracionPreprocesamiento:
    MAX_WORKERS: int = 4
    HOJA_OBJETIVO: str = "REG. LIQUIDACIÓN LECHE"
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
        if "BONIFICACIONES HIGIENICAS ($/LT)" in header:
            return "BONIFICACIONES HIGIÉNICAS ($/LT) "
        if "BONIFICACIONES VOLUNTARIAS ($/LT)" in header:
            return "BONIFICACIONES VOLUNTARIAS ($/LT) "
        return header

# Procesador de archivos
class ProcesadorArchivos:
    def __init__(self, config: ConfiguracionPreprocesamiento, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs
        self.normalizador = NormalizadorTexto(gestor_logs)
        self.logger = logging.getLogger(self.__class__.__name__)

    def correct_headers(self, data: pd.DataFrame, archivo: str) -> Tuple[pd.DataFrame, List[str]]:
        """Corrige los encabezados utilizando los de referencia y retorna los normalizados."""
        try:
            headers = data.columns.tolist()
            headers_normalizados = [self.normalizador.normalizar_encabezado(h) for h in headers]
            corrected_headers = [
                REFERENCE_HEADERS[i] if i < len(REFERENCE_HEADERS) else headers_normalizados[i]
                for i in range(len(headers_normalizados))
            ]
            corrected_data = data.copy()
            corrected_data.columns = corrected_headers
            self.gestor_logs.registrar_evento(
                "CORRECCION_ENCABEZADOS",
                archivo,
                f"Encabezados corregidos: {corrected_headers}",
                "INFO"
            )
            return corrected_data, headers_normalizados
        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_CORRECCION_ENCABEZADOS",
                archivo,
                f"Error corrigiendo encabezados: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            raise

    def procesar_archivo(self, file_path: str) -> Tuple[pd.DataFrame, List, List, List, List, List]:
        """Procesa un archivo Excel y registra errores."""
        file_name = os.path.basename(file_path)
        error_data = []  # Errores de encabezados
        numeric_column_errors = []  # Errores en columnas numéricas
        column_count_errors = []  # Errores en número de columnas
        date_errors = []  # Errores en fechas
        incompatible_files = []  # Archivos no .xlsx
        normalized_headers = []  # Encabezados normalizados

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
            return None, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers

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
                    return None, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers

            data = pd.read_excel(file_path, sheet_name=self.config.HOJA_OBJETIVO)
            headers = data.columns.tolist()

            # Verificar número de columnas y registrar columnas faltantes/sobrantes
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

            # Registrar errores de encabezados
            header_errors = [h for h in headers if self.normalizador.normalizar_encabezado(h) not in [self.normalizador.normalizar_encabezado(rh) for rh in REFERENCE_HEADERS]]
            for header in header_errors:
                error_data.append([file_name, header])
                self.gestor_logs.registrar_evento(
                    "ERROR_ENCABEZADO",
                    file_name,
                    f"Encabezado no coincide: {header}",
                    "WARNING"
                )
                self.gestor_logs.incrementar_contador_error('errores_encabezados')

            # Verificar columnas numéricas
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
                if column in data.columns:
                    for idx, value in data[column].items():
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

            # Verificar fechas
            date_column = "FECHA DE LIQUIDACIÓN"
            if date_column in data.columns:
                for idx, value in data[date_column].items():
                    if pd.isna(value):
                        continue
                    try:
                        pd.to_datetime(value, errors='raise')
                    except (ValueError, TypeError):
                        cell_location = f"{date_column} (fila {idx + 2})"
                        date_errors.append([file_name, cell_location, str(value)])
                        self.gestor_logs.registrar_evento(
                            "ERROR_FECHA",
                            file_name,
                            f"Formato de fecha inválido en {cell_location}: {value}",
                            "WARNING"
                        )
                        self.gestor_logs.incrementar_contador_error('errores_fechas')

            # Corregir encabezados
            corrected_data, headers_normalizados = self.correct_headers(data, file_name)
            normalized_headers.append([file_name, ", ".join(headers_normalizados)])

            # Guardar archivo corregido
            with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                corrected_data.to_excel(writer, sheet_name=self.config.HOJA_OBJETIVO, index=False)
            self.gestor_logs.registrar_evento(
                "ARCHIVO_PROCESADO",
                file_name,
                f"Archivo procesado exitosamente: {len(data)} filas",
                "INFO"
            )
            self.gestor_logs.incrementar_contador_error('archivos_procesados')
            return corrected_data, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers

        except Exception as e:
            self.gestor_logs.registrar_evento(
                "ERROR_PROCESAMIENTO",
                file_name,
                f"Error procesando archivo: {str(e)}",
                "ERROR",
                traceback.format_exc()
            )
            error_data.append([file_name, str(e)])
            return None, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers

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

    def procesar_archivos_paralelo(self, archivos: List[str], interfaz: 'InterfazUsuario', ventana=None, barra=None, label_detalle=None, log_text=None) -> Tuple[List, List, List, List, List, List]:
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
                    data, err_data, num_err, col_err, date_err, inc_files, norm_headers = future.result()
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
        return resultados, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers

# Gestor de salida
class GestorSalida:
    def __init__(self, config: ConfiguracionPreprocesamiento, gestor_logs: GestorLogs):
        self.config = config
        self.gestor_logs = gestor_logs

    def guardar_errores(self, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, directorio: str):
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
                    date_df = pd.DataFrame(date_errors, columns=["NOMBRE DEL ARCHIVO", "CELDA", "ERROR ENCONTRADO"])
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

# Función principal
def main():
    configurar_logging()
    gestor_logs = GestorLogs()
    logger = logging.getLogger("SistemaPreprocesamiento")
    gestor_logs.registrar_evento(
        "INICIO_SISTEMA",
        "SISTEMA",
        "Iniciando Sistema de Preprocesamiento de Liquidación v1.0",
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
            resultados, error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers = procesador.procesar_archivos_paralelo(
                archivos_excel, interfaz, ventana, barra, label_detalle, log_text
            )
            if error_data or numeric_column_errors or column_count_errors or date_errors or incompatible_files or normalized_headers:
                gestor_salida.guardar_errores(error_data, numeric_column_errors, column_count_errors, date_errors, incompatible_files, normalized_headers, directorio_archivos)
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

El archivo Excel de errores incluye hojas 'ERROR ENCABEZADO', 'ERROR EN COLUMNAS NUMERICAS', 'ERRORES COLUMNAS', 'ERRORES FECHAS', 'ARCHIVOS INCOMPATIBLES' y 'ENCABEZADOS NORMALIZADOS'.
Los logs y estadísticas están en el archivo .log."""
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
