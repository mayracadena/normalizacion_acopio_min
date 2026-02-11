import os
import glob
import polars as pl
from polars import col, when
import re
import time
import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import unicodedata
import pandas as pd  # Solo para escritura final a Excel
import threading
import queue

# Importación de fastexcel para lectura optimizada de Excel
# NOTA: Debido a problemas de compatibilidad con el parámetro sheet_name,
# se usa pandas para lectura de Excel (más estable)
try:
    import fastexcel
    FASTEXCEL_DISPONIBLE = True
    print("INFO: fastexcel detectado pero se usará pandas para lectura (mayor compatibilidad)")
except ImportError:
    FASTEXCEL_DISPONIBLE = False

# Verificación de PyArrow (necesario para conversión Polars -> Pandas)
try:
    import pyarrow
    PYARROW_DISPONIBLE = True
except ImportError:
    PYARROW_DISPONIBLE = False
    print("\n" + "="*70)
    print("ERROR CRÍTICO: PyArrow no está instalado")
    print("="*70)
    print("PyArrow es necesario para la conversión de Polars a Pandas.")
    print("\nPara instalarlo, ejecute:")
    print("    pip install pyarrow")
    print("\nO instale todas las dependencias:")
    print("    pip install polars pyarrow fastexcel openpyxl pandas xlsxwriter")
    print("="*70 + "\n")

# ------------------ CONSTANTES ------------------
COLS_laboratorio = [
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

# Columnas obligatorias: excluye algunas columnas de resultados para evitar descartes prematuros
COLUMNAS_OBLIGATORIAS = [
    "COMPROBANTE DE PAGO",
    "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
    "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
    "FECHA DE LIQUIDACIÓN",
    "NOMBRE DEL LABORATORIO",
    "FECHA DE TOMA DE LAS MUESTRAS",
    "CÓDIGO DE LA MUESTRA"       
]

# Columnas que contienen resultados de análisis de laboratorio
COLUMNAS_RESULTADOS = [
    "RESULTADOS ANÁLISIS DE CALIDAD PROTEÍNA (%)",
    "RESULTADOS ANÁLISIS DE CALIDAD GRASA (%)",
    "RESULTADOS ANÁLISIS DE CALIDAD SÓLIDOS TOTALES (%)",
    "RESULTADOS ANÁLISIS UFC/ML X 1000",
    "RECUENTO DE RCS/ML X 1000",
]


# ------------------ VENTANA DE PROGRESO CANCELABLE ------------------
class ProgressWindowDetailedCancelable:
    """
    Ventana de progreso con información detallada y capacidad de cancelación.
    Usa threading para mantener la UI responsive durante el procesamiento.
    """
    def __init__(self, total_files):
        """
        Inicializa la ventana de progreso.
        
        Args:
            total_files: Número total de archivos a procesar
        """
        self.window = tk.Toplevel()
        self.window.title("📊 Consolidando Datos de Laboratorio")
        self.window.geometry("650x550")
        self.window.resizable(False, False)
        
        # Centrar ventana en pantalla
        self.window.update_idletasks()
        x = (self.window.winfo_screenwidth() // 2) - (650 // 2)
        y = (self.window.winfo_screenheight() // 2) - (550 // 2)
        self.window.geometry(f"650x550+{x}+{y}")
        
        # Prevenir cierre directo (debe usar botón cancelar)
        self.window.protocol("WM_DELETE_WINDOW", self.on_cancel)
        
        # Variables de control
        self.total = total_files
        self.current = 0
        self.registros_count = 0
        self.errores_count = 0
        self.start_time = time.time()
        self.cancelled = False
        self.processing_complete = False
        
        # Cola para comunicación thread-safe
        self.update_queue = queue.Queue()
        
        # Construir interfaz
        self._build_ui()
        
        # Iniciar verificación periódica de la cola
        self.window.after(50, self._check_queue)
    
    def _build_ui(self):
        """Construye la interfaz gráfica de la ventana"""
        # Frame principal con padding
        main_frame = tk.Frame(self.window, padx=20, pady=20, bg="#f5f5f5")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Título principal
        title_label = tk.Label(
            main_frame, 
            text="Consolidación en Progreso", 
            font=("Arial", 16, "bold"),
            bg="#f5f5f5",
            fg="#333"
        )
        title_label.pack(pady=(0, 20))
        
        # Barra de progreso con estilo
        progress_frame = tk.Frame(main_frame, bg="#f5f5f5")
        progress_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.progress = ttk.Progressbar(
            progress_frame, 
            length=610, 
            mode='determinate',
            maximum=self.total
        )
        self.progress.pack()
        
        # Etiqueta de porcentaje centrada
        self.percent_label = tk.Label(
            main_frame, 
            text="0% completado", 
            font=("Arial", 11, "bold"),
            bg="#f5f5f5",
            fg="#1976D2"
        )
        self.percent_label.pack(pady=(5, 15))
        
        # Frame de estadísticas (Grid 2x2)
        stats_frame = tk.Frame(main_frame, bg="#f5f5f5")
        stats_frame.pack(pady=(0, 15), fill=tk.X)
        
        # Configurar grid
        stats_frame.columnconfigure(0, weight=1)
        stats_frame.columnconfigure(1, weight=1)
        
        # Crear cajas de estadísticas
        self.stat_procesados = self._create_stat_box(
            stats_frame, "📁 Archivos Procesados", "0/0", 0, 0
        )
        
        self.stat_tiempo = self._create_stat_box(
            stats_frame, "⏱️ Tiempo Transcurrido", "0s", 0, 1
        )
        
        self.stat_registros = self._create_stat_box(
            stats_frame, "📊 Registros Consolidados", "0", 1, 0
        )
        
        self.stat_errores = self._create_stat_box(
            stats_frame, "⚠️ Errores Detectados", "0", 1, 1
        )
        
        # Frame para archivo actual
        current_frame = tk.LabelFrame(
            main_frame, 
            text="Archivo Actual", 
            font=("Arial", 10, "bold"),
            padx=10, 
            pady=8,
            bg="#f5f5f5",
            fg="#555"
        )
        current_frame.pack(fill=tk.X, pady=(10, 10))
        
        self.current_file_label = tk.Label(
            current_frame, 
            text="Iniciando proceso...", 
            font=("Arial", 9),
            anchor="w",
            wraplength=590,
            bg="#f5f5f5",
            fg="#333"
        )
        self.current_file_label.pack(fill=tk.X)
        
        # Frame para log de actividad
        log_frame = tk.LabelFrame(
            main_frame, 
            text="Log de Actividad", 
            font=("Arial", 10, "bold"),
            padx=5, 
            pady=5,
            bg="#f5f5f5",
            fg="#555"
        )
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))
        
        # Área de texto scrollable para log
        self.log_text = scrolledtext.ScrolledText(
            log_frame, 
            height=10, 
            width=75,
            font=("Courier New", 8),
            bg="#2d2d2d",
            fg="#00ff00",
            wrap=tk.WORD,
            state=tk.DISABLED
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
        # Botón de cancelar (destacado en rojo)
        self.cancel_button = tk.Button(
            main_frame,
            text="❌ Cancelar Proceso",
            command=self.on_cancel,
            bg="#f44336",
            fg="white",
            font=("Arial", 11, "bold"),
            relief=tk.RAISED,
            padx=20,
            pady=12,
            cursor="hand2",
            activebackground="#d32f2f",
            activeforeground="white"
        )
        self.cancel_button.pack(fill=tk.X)
    
    def _create_stat_box(self, parent, label, value, row, col):
        """
        Crea una caja de estadística estilizada.
        
        Args:
            parent: Widget padre
            label: Etiqueta descriptiva
            value: Valor inicial
            row: Fila en grid
            col: Columna en grid
        
        Returns:
            Widget Label para el valor (para actualizaciones)
        """
        frame = tk.Frame(
            parent, 
            relief=tk.RIDGE, 
            borderwidth=1, 
            padx=10, 
            pady=10,
            bg="white"
        )
        frame.grid(row=row, column=col, padx=5, pady=5, sticky="nsew")
        
        label_widget = tk.Label(
            frame, 
            text=label, 
            font=("Arial", 9),
            fg="#666",
            bg="white"
        )
        label_widget.pack()
        
        value_widget = tk.Label(
            frame, 
            text=value, 
            font=("Arial", 13, "bold"),
            bg="white",
            fg="#333"
        )
        value_widget.pack()
        
        return value_widget
    
    def _check_queue(self):
        """
        Verifica periódicamente la cola de actualizaciones del thread.
        Se ejecuta en el thread principal de tkinter.
        """
        try:
            # Procesar todos los mensajes pendientes en la cola
            while True:
                msg = self.update_queue.get_nowait()
                
                if msg['type'] == 'update':
                    self._update_ui(
                        msg['filename'], 
                        msg['current'], 
                        msg['registros_nuevos'],
                        msg['tiene_error']
                    )
                
                elif msg['type'] == 'complete':
                    self.processing_complete = True
                    self._on_complete()
                    return
                
                elif msg['type'] == 'cancelled':
                    self._on_cancelled()
                    return
        
        except queue.Empty:
            pass
        
        # Continuar verificando si no está cancelado o completo
        if not self.cancelled and not self.processing_complete:
            self.window.after(50, self._check_queue)
    
    def _update_ui(self, filename, current, registros_nuevos, tiene_error):
        """
        Actualiza todos los elementos de la interfaz.
        
        Args:
            filename: Nombre del archivo siendo procesado
            current: Número de archivos procesados
            registros_nuevos: Cantidad de registros agregados
            tiene_error: Booleano indicando si hubo error
        """
        self.current = current
        self.registros_count += registros_nuevos
        if tiene_error:
            self.errores_count += 1
        
        # Actualizar barra de progreso
        self.progress['value'] = current
        percentage = int((current / self.total) * 100)
        self.percent_label.config(text=f"{percentage}% completado")
        
        # Actualizar estadísticas
        self.stat_procesados.config(text=f"{current}/{self.total}")
        
        elapsed = int(time.time() - self.start_time)
        mins, secs = divmod(elapsed, 60)
        self.stat_tiempo.config(text=f"{mins}m {secs}s")
        
        self.stat_registros.config(text=f"{self.registros_count:,}")
        self.stat_errores.config(
            text=str(self.errores_count),
            fg="#f44336" if self.errores_count > 0 else "#4caf50"
        )
        
        # Actualizar archivo actual
        self.current_file_label.config(text=filename)
        
        # Agregar entrada al log
        status = "✗ ERROR" if tiene_error else "✓ OK"
        timestamp = time.strftime("%H:%M:%S")
        self._add_log_entry(f"[{timestamp}] {status} - {filename}")
        
        # Forzar actualización de la ventana
        self.window.update_idletasks()
    
    def _add_log_entry(self, text):
        """
        Agrega una entrada al log con scroll automático.
        
        Args:
            text: Texto a agregar al log
        """
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, text + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
    
    def on_cancel(self):
        """
        Manejador del botón cancelar.
        Solicita confirmación antes de cancelar el proceso.
        """
        if self.processing_complete:
            self.window.destroy()
            return
        
        # Solicitar confirmación
        response = messagebox.askyesno(
            "Confirmar Cancelación",
            "¿Está seguro que desea cancelar el proceso?\n\n"
            "El progreso actual se guardará parcialmente.",
            parent=self.window
        )
        
        if response:
            self.cancelled = True
            self.cancel_button.config(
                text="⏳ Cancelando...",
                state=tk.DISABLED,
                bg="#999"
            )
            self._add_log_entry("\n⚠️ CANCELACIÓN SOLICITADA - Finalizando archivos en curso...")
    
    def _on_complete(self):
        """Maneja la finalización exitosa del proceso"""
        self.cancel_button.config(
            text="✅ Proceso Completado",
            bg="#4caf50",
            state=tk.DISABLED
        )
        self._add_log_entry("\n✅ PROCESO COMPLETADO EXITOSAMENTE")
        
        # Cerrar automáticamente después de 2 segundos
        self.window.after(2000, self.window.destroy)
    
    def _on_cancelled(self):
        """Maneja la cancelación del proceso"""
        self._add_log_entry("❌ PROCESO CANCELADO POR EL USUARIO")
        
        # Cerrar después de 1 segundo
        self.window.after(1000, self.window.destroy)
    
    def update_from_thread(self, filename, current, registros_nuevos=0, tiene_error=False):
        """
        Método thread-safe para actualizar la ventana desde el thread de procesamiento.
        
        Args:
            filename: Nombre del archivo
            current: Contador actual
            registros_nuevos: Registros agregados
            tiene_error: Si hubo error
        """
        self.update_queue.put({
            'type': 'update',
            'filename': filename,
            'current': current,
            'registros_nuevos': registros_nuevos,
            'tiene_error': tiene_error
        })
    
    def complete(self):
        """Notifica que el procesamiento ha finalizado exitosamente"""
        self.update_queue.put({'type': 'complete'})
    
    def cancelled_complete(self):
        """Notifica que el procesamiento fue cancelado"""
        self.update_queue.put({'type': 'cancelled'})
    
    def is_cancelled(self):
        """
        Verifica si el usuario ha solicitado cancelación.
        
        Returns:
            True si se solicitó cancelación, False si no
        """
        return self.cancelled


# ------------------ UTILIDADES ------------------
def procesar_columnas_resultados(df, errores, archivo_nombre):
    """
    Procesa las columnas de resultados de laboratorio según la siguiente lógica:
    1. Identifica filas que tienen al menos un resultado > 0
    2. Descarta filas sin ningún resultado válido (todas vacías o ≤ 0)
    3. Para filas válidas: rellena con 0 todos los valores que no sean > 0
    
    Args:
        df: DataFrame de Polars con datos de laboratorio
        errores: Lista para registrar errores encontrados
        archivo_nombre: Nombre del archivo siendo procesado
    
    Returns:
        DataFrame de Polars con filas válidas y valores normalizados
    """
    print(f"   DEBUG: Procesando columnas de resultados...")
    print(f"   DEBUG: Filas iniciales: {len(df)}")
    
    # Verificar que existan las columnas de resultados
    columnas_faltantes = [col for col in COLUMNAS_RESULTADOS if col not in df.columns]
    if columnas_faltantes:
        print(f"   ❌ ERROR: Faltan columnas de resultados: {columnas_faltantes}")
        print(f"   Columnas disponibles: {df.columns}")
        return pl.DataFrame()  # Retornar DataFrame vacío
    
    # Crear máscara booleana: True si la fila tiene al menos una columna resultado > 0
    mask_valido = pl.any_horizontal([
        pl.col(col) > 0 
        for col in COLUMNAS_RESULTADOS
    ])
    
    # Separar filas inválidas para registro de errores
    df_invalido = df.filter(~mask_valido)
    
    print(f"   DEBUG: Filas sin resultados válidos (descartadas): {len(df_invalido)}")
    
    # Registrar filas descartadas en el log de errores
    if not df_invalido.is_empty():
        # Convertir a diccionarios para iteración (necesario para logging detallado)
        for row_dict in df_invalido.to_dicts():
            errores.append({
                "Archivo": archivo_nombre,
                "Tipo Error": "Fila descartada: sin resultados válidos",
                "Detalle": row_dict
            })
    
    # Conservar solo filas con al menos un resultado > 0
    df = df.filter(mask_valido)
    
    print(f"   DEBUG: Filas con resultados válidos (conservadas): {len(df)}")
    
    if df.is_empty():
        print(f"   ❌ ADVERTENCIA: NO quedan filas después de filtrar por resultados > 0")
        print(f"   Esto significa que TODAS las filas tienen resultados ≤ 0 o nulos")
        return df
    
    # Para las filas válidas: rellenar con 0 todos los valores que no sean > 0
    # Esto incluye: NaN, valores negativos, ceros, etc.
    df = df.with_columns([
        when((pl.col(col).is_null()) | (pl.col(col) <= 0))
        .then(0)
        .otherwise(pl.col(col))
        .alias(col)
        for col in COLUMNAS_RESULTADOS
    ])
    
    return df


def normalize_text(text: str) -> str:
    """
    Normaliza texto removiendo acentos y convirtiendo a mayúsculas.
    
    Args:
        text: Texto a normalizar
    
    Returns:
        Texto en mayúsculas sin acentos
    """
    text = unicodedata.normalize("NFD", str(text))
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    return text.upper()


def extraer_variables_nombre(nombre):
    """
    Extrae variables del nombre de archivo usando expresión regular.
    Formato esperado: NIT-DIVIPOLA-USP-Nombre-FECHA_INICIO-FECHA_FINAL
    
    Args:
        nombre: Nombre del archivo
    
    Returns:
        Diccionario con variables extraídas o None si no coincide el patrón
    """
    patron = r"^(?P<NIT>\d+)-(?P<DIVIPOLA>\d+)-(?P<USP>\d+[^-]*)-[A-Za-z ]+-(?P<FECHA_INICIO>\d{4}-\d{2}-\d{2})-(?P<FECHA_FINAL>\d{4}-\d{2}-\d{2})"
    m = re.match(patron, nombre)
    if m:
        return {
            "Extracted_NIT": m["NIT"],
            "Extracted_divipola": m["DIVIPOLA"],
            "Extracted_usp_codigo": m["USP"],
            "Extracted_fecha_inicio": m["FECHA_INICIO"],
            "Extracted_fecha_final": m["FECHA_FINAL"],
            "periodo-archivo_BUSQ": f"{m['FECHA_INICIO']}-{m['FECHA_FINAL']}",
            "PLANTA_BUSQ": f"{m['NIT']}-{m['DIVIPOLA']}-{m['USP']}"
        }
    # Retornar diccionario con valores None si no coincide el patrón
    return {k: None for k in [
        "Extracted_NIT",
        "Extracted_divipola",
        "Extracted_usp_codigo",
        "Extracted_fecha_inicio",
        "Extracted_fecha_final",
        "periodo-archivo_BUSQ",
        "PLANTA_BUSQ"
    ]}


def es_laboratorio(filename):
    """
    Determina si un archivo corresponde a datos de laboratorio
    basándose en palabras clave en el nombre.
    
    Args:
        filename: Ruta completa del archivo
    
    Returns:
        True si es archivo de laboratorio, False si no
    """
    nombre = os.path.basename(filename)
    
    # Excluir archivos que contengan estas palabras (otros tipos de datos)
    palabras_excluir = ["DEPARTAMENTO", "MUNICIPIO", "PROVEEDOR", "compilado", "COMPILADO"]
    
    if any(word in nombre.upper() for word in palabras_excluir):
        return False
    
    return True


# ------------------ FILTRADO CORRECCIÓN ------------------
def tiene_corregido(nombre):
    """
    Detecta si el nombre del archivo indica que es una versión corregida.
    
    Args:
        nombre: Nombre del archivo
    
    Returns:
        True si contiene palabras indicativas de corrección
    """
    norm = normalize_text(nombre)
    return any(pal in norm for pal in ["CORREGIDO", "CORRECCION", "CORRECION"])


def clave_base(nombre):
    """
    Extrae la clave base del nombre de archivo, removiendo sufijos de corrección
    y timestamps para agrupar versiones del mismo archivo.
    
    Args:
        nombre: Nombre del archivo (con o sin extensión)
    
    Returns:
        Clave base normalizada para comparación
    """
    # Remover extensión
    sin_ext = os.path.splitext(nombre)[0]
    
    # Normalizar texto
    norm = normalize_text(sin_ext)
    
    # Intentar extraer patrón base (NIT-DIVIPOLA-USP-Nombre-FECHA_INICIO-FECHA_FINAL)
    patron = r"^(\d+-\d+-\d+-[A-Za-z ]+-\d{4}-\d{2}-\d{2}-\d{4}-\d{2}-\d{2})"
    m = re.match(patron, norm)
    if m:
        return m.group(1)
    
    # Remover sufijos de corrección
    norm = re.sub(r"(CORREGIDO.*|CORRECCION.*|CORRECION.*)", "", norm)
    
    # Remover timestamps finales (formato: -DD_MM_YYYY)
    norm = re.sub(r"-\d+_\d+_\d+$", "", norm)
    
    return norm.strip(" _-")


def leer_contenido_excel(filepath):
    """
    Lee el contenido de un archivo Excel usando pandas (más compatible).
    Busca hojas con "REG" en el nombre, o usa la primera hoja disponible.
    
    Args:
        filepath: Ruta completa al archivo Excel
    
    Returns:
        DataFrame de Polars con el contenido, o DataFrame vacío si hay error
    """
    try:
        # Usar pandas para lectura (más estable y compatible)
        xls = pd.ExcelFile(filepath)
        
        # Buscar hoja con "REG" en el nombre
        hoja_valida = None
        for hoja in xls.sheet_names:
            if "REG" in hoja.upper():
                hoja_valida = hoja
                break
        
        if hoja_valida is None:
            hoja_valida = xls.sheet_names[0]
        
        # Leer con pandas
        df_pandas = pd.read_excel(xls, sheet_name=hoja_valida)
        
        # Convertir a Polars
        df = pl.from_pandas(df_pandas)
        
        # Eliminar filas completamente vacías
        df = df.filter(~pl.all_horizontal(pl.all().is_null()))
        
        # Filtrar solo columnas que existen en COLS_laboratorio
        columnas_clave = [col for col in COLS_laboratorio if col in df.columns]
        if columnas_clave:
            df = df.select(columnas_clave)
        
        # Normalizar tipos de datos a String para columnas que pueden variar
        # Esto previene errores de SchemaError al concatenar
        columnas_normalizar = [
            "COMPROBANTE DE PAGO",
            "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
            "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
            "CÓDIGO DE LA MUESTRA",
            "CÓDIGO DEL RESULTADO DE LABORATORIO"
        ]
        
        for col in columnas_normalizar:
            if col in df.columns:
                df = df.with_columns(pl.col(col).cast(pl.Utf8).alias(col))
        
        return df
    
    except Exception as e:
        # En caso de error, retornar DataFrame vacío
        return pl.DataFrame()


def archivos_son_duplicados(file1, file2):
    """
    Compara dos archivos Excel para determinar si contienen datos idénticos.
    Usa comparación exacta elemento por elemento.
    
    Args:
        file1: Ruta al primer archivo
        file2: Ruta al segundo archivo
    
    Returns:
        True si los archivos contienen datos idénticos, False si no
    """
    # Leer ambos archivos
    df1 = leer_contenido_excel(file1)
    df2 = leer_contenido_excel(file2)
    
    # Si alguno está vacío o falló la lectura, no son comparables
    if df1.is_empty() or df2.is_empty():
        return False
    
    # Verificar dimensiones
    if df1.shape != df2.shape:
        return False
    
    # Verificar nombres de columnas
    if df1.columns != df2.columns:
        return False
    
    try:
        # Comparación exacta elemento por elemento
        # (df1 == df2) retorna DataFrame de booleanos
        # .select(pl.all().all()) verifica que todos sean True
        # .item() extrae el valor único del resultado
        return (df1 == df2).select(pl.all().all()).item()
    except:
        # En caso de error en comparación (ej: tipos incompatibles)
        return False


def filtrar_priorizando_correccion(files):
    """
    Filtra archivos priorizando versiones corregidas y eliminando duplicados.
    ADVERTENCIA: Lento para >100 archivos (compara contenido).
    
    Lógica:
    1. Agrupa archivos por clave base (mismo documento, diferentes versiones)
    2. Si existe versión "corregida", toma solo esa
    3. Si no, compara contenido y elimina duplicados exactos
    
    Args:
        files: Lista de rutas de archivos a procesar
    
    Returns:
        Tupla (archivos_seleccionados, archivos_descartados)
        - archivos_seleccionados: Lista de archivos a procesar
        - archivos_descartados: Lista de tuplas (nombre_archivo, motivo_descarte)
    """
    # Agrupar archivos por clave base
    grupos = {}
    for fn in files:
        base = clave_base(os.path.basename(fn))
        grupos.setdefault(base, []).append(fn)
    
    resultado = []
    archivos_no_tomados = []
    
    # Procesar cada grupo de archivos relacionados
    for base, lista in grupos.items():
        # Buscar versiones corregidas
        corregidos = [f for f in lista if tiene_corregido(f)]
        
        if corregidos:
            # Si hay versión corregida, tomar solo la primera
            resultado.append(corregidos[0])
            # Descartar todas las demás versiones
            for nt in lista:
                if nt != corregidos[0]:
                    archivos_no_tomados.append((os.path.basename(nt), "Existía versión corregida"))
        
        else:
            # Si no hay versión corregida, comparar contenido para eliminar duplicados
            tomados = []
            no_tomados = []
            
            for f in lista:
                if not tomados:
                    # Tomar el primer archivo del grupo
                    tomados.append(f)
                else:
                    # Comparar con archivos ya tomados
                    es_duplicado = False
                    for t in tomados:
                        if archivos_son_duplicados(t, f):
                            es_duplicado = True
                            break
                    
                    if es_duplicado:
                        no_tomados.append(f)
                    else:
                        # No es duplicado, agregar a la lista de tomados
                        tomados.append(f)
            
            # Agregar archivos únicos al resultado
            resultado.extend(tomados)
            
            # Registrar duplicados descartados
            for nt in no_tomados:
                archivos_no_tomados.append((os.path.basename(nt), "Archivo duplicado"))
    
    return resultado, archivos_no_tomados


def filtrar_priorizando_correccion_rapido(files):
    """
    Versión RÁPIDA del filtrado de archivos.
    NO compara contenido, solo prioriza versiones "CORREGIDO" por nombre.
    
    Usar para conjuntos grandes de archivos (>100).
    
    Args:
        files: Lista de rutas de archivos a procesar
    
    Returns:
        Tupla (archivos_seleccionados, archivos_descartados)
    """
    print(f"   Agrupando {len(files)} archivos por nombre base...")
    
    # Agrupar archivos por clave base
    grupos = {}
    for fn in files:
        base = clave_base(os.path.basename(fn))
        grupos.setdefault(base, []).append(fn)
    
    print(f"   Grupos únicos encontrados: {len(grupos)}")
    
    resultado = []
    archivos_no_tomados = []
    
    # Procesar cada grupo
    for idx, (base, lista) in enumerate(grupos.items(), 1):
        if idx % 100 == 0:
            print(f"   Procesando grupo {idx}/{len(grupos)}...")
        
        # Buscar versiones corregidas
        corregidos = [f for f in lista if tiene_corregido(f)]
        
        if corregidos:
            # Tomar la primera versión corregida
            resultado.append(corregidos[0])
            # Descartar las demás
            for nt in lista:
                if nt != corregidos[0]:
                    archivos_no_tomados.append((os.path.basename(nt), "Existía versión corregida"))
        else:
            # Si no hay correcciones, tomar el primer archivo del grupo
            # NO comparar contenido (ahorra tiempo)
            resultado.append(lista[0])
            
            # Descartar los demás como "posibles duplicados"
            for nt in lista[1:]:
                archivos_no_tomados.append((os.path.basename(nt), "Posible duplicado (no verificado)"))
    
    print(f"   ✓ Filtrado completado: {len(resultado)} archivos seleccionados")
    
    return resultado, archivos_no_tomados


# ------------------ FECHAS ------------------
def convertir_columnas_fecha(df, columnas):
    """
    Convierte columnas a formato de fecha y las formatea como DD/MM/YYYY.
    Maneja múltiples formatos de entrada y valores inválidos.
    
    Args:
        df: DataFrame de Polars
        columnas: Lista de nombres de columnas a convertir
    
    Returns:
        DataFrame con columnas de fecha formateadas
    """
    for col_name in columnas:
        if col_name in df.columns:
            # Intentar convertir a datetime con manejo de errores flexible
            # strict=False permite que valores inválidos se conviertan a null
            df = df.with_columns([
                pl.col(col_name)
                .cast(pl.Utf8)  # Asegurar que sea string primero
                .str.to_datetime(format="%Y-%m-%d", strict=False)  # Intentar formato ISO
                .fill_null(
                    pl.col(col_name)
                    .cast(pl.Utf8)
                    .str.to_datetime(format="%d/%m/%Y", strict=False)  # Intentar formato DD/MM/YYYY
                )
                .fill_null(
                    pl.col(col_name)
                    .cast(pl.Utf8)
                    .str.to_datetime(strict=False)  # Intentar detección automática
                )
                .dt.strftime('%d/%m/%Y')  # Formatear salida
                .alias(col_name)
            ])
    
    return df


# ------------------ CONSOLIDACIÓN PRINCIPAL ------------------
def consolidar_laboratorio_carpeta(folder, save_path_final):
    """
    Función principal que consolida todos los archivos de laboratorio de una carpeta.
    Ejecuta en un thread separado para permitir cancelación sin bloquear la UI.
    
    Proceso:
    1. Busca todos los archivos .xlsx en la carpeta
    2. Filtra archivos de laboratorio (excluye departamento, municipio, proveedor)
    3. Prioriza versiones corregidas y elimina duplicados
    4. Lee y procesa cada archivo válido
    5. Consolida todos los datos en un único DataFrame
    6. Genera archivo Excel con 3 hojas: datos, errores, archivos no tomados
    
    Args:
        folder: Ruta de la carpeta con archivos Excel
        save_path_final: Ruta donde guardar el archivo consolidado
    """
    
    # Variable compartida para la ventana de progreso
    progress_window = [None]
    
    def worker():
        """
        Función worker que ejecuta en thread separado.
        Realiza el procesamiento real de archivos.
        """
        try:
            print("\n" + "="*70)
            print("DEBUG: Iniciando worker thread...")
            print("="*70)
            inicio = time.time()
            
            # Buscar todos los archivos Excel en la carpeta
            todos = glob.glob(os.path.join(folder, "*.xlsx"))
            print(f"DEBUG: Archivos .xlsx encontrados: {len(todos)}")
            candidatos = []
            archivos_no_tomados = []

            # Filtrar archivos de laboratorio vs otros tipos
            for f in todos:
                if es_laboratorio(f):
                    candidatos.append(f)
                else:
                    razon = "Nombre no corresponde a laboratorio"
                    nombre_archivo = os.path.basename(f)
                    
                    # Determinar razón específica de exclusión
                    if "COMPILADO" in nombre_archivo.upper():
                        razon = "Archivo de salida compilado (excluido automáticamente)"
                    elif any(word in nombre_archivo.upper() for word in ["DEPARTAMENTO", "MUNICIPIO", "PROVEEDOR"]):
                        razon = "Nombre contiene palabras excluidas (DEPARTAMENTO/MUNICIPIO/PROVEEDOR)"
                    
                    archivos_no_tomados.append((nombre_archivo, razon))
            
            print(f"DEBUG: Candidatos de laboratorio: {len(candidatos)}")
            print(f"DEBUG: Archivos excluidos automáticamente: {len(archivos_no_tomados)}")

            # Filtrar priorizando correcciones y eliminando duplicados
            # OPTIMIZACIÓN: Para 700+ archivos, desactivar comparación de contenido
            if len(candidatos) > 100:
                print(f"DEBUG: ⚡ MODO RÁPIDO activado ({len(candidatos)} archivos)")
                print(f"DEBUG: Solo se priorizarán versiones 'CORREGIDO', sin comparar contenido")
                files_filtrados, duplicados_descartados = filtrar_priorizando_correccion_rapido(candidatos)
            else:
                files_filtrados, duplicados_descartados = filtrar_priorizando_correccion(candidatos)
            
            archivos_no_tomados.extend(duplicados_descartados)
            
            print(f"DEBUG: Archivos después de filtrar duplicados: {len(files_filtrados)}")
            print(f"DEBUG: Archivos descartados: {len(archivos_no_tomados)}")

            # Listas para acumular registros y errores
            registros = []
            errores = []
            
            print(f"DEBUG: Iniciando procesamiento de {len(files_filtrados)} archivos...")
            print("="*70)

            # Procesar cada archivo filtrado
            for idx, filename in enumerate(files_filtrados, 1):
                print(f"\nDEBUG: [{idx}/{len(files_filtrados)}] Procesando: {os.path.basename(filename)}")
                
                # Verificar si el usuario solicitó cancelación
                if progress_window[0] and progress_window[0].is_cancelled():
                    print("DEBUG: Cancelación detectada, guardando progreso parcial...")
                    # Guardar progreso parcial y salir
                    progress_window[0].cancelled_complete()
                    guardar_progreso_parcial(
                        registros, errores, archivos_no_tomados, 
                        save_path_final, cancelado=True
                    )
                    return
                
                try:
                    # Leer archivo Excel usando pandas (más compatible que fastexcel)
                    xls = pd.ExcelFile(filename)
                    
                    # Buscar hoja con "REG" en el nombre
                    hoja = None
                    for h in xls.sheet_names:
                        if "REG" in h.upper():
                            hoja = h
                            break
                    
                    if hoja is None:
                        hoja = xls.sheet_names[0]
                    
                    print(f"   DEBUG: Leyendo hoja: {hoja}")
                    
                    # Leer con pandas y convertir a Polars
                    df_pandas = pd.read_excel(filename, sheet_name=hoja)
                    df = pl.from_pandas(df_pandas)
                    
                    print(f"   DEBUG: Filas leídas: {len(df)}, Columnas: {len(df.columns)}")
                    
                    # Procesar columnas de resultados (filtrar y normalizar)
                    df = procesar_columnas_resultados(df, errores, os.path.basename(filename))
                    
                    if df.is_empty():
                        print(f"   ❌ ERROR: DataFrame vacío después de procesar resultados")
                        print(f"   El archivo no tiene filas con resultados > 0 en las columnas de análisis")
                        
                        errores.append({
                            "Archivo": os.path.basename(filename),
                            "Tipo Error": "Sin resultados válidos",
                            "Detalle": "Todas las filas tienen resultados ≤ 0 o nulos en columnas de análisis"
                        })
                        archivos_no_tomados.append((os.path.basename(filename), "Sin resultados válidos"))
                        
                        # Actualizar ventana con error
                        if progress_window[0]:
                            progress_window[0].update_from_thread(
                                os.path.basename(filename),
                                idx,
                                registros_nuevos=0,
                                tiene_error=True
                            )
                        continue
                    
                    print(f"   ✓ Archivo leído: {len(df)} registros válidos")
                    
                    # Actualizar ventana de progreso (éxito)
                    if progress_window[0]:
                        progress_window[0].update_from_thread(
                            os.path.basename(filename),
                            idx,
                            registros_nuevos=len(df) if not df.is_empty() else 0,
                            tiene_error=False
                        )
                    
                except Exception as e:
                    # Registrar error de lectura
                    errores.append({
                        "Archivo": os.path.basename(filename),
                        "Tipo Error": "Error al leer archivo",
                        "Detalle": str(e)
                    })
                    archivos_no_tomados.append((os.path.basename(filename), "Error al leer archivo"))
                    
                    # Actualizar ventana de progreso (error)
                    if progress_window[0]:
                        progress_window[0].update_from_thread(
                            os.path.basename(filename),
                            idx,
                            registros_nuevos=0,
                            tiene_error=True
                        )
                    continue

                # Verificar que existan todas las columnas obligatorias
                faltan = [col for col in COLUMNAS_OBLIGATORIAS if col not in df.columns]
                if faltan:
                    print(f"   ❌ ERROR: Faltan columnas obligatorias")
                    print(f"      Columnas faltantes: {faltan}")
                    print(f"      Columnas en archivo: {df.columns.tolist()}")
                    
                    errores.append({
                        "Archivo": os.path.basename(filename),
                        "Tipo Error": "Faltan columnas",
                        "Detalle": str(faltan)
                    })
                    archivos_no_tomados.append((os.path.basename(filename), "Faltan columnas requeridas"))
                    continue

                # Eliminar filas completamente vacías
                df = df.filter(~pl.all_horizontal(pl.all().is_null()))
                
                # Eliminar filas con nulos en columnas obligatorias
                df = df.filter(
                    ~pl.any_horizontal([pl.col(c).is_null() for c in COLUMNAS_OBLIGATORIAS])
                )

                # Verificar que queden datos después de filtros
                if df.is_empty():
                    print(f"   ❌ ERROR: Sin datos válidos después de filtros")
                    print(f"      Todas las filas fueron eliminadas por nulos en columnas obligatorias")
                    
                    errores.append({
                        "Archivo": os.path.basename(filename),
                        "Tipo Error": "Sin datos válidos",
                        "Detalle": "Todas las filas fueron eliminadas por nulos"
                    })
                    archivos_no_tomados.append((os.path.basename(filename), "Sin datos válidos"))
                    continue

                # Extraer variables del nombre del archivo
                vextra = extraer_variables_nombre(os.path.basename(filename))
                
                # Agregar columnas extraídas del nombre de archivo
                for k, v in vextra.items():
                    df = df.with_columns(pl.lit(v).alias(k))
                
                # Agregar columna con nombre de archivo fuente
                df = df.with_columns(pl.lit(os.path.basename(filename)).alias("Source.Name"))

                # Crear columna de búsqueda para COMPROBANTE DE PAGO
                if "COMPROBANTE DE PAGO" in df.columns:
                    df = df.with_columns(
                        pl.col("COMPROBANTE DE PAGO").alias("COMPROBANTE DE PAGO_BUSQ")
                    )

                # Crear columna de búsqueda única concatenando campos clave
                columnas_busq = [
                    "COMPROBANTE DE PAGO",
                    "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
                    "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
                    "FECHA DE LIQUIDACIÓN"
                ]
                
                # Concatenar columnas de búsqueda con separador "|"
                df = df.with_columns([
                    pl.concat_str([
                        pl.col(col).cast(pl.Utf8) 
                        for col in columnas_busq
                    ], separator='|').alias("BUSQ_laboratorio")
                ])
                
                # IMPORTANTE: Normalizar tipos de datos para evitar errores de concatenación
                # Convertir columnas que pueden tener tipos mixtos a String
                columnas_a_string = [
                    "COMPROBANTE DE PAGO",
                    "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
                    "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
                    "CÓDIGO DE LA MUESTRA",
                    "CÓDIGO DEL RESULTADO DE LABORATORIO"
                ]
                
                for col in columnas_a_string:
                    if col in df.columns:
                        df = df.with_columns(pl.col(col).cast(pl.Utf8).alias(col))
                
                print(f"   DEBUG: Tipos de datos normalizados a String para concatenación")

                # Agregar DataFrame procesado a la lista de registros
                registros.append(df)

            # Consolidar todos los DataFrames en uno solo
            print(f"\n{'='*70}")
            print(f"DEBUG: Consolidando {len(registros)} DataFrames...")
            
            if registros:
                # Mostrar información de esquemas para debug
                print(f"DEBUG: Verificando compatibilidad de esquemas...")
                
                if len(registros) > 1:
                    # Comparar esquemas del primer y segundo DataFrame
                    schema_1 = registros[0].schema
                    schema_2 = registros[1].schema
                    
                    diferencias = []
                    for col in schema_1:
                        if col in schema_2:
                            if schema_1[col] != schema_2[col]:
                                diferencias.append(f"{col}: {schema_1[col]} vs {schema_2[col]}")
                    
                    if diferencias:
                        print(f"DEBUG: ⚠️  Diferencias de tipos detectadas:")
                        for diff in diferencias[:5]:  # Mostrar máximo 5
                            print(f"   - {diff}")
                
                try:
                    # Concatenar verticalmente todos los DataFrames
                    df_final = pl.concat(registros, how='vertical')
                    print(f"DEBUG: ✓ Concatenación exitosa")
                    print(f"DEBUG: Total registros después de concatenar: {len(df_final)}")
                
                except pl.exceptions.SchemaError as e:
                    print(f"DEBUG: ❌ ERROR de esquema al concatenar")
                    print(f"DEBUG: {str(e)}")
                    print(f"DEBUG: Intentando concatenación con alineación de esquemas...")
                    
                    # Estrategia alternativa: convertir TODO a String antes de concatenar
                    registros_str = []
                    for df in registros:
                        df_str = df.with_columns([
                            pl.col(col).cast(pl.Utf8).alias(col)
                            for col in df.columns
                        ])
                        registros_str.append(df_str)
                    
                    df_final = pl.concat(registros_str, how='vertical')
                    print(f"DEBUG: ✓ Concatenación exitosa con conversión a String")
                    print(f"DEBUG: Total registros después de concatenar: {len(df_final)}")
                
                # Eliminar duplicados basándose en todas las columnas de laboratorio
                df_final = df_final.unique(subset=COLS_laboratorio, keep='first')
                print(f"DEBUG: Registros después de eliminar duplicados: {len(df_final)}")
                
                # Convertir columnas de fecha al formato DD/MM/YYYY
                columnas_fecha = [
                    "FECHA DE LIQUIDACIÓN",
                    "FECHA DE TOMA DE LAS MUESTRAS",
                    "FECHA DEL ANÁLISIS DE CALIDAD COMPOSICIONAL E HIGIÉNICA"
                ]
                df_final = convertir_columnas_fecha(df_final, columnas_fecha)
                print(f"DEBUG: Fechas convertidas correctamente")
            else:
                # Si no hay registros válidos, crear DataFrame vacío
                df_final = pl.DataFrame()
                print(f"DEBUG: ⚠️  No hay registros válidos para consolidar")

            # Crear DataFrame con archivos no tomados (usar pandas directamente)
            df_no_tomados_pd = pd.DataFrame(archivos_no_tomados, columns=["Archivo", "Motivo"])
            
            # Crear DataFrame de errores con pandas (evita necesidad de PyArrow)
            df_errores_pd = pd.DataFrame(errores)

            # Escribir archivo Excel con múltiples hojas
            print(f"\nDEBUG: Escribiendo archivo Excel...")
            print(f"DEBUG: Ruta de salida: {save_path_final}")
            
            try:
                with pd.ExcelWriter(save_path_final, engine='xlsxwriter') as writer:
                    # Hoja 1: Datos consolidados
                    if not df_final.is_empty():
                        # Filtrar columnas "Unnamed" antes de exportar
                        df_export = df_final.select([
                            col for col in df_final.columns 
                            if not col.startswith('Unnamed')
                        ])
                        print(f"DEBUG: Exportando {len(df_export)} registros a Excel...")
                        print(f"DEBUG: Columnas a exportar: {len(df_export.columns)}")
                        
                        # Convertir Polars a pandas (requiere PyArrow)
                        if PYARROW_DISPONIBLE:
                            df_export.to_pandas().to_excel(
                                writer, sheet_name="compilacion laboratorio", index=False
                            )
                        else:
                            # Fallback sin PyArrow (más lento)
                            print("DEBUG: Usando fallback CSV (PyArrow no disponible)")
                            df_export.write_csv("temp_export.csv")
                            pd.read_csv("temp_export.csv").to_excel(
                                writer, sheet_name="compilacion laboratorio", index=False
                            )
                            os.remove("temp_export.csv")
                        
                        print("DEBUG: ✓ Hoja 'compilacion laboratorio' escrita")
                    else:
                        pd.DataFrame().to_excel(
                            writer, sheet_name="compilacion laboratorio", index=False
                        )
                        print("DEBUG: ⚠️  Hoja 'compilacion laboratorio' vacía (sin datos)")
                    
                    # Hoja 2: Errores encontrados (ya es pandas, no necesita conversión)
                    df_errores_pd.to_excel(
                        writer, sheet_name="errores en compilacion", index=False
                    )
                    print(f"DEBUG: ✓ Hoja 'errores en compilacion' escrita ({len(df_errores_pd)} errores)")
                    
                    # Hoja 3: Archivos no incluidos (ya es pandas)
                    df_no_tomados_pd.to_excel(
                        writer, sheet_name="archivos no tomados", index=False
                    )
                    print(f"DEBUG: ✓ Hoja 'archivos no tomados' escrita ({len(df_no_tomados_pd)} archivos)")
                
                print(f"DEBUG: ✅ Archivo Excel guardado exitosamente")
                
            except Exception as e:
                print(f"DEBUG: ❌ ERROR al escribir Excel: {str(e)}")
                raise

            # Crear archivo de log con detalles de errores
            log_path = save_path_final.replace(".xlsx", ".log")
            with open(log_path, "w", encoding="utf-8") as log_file:
                for err in errores:
                    log_file.write(f"{err['Tipo Error']}: {err['Detalle']}\n")
            print(f"DEBUG: ✓ Archivo log creado: {log_path}")

            # Calcular tiempo de ejecución
            fin = time.time()
            tiempo_total = fin - inicio
            print(f"\n{'='*70}")
            print(f"DEBUG: ✅ PROCESO COMPLETADO EXITOSAMENTE")
            print(f"DEBUG: Tiempo total: {tiempo_total:.2f} segundos")
            print(f"DEBUG: Registros finales: {len(df_final) if not df_final.is_empty() else 0}")
            print(f"{'='*70}\n")
            
            # Notificar completación a la ventana de progreso
            if progress_window[0]:
                progress_window[0].complete()
            
            # Mostrar resumen final en ventana de diálogo
            tk.Tk().withdraw()
            messagebox.showinfo(
                "✅ Proceso Completado",
                f"Archivos procesados: {len(files_filtrados)}\n"
                f"Registros consolidados: {len(df_final) if not df_final.is_empty() else 0}\n"
                f"Archivos no tomados: {len(df_no_tomados_pd)}\n"
                f"Errores: {len(errores)}\n"
                f"Tiempo: {tiempo_total:.2f} s\n\n"
                f"Archivo guardado en:\n{save_path_final}"
            )
        
        except Exception as e:
            # Error catastrófico no manejado
            print(f"\n{'='*70}")
            print(f"DEBUG: ❌ ERROR CRÍTICO EN WORKER THREAD")
            print(f"{'='*70}")
            print(f"Tipo: {type(e).__name__}")
            print(f"Mensaje: {str(e)}")
            
            import traceback
            print("\nTraceback completo:")
            traceback.print_exc()
            print(f"{'='*70}\n")
            
            if progress_window[0]:
                progress_window[0].cancelled_complete()
            
            tk.Tk().withdraw()
            messagebox.showerror(
                "❌ Error Crítico",
                f"Error inesperado durante el procesamiento:\n\n"
                f"{type(e).__name__}: {str(e)}\n\n"
                f"Revise la consola para más detalles."
            )
    
    # Contar archivos para inicializar ventana de progreso
    print("\nDEBUG: Contando archivos para inicializar ventana...")
    todos = glob.glob(os.path.join(folder, "*.xlsx"))
    candidatos = [f for f in todos if es_laboratorio(f)]
    
    # Usar modo rápido para >100 archivos
    if len(candidatos) > 100:
        print(f"DEBUG: ⚡ MODO RÁPIDO activado ({len(candidatos)} archivos)")
        files_filtrados, _ = filtrar_priorizando_correccion_rapido(candidatos)
    else:
        files_filtrados, _ = filtrar_priorizando_correccion(candidatos)
    
    total_files = len(files_filtrados)
    
    print(f"DEBUG: Total archivos a procesar: {total_files}")
    
    if total_files == 0:
        tk.Tk().withdraw()
        messagebox.showwarning(
            "Sin Archivos",
            "No se encontraron archivos de laboratorio para procesar en la carpeta seleccionada.\n\n"
            "Verifique que los archivos:\n"
            "- Tengan extensión .xlsx\n"
            "- NO contengan palabras: DEPARTAMENTO, MUNICIPIO, PROVEEDOR"
        )
        return
    
    # Crear ventana de progreso
    print(f"DEBUG: Creando ventana de progreso...")
    progress_window[0] = ProgressWindowDetailedCancelable(total_files)
    
    # Iniciar thread de procesamiento
    print(f"DEBUG: Iniciando thread de procesamiento...")
    thread = threading.Thread(target=worker, daemon=True)
    thread.start()
    print(f"DEBUG: Thread iniciado, abriendo ventana...")
    
    # Mantener la ventana abierta (bloquea hasta que se cierre)
    progress_window[0].window.mainloop()
    print(f"DEBUG: Ventana cerrada, finalizando...")


def guardar_progreso_parcial(registros, errores, archivos_no_tomados, save_path, cancelado=False):
    """
    Guarda el progreso parcial cuando el proceso es cancelado.
    
    Args:
        registros: Lista de DataFrames procesados
        errores: Lista de errores encontrados
        archivos_no_tomados: Lista de archivos no procesados
        save_path: Ruta donde guardar
        cancelado: Si fue cancelado por el usuario
    """
    try:
        # Agregar sufijo al nombre si fue cancelado
        if cancelado:
            base, ext = os.path.splitext(save_path)
            save_path = f"{base}_PARCIAL{ext}"
        
        # Consolidar lo que se haya procesado
        if registros:
            df_final = pl.concat(registros, how='vertical')
            df_final = df_final.unique(subset=COLS_laboratorio, keep='first')
            
            columnas_fecha = [
                "FECHA DE LIQUIDACIÓN",
                "FECHA DE TOMA DE LAS MUESTRAS",
                "FECHA DEL ANÁLISIS DE CALIDAD COMPOSICIONAL E HIGIÉNICA"
            ]
            df_final = convertir_columnas_fecha(df_final, columnas_fecha)
        else:
            df_final = pl.DataFrame()
        
        # Crear DataFrames con pandas directamente (evita PyArrow)
        df_no_tomados_pd = pd.DataFrame(archivos_no_tomados, columns=["Archivo", "Motivo"])
        df_errores_pd = pd.DataFrame(errores)
        
        # Escribir archivo
        with pd.ExcelWriter(save_path, engine='xlsxwriter') as writer:
            if not df_final.is_empty():
                df_export = df_final.select([
                    col for col in df_final.columns 
                    if not col.startswith('Unnamed')
                ])
                # Convertir Polars a pandas
                if PYARROW_DISPONIBLE:
                    df_export.to_pandas().to_excel(
                        writer, sheet_name="compilacion laboratorio", index=False
                    )
                else:
                    # Fallback sin PyArrow
                    df_export.write_csv("temp_export_parcial.csv")
                    pd.read_csv("temp_export_parcial.csv").to_excel(
                        writer, sheet_name="compilacion laboratorio", index=False
                    )
                    os.remove("temp_export_parcial.csv")
            else:
                pd.DataFrame().to_excel(
                    writer, sheet_name="compilacion laboratorio", index=False
                )
            
            # Escribir errores y archivos no tomados (ya son pandas)
            df_errores_pd.to_excel(
                writer, sheet_name="errores en compilacion", index=False
            )
            
            df_no_tomados_pd.to_excel(
                writer, sheet_name="archivos no tomados", index=False
            )
        
        # Mostrar notificación
        tk.Tk().withdraw()
        messagebox.showinfo(
            "Progreso Guardado",
            f"Se guardó el progreso parcial en:\n{save_path}\n\n"
            f"Registros guardados: {len(df_final) if not df_final.is_empty() else 0}"
        )
    
    except Exception as e:
        tk.Tk().withdraw()
        messagebox.showerror(
            "Error al Guardar",
            f"No se pudo guardar el progreso parcial:\n{str(e)}"
        )


# ------------------ INTERFAZ ------------------
def seleccionar_rutas_y_consolidar():
    """
    Interfaz gráfica para seleccionar carpeta de entrada y archivo de salida.
    Inicia el proceso de consolidación.
    """
    # Verificar dependencias críticas
    if not PYARROW_DISPONIBLE:
        root = tk.Tk()
        root.withdraw()
        respuesta = messagebox.askyesno(
            "Dependencia Faltante: PyArrow",
            "PyArrow no está instalado. Es necesario para la conversión de datos.\n\n"
            "Sin PyArrow, el proceso será más lento y puede fallar.\n\n"
            "Instalar con: pip install pyarrow\n\n"
            "¿Desea continuar de todos modos?",
            icon='warning'
        )
        if not respuesta:
            return
    
    # Crear ventana raíz de Tkinter (oculta)
    root = tk.Tk()
    root.withdraw()
    
    # Diálogo para seleccionar carpeta de entrada
    carpeta = filedialog.askdirectory(title="Seleccione la carpeta de archivos de laboratorio")
    if not carpeta:
        messagebox.showerror("Error", "No se seleccionó ninguna carpeta.")
        return
    
    # Generar nombre sugerido para archivo de salida con fecha actual
    hoy = datetime.date.today()
    nombre_sugerido = f"compilado_laboratorio_{hoy.year}_{hoy.month:02d}_{hoy.day:02d}.xlsx"
    
    # Diálogo para seleccionar ubicación de archivo de salida
    archivo_salida = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        initialfile=nombre_sugerido,
        filetypes=[("Excel files", "*.xlsx")],
        title="Seleccione la ruta para guardar el consolidado de laboratorio"
    )
    if not archivo_salida:
        messagebox.showerror("Error", "No se seleccionó ruta de archivo de salida.")
        return
    
    # Ejecutar consolidación con ventana de progreso
    consolidar_laboratorio_carpeta(carpeta, archivo_salida)


# ------------------ PUNTO DE ENTRADA ------------------
if __name__ == "__main__":
    seleccionar_rutas_y_consolidar()
