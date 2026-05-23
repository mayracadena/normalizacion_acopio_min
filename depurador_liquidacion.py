"""
SISTEMA DE DEPURACIÓN DE DATOS DE LIQUIDACIÓN LÁCTEA
======================================================

Este script depura el archivo consolidado de liquidación generado por consolidado_liquidacion.py

PASOS DE DEPURACIÓN:

PASO 0 - Filtro por CIERRE DE REPORTES:
  Elimina registros donde la columna "CIERRE DE REPORTES" tiene los valores "0" o "EXTEMPORANEOS"
  Mantiene: vacío, "CIERRE DE MES", "RESOLUCION 017 DE 2012"

PASO 1 - Filtro por columna 'duplicado':
  Mantiene: vacío, "Versión más reciente"
  Elimina: "Versión antigua", "sin información"

PASO 2 - Eliminación de duplicados:
  Recalcula duplicados según la columna "clave_duplicacion"
  Elimina duplicados manteniendo solo 1 registro por cada clave_duplicacion

ARCHIVOS GENERADOS:
  - Archivo Excel depurado con timestamp
  - Archivo Excel de estadísticas con razones de eliminación
  - Archivo de log con detalle del proceso

INTERFAZ:
  - Ventana visual con barra de progreso y log de actividad en tiempo real
  - Selección de archivo de entrada mediante interfaz gráfica
  - Selección de carpeta de salida mediante interfaz gráfica

Autor: Sistema de Consolidación
Versión: 3.0
Fecha: 2024-2026
"""

import polars as pl
import pandas as pd
import os
import re
import sys
import queue
import time
import threading
from datetime import datetime
from pathlib import Path
from typing import Dict, List
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import logging


# ============================================================================
# CONFIGURACIÓN DE LOGGING
# ============================================================================
class GestorLogs:
    """Gestiona la creación y escritura de logs"""

    def __init__(self, directorio_salida: str):
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.archivo_log = os.path.join(directorio_salida, f"depuracion_log_{timestamp}.txt")

        self.logger = logging.getLogger(f"depuracion_{timestamp}")
        self.logger.setLevel(logging.INFO)
        self.logger.propagate = False

        fmt = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')

        fh = logging.FileHandler(self.archivo_log, encoding='utf-8')
        fh.setLevel(logging.INFO)
        fh.setFormatter(fmt)

        ch = logging.StreamHandler(sys.stdout)
        ch.setLevel(logging.INFO)
        ch.setFormatter(fmt)

        self.logger.addHandler(fh)
        self.logger.addHandler(ch)

        self.estadisticas = {
            'registros_iniciales': 0,
            'registros_eliminados_paso0': 0,
            'registros_filtrados_paso0': 0,
            'registros_eliminados_paso1': 0,
            'registros_filtrados_paso1': 0,
            'duplicados_encontrados': 0,
            'duplicados_eliminados': 0,
            'registros_finales': 0,
            'total_filas_eliminadas': 0,
            'litros_totales_iniciales': 0.0,
            'litros_totales_finales': 0.0,
            'litros_eliminados': 0.0,
            'litros_eliminados_paso0': 0.0,
            'litros_eliminados_paso1': 0.0,
            'litros_eliminados_paso2': 0.0,
        }

        self.registros_eliminados: List[Dict] = []

    def agregar_registro_eliminado(self, registro: Dict):
        self.registros_eliminados.append(registro)

    def iniciar_procesamiento(self, archivo_entrada: str):
        self.logger.info("=" * 80)
        self.logger.info("SISTEMA DE DEPURACIÓN DE DATOS DE LIQUIDACIÓN")
        self.logger.info("=" * 80)
        self.logger.info(f"Archivo de entrada: {archivo_entrada}")
        self.logger.info(f"Fecha/Hora inicio: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        self.logger.info("=" * 80)

    def finalizar_procesamiento(self):
        e = self.estadisticas
        self.logger.info("=" * 80)
        self.logger.info("RESUMEN DE ESTADÍSTICAS")
        self.logger.info("=" * 80)
        self.logger.info(f"Registros iniciales:                     {e['registros_iniciales']:,}")
        self.logger.info(f"Eliminados Paso 0 (CIERRE REPORTES):     {e['registros_eliminados_paso0']:,}")
        self.logger.info(f"Registros después de Paso 0:             {e['registros_filtrados_paso0']:,}")
        self.logger.info(f"Eliminados Paso 1 (Versión antigua):     {e['registros_eliminados_paso1']:,}")
        self.logger.info(f"Registros después de Paso 1:             {e['registros_filtrados_paso1']:,}")
        self.logger.info(f"Duplicados encontrados (Paso 2):         {e['duplicados_encontrados']:,}")
        self.logger.info(f"Duplicados eliminados (Paso 2):          {e['duplicados_eliminados']:,}")
        self.logger.info(f"Registros finales:                       {e['registros_finales']:,}")
        self.logger.info(f"TOTAL filas eliminadas (todos los pasos):{e['total_filas_eliminadas']:,}")
        self.logger.info("-" * 80)
        self.logger.info(f"Litros iniciales:                        {e['litros_totales_iniciales']:,.2f}")
        self.logger.info(f"Litros finales:                          {e['litros_totales_finales']:,.2f}")
        self.logger.info(f"Litros eliminados (total):               {e['litros_eliminados']:,.2f}")
        self.logger.info(f"  • Litros eliminados Paso 0:            {e['litros_eliminados_paso0']:,.2f}")
        self.logger.info(f"  • Litros eliminados Paso 1:            {e['litros_eliminados_paso1']:,.2f}")
        self.logger.info(f"  • Litros eliminados Paso 2:            {e['litros_eliminados_paso2']:,.2f}")
        self.logger.info("=" * 80)
        self.logger.info(f"Fecha/Hora fin: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        self.logger.info("=" * 80)


# ============================================================================
# VENTANA DE CONFIGURACIÓN PREVIA
# ============================================================================
class VentanaConfiguracion:
    """
    Ventana inicial de configuración.
    Permite elegir si se excluyen o conservan los registros EXTEMPORANEOS.
    """

    def __init__(self, root: tk.Tk):
        self.root = root
        self.resultado = None  # None = cancelado, dict con opciones si aceptó

        self.dialog = tk.Toplevel(root)
        self.dialog.title("⚙️ Opciones de Depuración")
        self.dialog.geometry("520x340")
        self.dialog.resizable(False, False)
        self.dialog.grab_set()
        self.dialog.protocol("WM_DELETE_WINDOW", self._cancelar)

        self.dialog.update_idletasks()
        x = (self.dialog.winfo_screenwidth() // 2) - 260
        y = (self.dialog.winfo_screenheight() // 2) - 170
        self.dialog.geometry(f"520x340+{x}+{y}")

        self._build_ui()

    def _build_ui(self):
        bg = "#f0f4f8"
        self.dialog.configure(bg=bg)

        # Título
        tk.Label(
            self.dialog,
            text="Configuración de Depuración",
            font=("Arial", 13, "bold"),
            bg=bg, fg="#1a1a2e"
        ).pack(pady=(18, 4))

        tk.Label(
            self.dialog,
            text="Seleccione las opciones antes de iniciar el proceso:",
            font=("Arial", 9), bg=bg, fg="#555"
        ).pack(pady=(0, 14))

        # ── Marco PASO 0 ──────────────────────────────────────────────────
        frame_paso0 = tk.LabelFrame(
            self.dialog,
            text="  PASO 0 — Filtro CIERRE DE REPORTES  ",
            font=("Arial", 9, "bold"),
            bg=bg, fg="#1a1a2e",
            padx=14, pady=10
        )
        frame_paso0.pack(fill=tk.X, padx=20, pady=(0, 10))

        self.var_excluir_extemporaneos = tk.BooleanVar(value=True)

        cb = tk.Checkbutton(
            frame_paso0,
            text="Excluir registros EXTEMPORANEOS (y valor '0')",
            variable=self.var_excluir_extemporaneos,
            font=("Arial", 10, "bold"),
            bg=bg, fg="#c0392b",
            activebackground=bg,
            selectcolor="white",
            command=self._actualizar_descripcion
        )
        cb.pack(anchor="w")

        self.lbl_descripcion = tk.Label(
            frame_paso0,
            text="",
            font=("Arial", 8),
            bg=bg, fg="#444",
            justify=tk.LEFT,
            wraplength=460
        )
        self.lbl_descripcion.pack(anchor="w", pady=(4, 0))
        self._actualizar_descripcion()

        # ── Info adicional ────────────────────────────────────────────────
        tk.Label(
            self.dialog,
            text="💡 Tip: Conserve los extemporáneos para cruce con FEDEGAN.",
            font=("Arial", 8, "italic"),
            bg=bg, fg="#2980b9"
        ).pack(pady=(0, 14))

        # ── Botones ───────────────────────────────────────────────────────
        btn_frame = tk.Frame(self.dialog, bg=bg)
        btn_frame.pack(pady=(0, 16))

        tk.Button(
            btn_frame,
            text="✅  Continuar",
            command=self._aceptar,
            bg="#27ae60", fg="white",
            font=("Arial", 10, "bold"),
            padx=18, pady=7, relief=tk.FLAT, cursor="hand2"
        ).pack(side=tk.LEFT, padx=8)

        tk.Button(
            btn_frame,
            text="❌  Cancelar",
            command=self._cancelar,
            bg="#e74c3c", fg="white",
            font=("Arial", 10, "bold"),
            padx=18, pady=7, relief=tk.FLAT, cursor="hand2"
        ).pack(side=tk.LEFT, padx=8)

    def _actualizar_descripcion(self):
        if self.var_excluir_extemporaneos.get():
            txt = (
                "✔ Se eliminarán los registros cuyo 'CIERRE DE REPORTES' sea '0' o "
                "'EXTEMPORANEOS'. Use este modo para reportes a la Unidad (USPL)."
            )
            color = "#c0392b"
        else:
            txt = (
                "✔ Se CONSERVARÁN los registros extemporáneos. Use este modo cuando necesite "
                "cruzar con FEDEGAN o realizar análisis adicionales."
            )
            color = "#27ae60"
        self.lbl_descripcion.config(text=txt, fg=color)

    def _aceptar(self):
        self.resultado = {
            'excluir_extemporaneos': self.var_excluir_extemporaneos.get()
        }
        self.dialog.destroy()

    def _cancelar(self):
        self.resultado = None
        self.dialog.destroy()

    def esperar(self):
        """Espera hasta que el usuario cierre el diálogo y devuelve el resultado."""
        self.dialog.wait_window()
        return self.resultado


# ============================================================================
# VENTANA DE PROGRESO
# ============================================================================
class VentanaDepuracion:
    """Ventana de progreso con log de actividad en tiempo real"""

    TOTAL_PASOS = 4  # Carga, Paso 0, Paso 1, Paso 2

    def __init__(self, root: tk.Tk):
        self.window = root
        self.window.title("🔄 Depuración de Liquidación V3.0")
        self.window.geometry("700x520")
        self.window.resizable(False, False)

        self.window.update_idletasks()
        x = (self.window.winfo_screenwidth() // 2) - 350
        y = (self.window.winfo_screenheight() // 2) - 260
        self.window.geometry(f"700x520+{x}+{y}")

        self.window.protocol("WM_DELETE_WINDOW", lambda: None)

        self.update_queue = queue.Queue()
        self.complete = False
        self.error_ocurrido = False
        self.start_time = time.time()

        self._build_ui()
        self.window.deiconify()
        self.window.after(50, self._check_queue)

    def _build_ui(self):
        main_frame = tk.Frame(self.window, padx=20, pady=15, bg="#f5f5f5")
        main_frame.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            main_frame,
            text="Depurando Datos de Liquidación",
            font=("Arial", 14, "bold"),
            bg="#f5f5f5"
        ).pack(pady=(0, 12))

        self.progress = ttk.Progressbar(
            main_frame,
            length=660,
            mode='determinate',
            maximum=self.TOTAL_PASOS
        )
        self.progress.pack()

        self.paso_label = tk.Label(
            main_frame,
            text="Iniciando...",
            font=("Arial", 10, "bold"),
            bg="#f5f5f5"
        )
        self.paso_label.pack(pady=(5, 8))

        stats_frame = tk.Frame(main_frame, bg="#f5f5f5")
        stats_frame.pack(pady=(0, 8), fill=tk.X)
        stats_frame.columnconfigure(0, weight=1)
        stats_frame.columnconfigure(1, weight=1)
        stats_frame.columnconfigure(2, weight=1)

        self.stat_iniciales = self._crear_stat(stats_frame, "📊 Iniciales", "—", 0, 0)
        self.stat_eliminados = self._crear_stat(stats_frame, "🗑️ Eliminados", "—", 0, 1)
        self.stat_finales = self._crear_stat(stats_frame, "✅ Finales", "—", 0, 2)

        paso_frame = tk.LabelFrame(
            main_frame, text="Paso Actual",
            font=("Arial", 9, "bold"), padx=10, pady=4, bg="#f5f5f5"
        )
        paso_frame.pack(fill=tk.X, pady=(0, 5))

        self.paso_actual_label = tk.Label(
            paso_frame, text="Preparando...",
            font=("Arial", 8), anchor="w", wraplength=640, bg="#f5f5f5"
        )
        self.paso_actual_label.pack(fill=tk.X)

        log_frame = tk.LabelFrame(
            main_frame, text="Log de Actividad",
            font=("Arial", 9, "bold"), padx=5, pady=5, bg="#f5f5f5"
        )
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 5))

        self.log_text = scrolledtext.ScrolledText(
            log_frame, height=10, width=82,
            font=("Courier New", 8),
            bg="#2d2d2d", fg="#00ff00",
            wrap=tk.WORD, state=tk.DISABLED
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

        self.boton_cerrar = tk.Button(
            main_frame,
            text="⏳ Procesando...",
            command=self._cerrar,
            bg="#999999", fg="white",
            font=("Arial", 10, "bold"),
            padx=20, pady=8,
            state=tk.DISABLED
        )
        self.boton_cerrar.pack(fill=tk.X)

    def _crear_stat(self, parent, label, value, row, col):
        frame = tk.Frame(parent, relief=tk.RIDGE, borderwidth=1, padx=8, pady=8, bg="white")
        frame.grid(row=row, column=col, padx=5, pady=5, sticky="nsew")
        tk.Label(frame, text=label, font=("Arial", 8), fg="#666", bg="white").pack()
        val_widget = tk.Label(frame, text=value, font=("Arial", 11, "bold"), bg="white")
        val_widget.pack()
        return val_widget

    def _check_queue(self):
        try:
            while True:
                msg = self.update_queue.get_nowait()
                tipo = msg['type']

                if tipo == 'log':
                    self._agregar_log(msg['mensaje'])
                elif tipo == 'paso':
                    self._actualizar_paso(msg['paso_num'], msg['paso_nombre'], msg['mensaje'])
                    if msg.get('stats'):
                        self._actualizar_stats(msg['stats'])
                elif tipo == 'complete':
                    self.complete = True
                    self._on_completado(msg)
                    return
                elif tipo == 'error':
                    self.error_ocurrido = True
                    self._on_error(msg['mensaje'])
                    return
        except queue.Empty:
            pass

        if not self.complete and not self.error_ocurrido:
            self.window.after(50, self._check_queue)

    def _actualizar_paso(self, paso_num, paso_nombre, mensaje):
        self.progress['value'] = paso_num
        pct = int((paso_num / self.TOTAL_PASOS) * 100)
        self.paso_label.config(text=f"Paso {paso_num}/{self.TOTAL_PASOS} — {pct}% completado")
        self.paso_actual_label.config(text=paso_nombre)
        ts = time.strftime("%H:%M:%S")
        self._agregar_log(f"[{ts}] ▶ {mensaje}")
        self.window.update_idletasks()

    def _actualizar_stats(self, stats: dict):
        if 'iniciales' in stats:
            self.stat_iniciales.config(text=f"{stats['iniciales']:,}")
        if 'eliminados' in stats:
            self.stat_eliminados.config(text=f"{stats['eliminados']:,}")
        if 'finales' in stats:
            self.stat_finales.config(text=f"{stats['finales']:,}")

    def _agregar_log(self, texto: str):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, texto + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def _on_completado(self, msg: dict):
        elapsed = int(time.time() - self.start_time)
        mins, secs = divmod(elapsed, 60)
        ts = time.strftime("%H:%M:%S")
        self._agregar_log(f"\n[{ts}] ✅ PROCESO COMPLETADO en {mins}m {secs}s")
        self.progress['value'] = self.TOTAL_PASOS
        self.paso_label.config(text="✅ Depuración completada exitosamente")
        self.boton_cerrar.config(text="✅ Cerrar", bg="#4CAF50", state=tk.NORMAL)
        self._mostrar_resumen(msg)

    def _on_error(self, mensaje: str):
        ts = time.strftime("%H:%M:%S")
        self._agregar_log(f"\n[{ts}] ❌ ERROR: {mensaje}")
        self.paso_label.config(text="❌ Error durante la depuración")
        self.boton_cerrar.config(text="❌ Cerrar", bg="#f44336", state=tk.NORMAL)
        messagebox.showerror("Error", f"❌ Error durante la depuración:\n\n{mensaje}", parent=self.window)

    def _mostrar_resumen(self, msg: dict):
        s = msg['stats']
        mensaje = (
            f"✅ DEPURACIÓN COMPLETADA\n\n"
            f"📊 ESTADÍSTICAS:\n"
            f"  • Registros iniciales: {s['registros_iniciales']:,}\n"
            f"  • Eliminados Paso 0 (CIERRE REPORTES): {s['registros_eliminados_paso0']:,}\n"
            f"  • Eliminados Paso 1 (Versión antigua): {s['registros_eliminados_paso1']:,}\n"
            f"  • Duplicados eliminados Paso 2: {s['duplicados_eliminados']:,}\n"
            f"  • TOTAL filas eliminadas: {s['total_filas_eliminadas']:,}\n"
            f"  • Registros finales: {s['registros_finales']:,}\n\n"
            f"🥛 LITROS:\n"
            f"  • Litros iniciales: {s['litros_totales_iniciales']:,.2f}\n"
            f"  • Litros finales: {s['litros_totales_finales']:,.2f}\n"
            f"  • Litros eliminados (total): {s['litros_eliminados']:,.2f}\n"
            f"    - Paso 0: {s['litros_eliminados_paso0']:,.2f}\n"
            f"    - Paso 1: {s['litros_eliminados_paso1']:,.2f}\n"
            f"    - Paso 2: {s['litros_eliminados_paso2']:,.2f}\n\n"
            f"📁 ARCHIVOS GENERADOS:\n"
            f"  • Datos depurados: {os.path.basename(msg['ruta_depurado'])}\n"
            f"  • Estadísticas: {os.path.basename(msg['ruta_estadisticas'])}\n"
            f"  • Log: {os.path.basename(msg['ruta_log'])}\n"
        )
        messagebox.showinfo("Depuración Completada", mensaje, parent=self.window)

    def _cerrar(self):
        try:
            self.window.quit()
            self.window.destroy()
        except Exception:
            pass

    # ── Métodos para llamar desde el hilo worker ──────────────────────────

    def log(self, mensaje: str):
        self.update_queue.put({'type': 'log', 'mensaje': mensaje})

    def actualizar_paso(self, paso_num: int, paso_nombre: str, mensaje: str, stats: dict = None):
        self.update_queue.put({
            'type': 'paso',
            'paso_num': paso_num,
            'paso_nombre': paso_nombre,
            'mensaje': mensaje,
            'stats': stats,
        })

    def marcar_completado(self, stats: dict, ruta_depurado: str, ruta_estadisticas: str, ruta_log: str):
        self.update_queue.put({
            'type': 'complete',
            'stats': stats,
            'ruta_depurado': ruta_depurado,
            'ruta_estadisticas': ruta_estadisticas,
            'ruta_log': ruta_log,
        })

    def marcar_error(self, mensaje: str):
        self.update_queue.put({'type': 'error', 'mensaje': mensaje})


# ============================================================================
# CLASE PRINCIPAL: DEPURADOR DE LIQUIDACIÓN
# ============================================================================
class DepuradorLiquidacion:
    """Clase principal para depurar datos de liquidación"""

    def __init__(self, gestor_logs: GestorLogs):
        self.gestor_logs = gestor_logs
        self.columna_litros = "NÚMERO TOTAL DE LITROS COMPRADOS"
        self.columna_duplicado = "duplicado"
        self.columna_clave = "clave_duplicacion"
        self.columna_cierre = "CIERRE DE REPORTES"

    def cargar_archivo(self, ruta_archivo: str) -> pl.DataFrame:
        """Carga el archivo Excel y valida columnas requeridas"""
        self.gestor_logs.logger.info(f"Cargando archivo: {os.path.basename(ruta_archivo)}")

        try:
            df = pl.read_excel(ruta_archivo)

            self.gestor_logs.estadisticas['registros_iniciales'] = len(df)
            self.gestor_logs.estadisticas['litros_totales_iniciales'] = float(
                df[self.columna_litros].sum() if self.columna_litros in df.columns else 0.0
            )
            self.gestor_logs.logger.info(f"✓ Archivo cargado: {len(df):,} registros")

            columnas_requeridas = [self.columna_duplicado, self.columna_clave, self.columna_litros]
            columnas_faltantes = [c for c in columnas_requeridas if c not in df.columns]
            if columnas_faltantes:
                raise ValueError(f"Faltan columnas requeridas: {', '.join(columnas_faltantes)}")

            return df
        except Exception as e:
            self.gestor_logs.logger.error(f"✗ Error al cargar archivo: {str(e)}")
            raise

    def paso0_filtrar_cierre_reportes(self, df: pl.DataFrame) -> pl.DataFrame:
        """
        PASO 0: Filtra registros según columna 'CIERRE DE REPORTES'
        Elimina: "0" y "EXTEMPORANEOS" (columna tratada como texto)
        Mantiene: vacío, "CIERRE DE MES", "RESOLUCION 017 DE 2012"
        """
        self.gestor_logs.logger.info("\n" + "=" * 80)
        self.gestor_logs.logger.info("PASO 0: FILTRADO POR COLUMNA 'CIERRE DE REPORTES'")
        self.gestor_logs.logger.info("=" * 80)

        if self.columna_cierre not in df.columns:
            self.gestor_logs.logger.warning(
                f"Columna '{self.columna_cierre}' no encontrada — se omite Paso 0"
            )
            self.gestor_logs.estadisticas['registros_eliminados_paso0'] = 0
            self.gestor_logs.estadisticas['registros_filtrados_paso0'] = len(df)
            return df

        # Convertir toda la columna a texto para comparación uniforme
        df = df.with_columns([
            pl.col(self.columna_cierre).cast(pl.Utf8).alias(self.columna_cierre)
        ])

        valores_eliminar = ["0", "EXTEMPORANEOS"]
        mask_eliminar = pl.col(self.columna_cierre).is_in(valores_eliminar)
        df_eliminar = df.filter(mask_eliminar)

        if len(df_eliminar) > 0:
            self.gestor_logs.logger.info(f"Registros a eliminar: {len(df_eliminar):,}")

            for row in df_eliminar.to_dicts():
                litros = float(row.get(self.columna_litros) or 0)
                self.gestor_logs.agregar_registro_eliminado({
                    'paso': 0,
                    'razon_eliminacion': f"CIERRE DE REPORTES = \"{row.get(self.columna_cierre, 'N/A')}\"",
                    'archivo_eliminado': str(row.get('Source.Name', '')),
                    'archivo_que_quedo': '',
                    'clave_duplicacion': row.get(self.columna_clave, ''),
                    'litros_eliminados': litros,
                    'litros_archivo_que_quedo': 0.0,
                    'valor_columna_duplicado': str(row.get(self.columna_duplicado, '')),
                })

            litros_elim = float(df_eliminar[self.columna_litros].sum() or 0)
            self.gestor_logs.estadisticas['litros_eliminados_paso0'] = litros_elim
            self.gestor_logs.logger.info(f"Litros eliminados en paso 0: {litros_elim:,.2f}")
        else:
            self.gestor_logs.logger.info("No se encontraron registros con valores a eliminar en Paso 0")

        df_filtrado = df.filter(~mask_eliminar)
        self.gestor_logs.estadisticas['registros_eliminados_paso0'] = len(df_eliminar)
        self.gestor_logs.estadisticas['registros_filtrados_paso0'] = len(df_filtrado)
        self.gestor_logs.logger.info(f"✓ Registros después del filtro paso 0: {len(df_filtrado):,}")

        return df_filtrado

    def paso1_filtrar_por_duplicado(self, df: pl.DataFrame) -> pl.DataFrame:
        """
        PASO 1: Filtra registros según columna 'duplicado'
        Mantiene: vacío, "Versión más reciente"
        Elimina: "Versión antigua", "sin información"
        """
        self.gestor_logs.logger.info("\n" + "=" * 80)
        self.gestor_logs.logger.info("PASO 1: FILTRADO POR COLUMNA 'duplicado'")
        self.gestor_logs.logger.info("=" * 80)

        valores_mantener = [None, "", "Versión más reciente"]
        mask_eliminar = (
            ~df[self.columna_duplicado].is_in(valores_mantener) &
            df[self.columna_duplicado].is_not_null()
        )
        df_eliminar = df.filter(mask_eliminar)

        if len(df_eliminar) > 0:
            self.gestor_logs.logger.info(f"Registros a eliminar: {len(df_eliminar):,}")

            # Convertir a pandas para identificar el archivo de reemplazo por grupo
            df_pd = df.to_pandas()
            df_pd['_base_key'] = df_pd['Source.Name'].astype(str).apply(
                lambda x: self._extraer_base_key(x)
            )

            # Litros y filas totales por archivo (Source.Name) en el df completo
            litros_por_fuente = (
                df_pd.groupby('Source.Name')[self.columna_litros]
                .sum()
                .to_dict()
            )
            filas_por_fuente = df_pd.groupby('Source.Name').size().to_dict()

            # Mapa: clave_base → Source.Name del archivo "Versión más reciente"
            recientes = df_pd[df_pd[self.columna_duplicado] == "Versión más reciente"]
            mapa_reciente = (
                recientes.groupby('_base_key')['Source.Name'].first().to_dict()
                if not recientes.empty else {}
            )

            # Registrar cada fila eliminada con su archivo de reemplazo
            df_elim_pd = df_pd[
                df_pd[self.columna_duplicado].notna() &
                ~df_pd[self.columna_duplicado].isin(["", "Versión más reciente"])
            ]

            litros_total_elim = 0.0
            for _, row in df_elim_pd.iterrows():
                litros = float(row.get(self.columna_litros) or 0)
                base_key = row['_base_key']
                archivo_quedo = str(mapa_reciente.get(base_key, ''))
                litros_quedo = float(litros_por_fuente.get(archivo_quedo, 0) or 0)
                filas_quedo = int(filas_por_fuente.get(archivo_quedo, 0))
                self.gestor_logs.agregar_registro_eliminado({
                    'paso': 1,
                    'razon_eliminacion': str(row.get(self.columna_duplicado, 'N/A')),
                    'archivo_eliminado': str(row.get('Source.Name', '')),
                    'archivo_que_quedo': archivo_quedo,
                    'clave_duplicacion': row.get(self.columna_clave, ''),
                    'litros_eliminados': litros,
                    'litros_archivo_que_quedo': litros_quedo,
                    'filas_archivo_que_quedo': filas_quedo,
                    'valor_columna_duplicado': str(row.get(self.columna_duplicado, '')),
                })
                litros_total_elim += litros

            self.gestor_logs.estadisticas['litros_eliminados_paso1'] = litros_total_elim
            self.gestor_logs.logger.info(f"Litros eliminados en paso 1: {litros_total_elim:,.2f}")

        df_filtrado = df.filter(~mask_eliminar)
        self.gestor_logs.estadisticas['registros_eliminados_paso1'] = len(df_eliminar)
        self.gestor_logs.estadisticas['registros_filtrados_paso1'] = len(df_filtrado)
        self.gestor_logs.logger.info(f"✓ Registros después del filtro paso 1: {len(df_filtrado):,}")

        return df_filtrado

    def paso2_eliminar_duplicados(self, df: pl.DataFrame) -> pl.DataFrame:
        """
        PASO 2: Recalcula y elimina duplicados según 'clave_duplicacion'
        Mantiene solo el primer registro de cada clave_duplicacion
        """
        self.gestor_logs.logger.info("\n" + "=" * 80)
        self.gestor_logs.logger.info("PASO 2: ELIMINACIÓN DE DUPLICADOS POR CLAVE")
        self.gestor_logs.logger.info("=" * 80)

        duplicados_antes = len(df) - df[self.columna_clave].n_unique()
        self.gestor_logs.estadisticas['duplicados_encontrados'] = duplicados_antes

        if duplicados_antes > 0:
            self.gestor_logs.logger.info(f"Duplicados encontrados: {duplicados_antes:,}")

            df = df.with_columns([
                pl.col(self.columna_clave)
                  .rank(method="ordinal")
                  .over(self.columna_clave)
                  .alias("_rank_duplicado")
            ])

            df_duplicados = df.filter(pl.col("_rank_duplicado") > 1)
            df_keepers = df.filter(pl.col("_rank_duplicado") == 1)

            # Construir lookup: clave → (Source.Name, litros) del registro que se conserva
            keepers_pd = df_keepers.select([
                self.columna_clave, 'Source.Name', self.columna_litros
            ]).to_pandas().drop_duplicates(subset=self.columna_clave)
            mapa_keeper_source = keepers_pd.set_index(self.columna_clave)['Source.Name'].to_dict()
            mapa_keeper_litros = keepers_pd.set_index(self.columna_clave)[self.columna_litros].to_dict()

            litros_total_elim = 0.0
            for row in df_duplicados.to_dicts():
                litros = float(row.get(self.columna_litros) or 0)
                clave = row.get(self.columna_clave, '')
                archivo_quedo = str(mapa_keeper_source.get(clave, ''))
                litros_quedo = float(mapa_keeper_litros.get(clave, 0) or 0)
                self.gestor_logs.agregar_registro_eliminado({
                    'paso': 2,
                    'razon_eliminacion': 'Duplicado según clave_duplicacion',
                    'archivo_eliminado': str(row.get('Source.Name', '')),
                    'archivo_que_quedo': archivo_quedo,
                    'clave_duplicacion': clave,
                    'litros_eliminados': litros,
                    'litros_archivo_que_quedo': litros_quedo,
                    'valor_columna_duplicado': str(row.get(self.columna_duplicado, '')),
                })
                litros_total_elim += litros

            self.gestor_logs.estadisticas['duplicados_eliminados'] = len(df_duplicados)
            self.gestor_logs.estadisticas['litros_eliminados_paso2'] = litros_total_elim
            self.gestor_logs.logger.info(f"Litros eliminados por duplicados: {litros_total_elim:,.2f}")

            df_sin_duplicados = df.filter(pl.col("_rank_duplicado") == 1).drop("_rank_duplicado")
            self.gestor_logs.logger.info(f"✓ Registros después de eliminar duplicados: {len(df_sin_duplicados):,}")
            return df_sin_duplicados
        else:
            self.gestor_logs.logger.info("✓ No se encontraron duplicados")
            return df

    def _extraer_base_key(self, source_name: str) -> str:
        """
        Extrae la clave base del nombre del archivo:
        NIT-DIVIPOLA-CODUSP-LIQUID-YYYY-MM-DD-YYYY-MM-DD

        Si la tercera parte tiene caracteres especiales (ej: 00011¿) la regex
        principal falla. En ese caso se usa el fallback que elimina el timestamp
        HH_MM_SS al final, que es la misma lógica del consolidador.
        """
        nombre = os.path.basename(source_name.strip())
        # La tercera parte usa [^-]* para tolerar caracteres especiales (ej: 00011¿)
        patron = r'^(\d+)-(\d+)-(\d+[^-]*)-([A-Z]+)-(\d{4}-\d{2}-\d{2})-(\d{4}-\d{2}-\d{2})'
        match = re.match(patron, nombre)
        if match:
            return match.group(0)
        # Fallback: quitar el timestamp HH_MM_SS.xlsx y el separador anterior
        # Ej: 890903711-05001-00011¿-LIQUID-2026-02-01-2026-02-28-21_47_51.xlsx
        #  → 890903711-05001-00011¿-LIQUID-2026-02-01-2026-02-28
        return re.sub(r'[-_]\d{1,2}_\d{1,2}_\d{1,2}\.xlsx$', '', nombre)

    def generar_archivo_depurado(self, df: pl.DataFrame, directorio_salida: str, periodo: str = "") -> str:
        """Genera el archivo Excel depurado"""
        self.gestor_logs.logger.info("\n" + "=" * 80)
        self.gestor_logs.logger.info("GENERANDO ARCHIVO DEPURADO")
        self.gestor_logs.logger.info("=" * 80)

        e = self.gestor_logs.estadisticas
        e['registros_finales'] = len(df)
        e['litros_totales_finales'] = float(df[self.columna_litros].sum())
        e['litros_eliminados'] = e['litros_totales_iniciales'] - e['litros_totales_finales']
        e['total_filas_eliminadas'] = (
            e['registros_eliminados_paso0'] +
            e['registros_eliminados_paso1'] +
            e['duplicados_eliminados']
        )

        timestamp = datetime.now().strftime("%d_%m_%Y")
        sufijo = f"_{periodo}" if periodo else ""
        nombre_archivo = f"datos_depurados_LIQUIDACION{sufijo}_{timestamp}.xlsx"
        ruta_salida = os.path.join(directorio_salida, nombre_archivo)

        df.to_pandas().to_excel(ruta_salida, sheet_name="Datos Depurados", index=False)
        self.gestor_logs.logger.info(f"✓ Archivo depurado generado: {ruta_salida}")
        return ruta_salida

    def generar_archivo_estadisticas(self, directorio_salida: str, periodo: str = "") -> str:
        """Genera el archivo Excel de estadísticas con registros eliminados"""
        self.gestor_logs.logger.info("\n" + "=" * 80)
        self.gestor_logs.logger.info("GENERANDO ARCHIVO DE ESTADÍSTICAS")
        self.gestor_logs.logger.info("=" * 80)

        timestamp = datetime.now().strftime("%d_%m_%Y")
        sufijo = f"_{periodo}" if periodo else ""
        nombre_archivo = f"estadisticas_depuracion{sufijo}_{timestamp}.xlsx"
        ruta_salida = os.path.join(directorio_salida, nombre_archivo)

        e = self.gestor_logs.estadisticas
        df_resumen = pd.DataFrame([
            {'Métrica': 'Registros iniciales',                                               'Valor': e['registros_iniciales']},
            {'Métrica': '---',                                                               'Valor': '---'},
            {'Métrica': 'Registros eliminados (Paso 0: CIERRE DE REPORTES)',                 'Valor': e['registros_eliminados_paso0']},
            {'Métrica': 'Registros después de Paso 0',                                       'Valor': e['registros_filtrados_paso0']},
            {'Métrica': 'Registros eliminados (Paso 1: Versión antigua / sin información)',  'Valor': e['registros_eliminados_paso1']},
            {'Métrica': 'Registros después de Paso 1',                                       'Valor': e['registros_filtrados_paso1']},
            {'Métrica': 'Duplicados encontrados (Paso 2)',                                   'Valor': e['duplicados_encontrados']},
            {'Métrica': 'Duplicados eliminados (Paso 2)',                                    'Valor': e['duplicados_eliminados']},
            {'Métrica': 'Registros finales',                                                 'Valor': e['registros_finales']},
            {'Métrica': 'TOTAL filas eliminadas (todos los pasos)',                          'Valor': e['total_filas_eliminadas']},
            {'Métrica': '---',                                                               'Valor': '---'},
            {'Métrica': 'Litros iniciales',                                                  'Valor': round(e['litros_totales_iniciales'], 2)},
            {'Métrica': 'Litros finales',                                                    'Valor': round(e['litros_totales_finales'], 2)},
            {'Métrica': 'Litros eliminados (total)',                                         'Valor': round(e['litros_eliminados'], 2)},
            {'Métrica': '  • Litros eliminados Paso 0',                                     'Valor': round(e['litros_eliminados_paso0'], 2)},
            {'Métrica': '  • Litros eliminados Paso 1 (Versión antigua)',                   'Valor': round(e['litros_eliminados_paso1'], 2)},
            {'Métrica': '  • Litros eliminados Paso 2 (duplicados)',                        'Valor': round(e['litros_eliminados_paso2'], 2)},
        ])

        # Construir DataFrame de registros eliminados con columnas estandarizadas
        df_eliminados = (
            pd.DataFrame(self.gestor_logs.registros_eliminados)
            if self.gestor_logs.registros_eliminados
            else pd.DataFrame()
        )

        # Hoja "Detalle Paso 1": resumen a nivel de archivo eliminado vs archivo que quedó
        df_detalle_paso1 = pd.DataFrame()
        if not df_eliminados.empty and 'paso' in df_eliminados.columns:
            paso1 = df_eliminados[df_eliminados['paso'] == 1].copy()
            if not paso1.empty:
                agg_dict = {
                    'filas_eliminadas': ('litros_eliminados', 'count'),
                    'litros_filas_eliminadas': ('litros_eliminados', 'sum'),
                    'litros_archivo_que_quedo': ('litros_archivo_que_quedo', 'first'),
                }
                if 'filas_archivo_que_quedo' in paso1.columns:
                    agg_dict['filas_archivo_que_quedo'] = ('filas_archivo_que_quedo', 'first')

                df_detalle_paso1 = (
                    paso1.groupby(['archivo_eliminado', 'archivo_que_quedo'], sort=False)
                    .agg(**agg_dict)
                    .reset_index()
                    .rename(columns={
                        'archivo_eliminado': 'Archivo eliminado (Versión antigua)',
                        'archivo_que_quedo': 'Archivo que quedó (Versión más reciente)',
                        'filas_eliminadas': 'Filas eliminadas',
                        'litros_filas_eliminadas': 'Litros de filas eliminadas',
                        'litros_archivo_que_quedo': 'Litros del archivo que quedó',
                        'filas_archivo_que_quedo': 'Filas del archivo que quedó',
                    })
                )
                # Reordenar columnas para que queden juntas las del archivo que quedó
                cols_base = ['Archivo eliminado (Versión antigua)', 'Archivo que quedó (Versión más reciente)',
                             'Filas eliminadas', 'Litros de filas eliminadas']
                cols_quedo = [c for c in ['Filas del archivo que quedó', 'Litros del archivo que quedó']
                              if c in df_detalle_paso1.columns]
                df_detalle_paso1 = df_detalle_paso1[cols_base + cols_quedo]

        with pd.ExcelWriter(ruta_salida, engine='xlsxwriter') as writer:
            df_resumen.to_excel(writer, sheet_name="Resumen", index=False)
            self.gestor_logs.logger.info("   ✓ Hoja Resumen generada")

            if not df_detalle_paso1.empty:
                df_detalle_paso1.to_excel(writer, sheet_name="Detalle Paso 1", index=False)
                self.gestor_logs.logger.info(
                    f"   ✓ Hoja Detalle Paso 1: {len(df_detalle_paso1)} grupo(s) de archivos"
                )

            if not df_eliminados.empty:
                # Ordenar columnas para mejor lectura
                cols_orden = [
                    'paso', 'razon_eliminacion', 'archivo_eliminado', 'archivo_que_quedo',
                    'clave_duplicacion', 'litros_eliminados', 'filas_archivo_que_quedo',
                    'litros_archivo_que_quedo', 'valor_columna_duplicado',
                ]
                cols_presentes = [c for c in cols_orden if c in df_eliminados.columns]
                cols_extra = [c for c in df_eliminados.columns if c not in cols_presentes]
                df_eliminados[cols_presentes + cols_extra].to_excel(
                    writer, sheet_name="Registros Eliminados", index=False
                )
                self.gestor_logs.logger.info(f"   ✓ Hoja Registros Eliminados: {len(df_eliminados):,} filas")

        self.gestor_logs.logger.info(f"✓ Archivo de estadísticas generado: {ruta_salida}")
        return ruta_salida


# ============================================================================
# ORQUESTADOR PRINCIPAL
# ============================================================================
class OrquestadorDepuracion:
    """Orquesta el proceso completo de depuración"""

    def __init__(self):
        self.gestor_logs = None
        self.depurador = None

    @staticmethod
    def extraer_periodo_nombre(nombre_archivo: str) -> str:
        """Extrae el periodo del nombre del archivo consolidado."""
        nombre_sin_ext = Path(nombre_archivo).stem
        patron = re.compile(r'CONSOLIDADO_LIQUIDACION_(.+?)_DATOS_', re.IGNORECASE)
        match = patron.search(nombre_sin_ext)
        if match:
            return match.group(1).strip()
        return ""

    def _ejecutar_proceso(self, archivo_entrada: str, directorio_salida: str,
                          ventana: VentanaDepuracion, excluir_extemporaneos: bool = True):
        """Ejecuta el proceso completo de depuración en un hilo separado"""
        try:
            nombre_base = os.path.basename(archivo_entrada)
            periodo = self.extraer_periodo_nombre(nombre_base)

            self.gestor_logs = GestorLogs(directorio_salida)
            self.gestor_logs.iniciar_procesamiento(archivo_entrada)
            self.depurador = DepuradorLiquidacion(self.gestor_logs)

            # ── Carga ──────────────────────────────────────────────────────
            ventana.actualizar_paso(1, f"Cargando: {nombre_base}",
                                    "Cargando archivo de entrada...")
            df = self.depurador.cargar_archivo(archivo_entrada)
            n_inicial = len(df)
            ventana.log(f"  ✓ Registros cargados: {n_inicial:,}")
            ventana.actualizar_paso(1, f"Archivo cargado — {n_inicial:,} registros",
                                    f"Archivo cargado: {n_inicial:,} registros",
                                    stats={'iniciales': n_inicial})

            # ── PASO 0: CIERRE DE REPORTES ─────────────────────────────────
            if excluir_extemporaneos:
                ventana.actualizar_paso(2, "PASO 0: Filtro CIERRE DE REPORTES",
                                        "PASO 0: Eliminando registros con '0' y 'EXTEMPORANEOS'...")
                df_paso0 = self.depurador.paso0_filtrar_cierre_reportes(df)
                elim_0 = n_inicial - len(df_paso0)
                ventana.log(f"  ✓ Eliminados: {elim_0:,}  |  Restantes: {len(df_paso0):,}")
                ventana.actualizar_paso(2, f"PASO 0 completado — {elim_0:,} registros eliminados",
                                        f"PASO 0 completado — {elim_0:,} registros eliminados",
                                        stats={'eliminados': elim_0})
            else:
                ventana.actualizar_paso(2, "PASO 0: OMITIDO (extemporáneos conservados)",
                                        "PASO 0: Omitido — se conservan todos los registros extemporáneos.")
                df_paso0 = df
                elim_0 = 0
                # Sincronizar estadísticas para que el resumen sea coherente
                self.gestor_logs.estadisticas['registros_eliminados_paso0'] = 0
                self.gestor_logs.estadisticas['registros_filtrados_paso0'] = len(df)
                self.gestor_logs.estadisticas['litros_eliminados_paso0'] = 0.0
                ventana.log("  ℹ️  Paso 0 omitido: extemporáneos conservados para cruce con FEDEGAN.")

            # ── PASO 1: FILTRO DUPLICADO ───────────────────────────────────
            ventana.actualizar_paso(3, "PASO 1: Filtro por columna 'duplicado'",
                                    "PASO 1: Filtrando por columna 'duplicado'...")
            df_paso1 = self.depurador.paso1_filtrar_por_duplicado(df_paso0)
            elim_1 = len(df_paso0) - len(df_paso1)
            ventana.log(f"  ✓ Eliminados: {elim_1:,}  |  Restantes: {len(df_paso1):,}")
            ventana.actualizar_paso(3, f"PASO 1 completado — {elim_1:,} registros eliminados",
                                    f"PASO 1 completado — {elim_1:,} registros eliminados")

            # ── PASO 2: DUPLICADOS ─────────────────────────────────────────
            ventana.actualizar_paso(4, "PASO 2: Eliminando duplicados por clave_duplicacion",
                                    "PASO 2: Eliminando duplicados por clave_duplicacion...")
            df_final = self.depurador.paso2_eliminar_duplicados(df_paso1)
            elim_2 = len(df_paso1) - len(df_final)
            n_final = len(df_final)
            ventana.log(f"  ✓ Eliminados: {elim_2:,}  |  Registros finales: {n_final:,}")
            ventana.actualizar_paso(4, f"PASO 2 completado — Registros finales: {n_final:,}",
                                    f"PASO 2 completado — Registros finales: {n_final:,}",
                                    stats={
                                        'eliminados': elim_0 + elim_1 + elim_2,
                                        'finales': n_final,
                                    })

            # ── Generación de archivos ─────────────────────────────────────
            ventana.log("\nGenerando archivos de salida...")
            ruta_depurado = self.depurador.generar_archivo_depurado(df_final, directorio_salida, periodo)
            ventana.log(f"  ✓ {os.path.basename(ruta_depurado)}")

            ruta_estadisticas = self.depurador.generar_archivo_estadisticas(directorio_salida, periodo)
            ventana.log(f"  ✓ {os.path.basename(ruta_estadisticas)}")

            self.gestor_logs.finalizar_procesamiento()

            ventana.marcar_completado(
                stats=self.gestor_logs.estadisticas,
                ruta_depurado=ruta_depurado,
                ruta_estadisticas=ruta_estadisticas,
                ruta_log=self.gestor_logs.archivo_log,
            )

        except Exception as e:
            import traceback as tb
            if self.gestor_logs:
                self.gestor_logs.logger.error(f"ERROR: {str(e)}\n{tb.format_exc()}")
            ventana.marcar_error(str(e))

    def ejecutar(self):
        """Ejecuta el proceso completo de depuración"""
        root = tk.Tk()
        root.withdraw()

        archivo_entrada = filedialog.askopenfilename(
            parent=root,
            title="Seleccionar archivo Excel de liquidación a depurar",
            filetypes=[("Archivos Excel", "*.xlsx"), ("Todos los archivos", "*.*")]
        )
        if not archivo_entrada:
            root.destroy()
            return

        directorio_salida = filedialog.askdirectory(
            parent=root,
            title="Seleccionar carpeta donde guardar archivos depurados"
        )
        if not directorio_salida:
            root.destroy()
            return

        # ── Ventana de configuración previa ───────────────────────────────
        config_win = VentanaConfiguracion(root)
        config = config_win.esperar()
        if config is None:  # El usuario canceló
            root.destroy()
            return

        excluir_extemporaneos = config['excluir_extemporaneos']

        ventana = VentanaDepuracion(root)

        hilo = threading.Thread(
            target=self._ejecutar_proceso,
            args=(archivo_entrada, directorio_salida, ventana, excluir_extemporaneos),
            daemon=True
        )
        hilo.start()

        root.mainloop()


# ============================================================================
# PUNTO DE ENTRADA
# ============================================================================
def main():
    """Función principal"""
    print("=" * 80)
    print("SISTEMA DE DEPURACIÓN DE DATOS DE LIQUIDACIÓN LÁCTEA")
    print("=" * 80)
    print("\nVersión 3.0 — Pasos de depuración:")
    print()
    print("  PASO 0 — Filtro CIERRE DE REPORTES:")
    print("    • Elimina registros con valores '0' y 'EXTEMPORANEOS'")
    print("    • Mantiene: vacío, 'CIERRE DE MES', 'RESOLUCION 017 DE 2012'")
    print()
    print("  PASO 1 — Filtro columna 'duplicado':")
    print("    • Mantiene: vacío, 'Versión más reciente'")
    print("    • Elimina: 'Versión antigua', 'sin información'")
    print()
    print("  PASO 2 — Eliminación de duplicados:")
    print("    • Elimina duplicados según 'clave_duplicacion' (mantiene el primero)")
    print()
    print("Características:")
    print("  ✅ Ventana visual con log de actividad en tiempo real")
    print("  ✅ Generación de archivo depurado con timestamp")
    print("  ✅ Reporte de estadísticas detallado por paso")
    print("  ✅ Control de litros comprados")
    print("\n" + "=" * 80)
    print("\nIniciando aplicación...\n")

    try:
        orquestador = OrquestadorDepuracion()
        orquestador.ejecutar()
    except Exception as e:
        print(f"\n❌ Error fatal en la aplicación: {str(e)}")
        sys.exit(1)


if __name__ == "__main__":
    main()
