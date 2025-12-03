"""
SISTEMA DE DEPURACIÓN DE DATOS DE LIQUIDACIÓN LÁCTEA
======================================================

Este script depura el archivo consolidado de liquidación generado por consolidado_liquidacion.py

Funcionalidades:
1. Filtra registros según columna "duplicado" (mantiene: vacío, "Existe archivo inicial", "Existe versión inicial")
2. Recalcula duplicados según la columna "clave_duplicacion"
3. Elimina duplicados manteniendo solo 1 registro por cada clave_duplicacion
4. Genera archivo Excel depurado con timestamp
5. Genera archivo Excel de estadísticas con razones de eliminación

Autor: Sistema de Consolidación
Versión: 1.0
Fecha: 2024
"""

import polars as pl
import pandas as pd
import os
import sys
from datetime import datetime
from pathlib import Path
from typing import Tuple, Dict, List
import tkinter as tk
from tkinter import filedialog, messagebox
import logging


# ============================================================================
# CONFIGURACIÓN DE LOGGING
# ============================================================================
class GestorLogs:
    """Gestiona la creación y escritura de logs"""

    def __init__(self, directorio_salida: str):
        """Inicializa el gestor de logs"""
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.archivo_log = os.path.join(directorio_salida, f"depuracion_log_{timestamp}.txt")

        # Configurar logging
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(self.archivo_log, encoding='utf-8'),
                logging.StreamHandler(sys.stdout)
            ]
        )
        self.logger = logging.getLogger(__name__)

        # Estadísticas
        self.estadisticas = {
            'registros_iniciales': 0,
            'registros_filtrados_paso1': 0,
            'registros_eliminados_paso1': 0,
            'duplicados_encontrados': 0,
            'duplicados_eliminados': 0,
            'registros_finales': 0,
            'litros_totales_iniciales': 0.0,
            'litros_totales_finales': 0.0,
            'litros_eliminados': 0.0
        }

        # Lista de registros eliminados
        self.registros_eliminados = []

    def agregar_registro_eliminado(self, registro: Dict):
        """Agrega un registro eliminado a la lista"""
        self.registros_eliminados.append(registro)

    def iniciar_procesamiento(self, archivo_entrada: str):
        """Inicia el log de procesamiento"""
        self.logger.info("=" * 80)
        self.logger.info("SISTEMA DE DEPURACIÓN DE DATOS DE LIQUIDACIÓN")
        self.logger.info("=" * 80)
        self.logger.info(f"Archivo de entrada: {archivo_entrada}")
        self.logger.info(f"Fecha/Hora inicio: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        self.logger.info("=" * 80)

    def finalizar_procesamiento(self):
        """Finaliza el log de procesamiento"""
        self.logger.info("=" * 80)
        self.logger.info("RESUMEN DE ESTADÍSTICAS")
        self.logger.info("=" * 80)
        self.logger.info(f"Registros iniciales: {self.estadisticas['registros_iniciales']:,}")
        self.logger.info(f"Registros después de filtro paso 1: {self.estadisticas['registros_filtrados_paso1']:,}")
        self.logger.info(f"Registros eliminados en paso 1: {self.estadisticas['registros_eliminados_paso1']:,}")
        self.logger.info(f"Duplicados encontrados: {self.estadisticas['duplicados_encontrados']:,}")
        self.logger.info(f"Duplicados eliminados: {self.estadisticas['duplicados_eliminados']:,}")
        self.logger.info(f"Registros finales: {self.estadisticas['registros_finales']:,}")
        self.logger.info("-" * 80)
        self.logger.info(f"Litros iniciales: {self.estadisticas['litros_totales_iniciales']:,.2f}")
        self.logger.info(f"Litros finales: {self.estadisticas['litros_totales_finales']:,.2f}")
        self.logger.info(f"Litros eliminados: {self.estadisticas['litros_eliminados']:,.2f}")
        self.logger.info("=" * 80)
        self.logger.info(f"Fecha/Hora fin: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        self.logger.info("=" * 80)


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

    def cargar_archivo(self, ruta_archivo: str) -> pl.DataFrame:
        """Carga el archivo Excel y lo convierte a Polars DataFrame"""
        self.gestor_logs.logger.info(f"Cargando archivo: {os.path.basename(ruta_archivo)}")

        try:
            # Cargar con Polars (más rápido)
            df = pl.read_excel(ruta_archivo)

            self.gestor_logs.estadisticas['registros_iniciales'] = len(df)
            self.gestor_logs.logger.info(f"✓ Archivo cargado: {len(df):,} registros")

            # Validar columnas requeridas
            columnas_requeridas = [self.columna_duplicado, self.columna_clave, self.columna_litros]
            columnas_faltantes = [col for col in columnas_requeridas if col not in df.columns]

            if columnas_faltantes:
                raise ValueError(f"Faltan columnas requeridas: {', '.join(columnas_faltantes)}")

            return df

        except Exception as e:
            self.gestor_logs.logger.error(f"✗ Error al cargar archivo: {str(e)}")
            raise

    def paso1_filtrar_por_duplicado(self, df: pl.DataFrame) -> pl.DataFrame:
        """
        PASO 1: Filtra registros según columna 'duplicado'
        Mantiene: vacío, "Existe archivo inicial", "Existe versión inicial"
        Elimina: "Existe versión CORREGIDO", "Existe archivo final"
        """
        self.gestor_logs.logger.info("\n" + "=" * 80)
        self.gestor_logs.logger.info("PASO 1: FILTRADO POR COLUMNA 'duplicado'")
        self.gestor_logs.logger.info("=" * 80)

        # Valores a mantener
        valores_mantener = [None, "", "Existe archivo inicial", "Existe versión inicial"]

        # Identificar registros a eliminar
        mask_eliminar = ~df[self.columna_duplicado].is_in(valores_mantener) & df[self.columna_duplicado].is_not_null()

        # Obtener registros a eliminar para el reporte
        df_eliminar = df.filter(mask_eliminar)

        if len(df_eliminar) > 0:
            self.gestor_logs.logger.info(f"Registros a eliminar: {len(df_eliminar):,}")

            # Guardar registros eliminados para el reporte
            for row in df_eliminar.to_dicts():
                litros = row.get(self.columna_litros, 0)
                litros = float(litros) if litros is not None else 0.0

                self.gestor_logs.agregar_registro_eliminado({
                    'razon_eliminacion': f"Filtro paso 1: {row.get(self.columna_duplicado, 'N/A')}",
                    'clave_duplicacion': row.get(self.columna_clave, ''),
                    'litros_comprados': litros,
                    'valor_columna_duplicado': row.get(self.columna_duplicado, ''),
                    'extract_archivo_origen': row.get('EXTRACT_archivo_origen', ''),
                })

            # Calcular litros eliminados
            litros_eliminados = df_eliminar[self.columna_litros].sum()
            self.gestor_logs.estadisticas['litros_totales_iniciales'] = df[self.columna_litros].sum()
            self.gestor_logs.estadisticas['registros_eliminados_paso1'] = len(df_eliminar)

            self.gestor_logs.logger.info(f"Litros eliminados en paso 1: {litros_eliminados:,.2f}")

        # Filtrar DataFrame
        df_filtrado = df.filter(~mask_eliminar)

        self.gestor_logs.estadisticas['registros_filtrados_paso1'] = len(df_filtrado)
        self.gestor_logs.logger.info(f"✓ Registros después del filtro: {len(df_filtrado):,}")

        return df_filtrado

    def paso2_eliminar_duplicados(self, df: pl.DataFrame) -> pl.DataFrame:
        """
        PASO 2: Recalcula y elimina duplicados según 'clave_duplicacion'
        Mantiene solo el primer registro de cada clave_duplicacion
        """
        self.gestor_logs.logger.info("\n" + "=" * 80)
        self.gestor_logs.logger.info("PASO 2: ELIMINACIÓN DE DUPLICADOS POR CLAVE")
        self.gestor_logs.logger.info("=" * 80)

        # Contar duplicados antes de eliminar
        duplicados_antes = len(df) - df[self.columna_clave].n_unique()
        self.gestor_logs.estadisticas['duplicados_encontrados'] = duplicados_antes

        if duplicados_antes > 0:
            self.gestor_logs.logger.info(f"Duplicados encontrados: {duplicados_antes:,}")

            # Marcar duplicados (todos excepto el primero de cada grupo)
            df = df.with_columns([
                pl.col(self.columna_clave)
                  .rank(method="ordinal")
                  .over(self.columna_clave)
                  .alias("_rank_duplicado")
            ])

            # Identificar registros duplicados (rank > 1)
            df_duplicados = df.filter(pl.col("_rank_duplicado") > 1)

            # Guardar registros duplicados eliminados para el reporte
            for row in df_duplicados.to_dicts():
                litros = row.get(self.columna_litros, 0)
                litros = float(litros) if litros is not None else 0.0

                self.gestor_logs.agregar_registro_eliminado({
                    'razon_eliminacion': 'Duplicado según clave_duplicacion',
                    'clave_duplicacion': row.get(self.columna_clave, ''),
                    'litros_comprados': litros,
                    'valor_columna_duplicado': row.get(self.columna_duplicado, ''),
                    'extract_archivo_origen': row.get('EXTRACT_archivo_origen', ''),
                })

            # Calcular litros eliminados
            litros_eliminados_duplicados = df_duplicados[self.columna_litros].sum()
            self.gestor_logs.estadisticas['duplicados_eliminados'] = len(df_duplicados)
            self.gestor_logs.estadisticas['litros_eliminados'] = (
                self.gestor_logs.estadisticas.get('litros_eliminados', 0) + litros_eliminados_duplicados
            )

            self.gestor_logs.logger.info(f"Litros eliminados por duplicados: {litros_eliminados_duplicados:,.2f}")

            # Eliminar duplicados (mantener solo rank = 1)
            df_sin_duplicados = df.filter(pl.col("_rank_duplicado") == 1).drop("_rank_duplicado")

            self.gestor_logs.logger.info(f"✓ Registros después de eliminar duplicados: {len(df_sin_duplicados):,}")

            return df_sin_duplicados
        else:
            self.gestor_logs.logger.info("✓ No se encontraron duplicados")
            return df

    def generar_archivo_depurado(self, df: pl.DataFrame, directorio_salida: str) -> str:
        """Genera el archivo Excel depurado"""
        self.gestor_logs.logger.info("\n" + "=" * 80)
        self.gestor_logs.logger.info("GENERANDO ARCHIVO DEPURADO")
        self.gestor_logs.logger.info("=" * 80)

        # Calcular estadísticas finales
        self.gestor_logs.estadisticas['registros_finales'] = len(df)
        self.gestor_logs.estadisticas['litros_totales_finales'] = df[self.columna_litros].sum()

        # Calcular litros eliminados totales
        if 'litros_totales_iniciales' not in self.gestor_logs.estadisticas:
            self.gestor_logs.estadisticas['litros_totales_iniciales'] = 0.0

        self.gestor_logs.estadisticas['litros_eliminados'] = (
            self.gestor_logs.estadisticas['litros_totales_iniciales'] -
            self.gestor_logs.estadisticas['litros_totales_finales']
        )

        # Nombre del archivo con timestamp
        timestamp = datetime.now().strftime("%d_%m_%Y")
        nombre_archivo = f"datos_depurados_LIQUIDACION_{timestamp}.xlsx"
        ruta_salida = os.path.join(directorio_salida, nombre_archivo)

        # Verificar si el archivo existe
        if os.path.exists(ruta_salida):
            respuesta = messagebox.askyesno(
                "Archivo existente",
                f"El archivo '{nombre_archivo}' ya existe.\n¿Desea sobrescribirlo?"
            )
            if not respuesta:
                self.gestor_logs.logger.warning("Operación cancelada por el usuario")
                return None

        # Eliminar columna 'duplicado_segun_clave' si existe
        if "duplicado_segun_clave" in df.columns:
            df = df.drop("duplicado_segun_clave")
            self.gestor_logs.logger.info("✓ Columna 'duplicado_segun_clave' eliminada del archivo final")

        # Convertir a Pandas para escritura (más compatible con formato Excel)
        df_pandas = df.to_pandas()

        # Escribir archivo
        self.gestor_logs.logger.info(f"Escribiendo archivo: {nombre_archivo}")
        df_pandas.to_excel(ruta_salida, sheet_name="Datos Depurados", index=False)

        self.gestor_logs.logger.info(f"✓ Archivo depurado generado: {ruta_salida}")

        return ruta_salida

    def generar_archivo_estadisticas(self, directorio_salida: str) -> str:
        """Genera el archivo Excel de estadísticas con registros eliminados"""
        self.gestor_logs.logger.info("\n" + "=" * 80)
        self.gestor_logs.logger.info("GENERANDO ARCHIVO DE ESTADÍSTICAS")
        self.gestor_logs.logger.info("=" * 80)

        # Nombre del archivo con timestamp
        timestamp = datetime.now().strftime("%d_%m_%Y")
        nombre_archivo = f"estadisticas_depuracion_{timestamp}.xlsx"
        ruta_salida = os.path.join(directorio_salida, nombre_archivo)

        # Crear DataFrames de estadísticas

        # 1. Resumen general
        df_resumen = pd.DataFrame([{
            'Métrica': 'Registros iniciales',
            'Valor': self.gestor_logs.estadisticas['registros_iniciales']
        }, {
            'Métrica': 'Registros eliminados (Paso 1: Filtro duplicado)',
            'Valor': self.gestor_logs.estadisticas['registros_eliminados_paso1']
        }, {
            'Métrica': 'Registros después de Paso 1',
            'Valor': self.gestor_logs.estadisticas['registros_filtrados_paso1']
        }, {
            'Métrica': 'Duplicados encontrados (Paso 2)',
            'Valor': self.gestor_logs.estadisticas['duplicados_encontrados']
        }, {
            'Métrica': 'Duplicados eliminados (Paso 2)',
            'Valor': self.gestor_logs.estadisticas['duplicados_eliminados']
        }, {
            'Métrica': 'Registros finales',
            'Valor': self.gestor_logs.estadisticas['registros_finales']
        }, {
            'Métrica': '---',
            'Valor': '---'
        }, {
            'Métrica': 'Litros iniciales',
            'Valor': f"{self.gestor_logs.estadisticas['litros_totales_iniciales']:,.2f}"
        }, {
            'Métrica': 'Litros finales',
            'Valor': f"{self.gestor_logs.estadisticas['litros_totales_finales']:,.2f}"
        }, {
            'Métrica': 'Litros eliminados',
            'Valor': f"{self.gestor_logs.estadisticas['litros_eliminados']:,.2f}"
        }])

        # 2. Registros eliminados
        df_eliminados = pd.DataFrame(self.gestor_logs.registros_eliminados) if self.gestor_logs.registros_eliminados else pd.DataFrame()

        # Escribir archivo Excel con múltiples hojas
        self.gestor_logs.logger.info(f"Escribiendo archivo: {nombre_archivo}")

        with pd.ExcelWriter(ruta_salida, engine='xlsxwriter') as writer:
            # Hoja 1: Resumen
            df_resumen.to_excel(writer, sheet_name="Resumen", index=False)

            # Hoja 2: Registros eliminados
            if not df_eliminados.empty:
                df_eliminados.to_excel(writer, sheet_name="Registros Eliminados", index=False)
                self.gestor_logs.logger.info(f"   ✓ Registros eliminados: {len(df_eliminados):,}")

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

    def seleccionar_archivo_entrada(self) -> str:
        """Abre diálogo para seleccionar archivo de entrada"""
        root = tk.Tk()
        root.withdraw()

        archivo = filedialog.askopenfilename(
            title="Seleccionar archivo Excel de liquidación a depurar",
            filetypes=[("Archivos Excel", "*.xlsx"), ("Todos los archivos", "*.*")]
        )

        root.destroy()

        if not archivo:
            raise ValueError("No se seleccionó ningún archivo")

        return archivo

    def seleccionar_directorio_salida(self) -> str:
        """Abre diálogo para seleccionar directorio de salida"""
        root = tk.Tk()
        root.withdraw()

        directorio = filedialog.askdirectory(
            title="Seleccionar carpeta donde guardar archivos depurados"
        )

        root.destroy()

        if not directorio:
            raise ValueError("No se seleccionó ningún directorio")

        return directorio

    def ejecutar(self):
        """Ejecuta el proceso completo de depuración"""
        try:
            # 1. Seleccionar archivo de entrada
            print("Seleccionando archivo de entrada...")
            archivo_entrada = self.seleccionar_archivo_entrada()
            print(f"✓ Archivo seleccionado: {os.path.basename(archivo_entrada)}")

            # 2. Seleccionar directorio de salida
            print("\nSeleccionando directorio de salida...")
            directorio_salida = self.seleccionar_directorio_salida()
            print(f"✓ Directorio seleccionado: {directorio_salida}")

            # 3. Inicializar gestor de logs
            self.gestor_logs = GestorLogs(directorio_salida)
            self.gestor_logs.iniciar_procesamiento(archivo_entrada)

            # 4. Inicializar depurador
            self.depurador = DepuradorLiquidacion(self.gestor_logs)

            # 5. Cargar archivo
            df = self.depurador.cargar_archivo(archivo_entrada)

            # 6. PASO 1: Filtrar por columna 'duplicado'
            df_paso1 = self.depurador.paso1_filtrar_por_duplicado(df)

            # 7. PASO 2: Eliminar duplicados por clave_duplicacion
            df_final = self.depurador.paso2_eliminar_duplicados(df_paso1)

            # 8. Generar archivo depurado
            ruta_depurado = self.depurador.generar_archivo_depurado(df_final, directorio_salida)

            if ruta_depurado is None:
                self.gestor_logs.logger.warning("Proceso cancelado")
                return

            # 9. Generar archivo de estadísticas
            ruta_estadisticas = self.depurador.generar_archivo_estadisticas(directorio_salida)

            # 10. Finalizar log
            self.gestor_logs.finalizar_procesamiento()

            # 11. Mostrar resumen final
            self._mostrar_resumen_final(ruta_depurado, ruta_estadisticas)

        except Exception as e:
            if self.gestor_logs:
                self.gestor_logs.logger.error(f"\n❌ ERROR: {str(e)}")

            messagebox.showerror(
                "Error",
                f"❌ Error durante la depuración:\n\n{str(e)}"
            )
            raise

    def _mostrar_resumen_final(self, ruta_depurado: str, ruta_estadisticas: str):
        """Muestra resumen final del proceso"""
        stats = self.gestor_logs.estadisticas

        mensaje = f"""✅ DEPURACIÓN COMPLETADA

📊 ESTADÍSTICAS:
  • Registros iniciales: {stats['registros_iniciales']:,}
  • Registros eliminados (Paso 1): {stats['registros_eliminados_paso1']:,}
  • Duplicados eliminados (Paso 2): {stats['duplicados_eliminados']:,}
  • Registros finales: {stats['registros_finales']:,}

🥛 LITROS:
  • Litros iniciales: {stats['litros_totales_iniciales']:,.2f}
  • Litros finales: {stats['litros_totales_finales']:,.2f}
  • Litros eliminados: {stats['litros_eliminados']:,.2f}

📁 ARCHIVOS GENERADOS:
  • Datos depurados: {os.path.basename(ruta_depurado)}
  • Estadísticas: {os.path.basename(ruta_estadisticas)}
  • Log: {os.path.basename(self.gestor_logs.archivo_log)}
"""

        messagebox.showinfo("Depuración Completada", mensaje)


# ============================================================================
# PUNTO DE ENTRADA
# ============================================================================
def main():
    """Función principal"""
    print("=" * 80)
    print("SISTEMA DE DEPURACIÓN DE DATOS DE LIQUIDACIÓN LÁCTEA")
    print("=" * 80)
    print("\nCaracterísticas:")
    print("  ✅ Filtrado automático por columna 'duplicado'")
    print("  ✅ Eliminación de duplicados según 'clave_duplicacion'")
    print("  ✅ Generación de archivo depurado con timestamp")
    print("  ✅ Reporte de estadísticas detallado")
    print("  ✅ Control de litros comprados")
    print("  ✅ Interfaz gráfica para selección de archivos")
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
