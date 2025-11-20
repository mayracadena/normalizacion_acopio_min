#!/usr/bin/env python3
"""
Script para cruce de datos entre archivos de Liquidación y Acopio
Optimizado con pandas para máxima velocidad y eficiencia
"""

import pandas as pd
import numpy as np
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, ttk, messagebox


def normalizar_texto(df, columnas):
    """Normaliza texto: strip, uppercase"""
    for col in columnas:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.upper()
    return df


def cargar_y_preparar_liquidacion(ruta_archivo):
    """
    Carga el archivo de liquidación y prepara las columnas necesarias
    """
    print(f"📂 Cargando archivo de Liquidación: {ruta_archivo}")
    df = pd.read_excel(ruta_archivo)
    print(f"   ✓ {len(df):,} filas cargadas")

    # Guardar columnas originales antes de cualquier modificación
    columnas_originales = df.columns.tolist()

    # Crear columna de departamento con fallback
    df['DEPTO_FINAL'] = df['DEPARTAMENTO'].fillna(df['DEPARTAMENTO DEL PREDIO'])

    # Crear columna de municipio con fallback
    df['MUNI_FINAL'] = df['MUNICIPIO'].fillna(df['MUNICIPIO DEL PREDIO'])

    # Normalizar
    df = normalizar_texto(df, ['DEPTO_FINAL', 'MUNI_FINAL', 'CÓDIGO DE PREDIO'])

    # Renombrar la clave para el merge
    df = df.rename(columns={'Identificacion Acopio': 'CLAVE_MERGE'})

    # Agregar columnas creadas a la lista
    columnas_finales = df.columns.tolist()

    return df, columnas_originales, columnas_finales


def cargar_y_preparar_acopio(ruta_archivo):
    """
    Carga el archivo de acopio y prepara las columnas necesarias
    """
    print(f"📂 Cargando archivo de Acopio: {ruta_archivo}")
    df = pd.read_excel(ruta_archivo)
    print(f"   ✓ {len(df):,} filas cargadas")

    # Guardar columnas originales antes de cualquier modificación
    columnas_originales = df.columns.tolist()

    # Normalizar
    df = normalizar_texto(df, [
        'DEPARTAMENTO_predio_norm NormalizarIdentificador',
        'MUNICIPIO_predio_norm NormalizarIdentificador',
        'CÓDIGO DE PREDIO NormalizarIdentificador'
    ])

    # Renombrar la clave para el merge
    df = df.rename(columns={'IDENTIFICADOR LIQUIDACIÓN': 'CLAVE_MERGE'})

    # Columnas finales después del rename
    columnas_finales = df.columns.tolist()

    return df, columnas_originales, columnas_finales


def resolver_multiples_coincidencias(df_merged, df_acopio, df_liquidacion):
    """
    Resuelve casos donde hay múltiples filas de Acopio para una misma clave.
    Prioriza coincidencia por CÓDIGO DE PREDIO, sino toma la primera.
    """
    print("\n🔍 Analizando coincidencias múltiples...")
    
    # Identificar claves con múltiples coincidencias en Acopio
    claves_multiples = df_acopio.groupby('CLAVE_MERGE').size()
    claves_multiples = claves_multiples[claves_multiples > 1].index.tolist()
    
    if not claves_multiples:
        print("   ✓ No hay claves con múltiples coincidencias")
        return df_merged, pd.DataFrame()
    
    print(f"   ⚠ Encontradas {len(claves_multiples)} claves con múltiples filas en Acopio")
    
    # DataFrame para registrar claves sin resolución
    claves_sin_resolucion = []
    
    # Procesar cada clave múltiple
    filas_a_mantener = []
    
    for clave in claves_multiples:
        # Obtener todas las filas de esta clave en el merge
        mask = df_merged['CLAVE_MERGE'] == clave
        filas_clave = df_merged[mask].copy()
        
        if len(filas_clave) == 0:
            continue
        
        # Obtener código de predio de liquidación (debería ser único por clave)
        codigo_liq = filas_clave['CÓDIGO DE PREDIO'].iloc[0] if 'CÓDIGO DE PREDIO' in filas_clave.columns else None
        
        # Buscar coincidencia por código de predio
        if codigo_liq and pd.notna(codigo_liq):
            coincide_predio = filas_clave[
                filas_clave['CÓDIGO DE PREDIO NormalizarIdentificador'] == codigo_liq
            ]
            
            if len(coincide_predio) > 0:
                # Hay coincidencia por predio, tomar la primera
                filas_a_mantener.append(coincide_predio.iloc[0])
            else:
                # No hay coincidencia por predio, tomar la primera y registrar
                filas_a_mantener.append(filas_clave.iloc[0])
                
                codigos_acopio = filas_clave['CÓDIGO DE PREDIO NormalizarIdentificador'].dropna().unique().tolist()
                claves_sin_resolucion.append({
                    'Clave': clave,
                    'Filas_en_Acopio': len(filas_clave),
                    'Codigo_Predio_Liquidacion': codigo_liq,
                    'Codigos_Predio_Acopio': ', '.join(map(str, codigos_acopio))
                })
        else:
            # No hay código de predio en liquidación, tomar la primera
            filas_a_mantener.append(filas_clave.iloc[0])
    
    # Crear DataFrame con las filas resueltas
    if filas_a_mantener:
        df_resuelto = pd.DataFrame(filas_a_mantener)
        
        # Mantener las filas que no tenían múltiples coincidencias
        mask_simples = ~df_merged['CLAVE_MERGE'].isin(claves_multiples)
        df_final = pd.concat([df_merged[mask_simples], df_resuelto], ignore_index=True)
    else:
        df_final = df_merged
    
    # DataFrame de claves sin resolución
    df_sin_resolucion = pd.DataFrame(claves_sin_resolucion)
    
    print(f"   ✓ Resueltas {len(claves_multiples)} claves múltiples")
    if len(claves_sin_resolucion) > 0:
        print(f"   ⚠ {len(claves_sin_resolucion)} claves sin coincidencia por código de predio")
    
    return df_final, df_sin_resolucion


def realizar_cruce(df_liquidacion, df_acopio):
    """
    Realiza el cruce principal usando outer merge con indicator
    """
    print("\n🔗 Realizando cruce de datos...")
    
    # Merge con indicator
    df_merged = pd.merge(
        df_acopio,
        df_liquidacion,
        on='CLAVE_MERGE',
        how='outer',
        indicator=True,
        suffixes=('_acopio', '_liquidacion')
    )
    
    print(f"   ✓ Total filas después del merge: {len(df_merged):,}")
    
    # Resolver múltiples coincidencias
    df_merged, df_sin_resolucion = resolver_multiples_coincidencias(
        df_merged, df_acopio, df_liquidacion
    )
    
    return df_merged, df_sin_resolucion


def calcular_comparaciones(df):
    """
    Calcula las comparaciones de volumen, departamento y municipio
    """
    print("\n📊 Calculando comparaciones...")
    
    # Comparación de volumen
    vol_acopio = pd.to_numeric(df['Suma de Vol. Recibido DE LECHE CRUDA (Lts)'], errors='coerce')
    vol_liquidacion = pd.to_numeric(df['NÚMERO TOTAL DE LITROS COMPRADOS'], errors='coerce')
    
    df['Vol_Comparado'] = np.where(
        vol_acopio == vol_liquidacion, 'igual',
        np.where(vol_acopio > vol_liquidacion, 'más', 'menos')
    )
    
    # Comparación de departamento
    df['Depto_Igual'] = np.where(
        df['DEPARTAMENTO_predio_norm NormalizarIdentificador'] == df['DEPTO_FINAL'],
        'Sí', 'No'
    )
    
    # Comparación de municipio
    df['Muni_Igual'] = np.where(
        df['MUNICIPIO_predio_norm NormalizarIdentificador'] == df['MUNI_FINAL'],
        'Sí', 'No'
    )
    
    print("   ✓ Comparaciones calculadas")
    
    return df


def generar_resumen(df_merged):
    """
    Genera el resumen general de estadísticas
    """
    print("\n📈 Generando resumen estadístico...")
    
    # Contar por tipo de match
    coincidencias = df_merged[df_merged['_merge'] == 'both']
    no_match_acopio = df_merged[df_merged['_merge'] == 'left_only']
    no_match_liquidacion = df_merged[df_merged['_merge'] == 'right_only']
    
    # Estadísticas de coincidencias
    total_coincidencias = len(coincidencias)
    
    if total_coincidencias > 0:
        vol_igual = (coincidencias['Vol_Comparado'] == 'igual').sum()
        vol_mas = (coincidencias['Vol_Comparado'] == 'más').sum()
        vol_menos = (coincidencias['Vol_Comparado'] == 'menos').sum()
        
        depto_igual = (coincidencias['Depto_Igual'] == 'Sí').sum()
        depto_diferente = (coincidencias['Depto_Igual'] == 'No').sum()
        
        muni_igual = (coincidencias['Muni_Igual'] == 'Sí').sum()
        muni_diferente = (coincidencias['Muni_Igual'] == 'No').sum()
    else:
        vol_igual = vol_mas = vol_menos = 0
        depto_igual = depto_diferente = 0
        muni_igual = muni_diferente = 0
    
    # Crear DataFrame de resumen
    resumen = pd.DataFrame({
        'Métrica': [
            'Total Coincidencias',
            'Total No Coincidencias (Acopio)',
            'Total No Coincidencias (Liquidación)',
            '',
            'ANÁLISIS DE COINCIDENCIAS:',
            'Volumen Igual',
            'Volumen Mayor en Acopio',
            'Volumen Menor en Acopio',
            '',
            'Departamento Igual',
            'Departamento Diferente',
            '',
            'Municipio Igual',
            'Municipio Diferente'
        ],
        'Cantidad': [
            total_coincidencias,
            len(no_match_acopio),
            len(no_match_liquidacion),
            '',
            '',
            vol_igual,
            vol_mas,
            vol_menos,
            '',
            depto_igual,
            depto_diferente,
            '',
            muni_igual,
            muni_diferente
        ],
        'Porcentaje': [
            '100%',
            f"{len(no_match_acopio) / len(df_merged) * 100:.1f}%",
            f"{len(no_match_liquidacion) / len(df_merged) * 100:.1f}%",
            '',
            '',
            f"{vol_igual / total_coincidencias * 100:.1f}%" if total_coincidencias > 0 else 'N/A',
            f"{vol_mas / total_coincidencias * 100:.1f}%" if total_coincidencias > 0 else 'N/A',
            f"{vol_menos / total_coincidencias * 100:.1f}%" if total_coincidencias > 0 else 'N/A',
            '',
            f"{depto_igual / total_coincidencias * 100:.1f}%" if total_coincidencias > 0 else 'N/A',
            f"{depto_diferente / total_coincidencias * 100:.1f}%" if total_coincidencias > 0 else 'N/A',
            '',
            f"{muni_igual / total_coincidencias * 100:.1f}%" if total_coincidencias > 0 else 'N/A',
            f"{muni_diferente / total_coincidencias * 100:.1f}%" if total_coincidencias > 0 else 'N/A'
        ]
    })
    
    print("   ✓ Resumen generado")
    
    return resumen


def generar_detalle_no_coincidencias(df_merged):
    """
    Genera el detalle de todas las claves sin coincidencia
    Retorna dos DataFrames separados: uno para Acopio y otro para Liquidación
    """
    print("📋 Generando detalle de no coincidencias...")

    no_match_acopio = df_merged[df_merged['_merge'] == 'left_only']
    no_match_liquidacion = df_merged[df_merged['_merge'] == 'right_only']

    detalle_acopio = []
    detalle_liquidacion = []

    for clave in no_match_acopio['CLAVE_MERGE']:
        detalle_acopio.append({
            'Clave': clave,
            'Estado': 'Sin coincidencia en Liquidación'
        })

    for clave in no_match_liquidacion['CLAVE_MERGE']:
        detalle_liquidacion.append({
            'Clave': clave,
            'Estado': 'Sin coincidencia en Acopio'
        })

    df_detalle_acopio = pd.DataFrame(detalle_acopio)
    df_detalle_liquidacion = pd.DataFrame(detalle_liquidacion)

    total = len(detalle_acopio) + len(detalle_liquidacion)
    print(f"   ✓ {total} claves sin coincidencia identificadas")
    print(f"     - Acopio sin Liquidación: {len(detalle_acopio)}")
    print(f"     - Liquidación sin Acopio: {len(detalle_liquidacion)}")

    return df_detalle_acopio, df_detalle_liquidacion


def generar_consolidado(df_merged, columnas_acopio, columnas_liquidacion):
    """
    Genera un DataFrame consolidado con:
    - Coincidencias (ambos archivos)
    - Solo Liquidación (columnas de Acopio vacías)

    Args:
        df_merged: DataFrame con el merge completo
        columnas_acopio: Lista de columnas finales de acopio (incluye CLAVE_MERGE)
        columnas_liquidacion: Lista de columnas finales de liquidación (incluye CLAVE_MERGE)

    Returns:
        DataFrame consolidado con columna ESTADO_REGISTRO
    """
    print("\n🔄 Generando datos consolidados...")

    # Separar coincidencias y solo liquidación
    coincidencias = df_merged[df_merged['_merge'] == 'both'].copy()
    solo_liquidacion = df_merged[df_merged['_merge'] == 'right_only'].copy()

    # Calcular comparaciones para coincidencias
    if len(coincidencias) > 0:
        coincidencias = calcular_comparaciones(coincidencias)
        # Agregar columna de estado
        coincidencias['ESTADO_REGISTRO'] = 'Coincide'

    # Preparar registros de solo liquidación
    if len(solo_liquidacion) > 0:
        # Para solo liquidación, las columnas de comparación quedan vacías (NaN)
        solo_liquidacion['Vol_Comparado'] = np.nan
        solo_liquidacion['Depto_Igual'] = np.nan
        solo_liquidacion['Muni_Igual'] = np.nan
        solo_liquidacion['ESTADO_REGISTRO'] = 'Solo en Liquidación'

    # Combinar ambos DataFrames
    if len(coincidencias) > 0 and len(solo_liquidacion) > 0:
        df_consolidado = pd.concat([coincidencias, solo_liquidacion], ignore_index=True)
    elif len(coincidencias) > 0:
        df_consolidado = coincidencias
    elif len(solo_liquidacion) > 0:
        df_consolidado = solo_liquidacion
    else:
        print("   ⚠ No hay datos para consolidar")
        return pd.DataFrame()

    # Ordenar columnas: ESTADO_REGISTRO, CLAVE_MERGE, Acopio, Liquidación, Comparaciones
    # Filtrar columnas que existen en el DataFrame
    cols_acopio_disponibles = [col for col in columnas_acopio if col in df_consolidado.columns and col != 'CLAVE_MERGE']
    cols_liq_disponibles = [col for col in columnas_liquidacion if col in df_consolidado.columns and col != 'CLAVE_MERGE']

    # Crear orden de columnas final
    orden_columnas = ['ESTADO_REGISTRO', 'CLAVE_MERGE'] + cols_acopio_disponibles + cols_liq_disponibles

    # Agregar columnas de comparación al final
    if 'Vol_Comparado' in df_consolidado.columns:
        orden_columnas.append('Vol_Comparado')
    if 'Depto_Igual' in df_consolidado.columns:
        orden_columnas.append('Depto_Igual')
    if 'Muni_Igual' in df_consolidado.columns:
        orden_columnas.append('Muni_Igual')

    # Reordenar columnas
    df_consolidado = df_consolidado[orden_columnas]

    print(f"   ✓ Consolidado generado: {len(df_consolidado):,} registros")
    print(f"     - Coincidencias: {len(coincidencias):,}")
    print(f"     - Solo Liquidación: {len(solo_liquidacion):,}")

    return df_consolidado


def guardar_resultados(df_merged, df_sin_resolucion, archivo_resultado, archivo_resumen,
                       archivo_consolidado, columnas_acopio, columnas_liquidacion):
    """
    Guarda los archivos de resultado

    Args:
        columnas_acopio: Lista de columnas finales de acopio (incluye CLAVE_MERGE)
        columnas_liquidacion: Lista de columnas finales de liquidación (incluye CLAVE_MERGE)
        archivo_consolidado: Ruta para guardar el archivo consolidado
    """
    print("\n💾 Guardando archivos de resultados...")

    # Separar por tipo de match
    coincidencias = df_merged[df_merged['_merge'] == 'both'].copy()
    no_match_acopio = df_merged[df_merged['_merge'] == 'left_only'].copy()
    no_match_liquidacion = df_merged[df_merged['_merge'] == 'right_only'].copy()

    # Calcular comparaciones solo para coincidencias
    if len(coincidencias) > 0:
        coincidencias = calcular_comparaciones(coincidencias)

    # Crear copia de df_merged con las comparaciones calculadas para el resumen
    df_merged_con_comparaciones = df_merged.copy()
    if len(coincidencias) > 0:
        # Actualizar las filas de coincidencias con las comparaciones
        mask_coincidencias = df_merged_con_comparaciones['_merge'] == 'both'
        df_merged_con_comparaciones.loc[mask_coincidencias, 'Vol_Comparado'] = coincidencias['Vol_Comparado'].values
        df_merged_con_comparaciones.loc[mask_coincidencias, 'Depto_Igual'] = coincidencias['Depto_Igual'].values
        df_merged_con_comparaciones.loc[mask_coincidencias, 'Muni_Igual'] = coincidencias['Muni_Igual'].values

    # Eliminar la columna _merge antes de guardar
    if len(coincidencias) > 0:
        coincidencias = coincidencias.drop(columns=['_merge'])

    # Filtrar columnas de no_match para que solo contengan sus columnas originales
    if len(no_match_acopio) > 0:
        # Solo columnas de acopio que existen en el DataFrame
        cols_acopio_disponibles = [col for col in columnas_acopio if col in no_match_acopio.columns]
        no_match_acopio = no_match_acopio[cols_acopio_disponibles].copy()

    if len(no_match_liquidacion) > 0:
        # Solo columnas de liquidación que existen en el DataFrame
        cols_liq_disponibles = [col for col in columnas_liquidacion if col in no_match_liquidacion.columns]
        no_match_liquidacion = no_match_liquidacion[cols_liq_disponibles].copy()

    # ARCHIVO 1: Resultado del cruce

    with pd.ExcelWriter(archivo_resultado, engine='openpyxl') as writer:
        if len(coincidencias) > 0:
            coincidencias.to_excel(writer, sheet_name='Coincidencias', index=False)
        else:
            pd.DataFrame({'Mensaje': ['No hay coincidencias']}).to_excel(
                writer, sheet_name='Coincidencias', index=False
            )

        if len(no_match_acopio) > 0:
            no_match_acopio.to_excel(writer, sheet_name='No_Match_Acopio', index=False)
        else:
            pd.DataFrame({'Mensaje': ['No hay registros sin coincidencia']}).to_excel(
                writer, sheet_name='No_Match_Acopio', index=False
            )

        if len(no_match_liquidacion) > 0:
            no_match_liquidacion.to_excel(writer, sheet_name='No_Match_Liquidacion', index=False)
        else:
            pd.DataFrame({'Mensaje': ['No hay registros sin coincidencia']}).to_excel(
                writer, sheet_name='No_Match_Liquidacion', index=False
            )

    print(f"   ✓ Archivo guardado: {archivo_resultado}")

    # ARCHIVO 2: Resumen
    resumen_general = generar_resumen(df_merged_con_comparaciones)
    detalle_acopio, detalle_liquidacion = generar_detalle_no_coincidencias(df_merged)

    with pd.ExcelWriter(archivo_resumen, engine='openpyxl') as writer:
        resumen_general.to_excel(writer, sheet_name='Resumen_General', index=False)

        # Guardar detalles separados de no coincidencias
        if len(detalle_acopio) > 0:
            detalle_acopio.to_excel(writer, sheet_name='Detalle_No_Match_Acopio', index=False)
        else:
            pd.DataFrame({'Mensaje': ['No hay registros de Acopio sin coincidencia']}).to_excel(
                writer, sheet_name='Detalle_No_Match_Acopio', index=False
            )

        if len(detalle_liquidacion) > 0:
            detalle_liquidacion.to_excel(writer, sheet_name='Detalle_No_Match_Liquidacion', index=False)
        else:
            pd.DataFrame({'Mensaje': ['No hay registros de Liquidación sin coincidencia']}).to_excel(
                writer, sheet_name='Detalle_No_Match_Liquidacion', index=False
            )

        if len(df_sin_resolucion) > 0:
            df_sin_resolucion.to_excel(writer, sheet_name='Claves_Multiples_Sin_Resolucion', index=False)
        else:
            pd.DataFrame({'Mensaje': ['No hay claves múltiples sin resolución']}).to_excel(
                writer, sheet_name='Claves_Multiples_Sin_Resolucion', index=False
            )

    print(f"   ✓ Archivo guardado: {archivo_resumen}")

    # ARCHIVO 3: Consolidado
    df_consolidado = generar_consolidado(df_merged, columnas_acopio, columnas_liquidacion)

    if len(df_consolidado) > 0:
        with pd.ExcelWriter(archivo_consolidado, engine='openpyxl') as writer:
            df_consolidado.to_excel(writer, sheet_name='Datos_Consolidados', index=False)
        print(f"   ✓ Archivo guardado: {archivo_consolidado}")
    else:
        print(f"   ⚠ No se generó archivo consolidado (sin datos)")

    return archivo_resultado, archivo_resumen, archivo_consolidado


# ============================================================================
# INTERFAZ DE USUARIO
# ============================================================================
class InterfazUsuario:
    def __init__(self):
        self.root = tk.Tk()
        self.root.withdraw()

    def seleccionar_archivo(self, titulo: str) -> str:
        """Permite seleccionar un archivo Excel"""
        archivo = filedialog.askopenfilename(
            title=titulo,
            filetypes=[("Archivos Excel", "*.xlsx *.xls"), ("Todos los archivos", "*.*")]
        )
        return archivo

    def seleccionar_guardar(self, nombre_sugerido: str, titulo: str = "Guardar archivo") -> str:
        """Permite seleccionar dónde guardar un archivo con nombre sugerido"""
        archivo = filedialog.asksaveasfilename(
            title=titulo,
            defaultextension=".xlsx",
            initialfile=nombre_sugerido,
            filetypes=[("Archivos Excel", "*.xlsx"), ("Todos los archivos", "*.*")]
        )
        return archivo

    def mostrar_progreso(self, total_pasos: int):
        """Crea ventana de progreso"""
        ventana = tk.Toplevel()
        ventana.title("Procesamiento de Cruce de Datos")
        ventana.geometry("600x200")
        ventana.resizable(False, False)
        ventana.protocol("WM_DELETE_WINDOW", lambda: None)

        # Centrar ventana
        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (600 // 2)
        y = (ventana.winfo_screenheight() // 2) - (200 // 2)
        ventana.geometry(f"600x200+{x}+{y}")

        label = tk.Label(ventana, text="Procesando cruce de datos...", font=('Arial', 12, 'bold'))
        label.pack(pady=10)

        barra = ttk.Progressbar(ventana, length=500, mode="determinate")
        barra.pack(pady=10)
        barra["maximum"] = total_pasos

        label_detalle = tk.Label(ventana, text="Preparando...", font=('Arial', 9))
        label_detalle.pack(pady=5)

        label_porcentaje = tk.Label(ventana, text="0%", font=('Arial', 10))
        label_porcentaje.pack(pady=5)

        ventana.update()
        return ventana, label, barra, label_detalle, label_porcentaje

    def actualizar_progreso(self, barra, label_detalle, label_porcentaje, ventana,
                        actual: int, total: int, mensaje: str = ""):
        """Actualiza la barra de progreso"""
        barra["value"] = actual
        porcentaje = (actual / total) * 100
        label_porcentaje.config(text=f"{porcentaje:.1f}%")

        if mensaje:
            label_detalle.config(text=mensaje)

        ventana.update_idletasks()
        ventana.update()

    def cerrar_progreso(self, ventana):
        """Cierra la ventana de progreso"""
        ventana.destroy()

    def mostrar_exito(self, archivo_resultado: str, archivo_resumen: str, archivo_consolidado: str):
        """Muestra mensaje de éxito"""
        mensaje = "✅ PROCESO COMPLETADO EXITOSAMENTE\n\n"
        mensaje += "Archivos generados:\n\n"
        mensaje += f"1. {Path(archivo_resultado).name}\n"
        mensaje += f"2. {Path(archivo_resumen).name}\n"
        mensaje += f"3. {Path(archivo_consolidado).name}\n"
        messagebox.showinfo("Proceso Completado", mensaje)


def main():
    """
    Función principal
    """
    print("=" * 70)
    print("  CRUCE DE DATOS: LIQUIDACIÓN vs ACOPIO")
    print("=" * 70)

    # Crear interfaz
    interfaz = InterfazUsuario()

    # Seleccionar archivo de liquidación
    print("\n📂 Seleccione el archivo de Liquidación...")
    archivo_liquidacion = interfaz.seleccionar_archivo("Seleccione el archivo de Liquidación")

    if not archivo_liquidacion:
        print("❌ No se seleccionó archivo de Liquidación. Proceso cancelado.")
        return

    print(f"   ✓ Archivo seleccionado: {Path(archivo_liquidacion).name}")

    # Seleccionar archivo de acopio
    print("\n📂 Seleccione el archivo de Acopio...")
    archivo_acopio = interfaz.seleccionar_archivo("Seleccione el archivo de Acopio")

    if not archivo_acopio:
        print("❌ No se seleccionó archivo de Acopio. Proceso cancelado.")
        return

    print(f"   ✓ Archivo seleccionado: {Path(archivo_acopio).name}")

    # Verificar que existan los archivos
    if not Path(archivo_liquidacion).exists():
        messagebox.showerror("Error", f"No se encuentra el archivo:\n{archivo_liquidacion}")
        return

    if not Path(archivo_acopio).exists():
        messagebox.showerror("Error", f"No se encuentra el archivo:\n{archivo_acopio}")
        return

    # Solicitar ubicación para guardar archivos
    fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")

    print("\n💾 Seleccione dónde guardar el archivo de RESULTADO...")
    nombre_resultado_sugerido = f"RESULTADO_CRUCE_{fecha_actual}.xlsx"
    archivo_resultado = interfaz.seleccionar_guardar(
        nombre_resultado_sugerido,
        "Guardar archivo de RESULTADO"
    )

    if not archivo_resultado:
        print("❌ No se seleccionó ubicación para guardar. Proceso cancelado.")
        return

    print(f"   ✓ Se guardará en: {archivo_resultado}")

    print("\n💾 Seleccione dónde guardar el archivo de RESUMEN...")
    nombre_resumen_sugerido = f"RESUMEN_CRUCE_{fecha_actual}.xlsx"
    archivo_resumen = interfaz.seleccionar_guardar(
        nombre_resumen_sugerido,
        "Guardar archivo de RESUMEN"
    )

    if not archivo_resumen:
        print("❌ No se seleccionó ubicación para guardar. Proceso cancelado.")
        return

    print(f"   ✓ Se guardará en: {archivo_resumen}")

    print("\n💾 Seleccione dónde guardar el archivo CONSOLIDADO...")
    nombre_consolidado_sugerido = f"CONSOLIDADO_CRUCE_{fecha_actual}.xlsx"
    archivo_consolidado = interfaz.seleccionar_guardar(
        nombre_consolidado_sugerido,
        "Guardar archivo CONSOLIDADO"
    )

    if not archivo_consolidado:
        print("❌ No se seleccionó ubicación para guardar. Proceso cancelado.")
        return

    print(f"   ✓ Se guardará en: {archivo_consolidado}")

    # Crear barra de progreso (6 pasos principales)
    total_pasos = 6
    ventana_progreso, _, barra, label_detalle, label_porcentaje = interfaz.mostrar_progreso(total_pasos)

    try:
        # Paso 1: Cargar liquidación
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     1, total_pasos, "📂 Cargando archivo de Liquidación...")
        df_liquidacion, cols_orig_liq, cols_final_liq = cargar_y_preparar_liquidacion(archivo_liquidacion)

        # Paso 2: Cargar acopio
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     2, total_pasos, "📂 Cargando archivo de Acopio...")
        df_acopio, cols_orig_acopio, cols_final_acopio = cargar_y_preparar_acopio(archivo_acopio)

        # Paso 3: Realizar cruce
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     3, total_pasos, "🔗 Realizando cruce de datos...")
        df_merged, df_sin_resolucion = realizar_cruce(df_liquidacion, df_acopio)

        # Paso 4: Calcular comparaciones
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     4, total_pasos, "📊 Calculando comparaciones...")

        # Paso 5: Generar consolidado
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     5, total_pasos, "🔄 Generando datos consolidados...")

        # Paso 6: Guardar resultados
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     6, total_pasos, "💾 Guardando resultados...")
        archivo_resultado, archivo_resumen, archivo_consolidado = guardar_resultados(
            df_merged, df_sin_resolucion, archivo_resultado, archivo_resumen,
            archivo_consolidado, cols_final_acopio, cols_final_liq
        )

        # Cerrar barra de progreso
        interfaz.cerrar_progreso(ventana_progreso)

        # Resumen final en consola
        print("\n" + "=" * 70)
        print("  ✅ PROCESO COMPLETADO EXITOSAMENTE")
        print("=" * 70)
        print(f"\n📁 Archivos generados:")
        print(f"   1. {archivo_resultado}")
        print(f"   2. {archivo_resumen}")
        print(f"   3. {archivo_consolidado}")
        print("\n" + "=" * 70)

        # Mostrar mensaje de éxito
        interfaz.mostrar_exito(archivo_resultado, archivo_resumen, archivo_consolidado)

    except Exception as e:
        # Cerrar barra de progreso en caso de error
        if 'ventana_progreso' in locals():
            interfaz.cerrar_progreso(ventana_progreso)

        error_msg = f"Error durante el procesamiento:\n{str(e)}"
        print(f"\n❌ {error_msg}")
        messagebox.showerror("Error", error_msg)
        raise


if __name__ == "__main__":
    main()
