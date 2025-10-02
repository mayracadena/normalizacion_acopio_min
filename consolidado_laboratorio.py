import os
import glob
import pandas as pd
import re
import time
import datetime
import tkinter as tk
from tkinter import filedialog, messagebox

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

def extraer_variables_nombre(nombre):
    patron = r"^(?P<NIT>\d+)-(?P<DIVIPOLA>\d+)-(?P<USP>\d+)-[A-Z]+-(?P<FECHA_INICIO>\d{4}-\d{2}-\d{2})-(?P<FECHA_FINAL>\d{4}-\d{2}-\d{2})"
    m = re.match(patron, nombre)
    if m:
        return {
            "Extracted_NIT": m["NIT"],
            "Extracted_divipola": m["DIVIPOLA"],
            "Extracted_usp_codigo": m["USP"],
            "Extracted_fecha_inicio": m["FECHA_INICIO"],
            "Extracted_fecha_final": m["FECHA_FINAL"],
            "Extracted_periodo_laboratorio_archivo": f"{m['FECHA_INICIO']} a {m['FECHA_FINAL']}"
        }
    return {k: None for k in [
        "Extracted_NIT",
        "Extracted_divipola",
        "Extracted_usp_codigo",
        "Extracted_fecha_inicio",
        "Extracted_fecha_final",
        "Extracted_periodo_laboratorio_archivo"
    ]}

def es_laboratorio(filename):
    nombre = os.path.basename(filename)
    if any(word in nombre.upper() for word in ["DEPARTAMENTO", "MUNICIPIO", "PROVEEDOR"]):
        return False
    return True

def tiene_corregido(nombre):
    nombre = nombre.upper()
    return any(word in nombre for word in ["CORREGIDO", "CORRECCION", "CORRECION"])

def filtrar_priorizando_correccion(files):
    grupos = {}
    for fn in files:
        base = re.sub(r'(\s+|CORREGIDO.*|CORRECCION.*|CORRECION.*)', '', os.path.splitext(os.path.basename(fn))[0])
        grupos.setdefault(base, []).append(fn)
    resultado = []
    archivos_no_tomados = []
    for base, lista in grupos.items():
        corregidos = [f for f in lista if tiene_corregido(f)]
        if corregidos:
            resultado.extend(corregidos)
            no_tomados = set(lista) - set(corregidos)
            for nt in no_tomados:
                archivos_no_tomados.append((nt, "Existía corrección"))
        else:
            resultado.extend(lista)
    return resultado, archivos_no_tomados

def convertir_columnas_fecha(df, columnas):
    for col in columnas:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce').dt.strftime('%d-%m-%Y')
    return df

def consolidar_laboratorio_carpeta(folder, save_path_final):
    inicio = time.time()

    files = glob.glob(os.path.join(folder, "*.xlsx"))
    files = list(filter(es_laboratorio, files))
    files_filtrados, archivos_no_tomados = filtrar_priorizando_correccion(files)

    registros = []
    errores = []

    for filename in files_filtrados:
        try:
            xls = pd.ExcelFile(filename)
            hoja = [h for h in xls.sheet_names if "REG" in h.upper()][0]
            df = pd.read_excel(filename, sheet_name=hoja)
        except Exception as e:
            errores.append({
                "Archivo": os.path.basename(filename),
                "Tipo Error": "Faltan columnas",
                "Detalle": str(faltan)
            })
            continue

        faltan = [col for col in COLS_laboratorio if col not in df.columns]
        if faltan:
            errores.append({
                "Archivo": os.path.basename(filename),
                "Tipo Error": "Faltan columnas",
                "Detalle": str(faltan)
            })
            continue

        df = df.dropna(axis=0, how='all')
        vextra = extraer_variables_nombre(os.path.basename(filename))
        for k, v in vextra.items():
            df[k] = v
        df["Source.Name"] = os.path.basename(filename)

        for col in COLS_laboratorio:
            if df[col].isnull().any():
                errores.append({"Tipo Error": "Nulos en columna", "Detalle": f"{filename} - {col}"})

        df = df.dropna(subset=COLS_laboratorio, how='any')
        registros.append(df)

    # Concatenar DataFrames
    if registros:
        df_final = pd.concat(registros, ignore_index=True)
        df_final = df_final.drop_duplicates(subset=COLS_laboratorio, keep='first')

        columnas_fecha = [
            "FECHA DE LIQUIDACIÓN",
            "FECHA DE TOMA DE LAS MUESTRAS",
            "FECHA DEL ANÁLISIS DE CALIDAD COMPOSICIONAL E HIGIÉNICA"
        ]
        df_final = convertir_columnas_fecha(df_final, columnas_fecha)
    else:
        df_final = pd.DataFrame()

    # Crear DataFrame de no tomados
    df_no_tomados = pd.DataFrame(archivos_no_tomados, columns=["Archivo", "Motivo"])

    # Guardar todo en un Excel con 3 hojas
    with pd.ExcelWriter(save_path_final, engine='xlsxwriter') as writer:
        df_final = df_final.loc[:, ~df_final.columns.str.contains('^Unnamed')]
        df_final.to_excel(writer, sheet_name="compilacion laboratorio", index=False)
        pd.DataFrame(errores).to_excel(writer, sheet_name="errores en compilacion", index=False)
        df_no_tomados.to_excel(writer, sheet_name="archivos no tomados", index=False)

    # Guardar log en txt
    log_path = save_path_final.replace(".xlsx", ".log")
    with open(log_path, "w", encoding="utf-8") as log_file:
        for err in errores:
            log_file.write(f"{err['Tipo Error']}: {err['Detalle']}\n")

    fin = time.time()
    tiempo_total = fin - inicio

    root = tk.Tk()
    root.withdraw()
    mensaje_resumen = (
        f"Archivos procesados: {len(files_filtrados)}\n"
        f"Errores encontrados: {len(errores)}\n"
        f"Archivos no tomados: {len(df_no_tomados)}\n"
        f"Tiempo total: {tiempo_total:.2f} segundos"
    )
    messagebox.showinfo("Proceso completado", mensaje_resumen)

def seleccionar_rutas_y_consolidar():
    root = tk.Tk()
    root.withdraw()

    carpeta = filedialog.askdirectory(title="Seleccione la carpeta de archivos de laboratorio")
    if not carpeta:
        messagebox.showerror("Error", "No se seleccionó ninguna carpeta.")
        return

    # Generar nombre tentativo con fecha actual
    hoy = datetime.date.today()
    nombre_sugerido = f"compilado_laboratorio_{hoy.year}_{hoy.month:02d}_{hoy.day:02d}.xlsx"

    archivo_salida = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        initialfile=nombre_sugerido,
        filetypes=[("Excel files", "*.xlsx")],
        title="Seleccione la ruta para guardar el consolidado de laboratiorio"
    )
    if not archivo_salida:
        messagebox.showerror("Error", "No se seleccionó ruta de archivo de salida.")
        return

    consolidar_laboratorio_carpeta(carpeta, archivo_salida)

if __name__ == "__main__":
    seleccionar_rutas_y_consolidar()
