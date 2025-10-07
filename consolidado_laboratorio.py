import os
import glob
import pandas as pd
import re
import time
import datetime
import tkinter as tk
from tkinter import filedialog, messagebox
import unicodedata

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

# Columna excluida de obligatoriedad para evitar descartes si está vacía
COLUMNAS_OBLIGATORIAS = [
    "COMPROBANTE DE PAGO",
    "NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA",
    "NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA",
    "FECHA DE LIQUIDACIÓN",
    "NOMBRE DEL LABORATORIO",
    "FECHA DE TOMA DE LAS MUESTRAS",
    "CÓDIGO DE LA MUESTRA"       
]

COLUMNAS_RESULTADOS = [
    "RESULTADOS ANÁLISIS DE CALIDAD PROTEÍNA (%)",
    "RESULTADOS ANÁLISIS DE CALIDAD GRASA (%)",
    "RESULTADOS ANÁLISIS DE CALIDAD SÓLIDOS TOTALES (%)",
    "RESULTADOS ANÁLISIS UFC/ML X 1000",
    "RECUENTO DE RCS/ML X 1000",
]


# ------------------ UTILIDADES ------------------
def procesar_columnas_resultados(df, errores, archivo_nombre):
    # Detecta filas que cumplen el criterio
    mask_valido = df[COLUMNAS_RESULTADOS].gt(0).any(axis=1)
    # Filas inválidas (todas vacías o <=0)
    df_invalido = df[~mask_valido]
    # Registrar los descartados
    if not df_invalido.empty:
        for idx, row in df_invalido.iterrows():
            errores.append({
                "Archivo": archivo_nombre,
                "Tipo Error": "Fila descartada: sin resultados válidos",
                "Detalle": row.to_dict()
            })
    # Sólo conservar filas con al menos una columna resultado >0
    df = df[mask_valido].copy()
    # Donde hay al menos un resultado >0, rellenar NaN de las otras con 0
    df[COLUMNAS_RESULTADOS] = df[COLUMNAS_RESULTADOS].apply(
        lambda row: [v if (pd.notna(v) and v > 0) else (0 if row.gt(0).any() else v) for v in row], axis=1, result_type='expand'
    )
    return df


def normalize_text(text: str) -> str:
    """Devuelve el texto en mayúsculas y sin acentos."""
    text = unicodedata.normalize("NFD", str(text))
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    return text.upper()

def extraer_variables_nombre(nombre):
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
    nombre = os.path.basename(filename)
    if any(word in nombre.upper() for word in ["DEPARTAMENTO", "MUNICIPIO", "PROVEEDOR"]):
        return False
    return True

# ------------------ FILTRADO CORRECCIÓN ------------------
def tiene_corregido(nombre):
    norm = normalize_text(nombre)
    return any(pal in norm for pal in ["CORREGIDO", "CORRECCION", "CORRECION"])

def clave_base(nombre):
    sin_ext = os.path.splitext(nombre)[0]
    norm = normalize_text(sin_ext)
    patron = r"^(\d+-\d+-\d+-[A-Za-z ]+-\d{4}-\d{2}-\d{2}-\d{4}-\d{2}-\d{2})"
    m = re.match(patron, norm)
    if m:
        return m.group(1)
    norm = re.sub(r"(CORREGIDO.*|CORRECCION.*|CORRECION.*)", "", norm)
    norm = re.sub(r"-\d+_\d+_\d+$", "", norm)
    return norm.strip(" _-")

def leer_contenido_excel(filepath):
    try:
        xls = pd.ExcelFile(filepath)
        hoja_valida = None
        for hoja in xls.sheet_names:
            if "REG" in hoja.upper():
                hoja_valida = hoja
                break
        if hoja_valida is None:
            hoja_valida = xls.sheet_names[0]
        df = pd.read_excel(xls, sheet_name=hoja_valida)
        df = df.dropna(how='all')
        columnas_clave = [col for col in COLS_laboratorio if col in df.columns]
        if columnas_clave:
            df = df[columnas_clave]
        return df
    except Exception:
        return pd.DataFrame()

def archivos_son_duplicados(file1, file2):
    df1 = leer_contenido_excel(file1)
    df2 = leer_contenido_excel(file2)
    if df1.empty or df2.empty:
        return False
    try:
        return df1.reset_index(drop=True).equals(df2.reset_index(drop=True))
    except:
        return False

def filtrar_priorizando_correccion(files):
    grupos = {}
    for fn in files:
        base = clave_base(os.path.basename(fn))
        grupos.setdefault(base, []).append(fn)
    resultado = []
    archivos_no_tomados = []
    for base, lista in grupos.items():
        corregidos = [f for f in lista if tiene_corregido(f)]
        if corregidos:
            resultado.append(corregidos[0])
            for nt in lista:
                if nt != corregidos[0]:
                    archivos_no_tomados.append((os.path.basename(nt), "Existía versión corregida"))
        else:
            tomados = []
            no_tomados = []
            for f in lista:
                if not tomados:
                    tomados.append(f)
                else:
                    es_duplicado = False
                    for t in tomados:
                        if archivos_son_duplicados(t, f):
                            es_duplicado = True
                            break
                    if es_duplicado:
                        no_tomados.append(f)
                    else:
                        tomados.append(f)
            resultado.extend(tomados)
            for nt in no_tomados:
                archivos_no_tomados.append((os.path.basename(nt), "Archivo duplicado"))
    return resultado, archivos_no_tomados

# ------------------ FECHAS ------------------
def convertir_columnas_fecha(df, columnas):
    for col in columnas:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce')
            if pd.api.types.is_datetime64_any_dtype(df[col]):
                df[col] = df[col].dt.strftime('%d-%m-%Y')
    return df

# ------------------ CONSOLIDACIÓN PRINCIPAL ------------------
def consolidar_laboratorio_carpeta(folder, save_path_final):
    inicio = time.time()
    todos = glob.glob(os.path.join(folder, "*.xlsx"))
    candidatos = []
    archivos_no_tomados = []

    for f in todos:
        if es_laboratorio(f):
            candidatos.append(f)
        else:
            archivos_no_tomados.append((os.path.basename(f), "Nombre no corresponde a laboratorio"))

    files_filtrados, duplicados_descartados = filtrar_priorizando_correccion(candidatos)
    archivos_no_tomados.extend(duplicados_descartados)

    registros, errores = [], []

    for filename in files_filtrados:
        try:
            xls = pd.ExcelFile(filename)
            hoja = [h for h in xls.sheet_names if "REG" in h.upper()][0]
            df = pd.read_excel(filename, sheet_name=hoja)
            df = procesar_columnas_resultados(df, errores, os.path.basename(filename))
        except Exception as e:
            errores.append({
                "Archivo": os.path.basename(filename),
                "Tipo Error": "Error al leer archivo",
                "Detalle": str(e)
            })
            archivos_no_tomados.append((os.path.basename(filename), "Error al leer archivo"))
            continue

        faltan = [col for col in COLUMNAS_OBLIGATORIAS if col not in df.columns]
        if faltan:
            errores.append({
                "Archivo": os.path.basename(filename),
                "Tipo Error": "Faltan columnas",
                "Detalle": str(faltan)
            })
            archivos_no_tomados.append((os.path.basename(filename), "Faltan columnas requeridas"))
            continue

        df = df.dropna(axis=0, how='all')
        df = df.dropna(subset=COLUMNAS_OBLIGATORIAS, how='any')

        if df.empty:
            errores.append({
                "Archivo": os.path.basename(filename),
                "Tipo Error": "Sin datos válidos",
                "Detalle": "Todas las filas fueron eliminadas por nulos"
            })
            archivos_no_tomados.append((os.path.basename(filename), "Sin datos válidos"))
            continue

        vextra = extraer_variables_nombre(os.path.basename(filename))
        for k, v in vextra.items():
            df[k] = v
        df["Source.Name"] = os.path.basename(filename)

        if "COMPROBANTE DE PAGO" in df.columns:
            df["COMPROBANTE DE PAGO_BUSQ"] = df["COMPROBANTE DE PAGO"]

        registros.append(df)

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

    df_no_tomados = pd.DataFrame(archivos_no_tomados, columns=["Archivo", "Motivo"])

    with pd.ExcelWriter(save_path_final, engine='xlsxwriter') as writer:
        df_final.loc[:, ~df_final.columns.str.contains('^Unnamed')].to_excel(
            writer, sheet_name="compilacion laboratorio", index=False)
        pd.DataFrame(errores).to_excel(writer, sheet_name="errores en compilacion", index=False)
        df_no_tomados.to_excel(writer, sheet_name="archivos no tomados", index=False)

    log_path = save_path_final.replace(".xlsx", ".log")
    with open(log_path, "w", encoding="utf-8") as log_file:
        for err in errores:
            log_file.write(f"{err['Tipo Error']}: {err['Detalle']}\n")

    fin = time.time()
    tk.Tk().withdraw()
    messagebox.showinfo(
        "Resumen",
        f"Archivos procesados: {len(files_filtrados)}\n"
        f"Registros consolidados: {len(df_final)}\n"
        f"Archivos no tomados: {len(df_no_tomados)}\n"
        f"Errores: {len(errores)}\n"
        f"Tiempo: {fin - inicio:.2f} s"
    )

# ------------------ INTERFAZ ------------------
def seleccionar_rutas_y_consolidar():
    root = tk.Tk()
    root.withdraw()
    carpeta = filedialog.askdirectory(title="Seleccione la carpeta de archivos de laboratorio")
    if not carpeta:
        messagebox.showerror("Error", "No se seleccionó ninguna carpeta.")
        return
    hoy = datetime.date.today()
    nombre_sugerido = f"compilado_laboratorio_{hoy.year}_{hoy.month:02d}_{hoy.day:02d}.xlsx"
    archivo_salida = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        initialfile=nombre_sugerido,
        filetypes=[("Excel files", "*.xlsx")],
        title="Seleccione la ruta para guardar el consolidado de laboratorio"
    )
    if not archivo_salida:
        messagebox.showerror("Error", "No se seleccionó ruta de archivo de salida.")
        return
    consolidar_laboratorio_carpeta(carpeta, archivo_salida)

if __name__ == "__main__":
    seleccionar_rutas_y_consolidar()
