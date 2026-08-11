"""
============================================================
Script de carga de datos Excel → PostgreSQL
Tabla: uspl.liquidacion_consolidada
Restricción: Si CLAVE_MERGE ya existe, NO se inserta (se reporta).
============================================================

Requisitos:
    pip install psycopg2-binary openpyxl pandas

Uso:
    python cargar_liquidacion_uspl.py

    Puedes modificar las variables de conexión abajo o usar variables
    de entorno: DB_HOST, DB_PORT, DB_NAME, DB_USER, DB_PASSWORD
"""

import os
import sys
import pandas as pd
import psycopg2
from psycopg2 import sql, errors
from datetime import datetime
import tkinter as tk
from tkinter import filedialog
from dotenv import load_dotenv

load_dotenv()

# ============================================================
# CONFIGURACIÓN DE CONEXIÓN (valores cargados desde .env)
# ============================================================
DB_CONFIG = {
    "host":     os.getenv("DB_HOST"),
    "port":     os.getenv("DB_PORT"),
    "dbname":   os.getenv("DB_NAME"),
    "user":     os.getenv("DB_USER"),
    "password": os.getenv("DB_PASSWORD"),
}

HOJA = "Hoja1"


def seleccionar_archivo():
    """Abre una ventana emergente para seleccionar el archivo Excel."""
    # Aviso previo: lanzado desde el Centro de Procesos el diálogo puede quedar
    # detrás de la ventana de la app y parecer que el proceso está colgado.
    print("  ⏳ Esperando a que selecciones el archivo Excel...")
    print("     (si no ves la ventana, búscala en la barra de tareas)")
    sys.stdout.flush()

    root = tk.Tk()
    root.withdraw()  # Ocultar ventana principal
    root.attributes("-topmost", True)
    root.lift()
    root.focus_force()
    archivo = filedialog.askopenfilename(
        parent=root,
        title="Seleccionar archivo Excel",
        filetypes=[("Archivos Excel", "*.xlsx *.xls"), ("Todos los archivos", "*.*")]
    )
    root.destroy()
    return archivo


# ============================================================
# MAPEO: Columna Excel → Columna PostgreSQL
# ============================================================
MAPEO_COLUMNAS = {
    "(A)CLAVE_MERGE":                                                           "clave_merge",
    "(LA) Identificacion Laboratorio":                                          "la_identificacion_laboratorio",
    "(A)periodo-archivo":                                                       "a_periodo_archivo",
    "(A)PERIODO REPORTE (Año)":                                                 "a_periodo_reporte_anio",
    "(A)PERIODO REPORTE (mes)":                                                 "a_periodo_reporte",
    "(A)CORECCION TIPO DE PROVEEDOR":                                           "a_correccion_tipo_proveedor",
    "(A)CÓDIGO DE PREDIO NormalizarIdentificador":                              "a_codigo_predio",
    "(A)DEPARTAMENTO_predio_norm NormalizarIdentificador":                      "a_departamento_predio_norm",
    "(A)MUNICIPIO_predio_norm NormalizarIdentificador":                         "a_municipio_predio_norm",
    "(A)DESTINO CENTRO DE ACOPIO":                                              "a_destino_centro_acopio",
    "(A)VEHICULO UTILIZADO HASTA EL CENTRO DE ACOPIO":                          "a_vehiculo_centro_acopio",
    "(A)RANGO EN (KM) HASTA EL CENTRO DE ACOPIO":                              "a_rango_km_centro_acopio",
    "(A)DESTINO PLANTA PROCESADORA":                                            "a_destino_planta_procesadora",
    "(A)VEHICULO UTILIZADO HASTA LA PLANTA PROCESADORA":                        "a_vehiculo_planta_procesadora",
    "(A)RANGO EN (KM) HASTA LA PLANTA PROCESADORA":                             "a_rango_km_planta_procesadora",
    "(A)Suma de Vol. Recibido DE LECHE CRUDA (Lts)":                            "a_volumen_recibido_leche_lts",
    "(A)Source.Name":                                                           "a_source_name",
    "(L)COMPROBANTE DE PAGO":                                                   "l_comprobante_pago",
    "(L)NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA":                     "l_nit_agente_comprador",
    "(L)NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA":                            "l_nit_proveedor",
    "(L)DEPARTAMENTO DEL PREDIO":                                               "l_departamento_predio",
    "(L)MUNICIPIO DEL PREDIO":                                                  "l_municipio_predio",
    "(L)VEREDA DEL PREDIO":                                                     "l_vereda_predio",
    "(L)CÓDIGO DE PREDIO":                                                      "l_codigo_predio",
    "(L)TIPO DE PROVEEDOR":                                                     "l_tipo_proveedor",
    "(L)PERIODO LIQUIDADO":                                                     "l_periodo_liquidado",
    "(L)FECHA DE LIQUIDACIÓN":                                                  "l_fecha_liquidacion",
    "(L)PROMEDIO MÓVIL % PROTEÍNA":                                             "l_prom_movil_proteina",
    "(L)PROMEDIO MÓVIL % GRASA":                                                "l_prom_movil_grasa",
    "(L)PROMEDIO MÓVIL % SOLIDOS TOTALES":                                      "l_prom_movil_solidos_totales",
    "(L)PROMEDIO MÓVIL % UFC/ML X 1000":                                        "l_prom_movil_ufc_ml",
    "(L)PROMEDIO MÓVIL % RCS/ML X 1000":                                        "l_prom_movil_rcs_ml",
    "(L)CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)":                       "l_cert_hato_tuberculosis",
    "(L)CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)":                         "l_cert_hato_brucelosis",
    "(L)HATO CERTIFICADO EN BPG ($/LT)":                                        "l_hato_certificado_bpg",
    "(L)CERTIFICACIÓN NTC 6550 (SI/NO)":                                        "l_certificacion_ntc_6550",
    "(L)CONCEPTO DE PAGO":                                                      "l_concepto_pago",
    "(L)BONIFICACIÓN POR FRIO ($/LT)":                                          "l_bonificacion_frio",
    "(L)BONIFICACIONES HIGIÉNICAS ($/LT)":                                      "l_bonificaciones_higienicas",
    "(L)BONIFICACIONES VOLUNTARIAS ($/LT)":                                     "l_bonificaciones_voluntarias",
    "(L)DESCUENTO POR TRANSPORTE ($/LT)":                                       "l_descuento_transporte",
    "(L)PRECIO PAGADO CALIDAD COMPOSICIONAL POR LITRO DE LECHE CRUDA ($/LT)":  "l_precio_calidad_composicional",
    "(L)PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)":        "l_precio_resolucion_017",
    "(L)NÚMERO TOTAL DE LITROS COMPRADOS":                                      "l_total_litros_comprados",
    "(L)CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993":            "l_cuota_fomento_cfgl",
    "(L)TOTAL A PAGAR ($)":                                                     "l_total_pagar",
    "(L)CIERRE DE REPORTES":                                                    "l_cierre_reporte",
    "(L)PERIODO REPORTE":                                                       "l_periodo_reporte",
    "(C)Extracted_NIT":                                                         "c_extracted_nit",
    "(C)Extracted_divipola":                                                    "c_extracted_divipola",
    "(C)Extracted_usp_codigo":                                                  "c_extracted_usp_codigo",
    "(C)Extracted_fecha_inicio":                                                "c_extracted_fecha_inicio",
    "(C)Extracted_fecha_final":                                                 "c_extracted_fecha_final",
    "(C)Source.Name":                                                           "c_source_name",
    "(C)TIPO DE PROVEEDOR FINAL":                                               "c_tipo_proveedor_final",
    "(C)Fecha Inicio Periodo Validada":                                         "c_fecha_inicio_periodo_validada",
    "(C)Fecha Fin Periodo Validada":                                            "c_fecha_fin_periodo_validada",
    "(C)diferencia_vol":                                                        "c_diferencia_vol",
    "(C)Vol_Comparado":                                                         "c_vol_comparado",
    "(C)Depto_Igual":                                                           "c_depto_igual",
    "(C)Muni_Igual":                                                            "c_muni_igual",
    "(C)DEPARTAMENTO_USADO":                                                    "c_departamento_usado",
    "(C)MUNICIPIO_USADO":                                                       "c_municipio_usado",
    "(C)REGION_CALCULADA":                                                      "c_region_calculada",
    # (C)UBICACION_ORIGEN, (C)ANIO_TARIFARIO y (C)CONFIG_TARIFARIA_USADA son
    # columnas de trazabilidad del RESULTADO_CRUCE y NO se cargan a la BD
    # (decisión de 2026-08-11). Están excluidas a propósito del mapeo.
    "(C)VOLUMEN_FINAL":                                                         "c_volumen_final",
    "(C)TIPO VEHICULO normalizado adoptado":                                    "c_tipo_vehiculo_normalizado",
    "(C)DISTANCIA_TOTAL_KM":                                                    "c_distancia_total_km",
    "(C)TARIFA TRANSPORTE CALCULADO":                                           "c_tarifa_transporte_calculado",
    "(C)diferencia descuento transporte":                                       "c_dif_descuento_transporte",
    "(C)diagnostico transporte":                                                "c_diagnostico_transporte",
    "(C)BONIFICACION_UFC_NORMA":                                                "c_bonificacion_ufc_norma",
    "(C)COMPARACION_BONIF_UFC":                                                 "c_comparacion_bonif_ufc",
    "(C)diferencia bonif higienica":                                            "c_dif_bonif_higienica",
    "(C)PRECIO PROMEDIO NACIONAL":                                              "c_precio_promedio_nacional",
    "(C)concepto proteina multiplicacion":                                      "c_concepto_proteina_mult",
    "(C)precio_gramo_proteína_región":                                          "c_precio_gramo_proteina_region",
    "(C)concepto grasa multiplicacion":                                         "c_concepto_grasa_mult",
    "(C)precio_gramo_grasa_región":                                             "c_precio_gramo_grasa_region",
    "(C)solidos totales multiplicacion":                                        "c_solidos_totales_mult",
    "(C)precio_gramo_sólidos_región":                                           "c_precio_gramo_solidos_region",
    "(C)PRECIO_CONCEPTO_CALCULADO":                                             "c_precio_concepto_calculado",
    "(C)comparacion precios concepto":                                          "c_comparacion_precios_concepto",
    "(C)% solidos implicito liquidacion":                                       "c_pct_solidos_implicito",
    "(C)diferencia % solidos implicito":                                        "c_dif_pct_solidos_implicito",
    "(C)diagnostico region composicional":                                      "c_diagnostico_region_comp",
    "(C)alerta datos calidad":                                                  "c_alerta_datos_calidad",
    "(C)precio resolucion 017 calculado":                                       "c_precio_resolucion_017_calc",
    "(C)diferencias precios resolucion 017":                                    "c_diferencias_precios_res_017",
    "(C) precio regulado calculado":                                            "c_precio_regulado_calculado",
    "(C) precio regulado crudo":                                                "c_precio_regulado_crudo",
    "(C) diferencia precio regulado":                                           "c_diferencia_precio_regulado",
    "(C)diagnostico liquidacion":                                               "c_diagnostico_liquidacion",
}

# Columnas que el cruce puede generar pero que NO se llevan a la BD a propósito.
# Se listan aquí para que el aviso de "columnas sin mapeo" no las reporte.
COLUMNAS_IGNORADAS = {
    "(C)UBICACION_ORIGEN",
    "(C)ANIO_TARIFARIO",
    "(C)CONFIG_TARIFARIA_USADA",
}


def limpiar_valor(valor):
    """Limpia valores NaN y normaliza coma decimal a punto para columnas NUMERIC."""
    if valor is None:
        return None
    if isinstance(valor, float) and pd.isna(valor):
        return None
    if isinstance(valor, str):
        valor = valor.strip()
        if valor.upper() in ("NAN", "", "(EN BLANCO)", "(en blanco)"):
            return None
        # "1.653,07" → "1653.07"  |  "1653,07" → "1653.07"
        if "," in valor:
            candidato = valor.replace(".", "").replace(",", ".")
            try:
                float(candidato)
                return candidato
            except ValueError:
                pass
    return valor


def construir_insert(columnas_pg):
    """Genera el INSERT con ON CONFLICT para rechazar duplicados."""
    cols = ", ".join(columnas_pg)
    placeholders = ", ".join(["%s"] * len(columnas_pg))

    query = f"""
        INSERT INTO reportes_usp.liquidacion_consolidada ({cols})
        VALUES ({placeholders})
        ON CONFLICT (clave_merge) DO NOTHING
        RETURNING clave_merge;
    """
    return query


def cargar_datos():
    """Lee el Excel y carga los datos en PostgreSQL."""

    print(f"{'='*60}")
    print(f"  CARGA DE DATOS - Liquidación Consolidada USPL")
    print(f"  {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"{'='*60}\n")

    # --------------------------------------------------------
    # 1. Seleccionar y leer Excel
    # --------------------------------------------------------
    ARCHIVO_EXCEL = seleccionar_archivo()
    if not ARCHIVO_EXCEL:
        print("  ERROR: No se seleccionó ningún archivo.")
        sys.exit(1)

    print(f"[1/4] Leyendo archivo: {ARCHIVO_EXCEL} ...")
    try:
        xl = pd.ExcelFile(ARCHIVO_EXCEL)
        if HOJA in xl.sheet_names:
            hoja_usar = HOJA
        else:
            hoja_usar = xl.sheet_names[0]
            print(f"  ⚠ Hoja '{HOJA}' no encontrada. Usando: '{hoja_usar}'")
        df = xl.parse(hoja_usar, dtype=str)
    except FileNotFoundError:
        print(f"  ERROR: No se encontró el archivo '{ARCHIVO_EXCEL}'")
        sys.exit(1)

    print(f"       → {len(df)} registros leídos, {len(df.columns)} columnas.\n")

    # Avisar de columnas del Excel que el mapeo no contempla (columnas nuevas
    # del consolidado que se perderían en silencio). Las de COLUMNAS_IGNORADAS
    # se omiten por decisión, no por descuido.
    sin_mapeo = [
        c for c in df.columns
        if c not in MAPEO_COLUMNAS and c not in COLUMNAS_IGNORADAS
    ]
    if sin_mapeo:
        print(f"  ⚠ {len(sin_mapeo)} columna(s) del Excel SIN mapeo (no se cargarán):")
        for c in sin_mapeo:
            print(f"     - {c}")
        print()

    # Renombrar columnas según mapeo
    df = df.rename(columns=MAPEO_COLUMNAS)

    # Quedarnos solo con las columnas mapeadas
    columnas_pg = list(MAPEO_COLUMNAS.values())
    columnas_existentes = [c for c in columnas_pg if c in df.columns]
    df = df[columnas_existentes]

    # --------------------------------------------------------
    # 2. Verificar duplicados en el propio Excel
    # --------------------------------------------------------
    print("[2/4] Verificando duplicados en el Excel ...")
    duplicados_excel = df[df["clave_merge"].duplicated(keep=False)]
    if len(duplicados_excel) > 0:
        claves_dup = duplicados_excel["clave_merge"].unique()
        print(f"  ⚠ Se encontraron {len(claves_dup)} claves duplicadas EN EL EXCEL:")
        for c in claves_dup[:10]:
            print(f"     - {c}")
        if len(claves_dup) > 10:
            print(f"     ... y {len(claves_dup) - 10} más.")
        # Quedarnos solo con la primera ocurrencia
        df = df.drop_duplicates(subset=["clave_merge"], keep="first")
        print(f"  → Se conservó la primera ocurrencia. Total: {len(df)} registros.\n")
    else:
        print(f"  ✓ Sin duplicados en el Excel.\n")

    # --------------------------------------------------------
    # 3. Conectar a PostgreSQL
    # --------------------------------------------------------
    print("[3/4] Conectando a PostgreSQL ...")
    try:
        conn = psycopg2.connect(**DB_CONFIG)
        conn.autocommit = False
        cur = conn.cursor()
        cur.execute("SET datestyle = 'ISO, DMY';")  # DD/MM/YYYY → interpretación correcta
        print(f"  ✓ Conectado a {DB_CONFIG['host']}:{DB_CONFIG['port']}/{DB_CONFIG['dbname']}\n")
    except Exception as e:
        print(f"  ERROR de conexión: {e}")
        sys.exit(1)

    # El INSERT lleva todas las columnas juntas: si una sola no existe en la
    # tabla, fallan TODAS las filas. Verificarlo antes de recorrer el Excel.
    cur.execute("""
        SELECT column_name
        FROM information_schema.columns
        WHERE table_schema = 'reportes_usp'
          AND table_name   = 'liquidacion_consolidada';
    """)
    columnas_bd = {r[0] for r in cur.fetchall()}
    faltantes = [c for c in columnas_existentes if c not in columnas_bd]
    if faltantes:
        print(f"  ERROR: {len(faltantes)} columna(s) del mapeo no existen en")
        print(f"         reportes_usp.liquidacion_consolidada:")
        for c in faltantes:
            print(f"     - {c}")
        print("\n  → Agréguelas con ALTER TABLE antes de volver a cargar.")
        cur.close()
        conn.close()
        sys.exit(1)

    # --------------------------------------------------------
    # 4. Insertar registros
    # --------------------------------------------------------
    print("[4/4] Insertando registros ...")
    query_insert = construir_insert(columnas_existentes)

    # Columnas a_ disponibles en el Excel (candidatas a actualizar)
    columnas_a = [c for c in columnas_existentes if c.startswith("a_")]

    insertados = 0
    actualizados = 0
    rechazados = 0
    errores = 0
    claves_rechazadas = []
    claves_actualizadas = []

    for idx, row in df.iterrows():
        valores = [limpiar_valor(row[col]) for col in columnas_existentes]

        cur.execute("SAVEPOINT sp_fila")
        try:
            cur.execute(query_insert, valores)
            resultado = cur.fetchone()

            if resultado is None:
                # ON CONFLICT DO NOTHING → ya existía; intentar actualizar a_ vacías
                clave = row["clave_merge"]

                # Solo columnas a_ donde el Excel trae un valor no nulo
                cols_con_valor = [
                    col for col in columnas_a
                    if limpiar_valor(row[col]) is not None
                ]

                if cols_con_valor:
                    sets = ", ".join([f"{col} = COALESCE({col}, %s)" for col in cols_con_valor])
                    where_null = " OR ".join([f"{col} IS NULL" for col in cols_con_valor])
                    query_update = f"""
                        UPDATE reportes_usp.liquidacion_consolidada
                        SET {sets}
                        WHERE clave_merge = %s
                          AND ({where_null});
                    """
                    valores_update = [limpiar_valor(row[col]) for col in cols_con_valor] + [clave]
                    cur.execute(query_update, valores_update)

                    if cur.rowcount > 0:
                        actualizados += 1
                        claves_actualizadas.append(clave)
                    else:
                        rechazados += 1
                        claves_rechazadas.append(clave)
                else:
                    rechazados += 1
                    claves_rechazadas.append(clave)
            else:
                insertados += 1

            cur.execute("RELEASE SAVEPOINT sp_fila")

        except Exception as e:
            cur.execute("ROLLBACK TO SAVEPOINT sp_fila")
            cur.execute("RELEASE SAVEPOINT sp_fila")
            errores += 1
            # Identificar qué columna tiene el valor demasiado largo
            detalle = str(e).split('\n')[0]
            col_problema = ""
            for col, val in zip(columnas_existentes, valores):
                if val and len(str(val)) > 50:
                    col_problema += f"\n     Columna '{col}': {str(val)[:80]!r}"
            print(f"  ERROR fila {idx} (clave: {row.get('clave_merge','?')}): {detalle}{col_problema}")
            continue

    conn.commit()

    # --------------------------------------------------------
    # Reporte final
    # --------------------------------------------------------
    print(f"\n{'='*60}")
    print(f"  RESULTADO DE LA CARGA")
    print(f"{'='*60}")
    print(f"  Total registros en Excel:        {len(df)}")
    print(f"  Insertados correctamente:        {insertados}")
    print(f"  Actualizados (columnas a_ vacías): {actualizados}")
    print(f"  Sin cambios (ya completos):      {rechazados}")
    print(f"  Errores:                         {errores}")
    print(f"{'='*60}")

    if claves_actualizadas:
        print(f"\n  Claves actualizadas (columnas a_ rellenadas):")
        for c in claves_actualizadas[:20]:
            print(f"     ↺ {c}")
        if len(claves_actualizadas) > 20:
            print(f"     ... y {len(claves_actualizadas) - 20} más.")

    if claves_rechazadas:
        print(f"\n  Claves sin cambios (registro completo en BD):")
        for c in claves_rechazadas[:20]:
            print(f"     ✗ {c}")
        if len(claves_rechazadas) > 20:
            print(f"     ... y {len(claves_rechazadas) - 20} más.")

    cur.close()
    conn.close()
    print(f"\n  Conexión cerrada. Proceso finalizado.")


if __name__ == "__main__":
    cargar_datos()
