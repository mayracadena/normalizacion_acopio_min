#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
REPORTE DE DIFERENCIAS LIQUIDACIÓN vs ACOPIO (LITROS Y FILAS POR PLANTA)
=========================================================================
Interfaz visual para seleccionar 3 archivos:
  1. Consolidado de LIQUIDACIÓN  (salida de consolidado_liquidacion.py)
  2. Consolidado de ACOPIO       (archivo "ACOPIO ... PARA CRUCE CON LIQUIDACION")
  3. RESULTADO_CRUCE             (salida de cruce_liquidacion_acopio.py, hojas
                                   Coincidencias / No_Match_Acopio / No_Match_Liquidacion)

Agrupa Liquidación y Acopio por planta+período (extraídos del nombre de
archivo LIQUID/VOL) y compara litros y número de comprobantes entre ambos,
igual que el análisis manual "ERRORES_LIQUIDACION" que se venía haciendo en Excel.
"""

import os
import re
import unicodedata
from datetime import datetime

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    import customtkinter as ctk
    HAS_CTK = True
except ImportError:
    HAS_CTK = False

# ============================================================================
# CONFIG
# ============================================================================
RUTA_SCRIPT = os.path.dirname(os.path.abspath(__file__))
RUTA_REGISTRO_EMPRESAS = os.path.join(
    RUTA_SCRIPT, 'config',
    'normalización de proveedores (NormalizarTipoPlanta) julio 2026.xlsx'
)
RUTA_REGISTRO_RESPONSABLES = os.path.join(
    RUTA_SCRIPT, 'config', 'REGISTRO HISTORICO DE REPORTES.xlsm'
)

PATRON_CODIGO_PERIODO = re.compile(
    r'^(?P<codigo>.+?)-(?:LIQUID|VOL)-(?P<periodo>\d{4}-\d{2}-\d{2}-\d{4}-\d{2}-\d{2})'
)

# Formato de la hoja de salida, por nombre de columna (ver construir_reporte).
COLUMNAS_NUMERICAS = {
    'LITROS LIQUID', 'LITROS VOL', 'DIFERENCIA LITROS VOL-LIQUID',
    'LITROS LIQUID (CRUCE)', 'LITROS ACOPIO (CRUCE)', 'DIFERENCIA CRUCE (LIQUID-ACOPIO)',
}
ANCHOS_COLUMNAS = {
    'NOMBRE EMPRESA': 35, 'CODIGO PLANTA': 25, 'SITUACIÓN': 40,
    'PERSONA RESPONSABLE': 30, 'CORREO RESPONSABLE': 30, 'TELEFONO RESPONSABLE': 18,
    'NOMBRES DE ARCHIVO': 40,
    'archivo liquidacion': 55, 'ARCHIVO LIQUIDACION EN KOBO': 55,
    'archivo volumen': 55, 'ARCHIVO VOLUMEN EN KOBO': 55,
    'LITROS LIQUID': 15, 'LITROS VOL': 15, 'DIFERENCIA LITROS VOL-LIQUID': 18,
    'LITROS LIQUID (CRUCE)': 18, 'LITROS ACOPIO (CRUCE)': 18,
    'DIFERENCIA CRUCE (LIQUID-ACOPIO)': 22,
    'COMPROBANTES DIFERENTES': 45, 'NIT PROVEEDOR DIFERENTES': 40,
}


def _normalizar_encabezado(texto) -> str:
    sin_tildes = unicodedata.normalize('NFD', str(texto)).encode('ascii', 'ignore').decode('ascii')
    return re.sub(r'\s+', ' ', sin_tildes.strip().upper())


def buscar_columna(columnas, *palabras_clave):
    """Busca la primera columna cuyo encabezado (sin tildes/mayúsculas) contenga todas las palabras clave."""
    for col in columnas:
        norm = _normalizar_encabezado(col)
        if all(_normalizar_encabezado(p) in norm for p in palabras_clave):
            return col
    return None


def buscar_columna_exacta(columnas, nombre):
    """Busca la columna cuyo encabezado normalizado coincide EXACTAMENTE con el nombre dado."""
    objetivo = _normalizar_encabezado(nombre)
    for col in columnas:
        if _normalizar_encabezado(col) == objetivo:
            return col
    return None


def _columnas_de_lado(columnas, prefijo, excluir=(), maximo=8):
    """Columnas del archivo de cruce que provienen de un solo lado: '(A)' acopio, '(L)' liquidación.

    Sirven para saber si una fila trae datos de ese lado. Se excluye CLAVE_MERGE porque, aunque
    se llama '(A)CLAVE_MERGE', viene llena en TODAS las filas (es la llave del merge). Se limita
    la cantidad de columnas revisadas porque el archivo de cruce puede tener cientos de miles de filas.
    """
    fuera = {_normalizar_encabezado(c) for c in excluir}
    pref = _normalizar_encabezado(prefijo)
    encontradas = [c for c in columnas
                   if _normalizar_encabezado(c).startswith(pref) and _normalizar_encabezado(c) not in fuera]
    return encontradas[:maximo]


def _tiene_dato(df, columnas):
    """Serie booleana: True en las filas con al menos un valor no vacío en esas columnas."""
    presente = pd.Series(False, index=df.index)
    for col in columnas:
        valores = df[col]
        presente |= valores.notna() & (valores.astype(str).str.strip() != '')
    return presente


def _clasificar_hoja(nombre):
    """'solo_acopio' / 'solo_liquidacion' según el nombre de hoja del RESULTADO_CRUCE, o None.

    RESULTADO_CRUCE trae 3 hojas (Coincidencias / No_Match_Acopio / No_Match_Liquidacion); el
    CONSOLIDADO trae una sola con coincidencias + liquidación sin match, y ahí se decide por fila.
    """
    norm = re.sub(r'[\s_]+', ' ', _normalizar_encabezado(nombre))
    if 'NO MATCH ACOPIO' in norm:
        return 'solo_acopio'
    if 'NO MATCH LIQUIDACION' in norm:
        return 'solo_liquidacion'
    return None


def _norm_clave(valor) -> str:
    """Normaliza comprobante/NIT para comparar entre acopio y liquidación.

    - Los NIT vienen a veces como número (1088342111) y a veces como texto; se pasan a str.
    - Se quitan espacios, puntos y '.0' de floats, y se pasa a mayúsculas.
    """
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ''
    texto = str(valor).strip()
    if texto.endswith('.0') and texto[:-2].isdigit():
        texto = texto[:-2]
    return re.sub(r'[\s.]+', '', texto).upper()


def _texto_valor(valor) -> str:
    """Versión legible de un comprobante/NIT para mostrar (sin '.0' de floats, sin espacios sobrantes)."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ''
    texto = str(valor).strip()
    if texto.endswith('.0') and texto[:-2].isdigit():
        texto = texto[:-2]
    return texto


def _variantes_nit(nit_norm):
    """Formas comparables de un NIT, tolerando el dígito de verificación.

    Un mismo proveedor aparece a veces con el NIT de 9 dígitos (900060535) y a veces con
    10 (9000605351 = NIT + dígito de verificación). Se devuelve el valor tal cual y, si es
    numérico y largo, también sin el último dígito, para que ambas formas se reconozcan iguales.
    """
    if not nit_norm:
        return set()
    variantes = {nit_norm}
    if nit_norm.isdigit() and len(nit_norm) >= 10:
        variantes.add(nit_norm[:-1])  # quitar posible dígito de verificación
    return variantes


def extraer_codigo_periodo(nombre_archivo):
    """Extrae 'NIT-DIVIPOLA-CODIGOUSP' y 'YYYY-MM-DD-YYYY-MM-DD' del nombre LIQUID/VOL."""
    if not isinstance(nombre_archivo, str):
        return None, None
    m = PATRON_CODIGO_PERIODO.match(nombre_archivo)
    if not m:
        return None, None
    return m.group('codigo'), m.group('periodo')


# ============================================================================
# CARGA Y AGRUPACIÓN
# ============================================================================
def cargar_registro_empresas(ruta=RUTA_REGISTRO_EMPRESAS):
    """NIT -> NOMBRE DE EMPRESA, desde el registro de plantas normalizado."""
    if not os.path.exists(ruta):
        return {}
    df = pd.read_excel(ruta, sheet_name=0)
    col_nit = buscar_columna(df.columns, 'NIT')
    col_nombre = buscar_columna(df.columns, 'NOMBRE', 'EMPRESA')
    if not col_nit or not col_nombre:
        return {}
    df[col_nit] = df[col_nit].astype(str).str.extract(r'(\d+)')[0]
    return dict(zip(df[col_nit], df[col_nombre]))


def cargar_responsables(ruta=RUTA_REGISTRO_RESPONSABLES):
    """(codigo_planta, periodo) -> {responsable, correo, telefono}, tomando el envío más reciente.

    El registro tiene 3 hojas (histórico + envíos recientes por tipo de reporte) y cada
    fila trae por separado el archivo de Volumen y el de Liquidación que se subieron en
    ese formulario; se indexan ambos contra la misma persona responsable de esa fila.
    """
    if not os.path.exists(ruta):
        return {}
    try:
        hojas = pd.ExcelFile(ruta, engine='openpyxl').sheet_names
    except Exception:
        return {}

    responsables = {}
    for hoja in hojas:
        df = pd.read_excel(ruta, sheet_name=hoja, engine='openpyxl')
        col_archivo_liq = buscar_columna(df.columns, 'ARCHIVO', 'LIQ', 'CRUDA')
        col_archivo_vol = buscar_columna(df.columns, 'ARCHIVO', 'VOLUMEN', 'CRUDA')
        col_responsable = buscar_columna(df.columns, 'RESPONSABLE', 'NOMBRE', 'COMPLETO')
        col_correo = buscar_columna(df.columns, 'RESPONSABLE', 'CORREO')
        col_telefono = buscar_columna(df.columns, 'RESPONSABLE', 'TELEFONO')
        col_momento = buscar_columna(df.columns, 'SUBMISSION', 'TIME')

        if not col_responsable:
            continue

        for _, fila in df.iterrows():
            momento = fila.get(col_momento) if col_momento else None
            momento = momento if pd.notna(momento) else None
            info = {
                'responsable': fila.get(col_responsable, '') if col_responsable else '',
                'correo': fila.get(col_correo, '') if col_correo else '',
                'telefono': fila.get(col_telefono, '') if col_telefono else '',
                'momento': momento,
            }
            for col_archivo in (col_archivo_liq, col_archivo_vol):
                if not col_archivo:
                    continue
                codigo, periodo = extraer_codigo_periodo(fila.get(col_archivo))
                if not codigo:
                    continue
                key = (codigo, periodo)
                actual = responsables.get(key)
                if actual is None or (momento and (not actual['momento'] or momento > actual['momento'])):
                    responsables[key] = info
    return responsables


def _fecha_envio(fecha, hora):
    """Combina 'END - Fecha' y 'END - Hora' en un Timestamp comparable (o None)."""
    if fecha is None or (isinstance(fecha, float) and pd.isna(fecha)):
        return None
    try:
        ts = pd.Timestamp(fecha).normalize()
    except Exception:
        return None
    if hora is not None and hasattr(hora, 'hour'):
        ts += pd.Timedelta(hours=int(hora.hour), minutes=int(hora.minute), seconds=int(hora.second))
    return ts


def cargar_kobo_archivos(ruta=RUTA_REGISTRO_RESPONSABLES):
    """(codigo_planta, periodo) -> nombre del ÚLTIMO archivo enviado a Kobo, separado LIQUID/VOL.

    Recorre el registro histórico (columnas 'Archivo de liqidación de leche cruda' y
    'Archivo de Volumen de leche cruda') y, por cada planta+período, conserva el archivo del
    envío más reciente según 'END - Fecha' + 'END - Hora'. Sirve para saber si la empresa sí
    envió el archivo aunque no haya quedado en el consolidado.
    Devuelve (kobo_liq, kobo_vol).
    """
    kobo_liq, kobo_vol = {}, {}
    if not os.path.exists(ruta):
        return kobo_liq, kobo_vol
    try:
        hojas = pd.ExcelFile(ruta, engine='openpyxl').sheet_names
    except Exception:
        return kobo_liq, kobo_vol

    for hoja in hojas:
        df = pd.read_excel(ruta, sheet_name=hoja, engine='openpyxl')
        col_liq = buscar_columna(df.columns, 'ARCHIVO', 'LIQ', 'CRUDA')
        col_vol = buscar_columna(df.columns, 'ARCHIVO', 'VOLUMEN', 'CRUDA')
        col_fecha = buscar_columna(df.columns, 'END', 'FECHA')
        col_hora = buscar_columna(df.columns, 'END', 'HORA')
        if not col_liq and not col_vol:
            continue

        for _, fila in df.iterrows():
            fecha = _fecha_envio(fila.get(col_fecha) if col_fecha else None,
                                 fila.get(col_hora) if col_hora else None)
            for col_archivo, indice in ((col_liq, kobo_liq), (col_vol, kobo_vol)):
                if not col_archivo:
                    continue
                nombre = fila.get(col_archivo)
                if not isinstance(nombre, str) or not nombre.strip():
                    continue
                codigo, periodo = extraer_codigo_periodo(nombre.strip())
                if not codigo:
                    continue
                clave = (codigo, periodo)
                actual = indice.get(clave)
                if actual is None or (fecha is not None and (actual[1] is None or fecha > actual[1])):
                    indice[clave] = (nombre.strip(), fecha)
    return kobo_liq, kobo_vol


def cargar_faltantes_periodo(periodo_reporte, ruta=RUTA_REGISTRO_RESPONSABLES):
    """Universo de plantas clasificadas en un PERIODO REPORTE (ej. 'mayo 2026') según Kobo.

    Sirve para incluir en el reporte a las empresas que SÍ reportaron ese período pero no
    quedaron en los consolidados (reportaron mal). Devuelve (por_clave, por_nit), conservando
    el envío más reciente por END:
      por_clave: (codigo, periodo) -> info   -> tienen archivo identificable (código-período).
      por_nit:   nit -> info                 -> archivo ilegible / sin archivo válido (solo NIT).
    info = {nit, planta, responsable, correo, telefono, archivo_liq, archivo_vol, momento}.
    """
    por_clave, por_nit = {}, {}
    if not periodo_reporte or not os.path.exists(ruta):
        return por_clave, por_nit
    objetivo = _normalizar_encabezado(periodo_reporte)
    try:
        hojas = pd.ExcelFile(ruta, engine='openpyxl').sheet_names
    except Exception:
        return por_clave, por_nit

    for hoja in hojas:
        df = pd.read_excel(ruta, sheet_name=hoja, engine='openpyxl')
        col_per = buscar_columna(df.columns, 'PERIODO', 'REPORTE')
        if not col_per:
            continue
        col_liq = buscar_columna(df.columns, 'ARCHIVO', 'LIQ', 'CRUDA')
        col_vol = buscar_columna(df.columns, 'ARCHIVO', 'VOLUMEN', 'CRUDA')
        col_nit = buscar_columna(df.columns, 'DIGITE', 'NIT')
        col_planta = buscar_columna(df.columns, 'SELECCIONE', 'PLANTA', 'REPORTAR')
        col_resp = buscar_columna(df.columns, 'RESPONSABLE', 'NOMBRE', 'COMPLETO')
        col_correo = buscar_columna(df.columns, 'RESPONSABLE', 'CORREO')
        col_tel = buscar_columna(df.columns, 'RESPONSABLE', 'TELEFONO')
        col_fecha = buscar_columna(df.columns, 'END', 'FECHA')
        col_hora = buscar_columna(df.columns, 'END', 'HORA')

        sub = df[df[col_per].apply(lambda v: _normalizar_encabezado(v) == objetivo)]
        for _, fila in sub.iterrows():
            fecha = _fecha_envio(fila.get(col_fecha) if col_fecha else None,
                                 fila.get(col_hora) if col_hora else None)
            arch_liq = fila.get(col_liq) if col_liq else None
            arch_vol = fila.get(col_vol) if col_vol else None
            info = {
                'nit': _norm_clave(fila.get(col_nit)) if col_nit else '',
                'planta': _texto_valor(fila.get(col_planta)) if col_planta else '',
                'responsable': fila.get(col_resp, '') if col_resp else '',
                'correo': fila.get(col_correo, '') if col_correo else '',
                'telefono': fila.get(col_tel, '') if col_tel else '',
                'archivo_liq': arch_liq.strip() if isinstance(arch_liq, str) else '',
                'archivo_vol': arch_vol.strip() if isinstance(arch_vol, str) else '',
                'momento': fecha,
            }
            codigo = periodo = None
            for nombre in (arch_liq, arch_vol):
                cc, pp = extraer_codigo_periodo(nombre if isinstance(nombre, str) else '')
                if cc:
                    codigo, periodo = cc, pp
                    break
            if codigo:
                clave = (codigo, periodo)
                actual = por_clave.get(clave)
                if actual is None or (fecha is not None and (actual['momento'] is None or fecha > actual['momento'])):
                    por_clave[clave] = info
            elif info['nit'] and (info['archivo_liq'] or info['archivo_vol']):
                # Puso un archivo de liquidación/volumen pero el nombre no es identificable (ilegible).
                # (Si no hay archivo de liq/vol, reportó otros tipos —inventarios/ventas/lab— y no aplica.)
                actual = por_nit.get(info['nit'])
                if actual is None or (fecha is not None and (actual['momento'] is None or fecha > actual['momento'])):
                    por_nit[info['nit']] = info
    return por_clave, por_nit


def cargar_liquidacion(ruta):
    """Devuelve (agg, detalle_liq).

    agg: litros por planta+período del consolidado de liquidación.
    detalle_liq: (planta, periodo) -> {(nit_norm, litros_int): comprobante_texto}. Es la fuente
    del comprobante REAL que digitó la empresa (p.ej. 'N/A'), porque el archivo de cruce a veces
    vacía ese valor. Se lee con keep_default_na=False para no perder textos como 'N/A' o 'nan'.
    """
    df = pd.read_excel(ruta, sheet_name=0, keep_default_na=False)

    col_source = buscar_columna(df.columns, 'SOURCE', 'NAME')
    col_litros = buscar_columna(df.columns, 'NUMERO', 'TOTAL', 'LITROS', 'COMPRADOS')
    col_comprobante = buscar_columna(df.columns, 'COMPROBANTE', 'PAGO')
    col_nit_prov = buscar_columna(df.columns, 'NIT', 'PROVEEDOR', 'LECHE')
    # La columna 'duplicado' clasifica cada fila: 'Versión antigua' / 'Versión más reciente' / vacío.
    # NO confundir con 'duplicado_segun_clave' (que marca 'Duplicado' tanto en la versión que se
    # conserva como en la que se descarta; usarla eliminaría ambas y borraría la planta entera).
    col_dup = buscar_columna_exacta(df.columns, 'duplicado')

    faltantes = [n for n, c in [('Source.Name', col_source), ('NÚMERO TOTAL DE LITROS COMPRADOS', col_litros)] if not c]
    if faltantes:
        raise ValueError(f"El archivo de Liquidación no tiene las columnas esperadas: {', '.join(faltantes)}")

    # Descartar únicamente la versión antigua; conservar la más reciente y las no duplicadas.
    if col_dup:
        dup_norm = df[col_dup].apply(_normalizar_encabezado)
        df = df[dup_norm != 'VERSION ANTIGUA']

    df['_LITROS'] = pd.to_numeric(df[col_litros], errors='coerce')  # '' -> NaN por keep_default_na
    codigos_periodos = df[col_source].apply(extraer_codigo_periodo)
    df['_CODIGO_PLANTA'] = codigos_periodos.apply(lambda t: t[0])
    df['_PERIODO'] = codigos_periodos.apply(lambda t: t[1])
    df = df.dropna(subset=['_CODIGO_PLANTA', '_PERIODO'])

    agg = df.groupby(['_CODIGO_PLANTA', '_PERIODO']).agg(
        LITROS_LIQUID=('_LITROS', 'sum'),
        archivo_liquidacion=(col_source, lambda s: '; '.join(sorted({x for x in s if x}))),
    ).reset_index()

    detalle = {}
    if col_comprobante:
        nit_series = df[col_nit_prov] if col_nit_prov else pd.Series([''] * len(df), index=df.index)
        for cod, per, comp_raw, nit_raw, litros in zip(df['_CODIGO_PLANTA'], df['_PERIODO'],
                                                        df[col_comprobante], nit_series, df['_LITROS']):
            try:
                litros_key = int(round(float(litros)))
            except (TypeError, ValueError):
                litros_key = None
            detalle.setdefault((cod, per), {})[(_norm_clave(nit_raw), litros_key)] = comp_raw
    return agg, detalle


def cargar_acopio(ruta):
    """Devuelve (agg, indice_acopio).

    agg: litros y cantidad de FILAS por planta+período.
    indice_acopio: dict (planta, periodo) -> {'comprobantes': set, 'nits': set, 'por_litros': {}}
    tomado del IDENTIFICADOR LIQUIDACIÓN (comprobante|codigo_planta|nit_proveedor|periodo|litros).
    'por_litros' indexa comprobantes/nits por volumen entregado, para emparejar cada registro de
    liquidación con el registro de acopio de la MISMA entrega (mismo volumen) al clasificar.
    """
    df = pd.read_excel(ruta, sheet_name=0)

    col_source = buscar_columna(df.columns, 'SOURCE', 'NAME')
    col_litros = buscar_columna(df.columns, 'SUMA', 'VOL', 'RECIBIDO')
    col_identificador = buscar_columna(df.columns, 'IDENTIFICADOR', 'LIQUIDACION')

    faltantes = [n for n, c in [('Source.Name', col_source), ('Suma de Vol. Recibido', col_litros)] if not c]
    if faltantes:
        raise ValueError(f"El archivo de Acopio no tiene las columnas esperadas: {', '.join(faltantes)}")

    codigos_periodos = df[col_source].apply(extraer_codigo_periodo)
    df['_CODIGO_PLANTA'] = codigos_periodos.apply(lambda t: t[0])
    df['_PERIODO'] = codigos_periodos.apply(lambda t: t[1])
    df = df.dropna(subset=['_CODIGO_PLANTA', '_PERIODO'])

    agg = df.groupby(['_CODIGO_PLANTA', '_PERIODO']).agg(
        LITROS_VOL=(col_litros, 'sum'),
        archivo_volumen=(col_source, lambda s: '; '.join(sorted(set(s.dropna())))),
    ).reset_index()

    indice = {}
    if col_identificador:
        for cod, per, ident, litros in zip(df['_CODIGO_PLANTA'], df['_PERIODO'],
                                           df[col_identificador], df[col_litros]):
            partes = ident.split('|') if isinstance(ident, str) else []
            comp = _norm_clave(partes[0]) if len(partes) > 0 else ''
            nit = _norm_clave(partes[2]) if len(partes) > 2 else ''
            nits_variantes = _variantes_nit(nit) if nit else set()  # forma con/sin dígito de verificación
            # 'nits' incluye variantes (para reconocer el mismo proveedor); 'nits_raw' guarda el NIT
            # tal cual (para distinguir cuando la diferencia es SOLO el dígito de verificación).
            entrada = indice.setdefault((cod, per),
                                        {'comprobantes': set(), 'nits': set(), 'nits_raw': set(), 'por_litros': {}})
            if comp:
                entrada['comprobantes'].add(comp)
            entrada['nits'].update(nits_variantes)
            if nit:
                entrada['nits_raw'].add(nit)
            try:
                litros_key = int(round(float(litros)))
            except (TypeError, ValueError):
                litros_key = None
            if litros_key is not None:
                grupo = entrada['por_litros'].setdefault(
                    litros_key, {'comprobantes': set(), 'nits': set(), 'nits_raw': set()})
                if comp:
                    grupo['comprobantes'].add(comp)
                grupo['nits'].update(nits_variantes)
                if nit:
                    grupo['nits_raw'].add(nit)
    return agg, indice


def cargar_cruce(ruta):
    """Devuelve (sumas, sin_cruce_liq) desde el archivo de cruce.

    Sirve tanto para el RESULTADO_CRUCE (hojas Coincidencias / No_Match_Acopio /
    No_Match_Liquidacion) como para el CONSOLIDADO (una sola hoja).

    sumas, por planta+período:
      LITROS_ACOPIO_CRUCE -> litros de acopio que SÍ cruzaron, es decir SOLO las filas que traen
        lado de acopio Y lado de liquidación. Sumar también las filas de No_Match_Acopio devolvía
        el total del archivo original y hacía que el reporte marcara "sin diferencia" aunque en
        realidad esos litros no hubieran cruzado.
      LITROS_LIQUID_CRUCE -> litros de liquidación presentes en el cruce (hayan cruzado o no),
        porque el cruce siempre conserva la liquidación.
    sin_cruce_liq: registros de liquidación sin contraparte de acopio (comprobante, NIT, litros).

    El código de planta y el período se leen de CLAVE_MERGE:
    comprobante|codigo_planta|nit_proveedor|periodo|litros.
    """
    try:
        hojas = pd.ExcelFile(ruta).sheet_names
    except Exception:
        return None, None

    frames = []
    for hoja in hojas:
        try:
            # keep_default_na=False: conservar 'N/A', 'nan', 'NA', etc. como TEXTO literal en el
            # comprobante y el NIT (si no, pandas los convierte a nulo y se perdería el valor real).
            frame = pd.read_excel(ruta, sheet_name=hoja, keep_default_na=False)
        except Exception:
            continue
        frame['_HOJA'] = hoja
        frames.append(frame)
    if not frames:
        return None, None
    df = pd.concat(frames, ignore_index=True)

    col_clave = buscar_columna(df.columns, 'CLAVE', 'MERGE')
    col_a = buscar_columna(df.columns, 'VOL', 'RECIBIDO')
    col_l = buscar_columna(df.columns, 'NUMERO', 'TOTAL', 'LITROS')
    col_comp = buscar_columna(df.columns, '(L)', 'COMPROBANTE', 'PAGO')
    col_nit = buscar_columna(df.columns, '(L)', 'PROVEEDOR', 'LECHE')
    if not col_clave or not col_a or not col_l:
        return None, None

    # Los litros pueden traer '' (celda vacía, por keep_default_na); se convierten a número.
    df['_LITROS_A'] = pd.to_numeric(df[col_a], errors='coerce')
    df['_LITROS_L'] = pd.to_numeric(df[col_l], errors='coerce')

    partes = df[col_clave].astype(str).str.split('|')
    df['_CODIGO_PLANTA'] = partes.apply(lambda p: p[1] if len(p) > 1 else None)
    df['_PERIODO'] = partes.apply(lambda p: p[3] if len(p) > 3 else None)
    df = df.dropna(subset=['_CODIGO_PLANTA', '_PERIODO'])

    # ¿Qué lados trae cada fila? Se mira si hay dato en las columnas propias de acopio '(A)' y de
    # liquidación '(L)'; en el RESULTADO_CRUCE el nombre de la hoja manda sobre esa detección.
    cols_acopio = _columnas_de_lado(df.columns, '(A)', excluir=[col_clave])
    cols_liquid = _columnas_de_lado(df.columns, '(L)')
    tiene_acopio = _tiene_dato(df, cols_acopio) if cols_acopio else df['_LITROS_A'].notna()
    tiene_liquid = _tiene_dato(df, cols_liquid) if cols_liquid else df['_LITROS_L'].notna()

    tipo_hoja = df['_HOJA'].map(_clasificar_hoja)
    solo_hoja_acopio = tipo_hoja == 'solo_acopio'
    solo_hoja_liquid = tipo_hoja == 'solo_liquidacion'
    hoja_decide = solo_hoja_acopio | solo_hoja_liquid
    tiene_acopio = tiene_acopio.where(~hoja_decide, solo_hoja_acopio)
    tiene_liquid = tiene_liquid.where(~hoja_decide, solo_hoja_liquid)

    cruzo = tiene_acopio & tiene_liquid
    solo_liquid = tiene_liquid & ~tiene_acopio

    df['_A_CRUZADO'] = df['_LITROS_A'].where(cruzo)
    df['_L_EN_CRUCE'] = df['_LITROS_L'].where(tiene_liquid)

    sumas = df.groupby(['_CODIGO_PLANTA', '_PERIODO']).agg(
        LITROS_ACOPIO_CRUCE=('_A_CRUZADO', 'sum'),
        LITROS_LIQUID_CRUCE=('_L_EN_CRUCE', 'sum'),
    ).reset_index()

    # Registros de liquidación que quedaron sin contraparte de acopio.
    sin_cruce = df[solo_liquid]
    sin_cruce_liq = pd.DataFrame({
        '_CODIGO_PLANTA': sin_cruce['_CODIGO_PLANTA'].values,
        '_PERIODO': sin_cruce['_PERIODO'].values,
        'comprobante': sin_cruce[col_comp].values if col_comp else '',
        'nit_prov': sin_cruce[col_nit].values if col_nit else '',
        'litros': sin_cruce['_LITROS_L'].values,
    })
    return sumas, sin_cruce_liq


def _unir_valores(valores):
    """Une TODOS los valores con '; ' (sin recortar).

    Excel admite hasta 32.767 caracteres por celda; si se supera (plantas con muchísimos
    registros) se recorta al límite para no dañar el archivo.
    """
    texto = '; '.join(valores)
    if len(texto) > 32000:
        texto = texto[:32000].rsplit('; ', 1)[0] + '; (…lista recortada por límite de Excel)'
    return texto


def clasificar_causa(sin_cruce_liq, indice_acopio, detalle_liq=None):
    """Lista, por planta+período, los valores de liquidación que no coinciden con acopio.

    Cada registro de liquidación que no cruzó se empareja con el registro de acopio de la MISMA
    entrega (mismo volumen en litros) y se comparan sus dos campos de llave de forma independiente:
      - si el comprobante de liquidación no coincide con el de acopio -> se lista en comprobantes.
      - si el NIT de liquidación no coincide (tolerando el dígito de verificación) -> se lista en NIT.
    El comprobante se toma del archivo de cruce; solo si viene vacío se recupera del detalle de
    liquidación (valor REAL digitado, p.ej. 'N/A'). Emparejar por volumen evita falsos "sí existe" en plantas
    grandes. Si comprobante y NIT coinciden pero el registro no cruzó y el NIT solo difería por el
    dígito de verificación, se marca esa causa. Los valores sin dato se muestran como '(vacío)'.
    Devuelve los valores distintos separados por '; ' en COMPROBANTES_DIFERENTES / NIT_PROV_DIFERENTES.
    """
    detalle_liq = detalle_liq or {}
    if sin_cruce_liq is None or sin_cruce_liq.empty:
        return pd.DataFrame(columns=['_CODIGO_PLANTA', '_PERIODO', 'COMPROBANTES_DIFERENTES', 'NIT_PROV_DIFERENTES'])

    filas = []
    for clave, grupo in sin_cruce_liq.groupby(['_CODIGO_PLANTA', '_PERIODO']):
        acopio = indice_acopio.get(clave, {'comprobantes': set(), 'nits': set(), 'nits_raw': set(), 'por_litros': {}})
        por_litros = acopio.get('por_litros', {})
        det = detalle_liq.get(clave, {})
        comprobantes_dif = []  # listas para conservar orden y evitar duplicados
        nits_dif = []
        for comp_raw_cruce, nit_raw, litros in zip(grupo['comprobante'], grupo['nit_prov'], grupo['litros']):
            nit = _norm_clave(nit_raw)
            try:
                litros_key = int(round(float(litros)))
            except (TypeError, ValueError):
                litros_key = None
            # El cruce a veces vacía el comprobante (p.ej. 'N/A'); SOLO en ese caso se recupera
            # del detalle de liquidación. Buscarlo siempre por (nit, litros) puede devolver el
            # comprobante de OTRA fila del mismo proveedor con el mismo volumen (que sí cruzó)
            # y marcarla erróneamente como '(revisar formato)'.
            comp_raw = comp_raw_cruce
            if not _texto_valor(comp_raw):
                comp_raw = det.get((nit, litros_key), comp_raw)
            comp = _norm_clave(comp_raw)

            # Registro(s) de acopio de la misma entrega (mismo volumen); si no hay, todo el acopio.
            referencia = por_litros.get(litros_key) if litros_key is not None else None
            comps_ref = referencia['comprobantes'] if referencia else acopio['comprobantes']
            nits_ref = referencia['nits'] if referencia else acopio['nits']
            nits_raw_ref = referencia['nits_raw'] if referencia else acopio['nits_raw']

            flag_comp = comp not in comps_ref
            # El proveedor coincide si el NIT (con o sin dígito de verificación) está en acopio.
            proveedor_coincide = bool(_variantes_nit(nit) & nits_ref)
            flag_nit = not proveedor_coincide
            # Mismo proveedor pero el NIT tal cual NO está en acopio -> difieren solo por el dígito de verificación.
            nit_solo_dv = proveedor_coincide and (nit not in nits_raw_ref)

            if flag_comp:                                   # comprobante distinto al de esa entrega
                valor = _texto_valor(comp_raw) or '(vacío)'
                if valor not in comprobantes_dif:
                    comprobantes_dif.append(valor)
            if flag_nit:                                    # NIT de un proveedor distinto
                valor = _texto_valor(nit_raw) or '(vacío)'
                if valor not in nits_dif:
                    nits_dif.append(valor)
            if not flag_comp and not flag_nit:
                # No cruzó pese a que comprobante y proveedor coinciden al normalizar. Se explica la causa:
                if nit_solo_dv:                             # el NIT solo difiere por el dígito de verificación
                    valor = (_texto_valor(nit_raw) or '(vacío)') + ' (dígito verificación)'
                    if valor not in nits_dif:
                        nits_dif.append(valor)
                elif referencia is not None:                # hay entrega del mismo volumen -> difiere el formato del comprobante
                    valor = (_texto_valor(comp_raw) or '(vacío)') + ' (revisar formato)'
                    if valor not in comprobantes_dif:
                        comprobantes_dif.append(valor)
        filas.append({
            '_CODIGO_PLANTA': clave[0], '_PERIODO': clave[1],
            'COMPROBANTES_DIFERENTES': _unir_valores(comprobantes_dif),
            'NIT_PROV_DIFERENTES': _unir_valores(nits_dif),
        })
    return pd.DataFrame(filas)


# ============================================================================
# CONSTRUCCIÓN DEL REPORTE
# ============================================================================
def construir_reporte(ruta_liquidacion, ruta_acopio, ruta_cruce=None, periodo_reporte=None):
    liq, detalle_liq = cargar_liquidacion(ruta_liquidacion)
    vol, indice_acopio = cargar_acopio(ruta_acopio)

    reporte = pd.merge(liq, vol, on=['_CODIGO_PLANTA', '_PERIODO'], how='outer')

    for col in ['LITROS_LIQUID', 'LITROS_VOL']:
        reporte[col] = reporte[col].fillna(0)
    reporte['archivo_liquidacion'] = reporte['archivo_liquidacion'].fillna('SIN ARCHIVO DE LIQUIDACIÓN')
    reporte['archivo_volumen'] = reporte['archivo_volumen'].fillna('SIN ARCHIVO DE VOLUMEN')

    reporte['DIFERENCIA LITROS VOL-LIQUID'] = reporte['LITROS_VOL'] - reporte['LITROS_LIQUID']

    # Sumas del cruce y registros (de un lado y del otro) que no cruzaron.
    cruce_sumas, sin_cruce_liq = cargar_cruce(ruta_cruce) if ruta_cruce else (None, None)

    if cruce_sumas is not None and not cruce_sumas.empty:
        reporte = pd.merge(reporte, cruce_sumas, on=['_CODIGO_PLANTA', '_PERIODO'], how='left')
    else:
        reporte['LITROS_ACOPIO_CRUCE'] = pd.NA
        reporte['LITROS_LIQUID_CRUCE'] = pd.NA

    # Valores (comprobante / NIT proveedor) que impidieron el cruce, listados por planta.
    causa = clasificar_causa(sin_cruce_liq, indice_acopio, detalle_liq)
    if not causa.empty:
        reporte = pd.merge(reporte, causa, on=['_CODIGO_PLANTA', '_PERIODO'], how='left')
    else:
        reporte['COMPROBANTES_DIFERENTES'] = ''
        reporte['NIT_PROV_DIFERENTES'] = ''
    reporte['COMPROBANTES_DIFERENTES'] = reporte['COMPROBANTES_DIFERENTES'].fillna('')
    reporte['NIT_PROV_DIFERENTES'] = reporte['NIT_PROV_DIFERENTES'].fillna('')

    registro_empresas = cargar_registro_empresas()
    reporte['NIT_LOOKUP'] = reporte['_CODIGO_PLANTA'].str.split('-').str[0]
    reporte['NOMBRE EMPRESA'] = reporte['NIT_LOOKUP'].map(registro_empresas).fillna('')

    registro_responsables = cargar_responsables()

    def buscar_responsable(row, campo):
        info = registro_responsables.get((row['_CODIGO_PLANTA'], row['_PERIODO']))
        return info.get(campo, '') if info else ''

    reporte['PERSONA RESPONSABLE'] = reporte.apply(lambda r: buscar_responsable(r, 'responsable'), axis=1)
    reporte['CORREO RESPONSABLE'] = reporte.apply(lambda r: buscar_responsable(r, 'correo'), axis=1)
    reporte['TELEFONO RESPONSABLE'] = reporte.apply(lambda r: buscar_responsable(r, 'telefono'), axis=1)

    # Último archivo LIQUID/VOL efectivamente enviado a Kobo (aunque no esté en el consolidado).
    kobo_liq, kobo_vol = cargar_kobo_archivos()

    def nombre_kobo(row, indice):
        entrada = indice.get((row['_CODIGO_PLANTA'], row['_PERIODO']))
        return entrada[0] if entrada else ''

    reporte['ARCHIVO LIQUIDACION EN KOBO'] = reporte.apply(lambda r: nombre_kobo(r, kobo_liq), axis=1)
    reporte['ARCHIVO VOLUMEN EN KOBO'] = reporte.apply(lambda r: nombre_kobo(r, kobo_vol), axis=1)

    # Resta del cruce: liquidación menos el acopio que efectivamente cruzó.
    litros_liq_cruce = pd.to_numeric(reporte['LITROS_LIQUID_CRUCE'], errors='coerce')
    litros_acp_cruce = pd.to_numeric(reporte['LITROS_ACOPIO_CRUCE'], errors='coerce')
    reporte['DIFERENCIA CRUCE (LIQUID-ACOPIO)'] = litros_liq_cruce - litros_acp_cruce

    reporte['CODIGO PLANTA'] = reporte['_CODIGO_PLANTA']
    reporte['NOMBRES DE ARCHIVO'] = reporte['_CODIGO_PLANTA'] + '-' + reporte['_PERIODO']
    reporte['SITUACION'] = 'En consolidado'

    # Llaves ya presentes en el consolidado (para no duplicar al agregar los faltantes de Kobo).
    claves_existentes = set(zip(reporte['_CODIGO_PLANTA'], reporte['_PERIODO']))
    nits_existentes = set(reporte['NIT_LOOKUP'])

    columnas_salida = [
        'NOMBRE EMPRESA', 'CODIGO PLANTA', 'SITUACION',
        'PERSONA RESPONSABLE', 'CORREO RESPONSABLE', 'TELEFONO RESPONSABLE',
        'NOMBRES DE ARCHIVO',
        'archivo_liquidacion', 'ARCHIVO LIQUIDACION EN KOBO',
        'archivo_volumen', 'ARCHIVO VOLUMEN EN KOBO',
        'LITROS_LIQUID', 'LITROS_VOL', 'DIFERENCIA LITROS VOL-LIQUID',
        'LITROS_LIQUID_CRUCE', 'LITROS_ACOPIO_CRUCE', 'DIFERENCIA CRUCE (LIQUID-ACOPIO)',
        'COMPROBANTES_DIFERENTES', 'NIT_PROV_DIFERENTES',
    ]
    reporte = reporte[columnas_salida].rename(columns={
        'SITUACION': 'SITUACIÓN',
        'archivo_liquidacion': 'archivo liquidacion',
        'archivo_volumen': 'archivo volumen',
        'LITROS_LIQUID': 'LITROS LIQUID',
        'LITROS_VOL': 'LITROS VOL',
        'LITROS_LIQUID_CRUCE': 'LITROS LIQUID (CRUCE)',
        'LITROS_ACOPIO_CRUCE': 'LITROS ACOPIO (CRUCE)',
        'COMPROBANTES_DIFERENTES': 'COMPROBANTES DIFERENTES',
        'NIT_PROV_DIFERENTES': 'NIT PROVEEDOR DIFERENTES',
    })

    # Agregar las empresas clasificadas en el PERIODO REPORTE que no quedaron en los consolidados.
    faltantes = _filas_faltantes_periodo(periodo_reporte, registro_empresas,
                                         claves_existentes, nits_existentes, list(reporte.columns))
    if faltantes:
        reporte = pd.concat([reporte, pd.DataFrame(faltantes, columns=reporte.columns)], ignore_index=True)

    reporte = reporte.sort_values(['NOMBRE EMPRESA', 'CODIGO PLANTA']).reset_index(drop=True)
    return reporte


def _filas_faltantes_periodo(periodo_reporte, registro_empresas, claves_existentes, nits_existentes, columnas):
    """Construye las filas (con las columnas de salida) de las empresas del PERIODO REPORTE que
    reportaron a Kobo pero no están en los consolidados. Ver cargar_faltantes_periodo."""
    if not periodo_reporte:
        return []
    por_clave, por_nit = cargar_faltantes_periodo(periodo_reporte)
    filas = []
    vacios = {c: '' for c in columnas}

    def nombre_empresa(info):
        return registro_empresas.get(info['nit'], '') or _texto_valor(info.get('planta'))

    # Tipo A: archivo identificable (código-período) que no está en el consolidado.
    nits_agregados = set()
    for (codigo, periodo), info in por_clave.items():
        if (codigo, periodo) in claves_existentes:
            continue
        fila = dict(vacios)
        fila.update({
            'NOMBRE EMPRESA': nombre_empresa(info),
            'CODIGO PLANTA': codigo,
            'SITUACIÓN': 'Reportó en Kobo, no quedó en consolidado',
            'PERSONA RESPONSABLE': info['responsable'],
            'CORREO RESPONSABLE': info['correo'],
            'TELEFONO RESPONSABLE': info['telefono'],
            'NOMBRES DE ARCHIVO': f'{codigo}-{periodo}',
            'archivo liquidacion': 'SIN ARCHIVO DE LIQUIDACIÓN',
            'archivo volumen': 'SIN ARCHIVO DE VOLUMEN',
            'ARCHIVO LIQUIDACION EN KOBO': info['archivo_liq'],
            'ARCHIVO VOLUMEN EN KOBO': info['archivo_vol'],
            'LITROS LIQUID': 0, 'LITROS VOL': 0, 'DIFERENCIA LITROS VOL-LIQUID': 0,
            'LITROS LIQUID (CRUCE)': pd.NA, 'LITROS ACOPIO (CRUCE)': pd.NA,
            'DIFERENCIA CRUCE (LIQUID-ACOPIO)': pd.NA,
        })
        filas.append(fila)
        nits_agregados.add(codigo.split('-')[0])

    # Tipo B: archivo ilegible / sin archivo válido (solo NIT y datos del formulario).
    for nit, info in por_nit.items():
        if nit in nits_existentes or nit in nits_agregados:
            continue
        fila = dict(vacios)
        fila.update({
            'NOMBRE EMPRESA': nombre_empresa(info),
            'CODIGO PLANTA': nit,
            'SITUACIÓN': 'Reportó con archivo ilegible o sin archivo válido',
            'PERSONA RESPONSABLE': info['responsable'],
            'CORREO RESPONSABLE': info['correo'],
            'TELEFONO RESPONSABLE': info['telefono'],
            'NOMBRES DE ARCHIVO': '',
            'archivo liquidacion': 'SIN ARCHIVO DE LIQUIDACIÓN',
            'archivo volumen': 'SIN ARCHIVO DE VOLUMEN',
            'ARCHIVO LIQUIDACION EN KOBO': info['archivo_liq'],
            'ARCHIVO VOLUMEN EN KOBO': info['archivo_vol'],
            'LITROS LIQUID': 0, 'LITROS VOL': 0, 'DIFERENCIA LITROS VOL-LIQUID': 0,
            'LITROS LIQUID (CRUCE)': pd.NA, 'LITROS ACOPIO (CRUCE)': pd.NA,
            'DIFERENCIA CRUCE (LIQUID-ACOPIO)': pd.NA,
        })
        filas.append(fila)
    return filas


def dar_formato_institucional(df, ruta_salida):
    with pd.ExcelWriter(ruta_salida, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Diferencias_Liq_Acopio')
        worksheet = writer.sheets['Diferencias_Liq_Acopio']

        fill_header = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
        font_header = Font(color="FFFFFF", bold=True, size=11)
        align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
        border_thin = Border(left=Side(style='thin'), right=Side(style='thin'),
                              top=Side(style='thin'), bottom=Side(style='thin'))

        for cell in worksheet[1]:
            cell.fill = fill_header
            cell.font = font_header
            cell.alignment = align_center
            cell.border = border_thin

        # Se resuelven por NOMBRE de columna (no por letra) para no descuadrarse al agregar columnas.
        indices_numericos = {i for i, col in enumerate(df.columns, start=1)
                             if col in COLUMNAS_NUMERICAS}
        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.border = border_thin
                cell.alignment = align_center if cell.column in indices_numericos else align_left

        for i, col in enumerate(df.columns, start=1):
            worksheet.column_dimensions[get_column_letter(i)].width = ANCHOS_COLUMNAS.get(col, 25)

        ultima_columna = get_column_letter(len(df.columns))
        worksheet.auto_filter.ref = f"A1:{ultima_columna}{len(df) + 1}"
        worksheet.freeze_panes = "A2"


# ============================================================================
# INTERFAZ VISUAL
# ============================================================================
class ReporteDiferenciasApp:
    def __init__(self, root):
        self.root = root
        self.ruta_liquidacion = ""
        self.ruta_acopio = ""
        self.ruta_cruce = ""

        self.root.title("Reporte de Diferencias Liquidación vs Acopio - Ministerio")
        self.root.geometry("720x560")
        self.root.resizable(False, False)

        if HAS_CTK:
            ctk.set_appearance_mode("Light")
            ctk.set_default_color_theme("dark-blue")
            self.setup_ui_ctk()
        else:
            self.root.configure(bg="#f0f2f5")
            self.setup_ui_tk()

    def _fila_ctk(self, parent, etiqueta, comando):
        lbl = ctk.CTkLabel(parent, text=etiqueta, font=ctk.CTkFont(weight="bold"))
        lbl.pack(anchor="w")
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.pack(fill="x", pady=(5, 15))
        entry = ctk.CTkEntry(frame, width=520, state="disabled")
        entry.pack(side="left", padx=(0, 10))
        btn = ctk.CTkButton(frame, text="Examinar", command=comando, width=100)
        btn.pack(side="left")
        return entry

    def setup_ui_ctk(self):
        header_frame = ctk.CTkFrame(self.root, fg_color="#002060", corner_radius=0)
        header_frame.pack(fill="x", pady=(0, 20))
        ctk.CTkLabel(header_frame, text="Reporte de Diferencias Liquidación vs Acopio",
                     font=ctk.CTkFont(size=18, weight="bold"), text_color="white").pack(pady=15)

        main_frame = ctk.CTkFrame(self.root, fg_color="transparent")
        main_frame.pack(fill="both", expand=True, padx=40)

        self.ent_liq = self._fila_ctk(main_frame, "Consolidado de LIQUIDACIÓN:", self.buscar_liquidacion)
        self.ent_acp = self._fila_ctk(main_frame, "Consolidado de ACOPIO:", self.buscar_acopio)
        self.ent_cruce = self._fila_ctk(main_frame, "CONSOLIDADO/RESULTADO_CRUCE (opcional):", self.buscar_cruce)

        ctk.CTkLabel(main_frame, text="PERIODO REPORTE (opcional, ej: mayo 2026):",
                     font=ctk.CTkFont(weight="bold")).pack(anchor="w")
        self.ent_periodo = ctk.CTkEntry(main_frame, width=250, placeholder_text="mayo 2026")
        self.ent_periodo.pack(anchor="w", pady=(5, 15))

        self.btn_generar = ctk.CTkButton(main_frame, text="Generar Reporte de Diferencias",
                                          font=ctk.CTkFont(size=14, weight="bold"),
                                          height=40, command=self.generar_reporte)
        self.btn_generar.pack(pady=(10, 20))

        self.lbl_status = ctk.CTkLabel(main_frame, text="Esperando archivos...", text_color="#555555")
        self.lbl_status.pack()

    def _fila_tk(self, parent, etiqueta, comando, var):
        tk.Label(parent, text=etiqueta, bg="#f0f2f5", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(10, 0))
        frame = tk.Frame(parent, bg="#f0f2f5")
        frame.pack(fill="x", pady=(5, 5))
        entry = tk.Entry(frame, textvariable=var, width=70, state="readonly")
        entry.pack(side="left", padx=(0, 10))
        tk.Button(frame, text="Examinar", command=comando).pack(side="left")

    def setup_ui_tk(self):
        header = tk.Frame(self.root, bg="#002060")
        header.pack(fill="x")
        tk.Label(header, text="Reporte de Diferencias Liquidación vs Acopio", bg="#002060", fg="white",
                 font=("Segoe UI", 14, "bold")).pack(pady=15)

        main_frame = tk.Frame(self.root, bg="#f0f2f5")
        main_frame.pack(fill="both", expand=True, padx=30, pady=10)

        self.var_liq = tk.StringVar()
        self.var_acp = tk.StringVar()
        self.var_cruce = tk.StringVar()
        self.var_periodo = tk.StringVar()
        self._fila_tk(main_frame, "Consolidado de LIQUIDACIÓN:", self.buscar_liquidacion, self.var_liq)
        self._fila_tk(main_frame, "Consolidado de ACOPIO:", self.buscar_acopio, self.var_acp)
        self._fila_tk(main_frame, "CONSOLIDADO/RESULTADO_CRUCE (opcional):", self.buscar_cruce, self.var_cruce)

        tk.Label(main_frame, text="PERIODO REPORTE (opcional, ej: mayo 2026):", bg="#f0f2f5",
                 font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(10, 0))
        tk.Entry(main_frame, textvariable=self.var_periodo, width=30).pack(anchor="w", pady=(5, 5))

        tk.Button(main_frame, text="Generar Reporte de Diferencias", command=self.generar_reporte,
                  bg="#002060", fg="white", font=("Segoe UI", 11, "bold"), height=2).pack(pady=20)

        self.lbl_status = tk.Label(main_frame, text="Esperando archivos...", bg="#f0f2f5", fg="#555555")
        self.lbl_status.pack()

    def _set_entry(self, entry_or_var, ruta):
        if HAS_CTK:
            entry_or_var.configure(state="normal")
            entry_or_var.delete(0, "end")
            entry_or_var.insert(0, ruta)
            entry_or_var.configure(state="disabled")
        else:
            entry_or_var.set(ruta)

    def buscar_liquidacion(self):
        ruta = filedialog.askopenfilename(title="Seleccionar consolidado de Liquidación", filetypes=[("Excel files", "*.xlsx")])
        if ruta:
            self.ruta_liquidacion = ruta
            self._set_entry(self.ent_liq if HAS_CTK else self.var_liq, ruta)

    def buscar_acopio(self):
        ruta = filedialog.askopenfilename(title="Seleccionar consolidado de Acopio", filetypes=[("Excel files", "*.xlsx")])
        if ruta:
            self.ruta_acopio = ruta
            self._set_entry(self.ent_acp if HAS_CTK else self.var_acp, ruta)

    def buscar_cruce(self):
        ruta = filedialog.askopenfilename(title="Seleccionar RESULTADO_CRUCE", filetypes=[("Excel files", "*.xlsx")])
        if ruta:
            self.ruta_cruce = ruta
            self._set_entry(self.ent_cruce if HAS_CTK else self.var_cruce, ruta)

    def update_status(self, texto, color="#555555"):
        self.lbl_status.configure(text=texto) if HAS_CTK else self.lbl_status.config(text=texto)
        try:
            self.lbl_status.configure(text_color=color) if HAS_CTK else self.lbl_status.config(fg=color)
        except Exception:
            pass
        self.root.update_idletasks()

    def generar_reporte(self):
        if not self.ruta_liquidacion or not self.ruta_acopio:
            messagebox.showwarning("Advertencia", "Debe seleccionar al menos el archivo de Liquidación y el de Acopio.")
            return
        try:
            self.update_status("Procesando archivos, esto puede tardar unos segundos...")
            periodo = (self.ent_periodo.get() if HAS_CTK else self.var_periodo.get()).strip()
            reporte = construir_reporte(self.ruta_liquidacion, self.ruta_acopio,
                                        self.ruta_cruce or None, periodo or None)

            default_name = f"Reporte_Diferencias_Liquidacion_Acopio_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            ruta_salida = filedialog.asksaveasfilename(
                defaultextension=".xlsx", initialfile=default_name,
                title="Guardar reporte de diferencias", filetypes=[("Excel files", "*.xlsx")]
            )
            if not ruta_salida:
                self.update_status("Operación cancelada por el usuario.")
                return

            dar_formato_institucional(reporte, ruta_salida)
            self.update_status("¡Reporte generado con éxito!", "green" if HAS_CTK else "#008000")
            messagebox.showinfo("Éxito", f"El reporte fue guardado en:\n{ruta_salida}\n\nPlantas comparadas: {len(reporte)}")
        except Exception as e:
            self.update_status(f"Error: {str(e)}", "red")
            messagebox.showerror("Error", f"Ha ocurrido un error inesperado:\n{str(e)}")


if __name__ == "__main__":
    app_root = ctk.CTk() if HAS_CTK else tk.Tk()
    app = ReporteDiferenciasApp(app_root)
    app_root.mainloop()
