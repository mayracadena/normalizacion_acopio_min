#!/usr/bin/env python3
"""
Script para cruce de datos entre archivos de Liquidación y Acopio
Versión integrada que combina:
- Estructura original de comparaciones y análisis de coincidencias
- Nueva lógica de negocio con validaciones según reglas específicas
Optimizado con Polars para procesamiento y Pandas para salida
"""

import polars as pl
import pandas as pd
import numpy as np
from datetime import datetime
from pathlib import Path
import re
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
from typing import Tuple
import sys
import unicodedata

from salida_usuario import pedir_destino


# ============================================================================
# CONSTANTES
# ============================================================================
FACTOR_CONVERSION = 10.32  # Factor fijo para cálculos de calidad
TOLERANCIA_DIF_PRECIO = 1.0  # $/lt: diferencias menores o iguales se consideran redondeo, no error de liquidación


def _a_float(valor):
    """Convierte a float; devuelve None si es nulo, vacío o no numérico."""
    try:
        if valor is None or pd.isna(valor):
            return None
        return float(valor)
    except (ValueError, TypeError):
        return None


def _normalizar_texto_basico(texto) -> str:
    """Strip, uppercase and collapse internal whitespace."""
    return re.sub(r'\s+', ' ', str(texto).strip().upper())


def _quitar_tildes(texto) -> str:
    """Elimina tildes/diacríticos (CÓRDOBA → CORDOBA)."""
    return unicodedata.normalize('NFD', str(texto)).encode('ascii', 'ignore').decode('ascii')


# '0' y '0.0' se tratan como vacíos: aparecen como marcador de "sin dato" en
# los campos geográficos (municipio "0") y nunca son un nombre válido.
VALORES_TEXTO_VACIOS = {'', '(EN BLANCO)', 'NAN', 'NONE', 'NA', 'N/A', '<NA>', '0', '0.0'}


def _es_valor_texto_vacio(valor) -> bool:
    """Identifica nulos y marcadores comunes de texto vacio."""
    if valor is None or pd.isna(valor):
        return True
    return _normalizar_texto_basico(valor) in VALORES_TEXTO_VACIOS


def _coalescer_texto_pandas(df, columna_principal: str, columna_respaldo: str) -> pd.Series:
    """Usa la columna principal y, si esta vacia, cae a la columna de respaldo."""
    principal = df[columna_principal] if columna_principal in df.columns else pd.Series('', index=df.index)
    respaldo = df[columna_respaldo] if columna_respaldo in df.columns else pd.Series('', index=df.index)
    return principal.where(~principal.apply(_es_valor_texto_vacio), respaldo)


def _valor_texto_valido_polars(nombre_columna: str) -> pl.Expr:
    """Expresion booleana para valores geograficos informados en Polars."""
    texto = pl.col(nombre_columna).cast(pl.Utf8).str.strip_chars().str.to_uppercase().fill_null("")
    return pl.col(nombre_columna).is_not_null() & ~texto.is_in(list(VALORES_TEXTO_VACIOS))


MESES_ES = {
    'enero': 1, 'febrero': 2, 'marzo': 3, 'abril': 4,
    'mayo': 5, 'junio': 6, 'julio': 7, 'agosto': 8,
    'septiembre': 9, 'octubre': 10, 'noviembre': 11, 'diciembre': 12,
}


def _mes_desde_valor(valor):
    """Convierte un mes escrito ('Febrero') o numérico (2, '2.0') a 1-12, o None."""
    if _es_valor_texto_vacio(valor):
        return None
    texto = _quitar_tildes(str(valor)).strip().lower()
    if texto in MESES_ES:
        return MESES_ES[texto]
    try:
        numero = int(float(texto))
        return numero if 1 <= numero <= 12 else None
    except (ValueError, TypeError):
        return None


def _anio_desde_valor(valor):
    """Convierte un año numérico o de texto ('2026', 2026.0) a int, o None."""
    if _es_valor_texto_vacio(valor):
        return None
    try:
        numero = int(float(str(valor).strip()))
        return numero if 1900 <= numero <= 2100 else None
    except (ValueError, TypeError):
        return None


def _mes_anio_desde_texto(texto):
    """Extrae (mes, año) de un texto tipo 'febrero 2026' o 'FEBRERO DE 2026'."""
    if texto is None or pd.isna(texto):
        return (None, None)
    palabras = _quitar_tildes(str(texto)).lower().replace('-', ' ').replace('/', ' ').split()
    mes = anio = None
    for palabra in palabras:
        if mes is None and palabra in MESES_ES:
            mes = MESES_ES[palabra]
        elif anio is None and re.fullmatch(r'(19|20)\d{2}', palabra):
            anio = int(palabra)
    return (mes, anio) if mes and anio else (None, None)


def _prefijo_desde_periodo(texto):
    """Convierte ``junio 2026`` en el prefijo sugerido ``06_JUNIO_2026_``."""
    mes, anio = _mes_anio_desde_texto(texto)
    if not mes or not anio:
        return None
    nombre_mes = next(nombre for nombre, numero in MESES_ES.items() if numero == mes)
    return f"{mes:02d}_{nombre_mes.upper()}_{anio}_"


def conectar_base_datos_cruce():
    """Abre la misma conexión PostgreSQL configurada para los cargadores ETL."""
    try:
        from cargar_liquidacion import conectar
    except ImportError as exc:
        raise RuntimeError(
            "No fue posible cargar la conexión a la base de datos. "
            "Verifique que psycopg2 y python-dotenv estén instalados."
        ) from exc
    return conectar()


def consultar_dataframe(conexion, consulta, parametros=()):
    """Ejecuta una consulta de solo lectura y devuelve el resultado como DataFrame."""
    with conexion.cursor() as cursor:
        cursor.execute(consulta, parametros)
        columnas = [
            descripcion.name if hasattr(descripcion, 'name') else descripcion[0]
            for descripcion in cursor.description
        ]
        # PostgreSQL entrega NUMERIC como Decimal. Convertirlo aquí a float
        # conserva el mismo tipo que trae Excel y evita que la preparación
        # genérica de columnas object lo transforme en texto.
        return pd.DataFrame.from_records(
            cursor.fetchall(),
            columns=columnas,
            coerce_float=True,
        )


def obtener_periodos_base_datos(conexion):
    """Lista los períodos presentes en Liquidación o Acopio y sus cantidades."""
    consulta = """
        WITH periodos_liquidacion AS (
            SELECT periodo_reporte, COUNT(*)::bigint AS registros_liquidacion
            FROM reportes_usp.liquidacion
            WHERE periodo_reporte IS NOT NULL
              AND btrim(periodo_reporte) <> ''
            GROUP BY periodo_reporte
        ),
        periodos_acopio AS (
            SELECT periodo_reporte, COUNT(*)::bigint AS registros_acopio
            FROM reportes_usp.acopio
            WHERE periodo_reporte IS NOT NULL
              AND btrim(periodo_reporte) <> ''
            GROUP BY periodo_reporte
        )
        SELECT
            COALESCE(l.periodo_reporte, a.periodo_reporte) AS periodo_reporte,
            COALESCE(l.registros_liquidacion, 0) AS registros_liquidacion,
            COALESCE(a.registros_acopio, 0) AS registros_acopio
        FROM periodos_liquidacion l
        FULL OUTER JOIN periodos_acopio a USING (periodo_reporte)
    """
    df = consultar_dataframe(conexion, consulta)
    periodos = [
        {
            'periodo_reporte': str(fila.periodo_reporte).strip(),
            'registros_liquidacion': int(fila.registros_liquidacion),
            'registros_acopio': int(fila.registros_acopio),
        }
        for fila in df.itertuples(index=False)
    ]

    def clave_orden(fila):
        mes, anio = _mes_anio_desde_texto(fila['periodo_reporte'])
        return (anio or 0, mes or 0, fila['periodo_reporte'])

    return sorted(periodos, key=clave_orden, reverse=True)


def _mes_anio_de_fila(fila: dict):
    """
    Determina (mes, año) del período de reporte de un registro del cruce.
    Orden de búsqueda:
      1. 'PERIODO REPORTE' de liquidación (texto 'febrero 2026')
      2. 'PERIODO REPORTE (mes)' / 'PERIODO REPORTE (Año)' de acopio
      3. 'Extracted_fecha_inicio' del nombre del archivo (yyyy-mm-dd)
    """
    mes, anio = _mes_anio_desde_texto(fila.get('PERIODO REPORTE'))
    if mes:
        return (mes, anio)

    mes = _mes_desde_valor(fila.get('PERIODO REPORTE (mes)'))
    anio = _anio_desde_valor(fila.get('PERIODO REPORTE (Año)'))
    if mes and anio:
        return (mes, anio)

    fecha = fila.get('Extracted_fecha_inicio')
    if fecha is not None and not pd.isna(fecha):
        m = re.match(r'^\s*(\d{4})-(\d{1,2})-(\d{1,2})', str(fecha))
        if m and 1 <= int(m.group(2)) <= 12:
            return (int(m.group(2)), int(m.group(1)))

    return (None, None)


# Códigos DIVIPOLA (DANE) de departamento: los 2 primeros dígitos del código
# municipal de 5 dígitos que viene en el nombre del archivo reportado
# (NIT-DIVIPOLA-CODUSP-...). Permiten ubicar la planta que reporta a nivel de
# departamento (y por tanto clasificar Región 1/2) aunque no exista la hoja
# opcional DIVIPOLA de municipios en el archivo de configuración.
DIVIPOLA_DEPARTAMENTOS = {
    '05': 'ANTIOQUIA',
    '08': 'ATLANTICO',
    '11': 'BOGOTA D.C.',
    '13': 'BOLIVAR',
    '15': 'BOYACA',
    '17': 'CALDAS',
    '18': 'CAQUETA',
    '19': 'CAUCA',
    '20': 'CESAR',
    '23': 'CORDOBA',
    '25': 'CUNDINAMARCA',
    '27': 'CHOCO',
    '41': 'HUILA',
    '44': 'LA GUAJIRA',
    '47': 'MAGDALENA',
    '50': 'META',
    '52': 'NARIÑO',
    '54': 'NORTE DE SANTANDER',
    '63': 'QUINDIO',
    '66': 'RISARALDA',
    '68': 'SANTANDER',
    '70': 'SUCRE',
    '73': 'TOLIMA',
    '76': 'VALLE DEL CAUCA',
    '81': 'ARAUCA',
    '85': 'CASANARE',
    '86': 'PUTUMAYO',
    '88': 'SAN ANDRES Y PROVIDENCIA',
    '91': 'AMAZONAS',
    '94': 'GUAINIA',
    '95': 'GUAVIARE',
    '97': 'VAUPES',
    '99': 'VICHADA',
}

# Variantes conocidas de conceptos de pago escritos de forma distinta.
# Clave: subcadena a buscar (sin tildes, mayúsculas).
# Valor: texto canónico que reemplaza la clave dentro del concepto.
_VARIANTES_CONCEPTO: dict[str, str] = {
    # Abreviaciones PPN
    'PPN':                  'PRECIO PROMEDIO NACIONAL',
    'PRECIO NACIONAL':      'PRECIO PROMEDIO NACIONAL',
    'P.P.N':                'PRECIO PROMEDIO NACIONAL',
    # Proteína + Grasa
    'PROT+GRASA':           'PROTEINA GRASA',
    'PROTEINA+GRASA':       'PROTEINA GRASA',
    'PROT Y GRASA':         'PROTEINA GRASA',
    'PROTEINA Y GRASA':     'PROTEINA GRASA',
    # Sólidos Totales
    'SOL TOTALES':          'SOLIDOS TOTALES',
    'SOLIDO TOTAL':         'SOLIDOS TOTALES',
    'SOLIDOSTOTALES':       'SOLIDOS TOTALES',
    'SOL. TOTALES':         'SOLIDOS TOTALES',
}

def _normalizar_concepto(texto: str) -> str:
    """Quita tildes, pone en mayúsculas y aplica variantes conocidas."""
    sin_tildes = unicodedata.normalize('NFD', texto).encode('ascii', 'ignore').decode('ascii')
    normalizado = _normalizar_texto_basico(sin_tildes.replace('_', ' '))
    for variante, canonico in _VARIANTES_CONCEPTO.items():
        if variante in normalizado:
            normalizado = normalizado.replace(variante, canonico)
    return normalizado


def _es_ppn(texto) -> bool:
    """True si el concepto de pago es Precio Promedio Nacional (incluye variantes PPN, P.P.N…)."""
    if texto is None:
        return False
    return 'PRECIO PROMEDIO NACIONAL' in _normalizar_concepto(str(texto))


# En filas PPN no se validan composición, UFC ni transporte; si la fila trae
# resultados de laboratorio se reporta con este texto.
ALERTA_PPN_CON_LABORATORIO = 'TIENE RESULTADOS DE LABORATORIO PERO PAGO POR PRECIO PROMEDIO NACIONAL'
NO_APLICA_PPN = 'NO APLICA (PPN)'

# Columnas de salida para CONSOLIDADO_CRUCE y RESULTADO_CRUCE (orden definitivo).
# Solo estas columnas aparecen en los archivos Excel de salida; cualquier columna
# extra es descartada automáticamente.
COLUMNAS_SALIDA = [
    'CLAVE_MERGE',
    'Identificacion Liquidacion',
    'periodo-archivo',
    'PERIODO REPORTE (Año)',
    'PERIODO REPORTE (mes)',
    'CORECCION TIPO DE PROVEEDOR',
    'CÓDIGO DE PREDIO NormalizarIdentificador',
    'DEPARTAMENTO_predio_norm NormalizarIdentificador',
    'MUNICIPIO_predio_norm NormalizarIdentificador',
    'DESTINO CENTRO DE ACOPIO',
    'VEHICULO UTILIZADO HASTA EL CENTRO DE ACOPIO',
    'RANGO EN (KM) HASTA EL CENTRO DE ACOPIO',
    'DESTINO PLANTA PROCESADORA',
    'VEHICULO UTILIZADO HASTA LA PLANTA PROCESADORA',
    'RANGO EN (KM) HASTA LA PLANTA PROCESADORA',
    'Suma de Vol. Recibido DE LECHE CRUDA (Lts)',
    'COMPROBANTE DE PAGO',
    'NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA',
    'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA',
    'DEPARTAMENTO DEL PREDIO',
    'MUNICIPIO DEL PREDIO',
    'VEREDA DEL PREDIO',
    'CÓDIGO DE PREDIO',
    'TIPO DE PROVEEDOR',
    'PERIODO LIQUIDADO',
    'FECHA DE LIQUIDACIÓN',
    'PROMEDIO MÓVIL % PROTEÍNA',
    'PROMEDIO MÓVIL % GRASA',
    'PROMEDIO MÓVIL % SOLIDOS TOTALES',
    'PROMEDIO MÓVIL % UFC/ML X 1000',
    'PROMEDIO MÓVIL % RCS/ML X 1000',
    'CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)',
    'CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)',
    'HATO CERTIFICADO EN BPG ($/LT)',
    'CERTIFICACIÓN NTC 6550 (SI/NO)',
    'CONCEPTO DE PAGO',
    'BONIFICACIÓN POR FRIO ($/LT)',
    'BONIFICACIONES HIGIÉNICAS ($/LT)',
    'BONIFICACIONES VOLUNTARIAS ($/LT)',
    'DESCUENTO POR TRANSPORTE ($/LT)',
    'PRECIO PAGADO CALIDAD COMPOSICIONAL POR LITRO DE LECHE CRUDA ($/LT)',
    'PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)',
    'NÚMERO TOTAL DE LITROS COMPRADOS',
    'CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993',
    'TOTAL A PAGAR ($)',
    'CIERRE DE REPORTES',
    'PERIODO REPORTE',
    'Extracted_NIT',
    'Extracted_divipola',
    'Extracted_usp_codigo',
    'Extracted_fecha_inicio',
    'Extracted_fecha_final',
    'Source.Name',
    'Source.Name.1',
    'TIPO DE PROVEEDOR FINAL',
    'Fecha Inicio Periodo Validada',
    'Fecha Fin Periodo Validada',
    'diferencia_vol',
    'Vol_Comparado',
    'Depto_Igual',
    'Muni_Igual',
    'DEPARTAMENTO_USADO',
    'MUNICIPIO_USADO',
    'REGION_CALCULADA',
    'UBICACION_ORIGEN',
    'ANIO_TARIFARIO',
    'CONFIG_TARIFARIA_USADA',
    'VOLUMEN_FINAL',
    'TIPO VEHICULO normalizado adoptado',
    'DISTANCIA_TOTAL_KM',
    'TARIFA TRANSPORTE CALCULADO',
    'diferencia descuento transporte',
    'diagnostico transporte',
    'BONIFICACION_UFC_NORMA',
    'COMPARACION_BONIF_UFC',
    'diferencia bonif higienica',
    'PRECIO PROMEDIO NACIONAL',
    'concepto proteina multiplicacion',
    'precio_gramo_proteína_región',
    'concepto grasa multiplicacion',
    'precio_gramo_grasa_región',
    'solidos totales multiplicacion',
    'precio_gramo_sólidos_región',
    'PRECIO_CONCEPTO_CALCULADO',
    'comparacion precios concepto',
    '% solidos implicito liquidacion',
    'diferencia % solidos implicito',
    'diagnostico region composicional',
    'alerta datos calidad',
    'precio resolucion 017 calculado',
    'diferencias precios resolucion 017',
    'precio regulado calculado',
    'precio regulado crudo',
    'diferencia precio regulado',
    'diagnostico liquidacion',
]

# Mapeo de nombres internos → nombres de encabezado en los Excel de salida.
RENAME_MAP = {
    'CLAVE_MERGE':                                                          '(A)CLAVE_MERGE',
    'Identificacion Liquidacion':                                           '(LA) Identificacion Laboratorio',
    'periodo-archivo':                                                      '(A)periodo-archivo',
    'PERIODO REPORTE (Año)':                                                '(A)PERIODO REPORTE (Año)',
    'PERIODO REPORTE (mes)':                                                '(A)PERIODO REPORTE (mes)',
    'CORECCION TIPO DE PROVEEDOR':                                          '(A)CORECCION TIPO DE PROVEEDOR',
    'CÓDIGO DE PREDIO NormalizarIdentificador':                             '(A)CÓDIGO DE PREDIO NormalizarIdentificador',
    'DEPARTAMENTO_predio_norm NormalizarIdentificador':                     '(A)DEPARTAMENTO_predio_norm NormalizarIdentificador',
    'MUNICIPIO_predio_norm NormalizarIdentificador':                        '(A)MUNICIPIO_predio_norm NormalizarIdentificador',
    'DESTINO CENTRO DE ACOPIO':                                             '(A)DESTINO CENTRO DE ACOPIO',
    'VEHICULO UTILIZADO HASTA EL CENTRO DE ACOPIO':                        '(A)VEHICULO UTILIZADO HASTA EL CENTRO DE ACOPIO',
    'RANGO EN (KM) HASTA EL CENTRO DE ACOPIO':                             '(A)RANGO EN (KM) HASTA EL CENTRO DE ACOPIO',
    'DESTINO PLANTA PROCESADORA':                                           '(A)DESTINO PLANTA PROCESADORA',
    'VEHICULO UTILIZADO HASTA LA PLANTA PROCESADORA':                       '(A)VEHICULO UTILIZADO HASTA LA PLANTA PROCESADORA',
    'RANGO EN (KM) HASTA LA PLANTA PROCESADORA':                           '(A)RANGO EN (KM) HASTA LA PLANTA PROCESADORA',
    'Suma de Vol. Recibido DE LECHE CRUDA (Lts)':                          '(A)Suma de Vol. Recibido DE LECHE CRUDA (Lts)',
    'COMPROBANTE DE PAGO':                                                  '(L)COMPROBANTE DE PAGO',
    'NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA':                    '(L)NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA',
    'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA':                           '(L)NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA',
    'DEPARTAMENTO DEL PREDIO':                                              '(L)DEPARTAMENTO DEL PREDIO',
    'MUNICIPIO DEL PREDIO':                                                 '(L)MUNICIPIO DEL PREDIO',
    'VEREDA DEL PREDIO':                                                    '(L)VEREDA DEL PREDIO',
    'CÓDIGO DE PREDIO':                                                     '(L)CÓDIGO DE PREDIO',
    'TIPO DE PROVEEDOR':                                                    '(L)TIPO DE PROVEEDOR',
    'PERIODO LIQUIDADO':                                                    '(L)PERIODO LIQUIDADO',
    'FECHA DE LIQUIDACIÓN':                                                 '(L)FECHA DE LIQUIDACIÓN',
    'PROMEDIO MÓVIL % PROTEÍNA':                                            '(L)PROMEDIO MÓVIL % PROTEÍNA',
    'PROMEDIO MÓVIL % GRASA':                                               '(L)PROMEDIO MÓVIL % GRASA',
    'PROMEDIO MÓVIL % SOLIDOS TOTALES':                                     '(L)PROMEDIO MÓVIL % SOLIDOS TOTALES',
    'PROMEDIO MÓVIL % UFC/ML X 1000':                                       '(L)PROMEDIO MÓVIL % UFC/ML X 1000',
    'PROMEDIO MÓVIL % RCS/ML X 1000':                                       '(L)PROMEDIO MÓVIL % RCS/ML X 1000',
    'CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)':                     '(L)CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)',
    'CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)':                       '(L)CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)',
    'HATO CERTIFICADO EN BPG ($/LT)':                                      '(L)HATO CERTIFICADO EN BPG ($/LT)',
    'CERTIFICACIÓN NTC 6550 (SI/NO)':                                      '(L)CERTIFICACIÓN NTC 6550 (SI/NO)',
    'CONCEPTO DE PAGO':                                                     '(L)CONCEPTO DE PAGO',
    'BONIFICACIÓN POR FRIO ($/LT)':                                        '(L)BONIFICACIÓN POR FRIO ($/LT)',
    'BONIFICACIONES HIGIÉNICAS ($/LT)':                                    '(L)BONIFICACIONES HIGIÉNICAS ($/LT)',
    'BONIFICACIONES VOLUNTARIAS ($/LT)':                                   '(L)BONIFICACIONES VOLUNTARIAS ($/LT)',
    'DESCUENTO POR TRANSPORTE ($/LT)':                                     '(L)DESCUENTO POR TRANSPORTE ($/LT)',
    'PRECIO PAGADO CALIDAD COMPOSICIONAL POR LITRO DE LECHE CRUDA ($/LT)': '(L)PRECIO PAGADO CALIDAD COMPOSICIONAL POR LITRO DE LECHE CRUDA ($/LT)',
    'PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)':       '(L)PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)',
    'NÚMERO TOTAL DE LITROS COMPRADOS':                                     '(L)NÚMERO TOTAL DE LITROS COMPRADOS',
    'CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993':           '(L)CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993',
    'TOTAL A PAGAR ($)':                                                    '(L)TOTAL A PAGAR ($)',
    'CIERRE DE REPORTES':                                                   '(L)CIERRE DE REPORTES',
    'PERIODO REPORTE':                                                      '(L)PERIODO REPORTE',
    'Extracted_NIT':                                                        '(C)Extracted_NIT',
    'Extracted_divipola':                                                   '(C)Extracted_divipola',
    'Extracted_usp_codigo':                                                 '(C)Extracted_usp_codigo',
    'Extracted_fecha_inicio':                                               '(C)Extracted_fecha_inicio',
    'Extracted_fecha_final':                                                '(C)Extracted_fecha_final',
    'Source.Name':                                                          '(C)Source.Name',
    'Source.Name.1':                                                        '(A)Source.Name',
    'TIPO DE PROVEEDOR FINAL':                                              '(C)TIPO DE PROVEEDOR FINAL',
    'Fecha Inicio Periodo Validada':                                        '(C)Fecha Inicio Periodo Validada',
    'Fecha Fin Periodo Validada':                                           '(C)Fecha Fin Periodo Validada',
    'diferencia_vol':                                                       '(C)diferencia_vol',
    'Vol_Comparado':                                                        '(C)Vol_Comparado',
    'Depto_Igual':                                                          '(C)Depto_Igual',
    'Muni_Igual':                                                           '(C)Muni_Igual',
    'DEPARTAMENTO_USADO':                                                   '(C)DEPARTAMENTO_USADO',
    'MUNICIPIO_USADO':                                                      '(C)MUNICIPIO_USADO',
    'REGION_CALCULADA':                                                     '(C)REGION_CALCULADA',
    'UBICACION_ORIGEN':                                                     '(C)UBICACION_ORIGEN',
    'ANIO_TARIFARIO':                                                       '(C)ANIO_TARIFARIO',
    'CONFIG_TARIFARIA_USADA':                                               '(C)CONFIG_TARIFARIA_USADA',
    'VOLUMEN_FINAL':                                                        '(C)VOLUMEN_FINAL',
    'TIPO VEHICULO normalizado adoptado':                                   '(C)TIPO VEHICULO normalizado adoptado',
    'DISTANCIA_TOTAL_KM':                                                   '(C)DISTANCIA_TOTAL_KM',
    'TARIFA TRANSPORTE CALCULADO':                                          '(C)TARIFA TRANSPORTE CALCULADO',
    'diferencia descuento transporte':                                      '(C)diferencia descuento transporte',
    'diagnostico transporte':                                               '(C)diagnostico transporte',
    'BONIFICACION_UFC_NORMA':                                               '(C)BONIFICACION_UFC_NORMA',
    'COMPARACION_BONIF_UFC':                                                '(C)COMPARACION_BONIF_UFC',
    'diferencia bonif higienica':                                           '(C)diferencia bonif higienica',
    'PRECIO PROMEDIO NACIONAL':                                             '(C)PRECIO PROMEDIO NACIONAL',
    'concepto proteina multiplicacion':                                     '(C)concepto proteina multiplicacion',
    'precio_gramo_proteína_región':                                         '(C)precio_gramo_proteína_región',
    'concepto grasa multiplicacion':                                        '(C)concepto grasa multiplicacion',
    'precio_gramo_grasa_región':                                            '(C)precio_gramo_grasa_región',
    'solidos totales multiplicacion':                                       '(C)solidos totales multiplicacion',
    'precio_gramo_sólidos_región':                                          '(C)precio_gramo_sólidos_región',
    'PRECIO_CONCEPTO_CALCULADO':                                            '(C)PRECIO_CONCEPTO_CALCULADO',
    'comparacion precios concepto':                                         '(C)comparacion precios concepto',
    '% solidos implicito liquidacion':                                      '(C)% solidos implicito liquidacion',
    'diferencia % solidos implicito':                                       '(C)diferencia % solidos implicito',
    'diagnostico region composicional':                                     '(C)diagnostico region composicional',
    'alerta datos calidad':                                                 '(C)alerta datos calidad',
    'precio resolucion 017 calculado':                                      '(C)precio resolucion 017 calculado',
    'diferencias precios resolucion 017':                                   '(C)diferencias precios resolucion 017',
    'precio regulado calculado':                                            '(C) precio regulado calculado',
    'precio regulado crudo':                                                '(C) precio regulado crudo',
    'diferencia precio regulado':                                           '(C) diferencia precio regulado',
    'diagnostico liquidacion':                                              '(C)diagnostico liquidacion',
}

def _aplicar_columnas_salida(df: 'pd.DataFrame') -> 'pd.DataFrame':
    """Filtra, ordena y renombra el DataFrame según COLUMNAS_SALIDA y RENAME_MAP."""
    orden = [c for c in COLUMNAS_SALIDA if c in df.columns]
    df = df[orden]
    return df.rename(columns={c: RENAME_MAP[c] for c in orden if c in RENAME_MAP})

# Mapeo de nombres de columnas según especificación
COLUMNAS = {
    # Departamentos
    'DEPT_ACOPIO': 'DEPARTAMENTO_predio_norm NormalizarIdentificador',
    'DEPT_LIQUIDACION': 'DEPTO_FINAL',

    # Municipios
    'MUNI_ACOPIO': 'MUNICIPIO_predio_norm NormalizarIdentificador',
    'MUNI_LIQUIDACION': 'MUNI_FINAL',

    # Volúmenes
    'VOL_ACOPIO': 'Suma de Vol. Recibido DE LECHE CRUDA (Lts)',
    'VOL_LIQUIDACION': 'NÚMERO TOTAL DE LITROS COMPRADOS',

    # Destinos
    'DESTINO_ACOPIO': 'DESTINO CENTRO DE ACOPIO',
    'DESTINO_PLANTA': 'DESTINO PLANTA PROCESADORA',

    # Vehículos
    'VEHICULO_ACOPIO': 'VEHICULO UTILIZADO HASTA EL CENTRO DE ACOPIO',
    'VEHICULO_PLANTA': 'VEHICULO UTILIZADO HASTA LA PLANTA PROCESADORA',

    # Rangos KM
    'RANGO_KM_ACOPIO': 'RANGO EN (KM) HASTA EL CENTRO DE ACOPIO',
    'RANGO_KM_PLANTA': 'RANGO EN (KM) HASTA LA PLANTA PROCESADORA',

    # Calidad
    'PROTEINA': 'PROMEDIO MÓVIL % PROTEÍNA',
    'GRASA': 'PROMEDIO MÓVIL % GRASA',
    'SOLIDOS': 'PROMEDIO MÓVIL % SOLIDOS TOTALES',
    'UFC': 'PROMEDIO MÓVIL % UFC/ML X 1000',
    'RCS': 'PROMEDIO MÓVIL % RCS/ML X 1000',

    # Bonificaciones y Descuentos
    'BONIF_VOLUNTARIA': 'BONIFICACIONES VOLUNTARIAS ($/LT)',
    'DESCUENTO_TRANSPORTE': 'DESCUENTO POR TRANSPORTE ($/LT)',
    'BONIF_HIGIENICA': 'BONIFICACIONES HIGIÉNICAS ($/LT)',
    'BONIF_FRIO': 'BONIFICACIÓN POR FRIO ($/LT)',

    # Certificaciones
    'CERT_TUBERCULOSIS': 'CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)',
    'CERT_BRUCELOSIS': 'CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)',
    'CERT_BPG': 'HATO CERTIFICADO EN BPG ($/LT)',

    # Concepto y Precio
    'CONCEPTO_PAGO': 'CONCEPTO DE PAGO',
    'PRECIO_PAGADO_CALIDAD': 'PRECIO PAGADO CALIDAD COMPOSICIONAL POR LITRO DE LECHE CRUDA ($/LT)',
    'PRECIO_RESOLUCION_017': 'PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)',

    # Códigos de predio
    'CODIGO_PREDIO_ACOPIO': 'CÓDIGO DE PREDIO NormalizarIdentificador',
    'CODIGO_PREDIO_LIQUIDACION': 'CÓDIGO DE PREDIO',

    # Claves de merge
    'IDENTIFICADOR_ACOPIO': 'IDENTIFICADOR LIQUIDACIÓN',
    'IDENTIFICADOR_LIQUIDACION': 'Identificacion Acopio',

    # Fecha
    'FECHA_INICIO': 'Extracted_fecha_inicio',
}


# ============================================================================
# CARGA DE CONFIGURACIÓN
# ============================================================================
class ConfiguracionCruce:
    """Maneja la carga y acceso al archivo de configuración"""

    def __init__(self, ruta_config: str = None):
        """
        Carga el archivo de configuración con las 5 hojas requeridas

        Args:
            ruta_config: Ruta al archivo regionesYYYY.xlsx. Si es None, busca en config/regiones2026.xlsx
        """
        if ruta_config is None:
            # Buscar en la carpeta config/ relativa al script
            script_dir = Path(__file__).parent
            ruta_config = script_dir / 'config' / 'regiones2026.xlsx'

        self.ruta_config = Path(ruta_config)

        if not self.ruta_config.exists():
            raise FileNotFoundError(
                f"❌ No se encuentra el archivo de configuración:\n{self.ruta_config}\n\n"
                f"Asegúrese de que existe la carpeta 'config/' con el archivo '{self.ruta_config.name}'"
            )

        print(f"📂 Cargando configuración desde: {self.ruta_config}")
        self._cargar_configuracion()

    def _cargar_configuracion(self):
        """Carga las 5 hojas del archivo de configuración"""
        try:
            # Cargar con pandas primero para validar
            excel_file = pd.ExcelFile(self.ruta_config)
            hojas_requeridas = [
                'DEPARTAMENTOS_REGIONES',
                'PRECIOS_GRAMO',
                'TABLA_TRANSPORTE',
                'TABLA_HIGIENICA',
                'PRECIO PROMEDIO NACIONAL'
            ]

            hojas_faltantes = [h for h in hojas_requeridas if h not in excel_file.sheet_names]
            if hojas_faltantes:
                raise ValueError(
                    f"❌ El archivo de configuración no tiene las hojas requeridas.\n"
                    f"Hojas faltantes: {', '.join(hojas_faltantes)}"
                )

            # Cargar cada hoja con Polars para mejor performance
            print("   ✓ Cargando DEPARTAMENTOS_REGIONES...")
            self.departamentos_regiones = pl.read_excel(
                self.ruta_config,
                sheet_name='DEPARTAMENTOS_REGIONES'
            )

            print("   ✓ Cargando PRECIOS_GRAMO...")
            self.precios_gramo = pl.read_excel(
                self.ruta_config,
                sheet_name='PRECIOS_GRAMO'
            )

            print("   ✓ Cargando TABLA_TRANSPORTE...")
            self.tabla_transporte = pl.read_excel(
                self.ruta_config,
                sheet_name='TABLA_TRANSPORTE'
            )

            print("   ✓ Cargando TABLA_HIGIENICA...")
            self.tabla_higienica = pl.read_excel(
                self.ruta_config,
                sheet_name='TABLA_HIGIENICA'
            )

            print("   ✓ Cargando PRECIO PROMEDIO NACIONAL...")
            self.precio_promedio_nacional = pl.read_excel(
                self.ruta_config,
                sheet_name='PRECIO PROMEDIO NACIONAL'
            )

            print("   ✓ Configuración cargada exitosamente")

            # Cargar archivo de normalización de tipo de camión
            self._cargar_normalizacion_camion()

            # Cargar hoja opcional DIVIPOLA (código → depto/municipio de la planta)
            self._cargar_divipola()

        except Exception as e:
            raise Exception(f"❌ Error al cargar configuración: {str(e)}")

    def obtener_region(self, departamento: str) -> str:
        """
        Obtiene la región para un departamento dado

        Args:
            departamento: Nombre del departamento

        Returns:
            "Region 1", "Region 2" o "SIN CLASIFICAR"
        """
        if not departamento or pd.isna(departamento):
            return "SIN CLASIFICAR"

        # Normalizar departamento (uppercase, strip, espacios compactados, sin tildes)
        # para que "CORDOBA" coincida con "CÓRDOBA" sin importar cómo se escribió.
        dept_normalizado = _normalizar_texto_basico(_quitar_tildes(departamento))

        # Cache: el mismo departamento se consulta miles de veces por corrida
        if not hasattr(self, '_cache_regiones'):
            self._cache_regiones = {}
        if dept_normalizado in self._cache_regiones:
            return self._cache_regiones[dept_normalizado]

        # Detectar el nombre de la columna de departamento
        columnas_disponibles = self.departamentos_regiones.columns
        columna_dept = None

        for col in columnas_disponibles:
            if col.upper() in ['DEPARTAMENTO', 'DEPARTAMENTOS']:
                columna_dept = col
                break

        if not columna_dept:
            raise ValueError(
                f"❌ No se encuentra la columna de departamento en DEPARTAMENTOS_REGIONES.\n"
                f"Columnas disponibles: {', '.join(columnas_disponibles)}"
            )

        # Detectar el nombre de la columna de región
        columna_region = None
        for col in columnas_disponibles:
            if col.upper() in ['REGION', 'REGIONES']:
                columna_region = col
                break

        if not columna_region:
            raise ValueError(
                f"❌ No se encuentra la columna de región en DEPARTAMENTOS_REGIONES.\n"
                f"Columnas disponibles: {', '.join(columnas_disponibles)}"
            )

        # Buscar en la tabla comparando también sin tildes (la tabla es pequeña,
        # por lo que iterar en Python no afecta el rendimiento)
        resultado = "SIN CLASIFICAR"
        for fila in self.departamentos_regiones.iter_rows(named=True):
            nombre_tabla = fila[columna_dept]
            if nombre_tabla is None:
                continue
            if _normalizar_texto_basico(_quitar_tildes(nombre_tabla)) == dept_normalizado:
                region = fila[columna_region]
                if region in [1, 2]:
                    resultado = f"Region {region}"
                break

        self._cache_regiones[dept_normalizado] = resultado
        return resultado

    def obtener_precio_gramo(self, concepto: str, region: str) -> float:
        """
        Obtiene el precio por gramo según concepto y región

        Args:
            concepto: "Proteína", "Grasa", "Sólidos Totales" o "Precio Promedio Nacional"
            region: "Region 1" o "Region 2"

        Returns:
            Precio por gramo o None si no se encuentra
        """
        if region == "SIN CLASIFICAR":
            return None

        # Normalizar concepto
        concepto_normalizado = str(concepto).strip().upper()

        # Detectar columna de concepto
        columnas_disponibles = self.precios_gramo.columns
        columna_concepto = None

        for col in columnas_disponibles:
            if col.upper() in ['CONCEPTO', 'CONCEPTOS']:
                columna_concepto = col
                break

        if not columna_concepto:
            raise ValueError(
                f"❌ No se encuentra la columna de concepto en PRECIOS_GRAMO.\n"
                f"Columnas disponibles: {', '.join(columnas_disponibles)}"
            )

        # Detectar columna de precio según región
        columna_precio = None
        for col in columnas_disponibles:
            col_upper = col.upper().replace(' ', '')
            col_original_upper = col.upper()

            if region == "Region 1":
                if any([
                    'PRECIO_R1' in col_upper,
                    'PRECIOR1' in col_upper,
                    col_upper == 'R1',
                    col_original_upper == 'REGION 1',
                    col_original_upper == 'REGION1'
                ]):
                    columna_precio = col
                    break
            elif region == "Region 2":
                if any([
                    'PRECIO_R2' in col_upper,
                    'PRECIOR2' in col_upper,
                    col_upper == 'R2',
                    col_original_upper == 'REGION 2',
                    col_original_upper == 'REGION2'
                ]):
                    columna_precio = col
                    break

        if not columna_precio:
            raise ValueError(
                f"❌ No se encuentra la columna de precio para {region} en PRECIOS_GRAMO.\n"
                f"Columnas disponibles: {', '.join(columnas_disponibles)}"
            )

        # Buscar en la tabla
        resultado = self.precios_gramo.filter(
            pl.col(columna_concepto).str.to_uppercase().str.strip_chars() == concepto_normalizado
        )

        if resultado.height > 0:
            return resultado.row(0, named=True)[columna_precio]

        return None

    def buscar_tarifa_transporte(self, distancia: float, tipo_vehiculo: str, region: str) -> float:
        """
        Busca la tarifa de transporte según distancia, vehículo y región
        """
        if region == "SIN CLASIFICAR" or not tipo_vehiculo or pd.isna(tipo_vehiculo):
            return None

        vehiculo_normalizado = str(tipo_vehiculo).strip().upper()
        columnas_disponibles = self.tabla_transporte.columns

        # Buscar columnas dinámicamente
        columna_rango_min = None
        for col in columnas_disponibles:
            if col.upper() in ['RANGO_MIN', 'RANGOMIN', 'RANGO MIN', 'MIN']:
                columna_rango_min = col
                break

        columna_rango_max = None
        for col in columnas_disponibles:
            if col.upper() in ['RANGO_MAX', 'RANGOMAX', 'RANGO MAX', 'MAX']:
                columna_rango_max = col
                break

        columna_vehiculo = None
        for col in columnas_disponibles:
            col_upper = col.upper()
            if any(x in col_upper for x in ['TIPO_VEHICULO', 'TIPOVEHICULO', 'VEHICULO', 'TIPO VEHICULO']):
                columna_vehiculo = col
                break

        columna_tarifa = None
        for col in columnas_disponibles:
            col_upper = col.upper().replace(' ', '')
            col_original_upper = col.upper()

            if region == "Region 1":
                if any([
                    'TARIFA_R1' in col_upper,
                    'TARIFAR1' in col_upper,
                    col_original_upper == 'TARIFA R1',
                    col_original_upper == 'R1'
                ]):
                    columna_tarifa = col
                    break
            elif region == "Region 2":
                if any([
                    'TARIFA_R2' in col_upper,
                    'TARIFAR2' in col_upper,
                    col_original_upper == 'TARIFA R2',
                    col_original_upper == 'R2'
                ]):
                    columna_tarifa = col
                    break

        if not all([columna_rango_min, columna_rango_max, columna_vehiculo, columna_tarifa]):
            return None

        try:
            resultado = self.tabla_transporte.filter(
                (pl.col(columna_rango_min) <= distancia) &
                (pl.col(columna_rango_max) >= distancia) &
                (pl.col(columna_vehiculo).str.to_uppercase().str.strip_chars() == vehiculo_normalizado)
            )

            if resultado.height > 0:
                return resultado.row(0, named=True)[columna_tarifa]
        except:
            return None

        return None

    def buscar_bonificacion_higienica(self, ufc: float, region: str) -> Tuple[float, float]:
        """
        Busca las bonificaciones higiénicas según UFC y región

        Args:
            ufc: Valor de UFC/ML
            region: "Region 1" o "Region 2"

        Returns:
            Tupla (bonificacion_ufc, bonificacion_frio)
        """
        if ufc is None or pd.isna(ufc):
            return (None, None)

        if region == "SIN CLASIFICAR":
            return (None, None)

        # Extraer número de región (1 o 2)
        try:
            region_num = int(region.split()[-1])  # "Region 1" -> 1
        except:
            return (None, None)

        columnas_disponibles = self.tabla_higienica.columns

        columna_rango_min = None
        for col in columnas_disponibles:
            if col.upper() in ['RANGO_MIN', 'RANGOMIN', 'RANGO MIN', 'MIN']:
                columna_rango_min = col
                break

        columna_rango_max = None
        for col in columnas_disponibles:
            if col.upper() in ['RANGO_MAX', 'RANGOMAX', 'RANGO MAX', 'MAX']:
                columna_rango_max = col
                break

        columna_bonif_ufc = None
        for col in columnas_disponibles:
            col_upper = col.upper().replace(' ', '')
            if any(x in col_upper for x in ['BONIFICACION_UFC', 'BONIFICACIONUFC', 'UFC']):
                columna_bonif_ufc = col
                break

        columna_bonif_frio = None
        for col in columnas_disponibles:
            col_upper = col.upper().replace(' ', '')
            if any(x in col_upper for x in ['BONIFICACION_FRIO', 'BONIFICACIONFRIO', 'FRIO']):
                columna_bonif_frio = col
                break

        columna_region = None
        for col in columnas_disponibles:
            if col.upper() in ['REGION', 'REGIONES']:
                columna_region = col
                break

        if not all([columna_rango_min, columna_rango_max, columna_bonif_ufc, columna_bonif_frio, columna_region]):
            return (None, None)

        try:
            resultado = self.tabla_higienica.filter(
                (pl.col(columna_rango_min) <= ufc) &
                (pl.col(columna_rango_max) >= ufc) &
                (pl.col(columna_region) == region_num)
            )

            if resultado.height > 0:
                fila = resultado.row(0, named=True)
                return (fila[columna_bonif_ufc], fila[columna_bonif_frio])
        except:
            return (None, None)

        return (None, None)

    def obtener_precio_promedio_nacional(self, periodo_reporte) -> float:
        """
        Obtiene el Precio Promedio Nacional según el período de reporte.
        Acepta texto como "febrero 2026", "mayo 2024", etc.
        Compara mes y año con la columna "Mes a Liquidar" de la tabla PPN.

        Args:
            periodo_reporte: Texto en formato "mes año" (ej: 'febrero 2026')

        Returns:
            Precio Promedio Nacional o None si no se encuentra
        """
        if not periodo_reporte or pd.isna(periodo_reporte):
            return None

        # Parsear "mes año" desde texto en español
        try:
            partes = str(periodo_reporte).strip().lower().split()
            mes_buscar  = MESES_ES.get(partes[0])
            anio_buscar = int(partes[1])
            if not mes_buscar:
                return None
        except (IndexError, ValueError):
            return None

        columnas_disponibles = self.precio_promedio_nacional.columns

        # Buscar columna de precio ($ P.P.N.)
        columna_precio = None
        for col in columnas_disponibles:
            col_clean = col.strip().upper()
            if any(x in col_clean for x in ['P.P.N', 'PPN', 'PRECIO PROMEDIO NACIONAL']):
                columna_precio = col
                break

        # Buscar columna de mes
        columna_mes = None
        for col in columnas_disponibles:
            col_clean = col.strip().upper()
            if any(x in col_clean for x in ['MES A LIQUIDAR', 'MES', 'FECHA']):
                columna_mes = col
                break

        if not columna_precio or not columna_mes:
            return None

        # Buscar coincidencia por mes y año
        try:
            # Convertir la columna de mes a pandas para trabajar con fechas
            df_ppn = self.precio_promedio_nacional.to_pandas()

            # Asegurar que la columna de mes sea datetime
            df_ppn[columna_mes] = pd.to_datetime(df_ppn[columna_mes], errors='coerce')

            # Filtrar por mes y año
            mask = (df_ppn[columna_mes].dt.month == mes_buscar) & \
                   (df_ppn[columna_mes].dt.year == anio_buscar)

            resultado = df_ppn[mask]

            if len(resultado) > 0:
                precio = resultado[columna_precio].iloc[0]
                # Limpiar el precio si viene como string con $
                if isinstance(precio, str):
                    precio = precio.replace('$', '').replace(',', '').strip()
                    precio = float(precio)
                return precio

        except Exception as e:
            print(f"   ⚠ Error al buscar precio promedio nacional: {str(e)}")
            return None

        return None

    def _cargar_normalizacion_camion(self):
        """Carga el archivo de normalización de tipo de camión"""
        try:
            script_dir = Path(__file__).parent
            ruta_normalizacion = script_dir / 'config' / 'normalizacion_tipo_camion_acopio.xlsx'

            if not ruta_normalizacion.exists():
                print(f"   ⚠ Advertencia: No se encuentra el archivo de normalización de camiones:\n   {ruta_normalizacion}")
                print("   Se usará 'NO NORMALIZADO' para todos los vehículos")
                self.normalizacion_camion = None
                return

            print("   ✓ Cargando normalización de tipo de camión...")
            df_norm = pd.read_excel(ruta_normalizacion)

            # Verificar que tenga las columnas requeridas
            if 'Nombre Original' not in df_norm.columns or 'Cabecero Normalizado' not in df_norm.columns:
                raise ValueError(
                    f"❌ El archivo de normalización debe tener las columnas:\n"
                    f"   'Nombre Original' y 'Cabecero Normalizado'"
                )

            # Crear diccionario de normalización (case-insensitive)
            # Clave: nombre original en mayúsculas, Valor: nombre normalizado
            self.normalizacion_camion = {}
            # Lista de valores especiales que deben convertirse a N/A
            valores_na = ['N.A', 'N.A.', 'NO APLICA', 'NO_APLICA', '(EN BLANCO)', '0']

            for _, row in df_norm.iterrows():
                nombre_original = row['Nombre Original']
                nombre_normalizado = row['Cabecero Normalizado']

                # Si el nombre original no es nulo, agregarlo al diccionario
                if pd.notna(nombre_original):
                    # Usar mayúsculas para la búsqueda case-insensitive
                    key = str(nombre_original).strip().upper()

                    # Si es un valor especial que debe ser N/A
                    if key in [v.upper() for v in valores_na]:
                        self.normalizacion_camion[key] = 'N/A'
                    # Si el nombre normalizado no es NaN, usar ese valor
                    elif pd.notna(nombre_normalizado):
                        self.normalizacion_camion[key] = str(nombre_normalizado).strip()

            print(f"   ✓ Cargadas {len(self.normalizacion_camion)} reglas de normalización de vehículos")

        except Exception as e:
            print(f"   ⚠ Advertencia al cargar normalización de camiones: {str(e)}")
            print("   Se usará 'NO NORMALIZADO' para todos los vehículos")
            self.normalizacion_camion = None

    def normalizar_vehiculo(self, vehiculo: str) -> str:
        """
        Normaliza el nombre de un vehículo según la tabla de normalización

        Args:
            vehiculo: Nombre del vehículo a normalizar

        Returns:
            Nombre normalizado o "NO NORMALIZADO" si no se encuentra
        """
        # Si no hay tabla de normalización cargada
        if self.normalizacion_camion is None:
            return "NO NORMALIZADO"

        # Si el vehículo es nulo o vacío
        if not vehiculo or pd.isna(vehiculo):
            return "NO NORMALIZADO"

        # Buscar en el diccionario (case-insensitive)
        vehiculo_upper = str(vehiculo).strip().upper()
        nombre_normalizado = self.normalizacion_camion.get(vehiculo_upper, "NO NORMALIZADO")

        return nombre_normalizado

    def _cargar_divipola(self):
        """Carga la hoja opcional DIVIPOLA (código → departamento/municipio)"""
        self.divipola_plantas = {}
        try:
            excel_file = pd.ExcelFile(self.ruta_config)
            if 'DIVIPOLA' not in excel_file.sheet_names:
                print("   ℹ Hoja 'DIVIPOLA' no encontrada en la configuración: la ubicación de la")
                print("     planta se resolverá solo a nivel de departamento (códigos DANE internos).")
                print("     Para resolver también el municipio, agregue una hoja 'DIVIPOLA' con las")
                print("     columnas: DIVIPOLA (5 dígitos, texto), DEPARTAMENTO y MUNICIPIO.")
                return

            print("   ✓ Cargando DIVIPOLA...")
            df_div = pd.read_excel(self.ruta_config, sheet_name='DIVIPOLA', dtype=str)

            col_codigo = col_dept = col_muni = None
            for col in df_div.columns:
                col_upper = str(col).strip().upper()
                if col_codigo is None and ('DIVIPOLA' in col_upper or 'CODIGO' in col_upper or 'CÓDIGO' in col_upper):
                    col_codigo = col
                elif col_dept is None and 'DEPARTAMENTO' in col_upper:
                    col_dept = col
                elif col_muni is None and 'MUNICIPIO' in col_upper:
                    col_muni = col

            if not col_codigo or not col_dept:
                print("   ⚠ Hoja DIVIPOLA sin columnas reconocibles (se esperan DIVIPOLA,")
                print("     DEPARTAMENTO y MUNICIPIO); se ignora la hoja.")
                return

            for _, row in df_div.iterrows():
                codigo = self._normalizar_divipola(row[col_codigo])
                if not codigo:
                    continue
                dept = str(row[col_dept]).strip() if pd.notna(row[col_dept]) else None
                muni = str(row[col_muni]).strip() if col_muni and pd.notna(row[col_muni]) else None
                self.divipola_plantas[codigo] = (dept, muni)

            print(f"   ✓ Cargados {len(self.divipola_plantas):,} códigos DIVIPOLA")

        except Exception as e:
            print(f"   ⚠ Advertencia al cargar hoja DIVIPOLA: {str(e)}")

    @staticmethod
    def _normalizar_divipola(valor):
        """Convierte el código DIVIPOLA a texto de 5 dígitos (ej. 5001 → '05001')."""
        if valor is None or pd.isna(valor):
            return None
        texto = str(valor).strip()
        if texto.endswith('.0'):
            texto = texto[:-2]
        if not texto.isdigit() or len(texto) > 5 or int(texto) == 0:
            return None
        return texto.zfill(5)

    @staticmethod
    def _divipola_desde_clave(clave_merge):
        """Extrae el DIVIPOLA del segmento NIT-DIVIPOLA-USP de la clave de merge
        (formato COMPROBANTE|NIT-DIVIPOLA-USP|NIT_PROVEEDOR|PERIODO)."""
        try:
            segmentos = str(clave_merge).split('|')[1].split('-')
            return segmentos[1] if len(segmentos) > 1 else None
        except IndexError:
            return None

    def ubicacion_planta(self, divipola, clave_merge=None):
        """
        Devuelve (departamento, municipio) de la planta que reporta, a partir del
        código DIVIPOLA extraído del nombre del archivo (Extracted_divipola).
        Si el código no viene, intenta extraerlo de la clave de merge.
        Sin hoja DIVIPOLA solo se resuelve el departamento (2 primeros dígitos DANE).
        """
        codigo = self._normalizar_divipola(divipola)
        if not codigo and clave_merge is not None:
            codigo = self._normalizar_divipola(self._divipola_desde_clave(clave_merge))
        if not codigo:
            return (None, None)

        if codigo in self.divipola_plantas:
            return self.divipola_plantas[codigo]

        return (DIVIPOLA_DEPARTAMENTOS.get(codigo[:2]), None)


class GestorConfiguraciones:
    """
    Selecciona el archivo regionesYYYY.xlsx según el período tarifario de cada
    registro. El período tarifario va de marzo a febrero:
      - regiones2026.xlsx aplica a marzo 2026 – febrero 2027
      - regiones2025.xlsx aplica a marzo 2025 – febrero 2026
      - regiones2024.xlsx aplica a marzo 2024 – febrero 2025
    Los archivos se cargan bajo demanda (solo los años presentes en los datos)
    y se cachean. Si no existe el archivo de un período, se usa el del año
    disponible más cercano y se deja constancia en CONFIG_TARIFARIA_USADA.
    """

    PATRON_ARCHIVO = re.compile(r'^regiones(\d{4})\.xlsx$', re.IGNORECASE)

    def __init__(self, carpeta_config=None):
        if carpeta_config is None:
            carpeta_config = Path(__file__).parent / 'config'
        self.carpeta_config = Path(carpeta_config)

        self.rutas_por_anio = {}
        if self.carpeta_config.exists():
            for ruta in sorted(self.carpeta_config.glob('regiones*.xlsx')):
                m = self.PATRON_ARCHIVO.match(ruta.name)
                if m:
                    self.rutas_por_anio[int(m.group(1))] = ruta

        if not self.rutas_por_anio:
            raise FileNotFoundError(
                f"❌ No se encontró ningún archivo de configuración 'regionesYYYY.xlsx' en:\n"
                f"{self.carpeta_config}\n\n"
                f"Asegúrese de que la carpeta 'config/' contenga al menos un archivo\n"
                f"regionesYYYY.xlsx (ej. regiones2026.xlsx para marzo 2026 – febrero 2027)."
            )

        anios = ', '.join(str(a) for a in sorted(self.rutas_por_anio))
        print(f"📂 Configuraciones tarifarias disponibles: {anios}")
        print("   (cada regionesYYYY.xlsx aplica de marzo YYYY a febrero YYYY+1)")

        self._configs = {}          # año → ConfiguracionCruce ya cargada
        self._avisos_faltantes = set()  # años sin archivo ya advertidos

    @staticmethod
    def anio_tarifario(mes: int, anio: int) -> int:
        """Año tarifario del período marzo–febrero: enero y febrero pertenecen al año anterior."""
        return anio if mes >= 3 else anio - 1

    def anio_por_defecto(self) -> int:
        return max(self.rutas_por_anio)

    def resolver_anio(self, anio_tarifario):
        """
        Devuelve (año_disponible, etiqueta) para un año tarifario solicitado.
        La etiqueta documenta el archivo usado y si hubo sustitución.
        """
        if anio_tarifario is None:
            anio = self.anio_por_defecto()
            return anio, f"{self.rutas_por_anio[anio].name} (período no identificado; se usa el más reciente)"

        if anio_tarifario in self.rutas_por_anio:
            return anio_tarifario, self.rutas_por_anio[anio_tarifario].name

        mas_cercano = min(self.rutas_por_anio, key=lambda a: (abs(a - anio_tarifario), a))
        if anio_tarifario not in self._avisos_faltantes:
            self._avisos_faltantes.add(anio_tarifario)
            print(f"   ⚠ No existe regiones{anio_tarifario}.xlsx en config/; "
                  f"se usará {self.rutas_por_anio[mas_cercano].name} (año más cercano)")
        return mas_cercano, (f"{self.rutas_por_anio[mas_cercano].name} "
                             f"(más cercano; falta regiones{anio_tarifario}.xlsx)")

    def obtener(self, anio_tarifario) -> ConfiguracionCruce:
        """Configuración del año tarifario indicado (carga perezosa con caché)."""
        anio, _ = self.resolver_anio(anio_tarifario)
        if anio not in self._configs:
            self._configs[anio] = ConfiguracionCruce(self.rutas_por_anio[anio])
        return self._configs[anio]

    def config_por_defecto(self) -> ConfiguracionCruce:
        """Configuración del año más reciente (para lo que no depende del período)."""
        return self.obtener(self.anio_por_defecto())


# ============================================================================
# FUNCIONES AUXILIARES
# ============================================================================
def normalizar_texto_pandas(df, columnas):
    """Normaliza texto: strip, uppercase y espacios internos compactados."""
    for col in columnas:
        if col in df.columns:
            df[col] = (
                df[col]
                .where(df[col].notna(), '')
                .astype(str)
                .str.strip()
                .str.upper()
                .str.replace(r'\s+', ' ', regex=True)
            )
    return df


def encontrar_columna_flexible(columnas_disponibles, nombre_buscado):
    """
    Busca una columna de forma flexible, ignorando espacios al inicio/final

    Args:
        columnas_disponibles: Lista de nombres de columnas disponibles en el DataFrame
        nombre_buscado: Nombre de la columna a buscar (puede tener espacios)

    Returns:
        El nombre exacto de la columna encontrada, o None si no existe
    """
    # Normalizar el nombre buscado (quitar espacios al inicio/final)
    nombre_normalizado = nombre_buscado.strip()

    # Buscar coincidencia exacta primero
    if nombre_buscado in columnas_disponibles:
        return nombre_buscado

    # Buscar con normalización (sin espacios al inicio/final)
    for col in columnas_disponibles:
        if col.strip() == nombre_normalizado:
            return col

    return None


# ============================================================================
# PROCESAMIENTO DE DATOS
# ============================================================================
class ProcesadorCruce:
    """Maneja el procesamiento completo del cruce de datos"""

    def __init__(self, gestor: GestorConfiguraciones):
        self.gestor = gestor
        # Config del período más reciente: se usa para lo que no depende del
        # período tarifario (normalización de vehículos) y como respaldo.
        self.config = gestor.config_por_defecto()
        self.errores = []

    def cargar_y_preparar_liquidacion(self, ruta_archivo):
        """Carga el archivo de liquidación y prepara las columnas necesarias"""
        print(f"📂 Cargando archivo de Liquidación: {ruta_archivo}")
        if Path(ruta_archivo).suffix.lower() == '.csv':
            df = pd.read_csv(ruta_archivo, dtype={'COMPROBANTE DE PAGO': str}, encoding='utf-8-sig')
        else:
            df = pd.read_excel(ruta_archivo, dtype={'COMPROBANTE DE PAGO': str})
        print(f"   ✓ {len(df):,} filas cargadas")
        return self._preparar_liquidacion_dataframe(df, f"archivo {Path(ruta_archivo).name}")

    def cargar_y_preparar_liquidacion_bd(self, conexion, periodo_reporte):
        """Consulta Liquidación por período y la adapta al formato del cruce."""
        print(f"🗄️ Consultando Liquidación en la base de datos: {periodo_reporte}")
        consulta = """
            SELECT
                id_acopio,
                id_liquidacion,
                comprobante_pago,
                nit_agente,
                nit_proveedor,
                depto_predio,
                municipio_predio,
                vereda_predio,
                codigo_predio,
                tipo_proveedor,
                periodo_liquidado,
                fecha_liquidacion,
                prom_proteina,
                prom_grasa,
                prom_solidos,
                prom_ufc,
                prom_rcs,
                cert_tuberculosis,
                cert_brucelosis,
                hato_bpg,
                cert_ntc6550,
                concepto_pago,
                bonif_frio,
                bonif_higienicas,
                bonif_voluntarias,
                desc_transporte,
                precio_calidad,
                precio_res017,
                litros_comprados,
                cuota_cfgl,
                total_pagar,
                cierre_reportes,
                periodo_reporte,
                nit_extraido,
                divipola_extraido,
                usp_codigo_extraido,
                fecha_inicio_extraida,
                fecha_final_extraida,
                periodo_archivo,
                archivo_origen,
                tipo_prov_final,
                fecha_inicio_val,
                fecha_fin_val,
                depto,
                municipio
            FROM reportes_usp.liquidacion
            WHERE periodo_reporte = %s
            ORDER BY id_acopio
        """
        df = consultar_dataframe(conexion, consulta, (periodo_reporte,))
        # Los alias SQL de más de 63 bytes se truncan en PostgreSQL. Renombrar
        # del lado de Python conserva íntegros los encabezados largos de Excel.
        df = df.rename(columns={
            'id_acopio': 'Identificacion Acopio',
            'id_liquidacion': 'Identificacion Liquidacion',
            'comprobante_pago': 'COMPROBANTE DE PAGO',
            'nit_agente': 'NIT Ó CÉDULA DEL AGENTE COMPRADOR DE LECHE CRUDA',
            'nit_proveedor': 'NIT Ó CÉDULA DEL PROVEEDOR DE LECHE CRUDA',
            'depto_predio': 'DEPARTAMENTO DEL PREDIO',
            'municipio_predio': 'MUNICIPIO DEL PREDIO',
            'vereda_predio': 'VEREDA DEL PREDIO',
            'codigo_predio': 'CÓDIGO DE PREDIO',
            'tipo_proveedor': 'TIPO DE PROVEEDOR',
            'periodo_liquidado': 'PERIODO LIQUIDADO',
            'fecha_liquidacion': 'FECHA DE LIQUIDACIÓN',
            'prom_proteina': 'PROMEDIO MÓVIL % PROTEÍNA',
            'prom_grasa': 'PROMEDIO MÓVIL % GRASA',
            'prom_solidos': 'PROMEDIO MÓVIL % SOLIDOS TOTALES',
            'prom_ufc': 'PROMEDIO MÓVIL % UFC/ML X 1000',
            'prom_rcs': 'PROMEDIO MÓVIL % RCS/ML X 1000',
            'cert_tuberculosis': 'CERTIFICACIÓN HATO LIBRE DE TUBERCULOSIS ($/LT)',
            'cert_brucelosis': 'CERTIFICACIÓN HATO LIBRE DE BRUCELOSIS ($/LT)',
            'hato_bpg': 'HATO CERTIFICADO EN BPG ($/LT)',
            'cert_ntc6550': 'CERTIFICACIÓN NTC 6550 (SI/NO)',
            'concepto_pago': 'CONCEPTO DE PAGO',
            'bonif_frio': 'BONIFICACIÓN POR FRIO ($/LT)',
            'bonif_higienicas': 'BONIFICACIONES HIGIÉNICAS ($/LT)',
            'bonif_voluntarias': 'BONIFICACIONES VOLUNTARIAS ($/LT)',
            'desc_transporte': 'DESCUENTO POR TRANSPORTE ($/LT)',
            'precio_calidad': 'PRECIO PAGADO CALIDAD COMPOSICIONAL POR LITRO DE LECHE CRUDA ($/LT)',
            'precio_res017': 'PRECIO POR LITRO DE LECHE CRUDA RESOLUCION 017 DE 2012 ($/LT)',
            'litros_comprados': 'NÚMERO TOTAL DE LITROS COMPRADOS',
            'cuota_cfgl': 'CUOTA DE FOMENTO GANADERO Y LECHERO (CFGL) LEY 89 DE 1993',
            'total_pagar': 'TOTAL A PAGAR ($)',
            'cierre_reportes': 'CIERRE DE REPORTES',
            'periodo_reporte': 'PERIODO REPORTE',
            'nit_extraido': 'Extracted_NIT',
            'divipola_extraido': 'Extracted_divipola',
            'usp_codigo_extraido': 'Extracted_usp_codigo',
            'fecha_inicio_extraida': 'Extracted_fecha_inicio',
            'fecha_final_extraida': 'Extracted_fecha_final',
            'periodo_archivo': 'Extracted_periodo_liquidacion_archivo',
            'archivo_origen': 'Source.Name',
            'tipo_prov_final': 'TIPO DE PROVEEDOR FINAL',
            'fecha_inicio_val': 'Fecha Inicio Periodo Validada',
            'fecha_fin_val': 'Fecha Fin Periodo Validada',
            'depto': 'DEPARTAMENTO',
            'municipio': 'MUNICIPIO',
        })
        print(f"   ✓ {len(df):,} filas consultadas")
        if df.empty:
            raise ValueError(
                f"No hay registros de Liquidación para el período '{periodo_reporte}'."
            )
        return self._preparar_liquidacion_dataframe(
            df, f"base de datos, período {periodo_reporte}"
        )

    def _preparar_liquidacion_dataframe(self, df, origen):
        """Aplica a un DataFrame las mismas reglas, venga de archivo o de PostgreSQL."""

        # Limpiar COMPROBANTE DE PAGO: remover decimales y preservar como texto
        if 'COMPROBANTE DE PAGO' in df.columns:
            df['COMPROBANTE DE PAGO'] = (
                df['COMPROBANTE DE PAGO']
                .astype(str)
                .str.replace(r'\.0$', '', regex=True)
                .replace('nan', '')
            )

        # Guardar columnas originales
        columnas_originales = df.columns.tolist()

        # Verificar que existan las columnas requeridas
        columnas_requeridas = ['DEPARTAMENTO', 'MUNICIPIO']
        faltantes = [col for col in columnas_requeridas if col not in df.columns]
        
        if faltantes:
            raise ValueError(
                f"La fuente de Liquidación ({origen}) no tiene las columnas requeridas: {', '.join(faltantes)}.\n\n"
                f"Asegúrese de estar seleccionando el archivo original de Liquidación y NO un archivo CONSOLIDADO o RESULTADO generado previamente, "
                f"ya que estos últimos tienen los nombres de las columnas modificados (ej. con prefijos (L) o (C))."
            )

        # Preferir las columnas normalizadas; si vienen vacias, conservar el dato
        # original del predio para no perder informacion en el cruce.
        df['DEPTO_FINAL'] = _coalescer_texto_pandas(df, 'DEPARTAMENTO', 'DEPARTAMENTO DEL PREDIO')
        df['MUNI_FINAL'] = _coalescer_texto_pandas(df, 'MUNICIPIO', 'MUNICIPIO DEL PREDIO')

        # Normalizar
        df = normalizar_texto_pandas(df, ['DEPTO_FINAL', 'MUNI_FINAL', 'CÓDIGO DE PREDIO'])

        # Renombrar la clave para el merge
        df = df.rename(columns={'Identificacion Acopio': 'CLAVE_MERGE'})

        # Normalizar tipo de vehículo de planta
        print("   ✓ Normalizando tipo de vehículo de planta...")
        if COLUMNAS['VEHICULO_PLANTA'] in df.columns:
            df['TIPO VEHICULO PLANTA normalizado'] = df[COLUMNAS['VEHICULO_PLANTA']].apply(
                lambda x: self.config.normalizar_vehiculo(x)
            )
        else:
            print(f"   ⚠ Advertencia: No se encontró la columna '{COLUMNAS['VEHICULO_PLANTA']}'")

        columnas_finales = df.columns.tolist()
        return df, columnas_originales, columnas_finales

    def cargar_y_preparar_acopio(self, ruta_archivo):
        """Carga el archivo de acopio y prepara las columnas necesarias"""
        print(f"📂 Cargando archivo de Acopio: {ruta_archivo}")
        if Path(ruta_archivo).suffix.lower() == '.csv':
            df = pd.read_csv(ruta_archivo, dtype={'COMPROBANTE DE PAGO': str}, encoding='utf-8-sig')
        else:
            df = pd.read_excel(ruta_archivo, dtype={'COMPROBANTE DE PAGO': str})
        print(f"   ✓ {len(df):,} filas cargadas")
        return self._preparar_acopio_dataframe(df)

    def cargar_y_preparar_acopio_bd(self, conexion, periodo_reporte):
        """Consulta Acopio por período y lo adapta al formato del cruce."""
        print(f"🗄️ Consultando Acopio en la base de datos: {periodo_reporte}")
        consulta = """
            SELECT
                id_acopio,
                periodo_archivo,
                anio_reporte,
                mes_reporte,
                correccion_tipo_prov,
                codigo_predio,
                depto_predio,
                municipio_predio,
                destino_centro_acopio,
                vehiculo_centro_acopio,
                rango_km_centro,
                destino_planta,
                vehiculo_planta,
                rango_km_planta,
                litros_recibidos,
                archivo_origen
            FROM reportes_usp.acopio
            WHERE periodo_reporte = %s
            ORDER BY id_acopio
        """
        df = consultar_dataframe(conexion, consulta, (periodo_reporte,))
        df = df.rename(columns={
            'id_acopio': 'IDENTIFICADOR LIQUIDACIÓN',
            'periodo_archivo': 'periodo-archivo',
            'anio_reporte': 'PERIODO REPORTE (Año)',
            'mes_reporte': 'PERIODO REPORTE (mes)',
            'correccion_tipo_prov': 'CORECCION TIPO DE PROVEEDOR',
            'codigo_predio': 'CÓDIGO DE PREDIO NormalizarIdentificador',
            'depto_predio': 'DEPARTAMENTO_predio_norm NormalizarIdentificador',
            'municipio_predio': 'MUNICIPIO_predio_norm NormalizarIdentificador',
            'destino_centro_acopio': 'DESTINO CENTRO DE ACOPIO',
            'vehiculo_centro_acopio': 'VEHICULO UTILIZADO HASTA EL CENTRO DE ACOPIO',
            'rango_km_centro': 'RANGO EN (KM) HASTA EL CENTRO DE ACOPIO',
            'destino_planta': 'DESTINO PLANTA PROCESADORA',
            'vehiculo_planta': 'VEHICULO UTILIZADO HASTA LA PLANTA PROCESADORA',
            'rango_km_planta': 'RANGO EN (KM) HASTA LA PLANTA PROCESADORA',
            'litros_recibidos': 'Suma de Vol. Recibido DE LECHE CRUDA (Lts)',
            'archivo_origen': 'Source.Name.1',
        })
        print(f"   ✓ {len(df):,} filas consultadas")
        if df.empty:
            raise ValueError(
                f"No hay registros de Acopio para el período '{periodo_reporte}'."
            )
        return self._preparar_acopio_dataframe(df)

    def _preparar_acopio_dataframe(self, df):
        """Aplica a un DataFrame de Acopio las reglas comunes de preparación."""

        # Limpiar COMPROBANTE DE PAGO: remover decimales y preservar como texto
        if 'COMPROBANTE DE PAGO' in df.columns:
            df['COMPROBANTE DE PAGO'] = (
                df['COMPROBANTE DE PAGO']
                .astype(str)
                .str.replace(r'\.0$', '', regex=True)
                .replace('nan', '')
            )

        # Guardar columnas originales
        columnas_originales = df.columns.tolist()

        # Normalizar
        df = normalizar_texto_pandas(df, [
            'DEPARTAMENTO_predio_norm NormalizarIdentificador',
            'MUNICIPIO_predio_norm NormalizarIdentificador',
            'CÓDIGO DE PREDIO NormalizarIdentificador'
        ])

        # Renombrar la clave para el merge
        df = df.rename(columns={'IDENTIFICADOR LIQUIDACIÓN': 'CLAVE_MERGE'})

        # Normalizar tipo de vehículo de acopio
        print("   ✓ Normalizando tipo de vehículo de acopio...")
        if COLUMNAS['VEHICULO_ACOPIO'] in df.columns:
            df['TIPO VEHICULO ACOPIO normalizado'] = df[COLUMNAS['VEHICULO_ACOPIO']].apply(
                lambda x: self.config.normalizar_vehiculo(x)
            )
        else:
            print(f"   ⚠ Advertencia: No se encontró la columna '{COLUMNAS['VEHICULO_ACOPIO']}'")

        # Normalizar tipo de vehículo hasta la planta procesadora
        print("   ✓ Normalizando tipo de vehículo planta procesadora...")
        if COLUMNAS['VEHICULO_PLANTA'] in df.columns:
            df['TIPO VEHICULO PLANTA PROCESADORA normalizado'] = df[COLUMNAS['VEHICULO_PLANTA']].apply(
                lambda x: self.config.normalizar_vehiculo(x)
            )
        else:
            print(f"   ⚠ Advertencia: No se encontró la columna '{COLUMNAS['VEHICULO_PLANTA']}'")

        # Columna adoptada: usa ACOPIO normalizado como base; si es inválido, intenta PLANTA PROCESADORA normalizado;
        # si PLANTA PROCESADORA también es inválido, conserva el valor de ACOPIO normalizado.
        print("   ✓ Calculando TIPO VEHICULO normalizado adoptado...")
        col_acopio = 'TIPO VEHICULO ACOPIO normalizado'
        col_planta = 'TIPO VEHICULO PLANTA PROCESADORA normalizado'
        _invalidos = {'N/A', 'NO NORMALIZADO', ''}

        def _es_invalido(val):
            if val is None or (isinstance(val, float) and pd.isna(val)):
                return True
            return str(val).strip().upper() in _invalidos

        def _adoptar_vehiculo(row):
            val_acopio = row.get(col_acopio)
            if not _es_invalido(val_acopio):
                return val_acopio
            val_planta = row.get(col_planta) if col_planta in row.index else None
            if not _es_invalido(val_planta):
                return val_planta
            return val_acopio

        if col_acopio in df.columns:
            df['TIPO VEHICULO normalizado adoptado'] = df.apply(_adoptar_vehiculo, axis=1)
        else:
            print(f"   ⚠ Advertencia: No se encontró la columna '{col_acopio}' para calcular adoptado")

        columnas_finales = df.columns.tolist()
        return df, columnas_originales, columnas_finales

    def resolver_multiples_coincidencias(self, df_merged, df_acopio, _df_liquidacion=None, clave_col='CLAVE_MERGE'):
        """
        Resuelve casos donde hay múltiples filas de Acopio para una misma clave.
        Prioriza coincidencia por volumen exacto (tolerancia 0.01), luego por CÓDIGO DE PREDIO.
        Si no hay resolución, marca la fila de Liquidación como 'right_only'.
        clave_col: columna usada como llave de agrupación (por defecto 'CLAVE_MERGE').
        """
        print("\n🔍 Analizando coincidencias múltiples...")

        claves_multiples = df_acopio.groupby(clave_col).size()
        claves_multiples = claves_multiples[claves_multiples > 1].index.tolist()

        if not claves_multiples:
            print("   ✓ No hay claves con múltiples coincidencias")
            return df_merged, pd.DataFrame()

        print(f"   ⚠ Encontradas {len(claves_multiples)} claves con múltiples filas en Acopio")

        claves_sin_resolucion = []
        filas_a_mantener = []
        filas_liquidacion_sin_match = []  # Para preservar liquidaciones sin match en claves múltiples

        TOLERANCIA_VOLUMEN = 0.01
        COL_VOL_ACOPIO = 'Suma de Vol. Recibido DE LECHE CRUDA (Lts)'
        COL_VOL_LIQUIDACION = 'NÚMERO TOTAL DE LITROS COMPRADOS'

        for clave in claves_multiples:
            mask = df_merged[clave_col] == clave
            filas_clave = df_merged[mask].copy()

            if len(filas_clave) == 0:
                continue

            # Obtener volumen de Liquidación
            vol_liq = None
            if COL_VOL_LIQUIDACION in filas_clave.columns:
                vol_liq = pd.to_numeric(filas_clave[COL_VOL_LIQUIDACION].iloc[0], errors='coerce')

            fila_seleccionada = None

            # CRITERIO 1: Coincidencia por volumen (con tolerancia de 0.01)
            if vol_liq is not None and pd.notna(vol_liq) and COL_VOL_ACOPIO in filas_clave.columns:
                filas_clave['vol_acopio_numeric'] = pd.to_numeric(filas_clave[COL_VOL_ACOPIO], errors='coerce')
                filas_clave['diferencia_vol'] = filas_clave['vol_acopio_numeric'] - vol_liq

                coincide_volumen = filas_clave[filas_clave['diferencia_vol'] <= TOLERANCIA_VOLUMEN]

                if len(coincide_volumen) > 0:
                    fila_seleccionada = coincide_volumen.iloc[0].copy()
                    # Limpiar columnas temporales
                    fila_seleccionada = fila_seleccionada.drop(['vol_acopio_numeric', 'diferencia_vol'])

            # CRITERIO 2: Coincidencia por CÓDIGO DE PREDIO (si no hubo match por volumen)
            if fila_seleccionada is None:
                codigo_liq = filas_clave['CÓDIGO DE PREDIO'].iloc[0] if 'CÓDIGO DE PREDIO' in filas_clave.columns else None

                if codigo_liq and pd.notna(codigo_liq):
                    coincide_predio = filas_clave[
                        filas_clave['CÓDIGO DE PREDIO NormalizarIdentificador'] == codigo_liq
                    ]

                    if len(coincide_predio) > 0:
                        fila_seleccionada = coincide_predio.iloc[0].copy()

            # Si se encontró una resolución, agregar la fila
            if fila_seleccionada is not None:
                filas_a_mantener.append(fila_seleccionada)
            else:
                # SIN RESOLUCIÓN
                # Verificar si es un registro de liquidación sin match (right_only)
                # En ese caso, preservar el registro de liquidación
                if '_merge' in filas_clave.columns:
                    # Buscar si hay alguna fila que sea right_only (liquidación sin match en acopio)
                    filas_right_only = filas_clave[filas_clave['_merge'] == 'right_only']

                    if len(filas_right_only) > 0:
                        # Preservar la liquidación sin match
                        filas_liquidacion_sin_match.append(filas_right_only.iloc[0])

                # Registrar el conflicto para reporte
                volumenes_acopio = filas_clave[COL_VOL_ACOPIO].dropna().unique().tolist() if COL_VOL_ACOPIO in filas_clave.columns else []
                codigos_acopio = filas_clave['CÓDIGO DE PREDIO NormalizarIdentificador'].dropna().unique().tolist()

                # Calcular suma total de litros de Acopio para esta clave
                suma_litros_acopio = pd.to_numeric(filas_clave[COL_VOL_ACOPIO], errors='coerce').sum() if COL_VOL_ACOPIO in filas_clave.columns else 0

                # Obtener litros de Liquidación (solo debe haber 1 registro de liquidación por clave)
                litros_liquidacion = vol_liq if vol_liq is not None and pd.notna(vol_liq) else 0

                claves_sin_resolucion.append({
                    'Clave': clave,
                    'Filas_en_Acopio': len(filas_clave),
                    'Litros_Liquidacion': litros_liquidacion,
                    'Suma_Litros_Acopio': suma_litros_acopio,
                    'Diferencia_Litros': litros_liquidacion - suma_litros_acopio,
                    'Volumenes_Acopio_Individual': ', '.join(map(str, volumenes_acopio)),
                    'Codigo_Predio_Liquidacion': filas_clave['CÓDIGO DE PREDIO'].iloc[0] if 'CÓDIGO DE PREDIO' in filas_clave.columns else 'N/A',
                    'Codigos_Predio_Acopio': ', '.join(map(str, codigos_acopio))
                })

        # Reconstruir el DataFrame final
        # SIEMPRE excluir las claves múltiples del merge original
        mask_simples = ~df_merged[clave_col].isin(claves_multiples)
        df_final = df_merged[mask_simples].copy()

        # Agregar las filas resueltas (las que tienen datos válidos de Acopio)
        if filas_a_mantener:
            df_resuelto = pd.DataFrame(filas_a_mantener)
            df_final = pd.concat([df_final, df_resuelto], ignore_index=True)

        # Agregar las liquidaciones sin match que estaban en claves múltiples
        if filas_liquidacion_sin_match:
            df_liq_sin_match = pd.DataFrame(filas_liquidacion_sin_match)
            df_final = pd.concat([df_final, df_liq_sin_match], ignore_index=True)

        df_sin_resolucion = pd.DataFrame(claves_sin_resolucion)

        print(f"   ✓ Claves múltiples procesadas: {len(claves_multiples)}")
        print(f"   ✓ Claves resueltas: {len(filas_a_mantener)}")
        if len(claves_sin_resolucion) > 0:
            print(f"   ⚠ Claves sin resolución (EXCLUIDAS del resultado): {len(claves_sin_resolucion)}")

            # Calcular totales de litros perdidos
            if 'Litros_Liquidacion' in df_sin_resolucion.columns:
                total_litros_liq_perdidos = df_sin_resolucion['Litros_Liquidacion'].sum()
                total_litros_acopio_perdidos = df_sin_resolucion['Suma_Litros_Acopio'].sum()
                print(f"   📊 Litros de Liquidación perdidos: {total_litros_liq_perdidos:,.2f}")
                print(f"   📊 Litros de Acopio perdidos: {total_litros_acopio_perdidos:,.2f}")

        return df_final, df_sin_resolucion

    def realizar_cruce(self, df_liquidacion, df_acopio):
        """
        Realiza el cruce principal usando outer merge con indicator,
        seguido de un cruce secundario para registros sin match (por clave parcial).
        IMPORTANTE: Merge con Acopio primero para mantener orden de columnas.
        """
        print("\n🔗 Realizando cruce de datos...")

        # Merge con indicator - ACOPIO PRIMERO para mantener orden original
        df_merged = pd.merge(
            df_acopio,
            df_liquidacion,
            on='CLAVE_MERGE',
            how='outer',
            indicator=True,
            suffixes=('_acopio', '_liquidacion')
        )

        print(f"   ✓ Total filas después del merge: {len(df_merged):,}")

        # Resolver múltiples coincidencias del match primario
        df_merged, df_sin_resolucion = self.resolver_multiples_coincidencias(
            df_merged, df_acopio, df_liquidacion
        )

        # Marcar tipo de match para los que cruzaron en el primario
        df_merged['TIPO_MATCH'] = df_merged['_merge'].map(
            lambda v: 'primario' if v == 'both' else ''
        )

        # Cruce secundario (sin último segmento de clave) para los sin match
        df_merged, df_sin_resolucion_sec = self.realizar_cruce_secundario(
            df_merged, df_acopio, df_liquidacion
        )

        # Combinar reportes de sin resolución de ambos cruces
        if len(df_sin_resolucion_sec) > 0:
            df_sin_resolucion = pd.concat([df_sin_resolucion, df_sin_resolucion_sec], ignore_index=True)

        return df_merged, df_sin_resolucion

    def realizar_cruce_secundario(self, df_merged, df_acopio, df_liquidacion):
        """
        Match secundario para registros sin coincidencia en el match primario.
        Usa CLAVE_PARCIAL (CLAVE_MERGE sin el último segmento separado por '|').
        Los registros que crucen aquí se integran a df_merged con TIPO_MATCH='secundario'.
        Retorna (df_merged_actualizado, df_sin_resolucion_secundario).
        """
        print("\n🔗 Realizando cruce secundario (clave parcial sin último segmento)...")

        # Claves ya resueltas en el match primario
        claves_ya_resueltas = set(df_merged[df_merged['_merge'] == 'both']['CLAVE_MERGE'])

        # Filtrar originales a registros sin match en el primario
        acopio_sin_match = df_acopio[~df_acopio['CLAVE_MERGE'].isin(claves_ya_resueltas)].copy()
        liq_sin_match = df_liquidacion[~df_liquidacion['CLAVE_MERGE'].isin(claves_ya_resueltas)].copy()

        if len(acopio_sin_match) == 0 or len(liq_sin_match) == 0:
            print("   ℹ No hay registros en uno o ambos lados para cruce secundario")
            return df_merged, pd.DataFrame()

        print(f"   ℹ Candidatos - Acopio: {len(acopio_sin_match):,}, Liquidación: {len(liq_sin_match):,}")

        # Crear clave parcial (todo antes del último '|')
        def crear_clave_parcial(clave):
            s = str(clave) if not pd.isna(clave) else ''
            if '|' not in s:
                return ''
            return '|'.join(s.split('|')[:-1])

        acopio_sin_match['CLAVE_PARCIAL'] = acopio_sin_match['CLAVE_MERGE'].apply(crear_clave_parcial)
        liq_sin_match['CLAVE_PARCIAL'] = liq_sin_match['CLAVE_MERGE'].apply(crear_clave_parcial)

        # Excluir filas cuya clave parcial sea vacía (clave sin '|' no tiene segmento final)
        acopio_sin_match = acopio_sin_match[acopio_sin_match['CLAVE_PARCIAL'] != ''].copy()
        liq_sin_match = liq_sin_match[liq_sin_match['CLAVE_PARCIAL'] != ''].copy()

        if len(acopio_sin_match) == 0 or len(liq_sin_match) == 0:
            print("   ℹ No hay registros con clave parcial válida para cruce secundario")
            return df_merged, pd.DataFrame()

        # Merge secundario en CLAVE_PARCIAL
        # CLAVE_MERGE no es la llave de join aquí, por lo que obtendrá sufijos
        df_sec = pd.merge(
            acopio_sin_match,
            liq_sin_match,
            on='CLAVE_PARCIAL',
            how='outer',
            indicator=True,
            suffixes=('_acopio', '_liquidacion')
        )

        print(f"   ✓ Total filas en merge secundario: {len(df_sec):,}")

        # Resolver múltiples coincidencias secundarias (agrupando por CLAVE_PARCIAL)
        df_sec, df_sin_res_sec = self.resolver_multiples_coincidencias(
            df_sec, acopio_sin_match, liq_sin_match, clave_col='CLAVE_PARCIAL'
        )

        # Separar matches secundarios de los que siguen sin match
        df_sec_both = df_sec[df_sec['_merge'] == 'both'].copy()

        if len(df_sec_both) == 0:
            print("   ℹ No se encontraron coincidencias en el cruce secundario")
            return df_merged, df_sin_res_sec

        # Normalizar CLAVE_MERGE: usar la de acopio (si existe), si no la de liquidación
        col_cm_acopio = 'CLAVE_MERGE_acopio' if 'CLAVE_MERGE_acopio' in df_sec_both.columns else 'CLAVE_MERGE'
        col_cm_liq = 'CLAVE_MERGE_liquidacion' if 'CLAVE_MERGE_liquidacion' in df_sec_both.columns else None

        if col_cm_acopio in df_sec_both.columns:
            df_sec_both['CLAVE_MERGE'] = df_sec_both[col_cm_acopio].fillna(
                df_sec_both[col_cm_liq] if col_cm_liq and col_cm_liq in df_sec_both.columns else pd.Series(dtype=str)
            )
            cols_a_drop = [c for c in ['CLAVE_MERGE_acopio', 'CLAVE_MERGE_liquidacion', 'CLAVE_PARCIAL'] if c in df_sec_both.columns]
            df_sec_both = df_sec_both.drop(columns=cols_a_drop)

        df_sec_both['TIPO_MATCH'] = 'secundario'

        # Claves acopio y liquidación que ahora tienen match secundario
        claves_acopio_sec = set()
        claves_liq_sec = set()
        if col_cm_acopio in df_sec[df_sec['_merge'] == 'both'].columns:
            claves_acopio_sec = set(df_sec[df_sec['_merge'] == 'both'][col_cm_acopio].dropna())
        if col_cm_liq and col_cm_liq in df_sec[df_sec['_merge'] == 'both'].columns:
            claves_liq_sec = set(df_sec[df_sec['_merge'] == 'both'][col_cm_liq].dropna())

        # Eliminar de df_merged las filas que ahora cruzan secundariamente
        mask_eliminar = (
            ((df_merged['_merge'] == 'left_only') & (df_merged['CLAVE_MERGE'].isin(claves_acopio_sec))) |
            ((df_merged['_merge'] == 'right_only') & (df_merged['CLAVE_MERGE'].isin(claves_liq_sec)))
        )
        df_merged = df_merged[~mask_eliminar].copy()

        # Agregar los matches secundarios
        df_merged = pd.concat([df_merged, df_sec_both], ignore_index=True)

        print(f"   ✓ Coincidencias secundarias encontradas: {len(df_sec_both):,}")
        if len(df_sin_res_sec) > 0:
            print(f"   ⚠ Claves secundarias sin resolución: {len(df_sin_res_sec):,}")

        return df_merged, df_sin_res_sec

    def calcular_comparaciones(self, df):
        """
        Calcula las comparaciones de volumen, departamento y municipio
        Solo calcula para registros que tienen datos en ambos lados (_merge == 'both')
        """
        print("\n📊 Calculando comparaciones...")

        # Inicializar columnas vacías
        df['Vol_Comparado'] = ''
        df['Depto_Igual'] = ''
        df['Muni_Igual'] = ''

        # Solo calcular para coincidencias (ambos lados tienen datos)
        mask_coincidencias = df['_merge'] == 'both'

        if mask_coincidencias.any():
            # Comparación de volumen
            vol_acopio = pd.to_numeric(df.loc[mask_coincidencias, 'Suma de Vol. Recibido DE LECHE CRUDA (Lts)'], errors='coerce')
            vol_liquidacion = pd.to_numeric(df.loc[mask_coincidencias, 'NÚMERO TOTAL DE LITROS COMPRADOS'], errors='coerce')

            df.loc[mask_coincidencias, 'Vol_Comparado'] = np.where(
                vol_acopio == vol_liquidacion, 'igual',
                np.where(vol_acopio > vol_liquidacion, 'más', 'menos')
            )

            # Comparación de departamento
            df.loc[mask_coincidencias, 'Depto_Igual'] = np.where(
                df.loc[mask_coincidencias, 'DEPARTAMENTO_predio_norm NormalizarIdentificador'] == df.loc[mask_coincidencias, 'DEPTO_FINAL'],
                'Sí', 'No'
            )

            # Comparación de municipio
            df.loc[mask_coincidencias, 'Muni_Igual'] = np.where(
                df.loc[mask_coincidencias, 'MUNICIPIO_predio_norm NormalizarIdentificador'] == df.loc[mask_coincidencias, 'MUNI_FINAL'],
                'Sí', 'No'
            )

        print("   ✓ Comparaciones calculadas (solo para coincidencias)")

        return df

    def procesar_logica_negocio(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Procesa la lógica de negocio nueva sobre el DataFrame ya cruzado
        Convierte a Polars, procesa, y devuelve Pandas
        """
        print("\n⚙️ Procesando lógica de negocio...")

        # Normalizar columnas object con tipos mixtos antes de convertir a Polars.
        # Polars lanza "Expected bytes, got a 'int' object" cuando una columna object
        # de pandas mezcla strings e integers (frecuente tras merges/concat con Excel).
        for col in df.select_dtypes(include='object').columns:
            df[col] = df[col].where(df[col].isna(), df[col].astype(str))

        # Convertir a Polars para procesamiento rápido
        df_pl = pl.from_pandas(df)

        # Paso 0: Período tarifario (define qué regionesYYYY.xlsx usa cada registro)
        df_pl = self.paso0_periodo_tarifario(df_pl)

        # Paso 1: Región y Volumen
        df_pl = self.paso1_region_volumen(df_pl)

        # Paso 2: Precio según concepto
        df_pl = self.paso2_precio_concepto(df_pl)

        # Paso 4: Validación transporte
        df_pl = self.paso4_validacion_transporte(df_pl)

        # Paso 5: Validación higiénica
        df_pl = self.paso5_validacion_higienica(df_pl)

        # Precio resolución 017 calculado y diferencia
        print("\n🔄 Calculando precio resolución 017 calculado...")
        col_bonif_voluntaria = COLUMNAS['BONIF_VOLUNTARIA']
        col_resolucion_017   = COLUMNAS['PRECIO_RESOLUCION_017']
        col_cert_tuberc      = COLUMNAS['CERT_TUBERCULOSIS']
        col_cert_bruce       = COLUMNAS['CERT_BRUCELOSIS']
        col_cert_bpg         = COLUMNAS['CERT_BPG']

        def _safe(col: str) -> pl.Expr:
            """Devuelve la columna como Float64 rellenando nulos con 0."""
            return pl.col(col).cast(pl.Float64, strict=False).fill_null(0.0)

        def _safe_abs(col: str) -> pl.Expr:
            """Devuelve valor absoluto (nulos → 0)."""
            return pl.col(col).cast(pl.Float64, strict=False).fill_null(0.0).abs()

        def _safe_abs_opt(col: str, df: pl.DataFrame) -> pl.Expr:
            """_safe_abs si la columna existe, 0 si no."""
            return _safe_abs(col) if col in df.columns else pl.lit(0.0)

        def _cert_14_5(col: str, df: pl.DataFrame) -> pl.Expr:
            """Si la columna existe y su valor != 0, suma 14.5; si es 0 o nulo, suma 0."""
            if col not in df.columns:
                return pl.lit(0.0)
            return pl.when(
                pl.col(col).cast(pl.Float64, strict=False).fill_null(0.0) != 0.0
            ).then(pl.lit(14.5)).otherwise(pl.lit(0.0))

        if 'PRECIO_CONCEPTO_CALCULADO' not in df_pl.columns:
            print("   ⚠ No se pudo calcular precio resolucion 017 calculado: falta PRECIO_CONCEPTO_CALCULADO")
        else:
            col_concepto = COLUMNAS['CONCEPTO_PAGO']
            es_ppn = pl.col(col_concepto).cast(pl.Utf8).map_elements(_es_ppn, return_dtype=pl.Boolean).fill_null(False)

            # Fórmula PPN: PRECIO_CONCEPTO_CALCULADO + |BONIFICACION_VOLUNTARIA|
            precio_ppn_expr = (
                _safe('PRECIO_CONCEPTO_CALCULADO') +
                _safe_abs_opt(col_bonif_voluntaria, df_pl)
            )

            # Fórmula no-PPN: fórmula completa con UFC, transporte y certificaciones
            if all(c in df_pl.columns for c in ['BONIFICACION_UFC_NORMA', 'TARIFA TRANSPORTE CALCULADO']):
                precio_no_ppn_expr = (
                    _safe('PRECIO_CONCEPTO_CALCULADO') +
                    _safe('BONIFICACION_UFC_NORMA') -
                    _safe('TARIFA TRANSPORTE CALCULADO') +
                    _safe_abs_opt(col_bonif_voluntaria, df_pl) +
                    _cert_14_5(col_cert_tuberc,         df_pl) +
                    _cert_14_5(col_cert_bruce,          df_pl) +
                    _cert_14_5(col_cert_bpg,            df_pl)
                )
            else:
                cols_faltantes_noppn = [c for c in ['BONIFICACION_UFC_NORMA', 'TARIFA TRANSPORTE CALCULADO']
                                        if c not in df_pl.columns]
                print(f"   ⚠ Columnas faltantes para precio R017 (no-PPN): {cols_faltantes_noppn}")
                precio_no_ppn_expr = precio_ppn_expr

            precio_r017_expr = (
                pl.when(es_ppn)
                  .then(precio_ppn_expr)
                  .otherwise(precio_no_ppn_expr)
            )

            df_pl = df_pl.with_columns([
                precio_r017_expr.round(1).alias('precio resolucion 017 calculado'),
            ])
            if col_resolucion_017 in df_pl.columns:
                df_pl = df_pl.with_columns([
                    (_safe(col_resolucion_017) -
                     _safe('precio resolucion 017 calculado'))
                    .round(1)
                    .alias('diferencias precios resolucion 017'),
                ])
            print("   ✓ precio resolucion 017 calculado y diferencias calculados")

            # -----------------------------------------------------------------
            # precio regulado calculado: igual que precio R017 pero SIN bonif. voluntaria
            # -----------------------------------------------------------------
            precio_regulado_ppn_expr = _safe('PRECIO_CONCEPTO_CALCULADO')

            if all(c in df_pl.columns for c in ['BONIFICACION_UFC_NORMA', 'TARIFA TRANSPORTE CALCULADO']):
                precio_regulado_no_ppn_expr = (
                    _safe('PRECIO_CONCEPTO_CALCULADO') +
                    _safe('BONIFICACION_UFC_NORMA') -
                    _safe('TARIFA TRANSPORTE CALCULADO') +
                    _cert_14_5(col_cert_tuberc, df_pl) +
                    _cert_14_5(col_cert_bruce,  df_pl) +
                    _cert_14_5(col_cert_bpg,    df_pl)
                )
            else:
                precio_regulado_no_ppn_expr = precio_regulado_ppn_expr

            precio_regulado_expr = (
                pl.when(es_ppn)
                  .then(precio_regulado_ppn_expr)
                  .otherwise(precio_regulado_no_ppn_expr)
            )
            df_pl = df_pl.with_columns([
                precio_regulado_expr.round(1).alias('precio regulado calculado'),
            ])
            print("   ✓ precio regulado calculado calculado")

            # -----------------------------------------------------------------
            # precio regulado crudo:
            #   PPN    → PRECIO_RESOLUCION_017 - BONIFICACIONES_VOLUNTARIAS
            #   no-PPN → PRECIO_PAGADO_CALIDAD + BONIF_HIGIENICA - DESC_TRANSPORTE
            #            + CERT_TUBERCULOSIS + CERT_BRUCELOSIS + CERT_BPG
            # -----------------------------------------------------------------
            col_precio_pagado   = COLUMNAS['PRECIO_PAGADO_CALIDAD']
            col_bonif_higienica = COLUMNAS['BONIF_HIGIENICA']
            col_desc_transp     = COLUMNAS['DESCUENTO_TRANSPORTE']
            cols_crudo_req      = [col_precio_pagado, col_bonif_higienica, col_desc_transp]
            if all(c in df_pl.columns for c in cols_crudo_req):
                crudo_ppn_expr = (
                    _safe(col_resolucion_017) -
                    _safe(col_bonif_voluntaria) if col_bonif_voluntaria in df_pl.columns
                    else _safe(col_resolucion_017)
                )
                crudo_no_ppn_expr = (
                    _safe(col_precio_pagado) +
                    _safe(col_bonif_higienica) -
                    _safe(col_desc_transp) +
                    _safe_abs_opt(col_cert_tuberc, df_pl) +
                    _safe_abs_opt(col_cert_bruce,  df_pl) +
                    _safe_abs_opt(col_cert_bpg,    df_pl)
                )
                precio_regulado_crudo_expr = (
                    pl.when(es_ppn)
                      .then(crudo_ppn_expr)
                      .otherwise(crudo_no_ppn_expr)
                )
                df_pl = df_pl.with_columns([
                    precio_regulado_crudo_expr.round(1).alias('precio regulado crudo'),
                ])
                df_pl = df_pl.with_columns([
                    (_safe('precio regulado crudo') - _safe('precio regulado calculado'))
                    .round(1)
                    .alias('diferencia precio regulado'),
                ])
                print("   ✓ precio regulado crudo y diferencia precio regulado calculados")
            else:
                cols_faltantes = [c for c in cols_crudo_req if c not in df_pl.columns]
                print(f"   ⚠ Columnas faltantes para precio regulado crudo: {cols_faltantes}")

        # -----------------------------------------------------------------
        # diagnostico liquidacion: resumen por fila de las validaciones que
        # fallaron (vacío → 'OK'; sin comparaciones posibles → 'SIN DATOS')
        # -----------------------------------------------------------------
        print("\n🔄 Generando diagnóstico de liquidación por fila...")

        def _num_col(col: str) -> pl.Expr:
            return pl.col(col).cast(pl.Float64, strict=False)

        def _etiqueta_dif(col_dif: str, etiqueta_base: str) -> pl.Expr:
            """Etiqueta del diagnóstico para columnas de diferencia de precio:
            - diferencia POSITIVA (la planta liquidó de más): sugiere aumentar las
              bonificaciones voluntarias hasta cuadrar el valor esperado.
            - diferencia NEGATIVA (liquidó de menos): se marca el error normal.
            """
            return (
                pl.when(_num_col(col_dif) > TOLERANCIA_DIF_PRECIO)
                  .then(pl.lit(f'{etiqueta_base}: AUMENTAR BONIF. VOLUNTARIAS'))
                  .otherwise(pl.lit(etiqueta_base))
            )

        # (condición_de_falla, etiqueta_expr, hay_dato_para_validar)
        validaciones = []
        if 'comparacion precios concepto' in df_pl.columns:
            validaciones.append((
                _num_col('comparacion precios concepto').abs() > TOLERANCIA_DIF_PRECIO,
                pl.lit('PRECIO COMPOSICIONAL'),
                pl.col('comparacion precios concepto').is_not_null(),
            ))
        if 'diagnostico transporte' in df_pl.columns:
            validaciones.append((
                pl.col('diagnostico transporte').is_in(['descontó de más', 'descontó de menos', 'no descontó']),
                pl.lit('TRANSPORTE'),
                ~pl.col('diagnostico transporte').is_in(['SIN DATOS', NO_APLICA_PPN]),
            ))
        if 'COMPARACION_BONIF_UFC' in df_pl.columns:
            validaciones.append((
                pl.col('COMPARACION_BONIF_UFC').is_in(
                    ['bonificó mas', 'bonificó menos', 'descontó mas', 'descontó menos', 'no descontó']),
                pl.lit('BONIF HIGIÉNICA'),
                ~pl.col('COMPARACION_BONIF_UFC').is_in(['SIN DATOS', 'ERROR', NO_APLICA_PPN]),
            ))
        if 'diferencias precios resolucion 017' in df_pl.columns:
            validaciones.append((
                _num_col('diferencias precios resolucion 017').abs() > TOLERANCIA_DIF_PRECIO,
                _etiqueta_dif('diferencias precios resolucion 017', 'PRECIO R017'),
                pl.col('diferencias precios resolucion 017').is_not_null(),
            ))
        if 'diferencia precio regulado' in df_pl.columns:
            validaciones.append((
                _num_col('diferencia precio regulado').abs() > TOLERANCIA_DIF_PRECIO,
                _etiqueta_dif('diferencia precio regulado', 'PRECIO REGULADO'),
                pl.col('diferencia precio regulado').is_not_null(),
            ))
        if 'alerta datos calidad' in df_pl.columns:
            # En filas PPN la única alerta posible es la de resultados de laboratorio
            alerta_ppn_lab = (pl.col('alerta datos calidad') == pl.lit(ALERTA_PPN_CON_LABORATORIO)).fill_null(False)
            validaciones.append((
                alerta_ppn_lab,
                pl.lit(ALERTA_PPN_CON_LABORATORIO),
                pl.lit(False),
            ))
            validaciones.append((
                pl.col('alerta datos calidad').is_not_null() & ~alerta_ppn_lab,
                pl.lit('DATOS CALIDAD'),
                pl.lit(False),  # una alerta no cuenta como comparación con datos
            ))

        if validaciones:
            diag_expr = pl.lit('')
            hay_datos = pl.lit(False)
            for condicion, etiqueta_expr, con_datos in validaciones:
                condicion = condicion.fill_null(False)
                diag_expr = (
                    pl.when(condicion & (diag_expr == pl.lit(''))).then(etiqueta_expr)
                      .when(condicion).then(diag_expr + pl.lit('; ') + etiqueta_expr)
                      .otherwise(diag_expr)
                )
                hay_datos = hay_datos | con_datos.fill_null(False)

            df_pl = df_pl.with_columns([
                pl.when(diag_expr != pl.lit('')).then(diag_expr)
                  .when(hay_datos).then(pl.lit('OK'))
                  .otherwise(pl.lit('SIN DATOS PARA VALIDAR'))
                  .alias('diagnostico liquidacion')
            ])
            print("   ✓ diagnostico liquidacion creado")

        # Corrección TIPO DE PROVEEDOR FINAL según CORECCION TIPO DE PROVEEDOR (acopio)
        # Regla:
        #   consolidado ya dice AGENTE COMPRADOR → se conserva (el proveedor es una
        #     empresa que también reporta como comprador con litros > 0; el consolidado
        #     ya empareja el NIT con y sin dígito de verificación)
        #   acopio DIRECTO   → DIRECTO
        #   acopio INDIRECTO → INDIRECTO
        #   acopio con cualquier otro valor (Centro de Acopio, Planta de proceso, etc.) → AGENTE COMPRADOR
        #   acopio nulo/vacío/(EN BLANCO) → se conserva TIPO DE PROVEEDOR FINAL de liquidación
        #     (el calculado en el consolidado, no el TIPO DE PROVEEDOR que reporta la empresa)
        col_correccion = 'CORECCION TIPO DE PROVEEDOR'
        col_tipo_final = 'TIPO DE PROVEEDOR FINAL'
        if col_correccion in df_pl.columns and col_tipo_final in df_pl.columns:
            correccion_upper = pl.col(col_correccion).cast(pl.Utf8).str.strip_chars().str.to_uppercase()
            acopio_con_valor = (
                correccion_upper.is_not_null() &
                (correccion_upper != pl.lit('')) &
                (correccion_upper != pl.lit('(EN BLANCO)'))
            )

            fallback_expr = pl.col(col_tipo_final)

            consolidado_agente = (
                pl.col(col_tipo_final).cast(pl.Utf8).str.strip_chars().str.to_uppercase()
                == pl.lit('AGENTE COMPRADOR')
            ).fill_null(False)

            df_pl = df_pl.with_columns([
                pl.when(consolidado_agente)
                .then(pl.lit('AGENTE COMPRADOR'))
                .when(correccion_upper == pl.lit('DIRECTO'))
                .then(pl.lit('DIRECTO'))
                .when(correccion_upper == pl.lit('INDIRECTO'))
                .then(pl.lit('INDIRECTO'))
                .when(acopio_con_valor)
                .then(pl.lit('AGENTE COMPRADOR'))
                .otherwise(fallback_expr)
                .alias(col_tipo_final)
            ])
            print("   ✓ TIPO DE PROVEEDOR FINAL corregido: AGENTE COMPRADOR del consolidado respetado; DIRECTO/INDIRECTO de acopio respetados; acopio vacío → TIPO DE PROVEEDOR FINAL de liquidación")

        # Paso 6: Auditoría
        df_pl = self.paso6_auditoria(df_pl)

        # Convertir de vuelta a Pandas
        df_procesado = df_pl.to_pandas()

        print("   ✓ Lógica de negocio aplicada")

        return df_procesado

    def paso0_periodo_tarifario(self, df: pl.DataFrame) -> pl.DataFrame:
        """
        PASO 0: Determinar el período tarifario (marzo–febrero) de cada registro
        y con ello el archivo regionesYYYY.xlsx que se usará para liquidar
        (precios gramo, tarifas de transporte, bonificación UFC, región).
        """
        print("\n🔄 PASO 0: Identificando período tarifario por registro...")

        anios_tarifarios = []
        configs_usadas = []
        sin_periodo = 0

        for fila in df.iter_rows(named=True):
            mes, anio = _mes_anio_de_fila(fila)
            if mes is None:
                sin_periodo += 1
                anio_tar = None
            else:
                anio_tar = GestorConfiguraciones.anio_tarifario(mes, anio)
            _, etiqueta = self.gestor.resolver_anio(anio_tar)
            anios_tarifarios.append(anio_tar)
            configs_usadas.append(etiqueta)

        df = df.with_columns([
            pl.Series('ANIO_TARIFARIO', anios_tarifarios, dtype=pl.Int64),
            pl.Series('CONFIG_TARIFARIA_USADA', configs_usadas, dtype=pl.Utf8),
        ])

        conteo = df.group_by('CONFIG_TARIFARIA_USADA').len().sort('CONFIG_TARIFARIA_USADA')
        print("   ✓ Configuración tarifaria por registro:")
        for fila in conteo.iter_rows(named=True):
            print(f"     - {fila['CONFIG_TARIFARIA_USADA']}: {fila['len']:,} registros")

        # Dejar constancia en el resumen de sustituciones y períodos no identificados
        for fila in conteo.iter_rows(named=True):
            etiqueta = fila['CONFIG_TARIFARIA_USADA']
            if 'falta regiones' in etiqueta:
                self.errores.append({
                    'Fila': '',
                    'Tipo_Error': 'CONFIG_PERIODO_SUSTITUIDA',
                    'Detalle': f"{fila['len']} registro(s) liquidados con {etiqueta}"
                })
        if sin_periodo:
            self.errores.append({
                'Fila': '',
                'Tipo_Error': 'PERIODO_NO_IDENTIFICADO',
                'Detalle': (f"{sin_periodo} registro(s) sin período de reporte identificable; "
                            f"se liquidaron con la configuración más reciente")
            })

        return df

    def paso1_region_volumen(self, df: pl.DataFrame) -> pl.DataFrame:
        """PASO 1: Calcular REGION_CALCULADA y VOLUMEN_FINAL"""
        print("\n🔄 PASO 1: Calculando Región y Volumen...")

        columnas_disponibles = df.columns

        # Departamento y Municipio usado (fallback independiente)
        # NO modificar columnas originales, solo crear DEPARTAMENTO_USADO y MUNICIPIO_USADO
        if COLUMNAS['DEPT_ACOPIO'] in columnas_disponibles and COLUMNAS['DEPT_LIQUIDACION'] in columnas_disponibles:
            # Validar cada campo de acopio por separado antes de preferirlo
            condicion_depto_acopio = _valor_texto_valido_polars(COLUMNAS['DEPT_ACOPIO'])
            condicion_muni_acopio = (
                _valor_texto_valido_polars(COLUMNAS['MUNI_ACOPIO'])
                if COLUMNAS['MUNI_ACOPIO'] in columnas_disponibles
                else pl.lit(False)
            )

            # Crear DEPARTAMENTO_USADO con fallback (sin modificar columnas originales)
            df = df.with_columns([
                pl.when(condicion_depto_acopio)
                .then(pl.col(COLUMNAS['DEPT_ACOPIO']))
                .otherwise(pl.col(COLUMNAS['DEPT_LIQUIDACION']))
                .alias('DEPARTAMENTO_USADO')
            ])

            # Crear MUNICIPIO_USADO con fallback propio (sin modificar columnas originales)
            if COLUMNAS['MUNI_ACOPIO'] in columnas_disponibles and COLUMNAS['MUNI_LIQUIDACION'] in columnas_disponibles:
                df = df.with_columns([
                    pl.when(condicion_muni_acopio)
                    .then(pl.col(COLUMNAS['MUNI_ACOPIO']))
                    .otherwise(pl.col(COLUMNAS['MUNI_LIQUIDACION']))
                    .alias('MUNICIPIO_USADO')
                ])

        elif COLUMNAS['DEPT_ACOPIO'] in columnas_disponibles:
            columnas_a_crear = [
                pl.col(COLUMNAS['DEPT_ACOPIO']).alias('DEPARTAMENTO_USADO')
            ]
            if COLUMNAS['MUNI_ACOPIO'] in columnas_disponibles:
                columnas_a_crear.append(pl.col(COLUMNAS['MUNI_ACOPIO']).alias('MUNICIPIO_USADO'))
            df = df.with_columns(columnas_a_crear)

        elif COLUMNAS['DEPT_LIQUIDACION'] in columnas_disponibles:
            columnas_a_crear = [
                pl.col(COLUMNAS['DEPT_LIQUIDACION']).alias('DEPARTAMENTO_USADO')
            ]
            if COLUMNAS['MUNI_LIQUIDACION'] in columnas_disponibles:
                columnas_a_crear.append(pl.col(COLUMNAS['MUNI_LIQUIDACION']).alias('MUNICIPIO_USADO'))
            df = df.with_columns(columnas_a_crear)

        else:
            raise ValueError("❌ No se encontraron columnas de departamento")

        # Calcular región con fallback por ubicación de la planta:
        #   1. Si DEPARTAMENTO_USADO / MUNICIPIO_USADO quedaron vacíos, se completan
        #      con la ubicación de la planta que reporta (DIVIPOLA del nombre del archivo).
        #   2. Si el departamento reportado no clasifica en Región 1/2 (ej. mal escrito),
        #      la región se toma del departamento de la planta.
        # La columna UBICACION_ORIGEN indica cuándo se usó la planta ('PLANTA (DIVIPOLA)').
        n_filas = df.height
        deptos_usados = df['DEPARTAMENTO_USADO'].to_list()
        tiene_muni = 'MUNICIPIO_USADO' in df.columns
        munis_usados = df['MUNICIPIO_USADO'].to_list() if tiene_muni else [None] * n_filas
        divipolas = df['Extracted_divipola'].to_list() if 'Extracted_divipola' in df.columns else [None] * n_filas
        claves = df['CLAVE_MERGE'].to_list() if 'CLAVE_MERGE' in df.columns else [None] * n_filas
        anios_tar = df['ANIO_TARIFARIO'].to_list() if 'ANIO_TARIFARIO' in df.columns else [None] * n_filas

        regiones = []
        origenes = []
        deptos_planta_sin_region = set()

        for i in range(n_filas):
            depto = deptos_usados[i]
            origen = 'REPORTADO'
            cfg = self.gestor.obtener(anios_tar[i])

            depto_planta, muni_planta = cfg.ubicacion_planta(divipolas[i], claves[i])

            # Completar departamento/municipio vacíos con la ubicación de la planta
            if _es_valor_texto_vacio(depto) and depto_planta:
                depto = depto_planta
                deptos_usados[i] = depto_planta
                origen = 'PLANTA (DIVIPOLA)'
            if tiene_muni and _es_valor_texto_vacio(munis_usados[i]) and muni_planta:
                munis_usados[i] = muni_planta
                origen = 'PLANTA (DIVIPOLA)'

            region = cfg.obtener_region(depto)

            # Si el departamento reportado no clasifica, usar el de la planta
            if region == 'SIN CLASIFICAR' and depto_planta:
                region_planta = cfg.obtener_region(depto_planta)
                if region_planta != 'SIN CLASIFICAR':
                    region = region_planta
                    origen = 'PLANTA (DIVIPOLA)'
                else:
                    deptos_planta_sin_region.add(str(depto_planta))

            regiones.append(region)
            origenes.append(origen)

        df = df.with_columns([
            pl.Series('DEPARTAMENTO_USADO', deptos_usados),
            pl.Series('REGION_CALCULADA', regiones),
            pl.Series('UBICACION_ORIGEN', origenes),
        ])
        if tiene_muni:
            df = df.with_columns([pl.Series('MUNICIPIO_USADO', munis_usados)])

        usos_planta = sum(1 for o in origenes if o != 'REPORTADO')
        if usos_planta:
            print(f"   ✓ {usos_planta:,} registro(s) completados/clasificados con la ubicación de la planta (DIVIPOLA)")
        if deptos_planta_sin_region:
            print("   ⚠ Departamentos de planta sin región en DEPARTAMENTOS_REGIONES: "
                  + ", ".join(sorted(deptos_planta_sin_region)))

        # Volumen final (fallback)
        if COLUMNAS['VOL_ACOPIO'] in columnas_disponibles and COLUMNAS['VOL_LIQUIDACION'] in columnas_disponibles:
            df = df.with_columns([
                pl.when(pl.col(COLUMNAS['VOL_ACOPIO']).is_not_null())
                .then(pl.col(COLUMNAS['VOL_ACOPIO']))
                .otherwise(pl.col(COLUMNAS['VOL_LIQUIDACION']))
                .alias('VOLUMEN_FINAL')
            ])
        elif COLUMNAS['VOL_ACOPIO'] in columnas_disponibles:
            df = df.with_columns([
                pl.col(COLUMNAS['VOL_ACOPIO']).alias('VOLUMEN_FINAL')
            ])
        elif COLUMNAS['VOL_LIQUIDACION'] in columnas_disponibles:
            df = df.with_columns([
                pl.col(COLUMNAS['VOL_LIQUIDACION']).alias('VOLUMEN_FINAL')
            ])

        conteo_regiones = df.group_by('REGION_CALCULADA').len()
        print("   ✓ Regiones calculadas:")
        for fila in conteo_regiones.iter_rows(named=True):
            print(f"     - {fila['REGION_CALCULADA']}: {fila['len']:,} registros")

        # Diferencia de volumen: Acopio - Liquidación (con signo)
        # Para no-match, el lado faltante queda null y el resultado también es null.
        col_acopio = COLUMNAS['VOL_ACOPIO']
        col_liq    = COLUMNAS['VOL_LIQUIDACION']
        if col_acopio in df.columns and col_liq in df.columns:
            df = df.with_columns([
                (pl.col(col_acopio).cast(pl.Float64, strict=False) -
                 pl.col(col_liq).cast(pl.Float64, strict=False))
                .alias('diferencia_vol')
            ])
            print(f"   ✓ diferencia_vol calculada ({col_acopio} - {col_liq})")

        return df

    def paso1_5_columnas_multiplicadas(self, df: pl.DataFrame) -> pl.DataFrame:
        """PASO 1.5: Crear columnas multiplicadas por VOLUMEN_FINAL"""
        print("\n🔄 PASO 1.5: Creando columnas multiplicadas por VOLUMEN_FINAL...")

        # Lista de columnas a multiplicar por VOLUMEN_FINAL
        columnas_a_multiplicar = [
            COLUMNAS['PROTEINA'],
            COLUMNAS['GRASA'],
            COLUMNAS['SOLIDOS'],
            COLUMNAS['UFC'],
            COLUMNAS['RCS'],
            COLUMNAS['CERT_TUBERCULOSIS'],
            COLUMNAS['CERT_BRUCELOSIS'],
            COLUMNAS['CERT_BPG'],
            COLUMNAS['BONIF_FRIO'],
            COLUMNAS['BONIF_HIGIENICA'],
            COLUMNAS['BONIF_VOLUNTARIA'],
            COLUMNAS['DESCUENTO_TRANSPORTE'],
            COLUMNAS['PRECIO_PAGADO_CALIDAD'],
            COLUMNAS['PRECIO_RESOLUCION_017'],
        ]

        # Verificar que VOLUMEN_FINAL existe
        if 'VOLUMEN_FINAL' not in df.columns:
            print("   ⚠ Columna VOLUMEN_FINAL no encontrada. Saltando paso...")
            return df

        columnas_disponibles = df.columns
        columnas_creadas = []

        for columna in columnas_a_multiplicar:
            if columna in columnas_disponibles:
                nombre_nueva_columna = f"{columna}_MULTIPLICADO"

                # Crear la nueva columna: VOLUMEN_FINAL * columna
                # Reemplazar nulos con 0
                df = df.with_columns([
                    (
                        pl.col('VOLUMEN_FINAL').fill_null(0) *
                        pl.col(columna).fill_null(0)
                    ).round(4).alias(nombre_nueva_columna)
                ])

                columnas_creadas.append(nombre_nueva_columna)
            else:
                print(f"   ⚠ Columna '{columna}' no encontrada en el DataFrame")

        # Reordenar columnas para que las nuevas columnas aparezcan después de VOLUMEN_FINAL
        if columnas_creadas:
            # Obtener todas las columnas
            todas_columnas = df.columns

            # Encontrar el índice de VOLUMEN_FINAL
            idx_volumen_final = todas_columnas.index('VOLUMEN_FINAL')

            # Separar columnas: antes de VOLUMEN_FINAL, VOLUMEN_FINAL, columnas nuevas, resto
            columnas_antes = todas_columnas[:idx_volumen_final + 1]  # Incluye VOLUMEN_FINAL
            columnas_despues = [col for col in todas_columnas[idx_volumen_final + 1:] if col not in columnas_creadas]

            # Nuevo orden: columnas_antes + columnas_creadas + columnas_despues
            nuevo_orden = columnas_antes + columnas_creadas + columnas_despues

            df = df.select(nuevo_orden)

        print(f"   ✓ {len(columnas_creadas)} columnas multiplicadas creadas")
        print(f"   ✓ Columnas ubicadas después de VOLUMEN_FINAL")

        return df

    def paso2_precio_concepto(self, df: pl.DataFrame) -> pl.DataFrame:
        """PASO 2: Calcular PRECIO_CONCEPTO_CALCULADO y columnas de detalle por concepto"""
        print("\n🔄 PASO 2: Calculando Precio según Concepto de Pago...")

        precios_calculados = []
        errores_precio = []

        # Columnas de diagnóstico (None cuando el concepto no aplica)
        col_precio_promedio_nacional   = []
        col_pct_solidos_implicito      = []
        col_dif_pct_solidos            = []
        col_diagnostico_region         = []
        col_alerta_calidad             = []

        # Columnas de detalle por concepto (None cuando el concepto no aplica)
        col_prot_multiplicacion        = []
        col_precio_gramo_proteina      = []
        col_grasa_multiplicacion       = []
        col_precio_gramo_grasa         = []
        col_solidos_multiplicacion     = []
        col_precio_gramo_solidos       = []

        conceptos_no_reconocidos = []

        for idx, fila in enumerate(df.iter_rows(named=True)):
            concepto_original = str(fila.get(COLUMNAS['CONCEPTO_PAGO'], ''))
            concepto = _normalizar_concepto(concepto_original)
            region = fila['REGION_CALCULADA']
            cfg = self.gestor.obtener(fila.get('ANIO_TARIFARIO'))
            precio = None

            # Inicializar diagnóstico de esta fila en None
            ppn = None
            pct_solidos_implicito = None
            dif_pct_solidos = None
            diagnostico_region = None
            alertas_calidad = []
            precio_region_alterna = None
            es_composicional = False

            # Detalle por concepto de esta fila
            prot_mult = None; p_gramo_prot = None
            grasa_mult = None; p_gramo_grasa = None
            sol_mult = None;   p_gramo_sol = None

            concepto_reconocido = False

            # CASO A: Precio Promedio Nacional
            # No se calcula nada con los % de calidad; solo se reporta si la fila
            # trae resultados de laboratorio (proteína, grasa, sólidos, UFC o RCS ≠ 0)
            es_ppn = 'PRECIO PROMEDIO NACIONAL' in concepto
            if es_ppn:
                concepto_reconocido = True
                valores_lab = [_a_float(fila.get(COLUMNAS[c]))
                               for c in ('PROTEINA', 'GRASA', 'SOLIDOS', 'UFC', 'RCS')]
                tiene_datos_calidad = any(
                    v is not None and not pd.isna(v) and v != 0 for v in valores_lab
                )

                if tiene_datos_calidad:
                    alertas_calidad.append(ALERTA_PPN_CON_LABORATORIO)
                    errores_precio.append({
                        'Fila': idx + 1,
                        'Tipo_Error': 'PRECIO_NACIONAL_CON_CALIDAD',
                        'Detalle': f"ERROR: {ALERTA_PPN_CON_LABORATORIO}"
                    })

                periodo_reporte = fila.get('PERIODO REPORTE')
                precio = cfg.obtener_precio_promedio_nacional(periodo_reporte)
                ppn = precio

            # CASO B: Proteína y Grasa
            elif 'PROTEINA' in concepto and 'GRASA' in concepto:
                concepto_reconocido = True
                es_composicional = True
                proteina = fila.get(COLUMNAS['PROTEINA'])
                grasa    = fila.get(COLUMNAS['GRASA'])

                if not _a_float(proteina):
                    alertas_calidad.append('% PROTEÍNA VACÍO O CERO')
                if not _a_float(grasa):
                    alertas_calidad.append('% GRASA VACÍO O CERO')
                if region == "SIN CLASIFICAR":
                    alertas_calidad.append('REGIÓN SIN CLASIFICAR')

                if proteina and grasa and region != "SIN CLASIFICAR":
                    p_gramo_prot  = cfg.obtener_precio_gramo('PROTEÍNA',   region)
                    p_gramo_grasa = cfg.obtener_precio_gramo('GRASA',      region)

                    if p_gramo_prot and p_gramo_grasa:
                        prot_mult  = proteina * FACTOR_CONVERSION
                        grasa_mult = grasa    * FACTOR_CONVERSION
                        precio = (prot_mult * p_gramo_prot) + \
                                 (grasa_mult * p_gramo_grasa)

                    # Precio que resultaría con las tarifas de la otra región
                    # (para detectar plantas que liquidaron con la región equivocada)
                    if region in ("Region 1", "Region 2"):
                        region_alterna = "Region 2" if region == "Region 1" else "Region 1"
                        p_prot_alt  = cfg.obtener_precio_gramo('PROTEÍNA', region_alterna)
                        p_grasa_alt = cfg.obtener_precio_gramo('GRASA',    region_alterna)
                        if p_prot_alt and p_grasa_alt:
                            precio_region_alterna = (proteina * FACTOR_CONVERSION * p_prot_alt) + \
                                                    (grasa    * FACTOR_CONVERSION * p_grasa_alt)

            # CASO C: Sólidos Totales
            elif 'SOLIDOS TOTALES' in concepto:
                concepto_reconocido = True
                es_composicional = True
                solidos = fila.get(COLUMNAS['SOLIDOS'])

                if not _a_float(solidos):
                    alertas_calidad.append('% SÓLIDOS VACÍO O CERO')
                if region == "SIN CLASIFICAR":
                    alertas_calidad.append('REGIÓN SIN CLASIFICAR')

                if solidos and region != "SIN CLASIFICAR":
                    p_gramo_sol = cfg.obtener_precio_gramo('SÓLIDOS TOTALES', region)

                    if p_gramo_sol:
                        sol_mult = solidos * FACTOR_CONVERSION
                        precio   = sol_mult * p_gramo_sol

                        # % de sólidos que la planta usó implícitamente, despejado
                        # del precio que pagó: PRECIO = % × 10.32 × $/gramo
                        precio_pagado = _a_float(fila.get(COLUMNAS['PRECIO_PAGADO_CALIDAD']))
                        if precio_pagado:
                            pct_solidos_implicito = round(precio_pagado / (FACTOR_CONVERSION * p_gramo_sol), 3)
                            dif_pct_solidos = round(solidos - pct_solidos_implicito, 3)

                    # Precio que resultaría con las tarifas de la otra región
                    if region in ("Region 1", "Region 2"):
                        region_alterna = "Region 2" if region == "Region 1" else "Region 1"
                        p_sol_alt = cfg.obtener_precio_gramo('SÓLIDOS TOTALES', region_alterna)
                        if p_sol_alt:
                            precio_region_alterna = solidos * FACTOR_CONVERSION * p_sol_alt

            if not concepto_reconocido and concepto_original.strip():
                conceptos_no_reconocidos.append({
                    'Fila':              idx + 1,
                    'Concepto_Original': concepto_original.strip(),
                    'Concepto_Normalizado': concepto,
                })

            # Coherencia composicional: los sólidos totales incluyen proteína y grasa,
            # por lo que nunca pueden ser menores que su suma (no aplica a PPN)
            prot_chk  = _a_float(fila.get(COLUMNAS['PROTEINA']))
            grasa_chk = _a_float(fila.get(COLUMNAS['GRASA']))
            sol_chk   = _a_float(fila.get(COLUMNAS['SOLIDOS']))
            if not es_ppn and prot_chk and grasa_chk and sol_chk and sol_chk < (prot_chk + grasa_chk):
                alertas_calidad.append('SÓLIDOS < PROTEÍNA + GRASA')

            # ¿El precio pagado corresponde a las tarifas de la región calculada,
            # a las de la otra región, o a ninguna?
            if es_composicional and (precio is not None or precio_region_alterna is not None):
                precio_pagado_diag = _a_float(fila.get(COLUMNAS['PRECIO_PAGADO_CALIDAD']))
                if precio_pagado_diag is not None:
                    if precio is not None and abs(precio_pagado_diag - precio) <= TOLERANCIA_DIF_PRECIO:
                        diagnostico_region = 'coincide región calculada'
                    elif precio_region_alterna is not None and abs(precio_pagado_diag - precio_region_alterna) <= TOLERANCIA_DIF_PRECIO:
                        diagnostico_region = 'coincide la OTRA región (tarifa de región equivocada)'
                    else:
                        diagnostico_region = 'no coincide ninguna región (revisar % de calidad usados)'

            precios_calculados.append(precio)
            col_precio_promedio_nacional.append(ppn)
            col_pct_solidos_implicito.append(pct_solidos_implicito)
            col_dif_pct_solidos.append(dif_pct_solidos)
            col_diagnostico_region.append(diagnostico_region)
            col_alerta_calidad.append('; '.join(alertas_calidad) if alertas_calidad else None)
            col_prot_multiplicacion.append(prot_mult)
            col_precio_gramo_proteina.append(p_gramo_prot)
            col_grasa_multiplicacion.append(grasa_mult)
            col_precio_gramo_grasa.append(p_gramo_grasa)
            col_solidos_multiplicacion.append(sol_mult)
            col_precio_gramo_solidos.append(p_gramo_sol)

        if conceptos_no_reconocidos:
            print(f"\n   ⚠ {len(conceptos_no_reconocidos)} fila(s) con CONCEPTO DE PAGO no reconocido "
                  f"(PRECIO_CONCEPTO_CALCULADO quedará vacío):")
            vistos = {}
            for r in conceptos_no_reconocidos:
                clave = r['Concepto_Original']
                vistos[clave] = vistos.get(clave, 0) + 1
            for texto, cant in sorted(vistos.items(), key=lambda x: -x[1]):
                print(f"      • \"{texto}\"  →  {cant} fila(s)")
            print("   💡 Agrega la variante a _VARIANTES_CONCEPTO si es un valor válido.")

        df = df.with_columns([
            pl.Series('PRECIO_CONCEPTO_CALCULADO',          precios_calculados),
            pl.Series('PRECIO PROMEDIO NACIONAL',           col_precio_promedio_nacional),
            pl.Series('concepto proteina multiplicacion',   col_prot_multiplicacion),
            pl.Series('precio_gramo_proteína_región',       col_precio_gramo_proteina),
            pl.Series('concepto grasa multiplicacion',      col_grasa_multiplicacion),
            pl.Series('precio_gramo_grasa_región',          col_precio_gramo_grasa),
            pl.Series('solidos totales multiplicacion',     col_solidos_multiplicacion),
            pl.Series('precio_gramo_sólidos_región',        col_precio_gramo_solidos),
            pl.Series('% solidos implicito liquidacion',    col_pct_solidos_implicito,  dtype=pl.Float64),
            pl.Series('diferencia % solidos implicito',     col_dif_pct_solidos,        dtype=pl.Float64),
            pl.Series('diagnostico region composicional',   col_diagnostico_region,     dtype=pl.Utf8),
            pl.Series('alerta datos calidad',               col_alerta_calidad,         dtype=pl.Utf8),
        ])

        df = df.with_columns([
            pl.col('PRECIO_CONCEPTO_CALCULADO').cast(pl.Float64, strict=False).round(2).alias('PRECIO_CONCEPTO_CALCULADO'),
            # PRECIO PROMEDIO NACIONAL se muestra como valor entero (sin decimales)
            pl.col('PRECIO PROMEDIO NACIONAL').cast(pl.Float64, strict=False).round(0).alias('PRECIO PROMEDIO NACIONAL'),
        ])

        # comparacion precios concepto:
        #   Si concepto es Precio Promedio Nacional → PRECIO_RESOLUCION_017 - |BONIF_VOLUNTARIA| - PRECIO_CONCEPTO_CALCULADO
        #   Caso contrario                          → PRECIO_PAGADO_CALIDAD - PRECIO_CONCEPTO_CALCULADO
        col_precio_calidad   = COLUMNAS['PRECIO_PAGADO_CALIDAD']
        col_precio_resolucion = COLUMNAS['PRECIO_RESOLUCION_017']
        col_concepto         = COLUMNAS['CONCEPTO_PAGO']
        col_bonif_vol        = COLUMNAS['BONIF_VOLUNTARIA']
        bonif_vol_abs = (
            pl.col(col_bonif_vol).cast(pl.Float64, strict=False).fill_null(0.0).abs()
            if col_bonif_vol in df.columns else pl.lit(0.0)
        )
        if col_precio_calidad in df.columns and col_precio_resolucion in df.columns and col_concepto in df.columns:
            df = df.with_columns([
                pl.when(
                    pl.col(col_concepto).cast(pl.Utf8).map_elements(_es_ppn, return_dtype=pl.Boolean).fill_null(False)
                )
                .then(
                    pl.col(col_precio_resolucion).cast(pl.Float64, strict=False) -
                    bonif_vol_abs -
                    pl.col('PRECIO_CONCEPTO_CALCULADO').cast(pl.Float64, strict=False)
                )
                .otherwise(
                    pl.col(col_precio_calidad).cast(pl.Float64, strict=False) -
                    pl.col('PRECIO_CONCEPTO_CALCULADO').cast(pl.Float64, strict=False)
                )
                .round(2)
                .alias('comparacion precios concepto')
            ])

        print(f"   ✓ Precios calculados: {len([p for p in precios_calculados if p is not None]):,} registros")
        if errores_precio:
            print(f"   ⚠ Errores detectados: {len(errores_precio)}")
            self.errores.extend(errores_precio)

        return df

    def paso4_validacion_transporte(self, df: pl.DataFrame) -> pl.DataFrame:
        """PASO 4: Validar DESCUENTO POR TRANSPORTE"""
        print("\n🔄 PASO 4: Validando Transporte...")

        distancias_totales = []
        tarifas_transporte_calculadas = []
        diferencias_transporte = []
        diagnosticos_transporte = []
        errores_transporte = []

        for idx, fila in enumerate(df.iter_rows(named=True)):
            rango_acopio = fila.get(COLUMNAS['RANGO_KM_ACOPIO'])
            rango_planta = fila.get(COLUMNAS['RANGO_KM_PLANTA'])

            try:
                rango_acopio = float(rango_acopio) if rango_acopio and not pd.isna(rango_acopio) else 0.0
            except (ValueError, TypeError):
                rango_acopio = 0.0

            try:
                rango_planta = float(rango_planta) if rango_planta and not pd.isna(rango_planta) else 0.0
            except (ValueError, TypeError):
                rango_planta = 0.0

            distancia_total = rango_acopio + rango_planta
            distancias_totales.append(distancia_total)

            # PPN: el precio no descuenta transporte, así que no se valida
            if _es_ppn(fila.get(COLUMNAS['CONCEPTO_PAGO'])):
                tarifas_transporte_calculadas.append(None)
                diferencias_transporte.append(None)
                diagnosticos_transporte.append(NO_APLICA_PPN)
                continue

            vehiculo = fila.get('TIPO VEHICULO normalizado adoptado')

            region = fila['REGION_CALCULADA']
            tarifa_tabla = None

            if distancia_total > 0 and vehiculo and region != "SIN CLASIFICAR":
                cfg = self.gestor.obtener(fila.get('ANIO_TARIFARIO'))
                tarifa_tabla = cfg.buscar_tarifa_transporte(
                    distancia_total, vehiculo, region
                )

            tarifas_transporte_calculadas.append(tarifa_tabla)

            descuento_aplicado = fila.get(COLUMNAS['DESCUENTO_TRANSPORTE'])

            try:
                descuento_aplicado = float(descuento_aplicado) if descuento_aplicado and not pd.isna(descuento_aplicado) else None
            except (ValueError, TypeError):
                descuento_aplicado = None

            if tarifa_tabla is not None and descuento_aplicado is not None:
                if descuento_aplicado < tarifa_tabla:
                    errores_transporte.append({
                        'Fila': idx + 1,
                        'Tipo_Error': 'DESCUENTO_TRANSPORTE_INSUFICIENTE',
                        'Valor_Esperado': f">= {tarifa_tabla}",
                        'Valor_Real': descuento_aplicado,
                        'Detalle': f"Descuento ({descuento_aplicado}) menor a tarifa tabla ({tarifa_tabla})"
                    })

            # Diferencia y diagnóstico del descuento por transporte
            dif_transporte = None
            diag_transporte = "SIN DATOS"
            if tarifa_tabla is not None and descuento_aplicado is not None:
                dif_transporte = round(descuento_aplicado - tarifa_tabla, 2)
                if dif_transporte == 0:
                    diag_transporte = "correcto"
                elif dif_transporte > 0:
                    diag_transporte = "descontó de más"
                else:
                    diag_transporte = "descontó de menos"
            elif tarifa_tabla is not None:
                # Hay tarifa en tabla pero la planta no reportó descuento (o reportó 0)
                diag_transporte = "no descontó"
                dif_transporte = round(-tarifa_tabla, 2)
            elif descuento_aplicado is not None:
                diag_transporte = "descontó sin tarifa en tabla"

            diferencias_transporte.append(dif_transporte)
            diagnosticos_transporte.append(diag_transporte)

        df = df.with_columns([
            pl.Series('DISTANCIA_TOTAL_KM', distancias_totales),
            pl.Series('TARIFA TRANSPORTE CALCULADO', tarifas_transporte_calculadas),
            pl.Series('diferencia descuento transporte', diferencias_transporte, dtype=pl.Float64),
            pl.Series('diagnostico transporte', diagnosticos_transporte, dtype=pl.Utf8),
        ])

        print(f"   ✓ Distancias calculadas")
        if errores_transporte:
            print(f"   ⚠ Errores de transporte detectados: {len(errores_transporte)}")
            self.errores.extend(errores_transporte)

        return df

    def paso5_validacion_higienica(self, df: pl.DataFrame) -> pl.DataFrame:
        """PASO 5: Validar BONIFICACIONES HIGIÉNICAS y crear columnas de comparación"""
        print("\n🔄 PASO 5: Validando Bonificaciones Higiénicas...")

        # Buscar la columna de forma flexible (ignorando espacios al inicio/final)
        columna_bonif_buscada = COLUMNAS['BONIF_HIGIENICA']
        columna_bonif_real = encontrar_columna_flexible(df.columns, columna_bonif_buscada)

        if columna_bonif_real:
            print(f"   ✓ Columna encontrada: '{columna_bonif_real}'")
            if columna_bonif_real != columna_bonif_buscada:
                print(f"   ℹ Nota: Se buscaba '{columna_bonif_buscada}' pero se encontró '{columna_bonif_real}' (diferencia en espacios)")
        else:
            print(f"   ⚠ ADVERTENCIA: Columna NO encontrada en DataFrame")
            print(f"   Se buscaba: '{columna_bonif_buscada}'")
            print(f"   Columnas disponibles que contienen 'BONIF' o 'HIGIEN':")
            for col in df.columns:
                if 'BONIF' in col.upper() or 'HIGIEN' in col.upper():
                    print(f"      - '{col}'")

        errores_higienica = []
        bonificaciones_ufc_norma = []
        comparaciones_bonif_ufc = []
        diferencias_bonif_ufc = []

        # Contadores de diagnóstico más detallados
        registros_procesados = 0
        registros_con_ufc = 0
        registros_con_ufc_cero = 0
        registros_con_region = 0
        registros_sin_clasificar = 0
        registros_con_bonif_tabla = 0
        registros_bonif_tabla_none = 0
        registros_con_bonif_real = 0
        registros_bonif_real_none = 0
        registros_comparados = 0
        registros_ppn = 0

        for idx, fila in enumerate(df.iter_rows(named=True)):
            registros_procesados += 1
            ufc = fila.get(COLUMNAS['UFC'])
            region = fila.get('REGION_CALCULADA')
            # Usar la columna real encontrada (puede tener o no espacios)
            bonif_ufc_real = fila.get(columna_bonif_real) if columna_bonif_real else None
            concepto_pago = str(fila.get(COLUMNAS['CONCEPTO_PAGO'], '')).upper().strip()

            bonif_ufc_norma = None
            comparacion = "SIN DATOS"
            dif_bonif_ufc = None

            # Debug: imprimir primeras 5 filas con más detalle
            if idx < 5:
                print(f"   [DEBUG] Fila {idx + 1}:")
                print(f"      UFC={ufc} (type: {type(ufc).__name__})")
                print(f"      Region={region}")
                print(f"      Concepto_Pago={concepto_pago}")
                print(f"      Bonif_Real={bonif_ufc_real} (type: {type(bonif_ufc_real).__name__ if bonif_ufc_real is not None else 'None'})")

            # Verificar si bonif_real existe primero
            if bonif_ufc_real is not None and not pd.isna(bonif_ufc_real):
                registros_con_bonif_real += 1
            else:
                registros_bonif_real_none += 1

            # PPN: no se paga por calidad higiénica, así que no se valida la UFC
            if _es_ppn(concepto_pago):
                registros_ppn += 1
                bonificaciones_ufc_norma.append(None)
                comparaciones_bonif_ufc.append(NO_APLICA_PPN)
                diferencias_bonif_ufc.append(None)
                continue

            # Obtener bonificación UFC de la norma si hay UFC y región válidos
            # IMPORTANTE: UFC puede ser 0, y también debe procesarse
            if ufc is not None and not pd.isna(ufc):
                # Contar si es 0 o >0 (solo para diagnóstico)
                if ufc == 0:
                    registros_con_ufc_cero += 1
                else:
                    registros_con_ufc += 1

                # Procesar TODOS los valores de UFC (incluyendo 0)
                if region and region != "SIN CLASIFICAR":
                    registros_con_region += 1

                    cfg = self.gestor.obtener(fila.get('ANIO_TARIFARIO'))
                    bonif_ufc_tabla, _ = cfg.buscar_bonificacion_higienica(ufc, region)
                    bonif_ufc_norma = bonif_ufc_tabla

                    if bonif_ufc_tabla is not None:
                        registros_con_bonif_tabla += 1
                        if idx < 5:
                            print(f"      Bonif_Tabla={bonif_ufc_tabla}")
                    else:
                        registros_bonif_tabla_none += 1
                        if idx < 5:
                            print(f"      Bonif_Tabla=None (no se encontró en tabla)")

                    # Calcular comparación solo si bonif_ufc_tabla existe
                    # bonif_ufc_real puede ser 0, None, NaN, o cualquier número (incluso negativo)
                    if bonif_ufc_tabla is not None:
                        try:
                            # Verificar condiciones específicas
                            es_none = bonif_ufc_real is None
                            es_nan = pd.isna(bonif_ufc_real) if bonif_ufc_real is not None else False
                            es_vacio = bonif_ufc_real == "" if bonif_ufc_real is not None else False

                            if idx < 5:
                                print(f"      [VERIFICACIÓN] es_none={es_none}, es_nan={es_nan}, es_vacio={es_vacio}")

                            # Si es None, NaN o string vacío, no se puede comparar
                            if es_none or es_nan or es_vacio:
                                # No hay valor real, no se puede comparar
                                if idx < 5:
                                    print(f"      Comparacion='SIN DATOS' (bonif_real no válido)")
                            else:
                                # Hay valor real, realizar comparación
                                # PM = PROMEDIO MÓVIL % UFC/ML X 1000 (bonif_ufc_tabla)
                                # BN = BONIFICACION_UFC_NORMA (bonif_ufc_real)
                                bonif_real_float = float(bonif_ufc_real)
                                bonif_tabla_float = float(bonif_ufc_tabla)
                                dif_bonif_ufc = round(bonif_real_float - bonif_tabla_float, 2)

                                # Lógica de comparación según las reglas del negocio
                                if bonif_real_float == bonif_tabla_float:
                                    comparacion = "correcto"
                                elif bonif_tabla_float > 0:  # PM es positivo (bonificación)
                                    if bonif_real_float > bonif_tabla_float:
                                        comparacion = "bonificó mas"
                                    elif bonif_real_float < 0:
                                        comparacion = "descontó mas"
                                    else:  # bonif_real_float < bonif_tabla_float pero >= 0
                                        comparacion = "bonificó menos"
                                elif bonif_tabla_float < 0:  # PM es negativo (descuento)
                                    if bonif_real_float >= 0:
                                        comparacion = "no descontó"
                                    elif bonif_real_float < 0:  # Ambos negativos
                                        # Comparar valores absolutos
                                        if abs(bonif_real_float) < abs(bonif_tabla_float):
                                            comparacion = "descontó menos"
                                        else:
                                            comparacion = "descontó mas"
                                else:  # bonif_tabla_float == 0
                                    if bonif_real_float > 0:
                                        comparacion = "bonificó mas"
                                    elif bonif_real_float < 0:
                                        comparacion = "descontó mas"
                                    else:
                                        comparacion = "correcto"

                                # Registrar error si la comparación indica un problema
                                if comparacion in ["bonificó menos", "descontó mas", "descontó menos"]:
                                    errores_higienica.append({
                                        'Fila': idx + 1,
                                        'Tipo_Error': 'BONIFICACION_HIGIENICA_INCONSISTENTE',
                                        'Valor_Esperado': f"{bonif_ufc_tabla}",
                                        'Valor_Real': bonif_ufc_real,
                                        'Detalle': f"Bonificación higiénica ({bonif_ufc_real}) {comparacion} respecto a tabla ({bonif_ufc_tabla})"
                                    })

                                registros_comparados += 1
                                if idx < 5:
                                    print(f"      Comparacion={comparacion} (Real:{bonif_real_float} vs Tabla/PM:{bonif_tabla_float})")

                        except (ValueError, TypeError) as e:
                            # Debug: imprimir error de conversión
                            print(f"   ⚠ Fila {idx + 1}: Error al comparar - Real: '{bonif_ufc_real}' (type: {type(bonif_ufc_real).__name__}), Tabla: {bonif_ufc_tabla}, Error: {e}")
                            if idx < 5:
                                import traceback
                                print(f"      Traceback: {traceback.format_exc()}")
                            comparacion = "ERROR"
                    else:
                        if idx < 5:
                            print(f"      Comparacion='SIN DATOS' (bonif_tabla es None)")
                else:
                    if region == "SIN CLASIFICAR":
                        registros_sin_clasificar += 1

            bonificaciones_ufc_norma.append(bonif_ufc_norma)
            comparaciones_bonif_ufc.append(comparacion)
            diferencias_bonif_ufc.append(dif_bonif_ufc)

        # Agregar las nuevas columnas al DataFrame
        df = df.with_columns([
            pl.Series('BONIFICACION_UFC_NORMA', bonificaciones_ufc_norma),
            pl.Series('COMPARACION_BONIF_UFC', comparaciones_bonif_ufc),
            pl.Series('diferencia bonif higienica', diferencias_bonif_ufc, dtype=pl.Float64)
        ])

        # Estadísticas de comparaciones
        comparaciones_conteo = {
            'correcto': comparaciones_bonif_ufc.count('correcto'),
            'bonificó mas': comparaciones_bonif_ufc.count('bonificó mas'),
            'bonificó menos': comparaciones_bonif_ufc.count('bonificó menos'),
            'descontó mas': comparaciones_bonif_ufc.count('descontó mas'),
            'descontó menos': comparaciones_bonif_ufc.count('descontó menos'),
            'no descontó': comparaciones_bonif_ufc.count('no descontó'),
            'sin datos': comparaciones_bonif_ufc.count('SIN DATOS'),
        }

        # Estadísticas de diagnóstico detalladas
        print(f"\n   [DIAGNÓSTICO DETALLADO]")
        print(f"     - Registros procesados: {registros_procesados}")
        print(f"     - PPN (no se valida UFC): {registros_ppn}")
        print(f"     - Con UFC válido (>0): {registros_con_ufc}")
        print(f"     - Con UFC = 0: {registros_con_ufc_cero}")
        print(f"     - Con región válida: {registros_con_region}")
        print(f"     - Sin clasificar región: {registros_sin_clasificar}")
        print(f"     - Con bonif tabla encontrada: {registros_con_bonif_tabla}")
        print(f"     - Bonif tabla = None: {registros_bonif_tabla_none}")
        print(f"     - Con bonif real disponible: {registros_con_bonif_real}")
        print(f"     - Bonif real = None: {registros_bonif_real_none}")
        print(f"     - Comparaciones realizadas: {registros_comparados}")
        print(f"\n   [RESULTADOS COMPARACIONES]")
        print(f"     - Correctos: {comparaciones_conteo['correcto']}")
        print(f"     - Bonificó más: {comparaciones_conteo['bonificó mas']}")
        print(f"     - Bonificó menos: {comparaciones_conteo['bonificó menos']}")
        print(f"     - Descontó más: {comparaciones_conteo['descontó mas']}")
        print(f"     - Descontó menos: {comparaciones_conteo['descontó menos']}")
        print(f"     - No descontó: {comparaciones_conteo['no descontó']}")
        print(f"     - Sin datos: {comparaciones_conteo['sin datos']}")

        if errores_higienica:
            print(f"   ⚠ Errores higiénicos detectados: {len(errores_higienica)}")
            self.errores.extend(errores_higienica)
        else:
            print("   ✓ Validación higiénica completada")

        print(f"   ✓ Columnas creadas: BONIFICACION_UFC_NORMA, COMPARACION_BONIF_UFC")
        print(f"   ✓ Comparaciones: {comparaciones_conteo['correcto']} correctos, {comparaciones_conteo['bonificó mas']} bonificó más, {comparaciones_conteo['bonificó menos']} bonificó menos, {comparaciones_conteo['descontó mas']} descontó más, {comparaciones_conteo['descontó menos']} descontó menos, {comparaciones_conteo['no descontó']} no descontó, {comparaciones_conteo['sin datos']} sin datos")

        return df

    def paso6_auditoria(self, df: pl.DataFrame) -> pl.DataFrame:
        """PASO 6: Generar columna OBSERVACIONES"""
        print("\n🔄 PASO 6: Generando Auditoría...")

        observaciones = []
        errores_auditoria = []

        for idx, fila in enumerate(df.iter_rows(named=True)):
            obs = []

            # 1. Integridad Acopio
            destino_acopio = fila.get(COLUMNAS['DESTINO_ACOPIO'])
            destino_planta = fila.get(COLUMNAS['DESTINO_PLANTA'])

            if (not destino_acopio or pd.isna(destino_acopio)) and \
               (not destino_planta or pd.isna(destino_planta)):
                error_msg = "ERROR: Falta Destino Acopio y Destino Planta"
                obs.append(error_msg)
                errores_auditoria.append({
                    'Fila': idx + 1,
                    'Tipo_Error': 'INTEGRIDAD_DESTINOS',
                    'Detalle': error_msg
                })

            # 2. Integridad Transporte
            descuento_transp = fila.get(COLUMNAS['DESCUENTO_TRANSPORTE'])

            try:
                descuento_transp = float(descuento_transp) if descuento_transp and not pd.isna(descuento_transp) else 0.0
            except (ValueError, TypeError):
                descuento_transp = 0.0

            if descuento_transp > 0:
                columnas_transporte = [
                    COLUMNAS['DESTINO_ACOPIO'],
                    COLUMNAS['DESTINO_PLANTA'],
                    COLUMNAS['VEHICULO_ACOPIO'],
                    COLUMNAS['VEHICULO_PLANTA'],
                    COLUMNAS['RANGO_KM_ACOPIO'],
                    COLUMNAS['RANGO_KM_PLANTA'],
                ]

                columnas_faltantes = []
                for col in columnas_transporte:
                    valor = fila.get(col)
                    if not valor or pd.isna(valor):
                        columnas_faltantes.append(col)

                if columnas_faltantes:
                    error_msg = f"ERROR: Descuento de transporte > 0 pero faltan datos: {len(columnas_faltantes)} columnas"
                    obs.append(error_msg)
                    errores_auditoria.append({
                        'Fila': idx + 1,
                        'Tipo_Error': 'INTEGRIDAD_TRANSPORTE',
                        'Detalle': error_msg,
                        'Columnas_Faltantes': ', '.join(columnas_faltantes)
                    })

            # 3. Bonificación Voluntaria
            bonif_vol = fila.get(COLUMNAS['BONIF_VOLUNTARIA'])

            try:
                bonif_vol = float(bonif_vol) if bonif_vol and not pd.isna(bonif_vol) else None
            except (ValueError, TypeError):
                bonif_vol = None

            if bonif_vol is not None:
                if bonif_vol < 0:
                    error_msg = f"ERROR: Bonificación Voluntaria negativa ({bonif_vol})"
                    obs.append(error_msg)
                    errores_auditoria.append({
                        'Fila': idx + 1,
                        'Tipo_Error': 'BONIF_VOLUNTARIA_NEGATIVA',
                        'Valor_Real': bonif_vol,
                        'Detalle': error_msg
                    })
                elif bonif_vol > 3000:
                    alerta_msg = f"ALERTA: Bonificación Voluntaria alta ({bonif_vol})"
                    obs.append(alerta_msg)
                    errores_auditoria.append({
                        'Fila': idx + 1,
                        'Tipo_Error': 'BONIF_VOLUNTARIA_ALTA',
                        'Valor_Real': bonif_vol,
                        'Detalle': alerta_msg
                    })

            observaciones.append("; ".join(obs) if obs else "")

        df = df.with_columns([
            pl.Series('OBSERVACIONES', observaciones)
        ])

        if errores_auditoria:
            print(f"   ⚠ Errores/Alertas de auditoría: {len(errores_auditoria)}")
            self.errores.extend(errores_auditoria)
        else:
            print("   ✓ No se detectaron errores de auditoría")

        return df


# ============================================================================
# GENERACIÓN DE ARCHIVOS
# ============================================================================
def generar_resumen_original(df_merged):
    """Genera el resumen estadístico original"""
    print("\n📈 Generando resumen estadístico...")

    coincidencias = df_merged[df_merged['_merge'] == 'both']
    no_match_acopio = df_merged[df_merged['_merge'] == 'left_only']
    no_match_liquidacion = df_merged[df_merged['_merge'] == 'right_only']

    total_coincidencias = len(coincidencias)

    # Desglose por tipo de match (primario / secundario)
    if 'TIPO_MATCH' in df_merged.columns:
        total_primario = (coincidencias['TIPO_MATCH'] == 'primario').sum()
        total_secundario = (coincidencias['TIPO_MATCH'] == 'secundario').sum()
    else:
        total_primario = total_coincidencias
        total_secundario = 0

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

    resumen = pd.DataFrame({
        'Métrica': [
            'Total Coincidencias',
            '  → Match primario (clave exacta)',
            '  → Match secundario (clave parcial sin último segmento)',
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
            total_primario,
            total_secundario,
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
            f"{total_primario / total_coincidencias * 100:.1f}%" if total_coincidencias > 0 else 'N/A',
            f"{total_secundario / total_coincidencias * 100:.1f}%" if total_coincidencias > 0 else 'N/A',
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
    """Genera el detalle de claves sin coincidencia"""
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


EXCEL_MAX_ROWS = 1_000_000  # margen seguro bajo el límite real de 1,048,576


def _guardar_hoja_con_limite(writer, df: 'pd.DataFrame', sheet_name: str, ruta_base: str) -> list:
    """
    Escribe df en sheet_name del ExcelWriter dado.
    Si df supera EXCEL_MAX_ROWS, también guarda un CSV junto al Excel y
    devuelve lista con los paths CSV generados; de lo contrario devuelve [].
    """
    df.to_excel(writer, sheet_name=sheet_name, index=False)
    archivos_csv = []
    if len(df) > EXCEL_MAX_ROWS:
        ruta_csv = Path(ruta_base).with_suffix('') / f"{sheet_name}.csv"
        ruta_csv.parent.mkdir(parents=True, exist_ok=True)
        df.to_csv(ruta_csv, index=False, encoding='utf-8-sig')
        print(f"   ⚠ Hoja '{sheet_name}' supera {EXCEL_MAX_ROWS:,} filas → CSV adicional: {ruta_csv}")
        archivos_csv.append(str(ruta_csv))
    return archivos_csv


def generar_consolidado(df_merged, archivo_consolidado):
    """
    Genera el archivo CONSOLIDADO con Coincidencias + No_Match_Liquidacion en una sola hoja
    """
    print("\n💾 Generando archivo CONSOLIDADO...")

    # Obtener coincidencias y no_match_liquidacion
    coincidencias = df_merged[df_merged['_merge'] == 'both'].copy()
    no_match_liquidacion = df_merged[df_merged['_merge'] == 'right_only'].copy()

    # Unir ambos DataFrames
    df_consolidado = pd.concat([coincidencias, no_match_liquidacion], ignore_index=True)

    # Eliminar la columna _merge antes de guardar
    if '_merge' in df_consolidado.columns:
        df_consolidado = df_consolidado.drop(columns=['_merge'])

    # Aplicar columnas de salida (filtro + orden)
    df_consolidado = _aplicar_columnas_salida(df_consolidado)

    # El CONSOLIDADO no incluye las columnas de trazabilidad de la configuración
    # tarifaria (sí permanecen en el RESULTADO_CRUCE para auditoría).
    columnas_excluidas_consolidado = [
        '(C)UBICACION_ORIGEN',
        '(C)ANIO_TARIFARIO',
        '(C)CONFIG_TARIFARIA_USADA',
    ]
    df_consolidado = df_consolidado.drop(columns=columnas_excluidas_consolidado, errors='ignore')

    # Guardar en Excel con una sola hoja (+ CSV si supera el límite)
    with pd.ExcelWriter(archivo_consolidado, engine='openpyxl') as writer:
        _guardar_hoja_con_limite(writer, df_consolidado, 'CONSOLIDADO', archivo_consolidado)

    print(f"   ✓ Archivo guardado: {archivo_consolidado}")
    print(f"   ✓ Registros: {len(df_consolidado):,}")
    print(f"     - Coincidencias: {len(coincidencias):,}")
    print(f"     - No Match Liquidación: {len(no_match_liquidacion):,}")

    return archivo_consolidado


def guardar_resultados(df_merged, df_sin_resolucion, errores, archivo_resultado, archivo_resumen):
    """Guarda los archivos de resultado"""
    print("\n💾 Guardando archivos de resultados...")

    # Separar por tipo de match
    coincidencias = df_merged[df_merged['_merge'] == 'both'].copy()
    no_match_acopio = df_merged[df_merged['_merge'] == 'left_only'].copy()
    no_match_liquidacion = df_merged[df_merged['_merge'] == 'right_only'].copy()

    # Eliminar _merge antes de guardar
    if len(coincidencias) > 0:
        coincidencias = coincidencias.drop(columns=['_merge'])

    # Aplicar columnas de salida (filtro + orden) en todas las hojas
    coincidencias      = _aplicar_columnas_salida(coincidencias)
    no_match_acopio    = _aplicar_columnas_salida(no_match_acopio)
    no_match_liquidacion = _aplicar_columnas_salida(no_match_liquidacion)

    # ARCHIVO 1: Resultado del cruce
    with pd.ExcelWriter(archivo_resultado, engine='openpyxl') as writer:
        if len(coincidencias) > 0:
            _guardar_hoja_con_limite(writer, coincidencias, 'Coincidencias', archivo_resultado)
        else:
            pd.DataFrame({'Mensaje': ['No hay coincidencias']}).to_excel(
                writer, sheet_name='Coincidencias', index=False
            )

        if len(no_match_acopio) > 0:
            _guardar_hoja_con_limite(writer, no_match_acopio, 'No_Match_Acopio', archivo_resultado)
        else:
            pd.DataFrame({'Mensaje': ['No hay registros sin coincidencia']}).to_excel(
                writer, sheet_name='No_Match_Acopio', index=False
            )

        if len(no_match_liquidacion) > 0:
            _guardar_hoja_con_limite(writer, no_match_liquidacion, 'No_Match_Liquidacion', archivo_resultado)
        else:
            pd.DataFrame({'Mensaje': ['No hay registros sin coincidencia']}).to_excel(
                writer, sheet_name='No_Match_Liquidacion', index=False
            )

    print(f"   ✓ Archivo guardado: {archivo_resultado}")

    # ARCHIVO 2: Resumen
    resumen_general = generar_resumen_original(df_merged)
    detalle_acopio, detalle_liquidacion = generar_detalle_no_coincidencias(df_merged)

    # DataFrame de errores de validación
    if errores:
        df_errores = pd.DataFrame(errores)
    else:
        df_errores = pd.DataFrame({'Mensaje': ['No se detectaron errores']})

    with pd.ExcelWriter(archivo_resumen, engine='openpyxl') as writer:
        resumen_general.to_excel(writer, sheet_name='Resumen_General', index=False)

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
            # Agregar fila de totales al final
            total_litros_liq = df_sin_resolucion['Litros_Liquidacion'].sum() if 'Litros_Liquidacion' in df_sin_resolucion.columns else 0
            total_litros_acopio = df_sin_resolucion['Suma_Litros_Acopio'].sum() if 'Suma_Litros_Acopio' in df_sin_resolucion.columns else 0
            total_diferencia = df_sin_resolucion['Diferencia_Litros'].sum() if 'Diferencia_Litros' in df_sin_resolucion.columns else 0

            fila_total = pd.DataFrame([{
                'Clave': '*** TOTAL LITROS PERDIDOS ***',
                'Filas_en_Acopio': len(df_sin_resolucion),
                'Litros_Liquidacion': total_litros_liq,
                'Suma_Litros_Acopio': total_litros_acopio,
                'Diferencia_Litros': total_diferencia,
                'Volumenes_Acopio_Individual': '',
                'Codigo_Predio_Liquidacion': '',
                'Codigos_Predio_Acopio': ''
            }])

            df_sin_resolucion_con_total = pd.concat([df_sin_resolucion, fila_total], ignore_index=True)
            df_sin_resolucion_con_total.to_excel(writer, sheet_name='Claves_Multiples_Sin_Resolucion', index=False)
        else:
            pd.DataFrame({'Mensaje': ['No hay claves múltiples sin resolución']}).to_excel(
                writer, sheet_name='Claves_Multiples_Sin_Resolucion', index=False
            )

        # Agregar hoja de errores de validación
        df_errores.to_excel(writer, sheet_name='Errores_Validacion', index=False)

    print(f"   ✓ Archivo guardado: {archivo_resumen}")

    return archivo_resultado, archivo_resumen


# ============================================================================
# INTERFAZ DE USUARIO
# ============================================================================
class InterfazUsuario:
    def __init__(self):
        self.root = tk.Tk()
        self.root.withdraw()

    @staticmethod
    def _centrar_dialogo(ventana):
        """Centra y trae al frente un diálogo creado sobre la raíz oculta."""
        ventana.update_idletasks()
        ancho = ventana.winfo_width()
        alto = ventana.winfo_height()
        x = max((ventana.winfo_screenwidth() - ancho) // 2, 0)
        y = max((ventana.winfo_screenheight() - alto) // 3, 0)
        ventana.geometry(f"+{x}+{y}")
        ventana.lift()
        try:
            ventana.attributes("-topmost", True)
            ventana.after(700, lambda: ventana.attributes("-topmost", False))
        except tk.TclError:
            pass

    def seleccionar_fuente_datos(self):
        """Permite elegir entre el flujo tradicional de archivos y PostgreSQL."""
        resultado = {'valor': None}
        ventana = tk.Toplevel(self.root)
        ventana.title("Fuente de datos del cruce")
        ventana.resizable(False, False)

        marco = ttk.Frame(ventana, padding=18)
        marco.grid(row=0, column=0, sticky="nsew")

        ttk.Label(
            marco,
            text="¿De dónde se tomarán Liquidación y Acopio?",
            font=("Arial", 11, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=(0, 10))

        fuente = tk.StringVar(value="archivos")
        ttk.Radiobutton(
            marco,
            text="Archivos Excel o CSV",
            variable=fuente,
            value="archivos",
        ).grid(row=1, column=0, sticky="w", pady=3)
        ttk.Label(
            marco,
            text="Permite seleccionar manualmente un archivo de cada dominio.",
            foreground="#5b6770",
        ).grid(row=2, column=0, sticky="w", padx=(24, 0), pady=(0, 8))

        ttk.Radiobutton(
            marco,
            text="Base de datos",
            variable=fuente,
            value="base_datos",
        ).grid(row=3, column=0, sticky="w", pady=3)
        ttk.Label(
            marco,
            text="Consulta ambos dominios por el mismo periodo_reporte.",
            foreground="#5b6770",
        ).grid(row=4, column=0, sticky="w", padx=(24, 0), pady=(0, 12))

        botones = ttk.Frame(marco)
        botones.grid(row=5, column=0, sticky="e")

        def aceptar():
            resultado['valor'] = fuente.get()
            ventana.destroy()

        def cancelar():
            ventana.destroy()

        ttk.Button(botones, text="Cancelar", command=cancelar).pack(
            side=tk.RIGHT, padx=(8, 0)
        )
        ttk.Button(botones, text="Continuar", command=aceptar).pack(side=tk.RIGHT)

        ventana.protocol("WM_DELETE_WINDOW", cancelar)
        ventana.bind("<Return>", lambda _evento: aceptar())
        ventana.bind("<Escape>", lambda _evento: cancelar())
        self._centrar_dialogo(ventana)
        ventana.grab_set()
        ventana.wait_window()
        return resultado['valor']

    def seleccionar_periodo_base_datos(self, periodos):
        """Muestra los períodos existentes y devuelve el registro seleccionado."""
        if not periodos:
            return None

        resultado = {'valor': None}
        ventana = tk.Toplevel(self.root)
        ventana.title("Período del cruce")
        ventana.resizable(False, False)

        marco = ttk.Frame(ventana, padding=18)
        marco.grid(row=0, column=0, sticky="nsew")

        ttk.Label(
            marco,
            text="Seleccione el periodo_reporte que desea cruzar:",
            font=("Arial", 11, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=(0, 10))

        def entero_es(valor):
            return f"{int(valor):,}".replace(",", ".")

        etiquetas = [
            (
                f"{fila['periodo_reporte']}  |  "
                f"Liquidación: {entero_es(fila['registros_liquidacion'])}  |  "
                f"Acopio: {entero_es(fila['registros_acopio'])}"
            )
            for fila in periodos
        ]
        por_etiqueta = dict(zip(etiquetas, periodos))
        indice_default = next(
            (
                indice
                for indice, fila in enumerate(periodos)
                if fila['registros_liquidacion'] and fila['registros_acopio']
            ),
            0,
        )
        seleccion = tk.StringVar(value=etiquetas[indice_default])
        combo = ttk.Combobox(
            marco,
            textvariable=seleccion,
            values=etiquetas,
            state="readonly",
            width=67,
        )
        combo.grid(row=1, column=0, sticky="ew")

        ttk.Label(
            marco,
            text=(
                "Las cantidades permiten verificar que el período tenga datos "
                "en las dos tablas antes de iniciar."
            ),
            foreground="#5b6770",
            wraplength=530,
        ).grid(row=2, column=0, sticky="w", pady=(8, 14))

        botones = ttk.Frame(marco)
        botones.grid(row=3, column=0, sticky="e")

        def aceptar():
            resultado['valor'] = por_etiqueta.get(seleccion.get())
            ventana.destroy()

        def cancelar():
            ventana.destroy()

        ttk.Button(botones, text="Cancelar", command=cancelar).pack(
            side=tk.RIGHT, padx=(8, 0)
        )
        ttk.Button(botones, text="Usar período", command=aceptar).pack(side=tk.RIGHT)

        ventana.protocol("WM_DELETE_WINDOW", cancelar)
        ventana.bind("<Return>", lambda _evento: aceptar())
        ventana.bind("<Escape>", lambda _evento: cancelar())
        self._centrar_dialogo(ventana)
        combo.focus_set()
        ventana.grab_set()
        ventana.wait_window()
        return resultado['valor']

    def seleccionar_archivo(self, titulo: str) -> str:
        """Permite seleccionar un archivo Excel o CSV"""
        archivo = filedialog.askopenfilename(
            title=titulo,
            filetypes=[
                ("Archivos Excel y CSV", "*.xlsx *.xls *.csv"),
                ("Archivos Excel", "*.xlsx *.xls"),
                ("Archivos CSV", "*.csv"),
                ("Todos los archivos", "*.*"),
            ]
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

    def seleccionar_destino(self, ejemplo: str, prefijo_defecto=None):
        """Pregunta la carpeta de salida y el prefijo (mes y año) del cruce.

        Los tres archivos del cruce quedan en esa carpeta con el mismo inicio
        de nombre, por ejemplo 06_JUNIO_2026_RESULTADO_CRUCE_...xlsx
        """
        return pedir_destino(
            ejemplo,
            titulo="Salida del cruce liquidación - acopio",
            descripcion=(
                "Elija la carpeta donde quedarán los archivos del cruce "
                "(RESULTADO, CONSOLIDADO y RESUMEN) y con qué texto deben "
                "empezar sus nombres, normalmente el mes y año del período "
                "cruzado."
            ),
            clave_carpeta="cruce_liquidacion_acopio",
            prefijo_defecto=prefijo_defecto,
            parent=self.root,
        )

    def mostrar_progreso(self, total_pasos: int):
        """Crea ventana de progreso mejorada con logs"""
        ventana = tk.Toplevel()
        ventana.title("🔄 Procesamiento de Cruce de Datos")
        ventana.geometry("800x500")
        ventana.resizable(True, True)
        ventana.protocol("WM_DELETE_WINDOW", lambda: None)

        ventana.update_idletasks()
        x = (ventana.winfo_screenwidth() // 2) - (400)
        y = (ventana.winfo_screenheight() // 2) - (250)
        ventana.geometry(f"800x500+{x}+{y}")

        # Frame principal
        frame_principal = tk.Frame(ventana, bg='#f0f0f0')
        frame_principal.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Título
        label = tk.Label(frame_principal, text="🔄 Procesando cruce de datos...",
                        font=('Arial', 14, 'bold'), bg='#f0f0f0', fg='#2c3e50')
        label.pack(pady=(0, 10))

        # Frame para barra de progreso y porcentaje
        frame_progreso = tk.Frame(frame_principal, bg='#f0f0f0')
        frame_progreso.pack(fill=tk.X, pady=(0, 5))

        # Barra de progreso
        barra = ttk.Progressbar(frame_progreso, length=700, mode="determinate")
        barra.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        barra["maximum"] = total_pasos

        # Porcentaje
        label_porcentaje = tk.Label(frame_progreso, text="0%", font=('Arial', 11, 'bold'),
                                    bg='#f0f0f0', fg='#27ae60', width=6)
        label_porcentaje.pack(side=tk.RIGHT)

        # Paso actual
        label_detalle = tk.Label(frame_principal, text="Preparando...",
                                font=('Arial', 10), bg='#f0f0f0', fg='#34495e')
        label_detalle.pack(pady=(5, 5))

        # Frame para tiempo
        frame_tiempo = tk.Frame(frame_principal, bg='#f0f0f0')
        frame_tiempo.pack(fill=tk.X, pady=(0, 10))

        label_tiempo = tk.Label(frame_tiempo, text="⏱️ Tiempo transcurrido: 0s",
                               font=('Arial', 9), bg='#f0f0f0', fg='#7f8c8d')
        label_tiempo.pack(side=tk.LEFT, padx=5)

        label_tiempo_estimado = tk.Label(frame_tiempo, text="⏳ Tiempo estimado: --",
                                        font=('Arial', 9), bg='#f0f0f0', fg='#7f8c8d')
        label_tiempo_estimado.pack(side=tk.RIGHT, padx=5)

        # Separador
        separador = ttk.Separator(frame_principal, orient='horizontal')
        separador.pack(fill=tk.X, pady=(5, 5))

        # Label para logs
        label_logs = tk.Label(frame_principal, text="📋 Registro de actividad:",
                             font=('Arial', 10, 'bold'), bg='#f0f0f0', fg='#2c3e50', anchor='w')
        label_logs.pack(fill=tk.X, pady=(5, 5))

        # Frame para el área de texto con scrollbar
        frame_texto = tk.Frame(frame_principal, bg='#f0f0f0')
        frame_texto.pack(fill=tk.BOTH, expand=True)

        # Scrollbar vertical
        scrollbar = tk.Scrollbar(frame_texto)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Text widget para mostrar logs
        texto_logs = tk.Text(frame_texto, height=15, wrap=tk.WORD,
                            font=('Consolas', 9), bg='#ffffff', fg='#2c3e50',
                            yscrollcommand=scrollbar.set, state=tk.DISABLED,
                            relief=tk.FLAT, borderwidth=1, highlightthickness=1,
                            highlightbackground='#bdc3c7')
        texto_logs.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar.config(command=texto_logs.yview)

        ventana.update()
        return (ventana, label, barra, label_detalle, label_porcentaje,
                texto_logs, label_tiempo, label_tiempo_estimado)

    def actualizar_progreso(self, barra, label_detalle, label_porcentaje, ventana,
                        actual: int, total: int, mensaje: str = "",
                        tiempo_inicio=None, label_tiempo=None, label_tiempo_estimado=None):
        """Actualiza la barra de progreso con tiempo"""
        barra["value"] = actual
        porcentaje = (actual / total) * 100
        label_porcentaje.config(text=f"{porcentaje:.0f}%")

        if mensaje:
            label_detalle.config(text=mensaje)

        # Actualizar tiempo transcurrido
        if tiempo_inicio and label_tiempo:
            tiempo_transcurrido = datetime.now() - tiempo_inicio
            segundos = int(tiempo_transcurrido.total_seconds())
            if segundos < 60:
                label_tiempo.config(text=f"⏱️ Tiempo transcurrido: {segundos}s")
            else:
                minutos = segundos // 60
                segs = segundos % 60
                label_tiempo.config(text=f"⏱️ Tiempo transcurrido: {minutos}m {segs}s")

            # Calcular tiempo estimado
            if actual > 0 and label_tiempo_estimado:
                tiempo_por_paso = tiempo_transcurrido.total_seconds() / actual
                pasos_restantes = total - actual
                segundos_estimados = int(tiempo_por_paso * pasos_restantes)

                if segundos_estimados < 60:
                    label_tiempo_estimado.config(text=f"⏳ Tiempo estimado: {segundos_estimados}s")
                else:
                    minutos = segundos_estimados // 60
                    segs = segundos_estimados % 60
                    label_tiempo_estimado.config(text=f"⏳ Tiempo estimado: {minutos}m {segs}s")

        ventana.update_idletasks()
        ventana.update()

    def agregar_log(self, texto_logs, mensaje: str, ventana):
        """Agrega un mensaje al área de logs"""
        texto_logs.config(state=tk.NORMAL)
        texto_logs.insert(tk.END, mensaje + "\n")
        texto_logs.see(tk.END)  # Auto-scroll al final
        texto_logs.config(state=tk.DISABLED)
        ventana.update_idletasks()
        ventana.update()

    def cerrar_progreso(self, ventana):
        """Cierra la ventana de progreso"""
        ventana.destroy()

    def mostrar_exito(self, archivo_resultado: str, archivo_resumen: str):
        """Muestra mensaje de éxito (versión para 2 archivos - deprecado)"""
        mensaje = "✅ PROCESO COMPLETADO EXITOSAMENTE\n\n"
        mensaje += "Archivos generados:\n\n"
        mensaje += f"1. {Path(archivo_resultado).name}\n"
        mensaje += f"2. {Path(archivo_resumen).name}\n"
        messagebox.showinfo("Proceso Completado", mensaje)

    def mostrar_exito_tres_archivos(self, archivo_resultado: str, archivo_consolidado: str, archivo_resumen: str):
        """Muestra mensaje de éxito para los 3 archivos generados"""
        mensaje = "✅ PROCESO COMPLETADO EXITOSAMENTE\n\n"
        mensaje += f"Carpeta: {Path(archivo_resultado).parent}\n\n"
        mensaje += "Archivos generados:\n\n"
        mensaje += f"1. {Path(archivo_resultado).name}\n"
        mensaje += f"   (Coincidencias, No_Match_Acopio, No_Match_Liquidacion)\n\n"
        mensaje += f"2. {Path(archivo_consolidado).name}\n"
        mensaje += f"   (Coincidencias + No_Match_Liquidacion)\n\n"
        mensaje += f"3. {Path(archivo_resumen).name}\n"
        mensaje += f"   (Estadísticas y errores de validación)\n"
        messagebox.showinfo("Proceso Completado", mensaje)
        # Destruir inmediatamente después de cerrar el diálogo
        self.root.quit()
        self.root.destroy()


# ============================================================================
# FUNCIÓN PRINCIPAL
# ============================================================================
def main():
    """Función principal"""
    print("=" * 70)
    print("  CRUCE DE LIQUIDACIÓN Y ACOPIO - VERSIÓN INTEGRADA")
    print("=" * 70)

    interfaz = InterfazUsuario()

    try:
        # Cargar configuración (todos los regionesYYYY.xlsx disponibles en config/)
        print("\n🔧 Cargando configuración...")
        gestor = GestorConfiguraciones()

        # Elegir la fuente sin retirar el flujo tradicional por archivos.
        fuente_datos = interfaz.seleccionar_fuente_datos()
        if not fuente_datos:
            print("❌ No se seleccionó una fuente de datos. Proceso cancelado.")
            return

        archivo_liquidacion = None
        archivo_acopio = None
        periodo_bd = None
        prefijo_sugerido = None

        if fuente_datos == "archivos":
            # Seleccionar archivo de liquidación
            print("\n📂 Seleccione el archivo de LIQUIDACIÓN...")
            archivo_liquidacion = interfaz.seleccionar_archivo(
                "Seleccione el archivo de LIQUIDACIÓN"
            )

            if not archivo_liquidacion:
                print("❌ No se seleccionó archivo de Liquidación. Proceso cancelado.")
                return

            print(f"   ✓ Archivo seleccionado: {Path(archivo_liquidacion).name}")

            if not Path(archivo_liquidacion).exists():
                messagebox.showerror("Error", f"No se encuentra el archivo:\n{archivo_liquidacion}")
                return

            # Seleccionar archivo de acopio
            print("\n📂 Seleccione el archivo de ACOPIO...")
            archivo_acopio = interfaz.seleccionar_archivo(
                "Seleccione el archivo de ACOPIO"
            )

            if not archivo_acopio:
                print("❌ No se seleccionó archivo de Acopio. Proceso cancelado.")
                return

            print(f"   ✓ Archivo seleccionado: {Path(archivo_acopio).name}")

            if not Path(archivo_acopio).exists():
                messagebox.showerror("Error", f"No se encuentra el archivo:\n{archivo_acopio}")
                return
        else:
            print("\n🗄️ Consultando períodos disponibles en la base de datos...")
            conexion_periodos = conectar_base_datos_cruce()
            try:
                conexion_periodos.set_session(readonly=True, autocommit=True)
                periodos = obtener_periodos_base_datos(conexion_periodos)
            finally:
                conexion_periodos.close()

            if not periodos:
                messagebox.showwarning(
                    "Sin períodos",
                    "No se encontraron períodos de reporte en Liquidación ni Acopio.",
                )
                return

            periodo_seleccionado = interfaz.seleccionar_periodo_base_datos(periodos)
            if periodo_seleccionado is None:
                print("❌ No se seleccionó un período. Proceso cancelado.")
                return

            periodo_bd = periodo_seleccionado['periodo_reporte']
            cantidad_liq = periodo_seleccionado['registros_liquidacion']
            cantidad_acopio = periodo_seleccionado['registros_acopio']
            print(
                f"   ✓ Período seleccionado: {periodo_bd} "
                f"(Liquidación: {cantidad_liq:,}; Acopio: {cantidad_acopio:,})"
            )

            if not cantidad_liq or not cantidad_acopio:
                faltante = "Liquidación" if not cantidad_liq else "Acopio"
                messagebox.showwarning(
                    "Período incompleto",
                    (
                        f"El período '{periodo_bd}' no tiene registros de {faltante}.\n\n"
                        "Seleccione un período que tenga datos en las dos tablas."
                    ),
                )
                return

            prefijo_sugerido = _prefijo_desde_periodo(periodo_bd)

        # Solicitar carpeta de salida y prefijo (mes y año del cruce) para los
        # tres archivos generados
        fecha_actual = datetime.now().strftime("%Y%m%d_%H%M%S")

        print("\n💾 Indique la carpeta de salida y el inicio del nombre de los archivos...")
        destino = interfaz.seleccionar_destino(
            f"RESULTADO_CRUCE_{fecha_actual}.xlsx",
            prefijo_defecto=prefijo_sugerido,
        )

        if destino is None:
            print("❌ No se indicó carpeta de salida. Proceso cancelado.")
            return

        archivo_resultado = destino.ruta(f"RESULTADO_CRUCE_{fecha_actual}.xlsx")
        archivo_consolidado = destino.ruta(f"CONSOLIDADO_CRUCE_{fecha_actual}.xlsx")
        archivo_resumen = destino.ruta(f"RESUMEN_CRUCE_{fecha_actual}.xlsx")

        print(f"   ✓ Carpeta de salida: {destino.carpeta}")
        print(f"   ✓ Inicio del nombre: {destino.prefijo or '(sin prefijo)'}")
        print(f"   ✓ {Path(archivo_resultado).name}")
        print(f"   ✓ {Path(archivo_consolidado).name}")
        print(f"   ✓ {Path(archivo_resumen).name}")

        # Crear barra de progreso (7 pasos ahora: agregamos paso para CONSOLIDADO)
        total_pasos = 7
        (ventana_progreso, _, barra, label_detalle, label_porcentaje,
         texto_logs, label_tiempo, label_tiempo_estimado) = interfaz.mostrar_progreso(total_pasos)

        # Tiempo de inicio
        tiempo_inicio = datetime.now()

        procesador = ProcesadorCruce(gestor)

        # Pasos 1 y 2: cargar las dos fuentes. Para base de datos se usa una
        # sola transacción REPEATABLE READ, garantizando que ambas consultas
        # vean exactamente la misma versión de los datos.
        conexion_cruce = None
        try:
            if fuente_datos == "base_datos":
                conexion_cruce = conectar_base_datos_cruce()
                conexion_cruce.set_session(
                    isolation_level="REPEATABLE READ",
                    readonly=True,
                    autocommit=False,
                )

            # Paso 1: Cargar liquidación
            mensaje_liquidacion = (
                "🗄️ Consultando Liquidación en la base de datos..."
                if fuente_datos == "base_datos"
                else "📂 Cargando archivo de Liquidación..."
            )
            interfaz.actualizar_progreso(
                barra, label_detalle, label_porcentaje, ventana_progreso,
                1, total_pasos, mensaje_liquidacion,
                tiempo_inicio, label_tiempo, label_tiempo_estimado,
            )
            interfaz.agregar_log(texto_logs, "=" * 60, ventana_progreso)
            interfaz.agregar_log(
                texto_logs,
                (
                    "🗄️ PASO 1/7: Consultando Liquidación"
                    if fuente_datos == "base_datos"
                    else "📂 PASO 1/7: Cargando archivo de Liquidación"
                ),
                ventana_progreso,
            )
            if fuente_datos == "base_datos":
                interfaz.agregar_log(
                    texto_logs, f"   Período: {periodo_bd}", ventana_progreso
                )
                df_liquidacion, cols_orig_liq, _ = (
                    procesador.cargar_y_preparar_liquidacion_bd(
                        conexion_cruce, periodo_bd
                    )
                )
            else:
                interfaz.agregar_log(
                    texto_logs,
                    f"   Archivo: {Path(archivo_liquidacion).name}",
                    ventana_progreso,
                )
                df_liquidacion, cols_orig_liq, _ = (
                    procesador.cargar_y_preparar_liquidacion(archivo_liquidacion)
                )
            interfaz.agregar_log(
                texto_logs,
                f"   ✓ {len(df_liquidacion):,} filas cargadas",
                ventana_progreso,
            )

            # Paso 2: Cargar acopio
            mensaje_acopio = (
                "🗄️ Consultando Acopio en la base de datos..."
                if fuente_datos == "base_datos"
                else "📂 Cargando archivo de Acopio..."
            )
            interfaz.actualizar_progreso(
                barra, label_detalle, label_porcentaje, ventana_progreso,
                2, total_pasos, mensaje_acopio,
                tiempo_inicio, label_tiempo, label_tiempo_estimado,
            )
            interfaz.agregar_log(texto_logs, "", ventana_progreso)
            interfaz.agregar_log(
                texto_logs,
                (
                    "🗄️ PASO 2/7: Consultando Acopio"
                    if fuente_datos == "base_datos"
                    else "📂 PASO 2/7: Cargando archivo de Acopio"
                ),
                ventana_progreso,
            )
            if fuente_datos == "base_datos":
                interfaz.agregar_log(
                    texto_logs, f"   Período: {periodo_bd}", ventana_progreso
                )
                df_acopio, cols_orig_acopio, _ = (
                    procesador.cargar_y_preparar_acopio_bd(
                        conexion_cruce, periodo_bd
                    )
                )
            else:
                interfaz.agregar_log(
                    texto_logs,
                    f"   Archivo: {Path(archivo_acopio).name}",
                    ventana_progreso,
                )
                df_acopio, cols_orig_acopio, _ = (
                    procesador.cargar_y_preparar_acopio(archivo_acopio)
                )
            interfaz.agregar_log(
                texto_logs,
                f"   ✓ {len(df_acopio):,} filas cargadas",
                ventana_progreso,
            )
        finally:
            if conexion_cruce is not None:
                try:
                    conexion_cruce.rollback()
                finally:
                    conexion_cruce.close()

        # Paso 3: Realizar cruce
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     3, total_pasos, "🔗 Realizando cruce de datos...",
                                     tiempo_inicio, label_tiempo, label_tiempo_estimado)
        interfaz.agregar_log(texto_logs, "", ventana_progreso)
        interfaz.agregar_log(texto_logs, "🔗 PASO 3/7: Realizando cruce de datos", ventana_progreso)
        df_merged, df_sin_resolucion = procesador.realizar_cruce(df_liquidacion, df_acopio)
        interfaz.agregar_log(texto_logs, f"   ✓ Total filas después del merge: {len(df_merged):,}", ventana_progreso)

        # Paso 4: Calcular comparaciones
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     4, total_pasos, "📊 Calculando comparaciones...",
                                     tiempo_inicio, label_tiempo, label_tiempo_estimado)
        interfaz.agregar_log(texto_logs, "", ventana_progreso)
        interfaz.agregar_log(texto_logs, "📊 PASO 4/7: Calculando comparaciones", ventana_progreso)
        df_merged = procesador.calcular_comparaciones(df_merged)
        interfaz.agregar_log(texto_logs, "   ✓ Comparaciones calculadas (volumen, departamento, municipio)", ventana_progreso)

        # Paso 5: Procesar lógica de negocio
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     5, total_pasos, "⚙️ Procesando lógica de negocio...",
                                     tiempo_inicio, label_tiempo, label_tiempo_estimado)
        interfaz.agregar_log(texto_logs, "", ventana_progreso)
        interfaz.agregar_log(texto_logs, "⚙️ PASO 5/7: Procesando lógica de negocio", ventana_progreso)
        interfaz.agregar_log(texto_logs, "   - Calculando regiones y volumen final", ventana_progreso)
        interfaz.agregar_log(texto_logs, "   - Creando columnas multiplicadas", ventana_progreso)
        interfaz.agregar_log(texto_logs, "   - Calculando precios según concepto", ventana_progreso)
        interfaz.agregar_log(texto_logs, "   - Validando transporte", ventana_progreso)
        interfaz.agregar_log(texto_logs, "   - Validando bonificaciones higiénicas", ventana_progreso)
        interfaz.agregar_log(texto_logs, "   - Generando auditoría", ventana_progreso)
        df_merged = procesador.procesar_logica_negocio(df_merged)
        interfaz.agregar_log(texto_logs, f"   ✓ Lógica de negocio aplicada ({len(procesador.errores)} errores detectados)", ventana_progreso)

        # Paso 6: Guardar archivo RESULTADO (3 hojas)
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     6, total_pasos, "💾 Guardando archivo RESULTADO...",
                                     tiempo_inicio, label_tiempo, label_tiempo_estimado)
        interfaz.agregar_log(texto_logs, "", ventana_progreso)
        interfaz.agregar_log(texto_logs, "💾 PASO 6/7: Guardando archivo RESULTADO", ventana_progreso)
        interfaz.agregar_log(texto_logs, "   - Generando hoja de Coincidencias", ventana_progreso)
        interfaz.agregar_log(texto_logs, "   - Generando hoja de No_Match_Acopio", ventana_progreso)
        interfaz.agregar_log(texto_logs, "   - Generando hoja de No_Match_Liquidacion", ventana_progreso)
        archivo_resultado, archivo_resumen = guardar_resultados(
            df_merged, df_sin_resolucion, procesador.errores, archivo_resultado, archivo_resumen
        )
        interfaz.agregar_log(texto_logs, f"   ✓ Archivo guardado: {Path(archivo_resultado).name}", ventana_progreso)

        # Paso 7: Guardar archivo CONSOLIDADO (Coincidencias + No_Match_Liquidacion)
        interfaz.actualizar_progreso(barra, label_detalle, label_porcentaje, ventana_progreso,
                                     7, total_pasos, "💾 Generando archivo CONSOLIDADO...",
                                     tiempo_inicio, label_tiempo, label_tiempo_estimado)
        interfaz.agregar_log(texto_logs, "", ventana_progreso)
        interfaz.agregar_log(texto_logs, "💾 PASO 7/7: Generando archivo CONSOLIDADO", ventana_progreso)
        interfaz.agregar_log(texto_logs, "   - Uniendo Coincidencias + No_Match_Liquidacion", ventana_progreso)
        archivo_consolidado = generar_consolidado(df_merged, archivo_consolidado)
        interfaz.agregar_log(texto_logs, f"   ✓ Archivo guardado: {Path(archivo_consolidado).name}", ventana_progreso)

        # Tiempo final
        tiempo_total = datetime.now() - tiempo_inicio
        minutos = int(tiempo_total.total_seconds()) // 60
        segundos = int(tiempo_total.total_seconds()) % 60
        interfaz.agregar_log(texto_logs, "", ventana_progreso)
        interfaz.agregar_log(texto_logs, "=" * 60, ventana_progreso)
        interfaz.agregar_log(texto_logs, f"✅ PROCESO COMPLETADO EN {minutos}m {segundos}s", ventana_progreso)
        interfaz.agregar_log(texto_logs, "=" * 60, ventana_progreso)

        # Cerrar barra de progreso
        interfaz.cerrar_progreso(ventana_progreso)

        # Resumen final
        print("\n" + "=" * 70)
        print("  ✅ PROCESO COMPLETADO EXITOSAMENTE")
        print("=" * 70)
        print(f"\n📁 Archivos generados:")
        print(f"   1. {archivo_resultado}")
        print(f"   2. {archivo_consolidado}")
        print(f"   3. {archivo_resumen}")
        print(f"\n📊 Estadísticas:")
        print(f"   - Total registros procesados: {len(df_merged):,}")
        print(f"   - Total errores/alertas detectados: {len(procesador.errores):,}")
        print("\n" + "=" * 70)

        interfaz.mostrar_exito_tres_archivos(archivo_resultado, archivo_consolidado, archivo_resumen)
        # Salir exitosamente
        sys.exit(0)

    except FileNotFoundError as e:
        print(f"\n❌ {str(e)}")
        messagebox.showerror("Error de Configuración", str(e))
        if 'interfaz' in locals():
            try:
                interfaz.root.quit()
                interfaz.root.destroy()
            except:
                pass
        sys.exit(1)
    except Exception as e:
        if 'ventana_progreso' in locals():
            try:
                interfaz.cerrar_progreso(ventana_progreso)
            except:
                pass

        error_msg = f"Error durante el procesamiento:\n{str(e)}"
        print(f"\n❌ {error_msg}")
        messagebox.showerror("Error", error_msg)
        if 'interfaz' in locals():
            try:
                interfaz.root.quit()
                interfaz.root.destroy()
            except:
                pass
        sys.exit(1)
    finally:
        # Asegurar que tkinter se cierre completamente
        if 'interfaz' in locals():
            try:
                if interfaz.root.winfo_exists():
                    interfaz.root.quit()
                    interfaz.root.destroy()
            except:
                pass


if __name__ == "__main__":
    main()
