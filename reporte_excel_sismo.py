"""
Libro de Excel ejecutivo del análisis de afectaciones por sismo.

Separa la presentación del cálculo: `analisis_afectaciones_sismo.py` produce
las capas y las tablas, y este módulo las convierte en un libro para llevar a
jefatura —con portada, cifras clave, colores de la escala de intensidad,
metodología y diccionario de datos—.

Tres decisiones de diseño que conviene conocer antes de tocarlo:

1. **Las cifras de la portada son fórmulas, no números pegados.** Cada tarjeta
   apunta con `=` a la fila de totales de la hoja correspondiente, así que
   quien reciba el libro puede rastrear de dónde sale cada dato y las sumas se
   recalculan si filtra o corrige algo.

2. **Los colores son los oficiales del ShakeMap del USGS.** No son decorativos:
   son la misma escala del mapa de intensidad que publica el Servicio
   Geológico, de modo que el amarillo del Excel y el amarillo del mapa
   significan lo mismo.

3. **El diccionario de datos se arma con las columnas realmente presentes.**
   No es una lista fija: se cruza el catálogo con lo que traen los archivos de
   esta corrida, para que no aparezcan columnas que nadie va a encontrar.
"""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Iterable, Sequence

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# ---------------------------------------------------------------------------
# Paleta
# ---------------------------------------------------------------------------
AZUL_OSCURO = "0B2239"
AZUL_PRIMARIO = "004884"
AZUL_CLARO = "3366CC"
GRIS_FONDO = "F4F6F8"
GRIS_BORDE = "D8DFE5"
TEXTO = "1C2B33"
TEXTO_SUAVE = "5A6B75"
BLANCO = "FFFFFF"
AMBAR_FONDO = "FBF3E6"
AMBAR_BORDE = "EBD9B4"
AMBAR_TEXTO = "8A6600"
BANDERA_AMARILLO = "FCD116"
BANDERA_AZUL = "003893"
BANDERA_ROJO = "CE1126"

# Escala de color oficial del ShakeMap (USGS). Es la misma del mapa de
# intensidad publicado por el Servicio Geológico, para que el color del Excel
# y el del mapa signifiquen lo mismo.
COLORES_MMI: dict[str, str] = {
    "I": "FFFFFF",
    "II": "BFCCFF",
    "III": "A0E6FF",
    "IV": "80FFFF",
    "V": "7DF894",
    "VI": "FFFF00",
    "VII": "FFC800",
    "VIII": "FF9100",
    "IX": "FF0000",
    "X+": "C80000",
}
# A partir de VIII el fondo es tan oscuro que el texto negro no se lee
NIVELES_TEXTO_BLANCO = {"IX", "X+"}

FINO = Side(style="thin", color=GRIS_BORDE)
BORDE_CELDA = Border(left=FINO, right=FINO, top=FINO, bottom=FINO)

FMT_ENTERO = "#,##0"
FMT_DECIMAL = "#,##0.00"
FMT_AREA = "#,##0.0"
FMT_PCT = "0.0%"


# ===========================================================================
# Diccionario de datos
# ===========================================================================
# (columna, grupo, campo o fuente de origen, definición)
CATALOGO: list[tuple[str, str, str, str]] = [
    # --- Identificación geográfica ---
    ("COD_DIVI", "Ubicación", "5 primeros dígitos del código",
     "Código DIVIPOLA del municipio (2 de departamento + 3 de municipio)."),
    ("DPTO_NOMB", "Ubicación", "MGN_ADM_MPIO_GRAFICO.dpto_cnmbr",
     "Nombre del departamento."),
    ("MPIO_NOMB", "Ubicación", "MGN_ADM_MPIO_GRAFICO.mpio_cnmbr",
     "Nombre del municipio."),
    ("DPTO_CCDGO", "Ubicación", "MGN-DANE", "Código del departamento (2 dígitos)."),
    ("MPIO_CCDGO", "Ubicación", "MGN-DANE", "Código del municipio dentro del departamento."),
    ("MPIO_CDPMP", "Ubicación", "MGN-DANE", "Código DIVIPOLA completo del municipio."),
    ("CLAS_CCDGO", "Ubicación", "MGN-DANE",
     "Clase de suelo: 1 cabecera municipal, 2 centro poblado, 3 rural disperso."),
    ("SETR_CCNCT", "Ubicación", "MGN-DANE", "Código completo del sector rural."),
    ("SECR_CCNCT", "Ubicación", "MGN-DANE", "Código completo de la sección rural."),
    ("SETU_CCNCT", "Ubicación", "MGN-DANE", "Código completo del sector urbano."),
    ("SECU_CCNCT", "Ubicación", "MGN-DANE", "Código completo de la sección urbana."),
    ("AG_CCDGO", "Ubicación", "MGN-DANE", "Código del área geográfica."),
    ("ZU_CCDGO", "Ubicación", "MGN-DANE", "Código de la zona urbana."),
    ("LATITUD", "Ubicación", "MGN-DANE / censo", "Latitud en grados decimales (WGS 84)."),
    ("LONGITUD", "Ubicación", "MGN-DANE / censo", "Longitud en grados decimales (WGS 84)."),

    # --- Intensidad ---
    ("MMI", "Intensidad", "mi.shp · PARAMVALUE",
     "Valor de intensidad instrumental del ShakeMap. Entre más alto, más fuerte "
     "se sintió el sismo en ese punto."),
    ("MMI_MAY", "Intensidad", "Calculada",
     "Banda de intensidad que cubre la MAYOR parte del área del polígono. Es la "
     "afectación que se le asigna al elemento. Si dos bandas empatan, gana la más alta."),
    ("MMI_MAX", "Intensidad", "Calculada",
     "Banda de intensidad MÁS ALTA que toca el polígono, aunque cubra poca área. "
     "Sirve para alertar sobre el peor caso, no solo el mayoritario."),
    ("NIVEL_MMI", "Intensidad", "Calculada de MMI_MAY",
     "Nivel en la escala de Mercalli Modificada, en números romanos (I a X+). "
     "Se obtiene redondeando el valor MMI al entero más cercano, que es como "
     "publica la intensidad el USGS: 2,4 → II y 2,6 → III."),
    ("DESC_MMI", "Intensidad", "Calculada de MMI_MAY",
     "Nombre del nivel: Muy leve, Leve, Moderado, Fuerte, Severo…"),
    ("DANO_MMI", "Intensidad", "Calculada de MMI_MAY",
     "Daño potencial esperado para ese nivel de la escala. Es lo que la escala "
     "predice, no lo que se verificó en campo."),
    ("I#_#_HA", "Intensidad", "Calculada",
     "Hectáreas del polígono que caen en esa banda de intensidad. Hay una "
     "columna por banda presente (I2_8_HA son las hectáreas en MMI 2,8) y todas "
     "juntas suman AREA_AFE."),

    # --- Área ---
    ("AREA_TOT", "Área", "Calculada", "Área total del polígono, en hectáreas."),
    ("AREA_AFE", "Área", "Calculada",
     "Hectáreas del polígono que quedan dentro de la huella del sismo."),
    ("PCT_AFE", "Área", "AREA_AFE / AREA_TOT",
     "Porcentaje del polígono dentro de la huella. En un sismo casi siempre da "
     "100 %: la huella es continua y no deja bordes."),
    ("AREA_MAY", "Área", "Calculada",
     "Hectáreas que aporta la banda dominante (MMI_MAY)."),
    ("AREA_HA", "Área", "Calculada",
     "Hectáreas del fragmento, en las capas de piezas cortadas por banda."),
    ("PCT_POLIG", "Área", "AREA_HA / AREA_TOT",
     "Qué porcentaje del polígono original representa ese fragmento."),

    # --- Población ---
    ("PERSONAS", "Población", "DANE 2018 · STP27_PERS",
     "Total de personas censadas en la sección (dato completo, sin prorratear)."),
    ("HOMBRES", "Población", "DANE 2018 · STP32_1_SE", "Hombres censados en la sección."),
    ("MUJERES", "Población", "DANE 2018 · STP32_2_SE", "Mujeres censadas en la sección."),
    ("VIVIENDAS", "Población", "DANE 2018 · STVIVIENDA", "Viviendas censadas en la sección."),
    ("HOGARES", "Población", "DANE 2018 · TSP16_HOG", "Hogares censados en la sección."),
    ("AF_PERSONA", "Población", "PERSONAS × PCT_AFE / 100",
     "Personas EXPUESTAS: la población de la sección repartida en proporción al "
     "área que quedó dentro de la huella. Es una estimación de exposición, no un "
     "conteo de afectados ni de damnificados."),
    ("AF_HOMBRES", "Población", "HOMBRES × PCT_AFE / 100", "Hombres expuestos, mismo prorrateo."),
    ("AF_MUJERES", "Población", "MUJERES × PCT_AFE / 100", "Mujeres expuestas, mismo prorrateo."),
    ("AF_VIVIEND", "Población", "VIVIENDAS × PCT_AFE / 100", "Viviendas expuestas, mismo prorrateo."),
    ("AF_HOGARES", "Población", "HOGARES × PCT_AFE / 100", "Hogares expuestos, mismo prorrateo."),

    # --- Plantas de leche ---
    ("planta_id", "Plantas de leche", "Base USPL · v_plantas_qgis",
     "Identificador interno de la planta en la base de la USPL."),
    ("nombre_pla", "Plantas de leche", "v_plantas_qgis", "Nombre y dirección de la planta."),
    ("nombre_emp", "Plantas de leche", "v_plantas_qgis", "Razón social de la empresa dueña."),
    ("nit_empres", "Plantas de leche", "v_plantas_qgis", "NIT de la empresa."),
    ("tipo_pla_1", "Plantas de leche", "v_plantas_qgis",
     "Tipo: planta de proceso, centro de acopio o sin categoría."),
    ("estado_pla", "Plantas de leche", "v_plantas_qgis",
     "Estado del registro: Activa, No registrada o Inactiva. Este informe "
     "incluye las Activas y las No registradas."),
    ("origen_pla", "Plantas de leche", "v_plantas_qgis", "Fuente del registro de la planta."),
    ("volumen_6m", "Plantas de leche", "v_plantas_qgis",
     "Volumen de leche acopiado en los últimos seis meses reportados."),
    ("divipola", "Plantas de leche", "v_plantas_qgis", "DIVIPOLA declarado de la planta."),
    ("departam_1", "Plantas de leche", "v_plantas_qgis", "Departamento declarado de la planta."),
    ("municipio", "Plantas de leche", "v_plantas_qgis", "Municipio declarado de la planta."),

    # --- Censo bovino ---
    ("CODIGO_SIT", "Censo bovino", "Base de predios 2C 2025",
     "Código SIT del predio en el censo del ICA. Es la llave del predio ganadero."),
    ("COD_RUV", "Censo bovino", "Base de predios · CODIGO_RUV",
     "Código del Registro Único de Vacunación."),
    ("PREDIO_NOM", "Censo bovino", "Base de predios · NOMBRE_PREDIO", "Nombre del predio."),
    ("GANADERO", "Censo bovino", "Base de predios", "Nombre del ganadero responsable."),
    ("VEREDA", "Censo bovino", "Base de predios", "Vereda donde está el predio."),
    ("OEGA", "Censo bovino", "Base de predios",
     "Organismo Ejecutor del programa sanitario que atiende el predio."),
    ("OFI_LOCAL", "Censo bovino", "Base de predios · OFICINA_LOCAL",
     "Oficina local del ICA que cubre el predio."),
    ("BOVINOS", "Censo bovino", "TOTAL_AFTOSA_BOVINOS",
     "Bovinos vacunados en el ciclo de aftosa. Es la especie principal, pero NO "
     "el total de animales del predio: hay que sumarle las otras seis."),
    ("BUFALINOS", "Censo bovino", "TOTAL_AFTOSA_BUFALINOS", "Bufalinos del predio."),
    ("EQUINOS", "Censo bovino", "TOTAL_EQUINOS", "Equinos del predio."),
    ("PORCINOS", "Censo bovino", "TOTAL_PORCINOS", "Porcinos del predio."),
    ("OVINOS", "Censo bovino", "TOTAL_OVINOS", "Ovinos del predio."),
    ("CAPRINOS", "Censo bovino", "TOTAL_CAPRINOS", "Caprinos del predio."),
    ("OTROS", "Censo bovino", "TOTAL_OTROS", "Otras especies del predio."),
    ("COD_CATAST", "Censo bovino", "Cruce con catastro",
     "Código del predio catastral que contiene el punto del censo. Vacío cuando "
     "el punto cae en zona sin cobertura catastral."),
    ("MMI_CAT", "Censo bovino", "Cruce con catastro",
     "Banda dominante del predio catastral que contiene el punto."),
    ("MMI_CATMAX", "Censo bovino", "Cruce con catastro",
     "Banda más alta que toca ese predio catastral."),

    # --- Catastro ---
    ("codigo", "Catastro", "Base catastral unida",
     "Código del predio catastral. Sus 5 primeros dígitos son el DIVIPOLA del municipio."),
    ("numero_predial", "Catastro", "Base catastral unida", "Número predial nacional."),
    ("area_terreno", "Catastro", "Base catastral unida",
     "Área de terreno que declara la base catastral."),
    ("AREA_CAT_H", "Catastro", "Calculada",
     "Área del predio catastral en hectáreas, medida sobre la geometría."),
    ("destinacion_economica", "Catastro", "Base catastral unida",
     "Destinación económica del predio según catastro."),
    ("nombre_gestor", "Catastro", "Base catastral unida",
     "Gestor catastral que reportó el predio (IGAC o gestor habilitado)."),
    ("tipo_derecho", "Catastro", "Base catastral unida",
     "Tipo de derecho sobre el predio. La base repite el predio por cada "
     "derecho; aquí se dejó un solo registro por código."),
    ("vigencia_actualizacion", "Catastro", "Base catastral unida",
     "Vigencia de la última actualización catastral del predio."),
    ("origen_capa", "Catastro", "Calculada", "Capa del geopaquete de la que salió el predio."),

    # --- Agregados por municipio ---
    ("PREDIOS_CA", "Resumen municipal", "Calculada",
     "Predios catastrales del municipio dentro de la huella."),
    ("PTOS_BOV", "Resumen municipal", "Calculada",
     "Predios del censo bovino del municipio dentro de la huella."),
    ("PLANTAS", "Resumen municipal", "Calculada",
     "Plantas de leche del municipio dentro de la huella."),
    ("PL_ACTIVA", "Resumen municipal", "Calculada", "De esas, las que están Activas."),
    ("PL_NOREGIS", "Resumen municipal", "Calculada", "De esas, las No registradas."),
    ("PREDIOS", "Resumen municipal", "Calculada",
     "Predios catastrales del municipio en esa banda de intensidad."),
]


# ===========================================================================
# Utilidades de formato
# ===========================================================================

def _nada(_m: str) -> None:
    pass


def _valor_celda(valor: Any) -> Any:
    """Convierte un valor de pandas en algo que openpyxl sepa escribir.

    Las columnas con tipos anulables de pandas traen `pd.NA`, y las numéricas
    traen escalares de numpy: openpyxl no reconoce ninguno de los dos y aborta
    el libro entero al toparse con la primera celda vacía de una capa.
    """
    if valor is None:
        return None
    try:
        if pd.isna(valor):
            return None
    except (TypeError, ValueError):
        pass  # arreglos y objetos raros: se dejan pasar al resto de reglas
    if isinstance(valor, (str, bool, int, float)):
        return valor
    if isinstance(valor, (datetime, date)):
        return valor
    if hasattr(valor, "item"):
        try:
            return valor.item()
        except (AttributeError, ValueError):
            pass
    if hasattr(valor, "isoformat"):
        return valor.isoformat()
    return str(valor)


def _fuente(tam: int = 10, negrita: bool = False, color: str = TEXTO) -> Font:
    return Font(name="Segoe UI", size=tam, bold=negrita, color=color)


def _relleno(color: str) -> PatternFill:
    return PatternFill("solid", fgColor=color)


def _franja_tricolor(ws: Worksheet, fila: int, ultima_col: int) -> None:
    """Franja de la bandera sobre el encabezado, como en el resto de la USPL."""
    tramos = [
        (1, max(ultima_col // 2, 1), BANDERA_AMARILLO),
        (max(ultima_col // 2, 1) + 1, max(ultima_col * 3 // 4, 2), BANDERA_AZUL),
        (max(ultima_col * 3 // 4, 2) + 1, ultima_col, BANDERA_ROJO),
    ]
    for ini, fin, color in tramos:
        for col in range(ini, max(fin, ini) + 1):
            ws.cell(row=fila, column=col).fill = _relleno(color)
    ws.row_dimensions[fila].height = 5


def _titulo_seccion(ws: Worksheet, fila: int, texto: str, ancho: int) -> int:
    """Barra azul con el nombre de una sección. Devuelve la fila siguiente."""
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=ancho)
    c = ws.cell(row=fila, column=1, value=texto)
    c.fill = _relleno(AZUL_PRIMARIO)
    c.font = _fuente(11, True, BLANCO)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[fila].height = 24
    return fila + 2


def _parrafo(
    ws: Worksheet, fila: int, texto: str, ancho: int, *, alto: int = 60,
    fondo: str | None = None, color: str = TEXTO,
) -> int:
    """Bloque de texto explicativo que ocupa el ancho de la hoja."""
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=ancho)
    c = ws.cell(row=fila, column=1, value=texto)
    c.font = _fuente(10, color=color)
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
    if fondo:
        for col in range(1, ancho + 1):
            ws.cell(row=fila, column=col).fill = _relleno(fondo)
    ws.row_dimensions[fila].height = alto
    return fila + 2


def _escribir_tabla(
    ws: Worksheet,
    df: pd.DataFrame,
    fila_ini: int,
    *,
    formatos: dict[str, str] | None = None,
    colorear_nivel: str | None = None,
    fila_total: bool = False,
    columnas_total: Sequence[str] = (),
    congelar: bool = True,
    autofiltro: bool = True,
) -> int:
    """Vuelca un DataFrame con encabezado de color, bordes y filtro.

    `colorear_nivel` es el nombre de la columna con el nivel Mercalli: si se
    indica, cada fila se pinta con el color oficial del ShakeMap para ese nivel.
    `fila_total` agrega una fila de totales con fórmulas SUMA reales, no con el
    número ya calculado, para que se recalcule si se filtra o se corrige algo.
    """
    formatos = formatos or {}
    n_col = len(df.columns)

    for j, nombre in enumerate(df.columns, start=1):
        c = ws.cell(row=fila_ini, column=j, value=str(nombre))
        c.fill = _relleno(AZUL_OSCURO)
        c.font = _fuente(9, True, BLANCO)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDE_CELDA
    ws.row_dimensions[fila_ini].height = 30

    idx_nivel = (
        list(df.columns).index(colorear_nivel) if colorear_nivel in df.columns else None
    )
    for i, (_, fila) in enumerate(df.iterrows()):
        r = fila_ini + 1 + i
        color_fila = None
        if idx_nivel is not None:
            color_fila = COLORES_MMI.get(str(fila.iloc[idx_nivel]).strip())
        for j, nombre in enumerate(df.columns, start=1):
            c = ws.cell(row=r, column=j, value=_valor_celda(fila.iloc[j - 1]))
            c.font = _fuente(9)
            c.border = BORDE_CELDA
            fmt = formatos.get(nombre) or _formato_columna(str(nombre))
            if fmt:
                c.number_format = fmt
            if color_fila:
                c.fill = _relleno(color_fila)
                if str(fila.iloc[idx_nivel]).strip() in NIVELES_TEXTO_BLANCO:
                    c.font = _fuente(9, color=BLANCO)
            elif i % 2 == 1:
                c.fill = _relleno(GRIS_FONDO)

    fila_fin = fila_ini + len(df)

    if fila_total and len(df):
        r = fila_fin + 1
        for j, nombre in enumerate(df.columns, start=1):
            c = ws.cell(row=r, column=j)
            c.fill = _relleno(AZUL_PRIMARIO)
            c.font = _fuente(9, True, BLANCO)
            c.border = BORDE_CELDA
            if j == 1:
                c.value = "TOTAL"
            elif nombre in columnas_total:
                letra = get_column_letter(j)
                c.value = f"=SUM({letra}{fila_ini + 1}:{letra}{fila_fin})"
                c.number_format = formatos.get(nombre) or _formato_columna(str(nombre)) or FMT_ENTERO
        fila_fin = r

    if autofiltro and len(df):
        ws.auto_filter.ref = (
            f"A{fila_ini}:{get_column_letter(n_col)}{fila_ini + len(df)}"
        )
    if congelar:
        ws.freeze_panes = ws.cell(row=fila_ini + 1, column=1)

    return fila_fin + 2


def _anchos(ws: Worksheet, anchos: dict[str, int] | None = None, defecto: int = 14) -> None:
    """Ancho de columnas: el indicado, o uno estimado por el contenido."""
    anchos = anchos or {}
    for col in range(1, ws.max_column + 1):
        letra = get_column_letter(col)
        if letra in anchos:
            ws.column_dimensions[letra].width = anchos[letra]
            continue
        largo = 0
        for fila in range(1, min(ws.max_row, 400) + 1):
            v = ws.cell(row=fila, column=col).value
            if v is None or (isinstance(v, str) and v.startswith("=")):
                continue
            largo = max(largo, len(str(v)))
        ws.column_dimensions[letra].width = min(max(largo + 2, 10), defecto if largo else 12)


def _tarjeta(
    ws: Worksheet, fila: int, col: int, etiqueta: str, valor: Any,
    *, formato: str | None = None, color: str = AZUL_PRIMARIO, nota: str = "",
) -> None:
    """Tarjeta de dos filas: rótulo pequeño arriba y cifra grande abajo."""
    ws.merge_cells(start_row=fila, start_column=col, end_row=fila, end_column=col + 1)
    r = ws.cell(row=fila, column=col, value=etiqueta.upper())
    r.font = _fuente(8, True, TEXTO_SUAVE)
    r.alignment = Alignment(horizontal="left", vertical="bottom", indent=1)

    ws.merge_cells(start_row=fila + 1, start_column=col, end_row=fila + 1, end_column=col + 1)
    v = ws.cell(row=fila + 1, column=col, value=valor)
    v.font = _fuente(16, True, color)
    v.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    if formato:
        v.number_format = formato
    for c in (col, col + 1):
        for f in (fila, fila + 1):
            ws.cell(row=f, column=c).fill = _relleno(BLANCO)
        ws.cell(row=fila + 1, column=c).border = Border(bottom=Side(style="medium", color=color))
    ws.row_dimensions[fila].height = 16
    ws.row_dimensions[fila + 1].height = 26
    if nota:
        ws.cell(row=fila, column=col).comment = None  # se deja la nota en el rótulo
        r.value = f"{etiqueta.upper()}  ·  {nota}"


def _vineta(ws: Worksheet, fila: int, texto: str, ancho: int, *, alto: int = 30) -> int:
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=ancho)
    c = ws.cell(row=fila, column=1, value="•  " + texto)
    c.font = _fuente(10)
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
    ws.row_dimensions[fila].height = alto
    return fila + 1


# ===========================================================================
# Hojas de detalle
# ===========================================================================

# Encabezados legibles para las hojas del informe. Las capas y los Excel de
# control conservan el nombre técnico; el diccionario de datos relaciona los dos.
TITULOS = {
    "MMI": "Intensidad (MMI)",
    "NIVEL_MMI": "Nivel Mercalli",
    "DESC_MMI": "Descripción",
    "DANO_MMI": "Daño potencial",
    "AREA_HUELLA_HA": "Área de la huella (ha)",
    "AREA_HA": "Área en secciones (ha)",
    "AF_PERSONA": "Personas expuestas",
    "AF_HOMBRES": "Hombres",
    "AF_MUJERES": "Mujeres",
    "AF_VIVIEND": "Viviendas",
    "AF_HOGARES": "Hogares",
    "PTOS_BOVINOS": "Predios del censo bovino",
    "ANIMALES": "Animales expuestos",
    "ESPECIE": "Especie",
    "PREDIOS_ESP": "Predios con la especie",
    "BOVINOS": "Bovinos",
    "BUFALINOS": "Bufalinos",
    "EQUINOS": "Equinos",
    "PORCINOS": "Porcinos",
    "OVINOS": "Ovinos",
    "CAPRINOS": "Caprinos",
    "OTROS": "Otras especies",
    "PLANTAS": "Plantas de leche",
    "PREDIOS_CATASTRALES": "Predios catastrales",
    "PREDIOS_CA": "Predios catastrales",
    "PTOS_BOV": "Predios censo bovino",
    "PL_ACTIVA": "Plantas activas",
    "PL_NOREGIS": "Plantas no registradas",
    "AREA_CAT_H": "Área catastral (ha)",
    "AREA_TOT": "Área total (ha)",
    "AREA_AFE": "Área en la huella (ha)",
    "PCT_AFE": "% del área",
    "MMI_MAY": "Banda dominante",
    "MMI_MAX": "Banda máxima",
    "DPTO_NOMB": "Departamento",
    "MPIO_NOMB": "Municipio",
    "COD_DIVI": "DIVIPOLA",
    "PREDIOS": "Predios catastrales",
    "nombre_pla": "Planta",
    "nombre_emp": "Empresa",
    "estado_pla": "Estado",
    "tipo_pla_1": "Tipo",
    "departam_1": "Departamento",
    "municipio": "Municipio",
    "volumen_6m": "Volumen 6 meses",
    "planta_id": "Id planta",
}

FORMATOS = {
    "Área de la huella (ha)": FMT_AREA,
    "Área en secciones (ha)": FMT_AREA,
    "Área total (ha)": FMT_AREA,
    "Área en la huella (ha)": FMT_AREA,
    "Área catastral (ha)": FMT_AREA,
    "Personas expuestas": FMT_ENTERO,
    "Hombres": FMT_ENTERO,
    "Mujeres": FMT_ENTERO,
    "Viviendas": FMT_ENTERO,
    "Hogares": FMT_ENTERO,
    "Predios del censo bovino": FMT_ENTERO,
    "Predios censo bovino": FMT_ENTERO,
    "Animales expuestos": FMT_ENTERO,
    "Plantas de leche": FMT_ENTERO,
    "Predios catastrales": FMT_ENTERO,
    "Plantas activas": FMT_ENTERO,
    "Plantas no registradas": FMT_ENTERO,
    "Volumen 6 meses": FMT_ENTERO,
    "% del área": FMT_DECIMAL,
    "Intensidad (MMI)": "0.0",
    "Banda dominante": "0.0",
    "Banda máxima": "0.0",
    **{
        etiqueta: FMT_ENTERO
        for etiqueta in (
            "Bovinos", "Bufalinos", "Equinos", "Porcinos", "Ovinos",
            "Caprinos", "Otras especies", "Predios con la especie",
            "PREDIOS", "Filas",
            # Una columna por banda en la hoja de ganadería: MMI 3.4, MMI 3.2…
        )
    },
}


def _formato_columna(titulo: str) -> str | None:
    """Formato numérico de una columna, con las bandas MMI como caso general."""
    if titulo in FORMATOS:
        return FORMATOS[titulo]
    if str(titulo).startswith("MMI "):
        return FMT_ENTERO
    return None


def _renombrar(df: pd.DataFrame) -> pd.DataFrame:
    return df.rename(columns={c: TITULOS.get(c, c) for c in df.columns})


def _hoja_por_intensidad(ws: Worksheet, por_banda: pd.DataFrame) -> dict[str, Any]:
    """Tabla de bandas de intensidad, coloreada con la escala del ShakeMap."""
    orden = [
        "MMI", "NIVEL_MMI", "DESC_MMI", "DANO_MMI", "AREA_HUELLA_HA",
        "AF_PERSONA", "AF_HOMBRES", "AF_MUJERES", "AF_VIVIEND", "AF_HOGARES",
        "PTOS_BOVINOS", "BOVINOS", "ANIMALES", "PLANTAS", "PREDIOS_CATASTRALES",
    ]
    cols = [c for c in orden if c in por_banda.columns]
    df = _renombrar(por_banda[cols].copy())

    fila = _titulo_seccion(ws, 1, "AFECTACIÓN POR BANDA DE INTENSIDAD", len(df.columns))
    fila = _parrafo(
        ws, fila,
        "Cada fila es una banda de intensidad del ShakeMap, de la más fuerte a la "
        "más débil, con los colores oficiales del USGS. Los elementos se cuentan "
        "una sola vez, en la banda que cubre la mayor parte de su área, así que "
        "las columnas SÍ se pueden sumar: la fila TOTAL lo hace con fórmulas.",
        len(df.columns), alto=48,
    )
    fila_encabezado = fila
    sumables = [
        t for t in df.columns
        if t not in ("Intensidad (MMI)", "Nivel Mercalli", "Descripción", "Daño potencial")
    ]
    fin = _escribir_tabla(
        ws, df, fila_encabezado,
        formatos=FORMATOS, colorear_nivel="Nivel Mercalli",
        fila_total=True, columnas_total=sumables, congelar=False,
    )
    _anchos(ws, defecto=20)
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 16
    return {
        "hoja": ws.title,
        "fila_total": fin - 2,
        "columnas": {t: get_column_letter(i + 1) for i, t in enumerate(df.columns)},
    }


def _hoja_tabla_simple(
    ws: Worksheet, df: pd.DataFrame, titulo: str, intro: str,
    *, colorear: bool = True, totales: Sequence[str] = (),
) -> dict[str, Any]:
    if df is None or not len(df):
        _titulo_seccion(ws, 1, titulo, 6)
        _parrafo(ws, 3, "Esta corrida no generó registros para esta hoja.", 6, alto=24)
        return {"hoja": ws.title, "filas": 0, "columnas": {}}

    d = _renombrar(df.copy())
    fila = _titulo_seccion(ws, 1, titulo, len(d.columns))
    fila = _parrafo(ws, fila, intro, len(d.columns), alto=42)
    nivel = "Nivel Mercalli" if (colorear and "Nivel Mercalli" in d.columns) else None
    cols_total = [TITULOS.get(c, c) for c in totales if TITULOS.get(c, c) in d.columns]
    fin = _escribir_tabla(
        ws, d, fila,
        formatos=FORMATOS, colorear_nivel=nivel,
        fila_total=bool(cols_total), columnas_total=cols_total,
    )
    _anchos(ws, defecto=22)
    return {
        "hoja": ws.title,
        "filas": len(d),
        "primera_fila_datos": fila + 1,
        "ultima_fila_datos": fila + len(d),
        "fila_total": fin - 2 if cols_total else None,
        "columnas": {t: get_column_letter(i + 1) for i, t in enumerate(d.columns)},
    }


def _hoja_ganaderia(ws: Worksheet, ganaderia: pd.DataFrame) -> dict[str, Any]:
    """Animales expuestos por especie y por banda de intensidad.

    El censo del ICA no es solo bovinos: trae búfalos, equinos, porcinos,
    ovinos, caprinos y otras especies. Reportar únicamente el ciclo de aftosa
    deja por fuera una parte nada despreciable del hato expuesto.
    """
    if ganaderia is None or not len(ganaderia):
        _titulo_seccion(ws, 1, "GANADERÍA EXPUESTA POR ESPECIE", 4)
        _parrafo(
            ws, 3,
            "El censo cargado no trae desglose por especie, así que esta hoja "
            "queda vacía.", 4, alto=26,
        )
        return {"hoja": ws.title, "filas": 0, "columnas": {}}

    d = _renombrar(ganaderia.copy())
    fila = _titulo_seccion(ws, 1, "GANADERÍA EXPUESTA POR ESPECIE", len(d.columns))
    fila = _parrafo(
        ws, fila,
        "Animales dentro de la huella del sismo, abiertos por especie y por banda "
        "de intensidad. «Predios con la especie» son cuántos predios del censo "
        "reportan al menos un animal de esa especie: un mismo predio puede "
        "aparecer en varias filas, así que esa columna NO se suma. Las columnas "
        "de animales sí: cada animal se cuenta una sola vez.",
        len(d.columns), alto=56,
    )
    sumables = [c for c in d.columns if c not in ("Especie", "Predios con la especie")]
    fin = _escribir_tabla(
        ws, d, fila, formatos=FORMATOS, colorear_nivel=None,
        fila_total=True, columnas_total=sumables, congelar=False, autofiltro=False,
    )
    _anchos(ws, defecto=18)
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 20
    return {
        "hoja": ws.title,
        "filas": len(d),
        "primera_fila_datos": fila + 1,
        "ultima_fila_datos": fila + len(d),
        "fila_total": fin - 2,
        "columnas": {t: get_column_letter(i + 1) for i, t in enumerate(d.columns)},
    }


def _hoja_metodologia(ws: Worksheet, metodologia: pd.DataFrame) -> None:
    fila = _titulo_seccion(ws, 1, "METODOLOGÍA", 2)
    fila = _parrafo(
        ws, fila,
        "Cómo se calculó cada cosa. Sirve para responder preguntas sobre el "
        "informe sin tener que abrir el código.",
        2, alto=30,
    )
    ws.cell(row=fila, column=1, value="Concepto").fill = _relleno(AZUL_OSCURO)
    ws.cell(row=fila, column=1).font = _fuente(9, True, BLANCO)
    ws.cell(row=fila, column=2, value="Definición").fill = _relleno(AZUL_OSCURO)
    ws.cell(row=fila, column=2).font = _fuente(9, True, BLANCO)
    ws.row_dimensions[fila].height = 22

    for i, (_, r) in enumerate(metodologia.iterrows()):
        f = fila + 1 + i
        a = ws.cell(row=f, column=1, value=str(r.iloc[0]))
        a.font = _fuente(9, True, AZUL_PRIMARIO)
        a.alignment = Alignment(vertical="top", wrap_text=True, indent=1)
        b = ws.cell(row=f, column=2, value=str(r.iloc[1]))
        b.font = _fuente(9)
        b.alignment = Alignment(vertical="top", wrap_text=True, indent=1)
        relleno = GRIS_FONDO if i % 2 else BLANCO
        for c in (1, 2):
            ws.cell(row=f, column=c).fill = _relleno(relleno)
            ws.cell(row=f, column=c).border = BORDE_CELDA
        ws.row_dimensions[f].height = max(30, min(len(str(r.iloc[1])) // 1.35, 150))

    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 118
    ws.freeze_panes = ws.cell(row=fila + 1, column=1)


def _hoja_diccionario(ws: Worksheet, columnas_por_archivo: dict[str, list[str]]) -> None:
    """Diccionario con las columnas que realmente trae esta corrida."""
    # Dónde aparece cada columna. Las de banda (I2_8_HA…) se agrupan bajo un
    # solo comodín para no repetir una fila por cada banda del sismo.
    donde: dict[str, list[str]] = {}
    for archivo, columnas in sorted(columnas_por_archivo.items()):
        etiqueta = _etiqueta_archivo(archivo)
        for col in columnas:
            clave = "I#_#_HA" if _es_columna_banda(col) else col
            donde.setdefault(clave, [])
            if etiqueta not in donde[clave]:
                donde[clave].append(etiqueta)

    filas = []
    for col, grupo, origen, definicion in CATALOGO:
        archivos = donde.pop(col, [])
        if not archivos:
            continue
        filas.append([col, grupo, ", ".join(archivos), origen, definicion])
    # Columnas presentes que el catálogo no describe: se listan igual, para que
    # nadie se quede con una columna sin explicación.
    for col, archivos in sorted(donde.items()):
        filas.append([col, "Sin clasificar", ", ".join(archivos), "—",
                      "Columna heredada de la capa de origen; no se usa en el análisis."])

    df = pd.DataFrame(
        filas, columns=["Columna", "Grupo", "Aparece en", "Campo de origen", "Qué significa"]
    )

    fila = _titulo_seccion(ws, 1, "DICCIONARIO DE DATOS", 5)
    fila = _parrafo(
        ws, fila,
        "Qué significa cada columna de los archivos entregados. Las hojas de este "
        "informe usan títulos en español; los shapefiles y sus Excel de control "
        "usan el nombre técnico de esta primera columna, porque el formato "
        "shapefile no admite más de 10 caracteres por campo.",
        5, alto=44,
    )

    ws.cell(row=fila, column=1)
    for j, nombre in enumerate(df.columns, start=1):
        c = ws.cell(row=fila, column=j, value=nombre)
        c.fill = _relleno(AZUL_OSCURO)
        c.font = _fuente(9, True, BLANCO)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDE_CELDA
    ws.row_dimensions[fila].height = 22

    grupo_previo = None
    for i, (_, r) in enumerate(df.iterrows()):
        f = fila + 1 + i
        nuevo_grupo = r["Grupo"] != grupo_previo
        grupo_previo = r["Grupo"]
        for j, nombre in enumerate(df.columns, start=1):
            c = ws.cell(row=f, column=j, value=str(r.iloc[j - 1]))
            c.font = _fuente(9, negrita=(j == 1))
            c.alignment = Alignment(vertical="top", wrap_text=(j >= 3), indent=1)
            c.border = BORDE_CELDA
            c.fill = _relleno(GRIS_FONDO if i % 2 else BLANCO)
            if j == 1:
                c.font = _fuente(9, True, AZUL_PRIMARIO)
            if j == 2 and nuevo_grupo:
                c.font = _fuente(9, True, TEXTO)
        # El alto lo manda la celda que más líneas necesite: la definición o la
        # lista de archivos. Calcularlo solo sobre la definición dejaba cortada
        # la columna «Aparece en» cuando una columna sale en muchas capas.
        lineas_def = len(str(r.iloc[4])) / 62.0
        lineas_arch = len(str(r.iloc[2])) / 30.0
        ws.row_dimensions[f].height = max(26, min(max(lineas_def, lineas_arch) * 14 + 8, 110))

    ws.auto_filter.ref = f"A{fila}:E{fila + len(df)}"
    ws.freeze_panes = ws.cell(row=fila + 1, column=1)
    for letra, ancho in (("A", 24), ("B", 20), ("C", 30), ("D", 30), ("E", 84)):
        ws.column_dimensions[letra].width = ancho


ETIQUETAS_ARCHIVO = {
    "HUELLA_SISMO_INTENSIDAD": "Huella del sismo",
    "SECCIONES_RURALES_AFECTADAS": "Secciones rurales",
    "SECCIONES_RURALES_AFECTADAS_PIEZAS": "Secciones rurales (piezas)",
    "SECCIONES_URBANAS_AFECTADAS": "Secciones urbanas",
    "SECCIONES_URBANAS_AFECTADAS_PIEZAS": "Secciones urbanas (piezas)",
    "MUNICIPIOS_AFECTADOS": "Municipios",
    "PLANTAS_LECHE_AFECTADAS": "Plantas de leche",
    "PREDIOS_BOVINOS_AFECTADOS": "Censo bovino",
    "PREDIOS_CATASTRALES_CON_BOVINOS": "Catastro",
    "PREDIOS_CATASTRALES_AFECTADOS": "Catastro (capa completa)",
}


def _etiqueta_archivo(nombre: str) -> str:
    """Nombre corto y legible del archivo, para la columna «Aparece en».

    Poner ahí el nombre completo con extensión llenaba la celda de ruido y
    obligaba a partirla en cuatro líneas; el diccionario se vuelve ilegible
    justo en la columna que dice dónde buscar.
    """
    tallo = Path(nombre).stem
    return ETIQUETAS_ARCHIVO.get(tallo, tallo.replace("_", " ").capitalize())


def _es_columna_banda(col: str) -> bool:
    """True para I2_8_HA, I10_0_HA… las columnas de hectáreas por banda."""
    s = str(col)
    return s.startswith("I") and s.endswith("_HA") and any(ch.isdigit() for ch in s)


def _ref(hoja: str, celda: str) -> str:
    """Referencia a otra hoja, entrecomillando el nombre si lleva espacios."""
    return f"'{hoja}'!{celda}" if " " in hoja else f"{hoja}!{celda}"


def _hoja_archivos(ws: Worksheet, archivos: pd.DataFrame, carpeta: str) -> None:
    fila = _titulo_seccion(ws, 1, "ARCHIVOS GENERADOS", 3)
    fila = _parrafo(
        ws, fila,
        f"Todo quedó en:\n{carpeta}\n\n"
        "Cada capa geográfica (.shp para abrir en QGIS o ArcGIS, .gpkg cuando es "
        "muy grande) viene con un Excel del mismo nombre que contiene su tabla "
        "completa, fila por fila, para revisarla sin necesidad de un programa de "
        "mapas. Este libro es el resumen; el detalle está en esos archivos.",
        3, alto=88,
    )
    if archivos is None or not len(archivos):
        _parrafo(ws, fila, "No se registraron archivos en esta corrida.", 3, alto=24)
        return
    _escribir_tabla(ws, archivos, fila, formatos={"Filas": FMT_ENTERO}, congelar=False)
    for letra, ancho in (("A", 44), ("B", 44), ("C", 12)):
        ws.column_dimensions[letra].width = ancho


def _hoja_resumen(
    ws: Worksheet,
    ctx: dict[str, Any],
    ref_banda: dict[str, Any],
    ref_mpio: dict[str, Any],
    ref_plantas: dict[str, Any],
    ref_gan: dict[str, Any],
) -> None:
    """Portada: qué es esto, las cifras clave y cómo leerlas."""
    ANCHO = 8
    for col in range(1, ANCHO + 1):
        ws.column_dimensions[get_column_letter(col)].width = 19
    for f in range(1, 60):
        for c in range(1, ANCHO + 1):
            ws.cell(row=f, column=c).fill = _relleno(GRIS_FONDO)

    _franja_tricolor(ws, 1, ANCHO)

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ANCHO)
    t = ws.cell(row=2, column=1, value="ANÁLISIS DE AFECTACIÓN POR SISMO")
    t.font = _fuente(20, True, AZUL_OSCURO)
    t.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[2].height = 34

    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=ANCHO)
    s = ws.cell(
        row=3, column=1,
        value="Unidad de Seguimiento de Precios de la Leche  ·  "
              "Ministerio de Agricultura y Desarrollo Rural",
    )
    s.font = _fuente(10, color=TEXTO_SUAVE)
    s.alignment = Alignment(vertical="center", indent=1)

    ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=ANCHO)
    d = ws.cell(
        row=4, column=1,
        value=f"Intensidad instrumental: {ctx['archivo_sismo']}   ·   "
              f"Procesado el {ctx['fecha_proceso']}   ·   "
              f"Bandas MMI {ctx['bandas'][0]:.1f} a {ctx['bandas'][-1]:.1f}",
    )
    d.font = _fuente(9, color=TEXTO_SUAVE)
    d.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[4].height = 18

    fila = _titulo_seccion(ws, 6, "QUÉ MUESTRA ESTE INFORME", ANCHO)
    fila = _parrafo(
        ws, fila,
        "Este informe estima QUÉ QUEDÓ EXPUESTO al sismo, no los daños ocurridos. "
        "Parte de la huella de intensidad instrumental del ShakeMap (USGS / Servicio "
        "Geológico Colombiano): polígonos que indican con qué fuerza se sintió el "
        "sismo en cada punto del territorio, medida en la escala de Mercalli "
        "Modificada.\n\n"
        "A diferencia de una inundación o un incendio, un sismo cubre el territorio "
        "de forma continua: no hay un borde entre lo afectado y lo no afectado, sino "
        "bandas de mayor a menor intensidad. Por eso a cada elemento —municipio, "
        "sección censal, planta de leche, predio— se le asigna la banda que cubre la "
        "mayor parte de su área, y se reporta además la banda más alta que lo toca.",
        ANCHO, alto=104,
    )

    fila = _titulo_seccion(ws, fila, "CIFRAS CLAVE", ANCHO)

    hb, cb = ref_banda["hoja"], ref_banda["columnas"]
    tb = ref_banda["fila_total"]

    def celda_banda(titulo: str) -> str | None:
        letra = cb.get(titulo)
        return _ref(hb, f"{letra}{tb}") if letra else None

    nivel_max, desc_max, _perc, dano_max = ctx["nivel_max"]
    f_area = celda_banda("Área de la huella (ha)")
    f_pers = celda_banda("Personas expuestas")
    f_viv = celda_banda("Viviendas")
    f_bov = celda_banda("Predios del censo bovino")
    f_ani = celda_banda("Animales expuestos")
    f_pla = celda_banda("Plantas de leche")
    f_cat = celda_banda("Predios catastrales")

    f_mpio = None
    if ref_mpio.get("filas"):
        col = ref_mpio["columnas"].get("Municipio") or "A"
        f_mpio = (
            f"=COUNTA({_ref(ref_mpio['hoja'], col + str(ref_mpio['primera_fila_datos']))}"
            f":{col}{ref_mpio['ultima_fila_datos']})"
        )
    f_act = None
    if ref_plantas.get("filas"):
        col = ref_plantas["columnas"].get("Estado")
        if col:
            rango = (
                f"{_ref(ref_plantas['hoja'], col + str(ref_plantas['primera_fila_datos']))}"
                f":{col}{ref_plantas['ultima_fila_datos']}"
            )
            f_act = f'=COUNTIF({rango},"Activa")'

    # Tarjetas de especie: se resuelven por SUMIF contra la hoja de ganadería,
    # no por posición, para que sigan sirviendo si cambia el orden o si el censo
    # trae otras especies.
    def celda_especie(nombre: str) -> Any:
        respaldo = ctx.get("especies", {}).get(nombre, 0)
        if not ref_gan.get("filas"):
            return respaldo
        col_esp = ref_gan["columnas"].get("Especie")
        col_ani = ref_gan["columnas"].get("Animales expuestos")
        if not (col_esp and col_ani):
            return respaldo
        ini, fin = ref_gan["primera_fila_datos"], ref_gan["ultima_fila_datos"]
        hoja = ref_gan["hoja"]
        rango_esp = f"{_ref(hoja, col_esp + str(ini))}:{col_esp}{fin}"
        rango_ani = f"{_ref(hoja, col_ani + str(ini))}:{col_ani}{fin}"
        return f'=SUMIF({rango_esp},"{nombre}",{rango_ani})'

    # Las cuatro especies con más animales; el resto queda en su hoja.
    principales = sorted(
        ctx.get("especies", {}).items(), key=lambda kv: kv[1], reverse=True
    )[:4]
    while len(principales) < 4:
        principales.append(("", 0))

    tarjetas = [
        ("Nivel Mercalli máximo", f"{nivel_max} — {desc_max}", None, BANDERA_ROJO),
        ("Daño potencial esperado", dano_max, None, AZUL_PRIMARIO),
        ("Área de la huella (km²)", f"={f_area}/100" if f_area else ctx["area_huella_km2"],
         FMT_ENTERO, AZUL_PRIMARIO),
        ("Municipios afectados", f_mpio or ctx["n_municipios"], FMT_ENTERO, AZUL_PRIMARIO),

        ("Personas expuestas", f"={f_pers}" if f_pers else ctx["personas"],
         FMT_ENTERO, AZUL_PRIMARIO),
        ("Viviendas expuestas", f"={f_viv}" if f_viv else 0, FMT_ENTERO, AZUL_PRIMARIO),
        ("Secciones rurales", ctx["n_sec_rurales"], FMT_ENTERO, AZUL_CLARO),
        ("Secciones urbanas", ctx["n_sec_urbanas"], FMT_ENTERO, AZUL_CLARO),

        ("Plantas de leche", f"={f_pla}" if f_pla else ctx["n_plantas"],
         FMT_ENTERO, BANDERA_ROJO),
        ("De ellas, activas", f_act or ctx["plantas_por_estado"].get("Activa", 0),
         FMT_ENTERO, BANDERA_ROJO),
        ("Predios del censo", f"={f_bov}" if f_bov else ctx["n_bovinos"],
         FMT_ENTERO, AZUL_PRIMARIO),
        ("Animales expuestos · todas las especies",
         f"={f_ani}" if f_ani else ctx["animales"], FMT_ENTERO, AZUL_PRIMARIO),
    ]
    for nombre, cantidad in principales:
        if nombre:
            tarjetas.append((nombre, celda_especie(nombre), FMT_ENTERO, AZUL_CLARO))
        else:
            tarjetas.append(("", "", None, AZUL_CLARO))
    tarjetas += [
        ("Predios catastrales", f"={f_cat}" if f_cat else ctx["n_predios"],
         FMT_ENTERO, AZUL_PRIMARIO),
        ("Área catastral (ha)", ctx["area_catastral_ha"], FMT_ENTERO, AZUL_PRIMARIO),
        ("Predios con censo bovino", ctx["n_predios_con_bovinos"], FMT_ENTERO, AZUL_CLARO),
        ("Plantas sin coordenadas", ctx["n_plantas_sin_coord"], FMT_ENTERO, AMBAR_TEXTO),
    ]
    for i, (etiqueta, valor, formato, color) in enumerate(tarjetas):
        f = fila + (i // 4) * 3
        c = 1 + (i % 4) * 2
        _tarjeta(ws, f, c, etiqueta, valor, formato=formato, color=color)
    fila = fila + ((len(tarjetas) + 3) // 4) * 3 + 1

    fila = _titulo_seccion(ws, fila, "CÓMO LEER ESTAS CIFRAS", ANCHO)
    for texto in [
        "«Personas expuestas» no son damnificados. Es la población del Censo "
        "Nacional 2018 (DANE) repartida en proporción al área que quedó dentro de "
        "la huella: mide cuánta gente vive donde se sintió el sismo.",
        "«Banda dominante» es la intensidad que cubre la mayor parte de cada "
        "elemento, y es la afectación que se le asigna. «Banda máxima» es la más "
        "alta que lo toca, aunque sea en una esquina: para alertar importa el peor caso.",
        "Los totales por banda se pueden sumar sin miedo: cada municipio, planta o "
        "predio se cuenta una sola vez, en su banda dominante.",
        "El porcentaje de área afectada suele dar 100 % y no informa nada: la huella "
        "de un sismo es continua y cubre el elemento entero. Lo que informa es la banda.",
        "Las plantas sin coordenadas no se pueden ubicar dentro de la huella y no "
        "entran en ninguna cifra. Se listan aparte para georreferenciarlas.",
    ]:
        fila = _vineta(ws, fila, texto, ANCHO, alto=32)

    fila += 1
    fila = _titulo_seccion(ws, fila, "QUÉ HAY EN CADA HOJA", ANCHO)
    contenido = [
        ("Por intensidad", "Cuánto territorio, población, ganado y plantas quedó en "
                           "cada banda. Es el cuadro que resume todo."),
        ("Municipios", "Lo mismo, municipio por municipio, con su banda dominante."),
        ("Ganadería por especie", "Animales expuestos por especie y por banda: bovinos, búfalos, equinos, porcinos, ovinos, caprinos y otros."),
        ("Plantas de leche", "Las plantas dentro de la huella, con estado y nivel."),
        ("Plantas sin ubicar", "Plantas sin coordenadas en la base: hay que georreferenciarlas."),
        ("Catastro por municipio", "Predios catastrales y hectáreas por municipio y banda."),
        ("Metodología", "Cómo se calculó cada cosa."),
        ("Diccionario de datos", "Qué significa cada columna de los archivos entregados."),
        ("Archivos generados", "Qué archivo es cada uno y dónde quedaron."),
    ]
    for nombre, que in contenido:
        ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=2)
        a = ws.cell(row=fila, column=1, value=nombre)
        a.font = _fuente(9, True, AZUL_PRIMARIO)
        a.alignment = Alignment(vertical="top", indent=1)
        ws.merge_cells(start_row=fila, start_column=3, end_row=fila, end_column=ANCHO)
        b = ws.cell(row=fila, column=3, value=que)
        b.font = _fuente(9)
        b.alignment = Alignment(vertical="top", wrap_text=True, indent=1)
        ws.row_dimensions[fila].height = 26
        fila += 1

    fila += 1
    _parrafo(
        ws, fila,
        f"Generado automáticamente por el Centro de Procesos USPL  ·  "
        f"Proceso «Afectaciones por sismo»  ·  Cálculos en {ctx['crs']} "
        f"(MAGNA-SIRGAS Origen Nacional)  ·  {ctx['segundos']} s de proceso.",
        ANCHO, alto=30, fondo=AMBAR_FONDO, color=AMBAR_TEXTO,
    )
    ws.sheet_view.showGridLines = False


# ===========================================================================
# Punto de entrada
# ===========================================================================

def escribir_libro(
    ruta: Path,
    *,
    contexto: dict[str, Any],
    por_banda: pd.DataFrame,
    municipios: pd.DataFrame,
    plantas: pd.DataFrame,
    plantas_sin_coord: pd.DataFrame,
    catastro_mpio: pd.DataFrame,
    ganaderia: pd.DataFrame,
    archivos: pd.DataFrame,
    metodologia: pd.DataFrame,
    columnas_por_archivo: dict[str, list[str]],
    log: Callable[[str], None] = _nada,
) -> Path:
    """Arma el libro ejecutivo y lo guarda en `ruta`."""
    wb = Workbook()
    ws_resumen = wb.active
    ws_resumen.title = "Resumen ejecutivo"
    ws_banda = wb.create_sheet("Por intensidad")
    ws_mpio = wb.create_sheet("Municipios")
    ws_gan = wb.create_sheet("Ganadería por especie")
    ws_plantas = wb.create_sheet("Plantas de leche")
    ws_sin = wb.create_sheet("Plantas sin ubicar")
    ws_cat = wb.create_sheet("Catastro por municipio")
    ws_met = wb.create_sheet("Metodología")
    ws_dic = wb.create_sheet("Diccionario de datos")
    ws_arch = wb.create_sheet("Archivos generados")

    # Las hojas de detalle primero: la portada las referencia con fórmulas y
    # necesita saber en qué fila quedó cada total.
    ref_banda = _hoja_por_intensidad(ws_banda, por_banda)

    cols_mpio = [
        c for c in [
            "DPTO_NOMB", "MPIO_NOMB", "COD_DIVI", "MMI_MAY", "NIVEL_MMI", "DESC_MMI",
            "AREA_TOT", "AREA_AFE", "PCT_AFE", "AF_PERSONA", "AF_VIVIEND",
            "PREDIOS_CA", "AREA_CAT_H", "PTOS_BOV", "BOVINOS", "BUFALINOS",
            "EQUINOS", "PORCINOS", "OVINOS", "CAPRINOS", "OTROS", "PLANTAS",
            "PL_ACTIVA", "PL_NOREGIS",
        ]
        if municipios is not None and c in municipios.columns
    ]
    ref_mpio = _hoja_tabla_simple(
        ws_mpio,
        municipios[cols_mpio] if cols_mpio else municipios,
        "MUNICIPIOS AFECTADOS",
        "Un municipio por fila, ordenado de mayor a menor intensidad. El color es "
        "el de la escala oficial del ShakeMap. La fila TOTAL suma con fórmulas.",
        totales=["AF_PERSONA", "AF_VIVIEND", "PREDIOS_CA", "PTOS_BOV", "BOVINOS",
                 "BUFALINOS", "EQUINOS", "PORCINOS", "OVINOS", "CAPRINOS",
                 "OTROS", "PLANTAS", "PL_ACTIVA", "PL_NOREGIS"],
    )

    cols_pl = [
        c for c in [
            "nombre_pla", "nombre_emp", "tipo_pla_1", "estado_pla", "departam_1",
            "municipio", "volumen_6m", "MMI", "NIVEL_MMI", "DESC_MMI", "planta_id",
        ]
        if plantas is not None and c in plantas.columns
    ]
    ref_plantas = _hoja_tabla_simple(
        ws_plantas,
        plantas[cols_pl] if cols_pl else plantas,
        "PLANTAS DE LECHE DENTRO DE LA HUELLA",
        "Plantas en estado Activa y No registrada que caen dentro de la huella del "
        "sismo, con la intensidad del punto donde están.",
    )

    _hoja_tabla_simple(
        ws_sin, plantas_sin_coord,
        "PLANTAS SIN COORDENADAS",
        "Plantas de los estados solicitados que no tienen coordenadas en la base y "
        "por lo tanto NO se pudieron ubicar dentro de la huella. No entran en "
        "ninguna cifra del informe: hay que georreferenciarlas.",
        colorear=False,
    )

    _hoja_tabla_simple(
        ws_cat, catastro_mpio,
        "CATASTRO POR MUNICIPIO Y BANDA",
        "Predios catastrales y hectáreas de terreno dentro de la huella, abiertos "
        "por municipio y banda de intensidad.",
        totales=["PREDIOS", "AREA_HA"],
    )

    ref_gan = _hoja_ganaderia(ws_gan, ganaderia)
    _hoja_metodologia(ws_met, metodologia)
    _hoja_diccionario(ws_dic, columnas_por_archivo)
    _hoja_archivos(ws_arch, archivos, contexto.get("carpeta", ""))
    _hoja_resumen(ws_resumen, contexto, ref_banda, ref_mpio, ref_plantas, ref_gan)

    wb.active = 0
    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    log(f"   ✓ {ruta.name}  (informe ejecutivo, {len(wb.sheetnames)} hojas)")
    return ruta
