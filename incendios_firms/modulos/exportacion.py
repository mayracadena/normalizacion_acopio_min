# -*- coding: utf-8 -*-
"""
Exportacion de resultados: shapefiles, libro de Excel y archivo de metadatos.

Nota sobre shapefiles: el formato solo admite nombres de campo de 10
caracteres y no guarda tipos de fecha con hora. Por eso se renombran los
campos antes de escribir y se deja la equivalencia completa en el Excel y en
el archivo de metadatos.
"""

import os

import pandas as pd
import geopandas as gpd

from .utils import acortar_campos_shp, timestamp

# Nombres largos -> nombres cortos legibles dentro del shapefile
MAPA_CAMPOS = {
    "num_predial": "NUM_PRED",
    "area_pred_ha": "AREA_PRED",
    "area_afec_ha": "AREA_AFEC",
    "pct_afec": "PCT_AFEC",
    "dist_inc_m": "DIST_M",
    "nivel_afec": "NIVEL",
    "tipo_afec": "TIPO_AFEC",
    "id_area": "ID_AREA",
    "area_ha": "AREA_HA",
    "n_puntos": "N_PUNTOS",
    "fecha_ini": "FECHA_INI",
    "fecha_fin": "FECHA_FIN",
    "frp_max": "FRP_MAX",
    "frp_sum": "FRP_SUM",
    "fecha_hora": "FECHA_HORA",
    "confidence": "CONFIANZA",
    "brightness": "BRILLO",
    "bright_ti4": "BRIGHT_TI4",
    "bright_ti5": "BRIGHT_TI5",
    "res_nom_m": "RES_NOM_M",
    "cabezas": "CABEZAS",
    "sensores": "SENSORES",
    "daynight": "DIA_NOCHE",
}


class Exportador:

    def __init__(self, carpeta_salida, logger, etiqueta=None):
        self.carpeta = carpeta_salida
        self.logger = logger
        self.ts = etiqueta or timestamp()
        os.makedirs(self.carpeta, exist_ok=True)
        self.archivos = []

    # ------------------------------------------------------------------
    def guardar_shp(self, gdf, nombre, crs_salida=None):
        """Guarda un GeoDataFrame como shapefile con nombres de campo validos."""
        if gdf is None or gdf.empty:
            self.logger.warning(f"  '{nombre}' esta vacio: no se genera shapefile.")
            return None

        salida = gdf.copy()
        if crs_salida:
            salida = salida.to_crs(crs_salida)

        # Los shapefiles no manejan datetime con hora: se pasa a texto
        for col in salida.columns:
            if col == salida.geometry.name:
                continue
            if pd.api.types.is_datetime64_any_dtype(salida[col]):
                salida[col] = salida[col].astype(str)
            elif salida[col].dtype == object:
                salida[col] = salida[col].astype(str).replace("nan", "")

        salida, equivalencias = acortar_campos_shp(salida, MAPA_CAMPOS)

        ruta = os.path.join(self.carpeta, f"{nombre}_{self.ts}.shp")
        salida.to_file(ruta, driver="ESRI Shapefile", encoding="utf-8")
        self.archivos.append(ruta)
        self.logger.info(f"  Shapefile generado: {os.path.basename(ruta)} "
                         f"({len(salida):,} registros, {salida.crs.to_string()})")
        return ruta

    # ------------------------------------------------------------------
    def guardar_excel(self, hojas, nombre="reporte_incendios"):
        """
        Escribe un libro de Excel. 'hojas' es un diccionario
        {nombre_hoja: DataFrame}. Las geometrias se descartan.
        """
        ruta = os.path.join(self.carpeta, f"{nombre}_{self.ts}.xlsx")

        with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
            escritas = 0
            for hoja, df in hojas.items():
                if df is None or len(df) == 0:
                    continue
                tabla = df.copy()
                if isinstance(tabla, gpd.GeoDataFrame):
                    tabla = pd.DataFrame(tabla.drop(columns=tabla.geometry.name))
                tabla.to_excel(writer, sheet_name=hoja[:31], index=False)
                escritas += 1

            if escritas == 0:
                pd.DataFrame({"Aviso": ["No se generaron resultados."]}).to_excel(
                    writer, sheet_name="Resumen", index=False)

        self._formatear_excel(ruta)
        self.archivos.append(ruta)
        self.logger.info(f"  Excel generado: {os.path.basename(ruta)}")
        return ruta

    # ------------------------------------------------------------------
    def _formatear_excel(self, ruta):
        """Ajusta ancho de columnas, congela encabezado y aplica estilo."""
        try:
            from openpyxl import load_workbook
            from openpyxl.styles import Font, PatternFill, Alignment
            from openpyxl.utils import get_column_letter

            wb = load_workbook(ruta)
            relleno = PatternFill("solid", fgColor="1B4F72")
            fuente = Font(color="FFFFFF", bold=True, size=10)

            for ws in wb.worksheets:
                for celda in ws[1]:
                    celda.fill = relleno
                    celda.font = fuente
                    celda.alignment = Alignment(horizontal="center", vertical="center",
                                                wrap_text=True)
                ws.freeze_panes = "A2"

                for i, columna in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 200)), 1):
                    largo = max((len(str(c.value)) for c in columna if c.value is not None),
                                default=10)
                    ws.column_dimensions[get_column_letter(i)].width = min(max(largo + 2, 10), 45)

                if ws.max_row > 1:
                    ws.auto_filter.ref = ws.dimensions

            wb.save(ruta)
        except Exception as e:
            self.logger.warning(f"  No se pudo aplicar formato al Excel: {e}")

    # ------------------------------------------------------------------
    def guardar_metadata(self, parametros, estadisticas, nombre="metadata"):
        """Deja constancia de con que parametros se corrio el analisis."""
        ruta = os.path.join(self.carpeta, f"{nombre}_{self.ts}.txt")
        with open(ruta, "w", encoding="utf-8") as f:
            f.write("=" * 74 + "\n")
            f.write("MONITOREO DE INCENDIOS - PUNTOS DE CALOR NASA FIRMS\n")
            f.write("Unidad de Seguimiento de Precios de la Leche (USPL)\n")
            f.write("Direccion de Cadenas Pecuarias, Pesqueras y Acuicolas - MADR\n")
            f.write("=" * 74 + "\n\n")

            f.write("PARAMETROS DE EJECUCION\n")
            f.write("-" * 74 + "\n")
            for k, v in parametros.items():
                f.write(f"  {k:.<40} {v}\n")

            f.write("\nRESULTADOS\n")
            f.write("-" * 74 + "\n")
            for k, v in estadisticas.items():
                f.write(f"  {k:.<40} {v}\n")

            f.write("\nARCHIVOS GENERADOS\n")
            f.write("-" * 74 + "\n")
            for a in self.archivos:
                f.write(f"  - {os.path.basename(a)}\n")

            f.write("\nADVERTENCIAS METODOLOGICAS\n")
            f.write("-" * 74 + "\n")
            f.write(
                "  1. Los puntos de calor FIRMS son anomalias termicas, no incendios\n"
                "     confirmados. Incluyen quemas agricolas controladas, antorchas de\n"
                "     gas, hornos y volcanes activos.\n"
                "  2. Los datos NRT son reemplazados por el producto estandar de calidad\n"
                "     cientifica entre 2 y 3 meses despues (hasta 5). Para series\n"
                "     historicas oficiales se recomienda redescargar.\n"
                "  3. El area reportada corresponde a la huella del pixel observado o a\n"
                "     la envolvente del grupo de detecciones, NO a area quemada medida.\n"
                "     Para superficie quemada usar el metodo de producto de area quemada.\n"
                "  4. El buffer por error de GPS aplicado a los puntos del censo bovino\n"
                "     reconoce la incertidumbre posicional del levantamiento en campo.\n"
                "  5. Fuente de los datos: NASA FIRMS / LANCE / EOSDIS. Se sugiere citar\n"
                "     tambien el monitoreo oficial del IDEAM (puntosdecalor.ideam.gov.co).\n")

        self.archivos.append(ruta)
        self.logger.info(f"  Metadatos: {os.path.basename(ruta)}")
        return ruta


# ===========================================================================
# Construccion de la hoja resumen
# ===========================================================================
def construir_resumen(parametros, gdf_puntos, gdf_areas, bovinos, terrenos):
    """Arma el DataFrame de la hoja 'Resumen' del Excel."""
    filas = [
        ("Fecha de ejecucion", pd.Timestamp.now().strftime("%Y-%m-%d %H:%M")),
        ("Periodo analizado", f"{parametros.get('Fecha inicial')} a {parametros.get('Fecha final')}"),
        ("Sensores consultados", parametros.get("Sensores", "")),
        ("Metodo de construccion de area", parametros.get("Metodo de area", "")),
        ("", ""),
        ("Puntos de calor descargados", f"{len(gdf_puntos):,}"),
        ("Areas / eventos generados", f"{len(gdf_areas):,}"),
        ("Superficie total de areas (ha)",
         f"{gdf_areas['area_ha'].sum():,.2f}" if len(gdf_areas) else "0"),
        ("", ""),
    ]

    if bovinos is not None and len(bovinos):
        filas.append(("Puntos del censo bovino afectados", f"{len(bovinos):,}"))
        for nivel in ["ALTO", "MEDIO", "BAJO"]:
            sub = bovinos[bovinos["nivel_afec"] == nivel]
            texto = f"{len(sub):,} predios"
            if "cabezas" in sub.columns and sub["cabezas"].notna().any():
                texto += f" | {sub['cabezas'].sum():,.0f} bovinos"
            filas.append((f"   Nivel {nivel}", texto))
        if "cabezas" in bovinos.columns and bovinos["cabezas"].notna().any():
            filas.append(("Total bovinos en riesgo", f"{bovinos['cabezas'].sum():,.0f}"))
    else:
        filas.append(("Puntos del censo bovino afectados", "0"))

    filas.append(("", ""))

    if terrenos is not None and len(terrenos):
        filas.append(("Terrenos catastrales afectados", f"{len(terrenos):,}"))
        filas.append(("Area quemada dentro de predios (ha)",
                      f"{terrenos['area_afec_ha'].sum():,.2f}"))
        for nivel in ["ALTO", "MEDIO", "BAJO"]:
            n = (terrenos["nivel_afec"] == nivel).sum()
            filas.append((f"   Nivel {nivel}", f"{n:,} terrenos"))
    else:
        filas.append(("Terrenos catastrales afectados", "0"))

    return pd.DataFrame(filas, columns=["Indicador", "Valor"])
