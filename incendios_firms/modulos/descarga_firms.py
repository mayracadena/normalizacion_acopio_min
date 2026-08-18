# -*- coding: utf-8 -*-
"""
Descarga de puntos de calor desde la API de NASA FIRMS.

Endpoint por area (el unico vigente):
    https://firms.modaps.eosdis.nasa.gov/api/area/csv/{MAP_KEY}/{SENSOR}/{W,S,E,N}/{DIAS}/{FECHA_INICIO}

NOTA: el endpoint por pais (/api/country/...) fue retirado por NASA y hoy
responde HTTP 400 "Invalid API call" para cualquier combinacion de parametros.
Se consulta el rectangulo que envuelve a Colombia y luego se recorta el
resultado contra el limite nacional (config/limite_colombia.geojson), porque
ese rectangulo tambien alcanza franjas de Venezuela, Brasil, Peru, Ecuador,
Panama y Nicaragua.

Limitaciones de la API (verificadas contra el servicio):
    - Maximo 5 dias por consulta -> el modulo parte el rango automaticamente.
      El rango cuenta HACIA ADELANTE desde la fecha inicial.
    - Limite de 5.000 transacciones cada 10 minutos por MAP_KEY.
    - Los datos NRT se reemplazan por producto estandar a los 2-3 meses.
    - Los productos NRT no traen el campo 'type', asi que el filtro de
      "solo fuego de vegetacion" no puede aplicarse sobre ellos.
"""

import io
import os
import time
from datetime import datetime, timedelta

import requests
import pandas as pd
import geopandas as gpd

from .utils import CRS_GEO

BASE = "https://firms.modaps.eosdis.nasa.gov"

# Rectangulo envolvente de Colombia: oeste,sur,este,norte.
# Se abre hasta -82 para cubrir el archipielago de San Andres y Malpelo.
BBOX_COLOMBIA = "-82,-4.5,-66.5,13.6"

# Maximo de dias por consulta que acepta el endpoint /api/area/
MAX_DIAS_CONSULTA = 5

# Limite nacional usado para recortar. Se genero a partir de geoBoundaries
# (gbOpen COL ADM0) mas los territorios insulares.
RUTA_LIMITE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                           "config", "limite_colombia.geojson")

# Sensores disponibles. 'res_m' es el tamano nominal del pixel en metros,
# usado como respaldo cuando el CSV no trae los campos scan/track.
SENSORES = {
    "VIIRS_NOAA20_NRT": {"etiqueta": "VIIRS NOAA-20 (375 m)", "res_m": 375, "conf": "cat"},
    "VIIRS_NOAA21_NRT": {"etiqueta": "VIIRS NOAA-21 (375 m)", "res_m": 375, "conf": "cat"},
    "VIIRS_SNPP_NRT":   {"etiqueta": "VIIRS S-NPP (375 m)",   "res_m": 375, "conf": "cat"},
    "MODIS_NRT":        {"etiqueta": "MODIS Terra/Aqua (1 km)", "res_m": 1000, "conf": "num"},
}

ORDEN_CONF_CAT = {"l": 1, "n": 2, "h": 3}   # low / nominal / high

# Significado del campo 'type' en FIRMS
TIPOS_FIRMS = {
    0: "Fuego de vegetacion (presunto)",
    1: "Volcan activo",
    2: "Otra fuente estatica terrestre",
    3: "Fuego en alta mar",
}


class DescargadorFIRMS:

    def __init__(self, map_key, logger):
        self.map_key = (map_key or "").strip()
        self.logger = logger

    # ------------------------------------------------------------------
    def verificar_map_key(self):
        """Consulta el estado del MAP_KEY. Devuelve (valido, mensaje)."""
        if not self.map_key:
            return False, "No se ingreso el MAP_KEY."
        url = f"{BASE}/mapserver/mapkey_status/?MAP_KEY={self.map_key}"
        try:
            r = requests.get(url, timeout=30)
            if r.status_code != 200:
                return False, f"El servidor respondio codigo {r.status_code}."
            texto = r.text.lower()
            if "invalid" in texto or "not a valid" in texto:
                return False, "El MAP_KEY no es valido."
            # La respuesta trae el consumo de la cuota; reportarlo ayuda a
            # distinguir un fallo de cuota de un fallo de parametros.
            try:
                estado = r.json()
                usadas = estado.get("current_transactions")
                limite = estado.get("transaction_limit")
                if usadas is not None and limite is not None:
                    return True, (f"MAP_KEY valido ({usadas} de {limite} transacciones "
                                  f"usadas en los ultimos "
                                  f"{estado.get('transaction_interval', '10 minutos')}).")
            except ValueError:
                pass
            return True, "MAP_KEY valido."
        except requests.RequestException as e:
            # No bloqueamos la ejecucion por un fallo de verificacion
            return True, f"No se pudo verificar el MAP_KEY (se continuara): {e}"

    # ------------------------------------------------------------------
    @staticmethod
    def _partir_rango(fecha_ini, fecha_fin, max_dias=MAX_DIAS_CONSULTA):
        """Parte el rango en bloques de maximo 5 dias (limite de la API)."""
        bloques = []
        actual = fecha_ini
        while actual <= fecha_fin:
            dias = min(max_dias, (fecha_fin - actual).days + 1)
            bloques.append((actual, dias))
            actual = actual + timedelta(days=dias)
        return bloques

    # ------------------------------------------------------------------
    def _descargar_bloque(self, sensor, fecha_ini, dias, intentos=3):
        url = (f"{BASE}/api/area/csv/{self.map_key}/{sensor}/{BBOX_COLOMBIA}/"
               f"{dias}/{fecha_ini:%Y-%m-%d}")
        for intento in range(1, intentos + 1):
            try:
                r = requests.get(url, timeout=120)
                if r.status_code == 200:
                    contenido = r.text.strip()
                    if not contenido or contenido.lower().startswith("invalid"):
                        self.logger.warning(f"    Respuesta vacia o invalida para {sensor}: "
                                            f"{contenido[:120]}")
                        return pd.DataFrame()
                    df = pd.read_csv(io.StringIO(contenido))
                    return df

                # 4xx (salvo 429) es un error de parametros: reintentar no sirve
                # de nada y el cuerpo de la respuesta dice exactamente que fallo.
                detalle = r.text.strip()[:200]
                if 400 <= r.status_code < 500 and r.status_code != 429:
                    self.logger.error(
                        f"    {sensor}: HTTP {r.status_code} - {detalle} "
                        f"(no se reintenta, es un error de parametros).")
                    return pd.DataFrame()
                self.logger.warning(
                    f"    Intento {intento}: HTTP {r.status_code} para {sensor} - {detalle}")
            except Exception as e:
                self.logger.warning(f"    Intento {intento} fallido ({sensor}): {e}")
            time.sleep(3 * intento)
        self.logger.error(f"    No se pudo descargar {sensor} para el bloque "
                          f"{fecha_ini:%Y-%m-%d} (+{dias} dias).")
        return pd.DataFrame()

    # ------------------------------------------------------------------
    def _recortar_a_colombia(self, gdf):
        """
        Recorta las detecciones al limite nacional. La API entrega un
        rectangulo que incluye territorio de los paises vecinos; sin este
        recorte las cifras del reporte quedarian infladas con quemas de la
        Orinoquia venezolana y de la Amazonia brasilena y peruana.
        """
        if gdf.empty:
            return gdf
        if not os.path.exists(RUTA_LIMITE):
            self.logger.warning(
                f"  No se encontro el limite nacional en {RUTA_LIMITE}. Los puntos "
                f"NO se recortaron a Colombia: el resultado incluye franjas de "
                f"Venezuela, Brasil, Peru, Ecuador y Panama.")
            return gdf

        limite = gpd.read_file(RUTA_LIMITE).to_crs(CRS_GEO)
        mascara = limite.geometry.union_all() if hasattr(limite.geometry, "union_all") \
            else limite.geometry.unary_union

        n0 = len(gdf)
        gdf = gdf[gdf.geometry.within(mascara)].reset_index(drop=True)
        self.logger.info(f"  Recorte al limite nacional: quedan {len(gdf):,} de {n0:,} "
                         f"({n0 - len(gdf):,} detecciones en paises vecinos).")
        return gdf

    # ------------------------------------------------------------------
    def descargar(self, sensores, fecha_ini, fecha_fin,
                  confianza_min="n", conf_modis_min=50, solo_vegetacion=True):
        """
        Descarga y consolida los puntos de calor de Colombia.

        Parametros
        ----------
        sensores : list[str]      claves de SENSORES
        fecha_ini, fecha_fin : datetime.date
        confianza_min : str       'l', 'n' o 'h' (para sensores VIIRS)
        conf_modis_min : int      0-100 (para MODIS)
        solo_vegetacion : bool    conserva unicamente type == 0 cuando exista el campo

        Retorna
        -------
        GeoDataFrame en EPSG:4326 con los puntos de calor.
        """
        if isinstance(fecha_ini, datetime):
            fecha_ini = fecha_ini.date()
        if isinstance(fecha_fin, datetime):
            fecha_fin = fecha_fin.date()

        if fecha_fin < fecha_ini:
            raise ValueError("La fecha final es anterior a la fecha inicial.")

        bloques = self._partir_rango(fecha_ini, fecha_fin)
        self.logger.info(f"Rango solicitado: {fecha_ini} a {fecha_fin} "
                         f"({(fecha_fin - fecha_ini).days + 1} dias, {len(bloques)} bloque(s)).")

        marcos = []
        total_consultas = len(sensores) * len(bloques)
        hecho = 0

        for sensor in sensores:
            self.logger.info(f"  Sensor: {SENSORES[sensor]['etiqueta']}")
            for f_ini, dias in bloques:
                df = self._descargar_bloque(sensor, f_ini, dias)
                hecho += 1
                self.logger.progreso(int(35 * hecho / max(total_consultas, 1)),
                                     f"Descargando {sensor}...")
                if df.empty:
                    continue
                df["sensor"] = sensor
                df["res_nom_m"] = SENSORES[sensor]["res_m"]
                marcos.append(df)
                self.logger.info(f"    {f_ini:%Y-%m-%d} (+{dias}d): {len(df):,} registros.")
                time.sleep(1)  # cortesia con el servidor

        if not marcos:
            self.logger.warning("No se obtuvo ningun registro de FIRMS.")
            return gpd.GeoDataFrame(geometry=[], crs=CRS_GEO)

        datos = pd.concat(marcos, ignore_index=True)
        self.logger.info(f"Total bruto descargado: {len(datos):,} puntos de calor.")

        datos = self._filtrar(datos, confianza_min, conf_modis_min, solo_vegetacion)

        # Eliminar duplicados exactos (traslapes entre bloques)
        claves = [c for c in ["latitude", "longitude", "acq_date", "acq_time", "satellite"]
                  if c in datos.columns]
        antes = len(datos)
        datos = datos.drop_duplicates(subset=claves)
        if antes != len(datos):
            self.logger.info(f"Duplicados eliminados: {antes - len(datos):,}")

        gdf = gpd.GeoDataFrame(
            datos,
            geometry=gpd.points_from_xy(datos["longitude"], datos["latitude"]),
            crs=CRS_GEO,
        )

        gdf = self._recortar_a_colombia(gdf)

        # Campo de fecha-hora unificado
        if "acq_date" in gdf.columns and "acq_time" in gdf.columns:
            horas = gdf["acq_time"].astype(str).str.zfill(4)
            gdf["fecha_hora"] = (gdf["acq_date"].astype(str) + " " +
                                 horas.str[:2] + ":" + horas.str[2:] + " UTC")

        self.logger.info(f"Puntos de calor finales: {len(gdf):,}")
        return gdf

    # ------------------------------------------------------------------
    def _filtrar(self, df, confianza_min, conf_modis_min, solo_vegetacion):
        """Aplica filtros de confianza y de tipo de anomalia termica."""
        n0 = len(df)

        # --- Confianza -------------------------------------------------
        if "confidence" in df.columns:
            umbral_cat = ORDEN_CONF_CAT.get(str(confianza_min).lower(), 2)

            def pasa_confianza(fila):
                val = fila["confidence"]
                if pd.isna(val):
                    return True
                if isinstance(val, str) and not str(val).strip().isdigit():
                    return ORDEN_CONF_CAT.get(str(val).strip().lower(), 2) >= umbral_cat
                try:
                    return float(val) >= float(conf_modis_min)
                except (TypeError, ValueError):
                    return True

            df = df[df.apply(pasa_confianza, axis=1)]
            self.logger.info(f"  Filtro de confianza: quedan {len(df):,} de {n0:,}.")

        # --- Tipo de anomalia -----------------------------------------
        if solo_vegetacion:
            if "type" in df.columns:
                n1 = len(df)
                df = df[pd.to_numeric(df["type"], errors="coerce").fillna(0) == 0]
                self.logger.info(
                    f"  Filtro tipo=0 (vegetacion): quedan {len(df):,} de {n1:,}.")
            else:
                self.logger.warning(
                    "  El campo 'type' no viene en los productos NRT, asi que el filtro "
                    "de 'solo fuego de vegetacion' no se aplico. Revisar manualmente "
                    "zonas con quemas industriales, antorchas de gas (Casanare, Arauca) "
                    "o volcanes activos (Nevado del Ruiz, Galeras).")

        return df.reset_index(drop=True)
