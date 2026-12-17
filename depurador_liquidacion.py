"""
Depurador de liquidacion.

Reglas aplicadas, en este orden:
1. Eliminar filas totalmente duplicadas comparando todas las columnas.
2. Conservar la ultima version disponible en el consolidado segun el historico.
   a. Mismo nombre raiz (planta + periodo): gana la carga mas reciente.
   b. Periodos traslapados de una misma planta (fechas mal digitadas,
      correcciones con otro rango, mes partido en quincenas o quincenas
      reemplazadas por el mes): se recorren las cargas de la mas reciente a la
      mas antigua y una carga anterior se descarta cuando las cargas
      posteriores ya conservadas cubren buena parte de su periodo.
3. Conservar una sola fila por Identificacion Acopio, igual que la llave
   primaria de la base de datos.

Los archivos sin informacion suficiente en el historico se conservan y quedan
registrados como advertencia. La prioridad es no eliminar filas por suposicion.
"""

from __future__ import annotations

import logging
import queue
import re
import sys
import threading
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, simpledialog, ttk


APP_DIR = Path(__file__).resolve().parent
RUTA_HISTORICO = APP_DIR / "config" / "REGISTRO HISTORICO DE REPORTES.xlsm"
HOJA_HISTORICO = "REGISTRO HISTORICO DE REPORTES"

COLUMNA_SOURCE = "Source.Name"
COLUMNA_HISTORICO_ARCHIVO = "Archivo de liqidaci\u00f3n de leche cruda"
COLUMNA_END_FECHA = "END - Fecha"
COLUMNA_END_HORA = "END - Hora"
COLUMNA_LITROS = "N\u00daMERO TOTAL DE LITROS COMPRADOS"
COLUMNA_ID_ACOPIO = "Identificacion Acopio"
COLUMNA_PERIODO_REPORTE = "PERIODO REPORTE"
COLUMNA_CIERRE_REPORTES = "CIERRE DE REPORTES"

PATRON_NOMBRE_RAIZ = re.compile(
    r"^(?P<raiz>\d+-\d+-[^-]+-LIQUID-\d{4}-\d{2}-\d{2}-\d{4}-\d{2}-\d{2})",
    re.IGNORECASE,
)
PATRON_PLANTA_PERIODO = re.compile(
    r"^(?P<nit>\d+)-(?P<divipola>\d+)-(?P<codigo>[^-]+)-LIQUID-"
    r"(?P<inicio>\d{4}-\d{2}-\d{2})-(?P<fin>\d{4}-\d{2}-\d{2})",
    re.IGNORECASE,
)

# Traslape entre cargas de una misma planta. Una carga anterior se descarta si
# las cargas posteriores conservadas cubren mas de DIAS_TOLERANCIA_TRASLAPE
# dias de su periodo, o al menos PROPORCION_TRASLAPE_DESCARTE de el. Con 1 o 2
# dias compartidos (p. ej. 01-15 y 15-31) se entiende que son periodos
# contiguos y se conservan ambos con advertencia.
DIAS_TOLERANCIA_TRASLAPE = 2
PROPORCION_TRASLAPE_DESCARTE = 0.5
# Al descartar por traslape, si quedan mas de estos dias del periodo sin
# ninguna otra carga se emite advertencia para revision manual. Con 1 a 3 dias
# suele tratarse de una fecha mal digitada (30 vs 31, 28 vs 30...).
DIAS_FALTANTES_ADVERTENCIA = 3


class GestorLogs:
    """Configura un log por ejecucion y permite mostrarlo en la interfaz."""

    def __init__(self, directorio_salida: str) -> None:
        self.directorio_salida = Path(directorio_salida)
        self.directorio_logs = self.directorio_salida / "logs"
        self.directorio_logs.mkdir(parents=True, exist_ok=True)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.ruta_log = self.directorio_logs / f"depuracion_liquidacion_{timestamp}.log"
        self.logger = logging.getLogger(f"depurador_liquidacion_{timestamp}")
        self.logger.setLevel(logging.INFO)
        self.logger.propagate = False

        formatter = logging.Formatter("%(asctime)s - %(levelname)s - %(message)s")
        handler = logging.FileHandler(self.ruta_log, encoding="utf-8")
        handler.setFormatter(formatter)
        self.logger.handlers.clear()
        self.logger.addHandler(handler)

    def info(self, mensaje: str) -> None:
        self.logger.info(mensaje)

    def warning(self, mensaje: str) -> None:
        self.logger.warning(mensaje)

    def error(self, mensaje: str) -> None:
        self.logger.error(mensaje)

    def leer_log(self) -> str:
        for handler in self.logger.handlers:
            handler.flush()
        return self.ruta_log.read_text(encoding="utf-8")


class DepuradorLiquidacion:
    """Aplica las reglas de depuracion y genera trazabilidad de cada descarte."""

    def __init__(
        self,
        gestor_logs: GestorLogs,
        ruta_historico: Path = RUTA_HISTORICO,
    ) -> None:
        self.logs = gestor_logs
        self.ruta_historico = Path(ruta_historico)
        self.estadisticas: Dict[str, object] = {}
        self.duplicados_exactos = pd.DataFrame()
        self.duplicados_id_acopio = pd.DataFrame()
        self.filas_archivos_viejos = pd.DataFrame()
        self.revision_archivos = pd.DataFrame()
        self.advertencias: List[str] = []

    @staticmethod
    def _texto(valor: object) -> str:
        if valor is None or pd.isna(valor):
            return ""
        return str(valor).strip()

    @classmethod
    def limpiar_nombre_archivo(cls, valor: object) -> str:
        nombre = cls._texto(valor).replace("\\", "/")
        return nombre.rsplit("/", 1)[-1].strip()

    @classmethod
    def clave_archivo(cls, valor: object) -> str:
        return cls.limpiar_nombre_archivo(valor).casefold()

    @classmethod
    def extraer_nombre_raiz(cls, valor: object) -> str:
        nombre = cls.limpiar_nombre_archivo(valor)
        coincidencia = PATRON_NOMBRE_RAIZ.match(nombre)
        if not coincidencia:
            return ""
        return coincidencia.group("raiz")

    @classmethod
    def extraer_planta_periodo(
        cls,
        valor: object,
    ) -> Tuple[str, Optional[pd.Timestamp], Optional[pd.Timestamp]]:
        """Devuelve (clave de planta, inicio, fin) leidos del nombre del archivo.

        La clave de planta ignora ceros a la izquierda en cada segmento para que
        '00085' y '000085' se reconozcan como la misma planta.
        """
        nombre = cls.limpiar_nombre_archivo(valor)
        coincidencia = PATRON_PLANTA_PERIODO.match(nombre)
        if not coincidencia:
            return "", None, None
        partes = [
            coincidencia.group(grupo).lstrip("0").casefold() or "0"
            for grupo in ("nit", "divipola", "codigo")
        ]
        inicio = pd.to_datetime(coincidencia.group("inicio"), errors="coerce")
        fin = pd.to_datetime(coincidencia.group("fin"), errors="coerce")
        if pd.isna(inicio) or pd.isna(fin) or inicio > fin:
            return "-".join(partes), None, None
        return "-".join(partes), inicio.normalize(), fin.normalize()

    @staticmethod
    def _dias_periodo(inicio: pd.Timestamp, fin: pd.Timestamp) -> Set[int]:
        return set(range(inicio.toordinal(), fin.toordinal() + 1))

    @staticmethod
    def _describir_dias(dias: Set[int]) -> str:
        """Resume un conjunto de dias como rangos legibles (AAAA-MM-DD a ...)."""
        if not dias:
            return ""
        ordenados = sorted(dias)
        rangos: List[Tuple[int, int]] = []
        inicio = previo = ordenados[0]
        for dia in ordenados[1:]:
            if dia != previo + 1:
                rangos.append((inicio, previo))
                inicio = dia
            previo = dia
        rangos.append((inicio, previo))
        textos = []
        for desde, hasta in rangos:
            texto_desde = datetime.fromordinal(desde).date().isoformat()
            texto_hasta = datetime.fromordinal(hasta).date().isoformat()
            textos.append(
                texto_desde if desde == hasta else f"{texto_desde} a {texto_hasta}"
            )
        return "; ".join(textos)

    @staticmethod
    def _parsear_fecha_hora(fecha: object, hora: object) -> pd.Timestamp:
        texto_fecha = DepuradorLiquidacion._texto(fecha)
        texto_hora = DepuradorLiquidacion._texto(hora)
        if not texto_fecha or not texto_hora:
            return pd.NaT

        fecha_parseada = pd.to_datetime(texto_fecha, errors="coerce")
        if pd.isna(fecha_parseada):
            return pd.NaT
        fecha_base = fecha_parseada.normalize()

        numero_hora = pd.to_numeric(texto_hora.replace(",", "."), errors="coerce")
        if pd.notna(numero_hora) and 0 <= float(numero_hora) < 1:
            return fecha_base + pd.to_timedelta(float(numero_hora), unit="D")

        delta_hora = pd.to_timedelta(texto_hora, errors="coerce")
        if pd.notna(delta_hora):
            return fecha_base + delta_hora

        combinada = pd.to_datetime(
            f"{fecha_base.date().isoformat()} {texto_hora}",
            errors="coerce",
        )
        if pd.isna(combinada):
            return pd.NaT
        return combinada

    @staticmethod
    def _sumar_litros(df: pd.DataFrame) -> float:
        if COLUMNA_LITROS not in df.columns or df.empty:
            return 0.0
        valores = pd.to_numeric(df[COLUMNA_LITROS], errors="coerce").fillna(0)
        return float(valores.sum())

    @staticmethod
    def _agregar_auditoria(
        filas: pd.DataFrame,
        razon: object,
    ) -> pd.DataFrame:
        """`razon` puede ser un texto fijo o una Serie alineada con `filas`."""
        detalle = filas.copy()
        detalle.insert(0, "fila_excel_origen", detalle.index.to_series() + 2)
        detalle.insert(1, "razon_eliminacion", razon)
        return detalle.reset_index(drop=True)

    def cargar_archivo(self, ruta_archivo: str) -> pd.DataFrame:
        self.logs.info(f"Leyendo archivo de liquidacion: {ruta_archivo}")
        df = pd.read_excel(ruta_archivo, engine="openpyxl")
        if COLUMNA_SOURCE not in df.columns:
            raise ValueError(
                f"El archivo no contiene la columna obligatoria '{COLUMNA_SOURCE}'."
            )

        self.estadisticas["registros_iniciales"] = len(df)
        self.estadisticas["litros_iniciales"] = self._sumar_litros(df)
        self.logs.info(f"Filas iniciales: {len(df):,}")
        return df

    def eliminar_duplicados_exactos(self, df: pd.DataFrame) -> pd.DataFrame:
        mascara_duplicados = df.duplicated(keep="first")
        eliminados = df.loc[mascara_duplicados].copy()
        depurado = df.loc[~mascara_duplicados].copy()

        self.duplicados_exactos = self._agregar_auditoria(
            eliminados,
            "Duplicado exacto: todas las columnas coinciden",
        )
        self.estadisticas["duplicados_exactos_eliminados"] = len(eliminados)
        self.estadisticas["litros_duplicados_exactos_eliminados"] = (
            self._sumar_litros(eliminados)
        )
        self.estadisticas["registros_despues_duplicados_exactos"] = len(depurado)
        self.logs.info(f"Duplicados exactos eliminados: {len(eliminados):,}")
        return depurado

    def _cargar_historico(self) -> pd.DataFrame:
        if not self.ruta_historico.exists():
            raise FileNotFoundError(
                f"No se encontro el historico requerido: {self.ruta_historico}"
            )

        self.logs.info(f"Leyendo historico de reportes: {self.ruta_historico}")
        try:
            historico = pd.read_excel(
                self.ruta_historico,
                sheet_name=HOJA_HISTORICO,
                dtype=str,
                engine="openpyxl",
            )
        except PermissionError as exc:
            raise PermissionError(
                "No fue posible leer el historico. Cierre el archivo de Excel e "
                "intente nuevamente."
            ) from exc

        requeridas = {
            COLUMNA_HISTORICO_ARCHIVO,
            COLUMNA_END_FECHA,
            COLUMNA_END_HORA,
        }
        faltantes = sorted(requeridas.difference(historico.columns))
        if faltantes:
            raise ValueError(
                "Faltan columnas obligatorias en el historico: "
                + ", ".join(faltantes)
            )

        columnas = [
            COLUMNA_HISTORICO_ARCHIVO,
            COLUMNA_END_FECHA,
            COLUMNA_END_HORA,
        ]
        columnas.extend(
            columna
            for columna in [COLUMNA_PERIODO_REPORTE, COLUMNA_CIERRE_REPORTES]
            if columna in historico.columns
        )
        historico = historico[columnas].copy()
        historico["_clave_archivo"] = historico[COLUMNA_HISTORICO_ARCHIVO].map(
            self.clave_archivo
        )
        historico["_fecha_hora_carga"] = historico.apply(
            lambda fila: self._parsear_fecha_hora(
                fila[COLUMNA_END_FECHA],
                fila[COLUMNA_END_HORA],
            ),
            axis=1,
        )
        historico = historico.loc[historico["_clave_archivo"] != ""].copy()

        # Si el mismo archivo aparece más de una vez en el histórico, prevalece
        # su registro más reciente. Una revisión Kobo que no esté presente en
        # el consolidado no desplaza al archivo anterior disponible.
        historico = historico.sort_values(
            ["_clave_archivo", "_fecha_hora_carga"],
            na_position="first",
            kind="stable",
        )
        historico = historico.drop_duplicates("_clave_archivo", keep="last")
        return historico

    def _advertir(self, mensaje: str) -> None:
        self.advertencias.append(mensaje)
        self.logs.warning(mensaje)

    def _construir_revision_archivos(
        self,
        df: pd.DataFrame,
        historico: pd.DataFrame,
    ) -> Tuple[pd.DataFrame, Set[str]]:
        historico_por_archivo = {
            fila["_clave_archivo"]: fila
            for _, fila in historico.iterrows()
        }

        nombres_source = (
            df[COLUMNA_SOURCE]
            .map(self.limpiar_nombre_archivo)
            .loc[lambda serie: serie != ""]
            .drop_duplicates()
            .tolist()
        )

        registros_revision: List[Dict[str, object]] = []
        for nombre_source in nombres_source:
            clave = self.clave_archivo(nombre_source)
            fila_historico = historico_por_archivo.get(clave)
            raiz = self.extraer_nombre_raiz(nombre_source)
            clave_planta, inicio, fin = self.extraer_planta_periodo(nombre_source)
            registros_revision.append(
                {
                    "archivo_source": nombre_source,
                    "clave_archivo": clave,
                    "nombre_raiz": raiz,
                    "clave_raiz": raiz.casefold(),
                    "clave_planta": clave_planta,
                    "periodo_inicio": inicio if inicio is not None else pd.NaT,
                    "periodo_fin": fin if fin is not None else pd.NaT,
                    "end_fecha": (
                        fila_historico[COLUMNA_END_FECHA]
                        if fila_historico is not None
                        else ""
                    ),
                    "end_hora": (
                        fila_historico[COLUMNA_END_HORA]
                        if fila_historico is not None
                        else ""
                    ),
                    "fecha_hora_carga": (
                        fila_historico["_fecha_hora_carga"]
                        if fila_historico is not None
                        else pd.NaT
                    ),
                    "periodo_reporte_vigente": (
                        fila_historico.get(COLUMNA_PERIODO_REPORTE, "")
                        if fila_historico is not None
                        else ""
                    ),
                    "cierre_reportes_vigente": (
                        fila_historico.get(COLUMNA_CIERRE_REPORTES, "")
                        if fila_historico is not None
                        else ""
                    ),
                    "decision": "",
                    "dias_traslapados": 0,
                    "reemplazado_por": "",
                    "dias_sin_otra_carga": "",
                }
            )

        revision = pd.DataFrame(registros_revision)
        if revision.empty:
            return revision, set()
        revision["periodo_inicio"] = pd.to_datetime(revision["periodo_inicio"])
        revision["periodo_fin"] = pd.to_datetime(revision["periodo_fin"])

        for indice, fila in revision.loc[revision["nombre_raiz"] == ""].iterrows():
            revision.at[indice, "decision"] = "CONSERVAR - NOMBRE NO RECONOCIDO"
            self._advertir(
                "No se reconocio el nombre raiz y se conservo el archivo: "
                f"{fila['archivo_source']}"
            )

        archivos_viejos: Set[str] = set()
        revision_con_raiz = revision.loc[revision["nombre_raiz"] != ""]
        for _, grupo in revision_con_raiz.groupby("clave_raiz", sort=True):
            raiz = grupo.iloc[0]["nombre_raiz"]
            indices = grupo.index.tolist()
            if len(indices) == 1:
                revision.at[indices[0], "decision"] = "CONSERVAR - VERSION UNICA"
                continue

            grupo_con_fecha = grupo.loc[grupo["fecha_hora_carga"].notna()]
            if grupo_con_fecha.empty:
                revision.loc[indices, "decision"] = (
                    "CONSERVAR - SIN FECHA CONFIABLE EN HISTORICO"
                )
                self._advertir(
                    "Ninguna version tiene fecha y hora confiables; se conservaron "
                    f"todas las versiones de la raiz: {raiz}"
                )
                continue

            ultima_fecha = grupo_con_fecha["fecha_hora_carga"].max()
            indices_ultima = grupo_con_fecha.loc[
                grupo_con_fecha["fecha_hora_carga"] == ultima_fecha
            ].index.tolist()
            if len(indices_ultima) > 1:
                self._advertir(
                    "Varias versiones comparten la fecha y hora mas reciente; se "
                    f"conservaron empatadas para la raiz: {raiz}"
                )

            for indice in indices:
                fecha_hora = revision.at[indice, "fecha_hora_carga"]
                clave = revision.at[indice, "clave_archivo"]
                archivo = revision.at[indice, "archivo_source"]

                if pd.isna(fecha_hora):
                    revision.at[indice, "decision"] = (
                        "CONSERVAR - ARCHIVO SIN FECHA CONFIABLE EN HISTORICO"
                    )
                    self._advertir(
                        "No se encontro una fecha y hora confiables; se conservo "
                        f"el archivo: {archivo}"
                    )
                elif fecha_hora < ultima_fecha:
                    revision.at[indice, "decision"] = "ELIMINAR - VERSION ANTIGUA"
                    archivos_viejos.add(clave)
                else:
                    revision.at[indice, "decision"] = "CONSERVAR - ULTIMA CARGA"

        self._resolver_traslapes_periodo(revision, archivos_viejos)
        return revision, archivos_viejos

    def _resolver_traslapes_periodo(
        self,
        revision: pd.DataFrame,
        archivos_viejos: Set[str],
    ) -> None:
        """
        Descarta cargas de una misma planta cuyo periodo ya esta cubierto por
        cargas posteriores, aunque el nombre raiz sea distinto.

        Casos tipicos: 2026-09-30 a 2026-10-30 corregido como 2026-10-01 a
        2026-10-31; un mes reemplazado por dos quincenas (o al reves); una
        correccion de 2 dias que en realidad trae el mes completo. Se recorren
        las cargas de la mas reciente a la mas antigua; solo las conservadas
        cuentan como cobertura, de modo que una carga descartada no elimina a
        otras.
        """
        candidatas = revision.loc[
            ~revision["decision"].str.startswith("ELIMINAR")
            & revision["clave_planta"].ne("")
        ]
        for _, grupo in candidatas.groupby("clave_planta", sort=True):
            if len(grupo) < 2:
                continue

            con_periodo = grupo.loc[
                grupo["periodo_inicio"].notna() & grupo["periodo_fin"].notna()
            ]
            fechables = con_periodo.loc[con_periodo["fecha_hora_carga"].notna()]
            sin_fecha = con_periodo.loc[con_periodo["fecha_hora_carga"].isna()]

            # De la carga mas reciente a la mas antigua.
            fechables = fechables.sort_values(
                "fecha_hora_carga",
                ascending=False,
                kind="stable",
            )
            conservadas: List[Tuple[pd.Timestamp, Set[int], str]] = []
            for indice, fila in fechables.iterrows():
                dias = self._dias_periodo(fila["periodo_inicio"], fila["periodo_fin"])
                posteriores = [
                    (dias_otra, archivo_otra)
                    for fecha_otra, dias_otra, archivo_otra in conservadas
                    if fecha_otra > fila["fecha_hora_carga"]
                ]
                cubiertos: Set[int] = set()
                reemplazos: List[str] = []
                for dias_otra, archivo_otra in posteriores:
                    comunes = dias & dias_otra
                    if comunes:
                        cubiertos |= comunes
                        reemplazos.append(archivo_otra)

                archivo = fila["archivo_source"]
                traslape = len(cubiertos)
                proporcion = traslape / len(dias)
                revision.at[indice, "dias_traslapados"] = traslape

                if traslape and (
                    traslape > DIAS_TOLERANCIA_TRASLAPE
                    or proporcion >= PROPORCION_TRASLAPE_DESCARTE
                ):
                    faltantes = dias - cubiertos
                    revision.at[indice, "decision"] = (
                        "ELIMINAR - PERIODO CUBIERTO POR CARGA POSTERIOR"
                    )
                    revision.at[indice, "reemplazado_por"] = " | ".join(reemplazos)
                    revision.at[indice, "dias_sin_otra_carga"] = (
                        self._describir_dias(faltantes)
                    )
                    archivos_viejos.add(revision.at[indice, "clave_archivo"])
                    self.logs.info(
                        f"Traslape de periodo ({traslape}/{len(dias)} dias): se "
                        f"descarta {archivo} y prevalece {' | '.join(reemplazos)}"
                    )
                    if len(faltantes) > DIAS_FALTANTES_ADVERTENCIA:
                        self._advertir(
                            "Revisar traslape parcial: se descarto "
                            f"{archivo} porque una carga posterior cubre "
                            f"{traslape} de {len(dias)} dias, pero estos dias "
                            "quedan sin otra carga: "
                            f"{self._describir_dias(faltantes)}"
                        )
                    continue

                if traslape:
                    revision.at[indice, "reemplazado_por"] = " | ".join(reemplazos)
                    self._advertir(
                        f"Periodos contiguos con {traslape} dia(s) en comun; se "
                        f"conservaron ambos: {archivo} y {' | '.join(reemplazos)}"
                    )
                conservadas.append((fila["fecha_hora_carga"], dias, archivo))

            # Las cargas sin fecha no se pueden ordenar: se conservan, pero se
            # avisa si chocan con otra carga de la misma planta.
            for indice, fila in sin_fecha.iterrows():
                dias = self._dias_periodo(fila["periodo_inicio"], fila["periodo_fin"])
                choques = [
                    archivo_otra
                    for _, dias_otra, archivo_otra in conservadas
                    if len(dias & dias_otra) > DIAS_TOLERANCIA_TRASLAPE
                ]
                if choques:
                    self._advertir(
                        "Periodo traslapado sin fecha confiable para decidir; se "
                        f"conservo {fila['archivo_source']} junto a "
                        f"{' | '.join(choques)}"
                    )

            # Empates exactos de fecha con periodos traslapados.
            for posicion, (fecha_a, dias_a, archivo_a) in enumerate(conservadas):
                for fecha_b, dias_b, archivo_b in conservadas[posicion + 1:]:
                    if (
                        fecha_a == fecha_b
                        and len(dias_a & dias_b) > DIAS_TOLERANCIA_TRASLAPE
                    ):
                        self._advertir(
                            "Cargas con la misma fecha y periodos traslapados; se "
                            f"conservaron ambas: {archivo_a} y {archivo_b}"
                        )

    def eliminar_archivos_viejos(self, df: pd.DataFrame) -> pd.DataFrame:
        historico = self._cargar_historico()
        revision, archivos_viejos = self._construir_revision_archivos(df, historico)
        self.revision_archivos = revision

        claves_source = df[COLUMNA_SOURCE].map(self.clave_archivo)
        mascara_viejos = claves_source.isin(archivos_viejos)
        eliminados = df.loc[mascara_viejos].copy()
        depurado = df.loc[~mascara_viejos].copy()

        # Actualizar los metadatos con la fila más reciente del histórico. El
        # consolidado antiguo usaba la primera coincidencia y podía asignar un
        # archivo vigente al mes equivocado.
        if not revision.empty:
            revision_por_clave = revision.set_index("clave_archivo")
            claves_depurado = depurado[COLUMNA_SOURCE].map(self.clave_archivo)

            if "periodo_reporte_vigente" in revision_por_clave.columns:
                periodo_vigente = claves_depurado.map(
                    revision_por_clave["periodo_reporte_vigente"]
                )
                periodo_valido = periodo_vigente.map(self._texto).ne("")
                if periodo_valido.any():
                    depurado.loc[periodo_valido, COLUMNA_PERIODO_REPORTE] = (
                        periodo_vigente.loc[periodo_valido].map(self._texto)
                    )

            if "cierre_reportes_vigente" in revision_por_clave.columns:
                cierre_vigente = claves_depurado.map(
                    revision_por_clave["cierre_reportes_vigente"]
                )
                cierre_valido = cierre_vigente.map(self._texto).ne("")
                if cierre_valido.any():
                    depurado.loc[cierre_valido, COLUMNA_CIERRE_REPORTES] = (
                        cierre_vigente.loc[cierre_valido].map(self._texto)
                    )

        razon_por_clave: Dict[str, str] = {}
        if not revision.empty:
            for _, fila in revision.iterrows():
                if fila["decision"] == "ELIMINAR - PERIODO CUBIERTO POR CARGA POSTERIOR":
                    razon_por_clave[fila["clave_archivo"]] = (
                        "Periodo traslapado: lo cubre la carga posterior "
                        f"{fila['reemplazado_por']}"
                    )
        razon_eliminados = (
            eliminados[COLUMNA_SOURCE]
            .map(self.clave_archivo)
            .map(razon_por_clave)
            .fillna(
                "Version antigua: otra revision posterior esta presente en el "
                "consolidado"
            )
        )
        self.filas_archivos_viejos = self._agregar_auditoria(
            eliminados,
            razon_eliminados,
        )
        archivos_traslape = int(
            (revision["decision"] == "ELIMINAR - PERIODO CUBIERTO POR CARGA POSTERIOR").sum()
        ) if not revision.empty else 0
        self.estadisticas["archivos_source_revisados"] = len(revision)
        self.estadisticas["archivos_viejos_identificados"] = len(archivos_viejos)
        self.estadisticas["archivos_descartados_por_traslape_periodo"] = (
            archivos_traslape
        )
        self.estadisticas["filas_archivos_viejos_eliminadas"] = len(eliminados)
        self.estadisticas["litros_archivos_viejos_eliminados"] = (
            self._sumar_litros(eliminados)
        )
        self.estadisticas["registros_despues_archivos_viejos"] = len(depurado)
        self.estadisticas["advertencias"] = len(self.advertencias)

        self.logs.info(f"Archivos viejos identificados: {len(archivos_viejos):,}")
        self.logs.info(
            f"De ellos, descartados por traslape de periodo: {archivos_traslape:,}"
        )
        self.logs.info(f"Filas de archivos viejos eliminadas: {len(eliminados):,}")
        return depurado

    def eliminar_duplicados_id_acopio(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        Replica la restriccion PRIMARY KEY (id_acopio) de la base.

        Cuando una identificacion aparece mas de una vez, conserva la fila de la
        fuente con END - Fecha/Hora mas reciente. Si no hay fecha confiable,
        conserva la ultima fila del consolidado de forma estable.
        """
        if COLUMNA_ID_ACOPIO not in df.columns:
            self.estadisticas["duplicados_id_acopio_eliminados"] = 0
            self.estadisticas["litros_duplicados_id_acopio_eliminados"] = 0.0
            self._advertir(
                f"No se valido la llave primaria porque falta "
                f"'{COLUMNA_ID_ACOPIO}'."
            )
            return df

        trabajo = df.copy()
        trabajo["_id_acopio_norm"] = (
            trabajo[COLUMNA_ID_ACOPIO].astype("string").str.strip()
        )
        id_valido = (
            trabajo["_id_acopio_norm"].notna()
            & trabajo["_id_acopio_norm"].ne("")
        )
        ids_vacios = int((~id_valido).sum())
        self.estadisticas["filas_sin_id_acopio"] = ids_vacios
        if ids_vacios:
            self._advertir(
                f"Se conservaron {ids_vacios:,} filas sin Identificacion Acopio; "
                "la base de datos no podra cargarlas."
            )

        if COLUMNA_END_FECHA in trabajo.columns and COLUMNA_END_HORA in trabajo.columns:
            trabajo["_fecha_hora_id"] = trabajo.apply(
                lambda fila: self._parsear_fecha_hora(
                    fila[COLUMNA_END_FECHA],
                    fila[COLUMNA_END_HORA],
                ),
                axis=1,
            )
        else:
            trabajo["_fecha_hora_id"] = pd.NaT

        trabajo["_orden_origen"] = range(len(trabajo))
        ordenado = trabajo.sort_values(
            ["_id_acopio_norm", "_fecha_hora_id", "_orden_origen"],
            kind="stable",
            na_position="first",
        )
        mascara_eliminar_ordenada = (
            ordenado["_id_acopio_norm"].notna()
            & ordenado["_id_acopio_norm"].ne("")
            & ordenado.duplicated("_id_acopio_norm", keep="last")
        )
        indices_eliminar = ordenado.index[mascara_eliminar_ordenada]
        eliminados = df.loc[indices_eliminar].copy()
        depurado = df.drop(index=indices_eliminar).copy()

        self.duplicados_id_acopio = self._agregar_auditoria(
            eliminados,
            "Identificacion Acopio repetida: se conserva la carga mas reciente",
        )
        self.estadisticas["duplicados_id_acopio_eliminados"] = len(eliminados)
        self.estadisticas["litros_duplicados_id_acopio_eliminados"] = (
            self._sumar_litros(eliminados)
        )
        self.estadisticas["registros_despues_id_acopio"] = len(depurado)
        self.logs.info(
            f"Duplicados por Identificacion Acopio eliminados: {len(eliminados):,}"
        )
        return depurado

    def generar_archivos(
        self,
        df: pd.DataFrame,
        directorio_salida: str,
        periodo: str,
    ) -> Tuple[Path, Path]:
        salida = Path(directorio_salida)
        salida.mkdir(parents=True, exist_ok=True)
        timestamp = datetime.now().strftime("%d_%m_%Y_%H%M%S")
        periodo_limpio = re.sub(r"[^A-Za-z0-9_-]+", "_", periodo.strip().upper())
        if not periodo_limpio:
            periodo_limpio = "SIN_PERIODO"

        ruta_depurado = (
            salida
            / f"datos_depurados_LIQUIDACION_{periodo_limpio}_{timestamp}.xlsx"
        )
        ruta_reporte = salida / f"estadisticas_depuracion_{periodo_limpio}_{timestamp}.xlsx"

        self.estadisticas["registros_finales"] = len(df)
        self.estadisticas["litros_finales"] = self._sumar_litros(df)
        self.estadisticas["total_filas_eliminadas"] = (
            int(self.estadisticas.get("duplicados_exactos_eliminados", 0))
            + int(self.estadisticas.get("filas_archivos_viejos_eliminadas", 0))
            + int(self.estadisticas.get("duplicados_id_acopio_eliminados", 0))
        )

        self.logs.info(f"Generando archivo depurado: {ruta_depurado}")
        df.to_excel(ruta_depurado, index=False, engine="openpyxl")

        resumen = pd.DataFrame(
            [
                {"metrica": metrica, "valor": valor}
                for metrica, valor in self.estadisticas.items()
            ]
        )
        advertencias = pd.DataFrame({"advertencia": self.advertencias})

        self.logs.info(f"Generando reporte de auditoria: {ruta_reporte}")
        with pd.ExcelWriter(ruta_reporte, engine="openpyxl") as writer:
            resumen.to_excel(writer, sheet_name="Resumen", index=False)
            self.revision_archivos.to_excel(
                writer,
                sheet_name="Revision Archivos",
                index=False,
            )
            self.filas_archivos_viejos.to_excel(
                writer,
                sheet_name="Eliminados Versiones Viejas",
                index=False,
            )
            self.duplicados_exactos.to_excel(
                writer,
                sheet_name="Duplicados Exactos",
                index=False,
            )
            self.duplicados_id_acopio.to_excel(
                writer,
                sheet_name="Duplicados Id Acopio",
                index=False,
            )
            advertencias.to_excel(writer, sheet_name="Advertencias", index=False)

        self.logs.info(f"Filas finales: {len(df):,}")
        self.logs.info(
            "Proceso terminado. Total de filas eliminadas: "
            f"{self.estadisticas['total_filas_eliminadas']:,}"
        )
        return ruta_depurado, ruta_reporte


class VentanaDepuracion:
    TOTAL_PASOS = 5

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Depuracion de liquidacion")
        self.root.geometry("850x560")
        self.root.resizable(True, True)
        self.root.protocol("WM_DELETE_WINDOW", lambda: None)
        self.cola: queue.Queue[Tuple[str, object]] = queue.Queue()

        marco = ttk.Frame(root, padding=16)
        marco.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            marco,
            text="Depuracion de liquidacion",
            font=("Segoe UI", 14, "bold"),
        ).pack(anchor=tk.W)
        ttk.Label(
            marco,
            text=(
                "Duplicados exactos, versiones antiguas, periodos traslapados "
                "y llave primaria Identificacion Acopio"
            ),
        ).pack(anchor=tk.W, pady=(0, 12))

        self.etiqueta_paso = ttk.Label(marco, text="Preparando proceso...")
        self.etiqueta_paso.pack(anchor=tk.W)
        self.etiqueta_porcentaje = ttk.Label(
            marco,
            text="0% completado",
            font=("Segoe UI", 10, "bold"),
        )
        self.etiqueta_porcentaje.pack(anchor=tk.E)
        self.progreso = ttk.Progressbar(
            marco,
            maximum=self.TOTAL_PASOS,
            mode="determinate",
        )
        self.progreso.pack(fill=tk.X, pady=(4, 12))

        self.texto_log = scrolledtext.ScrolledText(
            marco,
            height=22,
            state=tk.DISABLED,
            font=("Consolas", 9),
        )
        self.texto_log.pack(fill=tk.BOTH, expand=True)

        self.boton_cerrar = ttk.Button(
            marco,
            text="Cerrar",
            command=self.root.destroy,
            state=tk.DISABLED,
        )
        self.boton_cerrar.pack(anchor=tk.E, pady=(12, 0))
        self._hacer_visible()
        self.root.after(100, self._procesar_cola)

    def _hacer_visible(self) -> None:
        self.root.deiconify()
        self.root.update_idletasks()
        ancho = self.root.winfo_width()
        alto = self.root.winfo_height()
        x = max((self.root.winfo_screenwidth() - ancho) // 2, 0)
        y = max((self.root.winfo_screenheight() - alto) // 2, 0)
        self.root.geometry(f"+{x}+{y}")
        self.root.lift()
        try:
            self.root.attributes("-topmost", True)
            self.root.after(800, lambda: self.root.attributes("-topmost", False))
        except tk.TclError:
            pass
        self.root.focus_force()
        self.root.update()

    def _actualizar_avance(self, pasos_completados: int) -> None:
        pasos = min(max(int(pasos_completados), 0), self.TOTAL_PASOS)
        porcentaje = int((pasos / self.TOTAL_PASOS) * 100)
        self.progreso["value"] = pasos
        self.etiqueta_porcentaje.config(text=f"{porcentaje}% completado")
        self.root.update_idletasks()

    def publicar(self, tipo: str, contenido: object) -> None:
        self.cola.put((tipo, contenido))

    def _procesar_cola(self) -> None:
        try:
            while True:
                tipo, contenido = self.cola.get_nowait()
                if tipo == "paso":
                    numero, mensaje = contenido
                    self.etiqueta_paso.config(
                        text=f"Paso {numero}/{self.TOTAL_PASOS}: {mensaje}"
                    )
                    self._agregar_texto(f"[{numero}/{self.TOTAL_PASOS}] {mensaje}\n")
                elif tipo == "avance":
                    self._actualizar_avance(int(contenido))
                elif tipo == "log":
                    self._agregar_texto(str(contenido) + "\n")
                elif tipo == "fin":
                    self._actualizar_avance(self.TOTAL_PASOS)
                    self.etiqueta_paso.config(text="Proceso terminado")
                    self.boton_cerrar.config(state=tk.NORMAL)
                    self.root.protocol("WM_DELETE_WINDOW", self.root.destroy)
                    messagebox.showinfo(
                        "Proceso terminado",
                        str(contenido),
                        parent=self.root,
                    )
                elif tipo == "error":
                    self.etiqueta_paso.config(text="El proceso termino con error")
                    self.boton_cerrar.config(state=tk.NORMAL)
                    self.root.protocol("WM_DELETE_WINDOW", self.root.destroy)
                    messagebox.showerror("Error", str(contenido), parent=self.root)
        except queue.Empty:
            pass
        self.root.after(100, self._procesar_cola)

    def _agregar_texto(self, mensaje: str) -> None:
        self.texto_log.config(state=tk.NORMAL)
        self.texto_log.insert(tk.END, mensaje)
        self.texto_log.see(tk.END)
        self.texto_log.config(state=tk.DISABLED)


class OrquestadorDepuracion:
    def seleccionar_y_ejecutar(self) -> None:
        root = tk.Tk()
        root.withdraw()

        archivo = filedialog.askopenfilename(
            parent=root,
            title="Seleccione el archivo consolidado de liquidacion",
            filetypes=[("Archivos Excel", "*.xlsx"), ("Todos los archivos", "*.*")],
        )
        if not archivo:
            root.destroy()
            return

        directorio_salida = filedialog.askdirectory(
            parent=root,
            title="Seleccione la carpeta de salida",
        )
        if not directorio_salida:
            root.destroy()
            return

        root.deiconify()
        root.title("Periodo del reporte")
        root.geometry("420x120")
        root.update_idletasks()
        root.lift()
        try:
            root.attributes("-topmost", True)
            root.after(600, lambda: root.attributes("-topmost", False))
        except tk.TclError:
            pass

        periodo = simpledialog.askstring(
            "Periodo del reporte",
            "Ingrese el periodo, por ejemplo: ABRIL",
            parent=root,
        )
        if periodo is None:
            root.destroy()
            return
        periodo = periodo.strip()
        if not periodo:
            periodo = "SIN_PERIODO"

        ventana = VentanaDepuracion(root)
        root.after(
            250,
            lambda: threading.Thread(
                target=self._ejecutar,
                args=(archivo, directorio_salida, periodo, ventana),
                daemon=True,
            ).start(),
        )
        root.mainloop()

    @staticmethod
    def _ejecutar(
        archivo: str,
        directorio_salida: str,
        periodo: str,
        ventana: VentanaDepuracion,
    ) -> None:
        try:
            logs = GestorLogs(directorio_salida)
            depurador = DepuradorLiquidacion(logs)

            ventana.publicar("paso", (1, "Leyendo archivo de liquidacion"))
            df = depurador.cargar_archivo(archivo)
            ventana.publicar("avance", 1)
            ventana.publicar("log", f"Filas iniciales: {len(df):,}")

            ventana.publicar("paso", (2, "Eliminando duplicados exactos"))
            df = depurador.eliminar_duplicados_exactos(df)
            ventana.publicar("avance", 2)
            ventana.publicar(
                "log",
                "Duplicados exactos eliminados: "
                f"{depurador.estadisticas['duplicados_exactos_eliminados']:,}",
            )

            ventana.publicar(
                "paso",
                (3, "Descartando versiones antiguas segun el historico"),
            )
            df = depurador.eliminar_archivos_viejos(df)
            ventana.publicar("avance", 3)
            ventana.publicar(
                "log",
                "Filas de versiones antiguas eliminadas: "
                f"{depurador.estadisticas['filas_archivos_viejos_eliminadas']:,}"
                " (archivos por traslape de periodo: "
                f"{depurador.estadisticas['archivos_descartados_por_traslape_periodo']:,})",
            )

            ventana.publicar(
                "paso",
                (4, "Validando llave primaria Identificacion Acopio"),
            )
            df = depurador.eliminar_duplicados_id_acopio(df)
            ventana.publicar("avance", 4)
            ventana.publicar(
                "log",
                "Duplicados por Identificacion Acopio eliminados: "
                f"{depurador.estadisticas['duplicados_id_acopio_eliminados']:,}",
            )

            ventana.publicar("paso", (5, "Generando archivos de salida"))
            ruta_depurado, ruta_reporte = depurador.generar_archivos(
                df,
                directorio_salida,
                periodo,
            )
            ventana.publicar("avance", 5)
            ventana.publicar(
                "fin",
                "Archivos generados:\n"
                f"- Depurado: {ruta_depurado}\n"
                f"- Auditoria: {ruta_reporte}\n"
                f"- Log: {logs.ruta_log}",
            )
        except Exception as exc:  # noqa: BLE001 - se muestra el error al usuario
            ventana.publicar("error", str(exc))


def main() -> int:
    try:
        OrquestadorDepuracion().seleccionar_y_ejecutar()
        return 0
    except Exception as exc:  # noqa: BLE001 - ultimo nivel de la aplicacion
        messagebox.showerror("Error", str(exc))
        return 1


if __name__ == "__main__":
    sys.exit(main())
