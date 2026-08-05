"""Agregados climatológicos mensuales (media y mediana) compartidos.

Colapsa las columnas mensuales ya extraídas (``AAAA_mes`` o
``prefijo_AAAA_mes``) en una sola columna por mes:

* ``media_<primer año>_<último año>_<mes>``
* ``mediana_<primer año>_<último año>_<mes>``

Con prefijo de variable (p. ej. temperatura SIT): ``tmax_mediana_1991_2024_enero``.

Enero se agrega con todos los eneros del rango, febrero con todos los
febreros, y así con cada mes. No se generan nuevos GeoTIFF: se opera sobre
los valores ya muestreados.

La media es lineal (equivalente a promediar rasters píxel a píxel). La mediana
no lo es: se calcula sobre la serie de valores extraídos de cada unidad/punto.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Callable, Iterable, Sequence

MESES_EN_ORDEN: tuple[str, ...] = (
    "enero",
    "febrero",
    "marzo",
    "abril",
    "mayo",
    "junio",
    "julio",
    "agosto",
    "septiembre",
    "octubre",
    "noviembre",
    "diciembre",
)

NUMERO_DE_MES: dict[str, int] = {
    nombre: numero for numero, nombre in enumerate(MESES_EN_ORDEN, start=1)
}

_ALTERNATIVAS_MES = "|".join(MESES_EN_ORDEN)

# 2024_enero  ·  tmax_2024_enero
PATRON_COLUMNA_ANUAL = re.compile(
    rf"^(?:(?P<prefijo>[A-Za-z][A-Za-z0-9]*)_)?"
    rf"(?P<anio>\d{{4}})_(?P<mes>{_ALTERNATIVAS_MES})$",
    re.IGNORECASE,
)
# media_1991_2024_enero  ·  tmax_mediana_1991_2024_enero
PATRON_COLUMNA_AGREGADA = re.compile(
    rf"^(?:(?P<prefijo>[A-Za-z][A-Za-z0-9]*)_)?"
    rf"(?P<estadistico>media|mediana)_"
    rf"(?P<anio_desde>\d{{4}})_(?P<anio_hasta>\d{{4}})_(?P<mes>{_ALTERNATIVAS_MES})$",
    re.IGNORECASE,
)
# Alias histórico (solo media sin prefijo)
PATRON_COLUMNA_MEDIA = re.compile(
    rf"^media_(\d{{4}})_(\d{{4}})_({_ALTERNATIVAS_MES})$", re.IGNORECASE
)

TIPO_INDIVIDUAL = "individual"
TIPO_MEDIA = "media"
TIPO_MEDIANA = "mediana"
TIPOS_AGREGADOS: frozenset[str] = frozenset({TIPO_MEDIA, TIPO_MEDIANA})

_ETIQUETA_ESTADISTICO = {
    TIPO_MEDIA: "media",
    TIPO_MEDIANA: "mediana",
}


def normalizar_tipo_resultado(valor: str | None) -> str:
    """Acepta 'media', 'mediana', 'individual', 'climatologica'…"""
    texto = str(valor or TIPO_INDIVIDUAL).strip().lower()
    # mediana antes que media: "mediana".startswith("media") es True
    if texto.startswith("mediana") or texto in {"median", "p50"}:
        return TIPO_MEDIANA
    if (
        texto.startswith("media")
        or texto.startswith("climat")
        or texto in {"mean", "promedio", "average"}
    ):
        return TIPO_MEDIA
    return TIPO_INDIVIDUAL


def es_tipo_agregado(valor: str | None) -> bool:
    return normalizar_tipo_resultado(valor) in TIPOS_AGREGADOS


def nombre_columna_agregada(
    estadistico: str,
    anios: Iterable[int],
    nombre_mes: str,
    *,
    prefijo: str | None = None,
) -> str:
    estadistico = normalizar_tipo_resultado(estadistico)
    if estadistico not in TIPOS_AGREGADOS:
        raise ValueError(
            f"Estadístico no válido para columna agregada: {estadistico!r}"
        )
    anios = sorted(int(a) for a in anios)
    base = f"{estadistico}_{anios[0]}_{anios[-1]}_{nombre_mes.lower()}"
    pref = (prefijo or "").strip().lower()
    if pref:
        return f"{pref}_{base}"
    return base


def nombre_columna_media(anios: Iterable[int], nombre_mes: str) -> str:
    """Compatibilidad: equivale a ``nombre_columna_agregada('media', …)``."""
    return nombre_columna_agregada(TIPO_MEDIA, anios, nombre_mes)


@dataclass(frozen=True)
class ColumnaAgregada:
    """Una columna climatológica y las columnas anuales que la componen."""

    columna: str
    estadistico: str
    nombre_mes: str
    mes: int
    anios: tuple[int, ...]
    origen: tuple[str, ...]
    prefijo: str = ""

    @property
    def anio_desde(self) -> int:
        return min(self.anios)

    @property
    def anio_hasta(self) -> int:
        return max(self.anios)

    @property
    def etiqueta(self) -> str:
        nombre = _ETIQUETA_ESTADISTICO.get(self.estadistico, self.estadistico)
        pref = f"{self.prefijo} · " if self.prefijo else ""
        return (
            f"{pref}{self.nombre_mes} · {nombre} "
            f"{self.anio_desde}–{self.anio_hasta} "
            f"({len(self.anios)} año{'s' if len(self.anios) != 1 else ''})"
        )


# Alias histórico
ColumnaMedia = ColumnaAgregada


def agrupar_columnas_por_mes(
    columnas: Sequence[str],
) -> dict[tuple[str, str], list[tuple[int, str]]]:
    """{(prefijo, nombre_mes): [(año, columna), …]} en orden de calendario."""
    grupos: dict[tuple[str, str], list[tuple[int, str]]] = {}
    for columna in columnas:
        coincidencia = PATRON_COLUMNA_ANUAL.match(str(columna))
        if not coincidencia:
            continue
        anio = int(coincidencia.group("anio"))
        mes = coincidencia.group("mes").lower()
        prefijo = (coincidencia.group("prefijo") or "").lower()
        grupos.setdefault((prefijo, mes), []).append((anio, str(columna)))
    ordenados: dict[tuple[str, str], list[tuple[int, str]]] = {}
    for mes in MESES_EN_ORDEN:
        for prefijo in sorted({p for p, m in grupos if m == mes}):
            clave = (prefijo, mes)
            if clave in grupos:
                ordenados[clave] = sorted(grupos[clave])
    return ordenados


def planear_agregados(
    columnas: Sequence[str],
    estadistico: str = TIPO_MEDIA,
) -> list[ColumnaAgregada]:
    """Qué columna climatológica sale de qué columnas anuales."""
    estadistico = normalizar_tipo_resultado(estadistico)
    if estadistico not in TIPOS_AGREGADOS:
        raise ValueError(
            "Solo se pueden planear agregados de tipo 'media' o 'mediana'. "
            f"Recibido: {estadistico!r}"
        )
    plan: list[ColumnaAgregada] = []
    for (prefijo, mes), pares in agrupar_columnas_por_mes(columnas).items():
        anios = tuple(anio for anio, _ in pares)
        plan.append(
            ColumnaAgregada(
                columna=nombre_columna_agregada(
                    estadistico, anios, mes, prefijo=prefijo or None
                ),
                estadistico=estadistico,
                nombre_mes=mes,
                mes=NUMERO_DE_MES[mes],
                anios=anios,
                origen=tuple(col for _, col in pares),
                prefijo=prefijo,
            )
        )
    return plan


def planear_medias(columnas: Sequence[str]) -> list[ColumnaAgregada]:
    """Compatibilidad: plan de medias climatológicas."""
    return planear_agregados(columnas, TIPO_MEDIA)


def colapsar_dataframe(
    df,
    columnas: Sequence[str],
    *,
    estadistico: str | None = None,
    tipo_resultado: str | None = None,
    log: Callable[[str], None] | None = None,
) -> tuple[list[str], list[ColumnaAgregada]]:
    """Reemplaza en ``df`` las columnas anuales por media o mediana mensual.

    Devuelve (nombres de las columnas nuevas, plan aplicado). Modifica ``df``
    en el sitio: agrega las columnas agregadas y elimina las anuales.
    """
    import pandas as pd

    tipo = normalizar_tipo_resultado(
        estadistico if estadistico is not None else tipo_resultado
    )
    if tipo not in TIPOS_AGREGADOS:
        raise ValueError(
            "colapsar_dataframe requiere tipo 'media' o 'mediana'. "
            f"Recibido: {tipo!r}"
        )

    plan = planear_agregados(columnas, tipo)
    if not plan:
        raise ValueError(
            "No hay columnas mensuales con formato AAAA_mes "
            "(o prefijo_AAAA_mes) para agregar.\n"
            f"Columnas recibidas: {list(columnas)[:25]}"
        )
    etiqueta = _ETIQUETA_ESTADISTICO[tipo]
    if log:
        log(
            f"   {etiqueta.capitalize()} climatológica: "
            f"{len(columnas)} columna(s) mensual(es) → "
            f"{len(plan)} mes(es) agregado(s)."
        )
    usadas: list[str] = []
    nuevas: list[str] = []
    for medida in plan:
        presentes = [c for c in medida.origen if c in df.columns]
        if not presentes:
            continue
        valores = df[presentes].apply(pd.to_numeric, errors="coerce")
        if tipo == TIPO_MEDIANA:
            serie = valores.median(axis=1)
        else:
            serie = valores.mean(axis=1)
        df[medida.columna] = serie.astype("float32")
        usadas.extend(presentes)
        nuevas.append(medida.columna)
        if log:
            log(
                f"     {medida.columna} ← {len(presentes)} año(s): "
                f"{medida.etiqueta}"
            )
    a_eliminar = [c for c in dict.fromkeys(usadas) if c in df.columns]
    if a_eliminar:
        df.drop(columns=a_eliminar, inplace=True)
    return nuevas, plan


def describir_columna(columna: str) -> dict | None:
    """Metadatos de ``AAAA_mes``, ``media_…`` o ``mediana_…`` (con prefijo)."""
    texto = str(columna)
    agregada = PATRON_COLUMNA_AGREGADA.match(texto)
    if agregada:
        nombre_mes = agregada.group("mes").lower()
        estadistico = agregada.group("estadistico").lower()
        prefijo = (agregada.group("prefijo") or "").lower() or None
        return {
            "tipo_resultado": estadistico,
            "anio": None,
            "anio_desde": int(agregada.group("anio_desde")),
            "anio_hasta": int(agregada.group("anio_hasta")),
            "nombre_mes": nombre_mes,
            "mes": NUMERO_DE_MES[nombre_mes],
            "prefijo": prefijo,
            "estadistico": estadistico,
        }
    anual = PATRON_COLUMNA_ANUAL.match(texto)
    if anual:
        nombre_mes = anual.group("mes").lower()
        anio = int(anual.group("anio"))
        prefijo = (anual.group("prefijo") or "").lower() or None
        return {
            "tipo_resultado": TIPO_INDIVIDUAL,
            "anio": anio,
            "anio_desde": anio,
            "anio_hasta": anio,
            "nombre_mes": nombre_mes,
            "mes": NUMERO_DE_MES[nombre_mes],
            "prefijo": prefijo,
            "estadistico": None,
        }
    return None


def es_columna_periodo(columna: str) -> bool:
    return describir_columna(columna) is not None


def dias_promedio_del_mes(mes: int, anios: Iterable[int]) -> float:
    """Días medios de un mes en los años dados (importa por los bisiestos)."""
    import calendar

    anios = [int(a) for a in anios]
    if not anios:
        anios = [2001]
    dias = [calendar.monthrange(anio, int(mes))[1] for anio in anios]
    return sum(dias) / len(dias)


def etiqueta_tipo_resultado(valor: str | None) -> str:
    tipo = normalizar_tipo_resultado(valor)
    if tipo == TIPO_MEDIANA:
        return "mediana climatológica mensual de los años seleccionados"
    if tipo == TIPO_MEDIA:
        return "media climatológica mensual de los años seleccionados"
    return "cada año y mes como periodo independiente"
