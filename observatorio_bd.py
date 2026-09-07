# -*- coding: utf-8 -*-
"""Conexion a la base del Observatorio para los procesos de cargue.

Modulo interno: no se registra como proceso, lo importan los cargadores del
Observatorio -inundaciones, incendios, cicatrices-.

Existe porque esos procesos llegaron desde el sitio web publico
(`mayracadena/pagina_usp`), donde compartian un `app/db.py`. Alli el sitio abria
un pool de conexiones porque atiende muchas peticiones a la vez; aqui son
procesos de escritorio que corren una vez y terminan, asi que basta una
conexion. Se conserva el mismo nombre de funciones para que los scripts no
tuvieran que reescribirse.

**El sitio web solo consulta la base. Escribir es responsabilidad de esta
herramienta**, y por eso los cargadores viven aqui.

Que base
--------
**Ojo: no siempre es la misma base que usan los demas procesos de esta
herramienta.** El Observatorio del sitio web lee una base concreta, y estos
cargadores tienen que escribir en ESA, no en otra, o el sitio no vera lo que se
cargue.

Por eso se leen primero las variables `OBS_DB_*` del `.env`; si no estan, se cae
a las `DB_*` que usa el resto de la herramienta. Cuando las dos bases coinciden
no hay nada que configurar; cuando no, se declaran asi:

    # Base que lee el sitio web del Observatorio
    OBS_DB_HOST=localhost
    OBS_DB_PORT=5432
    OBS_DB_NAME=uspl
    OBS_DB_USER=...
    OBS_DB_PASSWORD=...

Al arrancar, cada proceso deja en el log a que base se conecto. Conviene mirarlo.
"""
from __future__ import annotations

import logging
import os
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

import psycopg2
from dotenv import load_dotenv

LOGGER = logging.getLogger("observatorio_bd")
ENV_PATH = Path(__file__).with_name(".env")
load_dotenv(ENV_PATH)

_VARIABLES = ("HOST", "PORT", "NAME", "USER", "PASSWORD")

_conexion = None


def ajuste(nombre: str) -> str | None:
    """OBS_DB_<nombre> si esta declarada; si no, DB_<nombre>."""
    return os.getenv("OBS_DB_" + nombre) or os.getenv("DB_" + nombre)


def dsn_publico() -> str:
    """La cadena de conexion sin la clave, para poder registrarla en el log."""
    return "host=%s port=%s dbname=%s user=%s" % (
        ajuste("HOST"), ajuste("PORT"), ajuste("NAME"), ajuste("USER"),
    )


def abrir() -> Any:
    """Abre la conexion, o devuelve la que ya este abierta."""
    global _conexion
    if _conexion is not None and not _conexion.closed:
        return _conexion

    faltantes = [v for v in _VARIABLES if not ajuste(v)]
    if faltantes:
        raise SystemExit(
            "Faltan en %s las variables: %s (como DB_* o como OBS_DB_*)"
            % (ENV_PATH, ", ".join(faltantes))
        )

    _conexion = psycopg2.connect(
        host=ajuste("HOST"),
        port=int(ajuste("PORT")),
        dbname=ajuste("NAME"),
        user=ajuste("USER"),
        password=ajuste("PASSWORD"),
    )
    LOGGER.info("conectado a %s", dsn_publico())
    return _conexion


@contextmanager
def conexion() -> Iterator[Any]:
    """Presta la conexion y confirma al salir; si algo falla, deshace."""
    con = abrir()
    try:
        yield con
        con.commit()
    except Exception:
        con.rollback()
        raise


def cerrar_pool() -> None:
    """Cierra la conexion. El nombre viene del sitio web, que usaba un pool."""
    global _conexion
    if _conexion is not None and not _conexion.closed:
        _conexion.close()
        LOGGER.info("conexion cerrada")
    _conexion = None
