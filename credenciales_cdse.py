"""Cuenta de Copernicus Data Space, cifrada con Windows DPAPI.

Es el mismo archivo que usa el visor Sequías Colombia, para no pedir la
contraseña dos veces:

    %USERPROFILE%\\AppData\\Local\\SequiasColombia\\cdse_account.dpapi

No es la clave de Climate Data Store (el .cdsapirc de la radiación ERA5).
El catálogo SWI es público; la contraseña solo hace falta para bajar el raster.
"""

from __future__ import annotations

import ctypes
import json
import os
from pathlib import Path


class _Blob(ctypes.Structure):
    _fields_ = [("size", ctypes.c_ulong), ("data", ctypes.POINTER(ctypes.c_ubyte))]


def carpeta_visor() -> Path:
    """USERPROFILE, no LOCALAPPDATA: algunos lanzadores redirigen el segundo."""
    raiz = Path(os.environ.get("USERPROFILE") or Path.home())
    return raiz / "AppData" / "Local" / "SequiasColombia"


def cdse_location() -> Path:
    return carpeta_visor() / "cdse_account.dpapi"


def cuenta_existe() -> bool:
    return cdse_location().is_file()


def _crypt(raw: bytes, descifrar: bool = False) -> bytes:
    bufer = ctypes.create_string_buffer(raw)
    origen = _Blob(len(raw), ctypes.cast(bufer, ctypes.POINTER(ctypes.c_ubyte)))
    salida = _Blob()
    funcion = (
        ctypes.windll.crypt32.CryptUnprotectData
        if descifrar
        else ctypes.windll.crypt32.CryptProtectData
    )
    # Flag 1 = CRYPTPROTECT_UI_FORBIDDEN, el mismo del visor, para que el
    # archivo escrito aquí se pueda leer allá y al revés.
    if not funcion(ctypes.byref(origen), None, None, None, None, 1, ctypes.byref(salida)):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(salida.data, salida.size)
    finally:
        ctypes.windll.kernel32.LocalFree(salida.data)


def save_cdse_account(username: str, password: str) -> None:
    """Guarda correo y contraseña. Falla si Windows no puede cifrarlos.

    No deja la clave solo en memoria: la descarga corre en otro proceso y no
    vería ese respaldo.
    """
    username = username.strip()
    password = password.strip()
    if not username or len(username) > 254 or "@" not in username:
        raise ValueError("Escriba el correo de la cuenta Copernicus Data Space.")
    if not password or len(password) > 512:
        raise ValueError("Escriba la contraseña de la cuenta Copernicus Data Space.")
    crudo = json.dumps({"username": username, "password": password}).encode("utf-8")
    destino = cdse_location()
    destino.parent.mkdir(parents=True, exist_ok=True)
    temporal = destino.with_suffix(".tmp")
    temporal.write_bytes(_crypt(crudo))
    temporal.replace(destino)


def get_cdse_account() -> dict:
    if not cuenta_existe():
        raise ValueError(
            "Falta la cuenta de Copernicus Data Space. En Clima mensual, sección "
            "Sequía mensual, escriba el correo y la contraseña y pulse Guardar cuenta."
        )
    try:
        datos = json.loads(_crypt(cdse_location().read_bytes(), True).decode("utf-8"))
    except OSError as exc:
        if getattr(exc, "winerror", None) in (2, 1312):
            raise ValueError(
                "Windows no pudo abrir la cuenta protegida desde este proceso. "
                "Abra el Centro de Procesos directamente, con su usuario de Windows."
            ) from exc
        raise
    if not datos.get("username") or not datos.get("password"):
        raise ValueError("La cuenta guardada está incompleta. Vuelva a guardarla.")
    return {"username": datos["username"], "password": datos["password"]}


def usuario_guardado() -> str:
    """Correo para mostrarlo en pantalla. Vacío si no hay cuenta legible."""
    try:
        return str(get_cdse_account().get("username") or "")
    except (OSError, ValueError, json.JSONDecodeError):
        return ""
