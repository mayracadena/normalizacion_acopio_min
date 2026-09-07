# -*- coding: utf-8 -*-
"""
Actualiza los reportes del tablero de afectaciones de la cadena pecuaria.

ESTE ES EL UNICO ARCHIVO PYTHON QUE SE EJECUTA EN EL SERVIDOR.

Consulta los dos formularios de KoboToolbox, elimina los datos que identifican
personas y reescribe app/static/datos/afectaciones.json, que es lo que sirve
/api/observatorio/afectaciones.

Requisitos: Python 3 y salida a internet hacia https://eu.kobotoolbox.org.
Nada mas. No necesita base de datos, librerias externas ni archivos .env.

Uso en el servidor (proceso que se queda encendido):

    python actualizar_reportes.py --cada 600

El script no termina: actualiza, espera 600 segundos y vuelve a consultar.
Sirve igual en Windows y en Linux. Un error de red no lo detiene.

Otras formas, si TIC ya tiene programador de tareas o cron:

    python actualizar_reportes.py              # una pasada y termina
    python actualizar_reportes.py --cada 300   # continuo, cada 5 minutos

El archivo solo se reescribe cuando todas las consultas salieron bien: si Kobo
no responde, se conserva el de la corrida anterior y la pagina sigue mostrando
los ultimos datos buenos.
"""

import argparse
import json
import logging
import os
import re
import signal
import sys
import threading
import time
import urllib.error
import urllib.request
from datetime import datetime, timezone, timedelta
from pathlib import Path

# --------------------------------------------------------------------------
# Configuracion
#
# Nada de esto apunta a un computador concreto. Las rutas salen de donde
# quede instalado este archivo: el JSON se escribe siempre en app/static/datos/
# respecto a este script, sea cual sea la carpeta del sitio en el servidor.
# --------------------------------------------------------------------------

KOBO_BASE = "https://eu.kobotoolbox.org/api/v2/assets"

FORMULARIOS = {
    "productores": "avauYNBVEvsBMzJcytBqMf",
    "industria": "a8KCJH5PSXcNMkTYfUTJAy",
}

BASE_DIR = Path(__file__).resolve().parent
# El JSON se publica donde lo sirve la aplicacion. La ruta se calcula desde
# este archivo, no desde el directorio de trabajo: la tarea programada del
# servidor arranca en C:\Windows\System32 y una ruta relativa se perderia.
DIR_DATOS = BASE_DIR.parent / "app" / "static" / "datos"
ARCHIVO_DATOS = DIR_DATOS / "afectaciones.json"
ARCHIVO_REGISTRO = DIR_DATOS / "actualizacion.log"

TZ_BOGOTA = timezone(timedelta(hours=-5))

TAMANO_PAGINA = 1000
MAX_PAGINAS = 100
INTENTOS_RED = 3
TIEMPO_ESPERA_HTTP = 90
INTERVALO_MINIMO = 60
USER_AGENT = "USP-MADR/observatorio"

# --------------------------------------------------------------------------
# Registro
# --------------------------------------------------------------------------

log = logging.getLogger("afectaciones")


class FormatoBogota(logging.Formatter):
    """Marca de tiempo en hora de Colombia, no en la del servidor."""

    def formatTime(self, record, datefmt=None):
        momento = datetime.fromtimestamp(record.created, TZ_BOGOTA)
        return momento.strftime(datefmt or "%Y-%m-%d %H:%M:%S")


def configurar_registro():
    manejador = logging.StreamHandler(sys.stdout)
    manejador.setFormatter(FormatoBogota("%(asctime)s %(levelname)s %(message)s"))
    log.handlers[:] = [manejador]
    log.setLevel(logging.INFO)
    log.propagate = False


def ahora_bogota():
    return datetime.now(TZ_BOGOTA)


def anotar_corrida(ok, detalle):
    """Deja en datos/actualizacion.log el resultado de la ultima corrida."""
    try:
        DIR_DATOS.mkdir(parents=True, exist_ok=True)
        marca = ahora_bogota().strftime("%Y-%m-%d %H:%M:%S")
        estado = "OK" if ok else "FALLO"
        ARCHIVO_REGISTRO.write_text(
            "%s  %s  %s\n" % (marca, estado, detalle),
            encoding="utf-8",
        )
    except OSError as error:
        log.warning("No se pudo escribir %s: %s", ARCHIVO_REGISTRO.name, error)


# --------------------------------------------------------------------------
# Anonimizacion
#
# Regla: se publica todo salvo lo que identifique a una persona. Se usa una
# lista de bloqueo por patron (no una lista blanca) para que ningun campo
# util se pierda al cambiar el formulario, y una lista de excepciones para
# los campos que contienen la palabra "nombre" pero describen un bien, no
# a una persona.
#
# Es el unico punto donde se decide que sale publicado: si se cambia aqui,
# cambia en todo el tablero.
# --------------------------------------------------------------------------

PATRON_BLOQUEO = re.compile(
    r"(nombre|identific|telefono|correo|cedula|documento|reportante|"
    r"razon_social|nit|predio|direccion|instancename|instanceid|"
    r"submitted_by|observaciones_personas|deviceid|username|geolocation|"
    r"^meta/|^formhub/|^start$|^end$|^today$)",
    re.IGNORECASE,
)

EXCEPCIONES_BLOQUEO = {
    "nombre_infraestructura",
    "nombre_producto",
}

CAMPOS_FOTO = (
    "question_xpath",
    "download_medium_url",
    "download_large_url",
    "mimetype",
)


def campo_permitido(clave):
    """True si el campo puede publicarse. Evalua el nombre corto y el completo."""
    corto = clave.rsplit("/", 1)[-1]
    if corto in EXCEPCIONES_BLOQUEO:
        return True
    return not PATRON_BLOQUEO.search(clave)


def anonimizar(registro):
    """Devuelve el registro sin los campos que identifican personas."""
    limpio = {}
    for clave, valor in registro.items():
        if clave == "_attachments":
            fotos = []
            for adjunto in valor or []:
                if adjunto.get("is_deleted"):
                    continue
                foto = {}
                for campo in CAMPOS_FOTO:
                    if adjunto.get(campo):
                        foto[campo] = adjunto[campo]
                if foto:
                    fotos.append(foto)
            if fotos:
                limpio["_fotos"] = fotos
            continue
        if clave.startswith("_") and clave not in ("_id", "_submission_time"):
            continue
        if not campo_permitido(clave):
            continue
        if isinstance(valor, list):
            limpio[clave] = [anonimizar(item) for item in valor if isinstance(item, dict)]
        else:
            limpio[clave] = valor
    return limpio


# --------------------------------------------------------------------------
# Kobo
# --------------------------------------------------------------------------

def traer(url):
    """GET JSON con reintentos. Sin token: los formularios estan publicos."""
    ultimo = None
    for intento in range(1, INTENTOS_RED + 1):
        peticion = urllib.request.Request(
            url,
            headers={
                "User-Agent": USER_AGENT,
                "Accept": "application/json",
            },
        )
        try:
            with urllib.request.urlopen(peticion, timeout=TIEMPO_ESPERA_HTTP) as respuesta:
                cuerpo = respuesta.read().decode("utf-8")
            return json.loads(cuerpo)
        except urllib.error.HTTPError as error:
            try:
                error.read()
            except Exception:
                pass
            ultimo = error
            log.warning(
                "Intento %d/%d: HTTP %s en %s",
                intento, INTENTOS_RED, error.code, url,
            )
        except (urllib.error.URLError, TimeoutError, OSError) as error:
            ultimo = error
            log.warning(
                "Intento %d/%d: %s: %s",
                intento, INTENTOS_RED, type(error).__name__, error,
            )
        if intento < INTENTOS_RED:
            time.sleep(2 ** (intento - 1))
    raise ultimo


def esquema_del_formulario(uid):
    return traer(KOBO_BASE + "/" + uid + ".json")


def etiquetas_de(esquema):
    """Diccionario lista -> {codigo: etiqueta} tomado del esquema del formulario."""
    etiquetas = {}
    for opcion in esquema.get("content", {}).get("choices", []):
        lista = opcion.get("list_name")
        codigo = opcion.get("name")
        rotulo = opcion.get("label")
        if isinstance(rotulo, list):
            rotulo = next((r for r in rotulo if r), None)
        if lista and codigo and rotulo:
            etiquetas.setdefault(lista, {})[str(codigo)] = rotulo
    return etiquetas


def listas_de(esquema):
    """Mapa nombre de pregunta -> {lista, multiple}, para resolver etiquetas."""
    mapa = {}
    for pregunta in esquema.get("content", {}).get("survey", []):
        nombre = pregunta.get("name")
        tipo = str(pregunta.get("type", ""))
        lista = pregunta.get("select_from_list_name")
        if nombre and lista and tipo.startswith("select_"):
            mapa[nombre] = {"lista": lista, "multiple": tipo == "select_multiple"}
    return mapa


def reportes(uid):
    """Descarga todas las paginas de respuestas y las anonimiza."""
    url = "%s/%s/data.json?limit=%d" % (KOBO_BASE, uid, TAMANO_PAGINA)
    resultados = []
    vistos = set()
    paginas = 0
    while url:
        if url in vistos:
            raise RuntimeError("Kobo devolvio un enlace de paginacion repetido")
        vistos.add(url)
        paginas += 1
        if paginas > MAX_PAGINAS:
            raise RuntimeError(
                "Kobo devolvio mas de %d paginas; se aborta para no publicar a medias"
                % MAX_PAGINAS
            )
        datos = traer(url)
        resultados.extend(datos.get("results") or [])
        url = datos.get("next")
    return [anonimizar(r) for r in resultados]


# --------------------------------------------------------------------------
# Publicacion
# --------------------------------------------------------------------------

def escribir_atomico(destino, texto):
    """Escribe a un temporal y lo renombra, para no dejar el JSON a medias."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    temporal = destino.with_name(destino.name + ".tmp")
    try:
        temporal.write_text(texto, encoding="utf-8")
        temporal.replace(destino)
    except Exception:
        try:
            temporal.unlink()
        except OSError:
            pass
        raise


def generar_datos():
    """Descarga y publica los reportes.

    El archivo solo se escribe cuando las consultas a Kobo salieron bien.
    Si Kobo esta caido, se deja intacto el archivo de la corrida anterior y
    la pagina sigue mostrando esos datos en vez de quedarse vacia.
    """
    salida = {
        "generado": ahora_bogota().isoformat(timespec="seconds"),
        "origen": "publicado",
        "formularios": {},
    }
    resumen = []
    for nombre, uid in FORMULARIOS.items():
        esquema = esquema_del_formulario(uid)
        registros = reportes(uid)
        salida["formularios"][nombre] = {
            "registros": registros,
            "etiquetas": etiquetas_de(esquema),
            "listas": listas_de(esquema),
        }
        log.info("%s: %d reportes", nombre, len(registros))
        resumen.append("%s=%d" % (nombre, len(registros)))

    texto = json.dumps(salida, ensure_ascii=False)
    escribir_atomico(ARCHIVO_DATOS, texto)
    tamano_kb = ARCHIVO_DATOS.stat().st_size / 1024
    log.info("afectaciones.json: %.0f KB", tamano_kb)
    return 0, "publicado %s (%.0f KB)" % (", ".join(resumen), tamano_kb)


def una_pasada():
    """Una actualizacion. Devuelve 0 si salio bien, 1 si fallo."""
    try:
        codigo, detalle = generar_datos()
        anotar_corrida(True, detalle)
        return codigo
    except Exception as error:
        detalle = "%s: %s" % (type(error).__name__, error)
        log.error("No se pudo actualizar: %s", detalle)
        log.error("Se conserva el archivo de la corrida anterior.")
        anotar_corrida(False, detalle)
        return 1


# --------------------------------------------------------------------------
# Proceso continuo
# --------------------------------------------------------------------------

def instalar_senales(parar):
    """Ctrl+C y SIGTERM piden parada limpia, sin matar a mitad de escritura."""

    def pedir_parada(signum, _frame):
        nombre = getattr(signal, "Signals", None)
        if nombre:
            try:
                etiqueta = signal.Signals(signum).name
            except Exception:
                etiqueta = str(signum)
        else:
            etiqueta = str(signum)
        log.info("Senal %s recibida; se detiene al terminar el ciclo.", etiqueta)
        parar.set()

    signal.signal(signal.SIGINT, pedir_parada)
    if hasattr(signal, "SIGTERM"):
        signal.signal(signal.SIGTERM, pedir_parada)
    if os.name == "nt" and hasattr(signal, "SIGBREAK"):
        signal.signal(signal.SIGBREAK, pedir_parada)


def bucle_continuo(intervalo):
    parar = threading.Event()
    instalar_senales(parar)

    log.info(
        "Actualizacion continua cada %d segundos. Ctrl+C o SIGTERM para detener.",
        intervalo,
    )
    log.info("Datos publicados en %s", ARCHIVO_DATOS)
    una_pasada()

    while not parar.is_set():
        deadline = time.monotonic() + intervalo
        while not parar.is_set():
            restante = deadline - time.monotonic()
            if restante <= 0:
                break
            parar.wait(min(1.0, restante))
        if parar.is_set():
            break
        log.info("Actualizando...")
        try:
            una_pasada()
        except Exception as error:
            log.error("Error inesperado: %s: %s", type(error).__name__, error)

    log.info("Detenido.")
    return 0


def main(argv=None):
    configurar_registro()
    parser = argparse.ArgumentParser(
        description="Actualiza los reportes del tablero de afectaciones."
    )
    parser.add_argument(
        "--cada",
        type=int,
        metavar="SEGUNDOS",
        help=(
            "no terminar: repetir la actualizacion cada N segundos "
            "(minimo %d). Es la forma recomendada en el servidor."
            % INTERVALO_MINIMO
        ),
    )
    args = parser.parse_args(argv)

    if not args.cada:
        return una_pasada()

    return bucle_continuo(max(INTERVALO_MINIMO, args.cada))


if __name__ == "__main__":
    sys.exit(main())
