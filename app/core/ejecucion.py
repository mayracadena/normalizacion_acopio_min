"""Gestor de ejecuciones concurrentes.

Cada proceso corre como proceso hijo independiente (QProcess):
  - la interfaz nunca se congela;
  - pueden correr varios procesos a la vez;
  - si un proceso falla, la aplicación principal sigue viva;
  - stdout/stderr quedan capturados en un log por ejecución.

Los scripts Python se relanzan a través de la propia app en modo
``--run <id>`` (funciona igual en desarrollo y en el ejecutable congelado).
Los .ps1 se ejecutan con PowerShell.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from PySide6.QtCore import QObject, QProcess, QProcessEnvironment, Signal

from app.core import entorno, historial
from app.core.procesos import Proceso

ESTADO_EJECUTANDO = "En ejecución"
ESTADO_OK = "Completado"
ESTADO_ERROR = "Falló"
ESTADO_DETENIDO = "Detenido"


class Ejecucion(QObject):
    """Una ejecución individual de un proceso."""

    salida_recibida = Signal(str)          # texto nuevo del log
    finalizada = Signal(object)            # self

    def __init__(self, proceso: Proceso, argumentos: list[str], parent=None):
        super().__init__(parent)
        self.proceso = proceso
        self.argumentos = argumentos
        self.inicio = datetime.now()
        self.fin: datetime | None = None
        self.estado = ESTADO_EJECUTANDO
        self.codigo_salida: int | None = None
        self.texto_log = ""

        marca = self.inicio.strftime("%Y%m%d_%H%M%S")
        self.ruta_log: Path = entorno.dir_logs() / f"{marca}_{proceso.id}.log"
        self._archivo_log = self.ruta_log.open("w", encoding="utf-8", errors="replace")

        self.qprocess = QProcess(self)
        self.qprocess.setProcessChannelMode(QProcess.MergedChannels)
        self.qprocess.setWorkingDirectory(str(entorno.dir_scripts()))

        env = QProcessEnvironment.systemEnvironment()
        for clave, valor in (
            ("PYTHONIOENCODING", "utf-8"),
            ("PYTHONUTF8", "1"),
            # Sin esto stdout va con buffer de bloque al estar redirigido y el
            # log no muestra nada hasta que se llena el búfer: los procesos que
            # esperan un diálogo parecen colgados.
            ("PYTHONUNBUFFERED", "1"),
            ("USPL_SUBPROCESO", "1"),
        ):
            env.insert(clave, valor)
        self.qprocess.setProcessEnvironment(env)

        self.qprocess.readyReadStandardOutput.connect(self._leer_salida)
        self.qprocess.finished.connect(self._al_terminar)
        self.qprocess.errorOccurred.connect(self._error_qprocess)

    # ------------------------------------------------------------------
    def iniciar(self) -> None:
        if self.proceso.tipo == "powershell":
            programa = "powershell.exe"
            args = [
                "-NoProfile",
                "-ExecutionPolicy", "Bypass",
                "-File", str(entorno.dir_scripts() / self.proceso.script),
                *self.argumentos,
            ]
        else:
            programa, args = entorno.comando_subproceso(
                ["--run", self.proceso.id, *self.argumentos]
            )
        self._escribir(
            f"[{self.inicio:%Y-%m-%d %H:%M:%S}] Iniciando: {self.proceso.titulo}\n"
            f"Comando: {programa} {' '.join(args)}\n{'-' * 60}\n"
        )
        self.qprocess.start(programa, args)

    def detener(self) -> None:
        if self.en_curso():
            self.qprocess.kill()

    def en_curso(self) -> bool:
        return self.estado == ESTADO_EJECUTANDO

    def duracion_segundos(self) -> float:
        fin = self.fin or datetime.now()
        return (fin - self.inicio).total_seconds()

    def duracion_texto(self) -> str:
        total = int(self.duracion_segundos())
        horas, resto = divmod(total, 3600)
        minutos, segundos = divmod(resto, 60)
        if horas:
            return f"{horas}h {minutos:02d}m {segundos:02d}s"
        if minutos:
            return f"{minutos}m {segundos:02d}s"
        return f"{segundos}s"

    # ------------------------------------------------------------------
    def _leer_salida(self) -> None:
        datos = self.qprocess.readAllStandardOutput().data()
        texto = datos.decode("utf-8", errors="replace")
        self._escribir(texto)

    def _escribir(self, texto: str) -> None:
        self.texto_log += texto
        try:
            self._archivo_log.write(texto)
            self._archivo_log.flush()
        except (OSError, ValueError):
            pass
        self.salida_recibida.emit(texto)

    def _error_qprocess(self, error) -> None:
        if error == QProcess.FailedToStart and self.en_curso():
            self._cerrar(ESTADO_ERROR, -1, "No se pudo iniciar el proceso.")

    def _al_terminar(self, codigo: int, estado_salida) -> None:
        if not self.en_curso():
            return
        if estado_salida == QProcess.CrashExit:
            # kill() del usuario también llega como CrashExit
            self._cerrar(ESTADO_DETENIDO, codigo, "Proceso detenido.")
        elif codigo == 0:
            self._cerrar(ESTADO_OK, codigo, "Proceso completado correctamente.")
        else:
            self._cerrar(ESTADO_ERROR, codigo, f"Terminó con errores (código {codigo}).")

    def _cerrar(self, estado: str, codigo: int, mensaje: str) -> None:
        self.fin = datetime.now()
        self.estado = estado
        self.codigo_salida = codigo
        self._escribir(
            f"\n{'-' * 60}\n[{self.fin:%Y-%m-%d %H:%M:%S}] {mensaje} "
            f"Duración: {self.duracion_texto()}.\n"
        )
        try:
            self._archivo_log.close()
        except OSError:
            pass
        historial.registrar(
            {
                "id": self.proceso.id,
                "titulo": self.proceso.titulo,
                "inicio": self.inicio.isoformat(timespec="seconds"),
                "fin": self.fin.isoformat(timespec="seconds"),
                "duracion": self.duracion_texto(),
                "estado": estado,
                "codigo_salida": codigo,
                "log": str(self.ruta_log),
            }
        )
        self.finalizada.emit(self)


class GestorEjecuciones(QObject):
    """Lanza y conserva todas las ejecuciones de la sesión."""

    nueva_ejecucion = Signal(object)       # Ejecucion
    ejecucion_finalizada = Signal(object)  # Ejecucion

    def __init__(self, parent=None):
        super().__init__(parent)
        self.ejecuciones: list[Ejecucion] = []

    def lanzar(self, proceso: Proceso, argumentos: list[str] | None = None) -> Ejecucion:
        ejecucion = Ejecucion(proceso, argumentos or [], parent=self)
        ejecucion.finalizada.connect(self.ejecucion_finalizada.emit)
        self.ejecuciones.append(ejecucion)
        self.nueva_ejecucion.emit(ejecucion)
        ejecucion.iniciar()
        return ejecucion

    def activas(self) -> list[Ejecucion]:
        return [e for e in self.ejecuciones if e.en_curso()]

    def detener_todas(self) -> None:
        for ejecucion in self.activas():
            ejecucion.detener()
