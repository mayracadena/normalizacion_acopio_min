"""Lógica compartida para lanzar procesos desde la interfaz."""

from __future__ import annotations

from PySide6.QtWidgets import QMessageBox, QWidget

from app.core.ejecucion import GestorEjecuciones
from app.core.procesos import Proceso


def confirmar_carga_bd(padre: QWidget, proceso: Proceso, dry_run: bool = False) -> bool:
    """Confirmación obligatoria antes de cualquier proceso que escribe en BD."""
    if dry_run:
        titulo = "Confirmar simulación"
        detalle = (
            "Modo SIMULACIÓN (dry-run): se leerá y validará el archivo "
            "pero NO se escribirá nada en la base de datos."
        )
    else:
        titulo = "Confirmar carga a base de datos"
        tablas = "\n".join(f"   • {t}" for t in proceso.tablas_bd)
        detalle = (
            "Esta acción escribirá datos reales en la base de datos.\n\n"
            f"Tablas afectadas:\n{tablas}\n\n"
            "Verifique que el archivo seleccionado sea el correcto antes de continuar."
        )
    respuesta = QMessageBox.question(
        padre,
        titulo,
        f"{proceso.titulo}\n\n{detalle}\n\n¿Desea continuar?",
        QMessageBox.Yes | QMessageBox.No,
        QMessageBox.No,
    )
    return respuesta == QMessageBox.Yes


def lanzar_proceso(
    padre: QWidget,
    gestor: GestorEjecuciones,
    proceso: Proceso,
    argumentos: list[str] | None = None,
    *,
    dry_run: bool = False,
    confirmado: bool = False,
) -> bool:
    """Lanza un proceso aplicando las confirmaciones que correspondan.

    Devuelve True si el proceso quedó en ejecución.
    """
    if proceso.escribe_bd and not confirmado:
        if not confirmar_carga_bd(padre, proceso, dry_run=dry_run):
            return False

    if proceso.tipo == "ventana" and proceso.escribe_bd:
        QMessageBox.information(
            padre,
            "Se abrirá la ventana del proceso",
            "El proceso abrirá su propia ventana para seleccionar el archivo "
            "y ejecutar la carga.\n\nAl cerrar esa ventana, el resultado quedará "
            "registrado en la pestaña «Ejecuciones y logs».",
        )

    gestor.lanzar(proceso, argumentos or [])
    return True
