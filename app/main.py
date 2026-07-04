"""Punto de entrada del Centro de Procesos USPL.

Dos modos:
  1. Sin argumentos: abre la interfaz principal (PySide6).
  2. ``--run <id_proceso> [args...]``: ejecuta un proceso legado en este
     mismo intérprete/ejecutable, sin abrir la interfaz. Es el mecanismo que
     usa la propia app para lanzar procesos hijos, y funciona igual en
     desarrollo y en el ejecutable congelado (donde no hay Python instalado).
"""

from __future__ import annotations

import multiprocessing
import os
import runpy
import sys
import traceback


def _asegurar_salida_estandar() -> None:
    """En modo ventana (exe sin consola) stdout/stderr pueden no existir.

    Los scripts legados usan print(); esto garantiza que nunca revienten por
    escribir a una salida inexistente y que los acentos/emoji no fallen.
    """
    for nombre in ("stdout", "stderr"):
        flujo = getattr(sys, nombre, None)
        if flujo is None:
            try:
                setattr(sys, nombre, open(os.devnull, "w", encoding="utf-8"))
            except OSError:
                pass
        else:
            try:
                flujo.reconfigure(encoding="utf-8", errors="replace")
            except (AttributeError, OSError, ValueError):
                pass


def _ejecutar_proceso(id_proceso: str, argumentos: list[str]) -> int:
    """Ejecuta un script legado como si fuera invocado directamente."""
    _asegurar_salida_estandar()

    from app.core import entorno
    from app.core import procesos

    try:
        proceso = procesos.obtener(id_proceso)
    except KeyError:
        print(f"ERROR: proceso desconocido '{id_proceso}'.")
        return 2

    ruta_script = entorno.dir_scripts() / proceso.script
    if not ruta_script.exists():
        print(f"ERROR: no se encontró el script {ruta_script}")
        return 2

    # Los scripts legados asumen que se ejecutan desde su propia carpeta
    # (config/ relativa, imports entre ellos, .env junto al script).
    os.chdir(entorno.dir_scripts())
    sys.path.insert(0, str(entorno.dir_scripts()))
    sys.argv = [proceso.script, *argumentos]

    try:
        runpy.run_path(str(ruta_script), run_name="__main__")
        return 0
    except SystemExit as salida:
        codigo = salida.code
        if codigo is None:
            return 0
        if isinstance(codigo, int):
            return codigo
        print(str(codigo))
        return 1
    except Exception:
        print("\nERROR TÉCNICO (traceback completo):")
        traceback.print_exc()
        return 1


def _ejecutar_gui() -> int:
    from PySide6.QtGui import QIcon
    from PySide6.QtWidgets import QApplication

    import app as paquete_app
    from app.core import entorno
    from app.ui import tema
    from app.ui.ventana_principal import VentanaPrincipal

    aplicacion = QApplication(sys.argv)
    aplicacion.setApplicationName(paquete_app.NOMBRE_APP)
    aplicacion.setOrganizationName(paquete_app.ENTIDAD)
    tema.aplicar_tema(aplicacion)

    icono = entorno.dir_assets() / "icono.ico"
    if icono.exists():
        aplicacion.setWindowIcon(QIcon(str(icono)))

    ventana = VentanaPrincipal()
    ventana.show()
    return aplicacion.exec()


def main() -> int:
    multiprocessing.freeze_support()
    argumentos = sys.argv[1:]
    if argumentos and argumentos[0] == "--run":
        if len(argumentos) < 2:
            print("Uso: --run <id_proceso> [argumentos...]")
            return 2
        return _ejecutar_proceso(argumentos[1], argumentos[2:])
    return _ejecutar_gui()


if __name__ == "__main__":
    raise SystemExit(main())
