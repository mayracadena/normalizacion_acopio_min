"""Carpeta y prefijo de los archivos que exportan los procesos USPL.

Modulo interno (no se registra como proceso). Ofrece un unico dialogo que
pregunta:

  1. la carpeta donde quedaran los archivos de salida;
  2. un prefijo libre que se antepone al nombre de cada archivo, pensado para
     el mes y anio del periodo procesado (por ejemplo ``06_JUNIO_2026_``).

Asi, al correr varios procesos seguidos, todos los archivos del mismo periodo
quedan juntos y se identifican de un vistazo:

    06_JUNIO_2026_RESULTADO_CRUCE_20260724_143000.xlsx

La ultima carpeta y el ultimo prefijo usados se recuerdan en
``ajustes_usuario.json`` (el mismo archivo de preferencias del Centro de
Procesos), de modo que el siguiente proceso ya los propone.
"""

from __future__ import annotations

import json
import os
import re
import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional

import tkinter as tk
from tkinter import filedialog, messagebox, ttk


MESES = [
    "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
    "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE",
]

# Caracteres que Windows no admite en un nombre de archivo.
_CARACTERES_INVALIDOS = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')

_ARCHIVO_AJUSTES = "ajustes_usuario.json"
_CLAVE_PREFIJO = "prefijo_salida"


# ============================================================================
# PREFIJO
# ============================================================================
def normalizar_prefijo(texto: Optional[str]) -> str:
    """Deja el prefijo listo para usarse como inicio de un nombre de archivo.

    Reemplaza caracteres no validos, une los espacios con guion bajo y
    garantiza que termine en ``_``. Un texto vacio devuelve cadena vacia
    (equivale a no usar prefijo).
    """
    prefijo = (texto or "").strip()
    if not prefijo:
        return ""

    prefijo = _CARACTERES_INVALIDOS.sub("_", prefijo)
    prefijo = re.sub(r"\s+", "_", prefijo)
    prefijo = re.sub(r"_{2,}", "_", prefijo)
    prefijo = prefijo.strip(". ")
    if not prefijo:
        return ""
    if not prefijo.endswith("_"):
        prefijo += "_"
    return prefijo


def prefijo_de_mes(fecha: Optional[datetime] = None) -> str:
    """Prefijo con el mes y anio indicados: ``06_JUNIO_2026_``."""
    fecha = fecha or datetime.now()
    return f"{fecha.month:02d}_{MESES[fecha.month - 1]}_{fecha.year}_"


def _prefijos_sugeridos() -> list[str]:
    """Mes anterior, mes actual y dos meses atras (los periodos habituales)."""
    hoy = datetime.now()
    sugerencias = []
    for atras in (1, 0, 2):
        anio, mes = hoy.year, hoy.month - atras
        while mes <= 0:
            mes += 12
            anio -= 1
        sugerencias.append(f"{mes:02d}_{MESES[mes - 1]}_{anio}_")
    return sugerencias


# ============================================================================
# PREFERENCIAS (ajustes_usuario.json)
# ============================================================================
def _ruta_ajustes() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent / _ARCHIVO_AJUSTES
    return Path(__file__).resolve().parent / _ARCHIVO_AJUSTES


def _leer_ajustes() -> dict:
    try:
        datos = json.loads(_ruta_ajustes().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    return datos if isinstance(datos, dict) else {}


def _guardar_ajustes(nuevos: dict) -> None:
    datos = _leer_ajustes()
    datos.update(nuevos)
    try:
        _ruta_ajustes().write_text(
            json.dumps(datos, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    except OSError:
        pass  # nunca interrumpir un proceso por no poder guardar preferencias


def _texto_ajuste(clave: str) -> str:
    valor = _leer_ajustes().get(clave, "")
    return valor if isinstance(valor, str) else ""


# ============================================================================
# DESTINO DE SALIDA
# ============================================================================
@dataclass(frozen=True)
class DestinoSalida:
    """Carpeta y prefijo elegidos por el usuario para los archivos generados."""

    carpeta: Path
    prefijo: str

    def nombre(self, nombre_base: str) -> str:
        """Nombre final del archivo, con el prefijo antepuesto."""
        return f"{self.prefijo}{nombre_base}"

    def ruta(self, nombre_base: str) -> str:
        """Ruta completa (texto) del archivo dentro de la carpeta elegida."""
        return str(self.carpeta / self.nombre(nombre_base))


class _DialogoDestino:
    """Ventana unica: carpeta de salida + prefijo, con vista previa."""

    def __init__(
        self,
        parent: Optional[tk.Misc],
        titulo: str,
        descripcion: str,
        ejemplo: str,
        carpeta_inicial: str,
        prefijo_inicial: str,
    ) -> None:
        self.resultado: Optional[DestinoSalida] = None
        self.ejemplo = ejemplo

        self._root_propio = None
        if parent is None:
            self._root_propio = tk.Tk()
            self._root_propio.withdraw()
            parent = self._root_propio

        self.ventana = tk.Toplevel(parent)
        self.ventana.title(titulo)
        self.ventana.resizable(False, False)
        self.ventana.protocol("WM_DELETE_WINDOW", self._cancelar)

        self.var_carpeta = tk.StringVar(value=carpeta_inicial)
        self.var_prefijo = tk.StringVar(value=prefijo_inicial)
        self.var_vista = tk.StringVar()

        marco = ttk.Frame(self.ventana, padding=16)
        marco.grid(row=0, column=0, sticky="nsew")
        marco.columnconfigure(1, weight=1)

        ttk.Label(marco, text=descripcion, wraplength=560).grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 12)
        )

        ttk.Label(marco, text="Carpeta de salida:").grid(row=1, column=0, sticky="w")
        entrada_carpeta = ttk.Entry(marco, textvariable=self.var_carpeta, width=58)
        entrada_carpeta.grid(row=1, column=1, sticky="ew", padx=(8, 8))
        ttk.Button(marco, text="Examinar...", command=self._examinar).grid(
            row=1, column=2, sticky="e"
        )

        ttk.Label(marco, text="Inicio del nombre:").grid(
            row=2, column=0, sticky="w", pady=(10, 0)
        )
        self.combo_prefijo = ttk.Combobox(
            marco,
            textvariable=self.var_prefijo,
            values=_prefijos_sugeridos(),
            width=56,
        )
        self.combo_prefijo.grid(row=2, column=1, columnspan=2, sticky="ew",
                                padx=(8, 0), pady=(10, 0))

        ttk.Label(
            marco,
            text=(
                "Escriba el mes y anio del periodo, por ejemplo 06_JUNIO_2026_ "
                "(dejelo vacio si no quiere prefijo)."
            ),
            foreground="#5b6770",
            wraplength=430,
        ).grid(row=3, column=1, columnspan=2, sticky="w", padx=(8, 0), pady=(4, 0))

        ttk.Separator(marco, orient="horizontal").grid(
            row=4, column=0, columnspan=3, sticky="ew", pady=12
        )

        ttk.Label(marco, text="Los archivos quedaran asi:").grid(
            row=5, column=0, columnspan=3, sticky="w"
        )
        ttk.Label(
            marco,
            textvariable=self.var_vista,
            font=("Consolas", 9),
            foreground="#1f6f43",
            wraplength=560,
        ).grid(row=6, column=0, columnspan=3, sticky="w", pady=(2, 12))

        botones = ttk.Frame(marco)
        botones.grid(row=7, column=0, columnspan=3, sticky="e")
        ttk.Button(botones, text="Cancelar", command=self._cancelar).pack(
            side=tk.RIGHT, padx=(8, 0)
        )
        ttk.Button(botones, text="Continuar", command=self._aceptar).pack(side=tk.RIGHT)

        self.var_prefijo.trace_add("write", lambda *_: self._actualizar_vista())
        self.var_carpeta.trace_add("write", lambda *_: self._actualizar_vista())
        self._actualizar_vista()

        self.ventana.bind("<Return>", lambda _evento: self._aceptar())
        self.ventana.bind("<Escape>", lambda _evento: self._cancelar())

        # En varios procesos heredados el ``parent`` es la raíz de Tk,
        # mantenida deliberadamente en estado ``withdrawn``. En Windows, hacer
        # un Toplevel ``transient`` de una raíz oculta también oculta el
        # diálogo; ``wait_window`` queda entonces esperando una ventana que el
        # usuario no puede recuperar. Solo establecer la relación transitoria
        # cuando el padre sea realmente visible.
        try:
            if parent.winfo_viewable():
                self.ventana.transient(parent)
        except tk.TclError:
            pass

        self._centrar()
        self.combo_prefijo.focus_set()
        self.combo_prefijo.icursor(tk.END)
        self.ventana.grab_set()
        self.ventana.wait_window()

    # ------------------------------------------------------------------
    def _centrar(self) -> None:
        self.ventana.update_idletasks()
        ancho = self.ventana.winfo_width()
        alto = self.ventana.winfo_height()
        x = max((self.ventana.winfo_screenwidth() - ancho) // 2, 0)
        y = max((self.ventana.winfo_screenheight() - alto) // 3, 0)
        self.ventana.geometry(f"+{x}+{y}")
        self.ventana.lift()
        try:
            self.ventana.attributes("-topmost", True)
            self.ventana.after(700, lambda: self.ventana.attributes("-topmost", False))
        except tk.TclError:
            pass
        self.ventana.focus_force()

    def _actualizar_vista(self) -> None:
        prefijo = normalizar_prefijo(self.var_prefijo.get())
        carpeta = self.var_carpeta.get().strip() or "(sin carpeta seleccionada)"
        self.var_vista.set(f"{carpeta}\n{prefijo}{self.ejemplo}")

    def _examinar(self) -> None:
        inicial = self.var_carpeta.get().strip()
        carpeta = filedialog.askdirectory(
            parent=self.ventana,
            title="Seleccione la carpeta de salida",
            initialdir=inicial if inicial and os.path.isdir(inicial) else None,
        )
        if carpeta:
            self.var_carpeta.set(os.path.normpath(carpeta))

    def _aceptar(self) -> None:
        carpeta = self.var_carpeta.get().strip()
        if not carpeta:
            messagebox.showwarning(
                "Falta la carpeta",
                "Seleccione la carpeta donde quedaran los archivos.",
                parent=self.ventana,
            )
            return

        ruta = Path(carpeta).expanduser()
        try:
            ruta.mkdir(parents=True, exist_ok=True)
        except OSError as error:
            messagebox.showerror(
                "Carpeta no valida",
                f"No fue posible usar la carpeta:\n{ruta}\n\n{error}",
                parent=self.ventana,
            )
            return

        self.resultado = DestinoSalida(
            carpeta=ruta,
            prefijo=normalizar_prefijo(self.var_prefijo.get()),
        )
        self._cerrar()

    def _cancelar(self) -> None:
        self.resultado = None
        self._cerrar()

    def _cerrar(self) -> None:
        try:
            self.ventana.grab_release()
        except tk.TclError:
            pass
        self.ventana.destroy()
        if self._root_propio is not None:
            self._root_propio.destroy()


def pedir_destino(
    ejemplo: str,
    *,
    titulo: str = "Carpeta y nombre de los archivos de salida",
    descripcion: str = (
        "Indique donde quedaran los archivos generados y con que texto deben "
        "empezar sus nombres."
    ),
    clave_carpeta: str = "salida",
    carpeta_defecto: str = "",
    prefijo_defecto: Optional[str] = None,
    parent: Optional[tk.Misc] = None,
) -> Optional[DestinoSalida]:
    """Pregunta carpeta y prefijo de salida. Devuelve ``None`` si se cancela.

    ``ejemplo`` es el nombre base de un archivo tipico del proceso
    (``"RESULTADO_CRUCE_20260724_143000.xlsx"``), usado solo en la vista previa.
    ``clave_carpeta`` identifica el dialogo para recordar su ultima carpeta.
    """
    carpeta_inicial = (
        carpeta_defecto
        or _texto_ajuste(f"carpeta:{clave_carpeta}")
        or _texto_ajuste("carpeta:salida")
    )
    if prefijo_defecto is None:
        prefijo_defecto = _texto_ajuste(_CLAVE_PREFIJO) or prefijo_de_mes()

    dialogo = _DialogoDestino(
        parent=parent,
        titulo=titulo,
        descripcion=descripcion,
        ejemplo=ejemplo,
        carpeta_inicial=carpeta_inicial,
        prefijo_inicial=prefijo_defecto,
    )
    destino = dialogo.resultado
    if destino is not None:
        _guardar_ajustes(
            {
                f"carpeta:{clave_carpeta}": str(destino.carpeta),
                "carpeta:salida": str(destino.carpeta),
                _CLAVE_PREFIJO: destino.prefijo,
            }
        )
    return destino
