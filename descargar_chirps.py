"""
Descargador de rasters CHIRPS mensuales, recortados a Colombia.

Fuente:
  https://data.chc.ucsb.edu/products/CHIRPS/v2.0/global_monthly/tifs/

Descarga .tif.gz, descomprime y recorta al área de Colombia antes de guardar:
el raster global (~57 MB) nunca queda en disco, solo su recorte (~0,3 MB) con
el mismo nombre chirps-v2.0.YYYY.MM.tif que espera precipitacion_chirps.py.
El recorte lo hace recorte_colombia.py a partir de config/shapefile/COLOMBIA.shp
y conserva intactos los píxeles sobre el país (ver ese módulo).

Integración: pestaña Observatorio del Centro de Procesos USPL.
"""

from __future__ import annotations

import gzip
import os
import queue
import shutil
import threading
import traceback
import urllib.error
import urllib.request
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

# ---------------------------------------------------------------------------
# Paleta institucional
# ---------------------------------------------------------------------------
AZUL_OSCURO = "#0B2239"
AZUL_PRIMARIO = "#004884"
AZUL_CLARO = "#3366CC"
FONDO = "#F4F6F8"
BLANCO = "#FFFFFF"
TEXTO = "#1C2B33"
TEXTO_SUAVE = "#5A6B75"
BORDE = "#D8DFE5"
VERDE_OK = "#1E7B4D"
ROJO_ERROR = "#A80521"
AMBAR = "#B98A00"
BANDERA_AMARILLO = "#FCD116"
BANDERA_AZUL = "#003893"
BANDERA_ROJO = "#CE1126"

BASE_URL = "https://data.chc.ucsb.edu/products/CHIRPS/v2.0/global_monthly/tifs/"
ANIO_MINIMO = 1981
ANIO_MAXIMO = datetime.now().year

# Sufijo del .tif global descomprimido antes de recortarlo. Termina en algo
# distinto de ".tif" para que precipitacion_chirps.py nunca lo tome como raster.
SUFIJO_GLOBAL = ".global_tmp"

MESES = [
    ("01", "Enero"),
    ("02", "Febrero"),
    ("03", "Marzo"),
    ("04", "Abril"),
    ("05", "Mayo"),
    ("06", "Junio"),
    ("07", "Julio"),
    ("08", "Agosto"),
    ("09", "Septiembre"),
    ("10", "Octubre"),
    ("11", "Noviembre"),
    ("12", "Diciembre"),
]


def nombre_archivo_tif(anio: int, mes: str) -> str:
    return f"chirps-v2.0.{anio}.{mes}.tif"


def nombre_archivo_gz(anio: int, mes: str) -> str:
    return f"{nombre_archivo_tif(anio, mes)}.gz"


def url_descarga(anio: int, mes: str) -> str:
    return f"{BASE_URL}{nombre_archivo_gz(anio, mes)}"


def descargar_y_descomprimir(
    url: str,
    ruta_gz: str,
    ruta_tif: str,
    eliminar_gz: bool,
    bbox: tuple[float, float, float, float],
) -> dict:
    """Descarga un CHIRPS global y deja en `ruta_tif` solo el área de Colombia.

    El .tif global se descomprime a un temporal (`.global_tmp`, que el patrón de
    precipitacion_chirps.py no reconoce) y se borra apenas se escribe el recorte.
    """
    from recorte_colombia import SUFIJO_TEMPORAL, recortar_raster

    request = urllib.request.Request(url, headers={"User-Agent": "USPL-CHIRPS-Downloader/1.0"})
    with urllib.request.urlopen(request, timeout=180) as respuesta:
        with open(ruta_gz, "wb") as archivo_gz:
            shutil.copyfileobj(respuesta, archivo_gz, length=1024 * 64)

    ruta_global = ruta_tif + SUFIJO_GLOBAL
    ruta_recorte = ruta_tif + SUFIJO_TEMPORAL
    try:
        with gzip.open(ruta_gz, "rb") as origen:
            with open(ruta_global, "wb") as destino:
                shutil.copyfileobj(origen, destino, length=1024 * 64)

        info = recortar_raster(ruta_global, ruta_recorte, bbox)
        # Solo cuando el recorte está escrito y verificado ocupa el nombre final.
        os.replace(ruta_recorte, ruta_tif)
    finally:
        for temporal in (ruta_global, ruta_recorte):
            if os.path.isfile(temporal):
                try:
                    os.remove(temporal)
                except OSError:
                    pass
        if eliminar_gz and os.path.isfile(ruta_gz):
            os.remove(ruta_gz)

    return info


class VentanaDescargarChirps:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Descargador CHIRPS — Observatorio · USPL / MADR")
        self.root.geometry("920x780")
        self.root.minsize(820, 680)
        self.root.configure(bg=FONDO)

        self.cola: queue.Queue = queue.Queue()
        self._cancelar = False
        self._descargando = False

        self.var_anio_desde = tk.StringVar(value=str(ANIO_MAXIMO))
        self.var_anio_hasta = tk.StringVar(value=str(ANIO_MAXIMO))
        self.var_destino = tk.StringVar()
        self.var_omitir = tk.BooleanVar(value=True)
        self.var_eliminar_gz = tk.BooleanVar(value=True)
        self.vars_meses: dict[str, tk.BooleanVar] = {
            num: tk.BooleanVar(value=False) for num, _ in MESES
        }

        # Destino por defecto si existe la carpeta de trabajo CHIRPS
        hint = Path(r"D:\min noviembre\codigo chips raster\tif")
        if hint.parent.is_dir():
            self.var_destino.set(str(hint if hint.is_dir() else hint.parent))

        self._configurar_estilos()
        self._construir_ui()
        self._centrar()
        self.root.after(120, self._procesar_cola)
        self.root.protocol("WM_DELETE_WINDOW", self._al_cerrar)

    def _configurar_estilos(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=FONDO)
        style.configure("TLabel", background=FONDO, foreground=TEXTO, font=("Segoe UI", 9))
        style.configure("Sub.TLabel", background=FONDO, foreground=TEXTO_SUAVE, font=("Segoe UI", 9))
        style.configure("TLabelframe", background=BLANCO, foreground=AZUL_OSCURO)
        style.configure(
            "TLabelframe.Label", background=BLANCO, foreground=AZUL_PRIMARIO,
            font=("Segoe UI", 9, "bold"),
        )
        style.configure("TEntry", fieldbackground=BLANCO, foreground=TEXTO)
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"))
        style.configure("Secondary.TButton", font=("Segoe UI", 9))
        style.configure("TCheckbutton", background=BLANCO, foreground=TEXTO, font=("Segoe UI", 9))
        style.configure(
            "USPL.Horizontal.TProgressbar",
            troughcolor=BORDE,
            background=AZUL_PRIMARIO,
            bordercolor=BORDE,
            lightcolor=AZUL_CLARO,
            darkcolor=AZUL_PRIMARIO,
            thickness=16,
        )

    def _centrar(self) -> None:
        self.root.update_idletasks()
        w, h = self.root.winfo_width(), self.root.winfo_height()
        x = max((self.root.winfo_screenwidth() - w) // 2, 0)
        y = max((self.root.winfo_screenheight() - h) // 2, 0)
        self.root.geometry(f"+{x}+{y}")
        self.root.lift()
        try:
            self.root.attributes("-topmost", True)
            self.root.after(700, lambda: self.root.attributes("-topmost", False))
        except tk.TclError:
            pass
        self.root.focus_force()

    def _franja_tricolor(self, parent) -> None:
        franja = tk.Frame(parent, height=4, bg=FONDO)
        franja.pack(fill=tk.X)
        franja.pack_propagate(False)
        tk.Frame(franja, bg=BANDERA_AMARILLO).pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tk.Frame(franja, bg=BANDERA_AZUL).pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tk.Frame(franja, bg=BANDERA_ROJO).pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

    def _construir_ui(self) -> None:
        self._franja_tricolor(self.root)

        encabezado = tk.Frame(self.root, bg=BLANCO)
        encabezado.pack(fill=tk.X)
        tk.Frame(encabezado, bg=BORDE, height=1).pack(fill=tk.X, side=tk.BOTTOM)
        enc = tk.Frame(encabezado, bg=BLANCO, padx=22, pady=12)
        enc.pack(fill=tk.X)
        tk.Label(
            enc, text="Descargador de precipitación CHIRPS",
            bg=BLANCO, fg=AZUL_OSCURO, font=("Segoe UI", 14, "bold"), anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            enc,
            text="UCSB Climate Hazards Center · Observatorio USPL · MADR",
            bg=BLANCO, fg=TEXTO_SUAVE, font=("Segoe UI", 9), anchor="w",
        ).pack(fill=tk.X)

        cuerpo = ttk.Frame(self.root, padding=14)
        cuerpo.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            cuerpo,
            text=(
                "Descarga rasters mensuales globales CHIRPS 2.0 (.tif.gz), los descomprime, "
                "los recorta al área de Colombia y deja archivos .tif listos para la "
                "herramienta de precipitación del Observatorio.\n"
                "El raster mundial no se guarda: de ~57 MB por mes solo quedan ~0,3 MB, "
                "con los valores sobre el país intactos."
            ),
            style="Sub.TLabel",
            wraplength=860,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(0, 10))

        # Años
        card_anio = ttk.LabelFrame(cuerpo, text="  Años  ", padding=12)
        card_anio.pack(fill=tk.X, pady=(0, 10))
        fila = ttk.Frame(card_anio)
        fila.pack(fill=tk.X)
        ttk.Label(fila, text="Desde:").pack(side=tk.LEFT)
        ttk.Entry(fila, textvariable=self.var_anio_desde, width=8).pack(side=tk.LEFT, padx=(6, 16))
        ttk.Label(fila, text="Hasta:").pack(side=tk.LEFT)
        ttk.Entry(fila, textvariable=self.var_anio_hasta, width=8).pack(side=tk.LEFT, padx=(6, 16))
        ttk.Label(
            fila, text=f"Disponible: {ANIO_MINIMO} – {ANIO_MAXIMO}", style="Sub.TLabel",
        ).pack(side=tk.LEFT)

        atajos = ttk.Frame(card_anio)
        atajos.pack(fill=tk.X, pady=(8, 0))
        for texto, fn in (
            ("Solo actual", lambda: self._rango(ANIO_MAXIMO, ANIO_MAXIMO)),
            ("Últimos 3", lambda: self._rango(max(ANIO_MINIMO, ANIO_MAXIMO - 2), ANIO_MAXIMO)),
            ("Últimos 5", lambda: self._rango(max(ANIO_MINIMO, ANIO_MAXIMO - 4), ANIO_MAXIMO)),
            ("Todo el histórico", lambda: self._rango(ANIO_MINIMO, ANIO_MAXIMO)),
        ):
            ttk.Button(atajos, text=texto, style="Secondary.TButton", command=fn).pack(
                side=tk.LEFT, padx=(0, 8),
            )

        # Meses
        card_mes = ttk.LabelFrame(cuerpo, text="  Meses  ", padding=12)
        card_mes.pack(fill=tk.X, pady=(0, 10))
        acciones_m = ttk.Frame(card_mes)
        acciones_m.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(
            acciones_m, text="Todos", style="Secondary.TButton",
            command=lambda: self._sel_meses(True),
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            acciones_m, text="Ninguno", style="Secondary.TButton",
            command=lambda: self._sel_meses(False),
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            acciones_m, text="Ene–Jun", style="Secondary.TButton",
            command=lambda: self._sel_rango(1, 6),
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            acciones_m, text="Jul–Dic", style="Secondary.TButton",
            command=lambda: self._sel_rango(7, 12),
        ).pack(side=tk.LEFT)

        rejilla = ttk.Frame(card_mes)
        rejilla.pack(fill=tk.X)
        for i, (num, nombre) in enumerate(MESES):
            ttk.Checkbutton(
                rejilla, text=nombre, variable=self.vars_meses[num],
            ).grid(row=i // 4, column=i % 4, sticky="w", padx=8, pady=3)

        # Destino
        card_dest = ttk.LabelFrame(cuerpo, text="  Carpeta de destino  ", padding=12)
        card_dest.pack(fill=tk.X, pady=(0, 10))
        fila_d = ttk.Frame(card_dest)
        fila_d.pack(fill=tk.X)
        ttk.Entry(fila_d, textvariable=self.var_destino).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8),
        )
        ttk.Button(
            fila_d, text="Examinar…", style="Secondary.TButton", command=self._elegir_destino,
        ).pack(side=tk.LEFT)
        ttk.Checkbutton(
            card_dest, text="Omitir archivos .tif que ya existen", variable=self.var_omitir,
        ).pack(anchor="w", pady=(8, 2))
        ttk.Checkbutton(
            card_dest, text="Eliminar .gz después de descomprimir", variable=self.var_eliminar_gz,
        ).pack(anchor="w")

        # Acciones
        acciones = ttk.Frame(cuerpo)
        acciones.pack(fill=tk.X, pady=(4, 8))
        self.btn_iniciar = ttk.Button(
            acciones, text="Iniciar descarga", style="Primary.TButton",
            command=self._iniciar,
        )
        self.btn_iniciar.pack(side=tk.LEFT)
        self.btn_cancelar = ttk.Button(
            acciones, text="Cancelar", style="Secondary.TButton",
            command=self._solicitar_cancelacion, state=tk.DISABLED,
        )
        self.btn_cancelar.pack(side=tk.LEFT, padx=(10, 0))
        ttk.Button(
            acciones, text="Abrir carpeta", style="Secondary.TButton",
            command=self._abrir_carpeta,
        ).pack(side=tk.LEFT, padx=(10, 0))

        self.barra = ttk.Progressbar(
            cuerpo, style="USPL.Horizontal.TProgressbar", mode="determinate", maximum=100,
        )
        self.barra.pack(fill=tk.X, pady=(4, 4))
        self.lbl_estado = ttk.Label(cuerpo, text="Listo para descargar.", style="Sub.TLabel")
        self.lbl_estado.pack(anchor="w")

        self.log_box = scrolledtext.ScrolledText(
            cuerpo, height=12, font=("Cascadia Mono", 9),
            bg="#10212F", fg="#D7E3EC", insertbackground="white",
            relief=tk.FLAT, wrap=tk.WORD,
        )
        self.log_box.pack(fill=tk.BOTH, expand=True, pady=(8, 0))
        self._log(
            f"Fuente: {BASE_URL}\n"
            "Recorte: config/shapefile/COLOMBIA.shp (se aplica a toda imagen descargada)\n"
            "Seleccione años, meses y carpeta de destino, luego Iniciar descarga.\n"
        )

    def _rango(self, desde: int, hasta: int) -> None:
        self.var_anio_desde.set(str(desde))
        self.var_anio_hasta.set(str(hasta))

    def _sel_meses(self, valor: bool) -> None:
        for v in self.vars_meses.values():
            v.set(valor)

    def _sel_rango(self, desde: int, hasta: int) -> None:
        for i, (num, _) in enumerate(MESES, start=1):
            self.vars_meses[num].set(desde <= i <= hasta)

    def _elegir_destino(self) -> None:
        ruta = filedialog.askdirectory(title="Carpeta donde guardar los .tif CHIRPS")
        if ruta:
            self.var_destino.set(ruta)

    def _abrir_carpeta(self) -> None:
        destino = self.var_destino.get().strip()
        if not destino or not os.path.isdir(destino):
            messagebox.showwarning("Carpeta", "Seleccione primero una carpeta de destino válida.")
            return
        os.startfile(destino)  # noqa: S606

    def _log(self, msg: str) -> None:
        self.log_box.insert(tk.END, msg + ("" if msg.endswith("\n") else "\n"))
        self.log_box.see(tk.END)

    def _procesar_cola(self) -> None:
        try:
            while True:
                tipo, dato = self.cola.get_nowait()
                if tipo == "log":
                    self._log(dato)
                elif tipo == "progreso":
                    pct, texto = dato
                    self.barra["value"] = pct
                    if texto:
                        self.lbl_estado.configure(text=texto)
                elif tipo == "fin":
                    self._descargando = False
                    self.btn_iniciar.configure(state=tk.NORMAL)
                    self.btn_cancelar.configure(state=tk.DISABLED)
                    estado, errores, cancelado = dato
                    self.lbl_estado.configure(text=estado)
                    if cancelado:
                        messagebox.showinfo("Cancelado", "La descarga fue cancelada.")
                    elif errores == 0:
                        self.barra["value"] = 100
                        messagebox.showinfo(
                            "Descarga finalizada",
                            "Los archivos .tif quedaron recortados al área de Colombia "
                            "y listos para usar con la herramienta de precipitación "
                            "del Observatorio.",
                        )
                    else:
                        messagebox.showwarning(
                            "Finalizado con errores",
                            f"Hubo {errores} error(es). Revise el registro.",
                        )
        except queue.Empty:
            pass
        self.root.after(120, self._procesar_cola)

    def _parse_anio(self, texto: str) -> int | None:
        texto = texto.strip()
        if not texto.isdigit():
            return None
        anio = int(texto)
        if ANIO_MINIMO <= anio <= ANIO_MAXIMO:
            return anio
        return None

    def _iniciar(self) -> None:
        if self._descargando:
            return
        desde = self._parse_anio(self.var_anio_desde.get())
        hasta = self._parse_anio(self.var_anio_hasta.get())
        if desde is None or hasta is None:
            messagebox.showwarning(
                "Años", f"Ingrese años entre {ANIO_MINIMO} y {ANIO_MAXIMO}.",
            )
            return
        if desde > hasta:
            desde, hasta = hasta, desde

        meses = [m for m, v in self.vars_meses.items() if v.get()]
        if not meses:
            messagebox.showwarning("Meses", "Seleccione al menos un mes.")
            return

        destino = self.var_destino.get().strip()
        if not destino:
            messagebox.showwarning("Destino", "Seleccione la carpeta de destino.")
            return
        os.makedirs(destino, exist_ok=True)

        # El recorte a Colombia es obligatorio: se valida antes de descargar nada
        # para no bajar gigabytes y fallar al guardarlos.
        try:
            from recorte_colombia import bbox_colombia, ruta_shapefile_colombia
        except ImportError as exc:
            messagebox.showerror(
                "Recorte a Colombia",
                "Las imágenes se guardan recortadas al área de Colombia y para "
                "eso hace falta la librería rasterio.\n\n"
                "Instale las dependencias geoespaciales:\n"
                "    pip install rasterio pyogrio geopandas\n\n"
                f"Detalle: {exc}",
            )
            return
        try:
            bbox = bbox_colombia()
        except Exception as exc:
            messagebox.showerror(
                "Recorte a Colombia",
                "No se pudo determinar el área de recorte a partir del shapefile "
                f"nacional:\n{ruta_shapefile_colombia()}\n\nDetalle: {exc}",
            )
            return

        tareas = [(a, m) for a in range(desde, hasta + 1) for m in sorted(meses)]
        self._cancelar = False
        self._descargando = True
        self.btn_iniciar.configure(state=tk.DISABLED)
        self.btn_cancelar.configure(state=tk.NORMAL)
        self.log_box.delete("1.0", tk.END)
        self.barra["value"] = 0
        self.lbl_estado.configure(text="Iniciando…")

        omitir = self.var_omitir.get()
        eliminar_gz = self.var_eliminar_gz.get()

        def trabajador() -> None:
            total = len(tareas)
            completados = 0
            omitidos = 0
            errores = 0
            self.cola.put(("log", f"Iniciando descarga de {total} archivo(s)…"))
            self.cola.put((
                "log",
                "Cada imagen se recorta al área de Colombia "
                f"(lon {bbox[0]:.2f}…{bbox[2]:.2f} · lat {bbox[1]:.2f}…{bbox[3]:.2f}); "
                "el raster global no se conserva.",
            ))
            self.cola.put(("progreso", (0, f"0 / {total}")))

            for indice, (anio, mes) in enumerate(tareas, start=1):
                if self._cancelar:
                    self.cola.put(("log", "Descarga cancelada por el usuario."))
                    break

                nombre_tif = nombre_archivo_tif(anio, mes)
                ruta_tif = os.path.join(destino, nombre_tif)
                ruta_gz = ruta_tif + ".gz"
                url = url_descarga(anio, mes)

                if omitir and os.path.isfile(ruta_tif):
                    omitidos += 1
                    completados += 1
                    self.cola.put(("log", f"[{indice}/{total}] Omitido: {nombre_tif}"))
                    self.cola.put((
                        "progreso",
                        (100 * completados / total, f"{completados} / {total}"),
                    ))
                    continue

                self.cola.put(("log", f"[{indice}/{total}] Descargando {nombre_tif}…"))
                self.cola.put(("progreso", (100 * (indice - 1) / total, f"Descargando {nombre_tif}")))
                try:
                    info = descargar_y_descomprimir(url, ruta_gz, ruta_tif, eliminar_gz, bbox)
                    completados += 1
                    self.cola.put((
                        "log",
                        f"    ✓ Completado: {nombre_tif} · recortado a "
                        f"{info['ancho']}×{info['alto']} px "
                        f"({info['bytes_destino'] / 1024:,.0f} KB)",
                    ))
                except urllib.error.HTTPError as error:
                    errores += 1
                    completados += 1
                    if error.code == 404:
                        self.cola.put(("log", f"    ✗ No disponible: {nombre_tif}"))
                    else:
                        self.cola.put(("log", f"    ✗ HTTP {error.code}: {nombre_tif}"))
                except Exception as error:
                    errores += 1
                    completados += 1
                    self.cola.put(("log", f"    ✗ Error: {nombre_tif} ({error})"))
                finally:
                    if os.path.isfile(ruta_gz) and eliminar_gz:
                        try:
                            os.remove(ruta_gz)
                        except OSError:
                            pass

                self.cola.put((
                    "progreso",
                    (100 * completados / total, f"{completados} / {total}"),
                ))

            cancelado = self._cancelar
            if cancelado:
                estado = "Descarga cancelada"
            elif errores == 0:
                estado = "Descarga completada"
            else:
                estado = f"Completado con {errores} error(es)"

            descargados = total - errores - omitidos
            if cancelado:
                # conteo aproximado de lo procesado
                pass
            self.cola.put((
                "log",
                f"\nResumen: {max(descargados, 0)} descargados, {omitidos} omitidos, "
                f"{errores} con error.",
            ))
            self.cola.put(("fin", (estado, errores, cancelado)))

        threading.Thread(target=trabajador, daemon=True).start()

    def _solicitar_cancelacion(self) -> None:
        if self._descargando:
            self._cancelar = True
            self.lbl_estado.configure(text="Cancelando…")

    def _al_cerrar(self) -> None:
        if self._descargando:
            if not messagebox.askyesno(
                "Descarga en curso",
                "Hay una descarga en ejecución. ¿Cerrar de todas formas?",
            ):
                return
            self._cancelar = True
        self.root.destroy()

    def ejecutar(self) -> None:
        self.root.mainloop()


def main() -> int:
    VentanaDescargarChirps().ejecutar()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
