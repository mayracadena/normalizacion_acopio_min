"""Pestaña Clima mensual: descargar los meses nuevos y actualizar los Excel.

Todo el trabajo lo hace ``clima_mensual.py`` en un proceso hijo; esta pestaña
solo arma los argumentos, muestra el estado de cada variable y sigue el avance.
El estado (qué hay en disco y qué publicó cada fuente) también se pide a ese
script, con ``estado``, para que la interfaz no cargue rasterio ni dependa de
dónde vivan los scripts en el ejecutable congelado.
"""

from __future__ import annotations

import json
import os
from pathlib import Path

from PySide6.QtCore import QProcess, QProcessEnvironment, Qt, QTimer
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app.core import ajustes, entorno
from app.core import procesos as reg
from app.core.ejecucion import ESTADO_OK, Ejecucion, GestorEjecuciones
from app.ui import tema
from app.ui.widgets import SelectorArchivo, SelectorCarpeta, titulo_seccion

VARIABLES = [
    ("precipitacion", "Precipitación"),
    ("tmax", "Temperatura máxima"),
    ("tmin", "Temperatura mínima"),
    ("radiacion", "Radiación solar"),
]
SALIDAS = [
    ("municipio", "Municipal"),
    ("departamento", "Departamental"),
    ("censo", "Censo bovino (por CODIGO SIT)"),
]
ETIQUETA_SALIDA = {"municipio": "Mun.", "departamento": "Dep.", "censo": "Censo"}
URL_CDS = "https://cds.climate.copernicus.eu"
RUTA_CDSAPIRC = Path.home() / ".cdsapirc"


def _tarjeta(titulo: str, descripcion: str = "") -> tuple[QFrame, QVBoxLayout]:
    marco = QFrame()
    marco.setProperty("class", "tarjeta")
    capa = QVBoxLayout(marco)
    capa.setContentsMargins(16, 14, 16, 14)
    capa.setSpacing(8)
    etiqueta = QLabel(titulo)
    etiqueta.setProperty("class", "tituloTarjeta")
    capa.addWidget(etiqueta)
    if descripcion:
        detalle = QLabel(descripcion)
        detalle.setProperty("class", "descripcionTarjeta")
        detalle.setWordWrap(True)
        capa.addWidget(detalle)
    return marco, capa


def _boton(texto: str, secundario: bool = False) -> QPushButton:
    boton = QPushButton(texto)
    boton.setCursor(Qt.PointingHandCursor)
    if secundario:
        boton.setProperty("class", "secundario")
    return boton


def _abrir_en_explorador(padre: QWidget, ruta: str) -> None:
    if ruta and Path(ruta).exists():
        os.startfile(ruta)  # noqa: S606 (solo Windows, como el resto de la app)
    else:
        QMessageBox.information(
            padre, "Carpeta", f"La carpeta todavía no existe:\n{ruta or '(sin definir)'}"
        )


class PanelClima(QWidget):
    def __init__(self, gestor: GestorEjecuciones, parent=None):
        super().__init__(parent)
        self.gestor = gestor
        self.setObjectName("panelContenido")
        self.ejecucion: Ejecucion | None = None
        self.estado: dict = {}
        self._proc_estado: QProcess | None = None
        self._repetir_estado: bool | None = None
        self._resto_linea = ""
        self._primera_vez = True

        capa_raiz = QVBoxLayout(self)
        capa_raiz.setContentsMargins(28, 24, 28, 24)
        capa_raiz.setSpacing(16)
        capa_raiz.addWidget(
            titulo_seccion(
                "Clima mensual",
                "Precipitación, temperatura máxima y mínima y radiación solar. "
                "Revise qué falta, pulse «Actualizar ahora» y la herramienta "
                "descarga los meses nuevos y deja al día los Excel municipal, "
                "departamental y del censo bovino.",
            )
        )

        area = QScrollArea()
        area.setWidgetResizable(True)
        area.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        contenido = QWidget()
        contenido.setObjectName("panelContenido")
        capa = QVBoxLayout(contenido)
        capa.setContentsMargins(0, 0, 8, 0)
        capa.setSpacing(12)
        capa.addWidget(self._construir_carpeta())
        capa.addWidget(self._construir_estado())
        capa.addWidget(self._construir_actualizar())
        capa.addWidget(self._construir_copernicus())
        capa.addStretch(1)
        area.setWidget(contenido)
        capa_raiz.addWidget(area, 1)

        self._temporizador_base = QTimer(self)
        self._temporizador_base.setSingleShot(True)
        self._temporizador_base.setInterval(700)
        self._temporizador_base.timeout.connect(self._base_cambiada)
        self.selector_base.campo.textChanged.connect(lambda _t: self._temporizador_base.start())
        self._refrescar_clave()

    # ------------------------------------------------------------ secciones
    def _construir_carpeta(self) -> QWidget:
        marco, capa = _tarjeta(
            "1 · Carpeta de trabajo",
            "Una sola carpeta para todo. Adentro están las carpetas de GeoTIFF de "
            "cada variable, que es donde se guardan los meses nuevos, y ahí mismo "
            "se crea «RESULTADOS CLIMA» con los Excel.",
        )
        self.selector_base = SelectorCarpeta("clima_base", "Carpeta base del clima…")
        self.selector_base.fijar(ajustes.obtener("clima:base", "") or "")
        capa.addWidget(self.selector_base)

        self.etiqueta_rutas = QLabel("Revisando la carpeta…")
        self.etiqueta_rutas.setProperty("class", "descripcionTarjeta")
        self.etiqueta_rutas.setWordWrap(True)
        self.etiqueta_rutas.setTextInteractionFlags(Qt.TextSelectableByMouse)
        capa.addWidget(self.etiqueta_rutas)

        fila = QHBoxLayout()
        fila.addStretch(1)
        boton_base = _boton("Abrir carpeta base", secundario=True)
        boton_base.clicked.connect(lambda: _abrir_en_explorador(self, self._base()))
        fila.addWidget(boton_base)
        boton_resultados = _boton("Abrir resultados", secundario=True)
        boton_resultados.clicked.connect(self._abrir_resultados)
        fila.addWidget(boton_resultados)
        capa.addLayout(fila)
        return marco

    def _construir_estado(self) -> QWidget:
        marco, capa = _tarjeta(
            "2 · Qué hay y qué falta",
            "«En disco» son los GeoTIFF ya descargados; «Publicado» es el último "
            "mes que ofrece la fuente hoy. «Excel hasta» es el último mes que "
            "tienen los Excel generados.",
        )
        self.tabla = QTableWidget(len(VARIABLES), 5)
        self.tabla.setHorizontalHeaderLabels(
            ["Variable", "En disco", "Publicado", "Por descargar", "Excel hasta"]
        )
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tabla.setSelectionMode(QAbstractItemView.NoSelection)
        self.tabla.setFocusPolicy(Qt.NoFocus)
        self.tabla.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.tabla.setWordWrap(False)
        cabecera = self.tabla.horizontalHeader()
        cabecera.setSectionResizeMode(QHeaderView.ResizeToContents)
        cabecera.setSectionResizeMode(1, QHeaderView.Stretch)
        cabecera.setSectionResizeMode(4, QHeaderView.Stretch)
        for fila, (_id, nombre) in enumerate(VARIABLES):
            self.tabla.setItem(fila, 0, QTableWidgetItem(nombre))
            for columna in range(1, 5):
                self.tabla.setItem(fila, columna, QTableWidgetItem("…"))
            self.tabla.setRowHeight(fila, 30)
        self.tabla.setFixedHeight(32 + 30 * len(VARIABLES) + 6)
        capa.addWidget(self.tabla)

        fila = QHBoxLayout()
        self.etiqueta_estado = QLabel("")
        self.etiqueta_estado.setProperty("class", "descripcionTarjeta")
        self.etiqueta_estado.setWordWrap(True)
        fila.addWidget(self.etiqueta_estado, 1)
        self.boton_revisar = _boton("Volver a revisar", secundario=True)
        self.boton_revisar.clicked.connect(lambda: self._consultar_estado(con_red=True))
        fila.addWidget(self.boton_revisar)
        capa.addLayout(fila)
        return marco

    def _construir_actualizar(self) -> QWidget:
        marco, capa = _tarjeta(
            "3 · Actualizar",
            "Los Excel tienen nombre fijo y se reemplazan en cada corrida; la versión "
            "anterior queda en la subcarpeta «anteriores». Cada Excel trae el último "
            "mes, la serie mensual, la normal 1991-2020 y la anomalía.",
        )
        # Rejilla de dos columnas: cabe en la pestaña aun en pantallas angostas
        rejilla = QGridLayout()
        rejilla.setHorizontalSpacing(18)
        rejilla.setVerticalSpacing(6)
        rejilla.addWidget(self._rotulo("Variables:"), 0, 0, Qt.AlignTop)
        elegidas = ajustes.obtener("clima:variables", [v for v, _ in VARIABLES])
        self.casillas_variables: dict[str, QCheckBox] = {}
        for i, (clave, nombre) in enumerate(VARIABLES):
            casilla = QCheckBox(nombre)
            casilla.setChecked(clave in elegidas)
            rejilla.addWidget(casilla, i // 2, 1 + i % 2)
            self.casillas_variables[clave] = casilla
        rejilla.addWidget(self._rotulo("Excel:"), 2, 0, Qt.AlignTop)
        elegidas = ajustes.obtener("clima:salidas", ["municipio", "departamento"])
        self.casillas_salidas: dict[str, QCheckBox] = {}
        for i, (clave, nombre) in enumerate(SALIDAS):
            casilla = QCheckBox(nombre)
            casilla.setChecked(clave in elegidas)
            rejilla.addWidget(casilla, 2 + i // 2, 1 + i % 2)
            self.casillas_salidas[clave] = casilla
        rejilla.setColumnStretch(3, 1)
        capa.addLayout(rejilla)

        self.casilla_descargar = QCheckBox(
            "Descargar primero los meses nuevos (solo baja lo que falta)"
        )
        self.casilla_descargar.setChecked(bool(ajustes.obtener("clima:descargar", True)))
        capa.addWidget(self.casilla_descargar)

        self.bloque_censo = QWidget()
        capa_censo = QVBoxLayout(self.bloque_censo)
        capa_censo.setContentsMargins(0, 4, 0, 0)
        capa_censo.setSpacing(4)
        capa_censo.addWidget(self._rotulo("Base del censo bovino:"))
        self.selector_censo = SelectorArchivo(
            "clima_censo",
            "Bases de predios (*.parquet *.xlsx *.csv)",
            "Parquet, Excel o CSV con CODIGO_SIT…",
        )
        self.selector_censo.fijar(ajustes.obtener("clima:censo", "") or "")
        capa_censo.addWidget(self.selector_censo)
        nota = QLabel(
            "Debe traer CODIGO_SIT y coordenadas (latitud/longitud) o el código "
            "DIVIPOLA del municipio. Por defecto se usa el padrón de los 599.985 "
            "predios con la ubicación ya validada. Tarda unos 3 minutos por variable."
        )
        nota.setProperty("class", "notaTarjeta")
        nota.setWordWrap(True)
        capa_censo.addWidget(nota)
        capa.addWidget(self.bloque_censo)
        self.casillas_salidas["censo"].toggled.connect(self.bloque_censo.setVisible)
        self.bloque_censo.setVisible(self.casillas_salidas["censo"].isChecked())

        fila_botones = QHBoxLayout()
        self.boton_resultados = _boton("Abrir resultados", secundario=True)
        self.boton_resultados.clicked.connect(self._abrir_resultados)
        fila_botones.addWidget(self.boton_resultados)
        fila_botones.addStretch(1)
        self.boton_detener = _boton("Detener", secundario=True)
        self.boton_detener.setProperty("class", "peligro")
        self.boton_detener.setEnabled(False)
        self.boton_detener.clicked.connect(self._detener)
        fila_botones.addWidget(self.boton_detener)
        self.boton_actualizar = _boton("Actualizar ahora")
        self.boton_actualizar.clicked.connect(self._actualizar)
        fila_botones.addWidget(self.boton_actualizar)
        capa.addLayout(fila_botones)

        self.barra = QProgressBar()
        self.barra.setRange(0, 100)
        self.barra.setValue(0)
        self.barra.setTextVisible(False)
        self.barra.setFixedHeight(8)
        self.barra.setVisible(False)
        capa.addWidget(self.barra)
        self.etiqueta_avance = QLabel("")
        self.etiqueta_avance.setProperty("class", "descripcionTarjeta")
        capa.addWidget(self.etiqueta_avance)

        self.visor = QPlainTextEdit()
        self.visor.setObjectName("visorLog")
        self.visor.setReadOnly(True)
        self.visor.setMinimumHeight(220)
        self.visor.setPlaceholderText("Aquí aparece el avance de la actualización.")
        capa.addWidget(self.visor)
        return marco

    def _construir_copernicus(self) -> QWidget:
        marco, capa = _tarjeta(
            "Clave de Copernicus (solo para radiación solar)",
            "La radiación solar mensual acumulada viene de ERA5-Land (Copernicus), "
            "que es gratuita pero pide una cuenta. TerraClimate, la fuente "
            "anterior, solo publica años completos y 2026 no sale hasta 2027.",
        )
        self.etiqueta_clave = QLabel("")
        self.etiqueta_clave.setWordWrap(True)
        capa.addWidget(self.etiqueta_clave)
        pasos = QLabel(
            f"1. Cree una cuenta gratuita en <a href='{URL_CDS}'>cds.climate.copernicus.eu</a>.<br>"
            "2. En su perfil copie el «Personal Access Token» y péguelo abajo.<br>"
            "3. Abra el <a href='" + URL_CDS + "/datasets/reanalysis-era5-land-monthly-means"
            "?tab=download'>formulario de ERA5-Land</a> y acepte la licencia al final "
            "de la página (una sola vez)."
        )
        pasos.setProperty("class", "descripcionTarjeta")
        pasos.setOpenExternalLinks(True)
        pasos.setWordWrap(True)
        capa.addWidget(pasos)
        fila = QHBoxLayout()
        self.campo_clave = QLineEdit()
        self.campo_clave.setEchoMode(QLineEdit.Password)
        self.campo_clave.setPlaceholderText("Pegue aquí su token de Copernicus…")
        fila.addWidget(self.campo_clave, 1)
        boton = _boton("Guardar clave", secundario=True)
        boton.clicked.connect(self._guardar_clave)
        fila.addWidget(boton)
        capa.addLayout(fila)
        return marco

    @staticmethod
    def _rotulo(texto: str) -> QLabel:
        etiqueta = QLabel(texto)
        etiqueta.setMinimumWidth(70)
        etiqueta.setStyleSheet("font-weight: 600;")
        return etiqueta

    # ------------------------------------------------------------ estado
    def showEvent(self, evento) -> None:  # noqa: N802 (API Qt)
        super().showEvent(evento)
        if self._primera_vez:
            self._primera_vez = False
            self._consultar_estado(con_red=False)

    def _base(self) -> str:
        return self.selector_base.ruta()

    def _base_cambiada(self) -> None:
        base = self._base()
        if base and base != ajustes.obtener("clima:base", ""):
            ajustes.guardar("clima:base", base)
        if not self._primera_vez:
            self._consultar_estado(con_red=False)

    def _consultar_estado(self, con_red: bool) -> None:
        """Pide el estado al script; primero local (rápido) y luego con red."""
        if self._proc_estado is not None:
            self._repetir_estado = con_red or bool(self._repetir_estado)
            return
        argumentos = ["--run", "clima_mensual", "estado"]
        if self._base():
            argumentos += ["--base", self._base()]
        if not con_red:
            argumentos.append("--sin-red")
        programa, args = entorno.comando_subproceso(argumentos)
        proceso = QProcess(self)
        proceso.setProcessChannelMode(QProcess.MergedChannels)
        proceso.setWorkingDirectory(str(entorno.dir_scripts()))
        ambiente = QProcessEnvironment.systemEnvironment()
        for clave, valor in (("PYTHONIOENCODING", "utf-8"), ("PYTHONUTF8", "1")):
            ambiente.insert(clave, valor)
        proceso.setProcessEnvironment(ambiente)
        proceso.finished.connect(lambda *_a, p=proceso, r=con_red: self._estado_listo(p, r))
        self._proc_estado = proceso
        self.boton_revisar.setEnabled(False)
        self.etiqueta_estado.setText(
            "Consultando las fuentes en internet…" if con_red else "Revisando la carpeta…"
        )
        proceso.start(programa, args)

    def _estado_listo(self, proceso: QProcess, con_red: bool) -> None:
        texto = proceso.readAllStandardOutput().data().decode("utf-8", errors="replace")
        proceso.deleteLater()
        self._proc_estado = None
        self.boton_revisar.setEnabled(True)
        linea = next((l for l in texto.splitlines() if l.startswith("@@estado ")), None)
        if linea is None:
            self.etiqueta_estado.setText("No se pudo leer el estado. Detalle técnico:\n" + texto[-600:])
        else:
            self.estado = json.loads(linea[len("@@estado "):])
            self._pintar_estado(con_red)

        pendiente, self._repetir_estado = self._repetir_estado, None
        if pendiente is not None:
            self._consultar_estado(pendiente)
        elif not con_red and linea is not None:
            self._consultar_estado(con_red=True)

    def _pintar_estado(self, con_red: bool) -> None:
        estado = self.estado
        if not self._base():
            self.selector_base.campo.blockSignals(True)
            self.selector_base.fijar(estado["base"])
            self.selector_base.campo.blockSignals(False)
            ajustes.guardar("clima:base", estado["base"])
        if not self.selector_censo.ruta() and estado.get("censo_defecto"):
            self.selector_censo.fijar(estado["censo_defecto"])

        if not estado.get("base_existe"):
            self.etiqueta_rutas.setText(f"⚠ La carpeta base no existe: {estado['base']}")
        else:
            lineas = [f"<b>Excel de resultados:</b> {estado['resultados']}"]
            lineas += [
                f"<b>GeoTIFF {v['titulo'].lower()}:</b> {v['carpeta_rasters']}"
                for v in estado["variables"]
            ]
            self.etiqueta_rutas.setText("<br>".join(lineas))

        errores = []
        for fila, variable in enumerate(estado["variables"]):
            if variable["n"]:
                disco = f"{variable['primero']} a {variable['ultimo']}  ({variable['n']} meses)"
                if variable.get("huecos"):
                    disco += f" · {variable['huecos']} huecos"
            else:
                disco = "Sin GeoTIFF todavía"
            self._celda(fila, 1, disco)

            if variable["publicado"]:
                self._celda(fila, 2, variable["publicado"])
                faltan = variable["faltan"] or 0
                if faltan == 0:
                    self._celda(fila, 3, "Al día", tema.VERDE_OK)
                else:
                    texto = f"{faltan} mes(es)"
                    if variable["id"] == "radiacion" and not estado.get("clave_copernicus"):
                        texto += " · falta la clave"
                    self._celda(fila, 3, texto, tema.AMBAR)
            elif variable["error_red"]:
                errores.append(variable["titulo"])
                self._celda(fila, 2, "Sin conexión", tema.ROJO_ERROR)
                self._celda(fila, 3, "—")
            elif con_red:
                self._celda(fila, 2, "No disponible", tema.ROJO_ERROR)
                self._celda(fila, 3, "—")
            else:
                self._celda(fila, 2, "consultando…")
                self._celda(fila, 3, "…")

            excel = variable.get("excel") or {}
            partes = [
                f"{ETIQUETA_SALIDA[clave]} {excel[clave]}"
                for clave in ("municipio", "departamento", "censo") if clave in excel
            ]
            self._celda(fila, 4, " · ".join(partes) if partes else "Aún no generados")
            self.tabla.item(fila, 0).setToolTip(variable["carpeta_rasters"])

        if errores:
            self.etiqueta_estado.setText(
                "No se pudo consultar " + ", ".join(errores)
                + ". Revise la conexión a internet (o la VPN) y pulse «Volver a revisar»."
            )
        elif con_red:
            self.etiqueta_estado.setText("Fuentes consultadas.")
        else:
            self.etiqueta_estado.setText("Consultando las fuentes en internet…")
        self._refrescar_clave()

    def _celda(self, fila: int, columna: int, texto: str, color: str | None = None) -> None:
        item = self.tabla.item(fila, columna)
        item.setText(texto)
        item.setForeground(QColor(color or tema.TEXTO))

    # ------------------------------------------------------------ ejecución
    def _seleccion(self, casillas: dict[str, QCheckBox]) -> list[str]:
        return [clave for clave, casilla in casillas.items() if casilla.isChecked()]

    def _actualizar(self) -> None:
        if self.ejecucion is not None and self.ejecucion.en_curso():
            return
        base = self._base()
        variables = self._seleccion(self.casillas_variables)
        salidas = self._seleccion(self.casillas_salidas)
        descargar = self.casilla_descargar.isChecked()
        if not base or not Path(base).is_dir():
            QMessageBox.warning(self, "Carpeta base", "Elija una carpeta base que exista.")
            return
        if not variables:
            QMessageBox.warning(self, "Variables", "Marque al menos una variable.")
            return
        if not salidas and not descargar:
            QMessageBox.warning(
                self, "Nada que hacer", "Marque algún Excel o la descarga de meses nuevos."
            )
            return
        censo = self.selector_censo.ruta()
        if "censo" in salidas and not Path(censo).is_file():
            QMessageBox.warning(self, "Censo bovino", "Elija el archivo de la base del censo bovino.")
            return
        if "radiacion" in variables and descargar and not self.estado.get("clave_copernicus"):
            respuesta = QMessageBox.question(
                self,
                "Falta la clave de Copernicus",
                "Sin la clave no se puede descargar la radiación solar (vea la "
                "sección «Clave de Copernicus» al final de esta pestaña).\n\n"
                "¿Continuar de todas formas? La radiación usará solo lo que ya "
                "esté en disco.",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if respuesta != QMessageBox.Yes:
                return

        ajustes.guardar("clima:variables", variables)
        ajustes.guardar("clima:salidas", salidas)
        ajustes.guardar("clima:descargar", descargar)
        if censo:
            ajustes.guardar("clima:censo", censo)

        argumentos = [
            "actualizar",
            "--base", base,
            "--variables", ",".join(variables),
            "--salidas", ",".join(salidas),
        ]
        if "censo" in salidas:
            argumentos += ["--censo", censo]
        if not descargar:
            argumentos.append("--sin-descarga")

        self.visor.clear()
        self._resto_linea = ""
        self.barra.setValue(0)
        self.barra.setVisible(True)
        self.etiqueta_avance.setText("Iniciando…")
        self.boton_actualizar.setEnabled(False)
        self.boton_detener.setEnabled(True)
        self.ejecucion = self.gestor.lanzar(reg.obtener("clima_mensual"), argumentos)
        self.ejecucion.salida_recibida.connect(self._al_recibir)
        self.ejecucion.finalizada.connect(self._al_terminar)

    def _al_recibir(self, texto: str) -> None:
        texto = self._resto_linea + texto
        lineas = texto.split("\n")
        self._resto_linea = lineas.pop()
        for linea in lineas:
            linea = linea.rstrip("\r")
            if linea.startswith("@@progreso "):
                _marca, valor, *descripcion = linea.split(" ", 2)
                try:
                    self.barra.setValue(int(valor))
                except ValueError:
                    pass
                self.etiqueta_avance.setText(descripcion[0] if descripcion else "")
            else:
                self.visor.appendPlainText(linea)

    def _al_terminar(self, ejecucion: Ejecucion) -> None:
        if self._resto_linea:
            self._al_recibir("\n")
        self.boton_actualizar.setEnabled(True)
        self.boton_detener.setEnabled(False)
        self._consultar_estado(con_red=True)
        resultados = self.estado.get("resultados", "")
        if ejecucion.estado == ESTADO_OK:
            self.barra.setValue(100)
            self.etiqueta_avance.setText(f"Terminado en {ejecucion.duracion_texto()}.")
            caja = QMessageBox(self)
            caja.setIcon(QMessageBox.Information)
            caja.setWindowTitle("Clima actualizado")
            caja.setText(f"Los Excel quedaron en:\n{resultados}")
            abrir = caja.addButton("Abrir carpeta", QMessageBox.AcceptRole)
            caja.addButton("Cerrar", QMessageBox.RejectRole)
            caja.exec()
            if caja.clickedButton() is abrir:
                _abrir_en_explorador(self, resultados)
        else:
            self.etiqueta_avance.setText(f"{ejecucion.estado}. Revise el registro de abajo.")
            QMessageBox.warning(
                self,
                "Actualización con problemas",
                "Algunas partes no terminaron bien; el resumen está al final del "
                "registro de esta pestaña.\n\n"
                f"Log completo:\n{ejecucion.ruta_log}",
            )

    def _detener(self) -> None:
        if self.ejecucion is None or not self.ejecucion.en_curso():
            return
        respuesta = QMessageBox.question(
            self,
            "Detener",
            "¿Detener la actualización? Los Excel que ya se escribieron se "
            "conservan; los que estaban en curso quedan como estaban.",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if respuesta == QMessageBox.Yes:
            self.ejecucion.detener()

    def _abrir_resultados(self) -> None:
        _abrir_en_explorador(self, self.estado.get("resultados", ""))

    # ------------------------------------------------------------ Copernicus
    def _refrescar_clave(self) -> None:
        configurada = self.estado.get("clave_copernicus")
        if configurada is None:
            configurada = RUTA_CDSAPIRC.is_file()
        if configurada:
            self.etiqueta_clave.setText(f"✓ Clave configurada ({RUTA_CDSAPIRC}).")
            self.etiqueta_clave.setStyleSheet(f"color: {tema.VERDE_OK}; font-weight: 600;")
        else:
            self.etiqueta_clave.setText(
                "Falta la clave: sin ella no se puede descargar la radiación solar. "
                "Las demás variables funcionan igual."
            )
            self.etiqueta_clave.setStyleSheet(f"color: {tema.AMBAR}; font-weight: 600;")

    def _guardar_clave(self) -> None:
        token = self.campo_clave.text().strip()
        if not token or " " in token:
            QMessageBox.warning(self, "Clave", "Pegue el token completo, sin espacios.")
            return
        if RUTA_CDSAPIRC.is_file():
            respuesta = QMessageBox.question(
                self,
                "Reemplazar clave",
                f"Ya existe {RUTA_CDSAPIRC}. ¿Reemplazarlo con la clave nueva?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if respuesta != QMessageBox.Yes:
                return
        try:
            RUTA_CDSAPIRC.write_text(
                f"url: {URL_CDS}/api\nkey: {token}\n", encoding="utf-8"
            )
        except OSError as exc:
            QMessageBox.critical(self, "Clave", f"No se pudo guardar la clave:\n{exc}")
            return
        self.campo_clave.clear()
        self.estado["clave_copernicus"] = True
        self._refrescar_clave()
        QMessageBox.information(
            self,
            "Clave guardada",
            "Listo. Recuerde aceptar una vez la licencia de ERA5-Land en el "
            "formulario de Copernicus; sin eso la descarga se rechaza.",
        )
