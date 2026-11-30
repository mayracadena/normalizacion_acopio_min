"""Pestaña Cruce catastral: cada punto del censo cae en un solo predio.

La ventana solo arma las opciones. El cruce lo hace ``cruce_catastro.py``
en un proceso hijo, leyendo los polígonos por bloques.
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path

from PySide6.QtCore import QProcess, QProcessEnvironment, Qt, QTimer
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app.core import ajustes, entorno
from app.core import procesos as reg
from app.core.ejecucion import ESTADO_OK, Ejecucion, GestorEjecuciones
from app.ui.widgets import SelectorArchivo, SelectorCarpeta, titulo_seccion


def _catastro_defecto() -> str:
    raiz = str(entorno.dir_scripts())
    if raiz not in sys.path:
        sys.path.insert(0, raiz)
    from cruce_catastro import CATASTRO_DEFECTO

    return CATASTRO_DEFECTO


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


class PanelCruceCatastro(QWidget):
    def __init__(self, gestor: GestorEjecuciones, parent=None):
        super().__init__(parent)
        self.gestor = gestor
        self.setObjectName("panelContenido")
        self.ejecucion: Ejecucion | None = None
        self._proc_esquema: QProcess | None = None
        self._resto_linea = ""
        self._resultado: dict = {}
        self._primera_vez = True
        self._esquema: dict = {}
        self._items: dict[tuple[str, str], QTreeWidgetItem] = {}
        self._puntos_consulta = ""
        self._catastro_consulta = ""

        capa_raiz = QVBoxLayout(self)
        capa_raiz.setContentsMargins(28, 24, 28, 24)
        capa_raiz.setSpacing(16)
        capa_raiz.addWidget(
            titulo_seccion(
                "Cruce catastral",
                "Cada punto del censo se une al predio catastral que lo contiene. "
                "La relación es la ubicación, no un campo en común: CODIGO_SIT no "
                "existe en el catastro. Si varios polígonos cubren el mismo punto, "
                "se queda el de menor área de terreno. Un predio puede contener "
                "varios puntos. CODIGO_SIT y el código catastral salen siempre.",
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
        capa.addWidget(self._construir_puntos())
        capa.addWidget(self._construir_catastro())
        capa.addWidget(self._construir_columnas())
        capa.addWidget(self._construir_salida())
        capa.addStretch(1)
        area.setWidget(contenido)
        capa_raiz.addWidget(area, 1)

        self._temporizador = QTimer(self)
        self._temporizador.setSingleShot(True)
        self._temporizador.setInterval(700)
        self._temporizador.timeout.connect(self._fuente_cambiada)
        self.selector_puntos.campo.textChanged.connect(lambda _t: self._temporizador.start())
        self.selector_catastro.campo.textChanged.connect(lambda _t: self._temporizador.start())

    def showEvent(self, evento) -> None:  # noqa: N802 (API Qt)
        super().showEvent(evento)
        if self._primera_vez:
            self._primera_vez = False
            self._consultar_esquema()

    def _construir_puntos(self) -> QWidget:
        marco, capa = _tarjeta(
            "1 · Puntos del censo",
            "Use la salida de Georreferenciación, u otra capa con CODIGO_SIT. "
            "Sirve parquet, Excel, CSV, shapefile, GeoJSON, KML o geopaquete.",
        )
        self.selector_puntos = SelectorArchivo(
            "cruce_catastro_puntos",
            "Puntos (*.parquet *.xlsx *.xlsm *.xls *.csv *.shp *.geojson *.json *.kml *.gpkg)",
            "Puntos georreferenciados…",
        )
        self.selector_puntos.fijar(ajustes.obtener("cruce_catastro:puntos", "") or "")
        capa.addWidget(self.selector_puntos)
        return marco

    def _construir_catastro(self) -> QWidget:
        marco, capa = _tarjeta(
            "2 · Base catastral",
            "Geopaquete de predios. Por defecto es la base nacional unida. "
            "Solo se leen los polígonos cercanos a los puntos, no los 11,7 millones.",
        )
        self.selector_catastro = SelectorArchivo(
            "cruce_catastro_catastro",
            "Catastro (*.gpkg *.shp *.geojson *.json)",
            "Base catastral…",
        )
        guardada = ajustes.obtener("cruce_catastro:catastro", "") or ""
        self.selector_catastro.fijar(guardada or _catastro_defecto())
        capa.addWidget(self.selector_catastro)
        self.etiqueta_fuente = QLabel("Al elegir los dos archivos se leen las columnas.")
        self.etiqueta_fuente.setProperty("class", "descripcionTarjeta")
        self.etiqueta_fuente.setWordWrap(True)
        capa.addWidget(self.etiqueta_fuente)
        return marco

    def _construir_columnas(self) -> QWidget:
        marco, capa = _tarjeta(
            "3 · Columnas que viajan juntas",
            "Marque qué columnas del censo y qué columnas del catastro quiere "
            "ver en la misma fila. No se emparejan por nombre: el punto entra "
            "al polígono. Si un nombre se repite, el del catastro queda con el "
            "sufijo __catastro. CODIGO_SIT y codigo no se pueden quitar; el "
            "código del predio sale en la columna codigo_catastral. NOTA_CRUCE "
            "dice si hubo un solo polígono, si se eligió el de menor área, "
            "si el punto quedó por fuera o si no tenía coordenada.",
        )
        self.buscador = QLineEdit()
        self.buscador.setPlaceholderText("Buscar columna…")
        self.buscador.textChanged.connect(self._filtrar_columnas)
        capa.addWidget(self.buscador)

        fila_listas = QHBoxLayout()
        self.arbol_puntos = self._arbol("Puntos del censo")
        self.arbol_catastro = self._arbol("Predios catastrales")
        fila_listas.addWidget(self.arbol_puntos, 1)
        fila_listas.addWidget(self.arbol_catastro, 1)
        capa.addLayout(fila_listas)

        fila = QHBoxLayout()
        for texto, modo in (
            ("Por defecto", "defecto"),
            ("Todas", "todas"),
            ("Ninguna", "ninguna"),
        ):
            boton = _boton(texto, secundario=True)
            boton.clicked.connect(lambda _c=False, m=modo: self._aplicar_modo(m))
            fila.addWidget(boton)
        fila.addStretch(1)
        self.etiqueta_columnas = QLabel("")
        self.etiqueta_columnas.setProperty("class", "descripcionTarjeta")
        fila.addWidget(self.etiqueta_columnas)
        capa.addLayout(fila)
        return marco

    def _arbol(self, titulo: str) -> QTreeWidget:
        arbol = QTreeWidget()
        arbol.setHeaderHidden(False)
        arbol.setHeaderLabels([titulo])
        arbol.setMinimumHeight(280)
        arbol.setMaximumHeight(360)
        arbol.itemChanged.connect(self._al_cambiar_item)
        return arbol

    def _construir_salida(self) -> QWidget:
        marco, capa = _tarjeta(
            "4 · Salida",
            "El nombre queda cruce_catastro_{fecha}_{hora}. "
            "En Excel, CODIGO_SIT y el código catastral salen como texto "
            "para conservar los ceros. Shapefile, GeoJSON, KML y geopaquete "
            "son los mismos puntos en WGS84. Si el resultado no cabe en Excel, "
            "se escriben CSV y Parquet.",
        )
        fila_formato = QHBoxLayout()
        rotulo = QLabel("Formato")
        rotulo.setProperty("class", "descripcionTarjeta")
        fila_formato.addWidget(rotulo)
        self.combo_formato = QComboBox()
        self.combo_formato.addItem("Parquet", "parquet")
        self.combo_formato.addItem("Excel (.xlsx)", "xlsx")
        self.combo_formato.addItem("CSV (UTF-8, punto y coma)", "csv")
        self.combo_formato.addItem("Shapefile (.shp)", "shp")
        self.combo_formato.addItem("GeoJSON (.geojson)", "geojson")
        self.combo_formato.addItem("KML (.kml)", "kml")
        self.combo_formato.addItem("Geopaquete (.gpkg)", "gpkg")
        formato = ajustes.obtener("cruce_catastro:formato", "parquet")
        indice = self.combo_formato.findData(formato)
        self.combo_formato.setCurrentIndex(indice if indice >= 0 else 0)
        self.combo_formato.currentIndexChanged.connect(lambda _i: self._actualizar_nombre())
        fila_formato.addWidget(self.combo_formato)
        fila_formato.addStretch(1)
        capa.addLayout(fila_formato)

        capa.addWidget(QLabel("Carpeta de salida"))
        self.selector_salida = SelectorCarpeta(
            "cruce_catastro_salida",
            "Carpeta donde se guarda el cruce…",
        )
        self.selector_salida.fijar(ajustes.obtener("cruce_catastro:salida", "") or "")
        self.selector_salida.campo.textChanged.connect(lambda _t: self._actualizar_nombre())
        capa.addWidget(self.selector_salida)

        self.etiqueta_nombre = QLabel("")
        self.etiqueta_nombre.setProperty("class", "notaTarjeta")
        self.etiqueta_nombre.setWordWrap(True)
        capa.addWidget(self.etiqueta_nombre)
        self._actualizar_nombre()

        self.barra = QProgressBar()
        self.barra.setRange(0, 100)
        self.barra.setVisible(False)
        capa.addWidget(self.barra)
        self.etiqueta_avance = QLabel("")
        self.etiqueta_avance.setProperty("class", "descripcionTarjeta")
        self.etiqueta_avance.setWordWrap(True)
        capa.addWidget(self.etiqueta_avance)

        fila = QHBoxLayout()
        fila.addStretch(1)
        self.boton_abrir = _boton("Abrir carpeta", secundario=True)
        self.boton_abrir.clicked.connect(lambda: _abrir_en_explorador(self, self.selector_salida.ruta()))
        fila.addWidget(self.boton_abrir)
        self.boton_detener = _boton("Detener", secundario=True)
        self.boton_detener.setEnabled(False)
        self.boton_detener.clicked.connect(self._detener)
        fila.addWidget(self.boton_detener)
        self.boton_generar = _boton("Generar")
        self.boton_generar.clicked.connect(self._generar)
        fila.addWidget(self.boton_generar)
        capa.addLayout(fila)

        self.visor = QPlainTextEdit()
        self.visor.setObjectName("visorLog")
        self.visor.setReadOnly(True)
        self.visor.setMinimumHeight(180)
        self.visor.setPlaceholderText("Aquí aparece el avance del cruce.")
        capa.addWidget(self.visor)
        return marco

    def _puntos(self) -> str:
        return self.selector_puntos.ruta()

    def _catastro(self) -> str:
        return self.selector_catastro.ruta()

    def _fuente_cambiada(self) -> None:
        if self._puntos():
            ajustes.guardar("cruce_catastro:puntos", self._puntos())
        if self._catastro():
            ajustes.guardar("cruce_catastro:catastro", self._catastro())
        if not self._primera_vez:
            self._consultar_esquema()

    def _consultar_esquema(self) -> None:
        puntos = self._puntos()
        catastro = self._catastro()
        if not puntos or not Path(puntos).is_file() or not catastro or not Path(catastro).is_file():
            self.etiqueta_fuente.setText("Indique el archivo de puntos y la base catastral.")
            return
        if self._proc_esquema is not None:
            return
        self._puntos_consulta = puntos
        self._catastro_consulta = catastro
        programa, args = entorno.comando_subproceso(
            [
                "--run",
                "cruce_catastro",
                "--esquema",
                "--puntos",
                puntos,
                "--catastro",
                catastro,
            ]
        )
        proceso = QProcess(self)
        proceso.setProcessChannelMode(QProcess.MergedChannels)
        proceso.setWorkingDirectory(str(entorno.dir_scripts()))
        ambiente = QProcessEnvironment.systemEnvironment()
        for clave, valor in (
            ("PYTHONIOENCODING", "utf-8"),
            ("PYTHONUTF8", "1"),
            ("PYTHONUNBUFFERED", "1"),
        ):
            ambiente.insert(clave, valor)
        proceso.setProcessEnvironment(ambiente)
        proceso.finished.connect(lambda *_a, p=proceso: self._esquema_listo(p))
        self._proc_esquema = proceso
        self.etiqueta_fuente.setText("Leyendo columnas de los puntos y del catastro…")
        self.boton_generar.setEnabled(False)
        proceso.start(programa, args)

    def _esquema_listo(self, proceso: QProcess) -> None:
        texto = proceso.readAllStandardOutput().data().decode("utf-8", errors="replace")
        proceso.deleteLater()
        self._proc_esquema = None
        self.boton_generar.setEnabled(self.ejecucion is None or not self.ejecucion.en_curso())
        if self._puntos() != self._puntos_consulta or self._catastro() != self._catastro_consulta:
            self._consultar_esquema()
            return
        linea = next((linea for linea in texto.splitlines() if linea.startswith("@@esquema ")), None)
        if linea is None:
            self.etiqueta_fuente.setText("No se pudieron leer las columnas.\n" + texto[-800:])
            return
        self._esquema = json.loads(linea[len("@@esquema ") :])
        filas = self._esquema.get("filas_puntos", 0)
        self.etiqueta_fuente.setText(
            f"{filas:,} puntos · capa {self._esquema.get('capa', '')} · "
            f"{self._esquema.get('crs_catastro', '')}".replace(",", ".")
        )
        self._pintar_columnas()
        self._actualizar_nombre()

    def _pintar_columnas(self) -> None:
        sit = self._esquema.get("codigo_sit") or "CODIGO_SIT"
        puntos = ajustes.obtener("cruce_catastro:columnas_puntos", None)
        catastro = ajustes.obtener("cruce_catastro:columnas_catastro", None)
        self._items = {}
        self._llenar(
            self.arbol_puntos,
            self._esquema.get("columnas_puntos", []),
            "puntos",
            puntos if isinstance(puntos, list) else None,
            {sit},
        )
        nombres_catastro = [item["nombre"] for item in self._esquema.get("columnas_catastro", [])]
        codigo = "codigo" if "codigo" in nombres_catastro else "numero_predial"
        self._llenar(
            self.arbol_catastro,
            self._esquema.get("columnas_catastro", []),
            "catastro",
            catastro if isinstance(catastro, list) else None,
            {codigo},
        )
        self._contar_columnas()

    def _llenar(
        self,
        arbol: QTreeWidget,
        columnas: list[dict],
        lado: str,
        guardadas: list[str] | None,
        obligatorias: set[str],
    ) -> None:
        arbol.blockSignals(True)
        arbol.clear()
        negrita = QFont()
        negrita.setBold(True)
        sit = self._esquema.get("codigo_sit") or "CODIGO_SIT"
        for columna in columnas:
            nombre = columna["nombre"]
            obligatoria = nombre in obligatorias
            if lado == "puntos" and nombre == sit:
                texto = "CODIGO_SIT" if nombre == "CODIGO_SIT" else f"{nombre}  →  CODIGO_SIT"
            elif lado == "catastro" and nombre in {"codigo", "numero_predial"} and obligatoria:
                texto = f"{nombre}  →  codigo_catastral"
            else:
                texto = nombre
            hijo = QTreeWidgetItem([texto])
            hijo.setFlags(hijo.flags() | Qt.ItemIsUserCheckable)
            hijo.setData(0, Qt.UserRole, nombre)
            hijo.setData(0, Qt.UserRole + 1, bool(columna.get("defecto")))
            hijo.setData(0, Qt.UserRole + 2, lado)
            hijo.setData(0, Qt.UserRole + 3, obligatoria)
            if obligatoria:
                hijo.setFont(0, negrita)
            if guardadas is None:
                marcado = bool(columna.get("defecto")) or obligatoria
            else:
                marcado = nombre in guardadas or obligatoria
            hijo.setCheckState(0, Qt.Checked if marcado else Qt.Unchecked)
            arbol.addTopLevelItem(hijo)
            self._items[(lado, nombre)] = hijo
        arbol.blockSignals(False)

    def _al_cambiar_item(self, item: QTreeWidgetItem, _columna: int) -> None:
        if item.data(0, Qt.UserRole + 3) and item.checkState(0) != Qt.Checked:
            arbol = item.treeWidget()
            if arbol is not None:
                arbol.blockSignals(True)
                item.setCheckState(0, Qt.Checked)
                arbol.blockSignals(False)
        self._contar_columnas()

    def _aplicar_modo(self, modo: str) -> None:
        for item in self._items.values():
            arbol = item.treeWidget()
            if arbol is not None:
                arbol.blockSignals(True)
        for item in self._items.values():
            obligatoria = bool(item.data(0, Qt.UserRole + 3))
            if modo == "defecto":
                marcado = bool(item.data(0, Qt.UserRole + 1)) or obligatoria
            elif modo == "todas":
                marcado = True
            else:
                marcado = obligatoria
            item.setCheckState(0, Qt.Checked if marcado else Qt.Unchecked)
        for item in self._items.values():
            arbol = item.treeWidget()
            if arbol is not None:
                arbol.blockSignals(False)
        self._contar_columnas()

    def _filtrar_columnas(self, texto: str) -> None:
        consulta = texto.casefold().strip()
        for item in self._items.values():
            nombre = str(item.data(0, Qt.UserRole) or "")
            muestra = consulta in item.text(0).casefold() or consulta in nombre.casefold()
            item.setHidden(bool(consulta) and not muestra)

    def _contar_columnas(self) -> None:
        puntos = len(self._marcadas("puntos"))
        catastro = len(self._marcadas("catastro"))
        self.etiqueta_columnas.setText(f"{puntos} del censo · {catastro} del catastro")

    def _marcadas(self, lado: str) -> list[str]:
        return [
            str(item.data(0, Qt.UserRole))
            for (grupo, _nombre), item in self._items.items()
            if grupo == lado and item.checkState(0) == Qt.Checked
        ]

    def _actualizar_nombre(self) -> None:
        formato = self.combo_formato.currentData() or "parquet"
        self.etiqueta_nombre.setText(f"Nombre sugerido: cruce_catastro_fecha_hora.{formato}")

    def _generar(self) -> None:
        if self.ejecucion is not None and self.ejecucion.en_curso():
            return
        puntos = self._puntos()
        catastro = self._catastro()
        if not puntos or not Path(puntos).is_file():
            QMessageBox.warning(self, "Puntos", "Elija el archivo de puntos del censo.")
            return
        if not catastro or not Path(catastro).is_file():
            QMessageBox.warning(self, "Catastro", "Elija la base catastral.")
            return
        columnas_puntos = self._marcadas("puntos")
        columnas_catastro = self._marcadas("catastro")
        sit = self._esquema.get("codigo_sit") or "CODIGO_SIT"
        if sit not in columnas_puntos:
            columnas_puntos.insert(0, sit)
        carpeta = self.selector_salida.ruta()
        if not carpeta:
            carpeta = str(Path(puntos).parent)
            self.selector_salida.fijar(carpeta)
        Path(carpeta).mkdir(parents=True, exist_ok=True)
        formato = self.combo_formato.currentData() or "parquet"

        ajustes.guardar("cruce_catastro:puntos", puntos)
        ajustes.guardar("cruce_catastro:catastro", catastro)
        ajustes.guardar("cruce_catastro:salida", carpeta)
        ajustes.guardar("cruce_catastro:formato", formato)
        ajustes.guardar("cruce_catastro:columnas_puntos", columnas_puntos)
        ajustes.guardar("cruce_catastro:columnas_catastro", columnas_catastro)

        argumentos = [
            "--puntos",
            puntos,
            "--catastro",
            catastro,
            "--columnas-puntos",
            ",".join(columnas_puntos),
            "--columnas-catastro",
            ",".join(columnas_catastro),
            "--salida",
            carpeta,
            "--formato",
            formato,
        ]
        capa = (self._esquema.get("capa") or "").strip()
        if capa and self._puntos_consulta == puntos and self._catastro_consulta == catastro:
            argumentos += ["--capa", capa]

        self.visor.clear()
        self._resto_linea = ""
        self._resultado = {}
        self.barra.setValue(0)
        self.barra.setVisible(True)
        self.etiqueta_avance.setText("Iniciando…")
        self.boton_generar.setEnabled(False)
        self.boton_detener.setEnabled(True)
        self.ejecucion = self.gestor.lanzar(reg.obtener("cruce_catastro"), argumentos)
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
            elif linea.startswith("@@resultado "):
                self._resultado = json.loads(linea[len("@@resultado ") :])
            elif linea:
                self.visor.appendPlainText(linea)

    def _al_terminar(self, ejecucion: Ejecucion) -> None:
        if self._resto_linea:
            self._al_recibir("\n")
        self.boton_generar.setEnabled(True)
        self.boton_detener.setEnabled(False)
        resultado = getattr(self, "_resultado", {})
        if ejecucion.estado == ESTADO_OK:
            self.barra.setValue(100)
            filas = resultado.get("filas")
            archivos = resultado.get("archivos") or []
            aviso = resultado.get("aviso") or ""
            self.etiqueta_avance.setText(
                f"Terminado en {ejecucion.duracion_texto()}."
                + (f" {filas} filas." if filas is not None else "")
            )
            detalle = "\n".join(archivos) if archivos else self.selector_salida.ruta()
            texto = f"{aviso}\n\n{detalle}".strip()
            if "omitieron" in aviso or "Excel no cabe" in aviso:
                QMessageBox.warning(self, "Cruce catastral", texto)
            else:
                QMessageBox.information(self, "Cruce catastral listo", texto)
        else:
            self.etiqueta_avance.setText(f"{ejecucion.estado}. Revise el registro de abajo.")
            QMessageBox.warning(
                self,
                "El cruce no terminó",
                "El resumen está en el registro de esta pestaña.\n\n"
                f"Log completo:\n{ejecucion.ruta_log}",
            )
        self._resultado = {}

    def _detener(self) -> None:
        if self.ejecucion is None or not self.ejecucion.en_curso():
            return
        respuesta = QMessageBox.question(
            self,
            "Detener",
            "¿Detener el cruce? El archivo en curso puede quedar a medias.",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if respuesta == QMessageBox.Yes:
            self.ejecucion.detener()
