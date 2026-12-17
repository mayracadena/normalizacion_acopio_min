"""Pestaña Georreferenciación: padrón del censo de vacunación por CODIGO_SIT.

La ventana solo arma las opciones. El parquet (varios millones de filas) lo
lee ``georreferenciacion_censo.py`` en un proceso hijo.
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path

from PySide6.QtCore import QProcess, QProcessEnvironment, Qt, QTimer
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFrame,
    QGridLayout,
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


def _parquet_defecto() -> str:
    raiz = str(entorno.dir_scripts())
    if raiz not in sys.path:
        sys.path.insert(0, raiz)
    from georreferenciacion_censo import PARQUET_DEFECTO

    return PARQUET_DEFECTO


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


class PanelGeorreferenciacion(QWidget):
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
        self._items: dict[str, QTreeWidgetItem] = {}
        self._pares: list[dict[str, str]] = []

        capa_raiz = QVBoxLayout(self)
        capa_raiz.setContentsMargins(28, 24, 28, 24)
        capa_raiz.setSpacing(16)
        capa_raiz.addWidget(
            titulo_seccion(
                "Georreferenciación",
                "Una fila por predio (CODIGO_SIT). La coordenada es la más reciente "
                "que cae dentro de Colombia; si queda por fuera, se busca una "
                "anterior y, si no hay, se corrige el signo de la longitud cuando "
                "el punto cae en el departamento o municipio del DANE. El nombre del ganadero es el de la "
                "vacunación más reciente. Los bovinos, bufalinos y demás se "
                "suman entre todos los ganaderos del predio en el ciclo elegido. "
                "Solo se exportan predios presentes en al menos un ciclo marcado; "
                "con varios ciclos, los conteos de un ciclo ausente quedan en cero.",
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
        capa.addWidget(self._construir_fuente())
        capa.addWidget(self._construir_ciclos())
        capa.addWidget(self._construir_filtro())
        capa.addWidget(self._construir_columnas())
        capa.addWidget(self._construir_salida())
        capa.addStretch(1)
        area.setWidget(contenido)
        capa_raiz.addWidget(area, 1)

        self._temporizador = QTimer(self)
        self._temporizador.setSingleShot(True)
        self._temporizador.setInterval(700)
        self._temporizador.timeout.connect(self._fuente_cambiada)
        self.selector_parquet.campo.textChanged.connect(lambda _t: self._temporizador.start())

    def showEvent(self, evento) -> None:  # noqa: N802 (API Qt)
        super().showEvent(evento)
        if self._primera_vez:
            self._primera_vez = False
            self._consultar_esquema()

    # ------------------------------------------------------------------
    def _construir_fuente(self) -> QWidget:
        marco, capa = _tarjeta(
            "1 · Parquet del censo",
            "Consolidado de vacunación. El ciclo de negocio es la columna "
            "«ciclo» (C1-2025, C2-2025). La columna numérica CICLO no se usa "
            "para ordenar.",
        )
        self.selector_parquet = SelectorArchivo(
            "georreferenciacion_parquet",
            "Parquet (*.parquet)",
            "Consolidado del censo…",
        )
        guardada = ajustes.obtener("georreferenciacion:parquet", "") or ""
        self.selector_parquet.fijar(guardada or _parquet_defecto())
        capa.addWidget(self.selector_parquet)
        self.etiqueta_fuente = QLabel("Al abrir la pestaña se leen los ciclos y las columnas.")
        self.etiqueta_fuente.setProperty("class", "descripcionTarjeta")
        self.etiqueta_fuente.setWordWrap(True)
        capa.addWidget(self.etiqueta_fuente)
        return marco

    def _construir_ciclos(self) -> QWidget:
        marco, capa = _tarjeta(
            "2 · Ciclos",
            "Solo entran predios presentes en los ciclos marcados. Puede marcar "
            "uno o varios. Con uno solo, los animales salen sin "
            "sufijo. Con varios, cada conteo se repite con el sufijo del ciclo "
            "(TOTAL_BOVINOS__C1-2025) y la coordenada sigue siendo una sola.",
        )
        self.rejilla_ciclos = QWidget()
        self.capa_ciclos = QGridLayout(self.rejilla_ciclos)
        self.capa_ciclos.setContentsMargins(0, 0, 0, 0)
        self.capa_ciclos.setHorizontalSpacing(16)
        self.capa_ciclos.setVerticalSpacing(4)
        capa.addWidget(self.rejilla_ciclos)
        self.casillas_ciclo: dict[str, QCheckBox] = {}

        fila = QHBoxLayout()
        boton_todos = _boton("Marcar todos", secundario=True)
        boton_todos.clicked.connect(lambda: self._marcar_ciclos(True))
        boton_ninguno = _boton("Desmarcar todos", secundario=True)
        boton_ninguno.clicked.connect(lambda: self._marcar_ciclos(False))
        fila.addWidget(boton_todos)
        fila.addWidget(boton_ninguno)
        fila.addStretch(1)
        capa.addLayout(fila)
        return marco

    def _construir_filtro(self) -> QWidget:
        marco, capa = _tarjeta(
            "3 · Lugar de la ficha vigente",
            "Opcional. Se aplica al departamento y al municipio del último "
            "ganadero, no al de un ciclo viejo. Vacío exporta todo el país. "
            "Puede escribir varios valores separados por coma.",
        )
        fila = QHBoxLayout()
        columna_depto = QVBoxLayout()
        rotulo_depto = QLabel("Departamento")
        rotulo_depto.setProperty("class", "descripcionTarjeta")
        columna_depto.addWidget(rotulo_depto)
        self.combo_depto = QComboBox()
        self.combo_depto.setEditable(True)
        self.combo_depto.setInsertPolicy(QComboBox.NoInsert)
        self.combo_depto.currentTextChanged.connect(self._al_cambiar_departamento)
        columna_depto.addWidget(self.combo_depto)
        fila.addLayout(columna_depto, 1)

        columna_muni = QVBoxLayout()
        rotulo_muni = QLabel("Municipio")
        rotulo_muni.setProperty("class", "descripcionTarjeta")
        columna_muni.addWidget(rotulo_muni)
        self.combo_muni = QComboBox()
        self.combo_muni.setEditable(True)
        self.combo_muni.setInsertPolicy(QComboBox.NoInsert)
        columna_muni.addWidget(self.combo_muni)
        fila.addLayout(columna_muni, 1)
        capa.addLayout(fila)
        return marco

    def _construir_columnas(self) -> QWidget:
        marco, capa = _tarjeta(
            "4 · Columnas",
            "La lista sale del parquet. N_RUV y CICLO_GEOREFERENCIA se calculan. "
            "CODIGO_SIT siempre va en el archivo. «Por defecto» deja la ficha, "
            "la trayectoria y los totales. «Solo totales» quita la trayectoria "
            "y los desgloses por edad.",
        )
        self.buscador = QLineEdit()
        self.buscador.setPlaceholderText("Buscar columna…")
        self.buscador.textChanged.connect(self._filtrar_columnas)
        capa.addWidget(self.buscador)

        self.arbol = QTreeWidget()
        self.arbol.setHeaderHidden(True)
        self.arbol.setMinimumHeight(280)
        self.arbol.setMaximumHeight(360)
        self.arbol.itemChanged.connect(lambda *_a: self._contar_columnas())
        capa.addWidget(self.arbol)

        fila = QHBoxLayout()
        for texto, modo in (
            ("Por defecto", "defecto"),
            ("Solo totales", "totales"),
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

    def _construir_salida(self) -> QWidget:
        marco, capa = _tarjeta(
            "5 · Salida",
            "El nombre queda georreferenciacion_censo_{ciclos}_{fecha}. "
            "Shapefile, GeoJSON, KML y geopaquete son puntos en WGS84 "
            "(EPSG:4326) para abrir en QGIS o Google Earth. Entran solo los "
            "predios que quedan dentro de Colombia, con el MGN 2024 del DANE "
            "que está en config/shapefile. Si el resultado no cabe en Excel, "
            "se escriben CSV y Parquet.",
        )
        fila_formato = QHBoxLayout()
        rotulo = QLabel("Formato")
        rotulo.setProperty("class", "descripcionTarjeta")
        fila_formato.addWidget(rotulo)
        self.combo_formato = QComboBox()
        self.combo_formato.addItem("Excel (.xlsx)", "xlsx")
        self.combo_formato.addItem("CSV (UTF-8, punto y coma)", "csv")
        self.combo_formato.addItem("Parquet", "parquet")
        self.combo_formato.addItem("Shapefile (.shp)", "shp")
        self.combo_formato.addItem("GeoJSON (.geojson)", "geojson")
        self.combo_formato.addItem("KML (.kml)", "kml")
        self.combo_formato.addItem("Geopaquete (.gpkg)", "gpkg")
        formato = ajustes.obtener("georreferenciacion:formato", "xlsx")
        indice = self.combo_formato.findData(formato)
        self.combo_formato.setCurrentIndex(indice if indice >= 0 else 0)
        self.combo_formato.currentIndexChanged.connect(lambda _i: self._actualizar_nombre())
        fila_formato.addWidget(self.combo_formato)
        fila_formato.addStretch(1)
        capa.addLayout(fila_formato)

        capa.addWidget(QLabel("Carpeta de salida"))
        self.selector_salida = SelectorCarpeta(
            "georreferenciacion_salida",
            "Carpeta donde se guarda el padrón…",
        )
        self.selector_salida.fijar(ajustes.obtener("georreferenciacion:salida", "") or "")
        self.selector_salida.campo.textChanged.connect(lambda _t: self._actualizar_nombre())
        capa.addWidget(self.selector_salida)

        self.etiqueta_nombre = QLabel("")
        self.etiqueta_nombre.setProperty("class", "notaTarjeta")
        self.etiqueta_nombre.setWordWrap(True)
        capa.addWidget(self.etiqueta_nombre)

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
        self.visor.setPlaceholderText("Aquí aparece el avance de la exportación.")
        capa.addWidget(self.visor)
        return marco

    # ------------------------------------------------------------------
    def _parquet(self) -> str:
        return self.selector_parquet.ruta()

    def _fuente_cambiada(self) -> None:
        ruta = self._parquet()
        if ruta:
            ajustes.guardar("georreferenciacion:parquet", ruta)
        if not self._primera_vez:
            self._consultar_esquema()

    def _consultar_esquema(self) -> None:
        ruta = self._parquet()
        if not ruta or not Path(ruta).is_file():
            self.etiqueta_fuente.setText("Indique un parquet que exista para cargar los ciclos.")
            return
        if self._proc_esquema is not None:
            return
        programa, args = entorno.comando_subproceso(
            ["--run", "georreferenciacion_censo", "--esquema", "--parquet", ruta]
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
        self.etiqueta_fuente.setText("Leyendo ciclos y columnas del parquet…")
        self.boton_generar.setEnabled(False)
        proceso.start(programa, args)

    def _esquema_listo(self, proceso: QProcess) -> None:
        texto = proceso.readAllStandardOutput().data().decode("utf-8", errors="replace")
        proceso.deleteLater()
        self._proc_esquema = None
        self.boton_generar.setEnabled(self.ejecucion is None or not self.ejecucion.en_curso())
        linea = next((linea for linea in texto.splitlines() if linea.startswith("@@esquema ")), None)
        if linea is None:
            self.etiqueta_fuente.setText("No se pudo leer el parquet.\n" + texto[-800:])
            return
        self._esquema = json.loads(linea[len("@@esquema "):])
        filas = self._esquema.get("filas", 0)
        ciclos = self._esquema.get("ciclos", [])
        self.etiqueta_fuente.setText(
            f"{filas:,} filas en el parquet · {len(ciclos)} ciclos.".replace(",", ".")
        )
        self._pintar_ciclos(ciclos)
        self._pintar_lugares()
        self._pintar_columnas(self._esquema.get("columnas", []), self._esquema.get("grupos", []))
        self._actualizar_nombre()

    def _pintar_ciclos(self, ciclos: list[str]) -> None:
        while self.capa_ciclos.count():
            elemento = self.capa_ciclos.takeAt(0)
            if elemento.widget() is not None:
                elemento.widget().deleteLater()
        self.casillas_ciclo = {}
        guardados = ajustes.obtener("georreferenciacion:ciclos", None)
        if not isinstance(guardados, list):
            guardados = [ciclos[-1]] if ciclos else []
        for indice, ciclo in enumerate(ciclos):
            casilla = QCheckBox(ciclo)
            casilla.setChecked(ciclo in guardados)
            casilla.stateChanged.connect(lambda _e: self._actualizar_nombre())
            self.casillas_ciclo[ciclo] = casilla
            self.capa_ciclos.addWidget(casilla, indice // 5, indice % 5)
        if ciclos and not any(casilla.isChecked() for casilla in self.casillas_ciclo.values()):
            self.casillas_ciclo[ciclos[-1]].setChecked(True)

    def _marcar_ciclos(self, marcados: bool) -> None:
        for casilla in self.casillas_ciclo.values():
            casilla.setChecked(marcados)
        self._actualizar_nombre()

    def _pintar_lugares(self) -> None:
        self._pares = list(self._esquema.get("municipios", []))
        departamentos = [""] + list(self._esquema.get("departamentos", []))
        self._rellenar_combo(self.combo_depto, departamentos, ajustes.obtener("georreferenciacion:departamento", "") or "")
        self._al_cambiar_departamento(self.combo_depto.currentText())
        municipio = ajustes.obtener("georreferenciacion:municipio", "") or ""
        if municipio:
            self.combo_muni.setCurrentText(municipio)

    def _rellenar_combo(self, combo: QComboBox, valores: list[str], texto: str) -> None:
        combo.blockSignals(True)
        combo.clear()
        for valor in valores:
            combo.addItem(valor)
        combo.setCurrentText(texto)
        combo.blockSignals(False)

    def _al_cambiar_departamento(self, texto: str) -> None:
        from georreferenciacion_censo import normalizar_texto

        buscado = normalizar_texto(texto)
        municipios = {""}
        for par in self._pares:
            if not buscado or normalizar_texto(par.get("departamento", "")) == buscado:
                municipio = (par.get("municipio") or "").strip()
                if municipio:
                    municipios.add(municipio)
        actual = self.combo_muni.currentText() if hasattr(self, "combo_muni") else ""
        self._rellenar_combo(self.combo_muni, sorted(municipios, key=normalizar_texto), actual)

    def _pintar_columnas(self, columnas: list[dict], grupos: list[str]) -> None:
        guardadas = ajustes.obtener("georreferenciacion:columnas", None)
        self.arbol.blockSignals(True)
        self.arbol.clear()
        self._items = {}
        por_grupo: dict[str, list[dict]] = {grupo: [] for grupo in grupos}
        for columna in columnas:
            por_grupo.setdefault(columna["grupo"], []).append(columna)
        negrita = QFont()
        negrita.setBold(True)
        for grupo in por_grupo:
            if not por_grupo[grupo]:
                continue
            padre = QTreeWidgetItem([grupo])
            padre.setFlags(padre.flags() & ~Qt.ItemIsUserCheckable)
            padre.setFont(0, negrita)
            self.arbol.addTopLevelItem(padre)
            for columna in por_grupo[grupo]:
                hijo = QTreeWidgetItem([columna["nombre"]])
                hijo.setFlags(hijo.flags() | Qt.ItemIsUserCheckable)
                hijo.setData(0, Qt.UserRole, columna["nombre"])
                hijo.setData(0, Qt.UserRole + 1, bool(columna.get("defecto")))
                hijo.setData(0, Qt.UserRole + 2, bool(columna.get("totales")))
                if isinstance(guardadas, list):
                    marcado = columna["nombre"] in guardadas
                else:
                    marcado = bool(columna.get("defecto"))
                hijo.setCheckState(0, Qt.Checked if marcado else Qt.Unchecked)
                padre.addChild(hijo)
                self._items[columna["nombre"]] = hijo
            padre.setExpanded(True)
        self.arbol.blockSignals(False)
        self._contar_columnas()

    def _aplicar_modo(self, modo: str) -> None:
        self.arbol.blockSignals(True)
        for nombre, item in self._items.items():
            if modo == "defecto":
                marcado = bool(item.data(0, Qt.UserRole + 1))
            elif modo == "totales":
                marcado = bool(item.data(0, Qt.UserRole + 2))
            elif modo == "todas":
                marcado = True
            else:
                marcado = nombre == "CODIGO_SIT"
            item.setCheckState(0, Qt.Checked if marcado else Qt.Unchecked)
        self.arbol.blockSignals(False)
        self._contar_columnas()

    def _filtrar_columnas(self, texto: str) -> None:
        consulta = texto.casefold().strip()
        for indice in range(self.arbol.topLevelItemCount()):
            grupo = self.arbol.topLevelItem(indice)
            visible = False
            for hijo_indice in range(grupo.childCount()):
                hijo = grupo.child(hijo_indice)
                muestra = consulta in hijo.text(0).casefold()
                hijo.setHidden(not muestra)
                visible = visible or muestra
            grupo.setHidden(not visible)
            if consulta and visible:
                grupo.setExpanded(True)

    def _contar_columnas(self) -> None:
        marcadas = sum(1 for item in self._items.values() if item.checkState(0) == Qt.Checked)
        self.etiqueta_columnas.setText(f"{marcadas} columnas marcadas")

    def _columnas_marcadas(self) -> list[str]:
        return [nombre for nombre, item in self._items.items() if item.checkState(0) == Qt.Checked]

    def _ciclos_marcados(self) -> list[str]:
        return [ciclo for ciclo, casilla in self.casillas_ciclo.items() if casilla.isChecked()]

    def _actualizar_nombre(self) -> None:
        ciclos = self._ciclos_marcados()
        etiqueta = "_".join(ciclos) if ciclos else "ciclo"
        formato = self.combo_formato.currentData() or "xlsx"
        self.etiqueta_nombre.setText(
            f"Nombre sugerido: georreferenciacion_censo_{etiqueta}_fecha.{formato}"
        )

    # ------------------------------------------------------------------
    def _generar(self) -> None:
        if self.ejecucion is not None and self.ejecucion.en_curso():
            return
        ruta = self._parquet()
        if not ruta or not Path(ruta).is_file():
            QMessageBox.warning(self, "Parquet", "Elija un archivo parquet que exista.")
            return
        ciclos = self._ciclos_marcados()
        if not ciclos:
            QMessageBox.warning(self, "Ciclos", "Marque al menos un ciclo.")
            return
        columnas = self._columnas_marcadas()
        if "CODIGO_SIT" not in columnas:
            columnas.insert(0, "CODIGO_SIT")
        carpeta = self.selector_salida.ruta()
        if not carpeta:
            carpeta = str(Path(ruta).parent)
            self.selector_salida.fijar(carpeta)
        Path(carpeta).mkdir(parents=True, exist_ok=True)
        formato = self.combo_formato.currentData() or "xlsx"
        departamento = self.combo_depto.currentText().strip()
        municipio = self.combo_muni.currentText().strip()

        ajustes.guardar("georreferenciacion:parquet", ruta)
        ajustes.guardar("georreferenciacion:salida", carpeta)
        ajustes.guardar("georreferenciacion:formato", formato)
        ajustes.guardar("georreferenciacion:ciclos", ciclos)
        ajustes.guardar("georreferenciacion:columnas", columnas)
        ajustes.guardar("georreferenciacion:departamento", departamento)
        ajustes.guardar("georreferenciacion:municipio", municipio)

        argumentos = [
            "--parquet", ruta,
            "--ciclos", ",".join(ciclos),
            "--columnas", ",".join(columnas),
            "--salida", carpeta,
            "--formato", formato,
        ]
        if departamento:
            argumentos += ["--departamento", departamento]
        if municipio:
            argumentos += ["--municipio", municipio]

        self.visor.clear()
        self._resto_linea = ""
        self._resultado = {}
        self.barra.setValue(0)
        self.barra.setVisible(True)
        self.etiqueta_avance.setText("Iniciando…")
        self.boton_generar.setEnabled(False)
        self.boton_detener.setEnabled(True)
        self.ejecucion = self.gestor.lanzar(reg.obtener("georreferenciacion_censo"), argumentos)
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
                self._resultado = json.loads(linea[len("@@resultado "):])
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
                + (f" {filas} predios." if filas is not None else "")
            )
            detalle = "\n".join(archivos) if archivos else self.selector_salida.ruta()
            if aviso:
                QMessageBox.warning(self, "Georreferenciación", f"{aviso}\n\n{detalle}")
            else:
                QMessageBox.information(
                    self,
                    "Georreferenciación lista",
                    f"Quedaron {filas if filas is not None else ''} predios en:\n{detalle}",
                )
        else:
            self.etiqueta_avance.setText(f"{ejecucion.estado}. Revise el registro de abajo.")
            QMessageBox.warning(
                self,
                "La exportación no terminó",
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
            "¿Detener la exportación? El archivo en curso puede quedar a medias.",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if respuesta == QMessageBox.Yes:
            self.ejecucion.detener()
