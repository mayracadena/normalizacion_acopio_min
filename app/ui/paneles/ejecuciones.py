"""Panel de estado de ejecuciones: tabla en vivo, visor de logs e historial."""

from __future__ import annotations

import os

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app.core import entorno, historial
from app.core.ejecucion import ESTADO_EJECUTANDO, Ejecucion, GestorEjecuciones
from app.ui import tema
from app.ui.widgets import titulo_seccion

_COLUMNAS = ["Proceso", "Estado", "Inicio", "Duración", "Resultado"]
_LIMITE_VISOR = 400_000  # caracteres máximos en el visor para no degradar la UI


class PanelEjecuciones(QWidget):
    def __init__(self, gestor: GestorEjecuciones, parent=None):
        super().__init__(parent)
        self.gestor = gestor
        self.setObjectName("panelContenido")
        self._filas: list[Ejecucion] = []
        self._seleccionada: Ejecucion | None = None

        capa = QVBoxLayout(self)
        capa.setContentsMargins(28, 24, 28, 24)
        capa.setSpacing(12)
        capa.addWidget(
            titulo_seccion(
                "Ejecuciones y logs",
                "Estado de los procesos de esta sesión, log en tiempo real e historial.",
            )
        )

        divisor = QSplitter(Qt.Vertical)

        # ----- Tabla de ejecuciones -----
        self.tabla = QTableWidget(0, len(_COLUMNAS))
        self.tabla.setHorizontalHeaderLabels(_COLUMNAS)
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setSelectionMode(QTableWidget.SingleSelection)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        encabezado = self.tabla.horizontalHeader()
        encabezado.setSectionResizeMode(0, QHeaderView.Stretch)
        for i in range(1, len(_COLUMNAS)):
            encabezado.setSectionResizeMode(i, QHeaderView.ResizeToContents)
        self.tabla.itemSelectionChanged.connect(self._cambio_seleccion)
        divisor.addWidget(self.tabla)

        # ----- Visor de log -----
        contenedor_log = QWidget()
        capa_log = QVBoxLayout(contenedor_log)
        capa_log.setContentsMargins(0, 8, 0, 0)
        capa_log.setSpacing(6)
        self.etiqueta_log = QLabel("Seleccione una ejecución para ver su log.")
        self.etiqueta_log.setProperty("class", "descripcionSeccion")
        capa_log.addWidget(self.etiqueta_log)
        self.visor = QPlainTextEdit()
        self.visor.setObjectName("visorLog")
        self.visor.setReadOnly(True)
        capa_log.addWidget(self.visor, 1)
        divisor.addWidget(contenedor_log)
        divisor.setSizes([260, 420])
        capa.addWidget(divisor, 1)

        # ----- Botonera -----
        botones = QHBoxLayout()
        self.boton_detener = QPushButton("Detener proceso")
        self.boton_detener.setProperty("class", "peligro")
        self.boton_detener.setEnabled(False)
        self.boton_detener.clicked.connect(self._detener)
        botones.addWidget(self.boton_detener)
        botones.addStretch(1)

        boton_historial = QPushButton("Ver historial completo")
        boton_historial.setProperty("class", "secundario")
        boton_historial.clicked.connect(self._ver_historial)
        botones.addWidget(boton_historial)

        boton_carpeta = QPushButton("Abrir carpeta de logs")
        boton_carpeta.setProperty("class", "secundario")
        boton_carpeta.clicked.connect(self._abrir_carpeta_logs)
        botones.addWidget(boton_carpeta)
        capa.addLayout(botones)

        # Señales del gestor y refresco de duraciones
        gestor.nueva_ejecucion.connect(self._agregar_fila)
        self._temporizador = QTimer(self)
        self._temporizador.setInterval(1000)
        self._temporizador.timeout.connect(self._refrescar_duraciones)
        self._temporizador.start()

    # ------------------------------------------------------------------
    def _agregar_fila(self, ejecucion: Ejecucion) -> None:
        fila = self.tabla.rowCount()
        self.tabla.insertRow(fila)
        self._filas.append(ejecucion)
        self.tabla.setItem(fila, 0, QTableWidgetItem(ejecucion.proceso.titulo))
        self.tabla.setItem(fila, 1, QTableWidgetItem(ejecucion.estado))
        self.tabla.setItem(
            fila, 2, QTableWidgetItem(ejecucion.inicio.strftime("%H:%M:%S"))
        )
        self.tabla.setItem(fila, 3, QTableWidgetItem(ejecucion.duracion_texto()))
        self.tabla.setItem(fila, 4, QTableWidgetItem("—"))
        self._pintar_estado(fila, ejecucion)

        ejecucion.finalizada.connect(self._actualizar_fila)
        ejecucion.salida_recibida.connect(
            lambda texto, e=ejecucion: self._log_entrante(e, texto)
        )
        self.tabla.selectRow(fila)

    def _indice(self, ejecucion: Ejecucion) -> int:
        try:
            return self._filas.index(ejecucion)
        except ValueError:
            return -1

    def _actualizar_fila(self, ejecucion: Ejecucion) -> None:
        fila = self._indice(ejecucion)
        if fila < 0:
            return
        self.tabla.item(fila, 1).setText(ejecucion.estado)
        self.tabla.item(fila, 3).setText(ejecucion.duracion_texto())
        resultado = (
            "Correcto"
            if ejecucion.codigo_salida == 0
            else f"Código {ejecucion.codigo_salida}"
        )
        self.tabla.item(fila, 4).setText(resultado)
        self._pintar_estado(fila, ejecucion)
        if ejecucion is self._seleccionada:
            self.boton_detener.setEnabled(ejecucion.en_curso())

    def _pintar_estado(self, fila: int, ejecucion: Ejecucion) -> None:
        item = self.tabla.item(fila, 1)
        item.setForeground(QColor(tema.color_estado(ejecucion.estado)))

    def _refrescar_duraciones(self) -> None:
        for fila, ejecucion in enumerate(self._filas):
            if ejecucion.en_curso():
                self.tabla.item(fila, 3).setText(ejecucion.duracion_texto())

    # ------------------------------------------------------------------
    def _cambio_seleccion(self) -> None:
        filas = self.tabla.selectionModel().selectedRows()
        if not filas:
            self._seleccionada = None
            self.boton_detener.setEnabled(False)
            return
        ejecucion = self._filas[filas[0].row()]
        self._seleccionada = ejecucion
        self.etiqueta_log.setText(
            f"Log de «{ejecucion.proceso.titulo}» — archivo: {ejecucion.ruta_log.name}"
        )
        self.visor.setPlainText(ejecucion.texto_log[-_LIMITE_VISOR:])
        self.visor.verticalScrollBar().setValue(
            self.visor.verticalScrollBar().maximum()
        )
        self.boton_detener.setEnabled(ejecucion.en_curso())

    def _log_entrante(self, ejecucion: Ejecucion, texto: str) -> None:
        if ejecucion is self._seleccionada:
            barra = self.visor.verticalScrollBar()
            al_final = barra.value() >= barra.maximum() - 4
            self.visor.moveCursor(self.visor.textCursor().MoveOperation.End)
            self.visor.insertPlainText(texto)
            if al_final:
                barra.setValue(barra.maximum())

    def _detener(self) -> None:
        if not self._seleccionada or not self._seleccionada.en_curso():
            return
        respuesta = QMessageBox.question(
            self,
            "Detener proceso",
            f"¿Desea detener «{self._seleccionada.proceso.titulo}»?\n\n"
            "El proceso se interrumpirá inmediatamente.",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if respuesta == QMessageBox.Yes:
            self._seleccionada.detener()

    def _abrir_carpeta_logs(self) -> None:
        os.startfile(str(entorno.dir_logs()))  # noqa: S606 - acción solicitada por el usuario

    # ------------------------------------------------------------------
    def _ver_historial(self) -> None:
        dialogo = QDialog(self)
        dialogo.setWindowTitle("Historial de ejecuciones")
        dialogo.resize(860, 480)
        capa = QVBoxLayout(dialogo)

        registros = historial.leer_ultimos(200)
        tabla = QTableWidget(len(registros), 6)
        tabla.setHorizontalHeaderLabels(
            ["Proceso", "Estado", "Inicio", "Fin", "Duración", "Log"]
        )
        tabla.verticalHeader().setVisible(False)
        tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        tabla.setSelectionBehavior(QTableWidget.SelectRows)
        for fila, registro in enumerate(registros):
            tabla.setItem(fila, 0, QTableWidgetItem(registro.get("titulo", "")))
            item_estado = QTableWidgetItem(registro.get("estado", ""))
            item_estado.setForeground(
                QColor(tema.color_estado(registro.get("estado", "")))
            )
            tabla.setItem(fila, 1, item_estado)
            tabla.setItem(
                fila, 2, QTableWidgetItem(registro.get("inicio", "").replace("T", " "))
            )
            tabla.setItem(
                fila, 3, QTableWidgetItem(registro.get("fin", "").replace("T", " "))
            )
            tabla.setItem(fila, 4, QTableWidgetItem(registro.get("duracion", "")))
            tabla.setItem(fila, 5, QTableWidgetItem(registro.get("log", "")))
        tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        capa.addWidget(tabla, 1)

        fila_botones = QHBoxLayout()
        fila_botones.addStretch(1)
        boton_abrir = QPushButton("Abrir log seleccionado")
        boton_abrir.setProperty("class", "secundario")

        def abrir_log():
            filas = tabla.selectionModel().selectedRows()
            if filas:
                ruta = registros[filas[0].row()].get("log", "")
                if ruta and os.path.exists(ruta):
                    os.startfile(ruta)  # noqa: S606
                else:
                    QMessageBox.warning(
                        dialogo, "Log no disponible", "El archivo de log ya no existe."
                    )

        boton_abrir.clicked.connect(abrir_log)
        fila_botones.addWidget(boton_abrir)
        boton_cerrar = QPushButton("Cerrar")
        boton_cerrar.clicked.connect(dialogo.accept)
        fila_botones.addWidget(boton_cerrar)
        capa.addLayout(fila_botones)

        dialogo.exec()
