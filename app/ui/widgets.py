"""Componentes visuales reutilizables."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from app.core import ajustes
from app.core.procesos import Proceso
from app.ui import tema


class FranjaTricolor(QFrame):
    """Franja amarillo-azul-rojo de identidad nacional."""

    def __init__(self, alto: int = 4, parent=None):
        super().__init__(parent)
        self.setFixedHeight(alto)
        capa = QHBoxLayout(self)
        capa.setContentsMargins(0, 0, 0, 0)
        capa.setSpacing(0)
        for color, peso in (
            (tema.BANDERA_AMARILLO, 2),
            (tema.BANDERA_AZUL, 1),
            (tema.BANDERA_ROJO, 1),
        ):
            bloque = QFrame()
            bloque.setStyleSheet(f"background: {color};")
            capa.addWidget(bloque, peso)


class TarjetaProceso(QFrame):
    """Tarjeta con título, descripción y botón de ejecución de un proceso."""

    solicitada = Signal(object)  # Proceso

    def __init__(self, proceso: Proceso, texto_boton: str = "Ejecutar", parent=None):
        super().__init__(parent)
        self.proceso = proceso
        self.setProperty("class", "tarjeta")
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

        capa = QVBoxLayout(self)
        capa.setContentsMargins(16, 14, 16, 14)
        capa.setSpacing(6)

        fila_titulo = QHBoxLayout()
        titulo = QLabel(proceso.titulo)
        titulo.setProperty("class", "tituloTarjeta")
        titulo.setWordWrap(True)
        fila_titulo.addWidget(titulo, 1)
        if proceso.escribe_bd:
            insignia = QLabel("Escribe en base de datos")
            insignia.setProperty("class", "insigniaBD")
            fila_titulo.addWidget(insignia, 0, Qt.AlignTop)
        elif proceso.tipo == "ventana":
            insignia = QLabel("Abre su propia ventana")
            insignia.setProperty("class", "insigniaVentana")
            fila_titulo.addWidget(insignia, 0, Qt.AlignTop)
        capa.addLayout(fila_titulo)

        descripcion = QLabel(proceso.descripcion)
        descripcion.setProperty("class", "descripcionTarjeta")
        descripcion.setWordWrap(True)
        capa.addWidget(descripcion)

        if proceso.entrada:
            entrada = QLabel(f"Necesita: {proceso.entrada}")
            entrada.setProperty("class", "descripcionTarjeta")
            entrada.setWordWrap(True)
            capa.addWidget(entrada)
        if proceso.notas:
            nota = QLabel(proceso.notas)
            nota.setProperty("class", "notaTarjeta")
            nota.setWordWrap(True)
            capa.addWidget(nota)

        fila_boton = QHBoxLayout()
        fila_boton.addStretch(1)
        boton = QPushButton(texto_boton)
        boton.setCursor(Qt.PointingHandCursor)
        boton.clicked.connect(lambda: self.solicitada.emit(self.proceso))
        fila_boton.addWidget(boton)
        capa.addLayout(fila_boton)


class SelectorArchivo(QWidget):
    """Campo de ruta + botón Examinar. Recuerda la última carpeta usada."""

    def __init__(
        self,
        clave: str,
        filtro: str = "Archivos de Excel (*.xlsx *.xlsm *.xls)",
        marcador: str = "Seleccione un archivo…",
        parent=None,
    ):
        super().__init__(parent)
        self.clave = clave
        self.filtro = filtro
        capa = QHBoxLayout(self)
        capa.setContentsMargins(0, 0, 0, 0)
        capa.setSpacing(8)
        self.campo = QLineEdit()
        self.campo.setPlaceholderText(marcador)
        capa.addWidget(self.campo, 1)
        boton = QPushButton("Examinar…")
        boton.setProperty("class", "secundario")
        boton.setCursor(Qt.PointingHandCursor)
        boton.clicked.connect(self._examinar)
        capa.addWidget(boton)

    def _examinar(self) -> None:
        inicial = ajustes.ultima_carpeta(self.clave)
        ruta, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar archivo", inicial, self.filtro
        )
        if ruta:
            self.campo.setText(ruta)
            ajustes.recordar_carpeta(self.clave, str(Path(ruta).parent))

    def ruta(self) -> str:
        return self.campo.text().strip()

    def fijar(self, ruta: str) -> None:
        self.campo.setText(ruta)


class SelectorCarpeta(QWidget):
    """Campo de ruta de carpeta + botón Examinar. Recuerda la última carpeta."""

    def __init__(
        self,
        clave: str,
        marcador: str = "Seleccione una carpeta…",
        parent=None,
    ):
        super().__init__(parent)
        self.clave = clave
        capa = QHBoxLayout(self)
        capa.setContentsMargins(0, 0, 0, 0)
        capa.setSpacing(8)
        self.campo = QLineEdit()
        self.campo.setPlaceholderText(marcador)
        capa.addWidget(self.campo, 1)
        boton = QPushButton("Examinar…")
        boton.setProperty("class", "secundario")
        boton.setCursor(Qt.PointingHandCursor)
        boton.clicked.connect(self._examinar)
        capa.addWidget(boton)

    def _examinar(self) -> None:
        inicial = self.campo.text().strip() or ajustes.ultima_carpeta(self.clave)
        ruta = QFileDialog.getExistingDirectory(
            self, "Seleccionar carpeta", inicial
        )
        if ruta:
            self.campo.setText(ruta)
            ajustes.recordar_carpeta(self.clave, ruta)

    def ruta(self) -> str:
        return self.campo.text().strip()

    def fijar(self, ruta: str) -> None:
        self.campo.setText(ruta)


def titulo_seccion(texto: str, descripcion: str = "") -> QWidget:
    """Encabezado estándar de cada pestaña."""
    contenedor = QWidget()
    capa = QVBoxLayout(contenedor)
    capa.setContentsMargins(0, 0, 0, 0)
    capa.setSpacing(2)
    etiqueta = QLabel(texto)
    etiqueta.setProperty("class", "tituloSeccion")
    capa.addWidget(etiqueta)
    if descripcion:
        detalle = QLabel(descripcion)
        detalle.setProperty("class", "descripcionSeccion")
        detalle.setWordWrap(True)
        capa.addWidget(detalle)
    return contenedor
