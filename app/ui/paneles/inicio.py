"""Pestaña Inicio: bienvenida institucional, accesos rápidos y actividad reciente."""

from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

import app as paquete_app
from app.core import historial
from app.ui import tema


_PASOS = [
    ("1", "Normalice", "Estandarice los archivos de origen en la pestaña Normalización."),
    ("2", "Consolide", "Una los archivos normalizados en la pestaña Consolidación."),
    ("3", "Cruce y valide", "Verifique liquidación contra acopio en Cruces y validaciones."),
    ("4", "Cargue", "Suba la información validada en la pestaña Base de datos."),
]


class PanelInicio(QWidget):
    ir_a = Signal(str)  # nombre de pestaña destino

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("panelContenido")

        capa = QVBoxLayout(self)
        capa.setContentsMargins(28, 24, 28, 24)
        capa.setSpacing(16)

        # --- Bienvenida ------------------------------------------------
        hero = QFrame()
        hero.setProperty("class", "tarjeta")
        capa_hero = QVBoxLayout(hero)
        capa_hero.setContentsMargins(24, 20, 24, 20)
        capa_hero.setSpacing(6)
        bienvenida = QLabel(f"Bienvenido al {paquete_app.NOMBRE_APP}")
        bienvenida.setProperty("class", "tituloSeccion")
        capa_hero.addWidget(bienvenida)
        detalle = QLabel(
            "Centro único para la normalización, consolidación, validación, "
            "reportes y cargas a base de datos de la información de precios de "
            "la leche. Todos los procesos se ejecutan sin cerrar esta ventana y "
            "quedan registrados en «Ejecuciones y logs»."
        )
        detalle.setProperty("class", "descripcionSeccion")
        detalle.setWordWrap(True)
        capa_hero.addWidget(detalle)
        capa.addWidget(hero)

        # --- Flujo de trabajo sugerido ----------------------------------
        rejilla = QGridLayout()
        rejilla.setSpacing(12)
        for columna, (numero, titulo, descripcion) in enumerate(_PASOS):
            paso = QFrame()
            paso.setProperty("class", "tarjeta")
            capa_paso = QVBoxLayout(paso)
            capa_paso.setContentsMargins(16, 14, 16, 14)
            capa_paso.setSpacing(4)
            etiqueta_numero = QLabel(numero)
            etiqueta_numero.setStyleSheet(
                f"background: {tema.AZUL_PRIMARIO}; color: white; border-radius: 13px;"
                "min-width: 26px; max-width: 26px; min-height: 26px; max-height: 26px;"
                "font-weight: 700; qproperty-alignment: AlignCenter;"
            )
            capa_paso.addWidget(etiqueta_numero)
            etiqueta_titulo = QLabel(titulo)
            etiqueta_titulo.setProperty("class", "tituloTarjeta")
            capa_paso.addWidget(etiqueta_titulo)
            etiqueta_desc = QLabel(descripcion)
            etiqueta_desc.setProperty("class", "descripcionTarjeta")
            etiqueta_desc.setWordWrap(True)
            capa_paso.addWidget(etiqueta_desc)
            capa_paso.addStretch(1)
            rejilla.addWidget(paso, 0, columna)
        capa.addLayout(rejilla)

        # --- Accesos rápidos --------------------------------------------
        fila_accesos = QHBoxLayout()
        etiqueta_accesos = QLabel("Ir directamente a:")
        etiqueta_accesos.setProperty("class", "descripcionSeccion")
        fila_accesos.addWidget(etiqueta_accesos)
        for destino in (
            "Normalización",
            "Consolidación",
            "Base de datos",
            "Observatorio",
            "Georreferenciación",
            "Cruce catastral",
            "Configuraciones",
            "Ejecuciones y logs",
        ):
            boton = QPushButton(destino)
            boton.setProperty("class", "secundario")
            boton.setCursor(Qt.PointingHandCursor)
            boton.clicked.connect(lambda _=False, d=destino: self.ir_a.emit(d))
            fila_accesos.addWidget(boton)
        fila_accesos.addStretch(1)
        capa.addLayout(fila_accesos)

        # --- Actividad reciente -------------------------------------------
        etiqueta_reciente = QLabel("Actividad reciente")
        etiqueta_reciente.setProperty("class", "tituloTarjeta")
        capa.addWidget(etiqueta_reciente)

        self.tabla = QTableWidget(0, 4)
        self.tabla.setHorizontalHeaderLabels(["Proceso", "Estado", "Inicio", "Duración"])
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla.setSelectionMode(QTableWidget.NoSelection)
        self.tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        capa.addWidget(self.tabla, 1)

        self.refrescar_actividad()

    def refrescar_actividad(self) -> None:
        registros = historial.leer_ultimos(8)
        self.tabla.setRowCount(len(registros))
        for fila, registro in enumerate(registros):
            self.tabla.setItem(fila, 0, QTableWidgetItem(registro.get("titulo", "")))
            item_estado = QTableWidgetItem(registro.get("estado", ""))
            item_estado.setForeground(QColor(tema.color_estado(registro.get("estado", ""))))
            self.tabla.setItem(fila, 1, item_estado)
            self.tabla.setItem(
                fila, 2, QTableWidgetItem(registro.get("inicio", "").replace("T", " "))
            )
            self.tabla.setItem(fila, 3, QTableWidgetItem(registro.get("duracion", "")))
