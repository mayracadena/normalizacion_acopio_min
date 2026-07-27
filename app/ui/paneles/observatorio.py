"""Pestaña Observatorio: CHIRPS (descarga y precipitación) y herramientas geo."""

from __future__ import annotations

from PySide6.QtWidgets import QScrollArea, QVBoxLayout, QWidget

from app.core import procesos as reg
from app.core.ejecucion import GestorEjecuciones
from app.ui import lanzador
from app.ui.widgets import TarjetaProceso, titulo_seccion


class PanelObservatorio(QWidget):
    """Sección institucional del Observatorio (precipitación y rasters)."""

    def __init__(self, gestor: GestorEjecuciones, parent=None):
        super().__init__(parent)
        self.gestor = gestor
        self.setObjectName("panelContenido")

        capa_raiz = QVBoxLayout(self)
        capa_raiz.setContentsMargins(28, 24, 28, 24)
        capa_raiz.setSpacing(16)
        capa_raiz.addWidget(
            titulo_seccion(
                "Observatorio",
                "Herramientas de clima y territorio: descarga de rasters CHIRPS "
                "y extracción de precipitación mensual o acumulada sobre "
                "municipios, departamentos, predios (puntos) o Excel. "
                "Modo híbrido: punto si hay coords; si no, media municipal.",
            )
        )

        area = QScrollArea()
        area.setWidgetResizable(True)
        contenido = QWidget()
        contenido.setObjectName("panelContenido")
        capa = QVBoxLayout(contenido)
        capa.setContentsMargins(0, 0, 8, 0)
        capa.setSpacing(12)

        for proceso in reg.por_categoria(reg.CAT_OBSERVATORIO):
            tarjeta = TarjetaProceso(proceso, texto_boton="Abrir…")
            tarjeta.solicitada.connect(self._abrir)
            capa.addWidget(tarjeta)

        capa.addStretch(1)
        area.setWidget(contenido)
        capa_raiz.addWidget(area, 1)

    def _abrir(self, proceso) -> None:
        lanzador.lanzar_proceso(self, self.gestor, proceso)
