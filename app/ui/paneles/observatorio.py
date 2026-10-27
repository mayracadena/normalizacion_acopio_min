"""Pestaña Observatorio: clima, rasters y herramientas geoespaciales."""

from __future__ import annotations

from PySide6.QtWidgets import QScrollArea, QVBoxLayout, QWidget

from app.core import procesos as reg
from app.core.ejecucion import GestorEjecuciones
from app.ui import lanzador
from app.ui.widgets import TarjetaProceso, titulo_seccion


class PanelObservatorio(QWidget):
    """Sección institucional del Observatorio (clima y territorio)."""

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
                "Para la actualización de cada mes use la pestaña «Clima "
                "mensual»: descarga lo nuevo y deja al día los Excel municipal, "
                "departamental y del censo bovino en un solo paso. La sequía "
                "mensual SWI040 se actualiza en esa misma pestaña. Las "
                "herramientas de abajo son para análisis a la medida (otros "
                "puntos o polígonos, medianas, rangos de años, TerraClimate) y "
                "trabajan sobre una carpeta base (rasters_colombia para los "
                "GeoTIFF, estadisticas para los resultados).",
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
