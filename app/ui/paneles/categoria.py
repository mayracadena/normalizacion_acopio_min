"""Panel genérico que muestra los procesos de una categoría como tarjetas."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QScrollArea, QVBoxLayout, QWidget

from app.core import procesos as reg
from app.core.ejecucion import GestorEjecuciones
from app.ui import lanzador
from app.ui.widgets import TarjetaProceso, titulo_seccion

_DESCRIPCIONES = {
    reg.CAT_NORMALIZACION: (
        "Estandarice los archivos de origen antes de consolidarlos. "
        "Cada proceso abre su propia ventana de trabajo."
    ),
    reg.CAT_CONSOLIDACION: (
        "Una los archivos normalizados en consolidados listos para validar y cargar."
    ),
    reg.CAT_CRUCES: (
        "Cruce y valide la información entre liquidación, acopio y laboratorio."
    ),
    reg.CAT_REPORTES: "Genere los reportes de diferencias y de errores.",
}


class PanelCategoria(QWidget):
    def __init__(self, categoria: str, gestor: GestorEjecuciones, parent=None):
        super().__init__(parent)
        self.gestor = gestor
        self.setObjectName("panelContenido")

        capa = QVBoxLayout(self)
        capa.setContentsMargins(28, 24, 28, 24)
        capa.setSpacing(16)
        capa.addWidget(titulo_seccion(categoria, _DESCRIPCIONES.get(categoria, "")))

        area = QScrollArea()
        area.setWidgetResizable(True)
        contenido = QWidget()
        contenido.setObjectName("panelContenido")
        capa_tarjetas = QVBoxLayout(contenido)
        capa_tarjetas.setContentsMargins(0, 0, 8, 0)
        capa_tarjetas.setSpacing(12)

        for proceso in reg.por_categoria(categoria):
            tarjeta = TarjetaProceso(proceso)
            tarjeta.solicitada.connect(self._ejecutar)
            capa_tarjetas.addWidget(tarjeta)
        capa_tarjetas.addStretch(1)

        area.setWidget(contenido)
        capa.addWidget(area, 1)

    def _ejecutar(self, proceso) -> None:
        lanzador.lanzar_proceso(self, self.gestor, proceso)
