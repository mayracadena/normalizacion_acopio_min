"""Ventana principal: encabezado institucional, navegación lateral y pestañas."""

from __future__ import annotations

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QStackedWidget,
    QStatusBar,
    QVBoxLayout,
    QWidget,
)

import app as paquete_app
from app.core import ajustes, entorno
from app.core import procesos as reg
from app.core.ejecucion import GestorEjecuciones
from app.ui.paneles.basedatos import PanelBaseDatos
from app.ui.paneles.categoria import PanelCategoria
from app.ui.paneles.clima import PanelClima
from app.ui.paneles.configuraciones import PanelConfiguraciones
from app.ui.paneles.cruce_catastro import PanelCruceCatastro
from app.ui.paneles.ejecuciones import PanelEjecuciones
from app.ui.paneles.georreferenciacion import PanelGeorreferenciacion
from app.ui.paneles.inicio import PanelInicio
from app.ui.paneles.observatorio import PanelObservatorio
from app.ui.paneles.utilidades import PanelUtilidades
from app.ui.widgets import FranjaTricolor


class VentanaPrincipal(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{paquete_app.NOMBRE_APP} — {paquete_app.ENTIDAD}")
        self.resize(1240, 800)
        self.setMinimumSize(980, 640)

        self.gestor = GestorEjecuciones(self)

        raiz = QWidget()
        capa_raiz = QVBoxLayout(raiz)
        capa_raiz.setContentsMargins(0, 0, 0, 0)
        capa_raiz.setSpacing(0)

        capa_raiz.addWidget(FranjaTricolor(5))
        capa_raiz.addWidget(self._construir_encabezado())

        cuerpo = QWidget()
        capa_cuerpo = QHBoxLayout(cuerpo)
        capa_cuerpo.setContentsMargins(0, 0, 0, 0)
        capa_cuerpo.setSpacing(0)

        # ----- Navegación lateral -----
        self.navegacion = QListWidget()
        self.navegacion.setObjectName("navegacion")
        self.navegacion.setFixedWidth(228)
        self.paginas = QStackedWidget()

        panel_inicio = PanelInicio()
        panel_inicio.ir_a.connect(self.ir_a_pestana)
        self.panel_inicio = panel_inicio
        self.panel_ejecuciones = PanelEjecuciones(self.gestor)

        self._pestanas: list[tuple[str, QWidget]] = [
            ("Inicio", panel_inicio),
            (reg.CAT_NORMALIZACION, PanelCategoria(reg.CAT_NORMALIZACION, self.gestor)),
            (reg.CAT_CONSOLIDACION, PanelCategoria(reg.CAT_CONSOLIDACION, self.gestor)),
            (reg.CAT_CRUCES, PanelCategoria(reg.CAT_CRUCES, self.gestor)),
            (reg.CAT_REPORTES, PanelCategoria(reg.CAT_REPORTES, self.gestor)),
            (reg.CAT_BASEDATOS, PanelBaseDatos(self.gestor)),
            (reg.CAT_CLIMA, PanelClima(self.gestor)),
            (reg.CAT_OBSERVATORIO, PanelObservatorio(self.gestor)),
            (reg.CAT_GEORREFERENCIACION, PanelGeorreferenciacion(self.gestor)),
            (reg.CAT_CRUCE_CATASTRO, PanelCruceCatastro(self.gestor)),
            ("Configuraciones", PanelConfiguraciones()),
            ("Ejecuciones y logs", self.panel_ejecuciones),
            (reg.CAT_UTILIDADES, PanelUtilidades(self.gestor)),
        ]
        for nombre, panel in self._pestanas:
            item = QListWidgetItem(nombre)
            item.setSizeHint(QSize(0, 42))
            self.navegacion.addItem(item)
            self.paginas.addWidget(panel)

        self.navegacion.currentRowChanged.connect(self._cambiar_pagina)
        capa_cuerpo.addWidget(self.navegacion)
        capa_cuerpo.addWidget(self.paginas, 1)
        capa_raiz.addWidget(cuerpo, 1)
        self.setCentralWidget(raiz)

        # ----- Barra de estado -----
        barra = QStatusBar()
        self.setStatusBar(barra)
        self.etiqueta_estado = QLabel("Listo.")
        barra.addWidget(self.etiqueta_estado)
        self.gestor.nueva_ejecucion.connect(self._actualizar_estado)
        self.gestor.ejecucion_finalizada.connect(self._al_finalizar_ejecucion)

        fila_guardada = ajustes.obtener("pestana_activa", 0)
        self.navegacion.setCurrentRow(
            fila_guardada if isinstance(fila_guardada, int) and 0 <= fila_guardada < len(self._pestanas) else 0
        )

    # ------------------------------------------------------------------
    def _construir_encabezado(self) -> QWidget:
        encabezado = QFrame()
        encabezado.setObjectName("encabezado")
        encabezado.setFixedHeight(76)
        capa = QHBoxLayout(encabezado)
        capa.setContentsMargins(24, 10, 24, 10)
        capa.setSpacing(14)

        logo = entorno.dir_assets() / "logo.png"
        if logo.exists():
            etiqueta_logo = QLabel()
            etiqueta_logo.setPixmap(
                QPixmap(str(logo)).scaledToHeight(
                    46, Qt.TransformationMode.SmoothTransformation
                )
            )
            capa.addWidget(etiqueta_logo)

        columna = QVBoxLayout()
        columna.setSpacing(0)
        titulo = QLabel(paquete_app.NOMBRE_APP)
        titulo.setObjectName("tituloApp")
        columna.addWidget(titulo)
        subtitulo = QLabel(f"{paquete_app.SUBTITULO} · {paquete_app.ENTIDAD}")
        subtitulo.setObjectName("subtituloApp")
        columna.addWidget(subtitulo)
        capa.addLayout(columna)

        capa.addStretch(1)
        marca = QLabel("Gobierno de Colombia")
        marca.setObjectName("marcaGobierno")
        capa.addWidget(marca)
        return encabezado

    # ------------------------------------------------------------------
    def ir_a_pestana(self, nombre: str) -> None:
        for indice, (etiqueta, _panel) in enumerate(self._pestanas):
            if etiqueta == nombre:
                self.navegacion.setCurrentRow(indice)
                return

    def _cambiar_pagina(self, fila: int) -> None:
        if fila < 0:
            return
        self.paginas.setCurrentIndex(fila)
        ajustes.guardar("pestana_activa", fila)
        if self._pestanas[fila][1] is self.panel_inicio:
            self.panel_inicio.refrescar_actividad()

    def _actualizar_estado(self, *_argumentos) -> None:
        activas = len(self.gestor.activas())
        if activas:
            self.etiqueta_estado.setText(
                f"{activas} proceso(s) en ejecución — detalle en «Ejecuciones y logs»."
            )
        else:
            self.etiqueta_estado.setText("Listo.")

    def _al_finalizar_ejecucion(self, ejecucion) -> None:
        self._actualizar_estado()
        self.panel_inicio.refrescar_actividad()

    # ------------------------------------------------------------------
    def closeEvent(self, evento) -> None:  # noqa: N802 (API Qt)
        activas = self.gestor.activas()
        if activas:
            nombres = "\n".join(f"   • {e.proceso.titulo}" for e in activas)
            respuesta = QMessageBox.question(
                self,
                "Procesos en ejecución",
                "Aún hay procesos ejecutándose:\n\n"
                f"{nombres}\n\nSi cierra la aplicación se detendrán. ¿Cerrar de todas formas?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if respuesta != QMessageBox.Yes:
                evento.ignore()
                return
            self.gestor.detener_todas()
        evento.accept()
