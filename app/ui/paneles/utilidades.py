"""Pestaña Utilidades: organización de liquidación, respaldo, Kobo y carpetas."""

from __future__ import annotations

import os
from pathlib import Path

from PySide6.QtWidgets import (
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
    QFrame,
)

from app.core import ajustes, entorno
from app.core import procesos as reg
from app.core.ejecucion import GestorEjecuciones
from app.ui import lanzador
from app.ui.widgets import TarjetaProceso, titulo_seccion


class PanelUtilidades(QWidget):
    def __init__(self, gestor: GestorEjecuciones, parent=None):
        super().__init__(parent)
        self.gestor = gestor
        self.setObjectName("panelContenido")

        capa_raiz = QVBoxLayout(self)
        capa_raiz.setContentsMargins(28, 24, 28, 24)
        capa_raiz.setSpacing(16)
        capa_raiz.addWidget(
            titulo_seccion(
                "Utilidades",
                "Herramientas de apoyo: organizar liquidación por periodo, "
                "afectaciones por inundación (censo bovino y catastro), "
                "respaldos, verificación de nombres Kobo y acceso a carpetas.",
            )
        )

        area = QScrollArea()
        area.setWidgetResizable(True)
        contenido = QWidget()
        contenido.setObjectName("panelContenido")
        capa = QVBoxLayout(contenido)
        capa.setContentsMargins(0, 0, 8, 0)
        capa.setSpacing(12)

        # --- Organizar liquidación por periodo -----------------------
        proceso_org = reg.obtener("organizar_liquidacion")
        tarjeta_org = TarjetaProceso(proceso_org, texto_boton="Abrir…")
        tarjeta_org.solicitada.connect(self._abrir_organizar_liquidacion)
        capa.addWidget(tarjeta_org)

        # --- Afectaciones por inundación -----------------------------
        proceso_inund = reg.obtener("afectaciones_inundacion")
        tarjeta_inund = TarjetaProceso(proceso_inund, texto_boton="Abrir…")
        tarjeta_inund.solicitada.connect(self._abrir_afectaciones_inundacion)
        capa.addWidget(tarjeta_inund)

        # --- Respaldo de base de datos -------------------------------
        proceso_backup = reg.obtener("backup_db")
        tarjeta_backup = TarjetaProceso(proceso_backup, texto_boton="Iniciar respaldo…")
        tarjeta_backup.solicitada.connect(self._respaldar_bd)
        capa.addWidget(tarjeta_backup)

        # --- Analizador de nombres Kobo ------------------------------
        capa.addWidget(self._construir_analizador_kobo())

        # --- Carpetas de trabajo --------------------------------------
        capa.addWidget(self._construir_carpetas())
        capa.addStretch(1)

        area.setWidget(contenido)
        capa_raiz.addWidget(area, 1)

    # ------------------------------------------------------------------
    def _abrir_organizar_liquidacion(self, proceso) -> None:
        """Lanza la ventana de organización (proceso tipo ventana)."""
        lanzador.lanzar_proceso(self, self.gestor, proceso)

    def _abrir_afectaciones_inundacion(self, proceso) -> None:
        """Lanza la ventana de análisis de afectaciones por inundación."""
        lanzador.lanzar_proceso(self, self.gestor, proceso)

    def _respaldar_bd(self, proceso) -> None:
        respuesta = QMessageBox.question(
            self,
            "Confirmar respaldo",
            "Se generará un respaldo completo de la base de datos con pg_dump "
            "(puede tardar varios minutos).\n\n¿Desea continuar?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if respuesta == QMessageBox.Yes:
            self.gestor.lanzar(proceso)

    # ------------------------------------------------------------------
    def _construir_analizador_kobo(self) -> QWidget:
        tarjeta = QFrame()
        tarjeta.setProperty("class", "tarjeta")
        capa = QVBoxLayout(tarjeta)
        capa.setContentsMargins(16, 14, 16, 14)
        capa.setSpacing(8)

        titulo = QLabel("Analizador de nombres de archivos Kobo")
        titulo.setProperty("class", "tituloTarjeta")
        capa.addWidget(titulo)
        detalle = QLabel(
            "Verifique si los nombres de archivos de reportes (VOL, LIQUID, "
            "INVENTARIOS, VENTAS, RESLAB) se reconocen correctamente y qué raíz "
            "de reporte se extrae de cada uno."
        )
        detalle.setProperty("class", "descripcionTarjeta")
        detalle.setWordWrap(True)
        capa.addWidget(detalle)

        self.tabla_kobo = QTableWidget(0, 3)
        self.tabla_kobo.setHorizontalHeaderLabels(
            ["Archivo", "Tipo detectado", "Raíz de reporte"]
        )
        self.tabla_kobo.verticalHeader().setVisible(False)
        self.tabla_kobo.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla_kobo.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tabla_kobo.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tabla_kobo.setMinimumHeight(180)
        self.tabla_kobo.setVisible(False)
        capa.addWidget(self.tabla_kobo)

        fila = QHBoxLayout()
        fila.addStretch(1)
        boton = QPushButton("Analizar archivos…")
        boton.clicked.connect(self._analizar_kobo)
        fila.addWidget(boton)
        capa.addLayout(fila)
        return tarjeta

    def _analizar_kobo(self) -> None:
        inicial = ajustes.ultima_carpeta("kobo_analizador")
        rutas, _ = QFileDialog.getOpenFileNames(
            self,
            "Seleccione archivos de reportes Kobo",
            inicial,
            "Todos los archivos (*.*)",
        )
        if not rutas:
            return
        ajustes.recordar_carpeta("kobo_analizador", str(Path(rutas[0]).parent))

        import sys

        ruta_scripts = str(entorno.dir_scripts())
        if ruta_scripts not in sys.path:
            sys.path.insert(0, ruta_scripts)
        import kobo_archivos  # módulo legado reutilizado como servicio

        self.tabla_kobo.setRowCount(len(rutas))
        for fila, ruta in enumerate(rutas):
            nombre = Path(ruta).name
            tipo_detectado = "No reconocido"
            raiz = "—"
            for tipo in kobo_archivos.TIPOS_REPORTE:
                resultado = kobo_archivos.extraer_raiz_reporte(nombre, tipo)
                if resultado:
                    tipo_detectado = tipo.replace("_", " ").capitalize()
                    raiz = resultado
                    break
            self.tabla_kobo.setItem(fila, 0, QTableWidgetItem(nombre))
            self.tabla_kobo.setItem(fila, 1, QTableWidgetItem(tipo_detectado))
            self.tabla_kobo.setItem(fila, 2, QTableWidgetItem(raiz))
        self.tabla_kobo.setVisible(True)

    # ------------------------------------------------------------------
    def _construir_carpetas(self) -> QWidget:
        tarjeta = QFrame()
        tarjeta.setProperty("class", "tarjeta")
        capa = QVBoxLayout(tarjeta)
        capa.setContentsMargins(16, 14, 16, 14)
        capa.setSpacing(8)

        titulo = QLabel("Carpetas de trabajo")
        titulo.setProperty("class", "tituloTarjeta")
        capa.addWidget(titulo)

        fila = QHBoxLayout()
        for etiqueta, carpeta in (
            ("Configuraciones", entorno.dir_config()),
            ("Logs", entorno.dir_logs()),
            ("Copias de seguridad", entorno.dir_backups()),
            ("Scripts", entorno.dir_scripts()),
        ):
            boton = QPushButton(etiqueta)
            boton.setProperty("class", "secundario")
            boton.clicked.connect(
                lambda _=False, c=carpeta: os.startfile(str(c))  # noqa: S606
            )
            fila.addWidget(boton)
        fila.addStretch(1)
        capa.addLayout(fila)
        return tarjeta
