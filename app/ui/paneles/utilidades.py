"""Pestaña Utilidades: organización de liquidación, acopio mensual, respaldo, Kobo y carpetas."""

from __future__ import annotations

import os
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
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
)

from app.core import ajustes, entorno
from app.core import procesos as reg
from app.core.ejecucion import ESTADO_OK, Ejecucion, GestorEjecuciones
from app.ui import lanzador
from app.ui.widgets import SelectorArchivo, SelectorCarpeta, TarjetaProceso, titulo_seccion

MESES = [
    "enero",
    "febrero",
    "marzo",
    "abril",
    "mayo",
    "junio",
    "julio",
    "agosto",
    "septiembre",
    "octubre",
    "noviembre",
    "diciembre",
]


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
                "exportar acopio por mes, afectaciones por inundación, incendio "
                "forestal, sismo y sequía, respaldos, verificación de nombres Kobo y "
                "acceso a carpetas.",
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

        # --- Exportar acopio por mes ---------------------------------
        proceso_acopio = reg.obtener("exportar_acopio_mensual")
        tarjeta_acopio = TarjetaProceso(proceso_acopio, texto_boton="Configurar exportación…")
        tarjeta_acopio.solicitada.connect(self._exportar_acopio_mensual)
        capa.addWidget(tarjeta_acopio)

        # --- Afectaciones por inundación -----------------------------
        proceso_inund = reg.obtener("afectaciones_inundacion")
        tarjeta_inund = TarjetaProceso(proceso_inund, texto_boton="Abrir…")
        tarjeta_inund.solicitada.connect(self._abrir_afectaciones_inundacion)
        capa.addWidget(tarjeta_inund)

        # --- Afectaciones por incendio forestal ----------------------
        proceso_incendio = reg.obtener("afectaciones_incendio")
        tarjeta_incendio = TarjetaProceso(proceso_incendio, texto_boton="Abrir…")
        tarjeta_incendio.solicitada.connect(self._abrir_afectaciones_incendio)
        capa.addWidget(tarjeta_incendio)

        # --- Afectaciones por sismo ----------------------------------
        proceso_sismo = reg.obtener("afectaciones_sismo")
        tarjeta_sismo = TarjetaProceso(proceso_sismo, texto_boton="Abrir…")
        tarjeta_sismo.solicitada.connect(self._abrir_afectaciones_sismo)
        capa.addWidget(tarjeta_sismo)

        # --- Predios bovinos en zonas de sequía ----------------------
        proceso_sequia = reg.obtener("afectaciones_sequia")
        tarjeta_sequia = TarjetaProceso(proceso_sequia, texto_boton="Abrir…")
        tarjeta_sequia.solicitada.connect(self._abrir_afectaciones_sequia)
        capa.addWidget(tarjeta_sequia)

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

    def _abrir_afectaciones_incendio(self, proceso) -> None:
        """Lanza la ventana de análisis de afectaciones por incendio forestal."""
        lanzador.lanzar_proceso(self, self.gestor, proceso)

    def _abrir_afectaciones_sismo(self, proceso) -> None:
        """Lanza la ventana de análisis de afectaciones por sismo."""
        lanzador.lanzar_proceso(self, self.gestor, proceso)

    def _abrir_afectaciones_sequia(self, proceso) -> None:
        """Lanza la ventana del cruce de predios bovinos con zonas de sequía."""
        lanzador.lanzar_proceso(self, self.gestor, proceso)

    def _exportar_acopio_mensual(self, proceso) -> None:
        """Diálogo institucional: consolidado + meses/años + carpeta de salida."""
        dialogo = DialogoExportarAcopio(proceso, self)
        if dialogo.exec() != QDialog.Accepted:
            return
        argumentos = dialogo.resultado()
        ejecucion = self.gestor.lanzar(proceso, argumentos)
        ejecucion.finalizada.connect(self._resumen_export_acopio)

    def _resumen_export_acopio(self, ejecucion: Ejecucion) -> None:
        if ejecucion.estado == ESTADO_OK:
            QMessageBox.information(
                self,
                "Exportación de acopio finalizada",
                "Los archivos se generaron correctamente.\n\n"
                "Revise el detalle en la pestaña «Ejecuciones y logs» "
                f"si lo necesita.\n\nLog: {ejecucion.ruta_log}",
            )
        else:
            QMessageBox.warning(
                self,
                "Exportación de acopio con errores",
                f"«{ejecucion.proceso.titulo}» no terminó correctamente.\n\n"
                "Revise el detalle en la pestaña «Ejecuciones y logs».\n"
                f"Log técnico:\n{ejecucion.ruta_log}",
            )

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


class DialogoExportarAcopio(QDialog):
    """Formulario nativo institucional para exportar acopio por mes."""

    def __init__(self, proceso, parent=None):
        super().__init__(parent)
        self.proceso = proceso
        self.setWindowTitle(proceso.titulo)
        self.setMinimumWidth(640)

        capa = QVBoxLayout(self)
        capa.setSpacing(12)

        descripcion = QLabel(proceso.descripcion)
        descripcion.setWordWrap(True)
        descripcion.setProperty("class", "descripcionSeccion")
        capa.addWidget(descripcion)

        if proceso.notas:
            nota = QLabel(proceso.notas)
            nota.setWordWrap(True)
            nota.setProperty("class", "notaTarjeta")
            capa.addWidget(nota)

        formulario = QFormLayout()
        formulario.setLabelAlignment(Qt.AlignRight)
        formulario.setHorizontalSpacing(12)
        formulario.setVerticalSpacing(10)

        self.selector_origen = SelectorArchivo(
            clave="util:exportar_acopio_origen",
            marcador="Seleccione el consolidado de acopio…",
        )
        formulario.addRow("Archivo origen:", self.selector_origen)

        self.selector_salida = SelectorCarpeta(
            clave="util:exportar_acopio_salida",
            marcador="Carpeta donde guardar acopio_mes_año.xlsx…",
        )
        # Preferencia guardada o carpeta conocida del usuario
        ultima_salida = ajustes.ultima_carpeta("util:exportar_acopio_salida")
        if ultima_salida and Path(ultima_salida).is_dir():
            self.selector_salida.fijar(ultima_salida)
        else:
            candidata = Path(
                r"C:\Users\mayay\OneDrive\Ministerio de Agricultura\ACOPIO"
            )
            if candidata.is_dir():
                self.selector_salida.fijar(str(candidata))
        formulario.addRow("Carpeta de salida:", self.selector_salida)

        self.combo_anio = QComboBox()
        anio_actual = datetime.now().year
        self.combo_anio.addItems([str(y) for y in range(2020, anio_actual + 2)])
        idx = self.combo_anio.findText(str(anio_actual))
        if idx >= 0:
            self.combo_anio.setCurrentIndex(idx)
        formulario.addRow("Año:", self.combo_anio)

        capa.addLayout(formulario)

        # Meses
        etiqueta_meses = QLabel("Meses a exportar:")
        etiqueta_meses.setProperty("class", "tituloTarjeta")
        capa.addWidget(etiqueta_meses)

        rejilla = QGridLayout()
        rejilla.setHorizontalSpacing(12)
        rejilla.setVerticalSpacing(6)
        self.checks_mes: dict[str, QCheckBox] = {}
        for i, mes in enumerate(MESES):
            check = QCheckBox(mes.capitalize())
            self.checks_mes[mes] = check
            rejilla.addWidget(check, i // 4, i % 4)
        capa.addLayout(rejilla)

        fila_sel = QHBoxLayout()
        btn_todos = QPushButton("Todos")
        btn_todos.setProperty("class", "secundario")
        btn_todos.clicked.connect(self._marcar_todos)
        btn_ninguno = QPushButton("Ninguno")
        btn_ninguno.setProperty("class", "secundario")
        btn_ninguno.clicked.connect(self._marcar_ninguno)
        fila_sel.addWidget(btn_todos)
        fila_sel.addWidget(btn_ninguno)
        fila_sel.addStretch(1)
        capa.addLayout(fila_sel)

        botones = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        botones.button(QDialogButtonBox.Ok).setText("Generar acopio")
        botones.button(QDialogButtonBox.Cancel).setText("Cancelar")
        botones.button(QDialogButtonBox.Cancel).setProperty("class", "secundario")
        botones.accepted.connect(self._validar)
        botones.rejected.connect(self.reject)
        capa.addWidget(botones)

    def _marcar_todos(self) -> None:
        for check in self.checks_mes.values():
            check.setChecked(True)

    def _marcar_ninguno(self) -> None:
        for check in self.checks_mes.values():
            check.setChecked(False)

    def _meses_seleccionados(self) -> list[str]:
        return [m for m in MESES if self.checks_mes[m].isChecked()]

    def _validar(self) -> None:
        origen = Path(self.selector_origen.ruta())
        if not self.selector_origen.ruta() or not origen.is_file():
            QMessageBox.warning(
                self,
                "Archivo requerido",
                "Seleccione el consolidado de acopio (archivo Excel válido).",
            )
            return
        if origen.suffix.lower() not in (".xlsx", ".xlsm", ".xls", ".xlsb"):
            QMessageBox.warning(
                self,
                "Formato no válido",
                "El archivo origen debe ser un libro de Excel.",
            )
            return

        salida = self.selector_salida.ruta()
        if not salida:
            QMessageBox.warning(
                self,
                "Carpeta requerida",
                "Indique la carpeta donde se guardarán los archivos de acopio.",
            )
            return
        Path(salida).mkdir(parents=True, exist_ok=True)

        meses = self._meses_seleccionados()
        if not meses:
            QMessageBox.warning(
                self,
                "Meses",
                "Marque al menos un mes a exportar.",
            )
            return

        anio = self.combo_anio.currentText().strip()
        existentes = [
            f"acopio_{m}_{anio}.xlsx"
            for m in meses
            if (Path(salida) / f"acopio_{m}_{anio}.xlsx").exists()
        ]
        plan = ", ".join(f"{m} {anio}" for m in meses)
        mensaje = (
            f"Origen:\n{origen}\n\n"
            f"Salida:\n{salida}\n\n"
            f"Periodos:\n{plan}\n\n"
        )
        if existentes:
            mensaje += (
                "Se REESCRIBIRÁN estos archivos si hay datos en el consolidado:\n"
                + "\n".join(f"  • {n}" for n in existentes)
                + "\n\n"
            )
        mensaje += "¿Desea continuar?"

        respuesta = QMessageBox.question(
            self,
            "Confirmar exportación",
            mensaje,
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if respuesta != QMessageBox.Yes:
            return

        ajustes.recordar_carpeta("util:exportar_acopio_salida", salida)
        self.accept()

    def resultado(self) -> list[str]:
        """Argumentos CLI para exportar_acopio_mensual.py."""
        meses = self._meses_seleccionados()
        return [
            "--source",
            self.selector_origen.ruta(),
            "--out-dir",
            self.selector_salida.ruta(),
            "--years",
            self.combo_anio.currentText().strip(),
            "--months",
            *meses,
            "-y",
        ]
