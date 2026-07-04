"""Pestaña Base de datos: cargas con confirmación obligatoria y dry-run."""

from __future__ import annotations

import json
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QLabel,
    QMessageBox,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from app.core import entorno, excel_util
from app.core import procesos as reg
from app.core.ejecucion import ESTADO_OK, Ejecucion, GestorEjecuciones
from app.core.procesos import Proceso
from app.ui import lanzador
from app.ui.widgets import SelectorArchivo, TarjetaProceso, titulo_seccion


class PanelBaseDatos(QWidget):
    def __init__(self, gestor: GestorEjecuciones, parent=None):
        super().__init__(parent)
        self.gestor = gestor
        self.setObjectName("panelContenido")

        capa = QVBoxLayout(self)
        capa.setContentsMargins(28, 24, 28, 24)
        capa.setSpacing(16)
        capa.addWidget(
            titulo_seccion(
                "Base de datos",
                "Cargas de información a la base de datos institucional. "
                "Toda carga real exige confirmación; cuando existe la opción de "
                "simulación (dry-run) puede validar el archivo sin escribir nada.",
            )
        )

        area = QScrollArea()
        area.setWidgetResizable(True)
        contenido = QWidget()
        contenido.setObjectName("panelContenido")
        capa_tarjetas = QVBoxLayout(contenido)
        capa_tarjetas.setContentsMargins(0, 0, 8, 0)
        capa_tarjetas.setSpacing(12)

        for proceso in reg.por_categoria(reg.CAT_BASEDATOS):
            texto_boton = "Configurar carga…" if proceso.tipo == "cli" else "Iniciar carga…"
            tarjeta = TarjetaProceso(proceso, texto_boton=texto_boton)
            tarjeta.solicitada.connect(self._solicitar)
            capa_tarjetas.addWidget(tarjeta)
        capa_tarjetas.addStretch(1)
        area.setWidget(contenido)
        capa.addWidget(area, 1)

    # ------------------------------------------------------------------
    def _solicitar(self, proceso: Proceso) -> None:
        if proceso.tipo == "cli":
            dialogo = DialogoCargaCLI(proceso, self)
            if dialogo.exec() != QDialog.Accepted:
                return
            argumentos, dry_run = dialogo.resultado()
            if lanzador.confirmar_carga_bd(self, proceso, dry_run=dry_run):
                ejecucion = self.gestor.lanzar(proceso, argumentos)
                ejecucion.finalizada.connect(self._mostrar_resumen)
        else:
            lanzador.lanzar_proceso(self, self.gestor, proceso)

    def _mostrar_resumen(self, ejecucion: Ejecucion) -> None:
        """Al terminar una carga CLI muestra el resumen de forma comprensible."""
        if ejecucion.estado != ESTADO_OK:
            QMessageBox.warning(
                self,
                "La carga terminó con errores",
                f"«{ejecucion.proceso.titulo}» no terminó correctamente.\n\n"
                "Revise el detalle en la pestaña «Ejecuciones y logs». "
                f"Log técnico:\n{ejecucion.ruta_log}",
            )
            return

        estadisticas = _extraer_json(ejecucion.texto_log)
        if estadisticas:
            lineas = "\n".join(
                f"   • {clave.replace('_', ' ').capitalize()}: {valor}"
                for clave, valor in estadisticas.items()
            )
            cuerpo = f"Resumen de la operación:\n\n{lineas}"
        else:
            cuerpo = (
                "El proceso terminó correctamente. El detalle completo está en "
                "la pestaña «Ejecuciones y logs»."
            )
        QMessageBox.information(
            self, f"{ejecucion.proceso.titulo} — finalizado", cuerpo
        )


def _extraer_json(texto: str) -> dict | None:
    """Busca el último bloque JSON impreso por el proceso (resumen de carga)."""
    fin = texto.rfind("}")
    while fin != -1:
        inicio = texto.rfind("{", 0, fin)
        while inicio != -1:
            try:
                datos = json.loads(texto[inicio : fin + 1])
                if isinstance(datos, dict) and datos:
                    return datos
            except ValueError:
                pass
            inicio = texto.rfind("{", 0, inicio)
        fin = texto.rfind("}", 0, fin)
    return None


class DialogoCargaCLI(QDialog):
    """Formulario nativo para cargas con línea de comandos (Fedegán, Kobo)."""

    def __init__(self, proceso: Proceso, parent=None):
        super().__init__(parent)
        self.proceso = proceso
        self.setWindowTitle(proceso.titulo)
        self.setMinimumWidth(560)

        capa = QVBoxLayout(self)
        capa.setSpacing(12)

        descripcion = QLabel(proceso.descripcion)
        descripcion.setWordWrap(True)
        descripcion.setProperty("class", "descripcionSeccion")
        capa.addWidget(descripcion)

        formulario = QFormLayout()
        formulario.setLabelAlignment(Qt.AlignRight)

        self.selector = SelectorArchivo(clave=f"bd:{proceso.id}")
        formulario.addRow("Archivo Excel:", self.selector)

        self.combo_hoja = QComboBox()
        self.combo_hoja.setEditable(True)
        formulario.addRow("Hoja:", self.combo_hoja)
        self.selector.campo.textChanged.connect(self._cargar_hojas)

        self.check_dry_run = None
        if proceso.soporta_dry_run:
            self.check_dry_run = QCheckBox(
                "Simulación (dry-run): validar el archivo sin escribir en la base"
            )
            self.check_dry_run.setChecked(True)
            formulario.addRow("", self.check_dry_run)
        else:
            aviso = QLabel(
                "Este proceso no tiene simulación: la carga será real "
                "(los registros existentes se actualizan, no se duplican)."
            )
            aviso.setWordWrap(True)
            aviso.setProperty("class", "notaTarjeta")
            formulario.addRow("", aviso)

        capa.addLayout(formulario)

        botones = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        botones.button(QDialogButtonBox.Ok).setText("Continuar")
        botones.button(QDialogButtonBox.Cancel).setText("Cancelar")
        botones.button(QDialogButtonBox.Cancel).setProperty("class", "secundario")
        botones.accepted.connect(self._validar)
        botones.rejected.connect(self.reject)
        capa.addWidget(botones)

        # Valores por defecto útiles
        if proceso.id == "cargar_kobo_historico":
            historico = entorno.dir_config() / "REGISTRO HISTORICO DE REPORTES.xlsm"
            if historico.exists():
                self.selector.fijar(str(historico))

    # ------------------------------------------------------------------
    def _cargar_hojas(self, ruta_texto: str) -> None:
        self.combo_hoja.clear()
        ruta = Path(ruta_texto)
        if not ruta.is_file():
            return
        try:
            self.combo_hoja.addItems(excel_util.listar_hojas(ruta))
        except Exception:
            # El usuario aún puede escribir el nombre de la hoja a mano.
            pass
        if self.proceso.id == "cargar_kobo_historico":
            indice = self.combo_hoja.findText("REGISTRO HISTORICO DE REPORTES")
            if indice >= 0:
                self.combo_hoja.setCurrentIndex(indice)

    def _validar(self) -> None:
        ruta = Path(self.selector.ruta())
        if not self.selector.ruta() or not ruta.is_file():
            QMessageBox.warning(
                self, "Archivo requerido", "Seleccione un archivo Excel válido."
            )
            return
        if ruta.suffix.lower() not in (".xlsx", ".xlsm", ".xls"):
            QMessageBox.warning(
                self,
                "Formato no válido",
                "El archivo seleccionado no es un libro de Excel.",
            )
            return
        self.accept()

    def resultado(self) -> tuple[list[str], bool]:
        argumentos = ["--excel", self.selector.ruta()]
        hoja = self.combo_hoja.currentText().strip()
        if hoja:
            argumentos += ["--sheet", hoja]
        dry_run = bool(self.check_dry_run and self.check_dry_run.isChecked())
        if dry_run:
            argumentos.append("--dry-run")
        return argumentos, dry_run
