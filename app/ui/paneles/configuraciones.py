"""Pestaña Configuraciones: archivos Excel de la carpeta config/.

- Lista amigable con estado de cada archivo.
- Abrir directamente en Excel.
- Edición dentro de la app para .xlsx sencillos, siempre con copia de
  seguridad automática previa y validación básica.
"""

from __future__ import annotations

import os
from datetime import datetime
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from app.core import entorno, excel_util
from app.ui.widgets import titulo_seccion

_DESCRIPCIONES = {
    "cabeceros_mapeo.xlsx": "Mapa de encabezados reconocidos por los normalizadores.",
    "NORMALIZACION FECHA DE LIQUIDACION.xlsx": "Reglas para interpretar fechas de liquidación.",
    "normalizacion_concepto_pago.xlsx": "Equivalencias de conceptos de pago.",
    "normalizacion_tipo_camion_acopio.xlsx": "Equivalencias de tipos de camión en acopio.",
    "regiones.xlsx": "Regiones (versión anterior).",
    "regiones2026.xlsx": "Regiones vigentes usadas por el cruce.",
    "regiones_demo.xlsx": "Regiones de prueba (demostración).",
    "REGISTRO HISTORICO DE REPORTES.xlsm": "Histórico oficial de reportes Kobo (con macros).",
    "validaciones_rangos.xlsx": "Rangos válidos para las validaciones numéricas.",
}


def _descripcion(nombre: str) -> str:
    if nombre in _DESCRIPCIONES:
        return _DESCRIPCIONES[nombre]
    minusculas = nombre.lower()
    if "normalizartipoplanta" in minusculas.replace(" ", ""):
        return "Normalización de proveedores por tipo de planta."
    if "normalizartipoproveedor" in minusculas.replace(" ", ""):
        return "Normalización de proveedores por tipo de proveedor."
    if "normalizaridentificador" in minusculas.replace(" ", ""):
        return "Normalización de identificadores de proveedores."
    if "normalizardeptmun" in minusculas.replace(" ", ""):
        return "Normalización de departamentos y municipios."
    return "Archivo de configuración."


class PanelConfiguraciones(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("panelContenido")
        self._archivos: list[Path] = []

        capa = QVBoxLayout(self)
        capa.setContentsMargins(28, 24, 28, 24)
        capa.setSpacing(12)
        capa.addWidget(
            titulo_seccion(
                "Configuraciones",
                "Archivos Excel que controlan las normalizaciones y validaciones. "
                "Antes de guardar cualquier cambio la app crea una copia de seguridad "
                "en la carpeta backups/.",
            )
        )

        self.tabla = QTableWidget(0, 4)
        self.tabla.setHorizontalHeaderLabels(
            ["Configuración", "Para qué sirve", "Última modificación", "Edición"]
        )
        self.tabla.verticalHeader().setVisible(False)
        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setSelectionMode(QTableWidget.SingleSelection)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        encabezado = self.tabla.horizontalHeader()
        encabezado.setSectionResizeMode(0, QHeaderView.Stretch)
        encabezado.setSectionResizeMode(1, QHeaderView.Stretch)
        encabezado.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        encabezado.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.tabla.doubleClicked.connect(lambda _i: self._abrir_excel())
        capa.addWidget(self.tabla, 1)

        botones = QHBoxLayout()
        boton_abrir = QPushButton("Abrir en Excel")
        boton_abrir.clicked.connect(self._abrir_excel)
        botones.addWidget(boton_abrir)

        boton_editar = QPushButton("Editar en la aplicación…")
        boton_editar.setProperty("class", "secundario")
        boton_editar.clicked.connect(self._editar)
        botones.addWidget(boton_editar)

        boton_respaldo = QPushButton("Crear copia de seguridad")
        boton_respaldo.setProperty("class", "secundario")
        boton_respaldo.clicked.connect(self._respaldar)
        botones.addWidget(boton_respaldo)

        botones.addStretch(1)

        boton_carpeta = QPushButton("Abrir carpeta config")
        boton_carpeta.setProperty("class", "secundario")
        boton_carpeta.clicked.connect(
            lambda: os.startfile(str(entorno.dir_config()))  # noqa: S606
        )
        botones.addWidget(boton_carpeta)

        boton_refrescar = QPushButton("Refrescar")
        boton_refrescar.setProperty("class", "secundario")
        boton_refrescar.clicked.connect(self.refrescar)
        botones.addWidget(boton_refrescar)
        capa.addLayout(botones)

        self.refrescar()

    # ------------------------------------------------------------------
    def refrescar(self) -> None:
        carpeta = entorno.dir_config()
        self._archivos = sorted(
            [
                ruta
                for ruta in carpeta.glob("*.xls*")
                if not ruta.name.startswith("~$")
            ],
            key=lambda ruta: ruta.name.lower(),
        ) if carpeta.exists() else []

        self.tabla.setRowCount(len(self._archivos))
        for fila, ruta in enumerate(self._archivos):
            self.tabla.setItem(fila, 0, QTableWidgetItem(ruta.name))
            self.tabla.setItem(fila, 1, QTableWidgetItem(_descripcion(ruta.name)))
            try:
                modificado = datetime.fromtimestamp(ruta.stat().st_mtime).strftime(
                    "%Y-%m-%d %H:%M"
                )
            except OSError:
                modificado = "—"
            self.tabla.setItem(fila, 2, QTableWidgetItem(modificado))
            editable, motivo = excel_util.es_editable_en_app(ruta)
            texto = "En la app o en Excel" if editable else "Solo en Excel"
            item = QTableWidgetItem(texto)
            if not editable:
                item.setToolTip(motivo)
            self.tabla.setItem(fila, 3, item)

    def _seleccionado(self) -> Path | None:
        filas = self.tabla.selectionModel().selectedRows()
        if not filas:
            QMessageBox.information(
                self, "Seleccione un archivo", "Elija primero una configuración de la lista."
            )
            return None
        return self._archivos[filas[0].row()]

    # ------------------------------------------------------------------
    def _abrir_excel(self) -> None:
        ruta = self._seleccionado()
        if ruta:
            try:
                os.startfile(str(ruta))  # noqa: S606
            except OSError as error:
                QMessageBox.warning(
                    self, "No se pudo abrir", f"Windows no pudo abrir el archivo:\n{error}"
                )

    def _respaldar(self) -> None:
        ruta = self._seleccionado()
        if not ruta:
            return
        try:
            copia = excel_util.crear_respaldo(ruta)
        except OSError as error:
            QMessageBox.warning(
                self, "No se pudo respaldar", f"Error al copiar el archivo:\n{error}"
            )
            return
        QMessageBox.information(
            self, "Copia creada", f"Copia de seguridad guardada en:\n{copia}"
        )

    def _editar(self) -> None:
        ruta = self._seleccionado()
        if not ruta:
            return
        editable, motivo = excel_util.es_editable_en_app(ruta)
        if not editable:
            QMessageBox.warning(self, "Edición no disponible en la app", motivo)
            return
        if excel_util.esta_bloqueado(ruta):
            QMessageBox.warning(
                self,
                "Archivo en uso",
                "El archivo está abierto en Excel o bloqueado.\n"
                "Ciérrelo e intente de nuevo.",
            )
            return
        try:
            dialogo = EditorConfiguracion(ruta, self)
        except Exception as error:
            QMessageBox.warning(
                self,
                "No se pudo leer el archivo",
                f"El archivo parece dañado o tiene un formato inesperado:\n{error}",
            )
            return
        if dialogo.exec() == QDialog.Accepted:
            self.refrescar()


class EditorConfiguracion(QDialog):
    """Editor sencillo de una hoja de configuración, con respaldo automático."""

    def __init__(self, ruta: Path, parent=None):
        super().__init__(parent)
        self.ruta = ruta
        self._cambios: dict[tuple[int, int], object] = {}
        self._cargando = False

        self.setWindowTitle(f"Editar configuración — {ruta.name}")
        self.resize(900, 560)

        capa = QVBoxLayout(self)
        aviso = QLabel(
            "Modifique solo los valores necesarios. Al guardar se crea una copia de "
            "seguridad automática. Si el archivo tiene gráficos o elementos especiales, "
            "prefiera editarlo en Excel."
        )
        aviso.setWordWrap(True)
        aviso.setProperty("class", "descripcionSeccion")
        capa.addWidget(aviso)

        fila_hoja = QHBoxLayout()
        fila_hoja.addWidget(QLabel("Hoja:"))
        self.combo_hoja = QComboBox()
        self.combo_hoja.addItems(excel_util.listar_hojas(ruta))
        self.combo_hoja.currentTextChanged.connect(self._cargar_hoja)
        fila_hoja.addWidget(self.combo_hoja, 1)
        capa.addLayout(fila_hoja)

        self.tabla = QTableWidget()
        self.tabla.itemChanged.connect(self._celda_modificada)
        capa.addWidget(self.tabla, 1)

        botones = QHBoxLayout()
        self.etiqueta_estado = QLabel("")
        self.etiqueta_estado.setProperty("class", "descripcionSeccion")
        botones.addWidget(self.etiqueta_estado, 1)
        boton_cancelar = QPushButton("Cancelar")
        boton_cancelar.setProperty("class", "secundario")
        boton_cancelar.clicked.connect(self.reject)
        botones.addWidget(boton_cancelar)
        self.boton_guardar = QPushButton("Guardar cambios")
        self.boton_guardar.setEnabled(False)
        self.boton_guardar.clicked.connect(self._guardar)
        botones.addWidget(self.boton_guardar)
        capa.addLayout(botones)

        self._cargar_hoja(self.combo_hoja.currentText())

    # ------------------------------------------------------------------
    def _cargar_hoja(self, hoja: str) -> None:
        if not hoja:
            return
        if self._cambios:
            respuesta = QMessageBox.question(
                self,
                "Cambios sin guardar",
                "Tiene cambios sin guardar en la hoja actual. ¿Descartarlos?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if respuesta != QMessageBox.Yes:
                return
        self._cambios.clear()
        self.boton_guardar.setEnabled(False)

        self._cargando = True
        try:
            filas = excel_util.leer_hoja(self.ruta, hoja)
            self.tabla.clear()
            columnas = max((len(f) for f in filas), default=1)
            self.tabla.setRowCount(len(filas))
            self.tabla.setColumnCount(columnas)
            self.tabla.setHorizontalHeaderLabels(
                [_letra_columna(i) for i in range(columnas)]
            )
            for r, valores in enumerate(filas):
                for c in range(columnas):
                    valor = valores[c] if c < len(valores) else None
                    texto = "" if valor is None else str(valor)
                    self.tabla.setItem(r, c, QTableWidgetItem(texto))
            self.etiqueta_estado.setText(
                f"{len(filas)} filas · {columnas} columnas"
            )
        finally:
            self._cargando = False

    def _celda_modificada(self, item: QTableWidgetItem) -> None:
        if self._cargando:
            return
        valor = _interpretar_valor(item.text())
        self._cambios[(item.row() + 1, item.column() + 1)] = valor
        self.boton_guardar.setEnabled(True)
        self.etiqueta_estado.setText(f"{len(self._cambios)} celda(s) modificada(s)")

    def _guardar(self) -> None:
        if not self._cambios:
            self.accept()
            return
        if excel_util.esta_bloqueado(self.ruta):
            QMessageBox.warning(
                self,
                "Archivo en uso",
                "El archivo está abierto en Excel o bloqueado. Ciérrelo e intente de nuevo.",
            )
            return
        try:
            copia = excel_util.crear_respaldo(self.ruta)
        except OSError as error:
            QMessageBox.critical(
                self,
                "No se pudo crear el respaldo",
                f"Por seguridad NO se guardaron los cambios.\n\nError: {error}",
            )
            return
        try:
            excel_util.guardar_celdas(
                self.ruta, self.combo_hoja.currentText(), self._cambios
            )
        except Exception as error:
            QMessageBox.critical(
                self,
                "No se pudo guardar",
                "Ocurrió un error al escribir el archivo. El original está "
                f"respaldado en:\n{copia}\n\nError: {error}",
            )
            return
        QMessageBox.information(
            self,
            "Cambios guardados",
            f"Se guardaron {len(self._cambios)} cambio(s).\n"
            f"Copia de seguridad previa: {copia.name}",
        )
        self.accept()


def _letra_columna(indice: int) -> str:
    letras = ""
    indice += 1
    while indice:
        indice, resto = divmod(indice - 1, 26)
        letras = chr(65 + resto) + letras
    return letras


def _interpretar_valor(texto: str):
    """Convierte el texto editado a un tipo razonable para la celda."""
    texto = texto.strip()
    if texto == "":
        return None
    try:
        return int(texto)
    except ValueError:
        pass
    try:
        return float(texto)
    except ValueError:
        pass
    return texto
