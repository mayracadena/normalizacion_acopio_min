"""Tema visual institucional (inspirado en la línea gráfica Gov.co).

Paleta sobria de entidad pública: azul institucional como color primario,
grises neutros de fondo y la franja tricolor como identidad nacional.
"""

from __future__ import annotations

from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import QApplication

# Paleta institucional
AZUL_OSCURO = "#0B2239"     # barra lateral / encabezados
AZUL_PRIMARIO = "#004884"   # botones y acentos principales (azul Gov.co)
AZUL_CLARO = "#3366CC"      # estados activos / enlaces
FONDO = "#F4F6F8"           # fondo general
BLANCO = "#FFFFFF"
TEXTO = "#1C2B33"
TEXTO_SUAVE = "#5A6B75"
BORDE = "#D8DFE5"
VERDE_OK = "#1E7B4D"
ROJO_ERROR = "#A80521"
AMBAR = "#B98A00"

# Bandera de Colombia
BANDERA_AMARILLO = "#FCD116"
BANDERA_AZUL = "#003893"
BANDERA_ROJO = "#CE1126"

_QSS = f"""
* {{
    font-family: 'Segoe UI', 'Segoe UI Variable', sans-serif;
}}
QMainWindow, QDialog {{
    background: {FONDO};
}}
QWidget#panelContenido {{
    background: {FONDO};
}}

/* ----- Barra lateral de navegación ----- */
QListWidget#navegacion {{
    background: {AZUL_OSCURO};
    border: none;
    outline: none;
    padding-top: 8px;
    color: #C9D6DF;
    font-size: 10.5pt;
}}
QListWidget#navegacion::item {{
    padding: 11px 18px;
    border-left: 3px solid transparent;
}}
QListWidget#navegacion::item:hover {{
    background: #14344F;
    color: white;
}}
QListWidget#navegacion::item:selected {{
    background: #14344F;
    color: white;
    border-left: 3px solid {BANDERA_AMARILLO};
}}

/* ----- Encabezado ----- */
QFrame#encabezado {{
    background: {BLANCO};
    border-bottom: 1px solid {BORDE};
}}
QLabel#tituloApp {{
    color: {AZUL_OSCURO};
    font-size: 15pt;
    font-weight: 600;
}}
QLabel#subtituloApp {{
    color: {TEXTO_SUAVE};
    font-size: 9.5pt;
}}
QLabel#marcaGobierno {{
    color: {AZUL_PRIMARIO};
    font-size: 9.5pt;
    font-weight: 600;
}}

/* ----- Tarjetas ----- */
QFrame.tarjeta {{
    background: {BLANCO};
    border: 1px solid {BORDE};
    border-radius: 8px;
}}
QLabel.tituloTarjeta {{
    color: {TEXTO};
    font-size: 11pt;
    font-weight: 600;
}}
QLabel.descripcionTarjeta {{
    color: {TEXTO_SUAVE};
    font-size: 9.5pt;
}}
QLabel.notaTarjeta {{
    color: {AMBAR};
    font-size: 8.5pt;
}}
QLabel.tituloSeccion {{
    color: {AZUL_OSCURO};
    font-size: 13pt;
    font-weight: 600;
}}
QLabel.descripcionSeccion {{
    color: {TEXTO_SUAVE};
    font-size: 10pt;
}}
QLabel.insigniaBD {{
    background: #FDF3F4;
    color: {ROJO_ERROR};
    border: 1px solid #F2CDD3;
    border-radius: 4px;
    padding: 2px 8px;
    font-size: 8.5pt;
    font-weight: 600;
}}
QLabel.insigniaVentana {{
    background: #EEF4FB;
    color: {AZUL_PRIMARIO};
    border: 1px solid #CFE0F1;
    border-radius: 4px;
    padding: 2px 8px;
    font-size: 8.5pt;
}}

/* ----- Botones ----- */
QPushButton {{
    background: {AZUL_PRIMARIO};
    color: white;
    border: none;
    border-radius: 6px;
    padding: 8px 18px;
    font-size: 10pt;
    font-weight: 600;
}}
QPushButton:hover {{ background: {AZUL_CLARO}; }}
QPushButton:pressed {{ background: {AZUL_OSCURO}; }}
QPushButton:disabled {{ background: #B9C6CF; color: #EFF3F6; }}

QPushButton.secundario {{
    background: {BLANCO};
    color: {AZUL_PRIMARIO};
    border: 1px solid {AZUL_PRIMARIO};
    font-weight: 500;
}}
QPushButton.secundario:hover {{ background: #EEF4FB; }}
QPushButton.secundario:disabled {{
    background: {BLANCO}; color: #B9C6CF; border-color: #D8DFE5;
}}

QPushButton.peligro {{
    background: {BLANCO};
    color: {ROJO_ERROR};
    border: 1px solid {ROJO_ERROR};
    font-weight: 500;
}}
QPushButton.peligro:hover {{ background: #FDF3F4; }}

/* ----- Entradas ----- */
QLineEdit, QComboBox {{
    background: {BLANCO};
    border: 1px solid {BORDE};
    border-radius: 6px;
    padding: 7px 10px;
    font-size: 10pt;
    color: {TEXTO};
}}
QLineEdit:focus, QComboBox:focus {{ border: 1px solid {AZUL_CLARO}; }}
QComboBox::drop-down {{ border: none; width: 26px; }}
QCheckBox {{ font-size: 10pt; color: {TEXTO}; spacing: 8px; }}

/* ----- Tablas ----- */
QTableWidget, QTableView {{
    background: {BLANCO};
    border: 1px solid {BORDE};
    border-radius: 6px;
    gridline-color: #EAEEF2;
    font-size: 9.5pt;
    selection-background-color: #DCE9F7;
    selection-color: {TEXTO};
}}
QHeaderView::section {{
    background: #EDF1F5;
    color: {TEXTO};
    border: none;
    border-bottom: 1px solid {BORDE};
    border-right: 1px solid {BORDE};
    padding: 7px 8px;
    font-weight: 600;
    font-size: 9.5pt;
}}

/* ----- Visor de logs ----- */
QPlainTextEdit#visorLog {{
    background: #10212F;
    color: #D7E3EC;
    border: 1px solid {AZUL_OSCURO};
    border-radius: 6px;
    font-family: 'Cascadia Mono', 'Consolas', monospace;
    font-size: 9pt;
    padding: 8px;
}}

/* ----- Barra de avance ----- */
QProgressBar {{
    background: #E3E9EE;
    border: none;
    border-radius: 4px;
}}
QProgressBar::chunk {{
    background: {AZUL_CLARO};
    border-radius: 4px;
}}

/* ----- Otros ----- */
QScrollArea {{ border: none; background: transparent; }}
QStatusBar {{
    background: {BLANCO};
    border-top: 1px solid {BORDE};
    color: {TEXTO_SUAVE};
}}
QToolTip {{
    background: {AZUL_OSCURO};
    color: white;
    border: none;
    padding: 6px 8px;
    font-size: 9pt;
}}
QScrollBar:vertical {{
    background: transparent; width: 10px; margin: 2px;
}}
QScrollBar::handle:vertical {{
    background: #C2CDD6; border-radius: 5px; min-height: 30px;
}}
QScrollBar::handle:vertical:hover {{ background: #9FB0BD; }}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
QScrollBar:horizontal {{
    background: transparent; height: 10px; margin: 2px;
}}
QScrollBar::handle:horizontal {{
    background: #C2CDD6; border-radius: 5px; min-width: 30px;
}}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
"""


def aplicar_tema(aplicacion: QApplication) -> None:
    fuente = QFont("Segoe UI", 10)
    aplicacion.setFont(fuente)
    aplicacion.setStyleSheet(_QSS)


def color_estado(estado: str) -> str:
    from app.core import ejecucion as ej

    return {
        ej.ESTADO_EJECUTANDO: AZUL_CLARO,
        ej.ESTADO_OK: VERDE_OK,
        ej.ESTADO_ERROR: ROJO_ERROR,
        ej.ESTADO_DETENIDO: AMBAR,
    }.get(estado, TEXTO_SUAVE)
