"""Identidad visual de la Universidad del Magdalena (tomada de https://cdn.unimagdalena.edu.co/).

Los colores semánticos de la validación (verde/amarillo/gris/azul en excel_io.COLORES)
NO se tocan aquí: son una convención de semáforo y deben verse igual en cualquier marca.
Este módulo solo viste la "carrocería" de la app (cabecera, botones, barra de progreso).
"""
from pathlib import Path

ASSETS = Path(__file__).parent / "assets"
ESCUDO = ASSETS / "escudo.png"           # escudo a color, para íconos/portada (fondo claro)
ESCUDO_BLANCO = ASSETS / "escudo_blanco.png"  # mismo escudo con texto blanco, para fondo azul

AZUL = "#004A87"        # azul institucional (theme-color del sitio)
AZUL_OSCURO = "#003A6B"
DORADO = "#C08E2D"      # dorado del escudo, usado como color de acento
GRIS_TEXTO = "#2B2B2B"
GRIS_CLARO = "#F2F4F7"

QSS = f"""
QMainWindow, QWidget {{ background: {GRIS_CLARO}; color: {GRIS_TEXTO}; font-size: 13px; }}
#Cabecera {{ background: {AZUL}; }}
#Cabecera QLabel {{ color: white; background: transparent; }}
#Titulo {{ font-size: 18px; font-weight: 600; }}
#Subtitulo {{ font-size: 12px; color: #D7E4F2; }}
QPushButton {{
    background: {AZUL}; color: white; border: none; border-radius: 5px;
    padding: 7px 14px; font-weight: 500;
}}
QPushButton:hover {{ background: {AZUL_OSCURO}; }}
QPushButton:disabled {{ background: #9AA7B4; }}
#BotonAyuda {{ background: {DORADO}; color: #2B2B2B; font-weight: 700; }}
#BotonAyuda:hover {{ background: #A9791F; color: white; }}
QLineEdit {{ background: white; border: 1px solid #C7D0DA; border-radius: 4px; padding: 5px; }}
QComboBox {{ background: white; border: 1px solid #C7D0DA; border-radius: 4px; padding: 4px; }}
QCheckBox {{ spacing: 6px; }}
QProgressBar {{
    border: 1px solid #C7D0DA; border-radius: 4px; background: white; text-align: center; height: 18px;
}}
QProgressBar::chunk {{ background: {DORADO}; border-radius: 3px; }}
QTableWidget {{ background: white; gridline-color: #E3E8EE; border: 1px solid #C7D0DA; }}
QHeaderView::section {{
    background: {AZUL}; color: white; padding: 5px; border: none; font-weight: 600;
}}
QLabel#Leyenda {{ font-size: 12px; color: {GRIS_TEXTO}; }}
"""
