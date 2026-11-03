"""Diálogo de ayuda: qué hace cada botón, casilla y color de la interfaz."""
from PyQt5.QtGui import QPixmap
from PyQt5.QtWidgets import QDialog, QLabel, QPushButton, QTextBrowser, QVBoxLayout

from .excel_io import COLORES
from .marca import DORADO, ESCUDO
from .validator import DIFF, NA, OK

HTML = f"""
<h2 style="color:#004A87;">Ayuda — Validador GF-16</h2>
<p>Esta aplicación compara, fila por fila, la Relación de Facturas (Excel GF-16) contra los
PDF soporte de cada pago (Obligación Presupuestal, Factura electrónica y Comprobante de Egreso)
y genera una <b>copia</b> del Excel marcada con colores. El archivo original nunca se modifica.</p>

<h3 style="color:#004A87;">Botones y casillas</h3>
<table cellpadding="6" cellspacing="0" width="100%">
<tr><td width="30%"><b>Carpeta de PDF…</b></td>
<td>Selecciona la carpeta donde están todos los PDF de soporte de los pagos a validar.</td></tr>
<tr><td><b>Excel GF-16…</b></td>
<td>Selecciona el archivo Excel original con la Relación de Facturas a validar.</td></tr>
<tr><td><b>OCR si el PDF es escaneado</b></td>
<td>Si un PDF no trae texto seleccionable (por ejemplo, una factura escaneada), la app lo lee con
reconocimiento óptico de caracteres (Tesseract) en vez de dejarlo en blanco. Recomendado dejarla activa.</td></tr>
<tr><td><b>LLM local (Ollama)</b></td>
<td>Si una factura tiene un formato distinto al estándar DIAN y la extracción automática no logra leer
todos sus campos, se usa un modelo de lenguaje <b>instalado en este computador</b> (Ollama) solo para
leer esos campos puntuales — nunca decide si algo "coincide o no": esa comparación siempre es numérica
y determinista. La lista desplegable solo muestra modelos de la familia <b>qwen</b> instalados.</td></tr>
<tr><td><b>Validar</b></td>
<td>Pide dónde guardar la copia del Excel y ejecuta todo el proceso: lee los PDF, los compara contra
cada fila del Excel y llena la tabla de resultados en pantalla con los mismos colores que tendrá el
archivo generado.</td></tr>
<tr><td><b>Abrir Excel validado</b></td>
<td>Abre, con la aplicación de hojas de cálculo del sistema, el Excel ya generado y marcado.</td></tr>
<tr><td><b>Ayuda</b></td>
<td>Muestra esta ventana.</td></tr>
</table>

<h3 style="color:#004A87;">Colores de la tabla y del Excel generado</h3>
<table cellpadding="6" cellspacing="0" width="100%">
<tr><td bgcolor="#{COLORES[OK]}" width="90"><b>Verde</b></td>
<td>El dato digitado en el Excel coincide con lo que dice el PDF soporte.</td></tr>
<tr><td bgcolor="#{COLORES[DIFF]}"><b>Amarillo</b></td>
<td>El dato <b>no coincide</b> con el PDF. Pase el cursor sobre la celda (o mire la columna
"Observaciones") para ver qué valor trae el documento.</td></tr>
<tr><td bgcolor="#{COLORES[NA]}"><b>Gris</b></td>
<td>No se pudo verificar: falta el documento correspondiente en la carpeta de PDF (por ejemplo,
no hay Comprobante de Egreso para validar la Fecha de Pago).</td></tr>
<tr><td bgcolor="#{COLORES['nuevo']}"><b>Azul</b></td>
<td>Factura que aparece en los PDF pero no está digitada en el Excel. Se agrega, con este color,
en la hoja nueva <b>"Por agregar"</b> del archivo generado, con una sugerencia de qué datos usar.</td></tr>
</table>

<h3 style="color:#004A87;">Hojas que se agregan al Excel generado</h3>
<p>
<b>IV 2026</b> (la hoja original) — con cada celda coloreada y la columna <b>K "Observaciones"</b>
indicando, documento por documento, qué falta o qué no coincide.<br>
<b>Por agregar</b> — facturas encontradas en los PDF que no están en la relación.<br>
<b>Resumen</b> — leyenda de colores y conteos totales de la validación.
</p>
"""


class Ayuda(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Ayuda — Validador GF-16")
        self.resize(760, 640)
        v = QVBoxLayout(self)
        if ESCUDO.exists():
            logo = QLabel()
            logo.setPixmap(QPixmap(str(ESCUDO)).scaledToHeight(70))
            v.addWidget(logo)
        texto = QTextBrowser()
        texto.setHtml(HTML)
        texto.setOpenExternalLinks(True)
        v.addWidget(texto)
        cerrar = QPushButton("Cerrar")
        cerrar.setFixedWidth(120)
        cerrar.clicked.connect(self.accept)
        v.addWidget(cerrar)
