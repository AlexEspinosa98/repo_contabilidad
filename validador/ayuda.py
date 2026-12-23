"""Diálogo de ayuda: qué hace cada botón, casilla y color de la interfaz."""
from PyQt5.QtGui import QPixmap
from PyQt5.QtWidgets import QDialog, QLabel, QPushButton, QTextBrowser, QVBoxLayout

from .excel_io import COLORES
from .marca import DORADO, ESCUDO
from .validator import DIFF, NA, OK

HTML = f"""
<h2 style="color:#004A87;">Ayuda — Validador GF-16</h2>
<p>Esta aplicación toma el paquete de PDF de la recuperación de IVA (Obligación Presupuestal + factura +
comprobante de egreso de cada pago) y produce, en la carpeta de salida, <b>tres archivos</b>:</p>
<ul>
<li><b>… - MARCADO.xlsx</b>: la Relación de Facturas GF-16 con cada celda coloreada, un comentario con la
fuente del dato, la columna <b>K "Observaciones"</b> y la columna <b>L "CUFE"</b> (clic = consulta de la
factura en la DIAN). Es la versión para <b>revisar</b>.</li>
<li><b>… - CORREGIDO.xlsx</b>: la misma relación en el formato oficial, limpia, con los datos de los PDF.
Es la versión para <b>radicar</b>.</li>
<li><b>GD-FXX FORMATO DE INDICE ELECTRÓNICO ….xlsx</b>: el índice del expediente (un renglón por documento,
con páginas, tamaño y fechas) y la hoja <b>"Control documental"</b>: por cada OP, qué documentos están,
qué falta y si el IVA de las facturas cuadra con la "Devolución de IVA" de la OP.</li>
</ul>
<p>Los archivos de origen nunca se modifican.</p>

<h3 style="color:#004A87;">Dos formas de trabajo</h3>
<p><b>Sin Excel</b> (recomendado para un paquete nuevo): la relación se <b>arma desde los PDF</b>.<br>
<b>Con un Excel GF-16 ya digitado</b>: se <b>valida</b> fila por fila contra los PDF; el MARCADO muestra
qué no coincide y el CORREGIDO trae esos valores reemplazados por los del PDF y las facturas faltantes agregadas.</p>

<h3 style="color:#004A87;">Botones y casillas</h3>
<table cellpadding="6" cellspacing="0" width="100%">
<tr><td width="30%"><b>Carpeta de PDF…</b></td>
<td>La carpeta del paquete. Si tiene las subcarpetas <b>OP</b> y <b>EGRESO</b> (p. ej. "IA RECUPERACION DE IVA"),
cada comprobante de egreso se asocia a su OP por el número de OP que trae el propio comprobante.
También sirve una carpeta con un PDF por OP que ya incluya el egreso.</td></tr>
<tr><td><b>Excel GF-16… / Quitar</b></td>
<td>Opcional. Un GF-16 ya digitado para validarlo. "Quitar" vuelve al modo de armar la relación desde los PDF.</td></tr>
<tr><td><b>Carpeta de salida…</b></td>
<td>Dónde guardar los tres archivos. Por defecto, la carpeta del paquete.</td></tr>
<tr><td><b>Bimestre</b></td>
<td>Se detecta solo a partir de las fechas de pago (p. ej. pagos de septiembre → V bimestre). Escriba otro
(ej. <i>V 2026</i>) si necesita forzarlo.</td></tr>
<tr><td><b>Enlace SharePoint</b></td>
<td>Opcional: se escribe en la columna Observaciones del índice electrónico.</td></tr>
<tr><td><b>OCR si el PDF es escaneado</b></td>
<td>Solo para los paquetes cuya factura no se pudo leer, pasa por reconocimiento óptico (Tesseract) las
páginas escaneadas. Recomendado dejarla activa.</td></tr>
<tr><td><b>Generar Índice Electrónico</b></td>
<td>Crea el formato GD-FXX del expediente con la hoja "Control documental".</td></tr>
<tr><td><b>LLM local (Ollama)</b></td>
<td>Para facturas con formato distinto al estándar DIAN: un modelo instalado <b>en este computador</b> lee
solo los campos que faltan. Nunca decide si algo cuadra: esa comparación siempre es numérica.</td></tr>
<tr><td><b>Procesar paquete</b></td>
<td>Lee todos los PDF, arma/valida la relación y guarda los archivos. Las pestañas muestran la relación,
el control documental por OP y las alertas del paquete.</td></tr>
<tr><td><b>Abrir MARCADO / CORREGIDO / ÍNDICE / carpeta</b></td>
<td>Abren los archivos generados.</td></tr>
</table>

<h3 style="color:#004A87;">Colores</h3>
<table cellpadding="6" cellspacing="0" width="100%">
<tr><td bgcolor="#{COLORES[OK]}" width="90"><b>Verde</b></td>
<td>Dato leído directamente del documento soporte (o que coincide con él, al validar un Excel).</td></tr>
<tr><td bgcolor="#{COLORES[DIFF]}"><b>Amarillo</b></td>
<td><b>Revisar</b>: el dato no coincide con el PDF, o se calculó (total − base), o se tomó de la OP porque la
factura no era legible, o el IVA de las facturas no cuadra con la OP. El comentario de la celda dice cuál.</td></tr>
<tr><td bgcolor="#{COLORES[NA]}"><b>Gris</b></td>
<td>No se pudo leer o falta el documento (p. ej. no hay comprobante de egreso: no hay Fecha de Pago).</td></tr>
<tr><td bgcolor="#{COLORES['nuevo']}"><b>Azul</b></td>
<td>Solo al validar un Excel: factura que está en los PDF pero no en el Excel (hoja "Por agregar").</td></tr>
</table>

<h3 style="color:#004A87;">Alertas que revisa automáticamente</h3>
<ul>
<li>Comprobantes de egreso cuya OP no tiene paquete en la carpeta (falta la OP y la factura).</li>
<li>Egresos con el consecutivo de una OP pero que pagan otra (archivo cruzado o mal nombrado), y números de OP con dígitos transpuestos.</li>
<li>OP sin comprobante de egreso, OP con varios egresos, nombre de archivo con un número de OP distinto al del documento.</li>
<li>IVA de las facturas distinto a la "Devolución de IVA" de la OP; facturas anexas que no cita la OP; facturas con IVA 0.</li>
<li>Fecha de expedición posterior a la fecha de pago; valor de la transacción + IVA distinto al total.</li>
</ul>
"""


class Ayuda(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Ayuda — Validador GF-16")
        self.resize(820, 720)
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
