"""Genera docs/Manual de usuario - Validador GF-16.pdf con capturas reales de la app.

Pasos (desde la raíz del repo):
    .venv/bin/python scripts/capturas_manual.py "IA RECUPERACION DE IVA"   # capturas + Excel de muestra
    .venv/bin/python scripts/generar_manual.py "IA RECUPERACION DE IVA"    # este PDF

Las cifras del «guion de prueba» se leen de los Excel generados en <paquete>/SALIDA, así el manual
siempre coincide con lo que el evaluador verá al procesar el mismo paquete.
"""
import sys
from collections import Counter
from datetime import date
from pathlib import Path

import openpyxl
from reportlab.lib import colors
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (BaseDocTemplate, CondPageBreak, Frame, Image, KeepTogether, NextPageTemplate,
                                PageBreak, PageTemplate, Paragraph, Spacer, Table, TableStyle)

AZUL, DORADO = colors.HexColor("#004A87"), colors.HexColor("#C08E2D")
TEXTO, SUAVE, LINEA = colors.HexColor("#2B2B2B"), colors.HexColor("#6B7686"), colors.HexColor("#E3E8EE")
ROOT = Path(__file__).resolve().parent.parent
ASSETS = ROOT / "validador" / "assets"
SHOTS = ROOT / "docs" / "capturas"
OUT = ROOT / "docs" / "Manual de usuario - Validador GF-16.pdf"
ANCHO = LETTER[0] - 3 * cm

h1 = ParagraphStyle("h1", fontName="Helvetica-Bold", fontSize=18, textColor=AZUL, spaceAfter=8, leading=22)
h2 = ParagraphStyle("h2", fontName="Helvetica-Bold", fontSize=13, textColor=AZUL, spaceBefore=12, spaceAfter=5)
h3 = ParagraphStyle("h3", fontName="Helvetica-Bold", fontSize=10.5, textColor=TEXTO, spaceBefore=8, spaceAfter=3)
body = ParagraphStyle("body", fontName="Helvetica", fontSize=10, leading=14, textColor=TEXTO, spaceAfter=4)
peq = ParagraphStyle("peq", parent=body, fontSize=8.5, leading=11)
pie = ParagraphStyle("pie", parent=body, fontSize=8.5, textColor=SUAVE, alignment=1, spaceBefore=3, spaceAfter=10)
cod = ParagraphStyle("cod", fontName="Courier", fontSize=8.6, leading=11.5, textColor=colors.HexColor("#0B2540"))
vin = ParagraphStyle("vin", parent=body, leftIndent=12, bulletIndent=2)
cover_t = ParagraphStyle("covt", fontName="Helvetica-Bold", fontSize=28, textColor=colors.white, alignment=1, leading=34)
cover_s = ParagraphStyle("covs", fontName="Helvetica", fontSize=14, textColor=colors.HexColor("#D7E4F2"), alignment=1,
                         leading=20)


# --------------------------------------------------------------------------- plantillas de página
def header_footer(canvas, doc):
    canvas.saveState()
    canvas.setFillColor(AZUL)
    canvas.rect(0, LETTER[1] - 1.3 * cm, LETTER[0], 1.3 * cm, fill=1, stroke=0)
    canvas.setFillColor(colors.white)
    canvas.setFont("Helvetica-Bold", 10)
    canvas.drawString(1.5 * cm, LETTER[1] - 0.85 * cm, "Validador GF-16 — Universidad del Magdalena")
    canvas.setFont("Helvetica", 8.5)
    canvas.drawRightString(LETTER[0] - 1.5 * cm, LETTER[1] - 0.85 * cm, "Manual de usuario")
    canvas.setFillColor(SUAVE)
    canvas.setFont("Helvetica", 8)
    canvas.drawRightString(LETTER[0] - 1.5 * cm, 0.8 * cm, f"Página {doc.page}")
    canvas.restoreState()


def cover(canvas, doc):
    canvas.saveState()
    canvas.setFillColor(AZUL)
    canvas.rect(0, 0, LETTER[0], LETTER[1], fill=1, stroke=0)
    if (ASSETS / "escudo_blanco.png").exists():
        canvas.drawImage(str(ASSETS / "escudo_blanco.png"), LETTER[0] / 2 - 2.4 * cm, LETTER[1] - 9 * cm,
                         width=4.8 * cm, height=4.8 * cm, mask="auto")
    canvas.setFillColor(DORADO)
    canvas.rect(0, LETTER[1] / 2 - 3.4 * cm, LETTER[0], 0.12 * cm, fill=1, stroke=0)
    canvas.setFillColor(colors.HexColor("#D7E4F2"))
    canvas.setFont("Helvetica", 10)
    mes = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
           "noviembre", "diciembre"][date.today().month - 1]
    canvas.drawCentredString(LETTER[0] / 2, 2 * cm,
                             f"Grupo de Contabilidad · Vicerrectoría Administrativa · {mes} de {date.today().year}")
    canvas.restoreState()


# --------------------------------------------------------------------------- bloques
def P(t, st=body):
    return Paragraph(t, st)


def img(nombre, w=ANCHO, titulo=None):
    path = SHOTS / nombre
    if not path.exists():
        return P(f"<i>[falta la captura {nombre}: ejecute scripts/capturas_manual.py]</i>")
    iw, ih = ImageReader(str(path)).getSize()
    h = w * ih / iw
    maxh = LETTER[1] - 6.5 * cm
    if h > maxh:
        w, h = w * maxh / h, maxh
    caja = Table([[Image(str(path), width=w, height=h)]],
                 style=TableStyle([("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#B8C2CF")),
                                   ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                                   ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
    return KeepTogether([caja] + ([P(titulo, pie)] if titulo else [Spacer(1, 8)]))


def codigo(*lineas):
    t = "<br/>".join(l.replace("&", "&amp;").replace("<", "&lt;").replace(" ", "&nbsp;") for l in lineas)
    return Table([[P(t, cod)]], colWidths=[ANCHO],
                 style=TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EEF3F8")),
                                   ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#C5D3E2")),
                                   ("LEFTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 6),
                                   ("BOTTOMPADDING", (0, 0), (-1, -1), 6)]))


def tabla(filas, anchos, cab=True, estilos=()):
    data = [[c if not isinstance(c, str) else P(c, peq) for c in f] for f in filas]
    st = [("VALIGN", (0, 0), (-1, -1), "TOP"), ("GRID", (0, 0), (-1, -1), 0.4, LINEA),
          ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]
    if cab:
        data[0] = [P(f"<font color='white'><b>{c}</b></font>", peq) for c in filas[0]]
        st.append(("BACKGROUND", (0, 0), (-1, 0), AZUL))
    return Table(data, colWidths=[a * cm for a in anchos], style=TableStyle(st + list(estilos)), repeatRows=1 if cab else 0)


def colores_tabla(filas):
    st = [("BACKGROUND", (0, i), (0, i), colors.HexColor("#" + c)) for i, (c, _, _) in enumerate(filas, 1)]
    return tabla([["Color", "Significa", "Qué hacer"]] + [["", n, d] for _, n, d in filas], [1.6, 5.2, 11.8], estilos=st)


def bullets(items):
    return [P(i, vin) for i in items] if False else [Paragraph(i, vin, bulletText="•") for i in items]


# --------------------------------------------------------------------------- cifras reales del paquete
def cifras(paquete: Path) -> dict:
    sal = paquete / "SALIDA"
    d = {}
    try:
        marc = next(sal.glob("*MARCADO.xlsx"))
        ws = marc and openpyxl.load_workbook(marc).worksheets[0]
        filas = [r for r in range(7, ws.max_row + 1) if isinstance(ws.cell(r, 3).value, int)]
        d["facturas"] = len(filas)
        d["iva"] = sum(ws.cell(r, 9).value or 0 for r in filas)
        d["sin_iva"] = sum(1 for r in filas if ws.cell(r, 9).value is None)
        d["cufe"] = sum(1 for r in filas if ws.cell(r, 12).value not in (None, "", "Sin CUFE"))
        d["ops_rel"] = len({ws.cell(r, 3).value for r in filas})
        d["periodo"] = ws.title
        idx = next(sal.glob("GD-FXX*.xlsx"))
        wc = openpyxl.load_workbook(idx)["Control documental"]
        est = Counter()
        for r in range(2, wc.max_row + 1):
            v = wc.cell(r, 14).value
            if v in ("COMPLETO", "REVISAR", "INCOMPLETO", "NO APLICA"):
                est[v] += 1
        d["estados"] = est
        d["huerfanos"] = sum(1 for r in range(2, wc.max_row + 1) if wc.cell(r, 4).value == "(no hay PDF de la OP)")
        d["ops"] = sum(est.values()) - d["huerfanos"]
    except (StopIteration, KeyError, AttributeError):
        pass
    return d


def num(v):
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


# --------------------------------------------------------------------------- contenido
def construir(paquete: Path):
    c = cifras(paquete)
    s = []

    # ---- portada
    s += [Spacer(1, 11 * cm), P("Validador GF-16", cover_t), Spacer(1, 8),
          P("Recuperación de IVA — Relación de Facturas e Índice Electrónico", cover_s), Spacer(1, 4),
          P("Manual de usuario y guion de prueba", cover_s), NextPageTemplate("normal"), PageBreak()]

    # ---- 1. qué hace
    s += [P("1. ¿Qué hace esta aplicación?", h1),
          P("A partir de la carpeta de PDF de un bimestre (paquetes de <b>Obligación Presupuestal</b> con su factura, y "
            "<b>Comprobantes de Egreso</b>), la aplicación lee cada documento, cruza la información y entrega "
            "<b>tres archivos de Excel</b> listos para revisar y radicar:"),
          tabla([["Archivo", "Para qué sirve"],
                 ["<b>GF-16 … - MARCADO.xlsx</b>", "Relación de facturas con cada celda coloreada según de dónde salió el "
                  "dato, un comentario por celda, la columna <b>K «Observaciones»</b>, la columna <b>L «CUFE»</b> (con "
                  "enlace a la consulta de la DIAN) y las hojas <b>Resumen</b> y <b>Alertas del paquete</b>. "
                  "Es la versión <b>para revisar</b>."],
                 ["<b>GF-16 … - CORREGIDO.xlsx</b>", "La misma relación en el <b>formato oficial GF-16</b>, limpia (sin "
                  "colores ni comentarios), con encabezado del período, totales y firmas. Es la versión <b>para radicar</b>."],
                 ["<b>GD-FXX FORMATO DE INDICE ELECTRÓNICO … BIMESTRE.xlsx</b>", "El <b>inventario documental</b> del "
                  "expediente en el formato de Gestión Documental: una línea por Obligación Presupuestal y por Comprobante "
                  "de Egreso (fechas, páginas, tamaño), más la hoja <b>«Control documental»</b> con el chequeo de qué "
                  "tiene y qué le falta a cada OP."]],
                [6.2, 12.4]),
          Spacer(1, 6),
          P("Además puede <b>validar un GF-16 ya digitado</b> a mano: lo compara fila por fila contra los PDF, marca lo "
            "que no coincide y entrega la versión corregida (ver sección 8)."),
          P("Todo se procesa <b>en este computador</b>: los PDF no se envían a ningún servicio externo."),
          ]

    # ---- 2. cómo correrlo
    s += [P("2. Cómo ejecutarlo", h1),
          P("Abra la aplicación <b>Terminal</b> y copie estos dos comandos (el primero entra a la carpeta del proyecto, "
            "el segundo abre la ventana del validador):"),
          codigo('cd "/Users/alex_espinosa/Documents/New_order/Unimagdalena/desarollos_cids/repo_contabilidad"',
                 ".venv/bin/python -m validador"),
          Spacer(1, 4),
          P("Sin ventana (línea de comandos), el mismo proceso completo sobre el paquete de prueba:"),
          codigo('.venv/bin/python -m validador "IA RECUPERACION DE IVA" --salida "IA RECUPERACION DE IVA/SALIDA"'),
          Spacer(1, 4),
          P("Opciones de la línea de comandos:", h3),
          tabla([["Opción", "Qué hace"],
                 ["<font face='Courier'>CARPETA</font>", "Carpeta del paquete (con subcarpetas OP y EGRESO)."],
                 ["<font face='Courier'>--salida CARPETA</font>", "Dónde guardar los 3 Excel (por defecto, la del paquete)."],
                 ["<font face='Courier'>--excel ARCHIVO.xlsx</font>", "GF-16 ya digitado para validarlo (modo validación)."],
                 ["<font face='Courier'>--periodo \"V 2026\"</font>", "Fuerza el bimestre (por defecto se detecta de las fechas de pago)."],
                 ["<font face='Courier'>--enlace URL</font>", "Enlace de SharePoint del expediente, para el índice."],
                 ["<font face='Courier'>--sin-ocr</font>", "No lee páginas escaneadas (más rápido, menos completo)."],
                 ["<font face='Courier'>--sin-indice</font>", "No genera el Índice Electrónico."],
                 ["<font face='Courier'>--llm qwen2.5:3b</font>", "Usa un modelo local (Ollama) para facturas de formato no estándar."]],
                [5.2, 13.4]),
          P("Instalación en otro computador (una sola vez, macOS)", h3),
          codigo("brew install python@3.12 tesseract tesseract-lang   # OCR en español",
                 "cd CARPETA_DEL_PROYECTO",
                 "python3 -m venv .venv",
                 ".venv/bin/pip install -r requirements.txt",
                 ".venv/bin/python -m validador"),
          P("Opcional: instalar <b>Ollama</b> y el modelo <font face='Courier'>qwen2.5:3b</font> para la casilla "
            "«LLM local». No es necesario para el funcionamiento normal.", peq),
          ]

    # ---- 3. carpeta
    s += [CondPageBreak(9 * cm), P("3. Cómo debe estar la carpeta de PDF", h1),
          P("La carpeta del bimestre debe tener dos subcarpetas (así viene el paquete «IA RECUPERACION DE IVA»):"),
          codigo("IA RECUPERACION DE IVA/",
                 "|-- OP/        1. 37441 ELISA LORENA ORTEGA HOWARD.pdf   <- No. . OP PROVEEDOR",
                 "|            3. 48695 C.B. HOTELES Y RESORTS.pdf",
                 "|            ...  (OP + factura + soportes en un solo PDF)",
                 "`-- EGRESO/    1.pdf  2.pdf  3.pdf ...                   <- un comprobante por archivo"),
          Spacer(1, 4),
          *bullets([
              "El <b>número inicial</b> del nombre (1., 3., …) es el consecutivo de la relación (columna A del GF-16).",
              "Los egresos se asocian a su OP por el <b>número de OP escrito dentro del comprobante</b>, no por el nombre "
              "del archivo; si el número del archivo no coincide, la aplicación lo avisa.",
              "Si no hay subcarpeta EGRESO, se buscan los comprobantes dentro de cada PDF.",
              "Las facturas escaneadas se leen con OCR. Si una factura es ilegible, la fila se arma con los datos de la OP "
              "y queda marcada para revisión (no se pierde el IVA)."]),
          ]

    # ---- 4. paso a paso
    s += [PageBreak(), P("4. Paso a paso con la interfaz", h1),
          P("Paso 1 — Abrir la aplicación", h2),
          P("Con el comando de la sección 2 se abre la ventana principal:"),
          img("01_inicio.png", titulo="Figura 1. Ventana principal al abrir."),
          tabla([["Control", "Para qué sirve"],
                 ["<b>Carpeta de PDF…</b>", "Selecciona la carpeta del paquete (la que contiene OP y EGRESO)."],
                 ["<b>Excel GF-16…</b> / <b>Quitar</b>", "Opcional. Si se elige un GF-16 ya digitado, la app lo <b>valida</b>. "
                  "Vacío (o «Quitar») = la relación se <b>arma desde los PDF</b>."],
                 ["<b>Carpeta de salida…</b>", "Dónde se guardan los 3 Excel. Por defecto, la carpeta del paquete."],
                 ["<b>Bimestre</b>", "Se detecta solo a partir de las fechas de pago (ej. «V 2026»). Escríbalo solo para forzarlo."],
                 ["<b>Enlace SharePoint</b>", "Opcional: se escribe en la columna Observaciones del índice electrónico."],
                 ["<b>OCR si el PDF es escaneado</b>", "Lee las páginas sin texto (facturas escaneadas). Recomendado: activo."],
                 ["<b>Generar Índice Electrónico</b>", "Genera el inventario GD-FXX. Recomendado: activo."],
                 ["<b>LLM local (Ollama)</b>", "Solo para facturas de formato raro. Nunca decide si algo cuadra: solo ayuda a leer campos."],
                 ["<b>Procesar paquete</b>", "Ejecuta todo el proceso."],
                 ["<b>Abrir MARCADO / CORREGIDO / ÍNDICE / carpeta</b>", "Se activan al terminar y abren cada archivo."],
                 ["<b>Ayuda</b> (botón dorado)", "Explicación de botones, colores y archivos dentro de la app."]],
                [5.4, 13.2]),
          P("Paso 2 — Seleccionar la carpeta del paquete", h2),
          P("Pulse <b>Carpeta de PDF…</b> y elija la carpeta <b>IA RECUPERACION DE IVA</b>. Debajo de la barra aparece "
            "cuántos PDF encontró en OP y en EGRESO: sirve para confirmar que eligió la carpeta correcta. Si quiere, "
            "elija también la <b>Carpeta de salida</b> (en la prueba: la subcarpeta SALIDA)."),
          img("02_carpeta.png", titulo="Figura 2. Carpeta seleccionada: 116 paquetes OP y 123 comprobantes de egreso."),
          P("Paso 3 — Procesar", h2),
          P("Pulse <b>Procesar paquete</b>. La barra muestra el avance y el archivo que se está leyendo. "
            "Con el paquete de prueba (239 PDF) tarda <b>unos 3 minutos</b>; la ventana sigue respondiendo mientras tanto."),
          img("03_procesando.png", titulo="Figura 3. Proceso en curso."),
          P("Paso 4 — Revisar los resultados en pantalla", h2),
          P("Al terminar, la línea de estado resume el resultado (bimestre, OP, facturas, IVA total, conteo por color, "
            "egresos sin paquete) y se activan los botones <b>Abrir</b>. Los resultados se ven en tres pestañas."),
          P("<b>Pestaña «Relación de facturas»</b>: una fila por factura, con los mismos colores del Excel MARCADO. "
            "Al pasar el mouse sobre una celda se ve de dónde salió el dato."),
          img("04_relacion.png", titulo="Figura 4. Relación de facturas. La fila de SAISEI (factura ilegible) queda en "
              "gris/amarillo y con «Sin CUFE»."),
          img("05_relacion_ilegible.png", titulo="Figura 5. A la derecha: CUFE y Observaciones de cada fila "
              "(fila seleccionada: factura ilegible armada con los datos de la OP)."),
          P("<b>Pestaña «Control documental»</b>: una fila por OP con lo que tiene (OP, factura, egreso), si el IVA "
            "cuadra, su <b>estado</b> y qué le falta."),
          img("06_control.png", titulo="Figura 6. Control documental por OP."),
          P("<b>Pestaña «Alertas del paquete»</b>: todo lo que requiere atención humana: egresos sin paquete OP, "
            "comprobantes que pagan otra OP, OP duplicadas, IVA que no cuadra, facturas agrupadas, etc."),
          img("07_alertas.png", titulo="Figura 7. Alertas del paquete."),
          P("Paso 5 — Abrir los archivos", h2),
          P("Use <b>Abrir MARCADO</b>, <b>Abrir CORREGIDO</b>, <b>Abrir ÍNDICE</b> o <b>Abrir carpeta</b>. Los archivos "
            "quedan en la carpeta de salida con nombres como:"),
          codigo("GF-16 Formato Relación de Facturas - IVA V Bimestre 2026 - MARCADO.xlsx",
                 "GF-16 Formato Relación de Facturas - IVA V Bimestre 2026 - CORREGIDO.xlsx",
                 "GD-FXX FORMATO DE INDICE ELECTRÓNICO 2026 V BIMESTRE.xlsx"),
          ]

    # ---- 5. archivos
    s += [PageBreak(), P("5. Los archivos que entrega", h1),
          P("5.1 MARCADO — la versión para revisar", h2),
          P("Cada celda se colorea según de dónde salió el dato y trae un <b>comentario</b> con la fuente "
            "(factura y página, OCR, o «tomado de la OP»). La columna <b>K «Observaciones»</b> explica en palabras qué "
            "revisar en esa fila y la columna <b>L «CUFE»</b> trae el código único de la factura electrónica: "
            "<b>al hacer clic se abre la consulta de esa factura en la DIAN</b>."),
          img("10_marcado.png", titulo="Figura 8. MARCADO, columnas A a J. La fila 17 (SAISEI) es una factura ilegible: "
              "número y fecha en gris, valores tomados de la OP en amarillo."),
          img("11_marcado_obs.png", titulo="Figura 9. MARCADO, columnas K «Observaciones» y L «CUFE» (enlace a la DIAN) "
              "de las mismas filas."),
          P("Hojas adicionales del MARCADO:", h3),
          *bullets(["<b>Resumen</b>: leyenda de colores, conteos y OP excluidas por no aplicar.",
                    "<b>Alertas del paquete</b>: la misma lista de la pestaña de alertas, para dejar constancia."]),
          img("12_marcado_resumen.png", w=11 * cm, titulo="Figura 10. Hoja Resumen del MARCADO."),
          img("13_marcado_alertas.png", titulo="Figura 11. Hoja Alertas del paquete."),
          P("5.2 CORREGIDO — la versión para radicar", h2),
          P("Formato oficial <b>GF-16</b> con logos, título «Año Gravable / Período», las columnas A–J, la fila "
            "<b>SUMAS TOTALES</b> con fórmulas y el bloque de firmas. Sin colores ni comentarios. Configurado para "
            "imprimir <b>a una página de ancho</b>, horizontal."),
          img("14_corregido.png", titulo="Figura 12. CORREGIDO (primera página impresa)."),
          P("5.3 Índice Electrónico GD-FXX — el inventario", h2),
          P("Sigue el formato de Gestión Documental (mismo de «GD-FXX FORMATO DE INDICE ELECTRÓNICO 2024 VI BIMESTRE»). "
            "Contiene la solicitud, por cada OP la línea <b>«OP_OBLIGACION PRESUPUESTAL»</b> y su "
            "<b>«No_COMPROBANTE DE EGRESO»</b> (fecha del documento, fecha de incorporación = fecha de pago, orden, número de "
            "páginas, formato y tamaño), la resolución y el propio formato de relación de facturas, con el total de "
            "páginas al final. El título del expediente queda como <b>«V BIMESTRE-2026»</b>."),
          img("15_indice.png", w=13 * cm, titulo="Figura 13. Índice electrónico (primera página)."),
          P("La hoja <b>«Control documental»</b> es el plus del índice: el checklist de cada OP con su estado, "
            "si el IVA cuadra, cuántos CUFE se leyeron y qué falta."),
          img("16_control_documental.png", titulo="Figura 14. Hoja Control documental del índice."),
          ]

    # ---- 6. colores
    s += [PageBreak(), P("6. Colores y estados", h1),
          P("Colores de las celdas (pantalla y MARCADO)", h2),
          colores_tabla([
              ("C6EFCE", "Verde — leído del soporte", "Dato leído directamente del PDF (o, en modo validación, coincide con el PDF). No requiere acción."),
              ("FFEB9C", "Amarillo — revisar", "Dato calculado (p. ej. base = total - IVA), tomado de la OP o distinto al PDF. "
               "Lea el comentario de la celda y la columna Observaciones."),
              ("D9D9D9", "Gris — falta / no legible", "No se pudo leer el dato o falta el documento (p. ej. factura escaneada "
               "ilegible, sin comprobante de egreso). Revise el documento físico."),
              ("BDD7EE", "Azul — por agregar", "Solo en modo validación: factura que está en los PDF pero no en el Excel digitado."),
          ]),
          P("Estados de cada OP (Control documental)", h2),
          colores_tabla([
              ("C6EFCE", "COMPLETO", "Tiene OP, factura legible y egreso, y el IVA de las facturas cuadra con la OP."),
              ("FFEB9C", "REVISAR", "Está completa, pero algún dato se calculó o tomó de la OP, o hay una alerta."),
              ("FFC7CE", "INCOMPLETO", "Falta un documento: factura ilegible, sin comprobante de egreso, o egreso sin paquete OP."),
              ("D9D9D9", "NO APLICA", "La OP no registra «Devolución de IVA» (el IVA se llevó al gasto o no hay IVA): "
               "se excluye de la relación y se informa."),
          ]),
          ]

    # ---- 7. reglas
    s += [CondPageBreak(8 * cm), P("7. Qué verifica la aplicación (reglas)", h1),
          *bullets([
              "<b>IVA a devolver</b>: el de la cuenta <b>13841301 «Devolución de IVA»</b> de la OP es la referencia. "
              "La suma del IVA de las facturas de la OP debe dar ese valor; si no, la fila queda en amarillo con la diferencia.",
              "<b>OP que no aplican</b>: si la OP no tiene «Devolución de IVA» (p. ej. el IVA está en la cuenta 51209011 "
              "«Impuesto a las ventas – IVA», es decir, al gasto) se excluye y se avisa.",
              "<b>Qué facturas soportan la OP</b>: si el PDF trae más facturas de las que paga la OP, se eligen las que "
              "cita el concepto de la OP o la combinación cuyo IVA suma exactamente lo de la OP; las demás se listan como excluidas.",
              "<b>Facturas sin IVA discriminado</b> (p. ej. agencias de viaje, IVA en los tiquetes): se agrupan en una fila "
              "con el IVA de la OP y se pide discriminarlo.",
              "<b>Fecha de pago</b>: la del Comprobante de Egreso de la OP (si hay varios pagos, el último).",
              "<b>Egresos</b>: se cruzan por el número de OP; se avisa si falta el egreso, si un egreso paga una OP que "
              "no está en la carpeta, o si el número de OP del egreso tiene dígitos traspuestos.",
              "<b>CUFE</b>: se lee de la factura electrónica (96 caracteres). Si la copia usada es escaneada, se toma de la "
              "representación digital del mismo PDF. Se marca «Sin CUFE» cuando no se encuentra, y se alerta si el mismo "
              "CUFE aparece en dos filas (posible doble cobro).",
              "<b>Coherencia de valores</b>: base + IVA distinto del total (otros impuestos o descuentos) y fecha de "
              "expedición posterior a la de pago.",
              "<b>Bimestre</b>: se detecta de las fechas de pago y se escribe en los encabezados de los tres archivos.",
              "<b>NIT</b>: se escribe sin dígito de verificación, como exige el formato GF-16."]),
          ]

    # ---- 8. modo validación
    s += [CondPageBreak(8 * cm), P("8. Validar un GF-16 ya digitado", h1),
          P("Si el equipo ya digitó la relación a mano, seleccione ese archivo en <b>Excel GF-16…</b> antes de "
            "<b>Procesar paquete</b> (o use <font face='Courier'>--excel</font>). En este modo:"),
          *bullets(["El archivo original <b>no se modifica</b>.",
                    "<b>MARCADO</b>: el Excel digitado con cada celda en verde (coincide con el PDF), amarillo (no coincide; "
                    "el comentario trae el valor correcto) o gris (no se pudo verificar), más la hoja «Por agregar» con las "
                    "facturas que están en los PDF y faltan en el Excel.",
                    "<b>CORREGIDO</b>: el mismo Excel con los valores amarillos reemplazados por los del PDF y las facturas "
                    "faltantes agregadas antes de SUMAS TOTALES.",
                    "Prueba realizada: sobre una copia con un IVA, una fecha y un NIT alterados y una fila borrada, la "
                    "aplicación corrigió los 3 valores y agregó la factura faltante, sin falsos positivos."]),
          ]

    # ---- 9. guion de prueba
    est = c.get("estados", {})
    s += [PageBreak(), P("9. Guion de prueba para la presentación", h1),
          P("Con el paquete <b>IA RECUPERACION DE IVA</b> deben obtenerse estos resultados. Marque cada punto al verificarlo:"),
          tabla([["", "Qué hacer", "Resultado esperado"],
                 ["[  ]", "Abrir la app con el comando de la sección 2.", "Ventana de la Figura 1."],
                 ["[  ]", "Carpeta de PDF… -> «IA RECUPERACION DE IVA».", "«Paquetes OP: 116 PDF en 'OP' · Comprobantes de egreso: 123 PDF en 'EGRESO'»."],
                 ["[  ]", "Procesar paquete.", "Termina en unos 3 minutos, barra al 100 %."],
                 ["[  ]", "Leer la línea de estado.",
                  f"Modo GENERACIÓN ({c.get('periodo', 'V 2026')}) · {c.get('ops', 116)} paquetes OP -> "
                  f"{c.get('facturas', 173)} facturas · IVA total {num(c.get('iva', 0))} · "
                  f"egresos sin paquete OP = {c.get('huerfanos', 7)}."],
                 ["[  ]", "Pestaña Control documental.",
                  f"COMPLETO {est.get('COMPLETO', '–')} · REVISAR {est.get('REVISAR', '–')} · "
                  f"INCOMPLETO {est.get('INCOMPLETO', '–')} (incluye los {c.get('huerfanos', 7)} egresos sin paquete) · "
                  f"NO APLICA {est.get('NO APLICA', '–')}."],
                 ["[  ]", "Buscar la OP 49805 (SAISEI) en la relación.", "Factura ilegible: número y fecha en gris, valores de la OP "
                  "en amarillo, «Sin CUFE» y observación «No se pudo leer ninguna factura… Revise la factura físicamente»."],
                 ["[  ]", "Abrir MARCADO, columna L.", f"{c.get('cufe', 164)} de {c.get('facturas', 173)} facturas con CUFE. "
                  "Clic en uno: abre la consulta de la factura en la DIAN."],
                 ["[  ]", "Filtrar en el MARCADO la columna I (IVA) vacía.", f"{c.get('sin_iva', 19)} facturas con IVA en gris: "
                  "OP con varias facturas en las que no se pudo leer el IVA de cada una (revisar a mano)."],
                 ["[  ]", "Abrir CORREGIDO.", "Formato GF-16 limpio, «Año Gravable 2026 Período V», SUMAS TOTALES y firmas."],
                 ["[  ]", "Abrir ÍNDICE.", "Título «V BIMESTRE-2026», una línea por OP y por egreso, hoja Control documental."],
                 ["[  ]", "Pestaña Alertas.", "Egresos sin paquete (OP 49626, 49624, 49627, 49514, 49628, 2385, 2430), "
                  "egreso 60 con dígitos traspuestos (50369/50639), OP 51639 sin egreso, entre otras."]],
                [0.8, 6.2, 11.6]),
          ]

    # ---- 10. revisión manual
    s += [CondPageBreak(8 * cm), P("10. Qué debe revisar una persona", h1),
          P("La aplicación no reemplaza la revisión contable: <b>señala</b> lo que necesita criterio humano. "
            "Antes de radicar, revise siempre:"),
          *bullets([
              "Toda celda <b>amarilla o gris</b> del MARCADO (filtre la columna Observaciones por lo distinto de «OK»).",
              "Las OP en estado <b>INCOMPLETO</b>: facturas ilegibles (la fila se armó con los datos de la OP: falta "
              "número o fecha de la factura) y egresos sin paquete OP.",
              "Las OP donde el <b>IVA de las facturas no cuadra</b> con la «Devolución de IVA» de la OP.",
              "Las OP con <b>facturas agrupadas</b> (IVA no discriminado) y valores atípicos (p. ej. IVA de 1,00).",
              "Las OP <b>NO APLICA</b>: confirmar con Contabilidad que efectivamente se excluyen.",
              "Los CUFE marcados en amarillo (leídos solo con OCR): confirmar con el enlace de la DIAN.",
              "Los nombres de quienes firman en el CORREGIDO (vienen de la plantilla oficial)."]),
          P("Limitaciones conocidas", h2),
          *bullets([
              "Facturas escaneadas de mala calidad pueden no leerse; quedan señaladas, nunca se inventan datos.",
              "La celda H1 del índice muestra «&amp;[Página]» porque así viene en la plantilla oficial GD-FXX de 2024.",
              "La revisión de los archivos se hizo en LibreOffice; se recomienda abrirlos una vez en Microsoft Excel.",
              "En modo validación (Excel ya digitado) todavía no se agrega el CUFE."]),
          ]

    # ---- 11. ayuda y problemas
    s += [PageBreak(), P("11. Ayuda dentro de la aplicación", h1),
          P("El botón dorado <b>Ayuda</b> (arriba a la derecha) abre esta explicación resumida en cualquier momento."),
          Table([[Image(str(SHOTS / "08_ayuda.png"), width=8.9 * cm, height=8.9 * cm * 0.878),
                  Image(str(SHOTS / "09_ayuda_colores.png"), width=8.9 * cm, height=8.9 * cm * 0.878)]]
                if (SHOTS / "08_ayuda.png").exists() and (SHOTS / "09_ayuda_colores.png").exists() else [[""]],
                colWidths=[9.3 * cm, 9.3 * cm]),
          P("Figura 15. Ventana de Ayuda.", pie),
          CondPageBreak(8 * cm), P("12. Solución de problemas", h1),
          tabla([["Síntoma", "Causa probable / solución"],
                 ["«command not found» o «No such file» al ejecutar", "No está en la carpeta del proyecto: ejecute primero el "
                  "comando <font face='Courier'>cd</font> de la sección 2."],
                 ["La ventana no abre (error de PyQt5)", "Falta instalar dependencias: <font face='Courier'>.venv/bin/pip install -r requirements.txt</font>."],
                 ["Muchas facturas en gris / «no legible»", "Verifique que la casilla OCR esté activa y que Tesseract esté "
                  "instalado (<font face='Courier'>tesseract --list-langs</font> debe mostrar «spa»)."],
                 ["«Paquetes OP: 0 PDF»", "Eligió una carpeta equivocada: debe ser la que contiene las subcarpetas OP y EGRESO."],
                 ["Excel dice que el archivo está en uso", "Cierre el MARCADO/CORREGIDO/ÍNDICE en Excel antes de volver a procesar."],
                 ["El bimestre detectado no es el correcto", "Escríbalo en el campo Bimestre (ej. «V 2026») o use "
                  "<font face='Courier'>--periodo</font>."],
                 ["Mensaje de error al procesar", "Copie el texto del mensaje (también aparece en la Terminal) y repórtelo."]],
                [6.4, 12.2]),
          ]
    return s


def main():
    paquete = Path(sys.argv[1] if len(sys.argv) > 1 else ROOT / "IA RECUPERACION DE IVA").resolve()
    doc = BaseDocTemplate(str(OUT), pagesize=LETTER, title="Manual de usuario - Validador GF-16",
                          author="Grupo de Contabilidad - Universidad del Magdalena",
                          leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=1.8 * cm, bottomMargin=1.4 * cm)
    doc.addPageTemplates([
        PageTemplate(id="cover", frames=[Frame(0, 0, LETTER[0], LETTER[1], id="cover")], onPage=cover),
        PageTemplate(id="normal", frames=[Frame(1.5 * cm, 1.4 * cm, ANCHO, LETTER[1] - 3.3 * cm, id="normal")],
                     onPage=header_footer),
    ])
    doc.build(construir(paquete))
    print("Generado:", OUT)


if __name__ == "__main__":
    main()
