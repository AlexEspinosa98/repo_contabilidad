"""Genera docs/Manual de usuario - Validador GF-16.pdf con capturas reales de la app."""
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (BaseDocTemplate, Frame, Image, NextPageTemplate, PageBreak,
                                PageTemplate, Paragraph, Spacer, Table, TableStyle)
from reportlab.lib.styles import ParagraphStyle

AZUL, AZUL_OSC, DORADO, GRIS = colors.HexColor("#004A87"), colors.HexColor("#003A6B"), colors.HexColor("#C08E2D"), colors.HexColor("#F2F4F7")
ROOT = Path(__file__).parent.parent
ASSETS = ROOT / "validador" / "assets"
SHOTS = Path("/tmp/shots")
OUT = ROOT / "docs" / "Manual de usuario - Validador GF-16.pdf"

h1 = ParagraphStyle("h1", fontName="Helvetica-Bold", fontSize=18, textColor=AZUL, spaceAfter=10)
h2 = ParagraphStyle("h2", fontName="Helvetica-Bold", fontSize=13, textColor=AZUL, spaceBefore=14, spaceAfter=6)
body = ParagraphStyle("body", fontName="Helvetica", fontSize=10, leading=14, textColor=colors.HexColor("#2B2B2B"))
cover_t = ParagraphStyle("covt", fontName="Helvetica-Bold", fontSize=26, textColor=colors.white, alignment=1, leading=32)
cover_s = ParagraphStyle("covs", fontName="Helvetica", fontSize=14, textColor=colors.HexColor("#D7E4F2"), alignment=1)


def header_footer(canvas, doc):
    canvas.saveState()
    canvas.setFillColor(AZUL)
    canvas.rect(0, LETTER[1] - 1.3 * cm, LETTER[0], 1.3 * cm, fill=1, stroke=0)
    canvas.setFillColor(colors.white)
    canvas.setFont("Helvetica-Bold", 10)
    canvas.drawString(1.5 * cm, LETTER[1] - 0.9 * cm, "Validador GF-16 — Universidad del Magdalena")
    canvas.setFillColor(colors.HexColor("#6B7686"))
    canvas.setFont("Helvetica", 8)
    canvas.drawRightString(LETTER[0] - 1.5 * cm, 0.8 * cm, f"Página {doc.page}")
    canvas.restoreState()


def cover(canvas, doc):
    canvas.saveState()
    canvas.setFillColor(AZUL)
    canvas.rect(0, 0, LETTER[0], LETTER[1], fill=1, stroke=0)
    canvas.drawImage(str(ASSETS / "escudo_blanco.png"), LETTER[0] / 2 - 2.2 * cm, LETTER[1] - 8 * cm,
                      width=4.4 * cm, height=4.4 * cm, mask="auto")
    canvas.setFillColor(DORADO)
    canvas.rect(0, LETTER[1] / 2 - 2.6 * cm, LETTER[0], 0.12 * cm, fill=1, stroke=0)
    canvas.restoreState()


def img(path, w):
    r = ImageReader(str(path))
    iw, ih = r.getSize()
    return Image(str(path), width=w, height=w * ih / iw)


def boton(nombre, desc):
    return Table([[Paragraph(f"<b>{nombre}</b>", body), Paragraph(desc, body)]],
                 colWidths=[4.3 * cm, 12.2 * cm],
                 style=TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"),
                                   ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
                                   ("LINEBELOW", (0, 0), (-1, -1), 0.4, colors.HexColor("#E3E8EE"))]))


def color_fila(hexcolor, nombre, desc):
    sw = Table([[""]], colWidths=[1.6 * cm], rowHeights=[0.6 * cm],
               style=TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#" + hexcolor)),
                                 ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#999999"))]))
    return Table([[sw, Paragraph(f"<b>{nombre}</b>", body), Paragraph(desc, body)]],
                 colWidths=[1.8 * cm, 2.6 * cm, 12.1 * cm],
                 style=TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]))


story = []

# ---- portada
story.append(Spacer(1, 10 * cm))
story.append(Paragraph("Validador GF-16", cover_t))
story.append(Spacer(1, 6))
story.append(Paragraph("Relación de Facturas — Devolución de IVA", cover_s))
story.append(Spacer(1, 4))
story.append(Paragraph("Manual de usuario", cover_s))
story.append(NextPageTemplate("normal"))
story.append(PageBreak())

# ---- intro
story.append(Paragraph("¿Qué hace esta aplicación?", h1))
story.append(Paragraph(
    "El Validador GF-16 compara, fila por fila, el Excel de Relación de Facturas (formato GF-16) contra los "
    "PDF soporte de cada pago: Obligación Presupuestal, Factura electrónica y Comprobante de Egreso. "
    "Genera una <b>copia nueva</b> del Excel — el archivo original nunca se modifica — marcada con colores, "
    "más una columna de observaciones y una hoja con las facturas que aparecen en los PDF pero no están "
    "digitadas en el Excel.", body))
story.append(Spacer(1, 10))
story.append(img(SHOTS / "1_inicio.png", 16.5 * cm))

# ---- botones
story.append(Paragraph("Botones y casillas de la interfaz", h2))
for n, d in [
    ("Carpeta de PDF…", "Selecciona la carpeta donde están todos los PDF de soporte de los pagos a validar."),
    ("Excel GF-16…", "Selecciona el archivo Excel original con la Relación de Facturas a validar."),
    ("OCR si el PDF es escaneado", "Si un PDF no trae texto seleccionable (p. ej. una factura escaneada), la app lo lee con "
     "reconocimiento óptico de caracteres (Tesseract) en vez de dejarlo en blanco. Se recomienda dejarla activa."),
    ("LLM local (Ollama)", "Si una factura tiene un formato distinto al estándar DIAN y la extracción automática no logra "
     "leer todos sus campos, se usa un modelo de lenguaje instalado en este computador (Ollama) solo para leer esos campos "
     "puntuales. Nunca decide si algo &quot;coincide o no&quot;: esa comparación siempre es numérica y determinista."),
    ("Validar", "Pide dónde guardar la copia del Excel y ejecuta todo el proceso: lee los PDF, los compara contra cada "
     "fila del Excel y llena la tabla de resultados en pantalla con los mismos colores que tendrá el archivo generado."),
    ("Abrir Excel validado", "Abre, con la aplicación de hojas de cálculo del sistema, el Excel ya generado y marcado."),
    ("Ayuda", "Abre esta misma explicación dentro de la aplicación, en cualquier momento."),
]:
    story.append(boton(n, d))

story.append(PageBreak())

# ---- colores
story.append(Paragraph("Indicadores de color", h2))
story.append(Paragraph(
    "Cada celda de la tabla (en pantalla y en el Excel generado) se colorea según el resultado de la comparación "
    "contra los PDF:", body))
story.append(Spacer(1, 6))
for c, n, d in [
    ("C6EFCE", "Verde", "El dato digitado en el Excel coincide con lo que dice el PDF soporte."),
    ("FFEB84", "Amarillo", "El dato no coincide con el PDF. La celda trae un comentario con el valor correcto y la "
     "columna &quot;Observaciones&quot; explica en qué documento y página se verificó."),
    ("D9D9D9", "Gris", "No se pudo verificar: falta el documento correspondiente en la carpeta de PDF (por ejemplo, "
     "no hay Comprobante de Egreso para validar la Fecha de Pago)."),
    ("BDD7EE", "Azul", "Factura que aparece en los PDF pero no está digitada en el Excel. Se agrega, con este color, "
     "en la hoja nueva &quot;Por agregar&quot;, con los datos leídos del PDF como sugerencia."),
]:
    story.append(color_fila(c, n, d))

story.append(Spacer(1, 10))
story.append(Paragraph("Resultado en pantalla", h2))
story.append(img(SHOTS / "2_resultados.png", 16.5 * cm))

story.append(PageBreak())
story.append(Paragraph("Ventana de ayuda", h2))
story.append(Paragraph("Accesible en todo momento con el botón dorado «Ayuda» en la esquina superior derecha.", body))
story.append(Spacer(1, 8))
story.append(img(SHOTS / "3_ayuda.png", 11 * cm))
story.append(Spacer(1, 10))
story.append(img(SHOTS / "4_ayuda_colores.png", 11 * cm))

story.append(PageBreak())
story.append(Paragraph("Hojas del Excel generado", h2))
story.append(Paragraph(
    "<b>IV 2026</b> (la hoja original) — cada celda coloreada y la columna K &quot;Observaciones&quot; con el "
    "detalle de qué falta o no coincide, documento por documento.<br/><br/>"
    "<b>Por agregar</b> — facturas encontradas en los PDF que no están en la relación.<br/><br/>"
    "<b>Resumen</b> — leyenda de colores y conteos totales de la validación.", body))
story.append(Spacer(1, 10))
story.append(img(SHOTS / "5_excel_resultado.png", 16.5 * cm))

story.append(Spacer(1, 14))
story.append(Paragraph("Cómo se ejecuta", h2))
story.append(Paragraph(
    "Desde una terminal, en la carpeta del proyecto: <font face='Courier'>.venv/bin/python -m validador</font> "
    "abre esta interfaz. También puede usarse por línea de comandos: "
    "<font face='Courier'>python -m validador CARPETA EXCEL --llm qwen2.5:3b</font>.", body))

doc = BaseDocTemplate(str(OUT), pagesize=LETTER,
                      leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=1.5 * cm, bottomMargin=1.3 * cm)
frame_cover = Frame(0, 0, LETTER[0], LETTER[1], id="cover")
frame_normal = Frame(1.5 * cm, 1.3 * cm, LETTER[0] - 3 * cm, LETTER[1] - 3 * cm, id="normal")
doc.addPageTemplates([
    PageTemplate(id="cover", frames=[frame_cover], onPage=cover),
    PageTemplate(id="normal", frames=[frame_normal], onPage=header_footer),
])
doc.build(story)
print("Generado:", OUT)
