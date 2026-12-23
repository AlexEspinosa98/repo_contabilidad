"""Toma las capturas del manual usando la interfaz real (sin pantalla) y los Excel generados.

Uso (desde la raíz del repo):
    .venv/bin/python scripts/capturas_manual.py "IA RECUPERACION DE IVA"

1. Abre la ventana, selecciona la carpeta y pulsa «Procesar paquete» (mismo camino que un clic real:
   hilo Worker + procesos en paralelo).
2. Captura cada paso y cada pestaña, y la ventana de Ayuda.
3. Convierte los Excel generados a imagen con LibreOffice (soffice) para mostrarlos en el manual.
Las imágenes quedan en docs/capturas/.
"""
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
SHOTS = ROOT / "docs" / "capturas"


def capturas_interfaz(carpeta: Path, salida: Path):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PyQt5.QtCore import QTimer
    from PyQt5.QtWidgets import QApplication, QFileDialog, QTextBrowser

    from validador.ayuda import Ayuda
    from validador.gui import Ventana

    app = QApplication(sys.argv)
    v = Ventana()
    v.resize(1440, 900)
    v.show()
    app.processEvents()
    shot = lambda w, n: (app.processEvents(), w.grab().save(str(SHOTS / n)))  # noqa: E731

    shot(v, "01_inicio.png")

    QFileDialog.getExistingDirectory = staticmethod(lambda *a, **k: str(carpeta))
    v.pick_carpeta()
    QFileDialog.getExistingDirectory = staticmethod(lambda *a, **k: str(salida))
    v.pick_salida()
    shot(v, "02_carpeta.png")

    estado = {"medio": False, "t0": None}

    def progreso(i, n, _s):
        if not estado["medio"] and i >= n // 2:
            estado["medio"] = True
            QTimer.singleShot(0, lambda: shot(v, "03_procesando.png"))

    def listo(_res):
        def fotos():
            v.tabs.setCurrentIndex(0)
            shot(v, "04_relacion.png")
            t = v.tabla
            for i in range(t.rowCount()):  # una fila con factura ilegible (armada con datos de la OP)
                if t.item(i, 2) and t.item(i, 2).text() == "49805":
                    t.scrollToItem(t.item(i, 0), t.PositionAtTop)
                    t.selectRow(i)
                    t.horizontalScrollBar().setValue(t.horizontalScrollBar().maximum())
                    break
            shot(v, "05_relacion_ilegible.png")
            t.clearSelection()
            v.tabs.setCurrentIndex(1)
            shot(v, "06_control.png")
            v.tabs.setCurrentIndex(2)
            shot(v, "07_alertas.png")
            a = Ayuda(v)
            a.show()
            shot(a, "08_ayuda.png")
            tb = a.findChild(QTextBrowser)
            tb.verticalScrollBar().setValue(tb.verticalScrollBar().maximum())
            shot(a, "09_ayuda_colores.png")
            a.close()
            app.quit()
        QTimer.singleShot(300, fotos)

    def error(m):
        print("ERROR en el proceso:", m)
        app.exit(1)

    v.procesar()
    v.w.progreso.connect(progreso)
    v.w.listo.connect(listo)
    v.w.error.connect(error)
    codigo = app.exec_()
    if codigo:
        sys.exit(codigo)
    return v.res


# --------------------------------------------------------------------------- Excel -> imagen
def _a_png(xlsx: Path, nombre: str, paginas=(0,), zoom=2.0, recortar_pie=False):
    import pymupdf
    from PIL import Image, ImageChops
    tmp = Path(tempfile.mkdtemp())
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(xlsx)],
                   check=True, capture_output=True)
    doc = pymupdf.open(next(tmp.glob("*.pdf")))
    for k, p in enumerate(paginas):
        pix = doc[p].get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
        out = SHOTS / (nombre if len(paginas) == 1 else nombre.replace(".png", f"_{k + 1}.png"))
        pix.save(str(out))
        im = Image.open(out).convert("RGB")
        if recortar_pie:  # quita el pie de página (código del formato / número de página)
            im = im.crop((0, 0, im.width, int(im.height * 0.93)))
        bbox = ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox()
        if bbox:
            m = 20
            im.crop((max(0, bbox[0] - m), max(0, bbox[1] - m), min(im.width, bbox[2] + m),
                     min(im.height, bbox[3] + m))).save(out)
    shutil.rmtree(tmp)


def _solo_hoja(origen: Path, hoja, area=None, titulos=None, horizontal=True, ocultar="", anchos=None,
               sin_titulos=False) -> Path:
    import openpyxl
    wb = openpyxl.load_workbook(origen)
    ws = wb[hoja] if isinstance(hoja, str) else wb.worksheets[hoja]
    for otra in list(wb.worksheets):
        if otra is not ws:
            wb.remove(otra)
    for col in ocultar:
        ws.column_dimensions[col].hidden = True
    for col, w in (anchos or {}).items():
        ws.column_dimensions[col].width = w
    if area:
        ws.print_area = area
    if titulos:
        ws.print_title_rows = titulos
    if sin_titulos:  # la plantilla repite las filas 1-6 en cada página
        ws._print_rows = None
    ws.page_setup.orientation = "landscape" if horizontal else "portrait"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.auto_filter.ref = None
    dst = Path(tempfile.mkdtemp()) / (origen.stem[:40] + ".xlsx")
    wb.save(dst)
    return dst


def capturas_excel(res):
    import openpyxl
    marcado, corregido, indice = Path(res["salida"]), Path(res["corregido"]), Path(res["indice"])
    ws = openpyxl.load_workbook(marcado).worksheets[0]
    fila = next((r for r in range(7, ws.max_row) if ws.cell(r, 3).value == 49805), 20)
    ult = max(fila + 3, 20)
    _a_png(_solo_hoja(marcado, 0, f"A1:J{ult}"), "10_marcado.png", zoom=3.0, recortar_pie=True)
    _a_png(_solo_hoja(marcado, 0, f"A6:L{ult}", ocultar="ABEFGHIJ", anchos={"K": 75, "L": 42},
                      sin_titulos=True),
           "11_marcado_obs.png", zoom=3.0, recortar_pie=True)
    _a_png(_solo_hoja(marcado, "Resumen", horizontal=False), "12_marcado_resumen.png")
    _a_png(_solo_hoja(marcado, "Alertas del paquete", "A1:D14"), "13_marcado_alertas.png")
    _a_png(corregido, "14_corregido.png", recortar_pie=True)
    _a_png(_solo_hoja(indice, 0, horizontal=False), "15_indice.png")
    _a_png(_solo_hoja(indice, "Control documental", "A1:P11", ocultar="DE"), "16_control_documental.png", zoom=3.0)


if __name__ == "__main__":
    carpeta = Path(sys.argv[1] if len(sys.argv) > 1 else ROOT / "IA RECUPERACION DE IVA").resolve()
    salida = carpeta / "SALIDA"
    salida.mkdir(exist_ok=True)
    SHOTS.mkdir(parents=True, exist_ok=True)
    res = capturas_interfaz(carpeta, salida)
    print(res["resumen"])
    capturas_excel(res)
    print("Capturas en", SHOTS)
