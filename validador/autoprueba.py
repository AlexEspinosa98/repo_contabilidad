"""Autoprueba del programa instalado / portable:  ValidadorGF16.exe --autoprueba [REPORTE.txt]

Comprueba, sin tocar datos reales, que todo lo necesario funciona en este computador:
plantillas, Excel, Tesseract (con idioma español), una lectura OCR real, el procesamiento en
paralelo dentro del ejecutable y la ventana. Escribe un reporte y termina con código 0 si todo pasó.
"""
import os
import sys
import time
import traceback
from pathlib import Path


def _cuadrado(x):  # debe estar a nivel de módulo para el ProcessPoolExecutor
    return x * x


def _plantillas():
    import openpyxl

    from .indice import PLANTILLA
    from .relacion import PLANTILLA_GF16
    for p in (PLANTILLA_GF16, PLANTILLA):
        openpyxl.load_workbook(p)
    return f"{PLANTILLA_GF16.name}, {PLANTILLA.name}"


def _tesseract():
    import pytesseract

    from .pdf_reader import configurar_tesseract
    configurar_tesseract()
    v = pytesseract.get_tesseract_version()
    langs = pytesseract.get_languages(config="")
    if "spa" not in langs:
        raise RuntimeError(f"falta el idioma español (spa); hay: {langs}")
    return f"v{v} en {pytesseract.pytesseract.tesseract_cmd} · idiomas: {', '.join(sorted(langs))}"


def _ocr():
    import pymupdf

    from .pdf_reader import _ocr as ocr
    doc = pymupdf.open()
    pg = doc.new_page()
    pg.insert_text((60, 120), "FACTURA ELECTRONICA DE VENTA", fontsize=22)
    pg.insert_text((60, 170), "Numero de Factura: FE-98765", fontsize=22)
    txt = ocr(pg)
    if "98765" not in txt:
        raise RuntimeError(f"el OCR no leyó el texto de prueba: {txt!r}")
    return "texto de prueba leído correctamente"


def _paralelo():
    from concurrent.futures import ProcessPoolExecutor
    with ProcessPoolExecutor(max_workers=2) as ex:
        r = list(ex.map(_cuadrado, range(6)))
    if r != [0, 1, 4, 9, 16, 25]:
        raise RuntimeError(r)
    return "2 procesos OK"


def _ventana():
    from PyQt5.QtWidgets import QApplication

    from .gui import Ventana
    app = QApplication.instance() or QApplication(sys.argv[:1])
    v = Ventana()
    v.show()
    app.processEvents()
    ok = v.isVisible()
    v.close()
    if not ok:
        raise RuntimeError("la ventana no se mostró")
    return "ventana principal creada"


PRUEBAS = [("Plantillas Excel", _plantillas), ("Tesseract OCR", _tesseract), ("Lectura OCR", _ocr),
           ("Procesamiento en paralelo", _paralelo), ("Interfaz gráfica", _ventana)]


def ejecutar(reporte: Path | None = None) -> int:
    base = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path.cwd()
    reporte = Path(reporte) if reporte else base / "autoprueba.txt"
    lineas = [f"Autoprueba Validador GF-16 · {time.strftime('%Y-%m-%d %H:%M:%S')}",
              f"Ejecutable: {sys.executable}", f"Sistema: {sys.platform} · Python {sys.version.split()[0]}", ""]
    fallas = 0
    for nombre, f in PRUEBAS:
        try:
            lineas.append(f"[OK]    {nombre}: {f()}")
        except Exception as e:
            fallas += 1
            lineas.append(f"[FALLA] {nombre}: {type(e).__name__}: {e}")
            lineas.append("        " + traceback.format_exc().strip().replace("\n", "\n        "))
    lineas += ["", "RESULTADO: " + ("TODO FUNCIONA" if not fallas else f"{fallas} PRUEBA(S) FALLARON")]
    texto = "\n".join(lineas)
    reporte.write_text(texto, encoding="utf-8")
    if sys.stdout:
        print(texto)
    return 1 if fallas else 0
