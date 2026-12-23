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


CUFE_PRUEBA = "ab12" * 24  # 96 caracteres hexadecimales


def _paquete_ficticio(carpeta: Path):
    """Paquete inventado (no contiene datos reales): una OP con su factura y su comprobante de egreso."""
    import pymupdf

    def pdf(ruta: Path, paginas: list[str]):
        ruta.parent.mkdir(parents=True, exist_ok=True)
        doc = pymupdf.open()
        for texto in paginas:
            doc.new_page().insert_text((50, 60), texto, fontsize=10)
        doc.save(ruta)

    pdf(carpeta / "OP" / "1. 99999 PROVEEDOR DE PRUEBA SAS.pdf", [
        "OBLIGACION PRESUPUESTAL\nNUMERO: 99999\nFECHA: 01/09/2026\n"
        "A FAVOR DE: 900123456-1 PROVEEDOR DE PRUEBA SAS\nVALOR: 1190000.00\n"
        "CONCEPTO: PAGO FACTURA No. FP-1\nIMPUTACION\n13841301 Devolucion de IVA 190000.00",
        "FACTURA ELECTRONICA DE VENTA\nNumero de Factura: FP-1\nFecha de Emision: 25/08/2026\n"
        "Datos del Emisor\nRazon Social: PROVEEDOR DE PRUEBA SAS\nNit del Emisor: 900123456-1\n"
        "Total Bruto Factura 1000000.00\nIVA IVA 190000.00\nTotal factura (=) 1190000.00\n"
        f"CUFE:\n{CUFE_PRUEBA[:48]}\n{CUFE_PRUEBA[48:]}"])  # partido en 2 líneas para que quepa en la página
    pdf(carpeta / "EGRESO" / "1.pdf", [
        "COMPROBANTE EGRESO No: 50001\nFECHA: 02/09/2026\nCEDULA O NIT: 900123456\nOP 99999\nTOTAL 1190000.00"])


def _proceso_completo():
    import tempfile

    from .service import ejecutar as procesar
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        _paquete_ficticio(tmp / "paquete")
        res = procesar(tmp / "paquete", salida=tmp / "salida", ocr=False)
        for k in ("salida", "corregido", "indice"):
            if not res.get(k) or not Path(res[k]).exists():
                raise RuntimeError(f"no se generó el archivo «{k}»")
        regs = res["registros"]
        if len(regs) != 1:
            raise RuntimeError(f"se esperaba 1 factura y salieron {len(regs)}")
        r = regs[0]
        if r.valores.get("I") != 190000 or r.valores.get("D") != "FP-1" or r.cufe != CUFE_PRUEBA:
            raise RuntimeError(f"valores leídos incorrectos: {r.valores} CUFE={r.cufe}")
        if not r.valores.get("B"):
            raise RuntimeError("no se asoció el comprobante de egreso")
    return "paquete de prueba → MARCADO, CORREGIDO e ÍNDICE generados; factura, IVA, CUFE y egreso correctos"


PRUEBAS = [("Plantillas Excel", _plantillas), ("Tesseract OCR", _tesseract), ("Lectura OCR", _ocr),
           ("Procesamiento en paralelo", _paralelo), ("Interfaz gráfica", _ventana),
           ("Proceso completo (paquete de prueba ficticio)", _proceso_completo)]


def ejecutar(reporte: Path | None = None) -> int:
    import faulthandler

    base = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path.cwd()
    reporte = Path(reporte) if reporte else base / "autoprueba.txt"
    f = open(reporte, "w", encoding="utf-8", buffering=1)  # se escribe línea a línea: si algo se cae, queda el rastro

    def linea(t=""):
        f.write(t + "\n")
        f.flush()
        if sys.stdout:
            print(t, flush=True)

    faulthandler.enable(file=f)  # un cierre abrupto (error nativo) también deja su traza en el reporte
    linea(f"Autoprueba Validador GF-16 · {time.strftime('%Y-%m-%d %H:%M:%S')}")
    linea(f"Ejecutable: {sys.executable}")
    linea(f"Sistema: {sys.platform} · Python {sys.version.split()[0]}")
    linea()
    fallas = 0
    for nombre, prueba in PRUEBAS:
        linea(f"...     {nombre}")
        try:
            linea(f"[OK]    {nombre}: {prueba()}")
        except BaseException as e:  # incluye SystemExit
            fallas += 1
            linea(f"[FALLA] {nombre}: {type(e).__name__}: {e}")
            linea("        " + traceback.format_exc().strip().replace("\n", "\n        "))
    linea()
    linea("RESULTADO: " + ("TODO FUNCIONA" if not fallas else f"{fallas} PRUEBA(S) FALLARON"))
    faulthandler.disable()
    f.close()
    return 1 if fallas else 0
