"""Lectura de PDF: capa de texto (PyMuPDF) con OCR (Tesseract) como respaldo por página."""
from dataclasses import dataclass

import pymupdf

# Muchos PDF escaneados traen perfiles de color o recursos dañados: MuPDF los lee bien pero
# llena la consola de avisos ("cmsOpenProfileFromMem failed"...). No afectan el texto.
try:
    pymupdf.TOOLS.mupdf_display_errors(False)
    pymupdf.TOOLS.mupdf_display_warnings(False)
except Exception:
    pass

MIN_CHARS = 40


@dataclass
class Page:
    num: int
    text: str
    ocr: bool = False

    @property
    def vacia(self) -> bool:
        return len(self.text.strip()) < MIN_CHARS


_TESS_OK = False


def configurar_tesseract():
    """Ubica tesseract: el que viene dentro del portable (carpeta «tesseract» junto al .exe), la variable
    TESSERACT_CMD, la instalación estándar de Windows o, si no, el que esté en el PATH."""
    global _TESS_OK
    if _TESS_OK:
        return
    import os
    import sys
    from pathlib import Path

    import pytesseract

    exe = "tesseract.exe" if os.name == "nt" else "tesseract"
    bases = []
    if getattr(sys, "frozen", False):
        bases += [Path(sys.executable).parent, Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))]
    bases.append(Path(__file__).resolve().parent.parent)
    candidatos = [Path(os.environ["TESSERACT_CMD"])] if os.environ.get("TESSERACT_CMD") else []
    candidatos += [b / "tesseract" / exe for b in bases]
    if os.name == "nt":
        candidatos += [Path(os.environ.get(v, "")) / "Tesseract-OCR" / exe
                       for v in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA") if os.environ.get(v)]
    for c in candidatos:
        if c.is_file():
            pytesseract.pytesseract.tesseract_cmd = str(c)
            if (c.parent / "tessdata").is_dir():
                os.environ["TESSDATA_PREFIX"] = str(c.parent / "tessdata")
            break
    _TESS_OK = True


def _ocr(page) -> str:
    import io

    import pytesseract
    from PIL import Image

    configurar_tesseract()

    pix = page.get_pixmap(dpi=220)
    img = Image.open(io.BytesIO(pix.tobytes("png")))
    return pytesseract.image_to_string(img, lang="spa+eng")


def read_pdf(path, use_ocr: bool = True, min_chars: int = MIN_CHARS) -> list[Page]:
    pages = []
    with pymupdf.open(path) as doc:
        for i, p in enumerate(doc, 1):
            text = p.get_text("text", sort=True)
            ocr = False
            if use_ocr and len(text.strip()) < min_chars:
                try:
                    text, ocr = _ocr(p), True
                except Exception:  # tesseract no instalado / imagen corrupta
                    pass
            pages.append(Page(i, text, ocr))
    return pages


def ocr_paginas(path, pages: list[Page], nums: list[int]) -> int:
    """Pasa por OCR solo las páginas indicadas (las que no traen texto). Devuelve cuántas se leyeron."""
    hechas = 0
    with pymupdf.open(path) as doc:
        for n in nums:
            pg = pages[n - 1]
            if not pg.vacia or pg.ocr:
                continue
            try:
                pg.text, pg.ocr = _ocr(doc[n - 1]), True
                hechas += 1
            except Exception:
                return hechas  # sin tesseract: no tiene sentido seguir intentando
    return hechas
