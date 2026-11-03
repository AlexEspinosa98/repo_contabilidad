"""Lectura de PDF: capa de texto (PyMuPDF) con OCR (Tesseract) como respaldo por página."""
from dataclasses import dataclass

import pymupdf


@dataclass
class Page:
    num: int
    text: str
    ocr: bool = False


def _ocr(page) -> str:
    import io

    import pytesseract
    from PIL import Image

    pix = page.get_pixmap(dpi=220)
    img = Image.open(io.BytesIO(pix.tobytes("png")))
    return pytesseract.image_to_string(img, lang="spa+eng")


def read_pdf(path, use_ocr: bool = True, min_chars: int = 40) -> list[Page]:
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
