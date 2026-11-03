"""Recorre la carpeta de PDF y arma un 'caso' por Obligación Presupuestal."""
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from .extractors import (Egreso, Factura, Obligacion, extract_egreso, extract_factura,
                         extract_op, segment)
from .llm_fallback import extraer_factura
from .pdf_reader import read_pdf

NAME_RE = re.compile(r"^\s*(\d+)\s*\.\s*(\d+)\s+(.+?)\.pdf$", re.I)


@dataclass
class Caso:
    archivo: str
    seq: int | None = None          # prefijo "1." del nombre => columna "No."
    op_nombre: int | None = None
    ops: list[Obligacion] = field(default_factory=list)
    egresos: list[Egreso] = field(default_factory=list)
    facturas: list[Factura] = field(default_factory=list)
    tipos: list[str] = field(default_factory=list)
    errores: list[str] = field(default_factory=list)

    @property
    def op(self) -> int | None:
        return (self.ops[0].numero if self.ops and self.ops[0].numero else None) or self.op_nombre


def procesar_pdf(path: Path, ocr=True, modelo_llm: str | None = None) -> Caso:
    m = NAME_RE.match(path.name)
    caso = Caso(archivo=path.name, seq=int(m[1]) if m else None, op_nombre=int(m[2]) if m else None)
    try:
        pages = read_pdf(path, use_ocr=ocr)
    except Exception as e:
        caso.errores.append(f"No se pudo abrir el PDF: {e}")
        return caso
    for seg in segment(pages):
        caso.tipos.append(seg.tipo)
        if seg.tipo == "OP":
            caso.ops.append(extract_op(seg))
        elif seg.tipo == "EGRESO":
            caso.egresos.append(extract_egreso(seg))
        elif seg.tipo == "FACTURA":
            f = extract_factura(seg)
            if not f.completa() and modelo_llm:
                try:
                    f = extraer_factura(f, seg.text, modelo_llm)
                except Exception as e:
                    caso.errores.append(f"LLM no pudo leer factura (pág. {f.pages[0]}): {e}")
            caso.facturas.append(f)
    return caso


def procesar_carpeta(carpeta: Path, ocr=True, modelo_llm=None,
                     progreso: Callable[[int, int, str], None] | None = None) -> dict[int, Caso]:
    pdfs = sorted(carpeta.glob("*.pdf"))
    casos: dict[int, Caso] = {}
    for i, pdf in enumerate(pdfs, 1):
        if progreso:
            progreso(i, len(pdfs), pdf.name)
        c = procesar_pdf(pdf, ocr, modelo_llm)
        if c.op is not None:
            casos[c.op] = c
    return casos
