"""Clasificación de páginas y extracción de campos (reglas deterministas)."""
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date

from .pdf_reader import Page

DATE = r"(\d{2}/\d{2}/\d{4})"


def parse_money(s: str | None) -> float | None:
    """Acepta '1.680.672,27', '1680672.27' y '2,000,000.00'."""
    if not s:
        return None
    s = re.sub(r"[^\d.,]", "", s)
    if not s:
        return None
    last = max(s.rfind("."), s.rfind(","))
    if last == -1:
        return float(s)
    frac = s[last + 1:]
    whole = re.sub(r"[.,]", "", s[:last]) or "0"
    if len(frac) in (1, 2):
        return float(f"{whole}.{frac}")
    return float(re.sub(r"[.,]", "", s))


def parse_date(s: str | None) -> date | None:
    m = re.fullmatch(r"(\d{2})/(\d{2})/(\d{4})", (s or "").strip())
    if not m:
        return None
    try:
        return date(int(m[3]), int(m[2]), int(m[1]))
    except ValueError:
        return None


def norm_text(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return " ".join(re.sub(r"[^A-Z0-9 ]", " ", s.upper()).split())


def norm_id(s) -> str:
    """Normaliza número de factura / NIT: solo alfanuméricos en mayúscula."""
    if isinstance(s, float) and s.is_integer():
        s = int(s)
    return re.sub(r"[^A-Z0-9]", "", str(s or "").upper())


def _m(pattern, text, flags=re.I, group=1):
    m = re.search(pattern, text, flags)
    return m.group(group).strip() if m else None


# --------------------------------------------------------------------------- modelos
@dataclass
class Obligacion:
    pages: list[int]
    numero: int | None = None
    fecha: date | None = None
    nit: str | None = None
    beneficiario: str | None = None
    valor: float | None = None
    iva_devolucion: float | None = None
    concepto_facturas: list[str] = field(default_factory=list)


@dataclass
class Egreso:
    pages: list[int]
    numero: str | None = None
    fecha: date | None = None
    op: int | None = None


@dataclass
class Factura:
    pages: list[int]
    numero: str | None = None
    fecha: date | None = None
    nit: str | None = None
    razon_social: str | None = None
    base: float | None = None
    iva: float | None = None
    total: float | None = None
    fuente: str = "texto"  # texto | ocr | llm

    def completa(self) -> bool:
        return all([self.numero, self.fecha, self.nit, self.total is not None])


@dataclass
class Segmento:
    tipo: str  # OP | EGRESO | FACTURA | ORDEN | OTRO
    pages: list[Page]

    @property
    def text(self) -> str:
        return "\n".join(p.text for p in self.pages)


# --------------------------------------------------------------------------- clasificación
def classify(text: str) -> tuple[str, bool]:
    """Devuelve (tipo, inicia_documento_nuevo)."""
    t = norm_text(text)
    if "OBLIGACION PRESUPUESTAL" in t and "IMPUTACION" in t:
        return "OP", True
    if "COMPROBANTE EGRESO" in t:
        return "EGRESO", True
    if "NUMERO DE FACTURA" in t or "FACTURA ELECTRONICA" in t:
        return "FACTURA", "NUMERO DE FACTURA" in t
    if "TOTAL BRUTO FACTURA" in t:
        return "FACTURA", False
    if "ORDEN DE SERVICIOS" in t or "ORDEN DE COMPRA" in t or "CONTRATO" in t[:600]:
        return "ORDEN", "CONTINUACION" not in t[:200]
    return "OTRO", False


def segment(pages: list[Page]) -> list[Segmento]:
    segs: list[Segmento] = []
    for p in pages:
        tipo, nuevo = classify(p.text)
        if segs and not nuevo and (tipo == segs[-1].tipo or tipo == "OTRO" and segs[-1].tipo in ("FACTURA", "EGRESO")):
            segs[-1].pages.append(p)
        else:
            segs.append(Segmento(tipo, [p]))
    return segs


# --------------------------------------------------------------------------- extractores
def extract_op(seg: Segmento) -> Obligacion:
    t = seg.text
    op = Obligacion(pages=[p.num for p in seg.pages])
    n = _m(r"NUMERO:\s*(\d+)", t)
    op.numero = int(n) if n else None
    op.fecha = parse_date(_m(rf"FECHA:\s*{DATE}", t))
    m = re.search(r"A FAVOR DE:\s*([\d.\-]+)\s+(.+)", t, re.I)
    if m:
        op.nit, op.beneficiario = m[1], m[2].strip()
    for v in re.finditer(r"VALOR:\s*(\d[\d.,]*)", t):
        op.valor = parse_money(v[1])
        break
    op.iva_devolucion = parse_money(_m(r"Devoluci[oó]n de IVA\s+([\d.,]+)", t))
    c = re.search(r"CONCEPTO:\s*FACTURAS?\s+([A-Za-z0-9\-]+)", t, re.I)
    op.concepto_facturas = [c[1]] if c else []
    return op


def extract_egreso(seg: Segmento) -> Egreso:
    t = seg.text
    e = Egreso(pages=[p.num for p in seg.pages])
    e.numero = _m(r"COMPROBANTE EGRESO\s*No:?\s*(\d+)", t)
    e.fecha = parse_date(_m(rf"FECHA:\s*{DATE}", t))
    op = _m(r"\bOP\s+(\d+)", t) or _m(r"\n\s*(\d{4,7})\s+\d{4,}\s+[\d,]+\.\d\d", t)
    e.op = int(op) if op else None
    return e


def extract_factura(seg: Segmento) -> Factura:
    t = seg.text
    f = Factura(pages=[p.num for p in seg.pages], fuente="ocr" if any(p.ocr for p in seg.pages) else "texto")
    f.numero = _m(r"N[uú]mero de Factura:?\s*([A-Za-z0-9\-]+)", t)
    f.fecha = parse_date(_m(rf"Fecha de Emisi[oó]n:?\s*{DATE}", t))
    f.nit = _m(r"Nit del Emisor:?\s*([\d.\-]+)", t)
    emisor = t[t.lower().find("datos del emisor"):] if "datos del emisor" in t.lower() else t
    f.razon_social = _m(r"Raz[oó]n Social:?\s*(.+)", emisor)
    f.base = parse_money(_m(r"Total\s+Bruto\s+Factura\s+\$?\s*([\d.,]+)", t))
    f.iva = parse_money(_m(r"\n\s*IVA\s+\$?\s*([\d.,]+)", t))
    f.total = parse_money(_m(r"Total\s+factura\s*\(=\)[^\d\n]*([\d.,]+)", t))
    if f.base is None and f.total is not None and f.iva is not None:
        f.base = round(f.total - f.iva, 2)
    return f
