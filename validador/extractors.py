"""Clasificación de páginas y extracción de campos (reglas deterministas)."""
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date

from .pdf_reader import Page

DATE = r"(\d{1,2}/\d{1,2}/\d{4})"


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
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", (s or "").strip())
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
    iva_gasto: float | None = None   # IVA llevado al gasto (cuenta 5120...), no recuperable
    concepto_facturas: list[str] = field(default_factory=list)


@dataclass
class Egreso:
    pages: list[int]
    numero: str | None = None
    fecha: date | None = None
    op: int | None = None
    nit: str | None = None
    valor: float | None = None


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
    cufe: str | None = None  # Código Único de Factura Electrónica (DIAN, SHA-384 = 96 hex)
    derivados: dict = field(default_factory=dict)  # campo -> cómo se obtuvo (si no se leyó directo)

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
    op.iva_gasto = parse_money(_m(r"Impuesto a las ventas\s*-\s*IVA\s+([\d.,]+)", t))
    op.concepto_facturas = facturas_del_concepto(_m(r"CONCEPTO:\s*(.{0,400})", t, re.I | re.S) or "")
    return op


def facturas_del_concepto(concepto: str) -> list[str]:
    """Números de factura citados en el concepto de la OP: 'FACTURA N° GC-233', 'FACTURAS 5458, 5460 y 5461',
    'FACTURA No. FE-2492/FE-2493'."""
    m = re.search(r"FACTURAS?\s*(?:ELECTR[OÓ]NICAS?\s*)?(?:DE\s+VENTA\s*)?(?:No\.?|N[°ºo]\.?|#)?\s*:?\s*"
                  r"((?:[A-Z]{0,6}-?\s?\d[\w\-]*\s*(?:[,/]|\by\b|\s)\s*)+)", concepto, re.I)
    if not m:
        return []
    vistos = []
    for tok in re.split(r"[,/\s]+|\by\b", m[1]):
        tok = tok.strip(" .-")
        if tok and re.search(r"\d", tok) and tok not in vistos:
            vistos.append(tok)
    return vistos


def extract_egreso(seg: Segmento) -> Egreso:
    t = seg.text
    e = Egreso(pages=[p.num for p in seg.pages])
    e.numero = _m(r"COMPROBANTE EGRESO\s*No:?\s*(\d+)", t)
    e.fecha = parse_date(_m(rf"FECHA:\s*{DATE}", t))
    op = _m(r"\bOP\s+(\d+)", t) or _m(r"\n\s*(\d{4,7})\s+\d{4,}\s+[\d,]+\.\d\d", t)
    e.op = int(op) if op else None
    e.nit = _m(r"CEDULA O NIT:?\s*([\d.\-]+)", t)
    e.valor = parse_money(_m(r"\n\s*TOTAL\s+([\d.,]+)", t))
    return e


_IVA_PATS = [
    r"(?m)^\s*IVA\s+IVA\s+\$?\s*([\d.,]+)",                       # representación gráfica DIAN: "IVA  IVA  3.718.687,98"
    r"(?m)^\s*TOTAL\s+IVA\s+\$?\s*([\d.,]+)\s*$",
    r"Monto\s+IVA:?\s*(?:COP)?\s*\$?\s*([\d.,]+)",
    r"(?m)^\s*IVA\s*(?:\(?19\s*%\)?)?\s*:?\s*\$?\s*([\d.,]+)",
    r"Valor en Letras:.*?IVA\s*19\s*%\s*([\d.,]+)",
    r"\bIVA\s*:\s*\$?\s*([\d.,]+)",
]


def _iva(t: str) -> float | None:
    for p in _IVA_PATS:
        for m in re.finditer(p, t, re.I):
            v = parse_money(m[1])
            if v is not None and v >= 50:  # descarta "19" (la tarifa) y residuos
                return v
    return None


_HEX = re.compile(r"[0-9a-fA-F]+")


def extract_cufe(t: str) -> str | None:
    """CUFE/CUDE de la factura electrónica: 96 caracteres hexadecimales.

    Aparece después de la etiqueta ("CUFE: ...") o antes de ella, y a veces partido en varias líneas,
    por eso se unen los renglones consecutivos que sean solo hexadecimales.
    """
    cand: list[str] = []
    for m in re.finditer(r"CUFE|CUDE", t, re.I):
        run = re.match(r"[^0-9a-fA-F\n]*\n?\s*((?:[0-9a-fA-F]\s*){96})(?![0-9a-fA-F])", t[m.end():m.end() + 400])
        if run:
            cand.append(re.sub(r"\s", "", run[1]))
    acc = ""
    for tok in re.split(r"\s+", t):
        if len(tok) >= 8 and _HEX.fullmatch(tok) and re.search(r"[a-fA-F]", tok) and re.search(r"\d", tok):
            acc += tok
            if len(acc) == 96:
                cand.append(acc)
                acc = ""
            elif len(acc) > 96:
                acc = tok if len(tok) <= 96 else ""
        else:
            acc = ""
    for c in cand:
        if len(c) == 96:
            return c.lower()
    return None


def extract_factura(seg: Segmento) -> Factura:
    t = seg.text
    f = Factura(pages=[p.num for p in seg.pages], fuente="ocr" if any(p.ocr for p in seg.pages) else "texto")
    num = _m(r"N[uú]mero de Factura:?\s*([A-Za-z0-9]+(?:\s?-\s*[A-Za-z0-9]+)*)", t)
    f.numero = re.sub(r"\s+", "", num) if num and re.search(r"\d", num) else None
    f.fecha = parse_date(_m(rf"Fecha de Emisi[oó]n:?\s*{DATE}", t))
    f.nit = _m(r"Nit del Emisor:?\s*([\d.\-]+)", t)
    emisor = t[t.lower().find("datos del emisor"):] if "datos del emisor" in t.lower() else t
    rs = _m(r"Raz[oó]n Social:?\s*(.+)", emisor)
    # si la etiqueta viene vacía, la línea siguiente es otra etiqueta ("Datos del Adquiriente / Comprador", "Nit…")
    f.razon_social = None if rs and re.match(r"(datos del|nit\b|nombre|direcci|tipo de|n[uú]mero|raz[oó]n)", rs.strip(), re.I) else rs
    f.base = parse_money(_m(r"Total\s+Bruto\s+Factura\s+\$?\s*([\d.,]+)", t))
    f.iva = _iva(t)
    f.total = parse_money(_m(r"Total\s+factura\s*\(=\)[^\d\n]*([\d.,]+)", t))
    f.cufe = extract_cufe(t)
    if f.base is None and f.total is not None and f.iva is not None:
        f.base = round(f.total - f.iva, 2)
    return f
