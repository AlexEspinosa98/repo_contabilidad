"""Recorre los paquetes de PDF y arma un 'caso' por Obligación Presupuestal.

Estructuras de carpeta soportadas:
  1) Una sola carpeta con un PDF por OP que trae dentro OP + factura + comprobante de egreso.
  2) Carpeta con subcarpetas OP/ y EGRESO/ (paquete de recuperación de IVA):
        OP/10. 49569 ARMANDO JUNIOR POLO PAZ.pdf     (OP + factura + soportes)
        EGRESO/10.pdf                                 (comprobante(s) de egreso del mismo consecutivo)
     Los egresos se asocian a su OP por el número de OP que trae el propio comprobante; el
     consecutivo del nombre solo se usa para detectar archivos cruzados.
"""
import os
import re
import unicodedata
from concurrent.futures import ProcessPoolExecutor, as_completed
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from .extractors import (Egreso, Factura, Obligacion, extract_egreso, extract_factura,
                         extract_cufe, extract_op, norm_id, segment)
from .llm_fallback import extraer_factura
from .pdf_reader import ocr_paginas, read_pdf

NAME_RE = re.compile(r"^\s*(\d+)\s*\.\s*(\d+)\s*-?\s*(.*?)\.pdf$", re.I)
SEQ_RE = re.compile(r"^\s*(\d+)\b")
MAX_OCR = 30          # páginas escaneadas máximas a pasar por OCR por paquete (las primeras)
TOL = 1.0


@dataclass
class Documento:
    """Un archivo PDF del paquete (para el índice electrónico)."""
    ruta: Path
    paginas: int = 0
    kb: int = 0

    @property
    def archivo(self) -> str:
        return self.ruta.name


@dataclass
class Caso:
    archivo: str
    seq: int | None = None          # prefijo "10." del nombre => columna "No."
    op_nombre: int | None = None    # número de OP que dice el nombre del archivo
    proveedor_nombre: str = ""
    doc: Documento | None = None
    ops: list[Obligacion] = field(default_factory=list)
    egresos: list[Egreso] = field(default_factory=list)
    docs_egreso: list[Documento] = field(default_factory=list)
    facturas: list[Factura] = field(default_factory=list)
    descartadas: list[str] = field(default_factory=list)   # facturas vistas pero excluidas (y por qué)
    tipos: list[str] = field(default_factory=list)
    errores: list[str] = field(default_factory=list)
    alertas: list[str] = field(default_factory=list)
    paginas_ocr: int = 0
    no_aplica: str = ""   # motivo por el que la OP no entra en la relación de devolución de IVA

    @property
    def op(self) -> int | None:
        return (self.ops[0].numero if self.ops and self.ops[0].numero else None) or self.op_nombre

    @property
    def obligacion(self) -> Obligacion | None:
        return self.ops[0] if self.ops else None


@dataclass
class DocEgreso:
    doc: Documento
    seq: int | None
    egresos: list[Egreso] = field(default_factory=list)
    errores: list[str] = field(default_factory=list)


@dataclass
class Lote:
    casos: dict[int, Caso] = field(default_factory=dict)
    sin_op: list[Caso] = field(default_factory=list)              # PDF sin OP legible
    egresos_huerfanos: list[tuple[DocEgreso, Egreso]] = field(default_factory=list)
    carpeta_op: Path | None = None
    carpeta_egreso: Path | None = None
    alertas: list[str] = field(default_factory=list)


# --------------------------------------------------------------------------- utilidades
def _sin_tildes(s: str) -> str:
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().upper()


def localizar(carpeta: Path) -> tuple[Path, Path | None]:
    """Devuelve (carpeta de OP, carpeta de egresos o None)."""
    carpeta = Path(carpeta)
    sub = {_sin_tildes(d.name): d for d in carpeta.iterdir() if d.is_dir()} if carpeta.is_dir() else {}
    op = next((sub[k] for k in ("OP", "OPS", "OBLIGACIONES") if k in sub), None)
    eg = next((sub[k] for k in ("EGRESO", "EGRESOS", "COMPROBANTES DE EGRESO") if k in sub), None)
    if op:
        return op, eg
    if _sin_tildes(carpeta.name) in ("OP", "OPS") and carpeta.parent.is_dir():
        hermanos = {_sin_tildes(d.name): d for d in carpeta.parent.iterdir() if d.is_dir()}
        eg = next((hermanos[k] for k in ("EGRESO", "EGRESOS") if k in hermanos), None)
        return carpeta, eg
    return carpeta, eg


def _orden(p: Path):
    m = SEQ_RE.match(p.name)
    return (int(m[1]) if m else 10**9, p.name)


def _doc(path: Path, paginas: int) -> Documento:
    return Documento(path, paginas, round(os.path.getsize(path) / 1024))


def _fusionar(a: Factura, b: Factura):
    """Completa los campos vacíos de `a` con los de `b` (misma factura leída dos veces)."""
    for k in ("fecha", "nit", "razon_social", "base", "iva", "total", "cufe"):
        if getattr(a, k) is None and getattr(b, k) is not None:
            setattr(a, k, getattr(b, k))
    a.pages = sorted(set(a.pages) | set(b.pages))


def _depurar(facturas: list[Factura]) -> list[Factura]:
    """Quita fragmentos sin número/valores y une duplicados (la misma factura anexada dos veces)."""
    vistas: dict[str, Factura] = {}
    sueltas: list[Factura] = []
    for f in facturas:
        if not f.numero:
            sueltas.append(f)
            continue
        k = norm_id(f.numero)
        if k in vistas:
            _fusionar(vistas[k], f)
        else:
            vistas[k] = f
    out = [f for f in vistas.values() if f.total is not None or f.iva is not None or f.fecha is not None]
    # un fragmento sin número pero con valores completos (p. ej. tirilla escaneada) se conserva
    out += [f for f in sueltas if f.total is not None and f.fecha is not None and f.nit]
    return out


def _completa(c: Caso) -> bool:
    return bool(c.facturas) and all(f.completa() and f.iva is not None for f in c.facturas)


def _extraer(caso: Caso, pages, modelo_llm):
    caso.ops, caso.egresos, caso.tipos, crudas = [], [], [], []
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
            crudas.append(f)
    # la OP puede traer varias páginas "OP" (imputaciones); solo la primera con número es la principal
    caso.ops = [o for o in caso.ops if o.numero] or caso.ops
    caso.facturas = _depurar(crudas)


# --------------------------------------------------------------------------- reglas de negocio
def completar_valores(caso: Caso):
    """Completa IVA/base faltantes con reglas explícitas y elige qué facturas soportan la OP.
    Todo valor que no se leyó directo de la factura queda anotado en `factura.derivados`."""
    op = caso.obligacion
    dev = op.iva_devolucion if op else None
    if op is not None and not dev:
        iva_f = sum(f.iva or 0 for f in caso.facturas)
        if op.iva_gasto:
            caso.no_aplica = (f"La OP registra el IVA ({op.iva_gasto:,.2f}) como gasto (Impuesto a las ventas - IVA, cuenta 5120…) "
                              "y no como 'Devolución de IVA' (13841301): no se incluyó en la relación. Confirme con Contabilidad si aplica.")
        else:
            caso.no_aplica = ("La OP no registra 'Devolución de IVA'" + (f" (las facturas leídas suman IVA {iva_f:,.2f})" if iva_f else "")
                              + ": no se incluyó en la relación. Confirme si este paquete pertenece a la devolución.")
        caso.alertas.append(caso.no_aplica)

    for f in caso.facturas:
        if f.iva is None and f.base and f.total:
            d = round(f.total - f.base, 2)
            if abs(d - 0.19 * f.base) <= max(2.0, 0.002 * f.base):
                f.iva, f.derivados["iva"] = d, "calculado: total − base (19 %)"
        if f.base is None and f.total is not None and f.iva is not None:
            f.base, f.derivados["base"] = round(f.total - f.iva, 2), "calculado: total − IVA"

    # facturas con IVA 0 (notas crédito, exentas): no dan derecho a devolución
    hay_iva = any(f.iva and f.iva >= TOL for f in caso.facturas)
    for f in list(caso.facturas):
        if hay_iva and f.iva is not None and abs(f.iva) < TOL:
            caso.facturas.remove(f)
            caso.descartadas.append(f"{f.numero}: IVA 0 (no aplica devolución)")

    # si la OP cita sus facturas y el IVA cuadra solo con esas, el resto son anexos/antecedentes
    citadas = {norm_id(x) for x in (op.concepto_facturas if op else [])}
    if citadas and dev is not None and len(caso.facturas) > 1:
        def es_citada(f):
            n = norm_id(f.numero)
            return n in citadas or any(n.endswith(c) or c.endswith(n) for c in citadas if len(c) >= 3)
        sub = [f for f in caso.facturas if es_citada(f)]
        s_all = sum(f.iva or 0 for f in caso.facturas)
        s_sub = sum(f.iva or 0 for f in sub)
        if sub and len(sub) < len(caso.facturas) and abs(s_sub - dev) <= TOL < abs(s_all - dev):
            for f in caso.facturas:
                if f not in sub:
                    caso.descartadas.append(f"{f.numero}: anexa pero no citada en la OP (su IVA no cuadra con la OP)")
            caso.facturas = sub

    # sin cita en la OP: si un subconjunto de las facturas anexas cuadra exacto con la OP, solo esas la soportan
    # (p. ej. un mismo PDF con FE-1 y FE-2 anexado a dos OP distintas, cada una paga una)
    if dev and 1 < len(caso.facturas) <= 14 and abs(sum(f.iva or 0 for f in caso.facturas) - dev) > TOL:
        from itertools import combinations
        con_iva = [f for f in caso.facturas if f.iva]
        elegido = None
        for k in range(1, len(con_iva)):
            elegido = next((c for c in combinations(con_iva, k) if abs(sum(f.iva for f in c) - dev) <= TOL), None)
            if elegido:
                break
        if elegido:
            for f in caso.facturas:
                if f not in elegido:
                    caso.descartadas.append(f"{f.numero}: anexa, pero su IVA no forma parte de la Devolución de IVA de esta OP")
            caso.facturas = list(elegido)

    # facturas que no discriminan IVA (agencias de viaje: el IVA está en los tiquetes) => una fila con el IVA de la OP
    if dev and len(caso.facturas) > 1 and not any(f.iva for f in caso.facturas):
        nums = [f.numero for f in caso.facturas if f.numero]
        tot = sum(f.total or 0 for f in caso.facturas) or (op.valor if op else None)
        f0 = caso.facturas[0]
        f = Factura(pages=f0.pages, numero=", ".join(nums), fecha=max((x.fecha for x in caso.facturas if x.fecha), default=None),
                    nit=f0.nit or (op.nit if op else None), razon_social=f0.razon_social or (op.beneficiario if op else None),
                    iva=dev, total=tot, fuente=f0.fuente,
                    cufe=" / ".join(x.cufe for x in caso.facturas if x.cufe) or None)
        f.base = round(tot - dev, 2) if tot else None
        f.derivados = {"iva": "tomado de la OP: las facturas leídas no discriminan IVA (p. ej. IVA en tiquetes)",
                       "base": "calculado: total − IVA de la OP", "numero": "varias facturas agrupadas: discriminar por factura",
                       "fecha": "fecha de la última factura del grupo"}
        caso.facturas = [f]
        caso.alertas.append(f"Las {len(nums)} facturas del PDF no discriminan IVA (el IVA suele estar en los tiquetes): se agruparon "
                            "en una fila con la Devolución de IVA de la OP. Discrimine el IVA por factura/tiquete antes de radicar.")

    # una sola factura sin IVA legible: el IVA a devolver es el de la OP
    if len(caso.facturas) == 1 and dev is not None:
        f = caso.facturas[0]
        if f.iva is None:
            f.iva, f.derivados["iva"] = dev, "tomado de la OP (Devolución de IVA)"
            if f.base is None and f.total is not None:
                f.base, f.derivados["base"] = round(f.total - dev, 2), "calculado: total − IVA"
        elif abs(f.iva - dev) > TOL:
            f.derivados["iva"] = f"tomado de la OP (Devolución de IVA); la factura leída dice {f.iva:,.2f}"
            f.iva = dev

    # sin ninguna factura legible: se arma una fila con los datos de la OP para no perder el IVA
    if not caso.facturas and op is not None and dev:
        num = ", ".join(op.concepto_facturas) or None
        f = Factura(pages=op.pages, numero=num, nit=op.nit, razon_social=op.beneficiario,
                    iva=dev, total=op.valor, fuente="op")
        f.base = round(op.valor - dev, 2) if op.valor is not None else None
        f.derivados = {"numero": "tomado del concepto de la OP" if num else "no se encontró",
                       "fecha": "factura no legible", "nit": "tomado de la OP", "razon_social": "tomado de la OP",
                       "base": "calculado: valor OP − IVA", "iva": "tomado de la OP (Devolución de IVA)",
                       "total": "tomado de la OP (valor)"}
        caso.facturas = [f]
        caso.alertas.append("No se pudo leer ninguna factura en el PDF: la fila se armó con los datos de la OP. "
                            "Revise la factura físicamente (número y fecha de expedición).")


# --------------------------------------------------------------------------- procesamiento
def procesar_pdf(path: Path, ocr=True, modelo_llm: str | None = None) -> Caso:
    path = Path(path)
    m = NAME_RE.match(path.name)
    caso = Caso(archivo=path.name, seq=int(m[1]) if m else None, op_nombre=int(m[2]) if m else None,
                proveedor_nombre=(m[3].strip(" -") if m else ""))
    try:
        pages = read_pdf(path, use_ocr=False)
    except Exception as e:
        caso.errores.append(f"No se pudo abrir el PDF: {e}")
        caso.doc = Documento(path, 0, round(os.path.getsize(path) / 1024))
        return caso
    caso.doc = _doc(path, len(pages))
    _extraer(caso, pages, modelo_llm)

    # OCR selectivo: solo si falta información de factura y hay páginas escaneadas
    vacias = [p.num for p in pages if p.vacia]
    if ocr and vacias and not _completa(caso):
        caso.paginas_ocr = ocr_paginas(path, pages, vacias[:MAX_OCR])
        if caso.paginas_ocr:
            antes = caso.facturas
            _extraer(caso, pages, modelo_llm)
            if not caso.facturas and antes:
                caso.facturas = antes
    _cufe_del_paquete(caso, pages)
    completar_valores(caso)
    return caso


def _cufe_del_paquete(caso: Caso, pages):
    """Si la factura usada (p. ej. la copia escaneada) no trae CUFE legible, lo busca en otra página del
    paquete (la representación gráfica digital) que tenga un CUFE y el número de esa factura."""
    # también las leídas por OCR: un carácter mal reconocido daña el CUFE; se prefiere el del texto digital
    faltan = [f for f in caso.facturas if f.numero and (not f.cufe or f.fuente == "ocr")]
    if not faltan:
        return
    paginas = [(p.text, c) for p in pages if not p.ocr and (c := extract_cufe(p.text))]
    usados = {f.cufe for f in caso.facturas if f.cufe and f not in faltan}
    for f in faltan:
        m = re.match(r"([A-Za-z]*)\W*0*(\d+)$", f.numero)
        if not m:
            continue
        pref, num = m[1], m[2]
        pat = re.compile(rf"(?<![A-Za-z0-9]){re.escape(pref)}[\s\-_.:Nº°o]*0*{num}(?!\d)", re.I)
        hits = {c for t, c in paginas if pat.search(t) and c not in usados}
        if len(hits) == 1:
            f.cufe = hits.pop()
            usados.add(f.cufe)
            f.derivados.pop("cufe", None)
        elif f.cufe and f.fuente == "ocr":
            f.derivados["cufe"] = "leído con OCR: confirme que el enlace de la DIAN abra la factura"


def procesar_egreso(path: Path) -> DocEgreso:
    path = Path(path)
    m = SEQ_RE.match(path.name)
    try:
        pages = read_pdf(path, use_ocr=True)
    except Exception as e:
        return DocEgreso(Documento(path, 0, round(os.path.getsize(path) / 1024)), int(m[1]) if m else None,
                         errores=[f"No se pudo abrir el PDF: {e}"])
    d = DocEgreso(_doc(path, len(pages)), int(m[1]) if m else None)
    d.egresos = [extract_egreso(s) for s in segment(pages) if s.tipo == "EGRESO"]
    if not d.egresos:
        d.errores.append("No se encontró ningún comprobante de egreso legible.")
    return d


def _transpuesto(a: int | None, b: int | None) -> bool:
    return a is not None and b is not None and a != b and sorted(str(a)) == sorted(str(b))


def _asociar_egresos(lote: Lote, docs: list[DocEgreso]):
    por_op: dict[int, list[tuple[DocEgreso, Egreso]]] = {}
    for d in docs:
        for e in d.egresos:
            if e.op is not None:
                por_op.setdefault(e.op, []).append((d, e))
    por_seq = {d.seq: d for d in docs if d.seq is not None}
    usados: set[int] = set()

    for caso in lote.casos.values():
        pares = list(por_op.get(caso.op, []))
        if caso.op_nombre and caso.op_nombre != caso.op:
            pares += por_op.get(caso.op_nombre, [])
        mismo = por_seq.get(caso.seq)
        if mismo is not None and not any(d is mismo for d, _ in pares) and mismo.egresos:
            ops_de = sorted({e.op for e in mismo.egresos if e.op})
            nit_op = norm_id(caso.obligacion.nit) if caso.obligacion and caso.obligacion.nit else ""
            for e in mismo.egresos:
                mismo_nit = bool(nit_op) and norm_id(e.nit) == nit_op
                if _transpuesto(e.op, caso.op) or (mismo_nit and not pares):
                    pares.append((mismo, e))
                    caso.alertas.append(
                        f"El comprobante de egreso {e.numero} ({mismo.doc.archivo}) dice OP {e.op}, pero el paquete es la OP "
                        f"{caso.op}{' (dígitos transpuestos)' if _transpuesto(e.op, caso.op) else ''}. Se tomó como su egreso: "
                        "verifique y corrija el número de OP en el comprobante.")
            if not any(d is mismo for d, _ in pares):
                caso.alertas.append(
                    f"El archivo {Path(mismo.doc.archivo).name} (mismo consecutivo {caso.seq}) corresponde a la OP "
                    f"{', '.join(map(str, ops_de))}, no a la OP {caso.op}: el comprobante de egreso de esta OP no está o está mal nombrado.")
        for d, e in pares:
            usados.add(id(e))
            caso.egresos.append(e)
            if all(x is not d.doc for x in caso.docs_egreso):
                caso.docs_egreso.append(d.doc)

    for d in docs:
        for e in d.egresos:
            if id(e) not in usados and e.op not in lote.casos:
                lote.egresos_huerfanos.append((d, e))
        for err in d.errores:
            lote.alertas.append(f"{d.doc.archivo}: {err}")


def procesar_carpeta(carpeta: Path, ocr=True, modelo_llm=None,
                     progreso: Callable[[int, int, str], None] | None = None, workers: int | None = None) -> Lote:
    carpeta_op, carpeta_eg = localizar(Path(carpeta))
    lote = Lote(carpeta_op=carpeta_op, carpeta_egreso=carpeta_eg)
    pdfs = sorted(carpeta_op.glob("*.pdf"), key=_orden)
    egresos = sorted(carpeta_eg.glob("*.pdf"), key=_orden) if carpeta_eg else []
    tareas = [("op", p) for p in pdfs] + [("eg", p) for p in egresos]
    total = len(tareas)
    resultados: dict[tuple[str, Path], object] = {}

    def correr(tipo, p):
        return procesar_pdf(p, ocr, modelo_llm) if tipo == "op" else procesar_egreso(p)

    workers = workers if workers is not None else max(1, min(4, (os.cpu_count() or 2) - 1))
    hecho = 0
    if workers > 1 and total > 3:
        try:
            with ProcessPoolExecutor(max_workers=workers) as ex:
                fut = {ex.submit(procesar_pdf, p, ocr, modelo_llm) if t == "op" else ex.submit(procesar_egreso, p): (t, p)
                       for t, p in tareas}
                for f in as_completed(fut):
                    t, p = fut[f]
                    hecho += 1
                    if progreso:
                        progreso(hecho, total, p.name)
                    resultados[(t, p)] = f.result()
        except Exception:
            resultados.clear()
            hecho = 0
    if not resultados:
        for t, p in tareas:
            hecho += 1
            if progreso:
                progreso(hecho, total, p.name)
            resultados[(t, p)] = correr(t, p)

    for p in pdfs:
        c: Caso = resultados[("op", p)]
        if c.op is None:
            lote.sin_op.append(c)
            continue
        if c.op_nombre and c.ops and c.ops[0].numero and c.ops[0].numero != c.op_nombre:
            c.alertas.append(f"El nombre del archivo dice OP {c.op_nombre} pero el documento es la OP {c.ops[0].numero}.")
        if c.op in lote.casos:
            lote.alertas.append(f"La OP {c.op} aparece en dos archivos: '{lote.casos[c.op].archivo}' y '{c.archivo}'.")
            continue
        lote.casos[c.op] = c
    _asociar_egresos(lote, [resultados[("eg", p)] for p in egresos])
    for c in lote.casos.values():
        if not c.ops:
            c.alertas.append("No se encontró la Obligación Presupuestal dentro del PDF.")
        if carpeta_eg is not None and not c.egresos:
            c.alertas.append("Falta el comprobante de egreso de esta OP (no hay Fecha de Pago).")
        elif len({e.numero for e in c.egresos}) > 1:
            c.alertas.append("La OP tiene varios comprobantes de egreso: " +
                             ", ".join(f"{e.numero} ({e.fecha:%d/%m/%Y})" for e in c.egresos if e.fecha) + ".")
    return lote
