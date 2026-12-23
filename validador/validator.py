"""Cruce fila-por-fila del Excel contra los casos extraídos de los PDF."""
from dataclasses import dataclass, field
from datetime import date, datetime

from rapidfuzz import fuzz

from .cases import Caso
from .extractors import Factura, norm_id, norm_text

OK, DIFF, NA = "ok", "diff", "na"
COLS = "ABCDEFGHIJ"
TOL_MONTO = 1.0     # pesos de tolerancia (redondeos DIAN)
UMBRAL_NOMBRE = 88  # similitud mínima de razón social


@dataclass
class Fila:
    row: int
    v: dict  # letra de columna -> valor


@dataclass
class Celda:
    estado: str
    nota: str = ""
    valor: object = None  # valor según el PDF (para el Excel corregido)


@dataclass
class ResultadoFila:
    fila: Fila
    celdas: dict[str, Celda] = field(default_factory=dict)
    obs: list[str] = field(default_factory=list)
    cufe: str | None = None


@dataclass
class Nueva:
    caso: Caso
    factura: Factura
    fecha_pago: date | None
    op: int | None


def _fmt(v):
    if isinstance(v, (date, datetime)):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float):
        return f"{v:,.2f}"
    return str(v)


def _as_date(v):
    return v.date() if isinstance(v, datetime) else v


def _int(v):
    try:
        return int(float(str(v).strip()))
    except (TypeError, ValueError):
        return None


def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _match_factura(fila: Fila, caso: Caso) -> Factura | None:
    n = norm_id(fila.v.get("D"))
    for f in caso.facturas:
        if n and norm_id(f.numero) == n:
            return f
    return None


def validar(filas: list[Fila], casos: dict[int, Caso]) -> tuple[list[ResultadoFila], list[Nueva]]:
    resultados: list[ResultadoFila] = []
    usadas: set[tuple[int, int]] = set()  # (op, id(factura))
    por_op: dict[int, list[Fila]] = {}
    for f in filas:
        op = _int(f.v.get("C"))
        if op is not None:
            por_op.setdefault(op, []).append(f)

    for fila in filas:
        r = ResultadoFila(fila)
        resultados.append(r)
        op = _int(fila.v.get("C"))
        caso = casos.get(op)

        if caso is None:  # ¿el número de OP está mal digitado? buscar por factura
            n = norm_id(fila.v.get("D"))
            hallados = [c for c in casos.values() if any(norm_id(f.numero) == n for f in c.facturas)] if n else []
            if len(hallados) == 1:
                caso = hallados[0]
                r.celdas["C"] = Celda(DIFF, f"El PDF dice OP {caso.op}", caso.op)
                r.obs.append(f"C: OP digitada {op}, pero la factura está en '{caso.archivo}' (OP {caso.op}).")
            else:
                for c in "BCDEFGHIJ":
                    r.celdas[c] = Celda(NA)
                r.obs.append(f"Falta PDF de la OP {op}: no hay Obligación Presupuestal, factura ni comprobante de egreso en la carpeta.")
                continue
        else:
            r.celdas["C"] = Celda(OK)

        # A: consecutivo vs. prefijo del nombre del archivo
        if caso.seq is not None and _int(fila.v.get("A")) is not None:
            ok = caso.seq == _int(fila.v["A"])
            r.celdas["A"] = Celda(OK if ok else DIFF, "" if ok else f"Archivo dice No. {caso.seq}", caso.seq)
            if not ok:
                r.obs.append(f"A: No. digitado {fila.v['A']}, archivo '{caso.archivo}' empieza por {caso.seq}.")

        # documentos faltantes del caso
        if not caso.ops:
            r.obs.append(f"Falta Obligación Presupuestal en '{caso.archivo}'.")
        if not caso.egresos:
            r.obs.append(f"Falta Comprobante de Egreso en '{caso.archivo}' (no se valida Fecha de Pago).")
            r.celdas["B"] = Celda(NA)
        else:
            digitada = _as_date(fila.v.get("B"))
            con_fecha = [e for e in caso.egresos if e.fecha]
            # vale cualquiera de los egresos de la OP; si ninguno coincide, se sugiere el último pago
            eg = next((e for e in con_fecha if e.fecha == digitada), None) or \
                (max(con_fecha, key=lambda e: e.fecha) if con_fecha else caso.egresos[0])
            ok = eg.fecha == digitada
            r.celdas["B"] = Celda(OK if ok else DIFF, "" if ok else f"Comprobante egreso {eg.numero} (pág. {eg.pages[0]}): {_fmt(eg.fecha)}", eg.fecha)
            if not ok:
                r.obs.append(f"B: Fecha de pago {_fmt(fila.v.get('B'))} vs comprobante de egreso {eg.numero} (pág. {eg.pages[0]}): {_fmt(eg.fecha)}.")

        # factura
        fac = _match_factura(fila, caso)
        if fac is None and len(caso.facturas) == 1 and len(por_op.get(caso.op, [])) == 1:
            fac = caso.facturas[0]  # única factura de la OP: asumir que es esta y marcar D
        if fac is None:
            for c in "DEFGHIJ":
                r.celdas[c] = Celda(NA)
            hall = ", ".join(str(f.numero) for f in caso.facturas) or "ninguna"
            r.obs.append(f"D: Factura {fila.v.get('D')} no aparece en '{caso.archivo}' (facturas halladas: {hall}). Falta la factura o está mal digitada.")
            continue
        usadas.add((caso.op, id(fac)))
        ref = f"factura {fac.numero} (pág. {fac.pages[0]}{', OCR' if fac.fuente == 'ocr' else ', LLM' if fac.fuente == 'llm' else ', datos de la OP' if fac.fuente == 'op' else ''})"

        def cmp(col, ok, pdf_val):
            r.celdas[col] = Celda(OK if ok else DIFF, "" if ok else f"PDF: {_fmt(pdf_val)}", pdf_val)
            if not ok:
                r.obs.append(f"{col}: digitado {_fmt(fila.v.get(col))} vs {ref}: {_fmt(pdf_val)}.")

        cmp("D", norm_id(fila.v.get("D")) == norm_id(fac.numero), fac.numero)
        for col, campo in (("E", fac.fecha), ("F", fac.nit)):
            if campo is None:
                r.celdas[col] = Celda(NA)
                r.obs.append(f"{col}: no se pudo leer en {ref}.")
        if fac.fecha is not None:
            cmp("E", _as_date(fila.v.get("E")) == fac.fecha, fac.fecha)
        if fac.nit is not None:
            xl, pdf = norm_id(fila.v.get("F")), norm_id(fac.nit)
            cmp("F", xl == pdf or xl == pdf[:-1] or xl[:-1] == pdf, fac.nit)
        nombres = [n for n in (fac.razon_social, caso.ops[0].beneficiario if caso.ops else None) if n]
        if nombres:
            sim = max(fuzz.token_set_ratio(norm_text(fila.v.get("G")), norm_text(n)) for n in nombres)
            cmp("G", sim >= UMBRAL_NOMBRE, nombres[0])
        for col, val, nombre in (("H", fac.base, "valor transacción"), ("I", fac.iva, "IVA"), ("J", fac.total, "total")):
            if val is None:
                r.celdas[col] = Celda(NA)
                r.obs.append(f"{col}: no se pudo leer {nombre} en {ref}.")
            else:
                xl = _num(fila.v.get(col))
                cmp(col, xl is not None and abs(xl - val) <= TOL_MONTO, val)

        h, i, j = (_num(fila.v.get(c)) for c in "HIJ")
        if None not in (h, i, j) and abs(h + i - j) > TOL_MONTO:
            r.obs.append(f"Alerta: H + I ({h + i:,.2f}) no es igual a J ({j:,.2f}).")

    # alertas a nivel de OP (sobre la primera fila de cada OP)
    for op, grupo in por_op.items():
        caso = casos.get(op)
        if not caso:
            continue
        r0 = next(r for r in resultados if r.fila is grupo[0])
        r0.obs.extend(a for a in caso.alertas if a not in r0.obs and not a.startswith("Falta el comprobante"))
        if not caso.ops:
            continue
        sum_i = sum(_num(f.v.get("I")) or 0 for f in grupo)
        dev = caso.ops[0].iva_devolucion
        if dev is not None and abs(dev - sum_i) > TOL_MONTO:
            r0.obs.append(f"Alerta OP {op}: 'Devolución de IVA' de la OP = {dev:,.2f} vs suma IVA en Excel = {sum_i:,.2f}.")

    nuevas = []
    for op, caso in casos.items():
        if getattr(caso, "no_aplica", ""):
            continue  # la OP no registra Devolución de IVA: no se sugiere agregarla
        fechas = [e.fecha for e in caso.egresos if e.fecha]
        fecha_pago = max(fechas) if fechas else None
        for f in caso.facturas:
            if (op, id(f)) not in usadas and (f.iva is None or f.iva > 0):
                nuevas.append(Nueva(caso, f, fecha_pago, op))
    return resultados, nuevas
