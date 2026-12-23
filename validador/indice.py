"""Índice Electrónico del expediente (formato GD-FXX de Gestión Documental) + control documental.

Hoja 1 (formato oficial): un renglón por documento del expediente, en este orden
    00  Solicitud de recuperación de IVA (se diligencia a mano)
    1.. por cada paquete, en el orden del consecutivo:  <OP>_OBLIGACION PRESUPUESTAL
                                                        <No.>_COMPROBANTE DE EGRESO
    ..  Resolución de reconocimiento (se diligencia a mano)
    ..  Formato de relación de facturas (el Excel CORREGIDO generado)
    Páginas y tamaño salen del propio PDF; fecha de creación = fecha del documento;
    fecha de incorporación = fecha de pago (comprobante de egreso).
Hoja 2 "Control documental": checklist por OP de qué documentos están, qué falta y si el IVA cuadra.
"""
from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .cases import Caso, Lote
from .relacion import PLANTILLAS, Periodo, Registro
from .xlsx_util import ajustar_filas, una_pagina_de_ancho

PLANTILLA = PLANTILLAS / "GD-FXX_indice.xlsx"
FILA = 18
VERDE, AMARILLO, ROJO, GRIS = "C6EFCE", "FFEB9C", "FFC7CE", "D9D9D9"
COLOR_ESTADO = {"COMPLETO": VERDE, "REVISAR": AMARILLO, "INCOMPLETO": ROJO, "NO APLICA": GRIS}


def _fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def _kb(path: Path | None) -> str | None:
    return f"{round(path.stat().st_size / 1024)} KB" if path and path.exists() else None


def _renglones(lote: Lote, periodo: Periodo, relacion: Path | None) -> list[list]:
    per = f"{periodo.romano} BIMESTRE {periodo.anio}"
    filas = [[f"SOLICITUD DE RECUPERACION DE IVA {per}", None, None, "00", None, "PDF", None, "ELECTRONICO "]]
    for c in sorted(lote.casos.values(), key=lambda c: (c.seq or 10**9, c.op or 0)):
        op = c.obligacion
        pagos = [e.fecha for e in c.egresos if e.fecha]
        incorp = max(pagos) if pagos else None
        filas.append([f"{c.op}_OBLIGACION PRESUPUESTAL ", op.fecha if op else None, incorp, None,
                      c.doc.paginas if c.doc else None, "PDF", f"{c.doc.kb} KB" if c.doc else None, "ELECTRONICO "])
        vistos = set()
        for d in c.docs_egreso:
            egs = [e for e in c.egresos if e.numero and e.numero not in vistos]
            nums = "-".join(dict.fromkeys(e.numero for e in egs)) or Path(d.archivo).stem
            vistos.update(e.numero for e in egs)
            f = min((e.fecha for e in egs if e.fecha), default=incorp)
            filas.append([f"{nums}_COMPROBANTE DE EGRESO ", f, f, None, d.paginas, "PDF", f"{d.kb} KB", "ELECTRONICO "])
    for d, e in lote.egresos_huerfanos:
        filas.append([f"{e.numero}_COMPROBANTE DE EGRESO (OP {e.op}) ", e.fecha, e.fecha, None, d.doc.paginas, "PDF",
                      f"{d.doc.kb} KB", "ELECTRONICO "])
    filas.append([f"RESOLUCION DE RECONOCIMIENTO RECUPERACION DE IVA {per}", None, None, None, None, "PDF", None, "ELECTRONICO "])
    hoy = date.today()
    filas.append([f"FORMATO DE RELACION DE FACTURAS {per}", hoy, hoy, None, None, "EXCEL ", _kb(relacion), "HOJA DE CALCULO "])
    orden = 0
    for f in filas[1:]:
        orden += 1
        f[3] = orden
    return filas


def escribir_indice(lote: Lote, periodo: Periodo, destino: Path, relacion: Path | None = None,
                    regs: list[Registro] | None = None, enlace: str | None = None):
    wb = openpyxl.load_workbook(PLANTILLA)
    ws = wb.worksheets[0]
    ws.title = f"{periodo.anio} {periodo.romano}"
    ws["B15"] = f"{periodo.romano}  BIMESTRE-{periodo.anio}"
    filas = _renglones(lote, periodo, relacion)
    ajustar_filas(ws, FILA, 1, len(filas), 10)
    una_pagina_de_ancho(ws, horizontal=False)
    for i, f in enumerate(filas):
        r = FILA + i
        for j, v in enumerate(f, 1):
            ws.cell(r, j).value = v
        for j in (2, 3):
            ws.cell(r, j).number_format = "dd/mm/yyyy"
    ultima = FILA + len(filas) - 1
    if enlace:
        ws.cell(FILA, 9).value = enlace
        ws.cell(FILA, 9).hyperlink = enlace
    ws.cell(ultima + 1, 5).value = f"=SUM(E{FILA}:E{ultima})"
    ws.auto_filter.ref = f"A17:J{ultima}"
    _control(wb, lote, regs or [])
    wb.save(destino)
    return len(filas)


# --------------------------------------------------------------------------- control documental (plus)
def estado_caso(c: Caso, regs: list[Registro]) -> tuple[str, list[str]]:
    if c.no_aplica:
        return "NO APLICA", list(dict.fromkeys(c.alertas))
    falta, revisar = [], []
    if not c.ops:
        falta.append("Obligación Presupuestal")
    if not c.egresos:
        falta.append("Comprobante de egreso")
    if not c.facturas or all(f.fuente == "op" for f in c.facturas):
        falta.append("Factura legible")
    mios = [r for r in regs if r.caso is c]
    if any(cel.estado != "ok" for r in mios for cel in r.celdas.values()):
        revisar.append("datos a verificar en la relación (celdas amarillas/grises)")
    revisar += c.alertas
    if falta:
        return "INCOMPLETO", [f"Falta: {', '.join(falta)}."] + revisar
    return ("REVISAR" if revisar else "COMPLETO"), revisar


def _control(wb, lote: Lote, regs: list[Registro]):
    ws = wb.create_sheet("Control documental")
    enc = ["No.", "OP", "Proveedor", "Archivo OP", "Págs.", "OP", "Factura(s)", "Egreso", "No. egreso",
           "Fecha pago", "IVA según OP", "IVA facturas", "¿Cuadra IVA?", "Estado", "Qué falta / qué revisar",
           "CUFE leídos"]
    ws.append(enc)
    borde = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = _fill("004A87")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    resumen = {"COMPLETO": 0, "REVISAR": 0, "INCOMPLETO": 0, "NO APLICA": 0}
    for c in sorted(lote.casos.values(), key=lambda c: (c.seq or 10**9, c.op or 0)):
        op = c.obligacion
        dev = op.iva_devolucion if op else None
        iva_f = sum(f.iva or 0 for f in c.facturas) if c.facturas else None
        cuadra = None if dev is None or iva_f is None else abs(dev - iva_f) <= 1
        est, notas = estado_caso(c, regs)
        resumen[est] += 1
        legibles = [f for f in c.facturas if f.fuente != "op"]
        ws.append([c.seq, c.op, (op.beneficiario if op else None) or c.proveedor_nombre, c.archivo,
                   c.doc.paginas if c.doc else None,
                   "✔" if c.ops else "✘",
                   ", ".join(str(f.numero) for f in legibles) if legibles else "✘ no legible",
                   "✔" if c.egresos else "✘",
                   ", ".join(dict.fromkeys(e.numero for e in c.egresos if e.numero)) or None,
                   max((e.fecha for e in c.egresos if e.fecha), default=None),
                   dev, iva_f, "Sí" if cuadra else ("No" if cuadra is False else "—"), est,
                   "\n".join(dict.fromkeys(notas)),
                   f"{sum(1 for f in legibles if f.cufe)} de {len(legibles)}" if legibles else "—"])
        r = ws.max_row
        if legibles and not all(f.cufe for f in legibles):
            ws.cell(r, 16).fill = _fill(AMARILLO)
        ws.cell(r, 10).number_format = "dd/mm/yyyy"
        for j in (11, 12):
            ws.cell(r, j).number_format = "#,##0.00"
        ws.cell(r, 14).fill = _fill(COLOR_ESTADO[est])
        ws.cell(r, 14).font = Font(bold=True)
        for j in (6, 8):
            ws.cell(r, j).font = Font(color="006100" if ws.cell(r, j).value == "✔" else "9C0006", bold=True)
            ws.cell(r, j).alignment = Alignment(horizontal="center")
        if cuadra is False:
            ws.cell(r, 13).fill = _fill(ROJO)
    for d, e in lote.egresos_huerfanos:
        ws.append([d.seq, e.op, None, "(no hay PDF de la OP)", None, "✘", "✘", "✔", e.numero, e.fecha, None, None, "—",
                   "INCOMPLETO", f"El comprobante {d.doc.archivo} paga la OP {e.op}, pero falta el paquete de esa OP "
                   "(Obligación Presupuestal + factura)."])
        r = ws.max_row
        ws.cell(r, 10).number_format = "dd/mm/yyyy"
        ws.cell(r, 14).fill = _fill(ROJO)
        resumen["INCOMPLETO"] += 1
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = borde
            c.alignment = Alignment(wrap_text=True, vertical="top", horizontal=c.alignment.horizontal)
    for col, w in zip("ABCDEFGHIJKLMNOP", (6, 9, 34, 40, 7, 5, 24, 7, 14, 12, 15, 15, 9, 13, 90, 11)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:P{ws.max_row}"

    ws.append([])
    base = ws.max_row + 1
    ws.cell(base, 3, "Resumen del paquete").font = Font(bold=True, size=12)
    for i, (k, v) in enumerate(list(resumen.items()) + [("Total", sum(resumen.values()))], 1):
        ws.cell(base + i, 3, k)
        ws.cell(base + i, 4, v)
        if k in COLOR_ESTADO:
            ws.cell(base + i, 3).fill = _fill(COLOR_ESTADO[k])
