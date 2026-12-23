"""Relación de Facturas GF-16 armada desde los PDF (cuando no hay Excel previo) y Excel corregido.

Dos salidas con el mismo contenido:
  * MARCADO   — cada celda coloreada según de dónde salió el dato, con comentario y columna K
                "Observaciones", más hojas "Resumen" y "Alertas del paquete".
  * CORREGIDO — el formato oficial limpio, listo para radicar (sin colores ni comentarios).
"""
import re
from collections import Counter
from copy import copy
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill

from .cases import Caso, Lote
from .excel_io import COLORES
from .validator import COLS, DIFF, NA, OK, Celda, Nueva, ResultadoFila
from .xlsx_util import ajustar_filas, quitar_vinculos_externos, una_pagina_de_ancho

PLANTILLAS = Path(__file__).parent / "plantillas"
PLANTILLA_GF16 = PLANTILLAS / "GF-16.xlsx"
FILA_DATOS = 7
ROMANOS = ["I", "II", "III", "IV", "V", "VI"]
TOL = 1.0


def _fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


# --------------------------------------------------------------------------- período
@dataclass
class Periodo:
    anio: int
    bimestre: int

    @property
    def romano(self) -> str:
        return ROMANOS[self.bimestre - 1]

    @property
    def texto(self) -> str:
        return f"{self.romano} BIMESTRE {self.anio}"

    @classmethod
    def desde_texto(cls, s: str) -> "Periodo | None":
        m = re.search(r"\b(VI|IV|V|III|II|I|[1-6])\b.*?(\d{4})", (s or "").upper())
        if not m:
            return None
        b = int(m[1]) if m[1].isdigit() else ROMANOS.index(m[1]) + 1
        return cls(int(m[2]), b)


def detectar_periodo(lote: Lote) -> Periodo:
    """Bimestre de la mayoría de las fechas de pago (o de las OP si no hay egresos)."""
    fechas = [e.fecha for c in lote.casos.values() for e in c.egresos if e.fecha]
    fechas = fechas or [c.obligacion.fecha for c in lote.casos.values() if c.obligacion and c.obligacion.fecha]
    if not fechas:
        hoy = date.today()
        return Periodo(hoy.year, (hoy.month - 1) // 2 + 1)
    (anio, bim), _ = Counter((f.year, (f.month - 1) // 2 + 1) for f in fechas).most_common(1)[0]
    return Periodo(anio, bim)


# --------------------------------------------------------------------------- registros
@dataclass
class Registro:
    caso: Caso | None
    valores: dict = field(default_factory=dict)   # letra -> valor
    celdas: dict = field(default_factory=dict)    # letra -> Celda
    obs: list[str] = field(default_factory=list)
    cufe: str | None = None
    cufe_dudoso: bool = False


DIAN_CONSULTA = "https://catalogo-vpfe.dian.gov.co/document/searchqr?documentkey="


def nit_sin_dv(nit) -> int | str | None:
    if nit is None:
        return None
    s = str(nit).strip()
    s = s.split("-")[0] if re.search(r"\d-\d$", s) else s
    d = re.sub(r"\D", "", s)
    return int(d) if d else None


def _egreso_principal(caso: Caso):
    egs = [e for e in caso.egresos if e.fecha]
    return max(egs, key=lambda e: e.fecha) if egs else None  # el último pago (el que cierra la OP)


def construir_relacion(lote: Lote) -> list[Registro]:
    regs: list[Registro] = []
    for caso in sorted(lote.casos.values(), key=lambda c: (c.seq or 10**9, c.op or 0)):
        if caso.no_aplica:
            continue
        op = caso.obligacion
        eg = _egreso_principal(caso)
        dev = op.iva_devolucion if op else None
        alerta_egreso = any("dice OP" in a for a in caso.alertas)
        base = {
            "A": (caso.seq, Celda(OK) if caso.seq else Celda(NA, "El nombre del archivo no trae consecutivo")),
            "B": (eg.fecha if eg else None,
                  Celda(DIFF, f"Comprobante de egreso {eg.numero}: revise a qué OP corresponde") if eg and alerta_egreso
                  else Celda(OK, f"Comprobante de egreso {eg.numero}") if eg else Celda(NA, "Falta el comprobante de egreso")),
            "C": (caso.op, Celda(OK) if not caso.op_nombre or caso.op_nombre == caso.op
                  else Celda(DIFF, f"El nombre del archivo dice OP {caso.op_nombre}")),
        }
        if not caso.facturas:
            r = Registro(caso)
            for k, (v, c) in base.items():
                r.valores[k], r.celdas[k] = v, c
            for k in "DEFGHIJ":
                r.celdas[k] = Celda(NA, "No hay factura legible")
            r.valores["F"] = nit_sin_dv(op.nit) if op else None
            r.valores["G"] = op.beneficiario if op else caso.proveedor_nombre
            r.obs.append("No se encontró factura y la OP no registra 'Devolución de IVA': confirme si esta OP aplica "
                         "para la devolución." if not dev else "No se encontró factura.")
            r.obs.extend(caso.alertas)
            regs.append(r)
            continue

        suma_iva = sum(f.iva or 0 for f in caso.facturas)
        cuadra = dev is None or abs(suma_iva - dev) <= TOL
        for i, f in enumerate(caso.facturas):
            r = Registro(caso, cufe=f.cufe)
            for k, (v, c) in base.items():
                r.valores[k], r.celdas[k] = v, Celda(c.estado, c.nota)
            campos = {"D": ("numero", f.numero), "E": ("fecha", f.fecha), "F": ("nit", nit_sin_dv(f.nit or (op.nit if op else None))),
                      "G": ("razon_social", f.razon_social or (op.beneficiario if op else None)),
                      "H": ("base", f.base), "I": ("iva", f.iva), "J": ("total", f.total)}
            pag = f"pág. {f.pages[0]}" if f.pages else ""
            fuente = {"ocr": " (leída con OCR)", "llm": " (leída con LLM local)", "op": ""}.get(f.fuente, "")
            for k, (nombre, v) in campos.items():
                r.valores[k] = v
                if v is None:
                    r.celdas[k] = Celda(NA, "No se pudo leer en la factura")
                elif nombre in f.derivados:
                    r.celdas[k] = Celda(DIFF, f.derivados[nombre].capitalize())
                elif nombre == "nit" and not f.nit:
                    r.celdas[k] = Celda(DIFF, "Tomado de la OP")
                elif nombre == "razon_social" and not f.razon_social:
                    r.celdas[k] = Celda(DIFF, "Tomado de la OP")
                else:
                    r.celdas[k] = Celda(OK, f"Factura {f.numero or ''} {pag}{fuente}".strip())
            if not cuadra:
                r.celdas["I"] = Celda(DIFF, f"Suma IVA de las facturas de la OP {suma_iva:,.2f} ≠ Devolución de IVA de la OP {dev:,.2f}")
            h, iv, j = (r.valores[k] for k in "HIJ")
            if None not in (h, iv, j) and abs(h + iv - j) > TOL:
                r.obs.append(f"H + I ({h + iv:,.2f}) ≠ J ({j:,.2f}): la factura incluye otros impuestos o descuentos.")
            if "cufe" in f.derivados:
                r.obs.append(f"CUFE {f.derivados['cufe']}.")
                r.cufe_dudoso = True
            if not f.cufe and f.fuente != "op":
                r.obs.append("No se leyó el CUFE: verifique que sea factura electrónica (o documento equivalente) "
                             "y consúltela en la DIAN.")
            if f.fecha and eg and eg.fecha and f.fecha > eg.fecha:
                r.obs.append("La fecha de expedición es posterior a la fecha de pago.")
            for k in "DEFGHIJ":
                if r.celdas[k].estado != OK and r.celdas[k].nota:
                    r.obs.append(f"{k}: {r.celdas[k].nota}.")
            if i == 0:
                if not cuadra:
                    r.obs.append(f"IVA: la OP registra Devolución de IVA {dev:,.2f} y las facturas suman {suma_iva:,.2f}.")
                r.obs.extend(caso.alertas)
                r.obs.extend(f"Factura excluida {d}." for d in caso.descartadas)
                r.obs.extend(caso.errores)
            regs.append(r)
    # la misma factura electrónica (mismo CUFE) relacionada en más de una fila => posible doble cobro
    por_cufe: dict[str, list[Registro]] = {}
    for r in regs:
        for c in (r.cufe or "").split(" / "):
            if c:
                por_cufe.setdefault(c, []).append(r)
    for c, rs in por_cufe.items():
        if len(rs) > 1:
            ops = ", ".join(str(r.valores.get("C")) for r in rs)
            for r in rs:
                r.obs.append(f"CUFE repetido en {len(rs)} filas (OP {ops}): la misma factura estaría relacionada dos veces.")
                r.celdas["D"] = Celda(DIFF, "CUFE repetido en otra fila")
    return regs


def a_resultados(regs: list[Registro]) -> list[ResultadoFila]:
    """Adaptador para reutilizar la tabla de la interfaz."""
    from .validator import Fila
    out = []
    for i, r in enumerate(regs):
        out.append(ResultadoFila(Fila(FILA_DATOS + i, dict(r.valores)), r.celdas, r.obs, r.cufe))
    return out


# --------------------------------------------------------------------------- escritura
def _fmt_cols(ws, fila):
    for c in (2, 5):
        ws.cell(fila, c).number_format = "dd/mm/yyyy"
    for c in (8, 9, 10):
        ws.cell(fila, c).number_format = "#,##0.00"


def _totales(ws, fila_tot, ultima):
    ws.cell(fila_tot, 7, "SUMAS TOTALES")
    for c in "HIJ":
        ws[f"{c}{fila_tot}"] = f"=SUM({c}{FILA_DATOS}:{c}{ultima})"


def _preparar(periodo: Periodo, n: int):
    wb = openpyxl.load_workbook(PLANTILLA_GF16)
    ws = wb.worksheets[0]
    ws.title = f"{periodo.romano} {periodo.anio}"
    ws["A5"] = f"Año Gravable  {periodo.anio}  Período {periodo.romano}"
    ajustar_filas(ws, FILA_DATOS, 1, n, 10)
    una_pagina_de_ancho(ws)
    return wb, ws


def _hoja_alertas(wb, lote: Lote, regs: list[Registro] | None = None):
    wa = wb.create_sheet("Alertas del paquete")
    wa.append(["Tipo", "Archivo", "OP", "Detalle"])
    for c in wa[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = _fill("004A87")
    for d, e in lote.egresos_huerfanos:
        wa.append(["Egreso sin paquete OP", d.doc.archivo, e.op,
                   f"Comprobante de egreso {e.numero} del {e.fecha:%d/%m/%Y} paga la OP {e.op}, pero no hay PDF de esa OP en la carpeta. "
                   "Falta el paquete OP (OP + factura) o el egreso no pertenece a este lote." if e.fecha else
                   f"Comprobante de egreso {e.numero} de la OP {e.op} sin paquete OP."])
    for c in lote.sin_op:
        wa.append(["PDF sin OP legible", c.archivo, c.op_nombre, "No se encontró la Obligación Presupuestal dentro del PDF."])
    for c in sorted(lote.casos.values(), key=lambda c: c.seq or 0):
        for a in c.alertas:
            wa.append(["Alerta de la OP", c.archivo, c.op, a])
    for a in lote.alertas:
        wa.append(["General", "", "", a])
    for col, w in zip("ABCD", (22, 48, 10, 120)):
        wa.column_dimensions[col].width = w
    for row in wa.iter_rows(min_row=2):
        row[3].alignment = Alignment(wrap_text=True, vertical="top")


def escribir_relacion(regs: list[Registro], destino: Path, periodo: Periodo, lote: Lote, marcado: bool) -> dict:
    wb, ws = _preparar(periodo, len(regs))
    conteo = {OK: 0, DIFF: 0, NA: 0}
    if marcado:
        ref = ws.cell(6, 10)
        k = ws.cell(6, 11, "Observaciones")
        k.font, k.fill, k.border, k.alignment = copy(ref.font), copy(ref.fill), copy(ref.border), copy(ref.alignment)
        ws.column_dimensions["K"].width = 90
        l = ws.cell(6, 12, "CUFE (clic = consulta DIAN)")
        l.font, l.fill, l.border, l.alignment = copy(ref.font), copy(ref.fill), copy(ref.border), copy(ref.alignment)
        ws.column_dimensions["L"].width = 50
    for i, r in enumerate(regs):
        fila = FILA_DATOS + i
        for j, letra in enumerate(COLS, 1):
            v = r.valores.get(letra)
            ws.cell(fila, j).value = v
            if marcado and letra in r.celdas:
                c = r.celdas[letra]
                ws.cell(fila, j).fill = _fill(COLORES[c.estado])
                conteo[c.estado] += 1
                if c.nota and c.estado != OK:
                    ws.cell(fila, j).comment = Comment(c.nota, "Validador")
        _fmt_cols(ws, fila)
        if marcado:
            o = ws.cell(fila, 11, "\n".join(dict.fromkeys(r.obs)) or "OK")
            o.alignment = Alignment(wrap_text=True, vertical="top")
            o.font = Font(size=9)
            cu = ws.cell(fila, 12, r.cufe or "")
            cu.font = Font(size=8)
            cu.alignment = Alignment(wrap_text=True, vertical="top")
            if r.cufe and " / " not in r.cufe:
                cu.hyperlink = DIAN_CONSULTA + r.cufe
                cu.font = Font(size=8, color="0563C1", underline="single")
                if r.cufe_dudoso:
                    cu.fill = _fill(COLORES[DIFF])
                    cu.comment = Comment("CUFE leído con OCR: confirme que el enlace abra la factura correcta", "Validador")
            elif r.caso and not r.cufe:
                cu.value = "Sin CUFE"
                cu.fill = _fill(COLORES[DIFF])
    ultima = FILA_DATOS + len(regs) - 1
    _totales(ws, ultima + 1, ultima)
    ws.auto_filter.ref = f"A6:{'L' if marcado else 'J'}{ultima}"
    if marcado:
        _hoja_resumen(wb, regs, conteo, lote)
        _hoja_alertas(wb, lote, regs)
    wb.save(destino)
    return conteo


def _hoja_resumen(wb, regs, conteo, lote: Lote):
    wr = wb.create_sheet("Resumen")
    wr.append(["Color", "Significado", "Celdas"])
    for c in wr[1]:
        c.font = Font(bold=True)
    for estado, txt in ((OK, "Leído directamente del documento soporte"),
                        (DIFF, "Calculado, tomado de la OP o inconsistente: revisar (ver comentario / Observaciones)"),
                        (NA, "No se pudo leer / falta el documento")):
        wr.append(["", txt, conteo.get(estado, 0)])
        wr.cell(wr.max_row, 1).fill = _fill(COLORES[estado])
    wr.append([])
    iva = sum(r.valores.get("I") or 0 for r in regs)
    dev = sum((c.obligacion.iva_devolucion or 0) for c in lote.casos.values() if c.obligacion)
    no_aplica = [c for c in lote.casos.values() if c.no_aplica]
    filas = [("Paquetes OP procesados", len(lote.casos)),
             ("Facturas en la relación", len(regs)),
             ("Filas sin observaciones", sum(1 for r in regs if all(c.estado == OK for c in r.celdas.values()))),
             ("Total IVA de la relación", iva),
             ("Total 'Devolución de IVA' según las OP", dev),
             ("Diferencia", iva - dev),
             ("OP excluidas (no registran Devolución de IVA)", len(no_aplica)),
             ("Comprobantes de egreso sin paquete OP", len(lote.egresos_huerfanos)),
             ("PDF sin OP legible", len(lote.sin_op))]
    for t, v in filas:
        wr.append([t, v])
        if isinstance(v, float):
            wr.cell(wr.max_row, 2).number_format = "#,##0.00"
    wr.column_dimensions["A"].width = 42
    wr.column_dimensions["B"].width = 80


# --------------------------------------------------------------------------- corregido desde un Excel previo
def escribir_corregido(origen: Path, destino: Path, resultados: list[ResultadoFila], nuevas: list[Nueva]) -> dict:
    """Copia del GF-16 digitado con los valores que no coincidían reemplazados por los del PDF y las
    facturas faltantes agregadas al final. Sin colores: es la versión para radicar."""
    wb = openpyxl.load_workbook(origen)
    quitar_vinculos_externos(wb)
    ws = wb.worksheets[0]
    corregidas = 0
    for res in resultados:
        for letra, c in res.celdas.items():
            if c.estado == DIFF and c.valor is not None:
                v = nit_sin_dv(c.valor) if letra == "F" else c.valor
                ws[f"{letra}{res.fila.row}"].value = v
                corregidas += 1

    tot = next((r for r in range(FILA_DATOS, ws.max_row + 1)
                if str(ws.cell(r, 7).value or "").strip().upper() == "SUMAS TOTALES"), ws.max_row + 1)
    ultima_llena = max([r for r in range(FILA_DATOS, tot) if ws.cell(r, 3).value or ws.cell(r, 4).value] or [FILA_DATOS - 1])
    libres = tot - 1 - ultima_llena
    faltan = len(nuevas) - libres
    if faltan > 0:
        ajustar_filas(ws, FILA_DATOS, tot - FILA_DATOS, tot - FILA_DATOS + faltan, 10)
        tot += faltan
    for i, n in enumerate(nuevas):
        f, fila = n.factura, ultima_llena + 1 + i
        for j, v in enumerate([n.caso.seq, n.fecha_pago, n.op, f.numero, f.fecha, nit_sin_dv(f.nit),
                               f.razon_social, f.base, f.iva, f.total], 1):
            ws.cell(fila, j).value = v
        _fmt_cols(ws, fila)
    ultima = max(ultima_llena + len(nuevas), tot - 1)
    _totales(ws, tot, ultima)
    wb.save(destino)
    return {"corregidas": corregidas, "agregadas": len(nuevas)}


def nombre_salidas(carpeta: Path, periodo: Periodo, base: str | None = None) -> dict[str, Path]:
    base = base or f"GF-16 Formato Relación de Facturas - IVA {periodo.romano} Bimestre {periodo.anio}"
    return {"marcado": carpeta / f"{base} - MARCADO.xlsx",
            "corregido": carpeta / f"{base} - CORREGIDO.xlsx",
            "indice": carpeta / f"GD-FXX FORMATO DE INDICE ELECTRÓNICO {periodo.anio} {periodo.romano} BIMESTRE.xlsx"}
