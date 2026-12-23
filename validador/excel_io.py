"""Lectura del GF-16 original y escritura de la copia marcada (el original no se toca)."""
import re
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .validator import COLS, DIFF, NA, OK, Fila, Nueva, ResultadoFila

COLORES = {OK: "63BE7B", DIFF: "FFC000", NA: "A6A6A6", "nuevo": "5B9BD5"}
HEADER_ROW = 6


def _fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def leer_filas(ruta: Path) -> list[Fila]:
    wf = openpyxl.load_workbook(ruta)              # fórmulas
    wv = openpyxl.load_workbook(ruta, data_only=True)  # valores en caché
    sf, sv = wf.worksheets[0], wv.worksheets[0]
    filas = []
    for r in range(HEADER_ROW + 1, sf.max_row + 1):
        if str(sf.cell(r, 7).value or "").strip().upper() == "SUMAS TOTALES":
            break
        v = {}
        for i, letra in enumerate(COLS, 1):
            val = sv.cell(r, i).value
            if val is None and isinstance(sf.cell(r, i).value, str) and sf.cell(r, i).value.startswith("="):
                m = re.fullmatch(r"=([A-Z])(\d+)-([A-Z])(\d+)", sf.cell(r, i).value)  # =J12-I12
                if m:
                    a, b = sv[f"{m[1]}{m[2]}"].value, sv[f"{m[3]}{m[4]}"].value
                    val = a - b if None not in (a, b) else None
            v[letra] = val
        if v["C"] is not None or v["D"] is not None:
            filas.append(Fila(r, v))
    return filas


def _quitar_vinculos_externos(wb):
    """openpyxl no reescribe bien los libros con 'vínculos externos' (a otro .xlsx):
    deja referencias rotas y Excel pide reparar el archivo. Como este libro trae uno
    ya obsoleto y ninguna fórmula de la hoja lo usa, se retira antes de guardar la copia
    (el original nunca se toca)."""
    if not wb._external_links:
        return
    wb._external_links = []
    rotos = [n for n, dn in wb.defined_names.items() if "[1]" in (dn.value or "")]
    for n in rotos:
        del wb.defined_names[n]


def escribir(origen: Path, destino: Path, resultados: list[ResultadoFila], nuevas: list[Nueva],
             casos_sin_factura: list[str] | None = None, lote=None):
    wb = openpyxl.load_workbook(origen)
    _quitar_vinculos_externos(wb)
    ws = wb.worksheets[0]

    # columna K: observaciones
    ref = ws.cell(HEADER_ROW, 10)
    k = ws.cell(HEADER_ROW, 11, "Observaciones")
    k.font, k.fill, k.border, k.alignment = copy(ref.font), copy(ref.fill), copy(ref.border), copy(ref.alignment)
    ws.column_dimensions["K"].width = 90

    conteo = {OK: 0, DIFF: 0, NA: 0}
    for res in resultados:
        r = res.fila.row
        for letra, celda in res.celdas.items():
            c = ws[f"{letra}{r}"]
            c.fill = _fill(COLORES[celda.estado])
            conteo[celda.estado] += 1
            if celda.nota:
                c.comment = Comment(celda.nota, "Validador")
        obs = ws.cell(r, 11, "\n".join(res.obs) if res.obs else "OK")
        obs.alignment = Alignment(wrap_text=True, vertical="top")
        obs.font = Font(size=9)

    # hoja "Por agregar": facturas que están en los PDF pero no en el Excel
    wa = wb.create_sheet("Por agregar")
    enc = ["Fecha de Pago", "No. Obligación Presupuestal", "No. Factura", "Fecha de Expedición", "NIT del Proveedor",
           "Nombre o Razón Social", "Valor de la Transacción", "Valor IVA Pagado", "Valor Total Pagado", "Observaciones"]
    wa.append(enc)
    for c in wa[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    for n in nuevas:
        f = n.factura
        obs = [f"Factura en '{n.caso.archivo}' (pág. {f.pages[0]}) que no está en la relación: agregar."]
        if n.fecha_pago is None:
            obs.append("Falta Comprobante de Egreso: sin Fecha de Pago.")
        if not f.completa():
            obs.append("Extracción incompleta: revisar manualmente.")
        wa.append([n.fecha_pago, n.op, f.numero, f.fecha, f.nit, f.razon_social, f.base, f.iva, f.total, "\n".join(obs)])
        for c in wa[wa.max_row]:
            c.fill = _fill(COLORES["nuevo"])
        for col in (1, 4):
            wa.cell(wa.max_row, col).number_format = "dd/mm/yyyy"
        for col in (7, 8, 9):
            wa.cell(wa.max_row, col).number_format = "#,##0.00"
    for i, w in enumerate([13, 16, 16, 13, 15, 40, 18, 16, 18, 70], 1):
        wa.column_dimensions[get_column_letter(i)].width = w

    # hoja "Resumen"
    wr = wb.create_sheet("Resumen")
    wr.append(["Color", "Significado", "Celdas"])
    for c in wr[1]:
        c.font = Font(bold=True)
    for estado, txt in ((OK, "Coincide con el PDF"), (DIFF, "No coincide con el PDF (ver Observaciones / comentario)"),
                        (NA, "No verificable: falta el documento en la carpeta"), ("nuevo", "Por agregar (hoja 'Por agregar')")):
        wr.append(["", txt, conteo.get(estado, len(nuevas))])
        wr.cell(wr.max_row, 1).fill = _fill(COLORES[estado])
    wr.append([])
    wr.append(["Filas revisadas", len(resultados)])
    wr.append(["Filas con observaciones", sum(1 for r in resultados if r.obs)])
    wr.append(["Facturas por agregar", len(nuevas)])
    for s in casos_sin_factura or []:
        wr.append(["PDF sin factura legible", s])
    wr.column_dimensions["A"].width = 26
    wr.column_dimensions["B"].width = 62

    if lote is not None:
        from .relacion import _hoja_alertas
        _hoja_alertas(wb, lote)
    wb.save(destino)
    return conteo
