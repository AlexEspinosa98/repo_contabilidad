"""Utilidades de openpyxl para trabajar sobre las plantillas oficiales sin romper su diseño.

openpyxl.insert_rows / delete_rows mueven valores y estilos, pero NO mueven celdas combinadas,
alturas de fila ni imágenes (escudo, firmas). `ajustar_filas` se encarga de eso para que el
bloque de firmas y los logos queden siempre debajo / encima de los datos, sin importar cuántas
filas tenga el bimestre.
"""
from copy import copy

from openpyxl.utils import get_column_letter


def quitar_vinculos_externos(wb):
    """Las plantillas traen vínculos a libros externos ya inexistentes; openpyxl los reescribe mal
    y Excel pide "reparar" el archivo. Ninguna fórmula de la hoja los usa: se retiran."""
    wb._external_links = []
    for n in [n for n, dn in wb.defined_names.items() if "[" in (dn.value or "") or "#REF" in (dn.value or "")]:
        del wb.defined_names[n]


def copiar_estilo(origen, destino):
    destino.font, destino.fill, destino.border = copy(origen.font), copy(origen.fill), copy(origen.border)
    destino.alignment, destino.number_format, destino.protection = copy(origen.alignment), origen.number_format, copy(origen.protection)


def ajustar_filas(ws, fila_ini: int, n_actual: int, n_nuevo: int, ncols: int | None = None):
    """Cambia el bloque de datos [fila_ini, fila_ini+n_actual) a n_nuevo filas, desplazando lo que
    está debajo (totales, firmas, imágenes, celdas combinadas). Las filas nuevas copian el estilo
    de la última fila de datos."""
    n_nuevo = max(n_nuevo, 1)
    delta = n_nuevo - n_actual
    if delta == 0:
        return
    ncols = ncols or ws.max_column
    pivote = fila_ini + n_actual          # primera fila debajo del bloque de datos
    ultima = pivote - 1                    # última fila de datos (modelo de estilo)

    # 1) celdas combinadas afectadas: se quitan ahora y se recalculan al final
    nuevos_rangos = []
    for cr in list(ws.merged_cells.ranges):
        corta = delta < 0 and cr.max_row >= fila_ini + n_nuevo
        if cr.max_row < ultima and not corta:
            continue                       # rango por encima de la zona que cambia
        ws.unmerge_cells(cr.coord)
        a, b, c, d = cr.min_col, cr.min_row, cr.max_col, cr.max_row
        if b >= pivote:                    # debajo de los datos: se desplaza
            b, d = b + delta, d + delta
        elif delta < 0 and b >= fila_ini + n_nuevo:
            continue                       # estaba en filas que se eliminan
        elif d >= ultima:                  # abarca hasta el final de los datos: se estira/encoge
            d = max(d + delta, b)
        else:                              # termina dentro de las filas que se eliminan
            d = fila_ini + n_nuevo - 1
        nuevos_rangos.append((a, b, c, d))

    # 2) alturas de fila: se calcula el mapa final antes de mover
    alturas, ocultas = {}, set()
    for r, dim in list(ws.row_dimensions.items()):
        if r >= pivote and dim.hidden:
            ocultas.add(r + delta)
        if dim.height is None:
            continue
        if r < pivote and (delta > 0 or r < fila_ini + n_nuevo):
            alturas[r] = dim.height
        elif r >= pivote:
            alturas[r + delta] = dim.height
    alto_dato = ws.row_dimensions[ultima].height
    if delta > 0 and alto_dato:
        for r in range(pivote, pivote + delta):
            alturas[r] = alto_dato
    estilos = [ws.cell(ultima, c) for c in range(1, ncols + 1)]
    estilos = [(copy(x.font), copy(x.fill), copy(x.border), copy(x.alignment), x.number_format) for x in estilos]

    # 3) mover filas
    if delta < 0:
        ws.delete_rows(fila_ini + n_nuevo, -delta)
    else:
        ws.insert_rows(pivote, delta)
        for r in range(pivote, pivote + delta):
            for c, (f, fi, b, al, nf) in enumerate(estilos, 1):
                cell = ws.cell(r, c)
                cell.font, cell.fill, cell.border, cell.alignment, cell.number_format = copy(f), copy(fi), copy(b), copy(al), nf

    for r in list(ws.row_dimensions.keys()):
        if r >= fila_ini:
            ws.row_dimensions[r].height = None
            ws.row_dimensions[r].hidden = False
    for r, h in alturas.items():
        ws.row_dimensions[r].height = h
    for r in ocultas:
        ws.row_dimensions[r].hidden = True

    # 4) volver a combinar
    for a, b, c, d in nuevos_rangos:
        if d > b or c > a:
            ws.merge_cells(start_row=b, start_column=a, end_row=d, end_column=c)

    # 5) imágenes (anclas base 0): las que están debajo del bloque bajan/suben con él
    for img in ws._images:
        anc = img.anchor
        desde = getattr(anc, "_from", None)
        if desde is not None and desde.row >= pivote - 1:
            for p in (desde, getattr(anc, "to", None)):
                if p is not None:
                    p.row = max(p.row + delta, 0)

    # 6) área de impresión y formatos condicionales del bloque viejo
    if ws.print_area:
        ws.print_area = f"A1:{get_column_letter(ncols)}{ws.max_row}"
    ws.conditional_formatting._cf_rules.clear()


def limpiar_fila(ws, fila: int, ncols: int):
    for c in range(1, ncols + 1):
        ws.cell(fila, c).value = None


def mostrar_filas(ws, desde: int, hasta: int):
    """Quita el 'oculto' que dejan los filtros de la plantilla en el bloque de datos."""
    for r in range(desde, hasta + 1):
        ws.row_dimensions[r].hidden = False


def una_pagina_de_ancho(ws, horizontal=True):
    """Impresión: todas las columnas en el ancho de la hoja, tantas páginas de alto como haga falta."""
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    if horizontal:
        ws.page_setup.orientation = "landscape"
