"""Genera las plantillas limpias (sin datos de bimestres anteriores) que usa la app:
    validador/plantillas/GF-16.xlsx          <- formato Relación de Facturas (GF-16)
    validador/plantillas/GD-FXX_indice.xlsx  <- formato Índice Electrónico (GD-FXX)
Uso: python scripts/crear_plantillas.py GF16_ORIGEN.xlsx INDICE_ORIGEN.xlsx
Solo se necesita volver a correr si Gestión Documental o Contabilidad cambian el formato oficial."""
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import PatternFill

sys.path.insert(0, str(Path(__file__).parent.parent))
from validador.xlsx_util import ajustar_filas, mostrar_filas, quitar_vinculos_externos  # noqa: E402

DESTINO = Path(__file__).parent.parent / "validador" / "plantillas"


def fin_datos(ws, col, texto, desde):
    for r in range(desde, ws.max_row + 1):
        if str(ws.cell(r, col).value or "").strip().upper() == texto:
            return r
    raise SystemExit(f"No se encontró '{texto}' en la columna {col}")


def gf16(origen: Path):
    wb = openpyxl.load_workbook(origen)
    quitar_vinculos_externos(wb)
    ws = wb.worksheets[0]
    tot = fin_datos(ws, 7, "SUMAS TOTALES", 7)
    mostrar_filas(ws, 1, ws.max_row)
    ajustar_filas(ws, 7, tot - 7, 1, 10)
    for c in range(1, 12):
        ws.cell(7, c).value = None
        ws.cell(7, c).fill = PatternFill()
    ws.auto_filter.ref = "A6:J7"
    wb.save(DESTINO / "GF-16.xlsx")


def indice(origen: Path):
    wb = openpyxl.load_workbook(origen)
    quitar_vinculos_externos(wb)
    ws = wb.worksheets[0]
    tot = fin_datos(ws, 1, "TOTAL", 18)
    mostrar_filas(ws, 1, ws.max_row)
    ajustar_filas(ws, 18, tot - 18, 1, 10)
    for c in range(1, 11):
        if ws.cell(18, c).coordinate not in ws.merged_cells or c == 9:
            ws.cell(18, c).value = None
            ws.cell(18, c).hyperlink = None
    wb.save(DESTINO / "GD-FXX_indice.xlsx")


if __name__ == "__main__":
    DESTINO.mkdir(exist_ok=True)
    gf16(Path(sys.argv[1]))
    indice(Path(sys.argv[2]))
    print("Plantillas creadas en", DESTINO)
