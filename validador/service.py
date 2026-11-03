"""Orquesta: PDFs -> casos -> validación -> Excel marcado."""
from pathlib import Path

from .cases import procesar_carpeta
from .excel_io import escribir, leer_filas
from .validator import validar


def ejecutar(carpeta: Path, excel: Path, salida: Path | None = None, ocr=True, modelo_llm=None, progreso=None) -> dict:
    salida = salida or excel.with_name(excel.stem + " - VALIDADO.xlsx")
    casos = procesar_carpeta(carpeta, ocr, modelo_llm, progreso)
    filas = leer_filas(excel)
    resultados, nuevas = validar(filas, casos)
    sin_factura = [c.archivo for c in casos.values() if not c.facturas]
    conteo = escribir(excel, salida, resultados, nuevas, sin_factura)
    resumen = (f"{len(filas)} filas | celdas OK={conteo['ok']} distintas={conteo['diff']} sin doc={conteo['na']} "
               f"| por agregar={len(nuevas)}")
    return {"salida": salida, "resultados": resultados, "nuevas": nuevas, "casos": casos, "resumen": resumen}
