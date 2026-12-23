"""Orquesta: PDFs -> casos -> (validación contra Excel | relación armada desde los PDF) -> salidas.

Salidas (en la carpeta elegida):
  * ... - MARCADO.xlsx    relación con colores, comentarios y observaciones (para revisar)
  * ... - CORREGIDO.xlsx  relación limpia con los datos de los PDF (para radicar)
  * GD-FXX ... INDICE ELECTRÓNICO ...xlsx  índice del expediente + hoja "Control documental"
"""
from pathlib import Path

from .cases import procesar_carpeta
from .excel_io import escribir, leer_filas
from .indice import escribir_indice
from .relacion import (Periodo, a_resultados, construir_relacion, detectar_periodo, escribir_corregido,
                       escribir_relacion, nombre_salidas)
from .validator import validar


def ejecutar(carpeta: Path, excel: Path | None = None, salida: Path | None = None, ocr=True, modelo_llm=None,
             progreso=None, periodo: str | None = None, indice=True, enlace: str | None = None) -> dict:
    """`salida`: carpeta donde dejar los archivos (por defecto, la carpeta de los PDF).
    Por compatibilidad, si `salida` termina en .xlsx se usa como nombre del Excel MARCADO."""
    carpeta = Path(carpeta)
    lote = procesar_carpeta(carpeta, ocr, modelo_llm, progreso)
    per = Periodo.desde_texto(periodo) if periodo else None
    per = per or detectar_periodo(lote)

    destino = Path(salida) if salida else carpeta
    base = None
    if destino.suffix.lower() == ".xlsx":
        base = destino.stem.replace(" - VALIDADO", "").replace(" - MARCADO", "")
        destino = destino.parent
    elif excel:
        base = Path(excel).stem
    destino.mkdir(parents=True, exist_ok=True)
    rutas = nombre_salidas(destino, per, base)

    if excel:
        filas = leer_filas(Path(excel))
        resultados, nuevas = validar(filas, lote.casos)
        sin_factura = [c.archivo for c in lote.casos.values() if not c.facturas]
        conteo = escribir(Path(excel), rutas["marcado"], resultados, nuevas, sin_factura, lote)
        corr = escribir_corregido(Path(excel), rutas["corregido"], resultados, nuevas)
        ops_excel = {f.v.get("C") for f in filas}
        regs = construir_relacion(lote)
        resumen = (f"Modo VALIDACIÓN · {len(filas)} filas del Excel | celdas OK={conteo['ok']} distintas={conteo['diff']} "
                   f"sin doc={conteo['na']} | corregidas={corr['corregidas']} | facturas agregadas={corr['agregadas']}")
        tabla = resultados
    else:
        regs = construir_relacion(lote)
        conteo = escribir_relacion(regs, rutas["marcado"], per, lote, marcado=True)
        escribir_relacion(regs, rutas["corregido"], per, lote, marcado=False)
        nuevas, ops_excel = [], set()
        iva = sum(r.valores.get("I") or 0 for r in regs)
        resumen = (f"Modo GENERACIÓN ({per.texto}) · {len(lote.casos)} paquetes OP → {len(regs)} facturas | "
                   f"IVA total {iva:,.2f} | verdes={conteo['ok']} amarillas={conteo['diff']} grises={conteo['na']}")
        tabla = a_resultados(regs)

    if lote.egresos_huerfanos:
        resumen += f" | egresos sin paquete OP={len(lote.egresos_huerfanos)}"
    if indice:
        escribir_indice(lote, per, rutas["indice"], rutas["corregido"], regs, enlace)
    return {"salida": rutas["marcado"], "corregido": rutas["corregido"], "indice": rutas["indice"] if indice else None,
            "carpeta": destino, "resultados": tabla, "nuevas": nuevas, "casos": lote.casos, "lote": lote,
            "registros": regs, "periodo": per, "resumen": resumen, "ops_excel": ops_excel}
