"""Uso CLI: python -m validador CARPETA EXCEL [--salida X.xlsx] [--llm MODELO] [--sin-ocr]
Sin argumentos abre la interfaz gráfica."""
import argparse
import sys
from pathlib import Path

from .service import ejecutar


def main():
    if len(sys.argv) == 1:
        from .gui import run
        return run()
    ap = argparse.ArgumentParser()
    ap.add_argument("carpeta", type=Path)
    ap.add_argument("excel", type=Path)
    ap.add_argument("--salida", type=Path)
    ap.add_argument("--llm", help="modelo de Ollama para facturas no estándar (ej. qwen2.5:3b)")
    ap.add_argument("--sin-ocr", action="store_true")
    a = ap.parse_args()
    res = ejecutar(a.carpeta, a.excel, a.salida, ocr=not a.sin_ocr, modelo_llm=a.llm,
                   progreso=lambda i, n, s: print(f"[{i}/{n}] {s}"))
    print(f"\nGuardado: {res['salida']}\n{res['resumen']}")


main()
