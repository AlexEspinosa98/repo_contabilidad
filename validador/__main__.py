"""Uso CLI:
    python -m validador CARPETA [--excel GF16.xlsx] [--salida CARPETA_SALIDA] [--periodo "V 2026"]
                                [--llm MODELO] [--sin-ocr] [--sin-indice] [--enlace URL]
CARPETA puede ser la carpeta del paquete (con subcarpetas OP/ y EGRESO/) o una carpeta con los PDF.
Sin --excel la relación GF-16 se arma desde los PDF; con --excel se valida y corrige ese archivo.
Sin argumentos abre la interfaz gráfica."""
import argparse
import multiprocessing
import sys
from pathlib import Path


def main():
    if len(sys.argv) == 1:
        from .gui import run
        return run()
    if sys.argv[1] == "--autoprueba":
        from .autoprueba import ejecutar as autoprueba
        sys.exit(autoprueba(Path(sys.argv[2]) if len(sys.argv) > 2 else None))
    from .service import ejecutar

    ap = argparse.ArgumentParser(prog="python -m validador")
    ap.add_argument("carpeta", type=Path)
    ap.add_argument("excel_pos", nargs="?", type=Path, help=argparse.SUPPRESS)  # forma antigua: CARPETA EXCEL
    ap.add_argument("--excel", type=Path, help="GF-16 digitado a validar (opcional)")
    ap.add_argument("--salida", type=Path, help="carpeta de salida (por defecto, la del paquete)")
    ap.add_argument("--periodo", help='bimestre, p. ej. "V 2026" (por defecto se detecta de las fechas de pago)')
    ap.add_argument("--llm", help="modelo de Ollama para facturas no estándar (ej. qwen2.5:3b)")
    ap.add_argument("--sin-ocr", action="store_true")
    ap.add_argument("--sin-indice", action="store_true")
    ap.add_argument("--enlace", help="enlace (SharePoint) del expediente para la columna Observaciones del índice")
    a = ap.parse_args()
    res = ejecutar(a.carpeta, a.excel or a.excel_pos, a.salida, ocr=not a.sin_ocr, modelo_llm=a.llm,
                   progreso=lambda i, n, s: print(f"[{i}/{n}] {s}", flush=True), periodo=a.periodo,
                   indice=not a.sin_indice, enlace=a.enlace)
    print(f"\n{res['resumen']}\nMarcado:   {res['salida']}\nCorregido: {res['corregido']}")
    if res["indice"]:
        print(f"Índice:    {res['indice']}")


if __name__ == "__main__":
    multiprocessing.freeze_support()
    main()
