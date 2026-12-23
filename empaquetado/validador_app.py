"""Punto de entrada del ejecutable (PyInstaller).

Sin argumentos abre la interfaz; con argumentos funciona como la línea de comandos
(`ValidadorGF16.exe CARPETA --salida SALIDA`). freeze_support() es obligatorio en Windows para
que el procesamiento en paralelo (ProcessPoolExecutor) funcione dentro del .exe.
"""
import multiprocessing

if __name__ == "__main__":
    multiprocessing.freeze_support()
    from validador.__main__ import main

    main()
