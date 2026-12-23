# -*- mode: python ; coding: utf-8 -*-
# Ejecutable portable (carpeta) del Validador GF-16.  Uso:  pyinstaller empaquetado/ValidadorGF16.spec
import os
from pathlib import Path

ROOT = Path(SPECPATH).parent
ICONO = ROOT / "empaquetado" / "escudo.ico"

a = Analysis(
    [str(ROOT / "empaquetado" / "validador_app.py")],
    pathex=[str(ROOT)],
    datas=[(str(ROOT / "validador" / "plantillas"), "validador/plantillas"),
           (str(ROOT / "validador" / "assets"), "validador/assets")],
    hiddenimports=["validador.gui", "validador.service", "validador.relacion", "validador.indice",
                   "validador.cases", "validador.xlsx_util", "openpyxl.cell._writer"],
    excludes=["tkinter", "matplotlib", "numpy.tests", "PyQt5.QtWebEngineWidgets", "PyQt5.QtWebEngineCore",
              "PyQt5.QtQml", "PyQt5.QtQuick", "PyQt5.Qt3DCore", "PyQt5.QtMultimedia", "PyQt5.QtBluetooth"],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True,
    name="ValidadorGF16",
    console=False,          # aplicación de ventana (sin consola negra)
    icon=str(ICONO) if ICONO.exists() and os.name == "nt" else None,
    upx=False,
)
coll = COLLECT(exe, a.binaries, a.datas, name="ValidadorGF16", upx=False)
