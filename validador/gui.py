"""Interfaz PyQt5: elegir carpeta + Excel, validar y previsualizar el resultado."""
import os
import subprocess
import sys
from pathlib import Path

from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QBrush, QColor, QIcon, QPixmap
from PyQt5.QtWidgets import (QApplication, QCheckBox, QComboBox, QFileDialog, QHBoxLayout, QLabel,
                             QLineEdit, QMainWindow, QMessageBox, QProgressBar, QPushButton,
                             QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget)

from .ayuda import Ayuda
from .excel_io import COLORES
from .llm_fallback import MODELO_DEFECTO, modelos_disponibles
from .marca import AZUL, DORADO, ESCUDO, ESCUDO_BLANCO, QSS
from .service import ejecutar
from .validator import COLS


class Worker(QThread):
    progreso = pyqtSignal(int, int, str)
    listo = pyqtSignal(dict)
    error = pyqtSignal(str)

    def __init__(self, carpeta, excel, salida, ocr, modelo):
        super().__init__()
        self.args = (carpeta, excel, salida, ocr, modelo)

    def run(self):
        carpeta, excel, salida, ocr, modelo = self.args
        try:
            self.listo.emit(ejecutar(carpeta, excel, salida, ocr, modelo, self.progreso.emit))
        except Exception as e:  # se muestra al usuario en vez de matar el hilo
            self.error.emit(f"{type(e).__name__}: {e}")


def _swatch(hexcolor: str, texto: str) -> QLabel:
    l = QLabel(f" {texto} ")
    l.setStyleSheet(
        f"background:#{hexcolor}; color:#1A1A1A; border:2px solid #4D4D4D; border-radius:4px; "
        "padding:4px 12px; font-weight:700;"
    )
    return l


class Ventana(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Validador GF-16 — Universidad del Magdalena")
        if ESCUDO.exists():
            self.setWindowIcon(QIcon(str(ESCUDO)))
        self.resize(1280, 800)
        self.setStyleSheet(QSS)
        self.salida = None

        central = QWidget()
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        root.addWidget(self._cabecera())

        cuerpo = QVBoxLayout()
        cuerpo.setContentsMargins(16, 14, 16, 14)
        cuerpo.setSpacing(10)

        self.carpeta, self.excel = QLineEdit(), QLineEdit()
        for e in (self.carpeta, self.excel):
            e.setReadOnly(True)
        b1, b2 = QPushButton("Carpeta de PDF…"), QPushButton("Excel GF-16…")
        b1.clicked.connect(self.pick_carpeta)
        b2.clicked.connect(self.pick_excel)
        self.chk_ocr = QCheckBox("OCR si el PDF es escaneado")
        self.chk_ocr.setChecked(True)
        self.chk_llm = QCheckBox("LLM local (Ollama) para facturas no estándar:")
        self.cmb = QComboBox()
        modelos = modelos_disponibles() or ["(Ollama no disponible)"]
        self.cmb.addItems(modelos)
        if MODELO_DEFECTO in modelos:
            self.cmb.setCurrentText(MODELO_DEFECTO)
        self.cmb.setEnabled(False)
        self.chk_llm.toggled.connect(self.cmb.setEnabled)
        self.btn = QPushButton("Validar")
        self.btn.clicked.connect(self.validar)
        self.btn_abrir = QPushButton("Abrir Excel validado")
        self.btn_abrir.setEnabled(False)
        self.btn_abrir.clicked.connect(self.abrir)
        self.bar, self.lbl = QProgressBar(), QLabel("Seleccione la carpeta de PDF y el Excel GF-16.")

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(11)
        self.tabla.setHorizontalHeaderLabels(["Fila"] + list(COLS[1:]) + ["Observaciones"])
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)

        def fila(*w):
            h = QHBoxLayout()
            for x in w:
                h.addWidget(x)
            return h

        leyenda = fila(
            QLabel("Significado:"),
            _swatch(COLORES["ok"], "Coincide"),
            _swatch(COLORES["diff"], "No coincide"),
            _swatch(COLORES["na"], "Falta documento"),
            _swatch(COLORES["nuevo"], "Por agregar"),
        )
        leyenda.addStretch()

        cuerpo.addLayout(fila(b1, self.carpeta))
        cuerpo.addLayout(fila(b2, self.excel))
        cuerpo.addLayout(fila(self.chk_ocr, self.chk_llm, self.cmb))
        cuerpo.addLayout(fila(self.btn, self.btn_abrir))
        cuerpo.addWidget(self.bar)
        cuerpo.addWidget(self.lbl)
        cuerpo.addLayout(leyenda)
        cuerpo.addWidget(self.tabla)

        cuerpo_w = QWidget()
        cuerpo_w.setLayout(cuerpo)
        root.addWidget(cuerpo_w)
        self.setCentralWidget(central)

    def _cabecera(self) -> QWidget:
        cab = QWidget()
        cab.setObjectName("Cabecera")
        cab.setFixedHeight(72)
        h = QHBoxLayout(cab)
        h.setContentsMargins(18, 10, 18, 10)
        if ESCUDO_BLANCO.exists():
            logo = QLabel()
            logo.setPixmap(QPixmap(str(ESCUDO_BLANCO)).scaledToHeight(52, Qt.SmoothTransformation))
            h.addWidget(logo)
        textos = QVBoxLayout()
        t = QLabel("Validador GF-16 · Universidad del Magdalena")
        t.setObjectName("Titulo")
        s = QLabel("Relación de Facturas — Devolución de IVA")
        s.setObjectName("Subtitulo")
        textos.addWidget(t)
        textos.addWidget(s)
        h.addLayout(textos)
        h.addStretch()
        ayuda = QPushButton("Ayuda")
        ayuda.setObjectName("BotonAyuda")
        ayuda.clicked.connect(lambda: Ayuda(self).exec_())
        h.addWidget(ayuda, alignment=Qt.AlignVCenter)
        return cab

    def pick_carpeta(self):
        d = QFileDialog.getExistingDirectory(self, "Carpeta con los PDF")
        if d:
            self.carpeta.setText(d)

    def pick_excel(self):
        f, _ = QFileDialog.getOpenFileName(self, "Excel GF-16", "", "Excel (*.xlsx)")
        if f:
            self.excel.setText(f)

    def validar(self):
        if not self.carpeta.text() or not self.excel.text():
            return QMessageBox.warning(self, "Faltan datos", "Seleccione la carpeta y el Excel.")
        excel = Path(self.excel.text())
        salida = Path(QFileDialog.getSaveFileName(self, "Guardar Excel validado",
                      str(excel.with_name(excel.stem + " - VALIDADO.xlsx")), "Excel (*.xlsx)")[0] or "")
        if not salida.name:
            return
        modelo = self.cmb.currentText() if self.chk_llm.isChecked() and self.cmb.isEnabled() else None
        self.btn.setEnabled(False)
        self.w = Worker(Path(self.carpeta.text()), excel, salida, self.chk_ocr.isChecked(), modelo)
        self.w.progreso.connect(lambda i, n, s: (self.bar.setMaximum(n), self.bar.setValue(i), self.lbl.setText(f"Leyendo {s}")))
        self.w.listo.connect(self.mostrar)
        self.w.error.connect(lambda m: (self.btn.setEnabled(True), QMessageBox.critical(self, "Error", m)))
        self.w.start()

    def mostrar(self, res):
        self.btn.setEnabled(True)
        self.salida = res["salida"]
        self.btn_abrir.setEnabled(True)
        self.lbl.setText(res["resumen"] + f"\nGuardado en: {self.salida}")
        self.tabla.setRowCount(len(res["resultados"]))
        for i, r in enumerate(res["resultados"]):
            self.tabla.setItem(i, 0, QTableWidgetItem(str(r.fila.row)))
            for j, c in enumerate(COLS[1:], 1):
                v = r.fila.v.get(c)
                it = QTableWidgetItem("" if v is None else v.strftime("%d/%m/%Y") if hasattr(v, "strftime") else str(v))
                if c in r.celdas:
                    it.setBackground(QBrush(QColor("#" + COLORES[r.celdas[c].estado])))
                    it.setToolTip(r.celdas[c].nota)
                self.tabla.setItem(i, j, it)
            self.tabla.setItem(i, 10, QTableWidgetItem(" | ".join(r.obs) or "OK"))
        self.tabla.resizeColumnsToContents()
        self.tabla.setColumnWidth(10, 600)

    def abrir(self):
        if sys.platform == "darwin":
            subprocess.run(["open", str(self.salida)])
        elif os.name == "nt":
            os.startfile(self.salida)
        else:
            subprocess.run(["xdg-open", str(self.salida)])


def run():
    app = QApplication(sys.argv)
    v = Ventana()
    v.show()
    sys.exit(app.exec_())
