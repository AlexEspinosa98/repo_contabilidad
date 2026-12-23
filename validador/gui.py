"""Interfaz PyQt5: elegir el paquete de PDF (y opcionalmente un GF-16 digitado), procesar y revisar.

Genera en la carpeta de salida: relación MARCADA, relación CORREGIDA e Índice Electrónico (GD-FXX).
"""
import os
import subprocess
import sys
from pathlib import Path

from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QBrush, QColor, QIcon, QPixmap
from PyQt5.QtWidgets import (QApplication, QCheckBox, QComboBox, QFileDialog, QGridLayout, QHBoxLayout,
                             QLabel, QLineEdit, QMainWindow, QMessageBox, QProgressBar, QPushButton,
                             QTableWidget, QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget)

from .ayuda import Ayuda
from .excel_io import COLORES
from .indice import COLOR_ESTADO, ROJO, estado_caso
from .llm_fallback import MODELO_DEFECTO, modelos_disponibles
from .marca import ESCUDO, ESCUDO_BLANCO, QSS
from .service import ejecutar
from .validator import COLS


class Worker(QThread):
    progreso = pyqtSignal(int, int, str)
    listo = pyqtSignal(dict)
    error = pyqtSignal(str)

    def __init__(self, **kw):
        super().__init__()
        self.kw = kw

    def run(self):
        try:
            self.listo.emit(ejecutar(progreso=self.progreso.emit, **self.kw))
        except Exception as e:  # se muestra al usuario en vez de matar el hilo
            import traceback
            traceback.print_exc()
            self.error.emit(f"{type(e).__name__}: {e}")


def _swatch(hexcolor: str, texto: str) -> QLabel:
    lbl = QLabel(f" {texto} ")
    lbl.setStyleSheet(
        f"background:#{hexcolor}; color:#1A1A1A; border:2px solid #4D4D4D; border-radius:4px; "
        "padding:4px 12px; font-weight:700;"
    )
    return lbl


def _tabla(encabezados: list[str]) -> QTableWidget:
    t = QTableWidget()
    t.setColumnCount(len(encabezados))
    t.setHorizontalHeaderLabels(encabezados)
    t.setEditTriggers(QTableWidget.NoEditTriggers)
    t.setAlternatingRowColors(False)
    t.setWordWrap(True)
    return t


def _ajustar(t: QTableWidget, maximo=260, ultima=640):
    t.resizeColumnsToContents()
    for c in range(t.columnCount() - 1):
        t.setColumnWidth(c, min(t.columnWidth(c), maximo))
    t.setColumnWidth(t.columnCount() - 1, ultima)


def _abrir(ruta):
    if not ruta:
        return
    if sys.platform == "darwin":
        subprocess.run(["open", str(ruta)])
    elif os.name == "nt":
        os.startfile(ruta)
    else:
        subprocess.run(["xdg-open", str(ruta)])


class Ventana(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Validador GF-16 — Universidad del Magdalena")
        if ESCUDO.exists():
            self.setWindowIcon(QIcon(str(ESCUDO)))
        self.resize(1320, 860)
        self.setStyleSheet(QSS)
        self.res = None

        central = QWidget()
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        root.addWidget(self._cabecera())

        cuerpo = QVBoxLayout()
        cuerpo.setContentsMargins(16, 14, 16, 14)
        cuerpo.setSpacing(8)

        # --- entradas
        self.carpeta, self.excel, self.salida = QLineEdit(), QLineEdit(), QLineEdit()
        for e in (self.carpeta, self.excel, self.salida):
            e.setReadOnly(True)
        self.carpeta.setPlaceholderText("Carpeta del paquete (con subcarpetas OP y EGRESO) o carpeta con los PDF")
        self.excel.setPlaceholderText("Opcional: GF-16 ya digitado para validarlo. Vacío = se arma la relación desde los PDF")
        self.salida.setPlaceholderText("Por defecto, la misma carpeta del paquete")
        b_carp, b_xl, b_sal = QPushButton("Carpeta de PDF…"), QPushButton("Excel GF-16…"), QPushButton("Carpeta de salida…")
        b_carp.clicked.connect(self.pick_carpeta)
        b_xl.clicked.connect(self.pick_excel)
        b_sal.clicked.connect(self.pick_salida)
        b_quitar = QPushButton("Quitar")
        b_quitar.setToolTip("No usar Excel: armar la relación desde los PDF")
        b_quitar.clicked.connect(lambda: self.excel.clear())

        self.periodo = QLineEdit()
        self.periodo.setPlaceholderText("Automático (ej. V 2026)")
        self.periodo.setMaximumWidth(180)
        self.enlace = QLineEdit()
        self.enlace.setPlaceholderText("Opcional: enlace SharePoint del expediente (columna Observaciones del índice)")

        self.chk_ocr = QCheckBox("OCR si el PDF es escaneado")
        self.chk_ocr.setChecked(True)
        self.chk_indice = QCheckBox("Generar Índice Electrónico (GD-FXX)")
        self.chk_indice.setChecked(True)
        self.chk_llm = QCheckBox("LLM local (Ollama) para facturas no estándar:")
        self.cmb = QComboBox()
        modelos = modelos_disponibles() or ["(Ollama no disponible)"]
        self.cmb.addItems(modelos)
        if MODELO_DEFECTO in modelos:
            self.cmb.setCurrentText(MODELO_DEFECTO)
        self.cmb.setEnabled(False)
        self.chk_llm.toggled.connect(self.cmb.setEnabled)

        g = QGridLayout()
        g.setHorizontalSpacing(8)
        g.addWidget(b_carp, 0, 0)
        g.addWidget(self.carpeta, 0, 1, 1, 3)
        g.addWidget(b_xl, 1, 0)
        g.addWidget(self.excel, 1, 1, 1, 2)
        g.addWidget(b_quitar, 1, 3)
        g.addWidget(b_sal, 2, 0)
        g.addWidget(self.salida, 2, 1, 1, 3)
        g.addWidget(QLabel("Bimestre:"), 3, 0, alignment=Qt.AlignRight)
        g.addWidget(self.periodo, 3, 1)
        g.addWidget(self.enlace, 3, 2, 1, 2)
        g.setColumnStretch(2, 1)
        cuerpo.addLayout(g)

        def fila(*w):
            h = QHBoxLayout()
            for x in w:
                h.addWidget(x)
            return h

        opciones = fila(self.chk_ocr, self.chk_indice, self.chk_llm, self.cmb)
        opciones.addStretch()
        cuerpo.addLayout(opciones)

        # --- acciones
        self.btn = QPushButton("Procesar paquete")
        self.btn.clicked.connect(self.procesar)
        self.b_marcado = QPushButton("Abrir MARCADO")
        self.b_corregido = QPushButton("Abrir CORREGIDO")
        self.b_indice = QPushButton("Abrir ÍNDICE")
        self.b_carpeta = QPushButton("Abrir carpeta")
        for b, k in ((self.b_marcado, "salida"), (self.b_corregido, "corregido"), (self.b_indice, "indice"),
                     (self.b_carpeta, "carpeta")):
            b.setEnabled(False)
            b.clicked.connect(lambda _=False, k=k: _abrir(self.res.get(k) if self.res else None))
        acciones = fila(self.btn, self.b_marcado, self.b_corregido, self.b_indice, self.b_carpeta)
        acciones.addStretch()
        cuerpo.addLayout(acciones)

        self.bar, self.lbl = QProgressBar(), QLabel("Seleccione la carpeta del paquete de PDF.")
        self.lbl.setWordWrap(True)
        self.lbl.setTextInteractionFlags(Qt.TextSelectableByMouse)
        cuerpo.addWidget(self.bar)
        cuerpo.addWidget(self.lbl)

        leyenda = fila(
            QLabel("Significado:"),
            _swatch(COLORES["ok"], "Coincide / leído del soporte"),
            _swatch(COLORES["diff"], "Revisar (distinto, calculado o tomado de la OP)"),
            _swatch(COLORES["na"], "Falta documento / no legible"),
            _swatch(COLORES["nuevo"], "Por agregar"),
        )
        leyenda.addStretch()
        cuerpo.addLayout(leyenda)

        # --- resultados en pestañas
        self.tabs = QTabWidget()
        nombres = {"B": "Fecha pago", "C": "OP", "D": "No. factura", "E": "Fecha exp.", "F": "NIT", "G": "Razón social",
                   "H": "Base", "I": "IVA", "J": "Total"}
        self.tabla = _tabla(["Fila"] + [f"{c} · {nombres.get(c, '')}" for c in COLS[1:]] + ["CUFE", "Observaciones"])
        self.tabla_control = _tabla(["No.", "OP", "Proveedor", "Estado", "OP", "Factura(s)", "Egreso", "Fecha pago",
                                     "IVA OP", "IVA facturas", "Qué falta / qué revisar"])
        self.tabla_alertas = _tabla(["Tipo", "Archivo", "OP", "Detalle"])
        self.tabs.addTab(self.tabla, "Relación de facturas")
        self.tabs.addTab(self.tabla_control, "Control documental")
        self.tabs.addTab(self.tabla_alertas, "Alertas del paquete")
        cuerpo.addWidget(self.tabs, 1)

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
        s = QLabel("Recuperación de IVA — Relación de Facturas e Índice Electrónico")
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

    # ------------------------------------------------------------------ selección
    def pick_carpeta(self):
        d = QFileDialog.getExistingDirectory(self, "Carpeta del paquete (OP / EGRESO) o carpeta con los PDF")
        if d:
            self.carpeta.setText(d)
            from .cases import localizar
            op, eg = localizar(Path(d))
            n_op = len(list(op.glob("*.pdf")))
            n_eg = len(list(eg.glob("*.pdf"))) if eg else 0
            self.lbl.setText(f"Paquetes OP: {n_op} PDF en '{op.name}'"
                             + (f" · Comprobantes de egreso: {n_eg} PDF en '{eg.name}'" if eg else
                                " · (sin carpeta EGRESO: se buscarán los egresos dentro de cada PDF)"))

    def pick_excel(self):
        f, _ = QFileDialog.getOpenFileName(self, "Excel GF-16 a validar (opcional)", self.carpeta.text(), "Excel (*.xlsx)")
        if f:
            self.excel.setText(f)

    def pick_salida(self):
        d = QFileDialog.getExistingDirectory(self, "Carpeta donde guardar los Excel", self.carpeta.text())
        if d:
            self.salida.setText(d)

    # ------------------------------------------------------------------ proceso
    def procesar(self):
        if not self.carpeta.text():
            return QMessageBox.warning(self, "Faltan datos", "Seleccione la carpeta del paquete de PDF.")
        modelo = self.cmb.currentText() if self.chk_llm.isChecked() and self.cmb.isEnabled() else None
        self.btn.setEnabled(False)
        for b in (self.b_marcado, self.b_corregido, self.b_indice, self.b_carpeta):
            b.setEnabled(False)
        self.bar.setValue(0)
        self.w = Worker(carpeta=Path(self.carpeta.text()),
                        excel=Path(self.excel.text()) if self.excel.text() else None,
                        salida=Path(self.salida.text()) if self.salida.text() else None,
                        ocr=self.chk_ocr.isChecked(), modelo_llm=modelo,
                        periodo=self.periodo.text().strip() or None, indice=self.chk_indice.isChecked(),
                        enlace=self.enlace.text().strip() or None)
        self.w.progreso.connect(lambda i, n, s: (self.bar.setMaximum(n), self.bar.setValue(i),
                                                 self.lbl.setText(f"Leyendo {i}/{n}: {s}")))
        self.w.listo.connect(self.mostrar)
        self.w.error.connect(lambda m: (self.btn.setEnabled(True), QMessageBox.critical(self, "Error", m)))
        self.w.start()

    def mostrar(self, res):
        self.res = res
        self.btn.setEnabled(True)
        self.b_marcado.setEnabled(True)
        self.b_corregido.setEnabled(True)
        self.b_carpeta.setEnabled(True)
        self.b_indice.setEnabled(bool(res.get("indice")))
        if not self.periodo.text():
            self.periodo.setPlaceholderText(f"Automático: {res['periodo'].romano} {res['periodo'].anio}")
        self.lbl.setText(res["resumen"] + f"\nArchivos guardados en: {res['carpeta']}")
        self._llenar_relacion(res["resultados"])
        self._llenar_control(res)
        self._llenar_alertas(res["lote"])

    def _llenar_relacion(self, resultados):
        t = self.tabla
        t.setRowCount(len(resultados))
        con_cufe = any(getattr(r, "cufe", None) for r in resultados)  # en modo validación no se lee el CUFE
        for i, r in enumerate(resultados):
            t.setItem(i, 0, QTableWidgetItem(str(r.fila.row)))
            for j, c in enumerate(COLS[1:], 1):
                v = r.fila.v.get(c)
                if isinstance(v, float):
                    txt = f"{v:,.2f}"
                elif hasattr(v, "strftime"):
                    txt = v.strftime("%d/%m/%Y")
                else:
                    txt = "" if v is None else str(v)
                it = QTableWidgetItem(txt)
                if c in r.celdas:
                    it.setBackground(QBrush(QColor("#" + COLORES[r.celdas[c].estado])))
                    it.setToolTip(r.celdas[c].nota)
                t.setItem(i, j, it)
            cufe = getattr(r, "cufe", None)
            it = QTableWidgetItem(cufe[:16] + "…" if cufe else ("Sin CUFE" if con_cufe else ""))
            it.setToolTip(cufe or ("No se leyó el CUFE de la factura" if con_cufe else ""))
            if con_cufe and not cufe:
                it.setBackground(QBrush(QColor("#" + COLORES["diff"])))
            t.setItem(i, 10, it)
            t.setItem(i, 11, QTableWidgetItem(" | ".join(dict.fromkeys(r.obs)) or "OK"))
        _ajustar(t)

    def _llenar_control(self, res):
        lote, regs = res["lote"], res["registros"]
        casos = sorted(lote.casos.values(), key=lambda c: (c.seq or 10**9, c.op or 0))
        t = self.tabla_control
        t.setRowCount(len(casos) + len(lote.egresos_huerfanos))
        colores = COLOR_ESTADO
        for i, c in enumerate(casos):
            est, notas = estado_caso(c, regs)
            op = c.obligacion
            legibles = [f for f in c.facturas if f.fuente != "op"]
            pago = max((e.fecha for e in c.egresos if e.fecha), default=None)
            iva_f = sum(f.iva or 0 for f in c.facturas)
            vals = [c.seq, c.op, (op.beneficiario if op else "") or c.proveedor_nombre, est, "✔" if c.ops else "✘",
                    ", ".join(str(f.numero) for f in legibles) or "✘ no legible",
                    ", ".join(dict.fromkeys(e.numero for e in c.egresos if e.numero)) or "✘",
                    pago.strftime("%d/%m/%Y") if pago else "", f"{op.iva_devolucion:,.2f}" if op and op.iva_devolucion else "",
                    f"{iva_f:,.2f}", " | ".join(dict.fromkeys(notas))]
            for j, v in enumerate(vals):
                it = QTableWidgetItem("" if v is None else str(v))
                if j == 3:
                    it.setBackground(QBrush(QColor("#" + colores[est])))
                t.setItem(i, j, it)
        for k, (d, e) in enumerate(lote.egresos_huerfanos, len(casos)):
            vals = [d.seq, e.op, "", "INCOMPLETO", "✘", "✘", e.numero, e.fecha.strftime("%d/%m/%Y") if e.fecha else "",
                    "", "", f"{d.doc.archivo}: egreso de la OP {e.op} sin paquete OP (falta OP + factura)."]
            for j, v in enumerate(vals):
                it = QTableWidgetItem("" if v is None else str(v))
                if j == 3:
                    it.setBackground(QBrush(QColor("#" + ROJO)))
                t.setItem(k, j, it)
        _ajustar(t)

    def _llenar_alertas(self, lote):
        filas = [("Egreso sin paquete OP", d.doc.archivo, e.op,
                  f"Comprobante {e.numero} paga la OP {e.op}: no hay PDF de esa OP en la carpeta.")
                 for d, e in lote.egresos_huerfanos]
        filas += [("PDF sin OP legible", c.archivo, c.op_nombre, "No se encontró la Obligación Presupuestal.") for c in lote.sin_op]
        for c in sorted(lote.casos.values(), key=lambda c: c.seq or 0):
            filas += [("Alerta de la OP", c.archivo, c.op, a) for a in c.alertas]
        filas += [("General", "", "", a) for a in lote.alertas]
        t = self.tabla_alertas
        t.setRowCount(len(filas))
        for i, f in enumerate(filas):
            for j, v in enumerate(f):
                t.setItem(i, j, QTableWidgetItem("" if v is None else str(v)))
        _ajustar(t, 320, 820)
        self.tabs.setTabText(2, f"Alertas del paquete ({len(filas)})")


def run():
    app = QApplication(sys.argv)
    v = Ventana()
    v.show()
    sys.exit(app.exec_())
