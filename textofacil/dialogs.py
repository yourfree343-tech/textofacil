"""Cuadros de diálogo: configurar página, párrafo, tabla, enlace, imagen y buscar/reemplazar."""
from PySide6.QtCore import Signal
from PySide6.QtGui import QTextDocument
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox, QDoubleSpinBox, QFormLayout,
                               QGridLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton, QRadioButton, QSpinBox,
                               QVBoxLayout)

PAPER = [("A4", 210, 297), ("A5", 148, 210), ("A3", 297, 420), ("Carta", 215.9, 279.4), ("Legal", 215.9, 355.6),
         ("Sobre DL", 110, 220)]
MARGINS = [("Normal (2,5 cm)", 25, 25, 25, 25), ("Word normal (2,5 × 3 cm)", 25, 30, 25, 30),
           ("Estrecho (1,27 cm)", 12.7, 12.7, 12.7, 12.7), ("Ancho (2,54 × 5,08 cm)", 25.4, 50.8, 25.4, 50.8)]


def _buttons(dlg, ok_text="Aceptar"):
    bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    bb.button(QDialogButtonBox.Ok).setText(ok_text)
    bb.button(QDialogButtonBox.Cancel).setText("Cancelar")
    bb.accepted.connect(dlg.accept)
    bb.rejected.connect(dlg.reject)
    return bb


def _cm(v=2.5, lo=0, hi=20):
    s = QDoubleSpinBox()
    s.setRange(lo, hi)
    s.setDecimals(2)
    s.setSingleStep(0.1)
    s.setSuffix(" cm")
    s.setValue(v)
    return s


class PageSetupDialog(QDialog):
    def __init__(self, parent, page):
        super().__init__(parent)
        self.setWindowTitle("Configurar página")
        f = QFormLayout(self)
        f.setSpacing(10)
        w, h = page["w"], page["h"]
        portrait = h >= w
        self.paper = QComboBox()
        for name, pw, ph in PAPER:
            self.paper.addItem(f"{name} ({pw:g} × {ph:g} mm)", (pw, ph))
        self.paper.addItem("Personalizado", None)
        short, long_ = min(w, h), max(w, h)
        idx = next((i for i, (_, pw, ph) in enumerate(PAPER) if abs(pw - short) < 1 and abs(ph - long_) < 1), len(PAPER))
        self.paper.setCurrentIndex(idx)
        self.cw = QDoubleSpinBox()
        self.ch = QDoubleSpinBox()
        for s, v in ((self.cw, short), (self.ch, long_)):
            s.setRange(50, 1000)
            s.setSuffix(" mm")
            s.setDecimals(1)
            s.setValue(v)
        size_row = QHBoxLayout()
        size_row.addWidget(self.cw)
        size_row.addWidget(QLabel("×"))
        size_row.addWidget(self.ch)
        self.portrait = QRadioButton("Vertical")
        self.landscape = QRadioButton("Horizontal")
        (self.portrait if portrait else self.landscape).setChecked(True)
        orow = QHBoxLayout()
        orow.addWidget(self.portrait)
        orow.addWidget(self.landscape)
        orow.addStretch()
        self.preset = QComboBox()
        self.preset.addItem("(elegir…)")
        for m in MARGINS:
            self.preset.addItem(m[0], m[1:])
        t, r, b, l = page["margins"]
        self.mt, self.mr, self.mb, self.ml = _cm(t / 10), _cm(r / 10), _cm(b / 10), _cm(l / 10)
        g = QGridLayout()
        g.addWidget(QLabel("Arriba"), 0, 0)
        g.addWidget(self.mt, 0, 1)
        g.addWidget(QLabel("Abajo"), 0, 2)
        g.addWidget(self.mb, 0, 3)
        g.addWidget(QLabel("Izquierda"), 1, 0)
        g.addWidget(self.ml, 1, 1)
        g.addWidget(QLabel("Derecha"), 1, 2)
        g.addWidget(self.mr, 1, 3)
        self.numbers = QCheckBox("Número de página abajo, en el centro")
        self.numbers.setChecked(bool(page.get("page_numbers")))
        f.addRow("Tamaño", self.paper)
        f.addRow("", size_row)
        f.addRow("Orientación", orow)
        f.addRow("Márgenes", self.preset)
        f.addRow("", g)
        f.addRow("", self.numbers)
        f.addRow(_buttons(self))
        self.paper.currentIndexChanged.connect(self._paper)
        self.preset.currentIndexChanged.connect(self._preset)
        self._paper(self.paper.currentIndex())

    def _paper(self, i):
        d = self.paper.itemData(i)
        custom = d is None
        self.cw.setEnabled(custom)
        self.ch.setEnabled(custom)
        if d:
            self.cw.setValue(d[0])
            self.ch.setValue(d[1])

    def _preset(self, i):
        d = self.preset.itemData(i)
        if d:
            t, r, b, l = d
            self.mt.setValue(t / 10)
            self.mr.setValue(r / 10)
            self.mb.setValue(b / 10)
            self.ml.setValue(l / 10)

    def result_page(self, page):
        w, h = self.cw.value(), self.ch.value()
        if self.landscape.isChecked():
            w, h = h, w
        p = type(page)(**page)
        p["w"], p["h"] = w, h
        p["margins"] = [self.mt.value() * 10, self.mr.value() * 10, self.mb.value() * 10, self.ml.value() * 10]
        p["page_numbers"] = self.numbers.isChecked()
        return p


class ParagraphDialog(QDialog):
    def __init__(self, parent, bf, px_per_pt):
        super().__init__(parent)
        self.setWindowTitle("Párrafo")
        self.k = px_per_pt
        f = QFormLayout(self)
        f.setSpacing(10)
        self.left = _cm(bf.leftMargin() / (96 / 2.54), -5, 20)
        self.first = _cm(bf.textIndent() / (96 / 2.54), -5, 20)
        self.before = QSpinBox()
        self.after = QSpinBox()
        for s, v in ((self.before, bf.topMargin()), (self.after, bf.bottomMargin())):
            s.setRange(0, 200)
            s.setSuffix(" pt")
            s.setValue(round(v / px_per_pt))
        self.line = QComboBox()
        self.line.setEditable(True)
        for v in ("1,0", "1,15", "1,5", "2,0", "2,5", "3,0"):
            self.line.addItem(v)
        lh = bf.lineHeight() / 100 if bf.lineHeightType() == 1 and bf.lineHeight() > 0 else 1.0
        self.line.setCurrentText(f"{lh:.2f}".rstrip("0").rstrip(".").replace(".", ",") if lh != 1 else "1,0")
        f.addRow("Sangría izquierda", self.left)
        f.addRow("Primera línea", self.first)
        f.addRow("Espacio antes", self.before)
        f.addRow("Espacio después", self.after)
        f.addRow("Interlineado", self.line)
        n = QLabel("Primera línea negativa = sangría francesa.")
        n.setObjectName("muted")
        f.addRow("", n)
        f.addRow(_buttons(self))

    def line_value(self):
        try:
            return max(0.5, min(5.0, float(self.line.currentText().replace(",", "."))))
        except ValueError:
            return 1.0


class TableDialog(QDialog):
    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("Insertar tabla")
        f = QFormLayout(self)
        self.rows = QSpinBox()
        self.cols = QSpinBox()
        self.rows.setRange(1, 200)
        self.cols.setRange(1, 30)
        self.rows.setValue(3)
        self.cols.setValue(3)
        self.header = QCheckBox("Primera fila como encabezado (negrita)")
        self.header.setChecked(True)
        f.addRow("Filas", self.rows)
        f.addRow("Columnas", self.cols)
        f.addRow("", self.header)
        f.addRow(_buttons(self, "Insertar"))


class LinkDialog(QDialog):
    def __init__(self, parent, text="", url=""):
        super().__init__(parent)
        self.setWindowTitle("Enlace")
        self.setMinimumWidth(420)
        f = QFormLayout(self)
        self.text = QLineEdit(text)
        self.url = QLineEdit(url)
        self.url.setPlaceholderText("https://…")
        f.addRow("Texto", self.text)
        f.addRow("Dirección", self.url)
        f.addRow(_buttons(self))

    def href(self):
        u = self.url.text().strip()
        if u and "://" not in u and not u.startswith(("mailto:", "#")):
            u = ("mailto:" + u) if "@" in u and " " not in u else "https://" + u
        return u


class ImageSizeDialog(QDialog):
    def __init__(self, parent, w, h):
        super().__init__(parent)
        self.setWindowTitle("Tamaño de la imagen")
        self.ratio = h / w if w else 1
        f = QFormLayout(self)
        self.w = QDoubleSpinBox()
        self.h = QDoubleSpinBox()
        for s, v in ((self.w, w), (self.h, h)):
            s.setRange(0.5, 100)
            s.setDecimals(1)
            s.setSuffix(" cm")
            s.setValue(v / (96 / 2.54))
        self.keep = QCheckBox("Mantener la proporción")
        self.keep.setChecked(True)
        f.addRow("Ancho", self.w)
        f.addRow("Alto", self.h)
        f.addRow("", self.keep)
        f.addRow(_buttons(self))
        self._lock = False
        self.w.valueChanged.connect(lambda v: self._sync(self.h, v * self.ratio))
        self.h.valueChanged.connect(lambda v: self._sync(self.w, v / self.ratio))

    def _sync(self, other, v):
        if self._lock or not self.keep.isChecked():
            return
        self._lock = True
        other.setValue(v)
        self._lock = False


class FindDialog(QDialog):
    """Buscar y reemplazar (no modal: se puede seguir escribiendo)."""
    message = Signal(str)

    def __init__(self, parent, get_editor):
        super().__init__(parent)
        self.setWindowTitle("Buscar y reemplazar")
        self.get_editor = get_editor
        self.setMinimumWidth(440)
        lay = QVBoxLayout(self)
        f = QFormLayout()
        self.find = QLineEdit()
        self.repl = QLineEdit()
        f.addRow("Buscar", self.find)
        f.addRow("Reemplazar por", self.repl)
        lay.addLayout(f)
        opts = QHBoxLayout()
        self.case = QCheckBox("Mayúsculas y minúsculas")
        self.whole = QCheckBox("Palabras completas")
        opts.addWidget(self.case)
        opts.addWidget(self.whole)
        opts.addStretch()
        lay.addLayout(opts)
        self.info = QLabel("")
        self.info.setObjectName("muted")
        lay.addWidget(self.info)
        row = QHBoxLayout()
        b_prev = QPushButton("Anterior")
        b_next = QPushButton("Siguiente")
        b_next.setDefault(True)
        b_rep = QPushButton("Reemplazar")
        b_all = QPushButton("Reemplazar todo")
        for b in (b_prev, b_next, b_rep, b_all):
            row.addWidget(b)
        lay.addLayout(row)
        b_next.clicked.connect(lambda: self.find_step(False))
        b_prev.clicked.connect(lambda: self.find_step(True))
        b_rep.clicked.connect(self.replace_one)
        b_all.clicked.connect(self.replace_all)
        self.find.returnPressed.connect(lambda: self.find_step(False))

    def _flags(self, back=False):
        fl = QTextDocument.FindFlag(0)
        if self.case.isChecked():
            fl |= QTextDocument.FindCaseSensitively
        if self.whole.isChecked():
            fl |= QTextDocument.FindWholeWords
        if back:
            fl |= QTextDocument.FindBackward
        return fl

    def find_step(self, back=False):
        ed = self.get_editor()
        text = self.find.text()
        if not ed or not text:
            return False
        if ed.find(text, self._flags(back)):
            self.info.setText("")
            return True
        # vuelta al principio (o al final)
        c = ed.textCursor()
        c.movePosition(c.MoveOperation.End if back else c.MoveOperation.Start)
        ed.setTextCursor(c)
        if ed.find(text, self._flags(back)):
            self.info.setText("Se ha dado la vuelta al documento.")
            return True
        self.info.setText("No se ha encontrado.")
        return False

    def _matches(self, c):
        sel = c.selectedText()
        t = self.find.text()
        return sel == t if self.case.isChecked() else sel.lower() == t.lower()

    def replace_one(self):
        ed = self.get_editor()
        if not ed:
            return
        c = ed.textCursor()
        if c.hasSelection() and self._matches(c):
            c.insertText(self.repl.text())
        self.find_step(False)

    def replace_all(self):
        ed = self.get_editor()
        text = self.find.text()
        if not ed or not text:
            return
        doc = ed.document()
        c = doc.find(text, 0, self._flags())
        n = 0
        edit = ed.textCursor()
        edit.beginEditBlock()
        while not c.isNull():
            c.insertText(self.repl.text())
            n += 1
            c = doc.find(text, c.position(), self._flags())
        edit.endEditBlock()
        self.info.setText(f"{n} reemplazos." if n != 1 else "1 reemplazo.")


SYMBOLS = "€ £ $ ¢ © ® ™ « » “ ” ‘ ’ — – … • · ° ± × ÷ ≠ ≈ ≤ ≥ ½ ¼ ¾ ² ³ ¹ ‰ § ¶ † µ ← → ↑ ↓ ✓ ✗ ★ ♥ ☎ ✉ ñ Ñ ç Ç ü Ü ¿ ¡ ª º"


def symbol_list():
    return SYMBOLS.split()



class HeaderFooterDialog(QDialog):
    """Encabezado y pie de página: tres huecos cada uno, con botones para los campos."""
    PRESETS = [("(elegir un modelo…)", None),
               ("Número de página abajo en el centro", (["", "", ""], ["", "{p}", ""])),
               ("«Página X de Y» abajo a la derecha", (["", "", ""], ["", "", "Página {p} de {n}"])),
               ("Título arriba y número abajo", (["{titulo}", "", "{fecha}"], ["", "{p}", ""])),
               ("Sin encabezado ni pie", (["", "", ""], ["", "", ""]))]

    def __init__(self, parent, head, foot, title="", focus="header"):
        super().__init__(parent)
        self.setWindowTitle("Encabezado y pie de página")
        self.setMinimumWidth(640)
        self._title = title
        lay = QVBoxLayout(self)
        self.preset = QComboBox()
        for name, data in self.PRESETS:
            self.preset.addItem(name, data)
        self.preset.currentIndexChanged.connect(self._preset)
        lay.addWidget(self.preset)
        g = QGridLayout()
        g.addWidget(QLabel(""), 0, 0)
        for k, t in enumerate(("Izquierda", "Centro", "Derecha")):
            lab = QLabel(t)
            lab.setObjectName("muted")
            g.addWidget(lab, 0, k + 1)
        self.edits = {}
        for row, (part, name, vals) in enumerate((("header", "Encabezado", head), ("footer", "Pie", foot)), 1):
            g.addWidget(QLabel(name), row, 0)
            for k in range(3):
                e = QLineEdit(vals[k].replace("\n", " / "))
                e.setPlaceholderText("(vacío)")
                g.addWidget(e, row, k + 1)
                self.edits[(part, k)] = e
        lay.addLayout(g)
        row = QHBoxLayout()
        row.addWidget(QLabel("Insertar en la casilla elegida:"))
        for tok, label in (("{p}", "Nº de página"), ("{n}", "Total de páginas"), ("{fecha}", "Fecha")):
            b = QPushButton(label)
            b.clicked.connect(lambda _=False, t=tok: self._insert(t))
            row.addWidget(b)
        row.addStretch()
        lay.addLayout(row)
        n = QLabel("Para escribir varias líneas en una casilla, sepáralas con « / ». Los campos {p}, {n} y {fecha} "
                   "se cambian por el número de página, el total y la fecha de hoy.")
        n.setObjectName("muted")
        n.setWordWrap(True)
        lay.addWidget(n)
        lay.addWidget(_buttons(self))
        self._last = self.edits[(focus, 1)]
        for e in self.edits.values():
            e.installEventFilter(self)
        self._last.setFocus()

    def eventFilter(self, obj, ev):
        if ev.type() == ev.Type.FocusIn and isinstance(obj, QLineEdit):
            self._last = obj
        return False

    def _insert(self, tok):
        self._last.insert(tok)
        self._last.setFocus()

    def _preset(self, i):
        d = self.preset.itemData(i)
        if not d:
            return
        for part, vals in zip(("header", "footer"), d):
            for k in range(3):
                self.edits[(part, k)].setText(vals[k].replace("{titulo}", self._title))

    def values(self):
        out = {}
        for part in ("header", "footer"):
            out[part] = [" / ".join(x.strip() for x in self.edits[(part, k)].text().split(" / ")).strip()
                         .replace(" / ", "\n") for k in range(3)]
        return out["header"], out["footer"]


class PropertiesDialog(QDialog):
    def __init__(self, parent, props, info_rows):
        super().__init__(parent)
        self.setWindowTitle("Propiedades del documento")
        self.setMinimumWidth(460)
        from .docxio import PROPS
        f = QFormLayout(self)
        self.edits = {}
        for k, label in PROPS:
            e = QLineEdit(props.get(k, ""))
            f.addRow(label, e)
            self.edits[k] = e
        for a, b in info_rows:
            v = QLabel(b)
            v.setObjectName("muted")
            f.addRow(a, v)
        n = QLabel("Se guardan dentro del documento de Word (Archivo › Información en Word).")
        n.setObjectName("muted")
        n.setWordWrap(True)
        f.addRow(n)
        f.addRow(_buttons(self))

    def values(self):
        return {k: e.text().strip() for k, e in self.edits.items() if e.text().strip()}


class TemplateDialog(QDialog):
    def __init__(self, parent, templates):
        super().__init__(parent)
        self.setWindowTitle("Nuevo desde plantilla")
        from PySide6.QtWidgets import QListWidget, QListWidgetItem
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Elige una plantilla. Cambia los textos entre corchetes por los tuyos."))
        self.list = QListWidget()
        for key, name, desc in templates:
            it = QListWidgetItem(f"{name}\n{desc}")
            it.setData(256, key)
            self.list.addItem(it)
        self.list.setCurrentRow(0)
        self.list.setMinimumSize(420, 300)
        self.list.itemDoubleClicked.connect(lambda _i: self.accept())
        lay.addWidget(self.list)
        lay.addWidget(_buttons(self, "Crear"))

    def key(self):
        it = self.list.currentItem()
        return it.data(256) if it else None
