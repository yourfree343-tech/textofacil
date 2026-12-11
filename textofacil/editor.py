"""El editor: un QTextEdit con vista de páginas (hojas blancas con su tamaño y márgenes reales).

Truco de la paginación: el QTextDocument tiene un tamaño de página con alto, y entonces Qt reparte las líneas
en páginas y repite los márgenes del marco raíz en cada una. QTextEdit borra el alto de página cada vez que
recalcula el ancho (al redimensionar), así que se vuelve a poner en `_fix_page`. Las páginas se pintan
seguidas; entre una y otra se dibuja una franja gris encima del margen, que siempre está vacío.
"""
import re
import webbrowser

from PySide6.QtCore import QEvent, QSizeF, Qt, QTimer, QUrl, Signal
from PySide6.QtGui import (QColor, QFont, QImage, QPainter, QSyntaxHighlighter, QTextCharFormat, QTextCursor,
                           QTextDocument, QTextFormat, QTextImageFormat, QTextListFormat)
from PySide6.QtWidgets import QTextEdit

from . import docxio, headfoot
from . import styles as S

MM = 96 / 25.4
GAP = 18

# autocorrección: lo que se cambia al pulsar espacio, Intro o Tab detrás de una palabra
AUTO_TOKENS = {"(c)": "©", "(C)": "©", "(r)": "®", "(R)": "®", "(tm)": "™", "(TM)": "™", "->": "→", "<-": "←",
               "=>": "⇒", "--": "–", "1/2": "½", "1/4": "¼", "3/4": "¾"}
ABBREV = {"etc.", "pág.", "págs.", "p.", "ej.", "aprox.", "núm.", "n.º", "tel.", "sr.", "sra.", "srta.", "dr.", "dra.",
          "vs.", "art.", "cap.", "vol.", "av.", "avda.", "c/.", "d.", "dña.", "ud.", "uds.", "fig.", "s.a.", "s.l."}
OPENERS = "¿¡\"'«“‘(["
LOWER = "abcdefghijklmnopqrstuvwxyzáéíóúüñç"
UPPER = "ABCDEFGHIJKLMNOPQRSTUVWXYZÁÉÍÓÚÜÑÇ"


class SpellHighlighter(QSyntaxHighlighter):
    def __init__(self, document, speller):
        super().__init__(document)
        self.speller = speller
        self.enabled = True
        self.fmt = QTextCharFormat()
        self.fmt.setUnderlineStyle(QTextCharFormat.SpellCheckUnderline)
        self.fmt.setUnderlineColor(QColor("#e11d48"))

    def highlightBlock(self, text):
        if not self.enabled or not text.strip():
            return
        try:
            for e in self.speller.check(text.replace("￼", " ")):
                self.setFormat(e.start, e.length, self.fmt)
        except Exception:
            pass


DOC_EXT = (".docx", ".doc", ".odt", ".txt", ".md", ".html", ".htm")


class PageEdit(QTextEdit):
    pagesChanged = Signal()
    openRequested = Signal(str)      # documento arrastrado encima: se abre en otra pestaña
    headerRequested = Signal(str)    # doble clic en el margen de arriba o de abajo: «header» o «footer»
    painterDone = Signal()           # se ha aplicado «Copiar formato»

    def __init__(self, doc, page, speller=None, pal=None):
        super().__init__()
        self.setObjectName("page")
        self.page = page
        self.pal = pal or {}
        self.speller = speller
        # Qt copia la fuente del widget (la de la hoja de estilos de la app) como fuente por defecto del
        # documento: se guarda la buena y se repone siempre (ver _keep_font).
        self.doc_font = QFont(doc.defaultFont())
        self.setDocument(doc)
        self._keep_font()
        self.setAcceptRichText(True)
        self.setFrameShape(QTextEdit.NoFrame)
        self.setTabChangesFocus(False)
        self.setMouseTracking(True)
        self.setCursorWidth(2)
        self.highlighter = SpellHighlighter(doc, speller) if speller else None
        self._pages = 0
        self.autocorrect = True
        self.paint_fmt = None        # formato copiado con «Copiar formato», pendiente de aplicar
        doc.contentsChanged.connect(self._contents_changed)
        doc.documentLayout().documentSizeChanged.connect(lambda *_: self._check_pages())
        self.apply_page()

    # ================================================================ página
    def page_px(self):
        return self.page["w"] * MM, self.page["h"] * MM

    def apply_page(self):
        pw, ph = self.page_px()
        docxio.frame_margins(self.document(), self.page)
        self.setLineWrapMode(QTextEdit.FixedPixelWidth)
        self.setLineWrapColumnOrWidth(int(round(pw)))
        self._fix_page()
        self._update_margins()
        self.viewport().update()

    def _fix_page(self):
        pw, ph = self.page_px()
        d = self.document()
        if d.pageSize() != QSizeF(pw, ph):
            d.setPageSize(QSizeF(pw, ph))

    def _update_margins(self):
        pw, _ = self.page_px()
        sb = self.verticalScrollBar().sizeHint().width() if self.verticalScrollBar().isVisible() else 0
        side = max(16, int((self.width() - sb - pw) / 2))
        self.setViewportMargins(side, GAP, side, GAP)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._update_margins()
        self._fix_page()

    def _keep_font(self):
        d = self.document()
        if d.defaultFont() != self.doc_font:
            was = d.isModified()
            d.setDefaultFont(self.doc_font)
            d.setModified(was)

    def changeEvent(self, e):
        super().changeEvent(e)
        if e.type() == QEvent.FontChange:
            self._keep_font()

    def set_theme(self, pal):
        self.pal = pal
        self.setStyleSheet(f"QTextEdit#page {{ background: {pal['canvas']}; color: black; border: none; padding: 0; "
                           f"selection-background-color: #b4d2ff; selection-color: black; }}")
        vp = self.viewport()
        p = vp.palette()
        p.setColor(vp.backgroundRole(), QColor("white"))
        p.setColor(p.ColorRole.Text, QColor("black"))
        vp.setPalette(p)
        vp.setAutoFillBackground(True)
        vp.setStyleSheet("background: white; color: black;")
        self._keep_font()
        self.viewport().update()

    def page_count(self):
        return max(1, self.document().pageCount())

    def current_page(self):
        _, ph = self.page_px()
        r = self.cursorRect()
        y = r.center().y() + self.verticalScrollBar().value()
        return min(self.page_count(), int(y // ph) + 1)

    def _check_pages(self):
        n = self.page_count()
        if n != self._pages:
            self._pages = n
            self.viewport().update()
        self.pagesChanged.emit()

    def _contents_changed(self):
        self._fix_page()

    def paintEvent(self, e):
        super().paintEvent(e)
        pw, ph = self.page_px()
        p = QPainter(self.viewport())
        canvas = QColor(self.pal.get("canvas", "#e7e9ec"))
        off = self.verticalScrollBar().value()
        w = self.viewport().width()
        n = self.page_count()
        for k in range(1, n):
            y = k * ph - off
            if -GAP < y < self.viewport().height() + GAP:
                p.fillRect(0, int(y - GAP / 2), w, GAP, canvas)
                p.fillRect(0, int(y - GAP / 2), w, 1, QColor(0, 0, 0, 30))
                p.fillRect(0, int(y + GAP / 2) - 1, w, 1, QColor(0, 0, 0, 30))
        end = n * ph - off
        if end < self.viewport().height():
            p.fillRect(0, int(end), w, self.viewport().height() - int(end) + 1, canvas)
        vh = self.viewport().height()
        headfoot.draw_leaders(p, self.document(), off, off + vh, -off)
        if headfoot.has_any(self.page):
            fam = self.document().defaultFont().family()
            for k in range(n):
                top = k * ph - off
                if top + ph < 0 or top > self.viewport().height():
                    continue
                headfoot.draw(p, self.page, k, n, fam, top=top, color="#6b7280")
        p.end()

    def scroll_to_block(self, block):
        c = QTextCursor(block)
        self.setTextCursor(c)
        y = self.document().documentLayout().blockBoundingRect(block).top()
        self.verticalScrollBar().setValue(int(max(0, y - 30)))
        self.setFocus()

    def mouseDoubleClickEvent(self, e):
        _, ph = self.page_px()
        y = e.position().y() + self.verticalScrollBar().value()
        area = headfoot.area_at(self.page, y % ph)
        if area:
            self.headerRequested.emit(area)
            return
        super().mouseDoubleClickEvent(e)

    # ================================================================ teclado y ratón
    def leave_link(self):
        """Al final de un enlace, lo que se escriba ya no es parte de él (como en Word)."""
        c = self.textCursor()
        cf = self.currentCharFormat()
        if c.hasSelection() or not cf.isAnchor():
            return
        if not c.atBlockEnd():
            n = QTextCursor(c)
            n.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
            nf = n.charFormat()
            if nf.isAnchor() and nf.anchorHref() == cf.anchorHref():
                return          # dentro del enlace: se sigue escribiendo en él
        f = QTextCharFormat(cf)
        f.setAnchor(False)
        f.setAnchorHref("")
        f.clearForeground()
        f.setFontUnderline(False)
        self.setCurrentCharFormat(f)

    def keyPressEvent(self, e):
        cur = self.textCursor()
        k = e.key()
        if e.text() and (e.text().isprintable() or k in (Qt.Key_Return, Qt.Key_Enter)):
            self.leave_link()
            cur = self.textCursor()
        # Tab en una lista: cambia el nivel
        if k in (Qt.Key_Tab, Qt.Key_Backtab) and cur.currentList() and not cur.hasSelection() \
                and cur.atBlockStart():
            self.change_list_level(-1 if (k == Qt.Key_Backtab or e.modifiers() & Qt.ShiftModifier) else 1)
            return
        if k in (Qt.Key_Return, Qt.Key_Enter) and e.modifiers() & Qt.ControlModifier:
            self.insert_page_break()
            return
        if k == Qt.Key_Escape and self.paint_fmt is not None:
            self.paint_fmt = None
            self.viewport().setCursor(Qt.IBeamCursor)
            self.painterDone.emit()
            return
        if self.autocorrect and k in (Qt.Key_Space, Qt.Key_Return, Qt.Key_Enter, Qt.Key_Tab) \
                and not (e.modifiers() & Qt.ControlModifier) and not cur.hasSelection():
            if not (k == Qt.Key_Tab and cur.currentList() and cur.atBlockStart()):
                self.auto_correct()
        if k in (Qt.Key_Return, Qt.Key_Enter) and not (e.modifiers() & Qt.ShiftModifier):
            key = cur.blockFormat().property(S.STYLE_PROP)
            at_end = cur.atBlockEnd()
            super().keyPressEvent(e)
            # tras un título, el párrafo nuevo es Normal (como en Word)
            if key in ("title", "subtitle", "h1", "h2", "h3") and at_end:
                c = self.textCursor()
                S.apply_style(c, "normal", self.document().defaultFont())
                c.setBlockFormat(self._normal_block(c.blockFormat()))
                self.setTextCursor(c)
            return
        super().keyPressEvent(e)

    def auto_correct(self):
        """Corrige la palabra que acaba justo antes del cursor (como la autocorrección de Word)."""
        c = self.textCursor()
        b = c.block()
        pos = c.positionInBlock()
        text = b.text()[:pos]
        m = re.search(r"(\S+)$", text)
        if not m:
            return
        word, start = m.group(1), m.start(1)
        new = AUTO_TOKENS.get(word, word)
        if new == word:
            for k, v in (("(c)", "©"), ("(r)", "®"), ("(tm)", "™")):
                new = new.replace(k, v)
            if new.endswith("...") and not new.endswith("...."):
                new = new[:-3] + "…"
            lead = len(new) - len(new.lstrip(OPENERS))
            core = new[lead:]
            plain = not re.search(r"[\d@/\\_]|\.\w|://", core)
            # DOs MAyúsculas al principio
            if plain and len(core) >= 3 and core[0] in UPPER and core[1] in UPPER and core[2] in LOWER \
                    and all(ch in LOWER for ch in core[2:].rstrip(".,;:!?)»\"'")):
                core = core[0] + core[1].lower() + core[2:]
            # mayúscula al empezar una frase
            if plain and core[:1] in LOWER:
                before = text[:start].rstrip()
                prev = before.split()[-1].lower() if before.split() else ""
                if not before.strip(OPENERS + " ") or (before[-1:] in ".!?" and not before.endswith("...")
                                                       and prev not in ABBREV):
                    core = core[0].upper() + core[1:]
            new = new[:lead] + core
        if new == word:
            return
        r = QTextCursor(b)
        r.setPosition(b.position() + start)
        fmt = QTextCursor(r)
        fmt.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
        cf = fmt.charFormat()
        r.setPosition(b.position() + pos, QTextCursor.KeepAnchor)
        r.beginEditBlock()
        r.insertText(new, cf)
        r.endEditBlock()

    def start_painter(self, cf):
        self.paint_fmt = QTextCharFormat(cf)
        self.paint_fmt.setAnchor(False)
        self.paint_fmt.setAnchorHref("")
        self.viewport().setCursor(Qt.CrossCursor)

    def apply_painter(self):
        cf = self.paint_fmt
        self.paint_fmt = None
        self.viewport().setCursor(Qt.IBeamCursor)
        c = self.textCursor()
        if not c.hasSelection():
            c.select(QTextCursor.WordUnderCursor)
        if c.hasSelection():
            c.beginEditBlock()
            c.setCharFormat(cf)
            c.endEditBlock()
        self.painterDone.emit()

    @staticmethod
    def _normal_block(bf):
        nb = S.default_block_format()
        nb.setAlignment(bf.alignment())
        return nb

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.LeftButton and e.modifiers() & Qt.ControlModifier:
            href = self.anchorAt(e.position().toPoint())
            if href and not href.startswith("#"):
                webbrowser.open(href)
                return
        super().mouseReleaseEvent(e)
        if e.button() == Qt.LeftButton and self.paint_fmt is not None:
            self.apply_painter()

    def mouseMoveEvent(self, e):
        href = self.anchorAt(e.position().toPoint())
        if self.paint_fmt is not None:
            self.viewport().setCursor(Qt.CrossCursor)
        else:
            self.viewport().setCursor(Qt.PointingHandCursor if href and e.modifiers() & Qt.ControlModifier
                                      else Qt.IBeamCursor)
        if href:
            self.setToolTip(f"{href}\nCtrl + clic para abrir")
        else:
            self.setToolTip("")
        super().mouseMoveEvent(e)

    # ================================================================ pegar imágenes
    def canInsertFromMimeData(self, md):
        return md.hasImage() or super().canInsertFromMimeData(md)

    def insertFromMimeData(self, md):
        if md.hasImage() and not md.hasHtml():
            img = QImage(md.imageData())
            if not img.isNull():
                self.insert_image(img)
                return
        if md.hasUrls() and not md.hasHtml():
            docs = [u.toLocalFile() for u in md.urls() if u.isLocalFile() and u.toLocalFile().lower().endswith(DOC_EXT)]
            if docs:
                for d in docs:
                    self.openRequested.emit(d)
                return
            done = False
            for u in md.urls():
                if u.isLocalFile():
                    img = QImage(u.toLocalFile())
                    if not img.isNull():
                        self.insert_image(img)
                        done = True
            if done:
                return
        super().insertFromMimeData(md)

    def insert_image(self, img, width=None):
        import uuid
        name = f"img://{uuid.uuid4().hex}.png"
        self.document().addResource(QTextDocument.ImageResource, QUrl(name), img)
        f = QTextImageFormat()
        f.setName(name)
        pw, _ = self.page_px()
        t, r, b, l = self.page["margins"]
        avail = pw - (l + r) * MM
        w = width or min(img.width(), avail)
        f.setWidth(w)
        f.setHeight(img.height() * w / img.width())
        self.textCursor().insertImage(f)

    # ================================================================ utilidades de edición
    def insert_page_break(self):
        self.leave_link()
        c = self.textCursor()
        c.beginEditBlock()
        c.insertBlock()
        bf = c.blockFormat()
        bf.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
        c.setBlockFormat(bf)
        c.endEditBlock()
        self.setTextCursor(c)

    def change_list_level(self, delta):
        c = self.textCursor()
        lst = c.currentList()
        if not lst:
            bf = c.blockFormat()
            bf.setIndent(max(0, bf.indent() + delta))
            c.setBlockFormat(bf)
            return
        fmt = lst.format()
        lvl = max(1, fmt.indent() + delta)
        if lvl == fmt.indent():
            return
        nf = QTextListFormat(fmt)
        nf.setIndent(lvl)
        if fmt.style() in (QTextListFormat.ListDisc, QTextListFormat.ListCircle, QTextListFormat.ListSquare):
            nf.setStyle([QTextListFormat.ListDisc, QTextListFormat.ListCircle, QTextListFormat.ListSquare][(lvl - 1) % 3])
        c.beginEditBlock()
        lst.remove(c.block())
        bf = c.blockFormat()
        bf.setIndent(0)
        c.setBlockFormat(bf)
        # se une a una lista vecina del mismo nivel, o se crea una nueva
        prev = c.block().previous()
        while prev.isValid() and prev.textList() and prev.textList().format().indent() > lvl:
            prev = prev.previous()
        if prev.isValid() and prev.textList() and prev.textList().format().indent() == lvl:
            prev.textList().add(c.block())
        else:
            c.createList(nf)
        c.endEditBlock()

    def toggle_list(self, style):
        c = self.textCursor()
        lst = c.currentList()
        c.beginEditBlock()
        if lst and lst.format().style() == style:
            # quitar de la lista los párrafos seleccionados
            start, end = c.selectionStart(), c.selectionEnd()
            b = self.document().findBlock(start)
            while b.isValid() and b.position() <= end:
                if b.textList():
                    b.textList().remove(b)
                    bc = QTextCursor(b)
                    bf = bc.blockFormat()
                    bf.setIndent(0)
                    bc.setBlockFormat(bf)
                b = b.next()
        elif lst:
            f = lst.format()
            f.setStyle(style)
            lst.setFormat(f)
        else:
            f = QTextListFormat()
            f.setStyle(style)
            f.setIndent(1)
            c.createList(f)
        c.endEditBlock()

    # ================================================================ menú contextual
    def contextMenuEvent(self, e):
        menu = self.createStandardContextMenu(e.pos())
        for a in menu.actions():   # los textos estándar de Qt ya salen traducidos; se quitan los atajos raros
            if a.text().startswith("Copy &Link"):
                menu.removeAction(a)
        first = menu.actions()[0] if menu.actions() else None
        acts = []
        if self.speller and self.highlighter and self.highlighter.enabled:
            cur = self.cursorForPosition(e.pos())
            block = cur.block()
            pos = cur.positionInBlock()
            text = block.text().replace("￼", " ")
            hit = next((er for er in self.speller.check(text) if er.start <= pos <= er.start + er.length), None)
            if hit:
                word = text[hit.start:hit.start + hit.length]
                sugs = [hit.replacement] if hit.replacement else self.speller.suggest(word, 6)
                for s in sugs:
                    a = menu.addAction(s)
                    f = a.font()
                    f.setBold(True)
                    a.setFont(f)
                    a.triggered.connect(lambda _=False, s=s: self._replace(block, hit, s))
                    acts.append(a)
                if not sugs:
                    a = menu.addAction("(sin sugerencias)")
                    a.setEnabled(False)
                    acts.append(a)
                add = menu.addAction(f"Añadir «{word}» al diccionario")
                add.triggered.connect(lambda _=False: (self.speller.add(word), self.highlighter.rehighlight()))
                ign = menu.addAction("Ignorar")
                ign.triggered.connect(lambda _=False: (self.speller.ignore(word), self.highlighter.rehighlight()))
                acts += [add, ign]
        if acts and first:
            for a in acts:
                menu.removeAction(a)
            menu.insertActions(first, acts)
            menu.insertSeparator(first)
        c = self.cursorForPosition(e.pos())
        if not self.textCursor().hasSelection():
            self.setTextCursor(c)
        table = self.textCursor().currentTable()
        if table:
            menu.addSeparator()
            tm = menu.addMenu("Tabla")
            for text, fn in (("Insertar fila encima", lambda: self.table_op("row_above")),
                             ("Insertar fila debajo", lambda: self.table_op("row_below")),
                             ("Insertar columna a la izquierda", lambda: self.table_op("col_left")),
                             ("Insertar columna a la derecha", lambda: self.table_op("col_right")),
                             (None, None),
                             ("Eliminar fila", lambda: self.table_op("del_row")),
                             ("Eliminar columna", lambda: self.table_op("del_col")),
                             (None, None),
                             ("Combinar celdas", lambda: self.table_op("merge")),
                             ("Dividir celda", lambda: self.table_op("split")),
                             (None, None),
                             ("Color de fondo de las celdas…", lambda: self.table_op("shade")),
                             ("Quitar el color de fondo", lambda: self.table_op("unshade")),
                             ("Mostrar u ocultar los bordes", lambda: self.table_op("borders")),
                             (None, None),
                             ("Eliminar tabla", lambda: self.table_op("del_table"))):
                if text is None:
                    tm.addSeparator()
                else:
                    tm.addAction(text).triggered.connect(lambda _=False, fn=fn: fn())
        img = self._image_at_cursor()
        if img is not None:
            menu.addSeparator()
            menu.addAction("Tamaño de la imagen…").triggered.connect(lambda: self.window().image_size())
        menu.exec(e.globalPos())

    def _replace(self, block, hit, s):
        c = QTextCursor(block)
        c.setPosition(block.position() + hit.start)
        c.setPosition(block.position() + hit.start + hit.length, QTextCursor.KeepAnchor)
        c.insertText(s)

    def _image_at_cursor(self):
        c = self.textCursor()
        for cc in (c, QTextCursor(c)):
            if cc is not c:
                cc.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
            f = cc.charFormat()
            if f.isImageFormat():
                return cc
        return None

    def table_op(self, op):
        c = self.textCursor()
        t = c.currentTable()
        if not t:
            return
        cell = t.cellAt(c)
        r, col = cell.row(), cell.column()
        if op == "row_above":
            t.insertRows(r, 1)
        elif op == "row_below":
            t.insertRows(r + cell.rowSpan(), 1)
        elif op == "col_left":
            t.insertColumns(col, 1)
        elif op == "col_right":
            t.insertColumns(col + cell.columnSpan(), 1)
        elif op == "del_row":
            if t.rows() > 1:
                t.removeRows(r, 1)
            else:
                self.table_op("del_table")
        elif op == "del_col":
            if t.columns() > 1:
                t.removeColumns(col, 1)
            else:
                self.table_op("del_table")
        elif op == "merge":
            if c.hasSelection():
                t.mergeCells(c)
        elif op == "split":
            t.splitCell(r, col, 1, 1)
        elif op in ("shade", "unshade"):
            color = None
            if op == "shade":
                from PySide6.QtWidgets import QColorDialog
                color = QColorDialog.getColor(QColor("#d9e2f3"), self, "Color de fondo de las celdas")
                if not color.isValid():
                    return
            if c.hasSelection():
                r0, nr, c0, nc = c.selectedTableCells()
                if nr <= 0:
                    r0, nr, c0, nc = r, 1, col, 1
            else:
                r0, nr, c0, nc = r, 1, col, 1
            c.beginEditBlock()
            for rr in range(r0, r0 + nr):
                for cc in range(c0, c0 + nc):
                    cell_ = t.cellAt(rr, cc)
                    f = cell_.format().toTableCellFormat()
                    if color is None:
                        f.clearBackground()
                    else:
                        f.setBackground(color)
                    cell_.setFormat(f)
            c.endEditBlock()
        elif op == "borders":
            f = t.format()
            on = f.border() <= 0
            f.setBorder(1 if on else 0)
            f.setBorderBrush(QColor("#000000"))
            t.setFormat(f)
        elif op == "del_table":
            tc = QTextCursor(self.document())
            tc.setPosition(t.firstPosition() - 1)
            tc.setPosition(t.lastPosition() + 1, QTextCursor.KeepAnchor)
            tc.removeSelectedText()


def focus_later(w):
    QTimer.singleShot(0, w.setFocus)


