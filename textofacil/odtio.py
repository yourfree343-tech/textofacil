"""Abrir y guardar documentos OpenDocument (.odt), el formato de LibreOffice (Word también los abre).

Se conserva lo mismo que en .docx: texto y su formato (fuente, tamaño, negrita, cursiva, subrayado, tachado,
color, fondo, superíndice y subíndice), alineación, sangrías, espaciado, interlineado, tabulaciones, títulos
(Título, Subtítulo, Título 1-3, Cita), listas con viñetas y numeradas (con niveles), tablas (con celdas
combinadas y sombreado), imágenes, enlaces, saltos de página, tamaño y márgenes de la página, encabezado y pie
(con número de página, total y fecha), índice y propiedades del documento.
No se conservan (y se avisa al abrir): notas al pie, comentarios, cuadros de texto y formas.
"""
import io
import re
import uuid
import zipfile
from xml.sax.saxutils import escape

from lxml import etree
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, Qt, QUrl
from PySide6.QtGui import (QBrush, QColor, QFont, QImage, QTextBlockFormat, QTextCharFormat, QTextCursor,
                           QTextDocument, QTextFormat, QTextImageFormat, QTextLength, QTextListFormat,
                           QTextOption, QTextTableFormat)

from . import __version__, headfoot
from . import styles as S
from .docxio import BULLETS_BY_LEVEL, TAB_ALIGN, Page

PX_PER_PT = 96 / 72
MIME = "application/vnd.oasis.opendocument.text"

NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
    "dc": "http://purl.org/dc/elements/1.1/",
    "meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
    "number": "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "loext": "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
}
NS_DECL = " ".join(f'xmlns:{k}="{v}"' for k, v in NS.items() if k not in ("manifest", "loext"))


def q(name):
    """«text:p» → «{urn…}p»."""
    pre, local = name.split(":")
    return "{%s}%s" % (NS[pre], local)


# estilos con nombre de OpenDocument ↔ claves de TextoFácil
NAMED = {"normal": ("Standard", "Standard"), "title": ("Title", "Title"), "subtitle": ("Subtitle", "Subtitle"),
         "h1": ("Heading_20_1", "Heading 1"), "h2": ("Heading_20_2", "Heading 2"),
         "h3": ("Heading_20_3", "Heading 3"), "quote": ("Quotations", "Quotations"),
         "code": ("Preformatted_20_Text", "Preformatted Text")}
KEY_BY_NAME = {"standard": "normal", "text body": "normal", "text_20_body": "normal", "default": "normal",
               "title": "title", "subtitle": "subtitle", "quotations": "quote", "quote": "quote",
               "preformatted text": "code", "preformatted_20_text": "code"}

NUM_FORMATS = {"1": QTextListFormat.ListDecimal, "a": QTextListFormat.ListLowerAlpha,
               "A": QTextListFormat.ListUpperAlpha, "i": QTextListFormat.ListLowerRoman,
               "I": QTextListFormat.ListUpperRoman}
NUM_BY_STYLE = {v: k for k, v in NUM_FORMATS.items()}
BULLET_CHARS = {QTextListFormat.ListDisc: "•", QTextListFormat.ListCircle: "◦", QTextListFormat.ListSquare: "▪"}


def to_pt(v, ref=None):
    """«2.5cm», «12pt», «0.5in»… → puntos (None si no se entiende). Con % hace falta `ref`."""
    if v is None:
        return None
    m = re.match(r"\s*(-?[\d.]+)\s*(cm|mm|in|inch|pt|pc|px|%)?\s*$", v)
    if not m:
        return None
    n, u = float(m.group(1)), m.group(2) or "pt"
    if u == "%":
        return None if ref is None else ref * n / 100
    return n * {"cm": 72 / 2.54, "mm": 72 / 25.4, "in": 72, "inch": 72, "pt": 1, "pc": 12, "px": 0.75}[u]


def to_mm(v):
    p = to_pt(v)
    return None if p is None else p * 25.4 / 72


def _mm(x):
    return f"{x:.2f}mm"


def _pt(x):
    return f"{x:.1f}pt"


# ================================================================ abrir
class _Style:
    __slots__ = ("name", "family", "parent", "text", "para", "cell", "outline", "display", "list_style", "tabs")

    def __init__(self, el):
        self.name = el.get(q("style:name"))
        self.family = el.get(q("style:family"))
        self.parent = el.get(q("style:parent-style-name"))
        self.display = el.get(q("style:display-name")) or self.name
        self.outline = el.get(q("style:default-outline-level"))
        self.list_style = el.get(q("style:list-style-name"))
        tp = el.find(q("style:text-properties"))
        pp = el.find(q("style:paragraph-properties"))
        cp = el.find(q("style:table-cell-properties"))
        self.text = dict(tp.attrib) if tp is not None else {}
        self.para = dict(pp.attrib) if pp is not None else {}
        self.cell = dict(cp.attrib) if cp is not None else {}
        self.tabs = None
        if pp is not None:
            ts = pp.find(q("style:tab-stops"))
            if ts is not None:
                self.tabs = [(t.get(q("style:position")), t.get(q("style:type")) or "left")
                             for t in ts.findall(q("style:tab-stop"))]


class _Reader:
    def __init__(self, data):
        self.z = zipfile.ZipFile(io.BytesIO(data))
        names = set(self.z.namelist())
        if "content.xml" not in names:
            raise ValueError("falta content.xml")
        self.content = etree.fromstring(self.z.read("content.xml"))
        self.styles_xml = etree.fromstring(self.z.read("styles.xml")) if "styles.xml" in names else None
        self.meta = etree.fromstring(self.z.read("meta.xml")) if "meta.xml" in names else None
        self.styles = {}         # (familia, nombre) → _Style
        self.defaults = {}       # familia → _Style
        self.list_styles = {}    # nombre → {nivel: (es_viñeta, formato)}
        self.fonts = {}          # nombre de style:font-face → familia
        self.warnings = []
        self.lists = {}
        self._run = None
        self.pending_break = False
        self.images = 0
        for root in (self.styles_xml, self.content):
            if root is not None:
                self._load_styles(root)
        txt = self._text_props("paragraph", "Standard")
        self.def_font = self._family(txt) or "Liberation Serif"
        self.def_size = to_pt(txt.get(q("fo:font-size"))) or 12

    # ------------------------------------------------------------ estilos
    def _load_styles(self, root):
        for ff in root.iter(q("style:font-face")):
            fam = (ff.get(q("svg:font-family")) or "").strip("'\"")
            if fam:
                self.fonts[ff.get(q("style:name"))] = fam
        for tag in ("office:styles", "office:automatic-styles"):
            for box in root.iter(q(tag)):
                for el in box:
                    if el.tag == q("style:style"):
                        st = _Style(el)
                        self.styles[(st.family, st.name)] = st
                    elif el.tag == q("style:default-style"):
                        st = _Style(el)
                        self.defaults[st.family] = st
                    elif el.tag == q("text:list-style"):
                        self.list_styles[el.get(q("style:name"))] = self._list_levels(el)

    @staticmethod
    def _list_levels(el):
        """→ {nivel: (es_viñeta, formato, sangría en pt)}."""
        levels = {}
        for lv in el:
            n = int(lv.get(q("text:level")) or 1)
            margin = 0.0
            pr = lv.find(q("style:list-level-properties"))
            if pr is not None:
                al = pr.find(q("style:list-level-label-alignment"))
                if al is not None and to_pt(al.get(q("fo:margin-left"))) is not None:
                    margin = to_pt(al.get(q("fo:margin-left")))
                else:
                    margin = (to_pt(pr.get(q("text:space-before"))) or 0) + \
                             (to_pt(pr.get(q("text:min-label-width"))) or 0)
            if lv.tag == q("text:list-level-style-bullet"):
                levels[n] = (True, lv.get(q("text:bullet-char")) or "•", margin)
            elif lv.tag == q("text:list-level-style-number"):
                levels[n] = (False, lv.get(q("style:num-format")) or "1", margin)
        return levels

    def _chain(self, family, name):
        out, seen = [], set()
        while name and (family, name) in self.styles and name not in seen:
            seen.add(name)
            st = self.styles[(family, name)]
            out.append(st)
            name = st.parent
        return out

    def _text_props(self, family, name):
        props = {}
        if family in self.defaults:
            _merge(props, self.defaults[family].text)
        for st in reversed(self._chain(family, name)):
            _merge(props, st.text)
        return props

    def _para_props(self, name):
        props = {}
        if "paragraph" in self.defaults:
            props.update(self.defaults["paragraph"].para)
        for st in reversed(self._chain("paragraph", name)):
            props.update(st.para)
        return props

    def _family(self, props):
        name = props.get(q("style:font-name"))
        if name and name in self.fonts:
            return self.fonts[name]
        fam = props.get(q("fo:font-family"))
        return fam.strip("'\"") if fam else (name or None)

    def _style_key(self, el, pname):
        """Clave de estilo de TextoFácil del párrafo (y nivel del índice si es una línea del índice)."""
        chain = self._chain("paragraph", pname)
        toc = 0
        for st in chain:
            for n in (st.name, st.display):
                low = (n or "").lower().replace("_20_", " ")
                m = re.match(r"(?:heading|título|titulo|encabezado) ?(\d)$", low)
                if m:
                    return "h%d" % min(3, int(m.group(1))), 0
                m = re.match(r"(?:contents|índice|indice|toc) ?(\d)$", low)
                if m:
                    toc = toc or min(3, int(m.group(1)))
                if low in KEY_BY_NAME:
                    return KEY_BY_NAME[low], toc
            if st.outline and el.tag != q("text:h"):
                break
        if el.tag == q("text:h"):
            try:
                lvl = int(el.get(q("text:outline-level")) or 1)
            except ValueError:
                lvl = 1
            return "h%d" % max(1, min(3, lvl)), 0
        return "normal", toc

    # ------------------------------------------------------------ lectura
    def read(self):
        doc = QTextDocument()
        doc.setDefaultFont(QFont(self.def_font, round(self.def_size)))
        S.setup_document(doc)
        self.doc = doc
        page = self._page()
        cur = QTextCursor(doc)
        body = self.content.find(q("office:body"))
        text = body.find(q("office:text")) if body is not None else None
        if text is None:
            raise ValueError("no es un documento de texto")
        self._body(text, cur, [True], None)
        self._check_unsupported()
        return doc, page, self.warnings

    def _body(self, parent, cur, first, list_ctx):
        for el in parent:
            tag = el.tag
            if tag in (q("text:p"), q("text:h")):
                self._paragraph(el, cur, first, list_ctx)
            elif tag == q("text:list"):
                self._list(el, cur, first, list_ctx)
            elif tag == q("table:table"):
                self._table(el, cur, first)
            elif tag in (q("text:section"), q("text:index-body"), q("text:table-of-content"),
                         q("text:alphabetical-index"), q("text:illustration-index"), q("text:user-index")):
                self._body(el, cur, first, list_ctx)
            elif tag == q("text:soft-page-break"):
                continue

    def _list(self, el, cur, first, ctx):
        """`ctx` = (grupo de listas, nombre del estilo, nivel que se ve, nivel dentro de su estilo)."""
        name = el.get(q("text:style-name"))
        if ctx is None:
            cont = el.get(q("text:continue-list")) or el.get(q("text:continue-numbering")) == "true"
            levels = self.list_styles.get(name) or {}
            margin = levels.get(1, (True, "", 0.0))[2]
            if not cont or self._run is None:
                self._run = (uuid.uuid4().hex, [(margin, 1)])
            top, stack = self._run
            # Word no anida las listas: el nivel se ve en la sangría de cada lista
            while len(stack) > 1 and margin < stack[-1][0] - 2:
                stack.pop()
            if abs(margin - stack[-1][0]) <= 2:
                lvl = stack[-1][1]
            elif margin > stack[-1][0]:
                lvl = stack[-1][1] + 1
                stack.append((margin, lvl))
            else:
                lvl = stack[-1][1]
                stack[-1] = (margin, lvl)
            ctx = (top, name, lvl - 1, 0)
        ctx = (ctx[0], name or ctx[1], ctx[2] + 1, ctx[3] + 1)
        for item in el:
            if item.tag not in (q("text:list-item"), q("text:list-header")):
                continue
            for child in item:
                if child.tag in (q("text:p"), q("text:h")):
                    self._paragraph(child, cur, first, ctx if item.tag == q("text:list-item") else None)
                elif child.tag == q("text:list"):
                    self._list(child, cur, first, ctx)
                elif child.tag == q("table:table"):
                    self._table(child, cur, first)

    def _block_format(self, el, pname):
        bf = QTextBlockFormat()
        key, toc = self._style_key(el, pname)
        bf.setProperty(S.STYLE_PROP, key)
        lvl = S.STYLES[key].get("heading", 0)
        if lvl:
            bf.setHeadingLevel(lvl)
        if toc:
            bf.setProperty(S.TOC_PROP, toc)
        p = self._para_props(pname)
        al = (p.get(q("fo:text-align")) or "start").lower()
        bf.setAlignment(S.ALIGN[{"center": "center", "end": "right", "right": "right",
                                 "justify": "justify"}.get(al, "left")])
        li = to_pt(p.get(q("fo:margin-left")))
        if li:
            bf.setLeftMargin(max(0.0, li * PX_PER_PT))
        ti = to_pt(p.get(q("fo:text-indent")))
        if ti:
            bf.setTextIndent(ti * PX_PER_PT)
        bf.setTopMargin((to_pt(p.get(q("fo:margin-top"))) or 0) * PX_PER_PT)
        bf.setBottomMargin((to_pt(p.get(q("fo:margin-bottom"))) or 0) * PX_PER_PT)
        lh = p.get(q("fo:line-height"))
        if lh and lh.endswith("%"):
            try:
                bf.setLineHeight(float(lh[:-1]), S.LH_PROPORTIONAL)
            except ValueError:
                pass
        elif lh and to_pt(lh):
            bf.setLineHeight(to_pt(lh) * PX_PER_PT, S.LH_MINIMUM)
        elif p.get(q("style:line-height-at-least")) and to_pt(p.get(q("style:line-height-at-least"))):
            bf.setLineHeight(to_pt(p.get(q("style:line-height-at-least"))) * PX_PER_PT, S.LH_MINIMUM)
        bg = p.get(q("fo:background-color"))
        if bg and bg.startswith("#"):
            bf.setBackground(QColor(bg))
        tabs = None
        for st in self._chain("paragraph", pname):
            if st.tabs is not None:
                tabs = st.tabs
                break
        if tabs:
            out = []
            for pos, kind in tabs:
                pt = to_pt(pos)
                if pt is not None:
                    k = {"right": "right", "center": "center"}.get(kind, "left")
                    out.append(QTextOption.Tab(pt * PX_PER_PT, QTextOption.TabType(TAB_ALIGN[k])))
            if out:
                bf.setTabPositions(out)
        if p.get(q("fo:break-before")) == "page" or self.pending_break:
            bf.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
            self.pending_break = False
        if p.get(q("fo:break-after")) == "page":
            self.pending_break = True
        return bf

    def _paragraph(self, el, cur, first, ctx):
        pname = el.get(q("text:style-name"))
        bf = self._block_format(el, pname)
        if first[0]:
            cur.setBlockFormat(bf)
            first[0] = False
        else:
            cur.insertBlock(bf)
        after = self.pending_break and self._para_props(pname).get(q("fo:break-after")) == "page"
        if after:
            self.pending_break = False
        if ctx is not None:
            top, sname, lvl, slvl = ctx
            levels = self.list_styles.get(sname) or {}
            bullet, fmt, _m = levels.get(slvl, (True, "•", 0))
            key = (top, lvl, bullet, fmt)
            lst = self.lists.get(key)
            if lst is None:
                lf = QTextListFormat()
                if bullet:
                    lf.setStyle(BULLETS_BY_LEVEL[(lvl - 1) % 3])
                else:
                    lf.setStyle(NUM_FORMATS.get(fmt, QTextListFormat.ListDecimal))
                lf.setIndent(lvl)
                self.lists[key] = cur.createList(lf)
            else:
                lst.add(cur.block())
            b = cur.blockFormat()
            b.setLeftMargin(0)
            b.setTextIndent(0)
            cur.setBlockFormat(b)
        base = self._text_props("paragraph", pname)
        cur.setBlockCharFormat(self._char_format(base))
        self._inline(el, cur, base, None)
        if after:
            self.pending_break = True

    def _char_format(self, props, href=None):
        cf = QTextCharFormat()
        fam = self._family(props) or self.def_font
        cf.setFontFamilies([fam])
        size = props.get(q("fo:font-size"))
        pt = to_pt(size, self.def_size)
        cf.setFontPointSize(pt if pt else self.def_size)
        if (props.get(q("fo:font-weight")) or "normal") not in ("normal", "400", "300", "200", "100"):
            cf.setFontWeight(QFont.Bold)
        if props.get(q("fo:font-style")) in ("italic", "oblique"):
            cf.setFontItalic(True)
        if (props.get(q("style:text-underline-style")) or "none") != "none":
            cf.setFontUnderline(True)
        if (props.get(q("style:text-line-through-style")) or "none") != "none":
            cf.setFontStrikeOut(True)
        pos = (props.get(q("style:text-position")) or "").split()
        if pos:
            if pos[0] == "super" or (pos[0].endswith("%") and pos[0].lstrip("-")[0].isdigit()
                                     and float(pos[0][:-1] or 0) > 0):
                cf.setVerticalAlignment(QTextCharFormat.AlignSuperScript)
            elif pos[0] == "sub" or (pos[0].startswith("-") and pos[0].endswith("%")):
                cf.setVerticalAlignment(QTextCharFormat.AlignSubScript)
        color = props.get(q("fo:color"))
        if color and color.startswith("#") and props.get(q("style:use-window-font-color")) != "true":
            if color.lower() != "#000000":
                cf.setForeground(QColor(color))
        bg = props.get(q("fo:background-color"))
        if bg and bg.startswith("#"):
            cf.setBackground(QColor(bg))
        if href:
            cf.setAnchor(True)
            cf.setAnchorHref(href)
            cf.setForeground(QColor("#0563c1"))
            cf.setFontUnderline(True)
        return cf

    def _inline(self, el, cur, props, href):
        cf = self._char_format(props, href)
        if el.text:
            cur.insertText(_clean(el.text), cf)
        for ch in el:
            tag = ch.tag
            if tag == q("text:span"):
                p = dict(props)
                _merge(p, self._text_props("text", ch.get(q("text:style-name"))))
                self._inline(ch, cur, p, href)
            elif tag == q("text:a"):
                self._inline(ch, cur, props, ch.get(q("xlink:href")) or "")
            elif tag == q("text:s"):
                cur.insertText(" " * int(ch.get(q("text:c")) or 1), cf)
            elif tag == q("text:tab"):
                cur.insertText("\t", cf)
            elif tag == q("text:line-break"):
                cur.insertText(" ", cf)
            elif tag == q("draw:frame"):
                self._image(ch, cur)
            elif tag in (q("draw:a"),):
                for fr in ch.findall(q("draw:frame")):
                    self._image(fr, cur)
            elif tag in (q("text:note"), q("office:annotation"), q("office:annotation-end"), q("text:bookmark"),
                         q("text:bookmark-start"), q("text:bookmark-end"), q("text:reference-mark"),
                         q("text:soft-page-break"), q("text:sequence-decls")):
                pass
            elif tag.startswith("{%s}" % NS["draw"]):
                pass
            else:                         # campos (fecha, número de página…), metadatos: su texto
                self._inline(ch, cur, props, href)
            if ch.tail:
                cur.insertText(_clean(ch.tail), cf)

    def _image(self, frame, cur):
        img_el = frame.find(q("draw:image"))
        if img_el is None:
            return
        href = img_el.get(q("xlink:href")) or ""
        try:
            blob = self.z.read(href.lstrip("./"))
        except KeyError:
            return
        img = QImage.fromData(QByteArray(blob))
        if img.isNull():
            return
        w, h = to_pt(frame.get(q("svg:width"))), to_pt(frame.get(q("svg:height")))
        w = w * PX_PER_PT if w else img.width()
        h = h * PX_PER_PT if h else img.height()
        name = f"img://{uuid.uuid4().hex}.png"
        self.doc.addResource(QTextDocument.ImageResource, QUrl(name), img)
        f = QTextImageFormat()
        f.setName(name)
        f.setWidth(w)
        f.setHeight(h)
        cur.insertImage(f)
        self.images += 1

    def _table(self, el, cur, first):
        widths = []
        for col in el.iter(q("table:table-column")):
            if col.getparent() is not el and col.getparent().getparent() is not el:
                continue
            n = int(col.get(q("table:number-columns-repeated")) or 1)
            w = self._column_width(col.get(q("table:style-name")))
            widths.extend([w] * min(n, 64))
        rows = []
        for r in _rows(el):
            cells = []
            for c in r:
                if c.tag == q("table:table-cell"):
                    cells.append(c)
                elif c.tag == q("table:covered-table-cell"):
                    cells.append(None)
                else:
                    continue
                rep = int(c.get(q("table:number-columns-repeated")) or 1)
                for _ in range(min(rep, 64) - 1):
                    cells.append(c if c.tag == q("table:table-cell") else None)
            rows.append(cells)
        if not rows:
            return
        ncols = max(len(widths), max(len(r) for r in rows), 1)
        if first[0]:
            first[0] = False
        tf = QTextTableFormat()
        tf.setBorderCollapse(True)
        bordered = False
        for r in rows:
            for c in r:
                if c is not None:
                    st = self._cell_props(c.get(q("table:style-name")))
                    for k in ("fo:border", "fo:border-top", "fo:border-bottom", "fo:border-left", "fo:border-right"):
                        v = st.get(q(k))
                        if v and v != "none" and not v.startswith("0"):
                            bordered = True
        tf.setBorder(1 if bordered else 0)
        tf.setBorderBrush(QBrush(QColor("#9aa0a6")))
        tf.setCellPadding(4)
        tf.setCellSpacing(0)
        tf.setWidth(QTextLength(QTextLength.PercentageLength, 100))
        if len(widths) == ncols and all(widths):
            tot = sum(widths)
            tf.setColumnWidthConstraints([QTextLength(QTextLength.PercentageLength, w * 100 / tot) for w in widths])
        qt = cur.insertTable(len(rows), ncols, tf)
        for ri, r in enumerate(rows):
            for ci, c in enumerate(r):
                if c is None:
                    continue
                cs = int(c.get(q("table:number-columns-spanned")) or 1)
                rs = int(c.get(q("table:number-rows-spanned")) or 1)
                if cs > 1 or rs > 1:
                    qt.mergeCells(ri, ci, min(rs, len(rows) - ri), min(cs, ncols - ci))
        for ri, r in enumerate(rows):
            seen = set()
            for ci, c in enumerate(r):
                if c is None or id(c) in seen:
                    continue
                seen.add(id(c))
                cell = qt.cellAt(ri, ci)
                if (cell.row(), cell.column()) != (ri, ci):
                    continue
                st = self._cell_props(c.get(q("table:style-name")))
                bg = st.get(q("fo:background-color"))
                if bg and bg.startswith("#") and bg.lower() != "#ffffff":
                    cfmt = cell.format().toTableCellFormat()
                    cfmt.setBackground(QColor(bg))
                    cell.setFormat(cfmt)
                cc = cell.firstCursorPosition()
                f = [True]
                for child in c:
                    if child.tag in (q("text:p"), q("text:h")):
                        self._paragraph(child, cc, f, None)
                    elif child.tag == q("text:list"):
                        self._list(child, cc, f, None)
                    elif child.tag == q("table:table"):   # tabla dentro de tabla: se aplana a texto
                        for p in child.iter(q("text:p")):
                            self._paragraph(p, cc, f, None)
        cur.movePosition(QTextCursor.End)
        first[0] = True

    def _column_width(self, name):
        for root in (self.content, self.styles_xml):
            if root is None or not name:
                continue
            for el in root.iter(q("style:style")):
                if el.get(q("style:name")) == name and el.get(q("style:family")) == "table-column":
                    cp = el.find(q("style:table-column-properties"))
                    if cp is not None:
                        rel = cp.get(q("style:rel-column-width"))
                        if rel and rel.rstrip("*").replace(".", "").isdigit():
                            return float(rel.rstrip("*"))
                        return to_pt(cp.get(q("style:column-width")))
        return None

    def _cell_props(self, name):
        props = {}
        for st in reversed(self._chain("table-cell", name)):
            props.update(st.cell)
        return props

    # ------------------------------------------------------------ página
    def _page(self):
        page = Page()
        root = self.styles_xml
        if root is None:
            return page
        masters = list(root.iter(q("style:master-page")))
        master = next((m for m in masters if m.get(q("style:name")) == "Standard"), masters[0] if masters else None)
        layout = None
        if master is not None:
            ln = master.get(q("style:page-layout-name"))
            layout = next((x for x in root.iter(q("style:page-layout")) if x.get(q("style:name")) == ln), None)
        if layout is not None:
            pp = layout.find(q("style:page-layout-properties"))
            if pp is not None:
                w, h = to_mm(pp.get(q("fo:page-width"))), to_mm(pp.get(q("fo:page-height")))
                if w and h:
                    page["w"], page["h"] = round(w, 1), round(h, 1)
                mar = [to_mm(pp.get(q("fo:margin-" + k))) or 0 for k in ("top", "right", "bottom", "left")]
                for side, k in (("header", 0), ("footer", 2)):
                    hs = layout.find(q(f"style:{side}-style"))
                    hp = hs.find(q("style:header-footer-properties")) if hs is not None else None
                    if hp is not None and master is not None and master.find(q("style:" + side)) is not None:
                        extra = (to_mm(hp.get(q("fo:min-height"))) or to_mm(hp.get(q("svg:height"))) or 0) + \
                                (to_mm(hp.get(q("fo:margin-bottom" if side == "header" else "fo:margin-top"))) or 0)
                        mar[k] += extra
                if any(mar):
                    page["margins"] = [round(x, 2) for x in mar]
        if master is not None:
            for side in ("header", "footer"):
                el = master.find(q("style:" + side))
                if el is not None and el.get(q("style:display")) != "false":
                    page[side] = self._hf(el)
                    if el.find(".//" + q("draw:frame")) is not None:
                        self.warnings.append("imágenes o formas en el encabezado o el pie")
            if page["footer"][1].strip() == "{p}" and not page["footer"][0].strip() and not page["footer"][2].strip():
                page["page_numbers"] = True
                page["footer"][1] = ""
        if self.meta is not None:
            m = self.meta.find(q("office:meta"))
            if m is not None:
                vals = {"title": m.findtext(q("dc:title")), "subject": m.findtext(q("dc:subject")),
                        "author": m.findtext(q("meta:initial-creator")) or m.findtext(q("dc:creator")),
                        "keywords": ", ".join(k.text.strip() for k in m.findall(q("meta:keyword"))
                                              if k.text and k.text.strip())}
                page["props"] = {k: v for k, v in vals.items() if v}
        return page

    def _hf(self, el):
        res = [[], [], []]
        for p in el.iter(q("text:p"), q("text:h")):
            text = _hf_text(p)
            props = self._para_props(p.get(q("text:style-name")))
            al = (props.get(q("fo:text-align")) or "start").lower()
            for line in text.split("\n"):
                if not line.strip():
                    continue
                parts = line.split("\t")
                if len(parts) == 1:
                    vals = ["", "", ""]
                    vals[{"center": 1, "end": 2, "right": 2}.get(al, 0)] = parts[0]
                elif len(parts) == 2:
                    vals = [parts[0], parts[1], ""]
                else:
                    vals = [parts[0], parts[1], " ".join(x for x in parts[2:] if x)]
                for k in range(3):
                    if vals[k].strip():
                        res[k].append(vals[k].strip())
        return ["\n".join(x) for x in res]

    def _check_unsupported(self):
        body = self.content.find(q("office:body"))
        has = lambda tag: body.find(".//" + q(tag)) is not None  # noqa: E731
        if has("text:note"):
            self.warnings.append("notas al pie")
        if has("office:annotation"):
            self.warnings.append("comentarios")
        if has("draw:text-box") or any(body.find(".//" + q("draw:" + t)) is not None
                                       for t in ("custom-shape", "rect", "ellipse", "line", "polygon", "path")):
            self.warnings.append("cuadros de texto o formas")
        self.warnings = list(dict.fromkeys(self.warnings))


def _merge(props, new):
    """Añade propiedades de texto; un color propio anula «usar el color de la ventana» heredado."""
    if q("fo:color") in new and q("style:use-window-font-color") not in new:
        props.pop(q("style:use-window-font-color"), None)
    props.update(new)


def _rows(table):
    for el in table:
        if el.tag == q("table:table-row"):
            rep = int(el.get(q("table:number-rows-repeated")) or 1)
            for _ in range(min(rep, 256)):
                yield el
        elif el.tag in (q("table:table-header-rows"), q("table:table-rows"), q("table:table-row-group")):
            yield from _rows(el)


def _clean(s):
    # en OpenDocument los espacios seguidos, saltos y tabuladores del XML cuentan como un espacio
    return re.sub(r"[ \t\r\n]+", " ", s)


def _hf_text(p):
    out = []

    def walk(el):
        if el.text:
            out.append(_clean(el.text))
        for ch in el:
            t = ch.tag
            if t == q("text:page-number"):
                out.append("{p}")
            elif t == q("text:page-count"):
                out.append("{n}")
            elif t in (q("text:date"), q("text:time")):
                out.append("{fecha}")
            elif t == q("text:tab"):
                out.append("\t")
            elif t == q("text:line-break"):
                out.append("\n")
            elif t == q("text:s"):
                out.append(" " * int(ch.get(q("text:c")) or 1))
            else:
                walk(ch)
            if ch.tail:
                out.append(_clean(ch.tail))
    walk(p)
    return "".join(out)


def read_odt(data):
    """bytes del .odt → (QTextDocument, Page, avisos)."""
    return _Reader(data).read()


# ================================================================ guardar
class _Writer:
    def __init__(self, doc, page):
        self.q = doc
        self.page = page
        self.pstyles = {}        # propiedades → nombre (P1, P2…)
        self.tstyles = {}        # (T1, T2…)
        self.cstyles = {}        # celdas (C1…)
        self.colstyles = {}
        self.tblstyles = []
        self.lstyles = []        # [(nombre, {nivel: QTextListFormat.Style})]
        self.pictures = {}       # nombre en el zip → bytes
        self.fonts = set()
        f = doc.defaultFont()
        self.def_font = f.family()
        self.def_size = f.pointSizeF() if f.pointSizeF() > 0 else 11
        self.fonts.add(self.def_font)

    # ------------------------------------------------------------ estilos automáticos
    def _pstyle(self, parent, props, tabs=()):
        k = (parent, tuple(sorted(props.items())), tuple(tabs))
        if k not in self.pstyles:
            self.pstyles[k] = f"P{len(self.pstyles) + 1}"
        return self.pstyles[k]

    def _tstyle(self, props):
        k = tuple(sorted(props.items()))
        if not k:
            return None
        if k not in self.tstyles:
            self.tstyles[k] = f"T{len(self.tstyles) + 1}"
        return self.tstyles[k]

    def _text_props(self, cf, link=False):
        p = {}
        fams = cf.fontFamilies()
        fam = fams[0] if fams else None
        if fam:
            p["style:font-name"] = fam
            self.fonts.add(fam)
        if cf.fontPointSize() > 0:
            p["fo:font-size"] = _pt(cf.fontPointSize())
        if cf.fontWeight() >= QFont.DemiBold:
            p["fo:font-weight"] = "bold"
        if cf.fontItalic():
            p["fo:font-style"] = "italic"
        if cf.fontUnderline() and not link:
            p["style:text-underline-style"] = "solid"
            p["style:text-underline-width"] = "auto"
            p["style:text-underline-color"] = "font-color"
        if cf.fontStrikeOut():
            p["style:text-line-through-style"] = "solid"
        va = cf.verticalAlignment()
        if va == QTextCharFormat.AlignSuperScript:
            p["style:text-position"] = "super 58%"
        elif va == QTextCharFormat.AlignSubScript:
            p["style:text-position"] = "sub 58%"
        fg = cf.foreground()
        if fg.style() != Qt.NoBrush and not link:
            p["fo:color"] = fg.color().name()
        bg = cf.background()
        if bg.style() != Qt.NoBrush and bg.color().alpha() > 0:
            p["fo:background-color"] = bg.color().name()
        return p

    # ------------------------------------------------------------ cuerpo
    def write(self):
        self.body = []
        self._frame(self.q.rootFrame(), self.body)
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr(zipfile.ZipInfo("mimetype"), MIME, compress_type=zipfile.ZIP_STORED)
            z.writestr("content.xml", self._content())
            z.writestr("styles.xml", self._styles())
            z.writestr("meta.xml", self._meta())
            for name, data in self.pictures.items():
                z.writestr(name, data, compress_type=zipfile.ZIP_STORED)
            z.writestr("META-INF/manifest.xml", self._manifest())
        return out.getvalue()

    def _frame(self, frame, out):
        it = frame.begin()
        run = []                     # bloques seguidos de una lista
        while not it.atEnd():
            child = it.currentFrame()
            block = it.currentBlock()
            if child is not None:
                self._flush_list(run, out)
                if hasattr(child, "cellAt"):
                    self._table(child, out)
            elif block.isValid():
                if block.textList() is not None:
                    lst = block.textList()
                    if run and lst.format().indent() <= 1 and run[0].textList() is not lst \
                            and all(b.textList() is not lst for b in run):
                        self._flush_list(run, out)
                    run.append(block)
                else:
                    self._flush_list(run, out)
                    out.append(self._block(block))
            it += 1
        self._flush_list(run, out)

    def _flush_list(self, run, out):
        if not run:
            return
        levels = {}
        for b in run:
            fmt = b.textList().format()
            lvl = max(1, min(10, fmt.indent()))
            levels.setdefault(lvl, fmt.style())
        name = f"L{len(self.lstyles) + 1}"
        self.lstyles.append((name, levels))
        # cada elemento va anidado tantas veces como su nivel (la numeración sigue en toda la lista)
        xml = [f'<text:list text:style-name="{name}">']
        for b in run:
            lvl = max(1, min(10, b.textList().format().indent()))
            xml.append("<text:list-item>" + "<text:list><text:list-item>" * (lvl - 1) + self._block(b, in_list=True)
                       + "</text:list-item></text:list>" * (lvl - 1) + "</text:list-item>")
        xml.append("</text:list>")
        out.append("".join(xml))
        run.clear()

    def _block(self, block, in_list=False):
        bf = block.blockFormat()
        key = bf.property(S.STYLE_PROP) or ("h%d" % bf.headingLevel() if bf.headingLevel() else "normal")
        if key not in S.STYLES:
            key = "normal"
        toc = bf.property(S.TOC_PROP)
        parent = NAMED[key][0] if not toc else f"Contents_20_{int(toc)}"
        props = {}
        al = S.align_name(bf.alignment())
        props["fo:text-align"] = {"left": "start", "center": "center", "right": "end", "justify": "justify"}[al]
        if not in_list:
            if bf.leftMargin():
                props["fo:margin-left"] = _pt(bf.leftMargin() / PX_PER_PT)
            if bf.textIndent():
                props["fo:text-indent"] = _pt(bf.textIndent() / PX_PER_PT)
        props["fo:margin-top"] = _pt(bf.topMargin() / PX_PER_PT)
        props["fo:margin-bottom"] = _pt(bf.bottomMargin() / PX_PER_PT)
        if bf.lineHeightType() == S.LH_PROPORTIONAL and bf.lineHeight() > 0:
            props["fo:line-height"] = f"{bf.lineHeight():.0f}%"
        elif bf.lineHeightType() == S.LH_MINIMUM and bf.lineHeight() > 0:
            props["style:line-height-at-least"] = _pt(bf.lineHeight() / PX_PER_PT)
        if bf.pageBreakPolicy() & QTextFormat.PageBreak_AlwaysBefore:
            props["fo:break-before"] = "page"
        if bf.pageBreakPolicy() & QTextFormat.PageBreak_AlwaysAfter:
            props["fo:break-after"] = "page"
        if bf.background().style() != Qt.NoBrush and bf.background().color().alpha() > 0:
            props["fo:background-color"] = bf.background().color().name()
        tabs = []
        for tab in bf.tabPositions():
            kind = {1: "right", 2: "center"}.get(int(tab.type.value), "left")
            tabs.append((_pt(tab.position / PX_PER_PT), kind, bool(toc) and kind == "right"))
        style = self._pstyle(parent, props, tabs)
        inner = self._inline(block)
        lvl = S.STYLES[key].get("heading", 0)
        if lvl and not toc:
            return f'<text:h text:style-name="{style}" text:outline-level="{lvl}">{inner}</text:h>'
        return f'<text:p text:style-name="{style}">{inner}</text:p>'

    def _inline(self, block):
        out = []
        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                out.append(self._fragment(frag))
            it += 1
        return "".join(out)

    def _fragment(self, frag):
        cf = frag.charFormat()
        text = frag.text()
        if cf.isImageFormat():
            imf = cf.toImageFormat()
            img = self.q.resource(QTextDocument.ImageResource, QUrl(imf.name()))
            if not isinstance(img, QImage) or img.isNull():
                return ""
            buf = QBuffer()
            buf.open(QIODevice.WriteOnly)
            img.save(buf, "PNG")
            w = imf.width() or img.width()
            h = imf.height() or (img.height() * w / img.width())
            out = []
            for _ in text:
                n = len(self.pictures) + 1
                name = f"Pictures/imagen{n}.png"
                self.pictures[name] = bytes(buf.data())
                out.append(f'<draw:frame draw:name="Imagen{n}" text:anchor-type="as-char" '
                           f'svg:width="{_pt(w / PX_PER_PT)}" svg:height="{_pt(h / PX_PER_PT)}" draw:z-index="0">'
                           f'<draw:image xlink:href="{name}" xlink:type="simple" xlink:show="embed" '
                           f'xlink:actuate="onLoad"/></draw:frame>')
            return "".join(out)
        text = text.replace("￼", "")
        if not text:
            return ""
        link = cf.isAnchor() and bool(cf.anchorHref())
        body = _text_xml(text)
        ts = self._tstyle(self._text_props(cf, link))
        if ts:
            body = f'<text:span text:style-name="{ts}">{body}</text:span>'
        if link:
            body = f'<text:a xlink:type="simple" xlink:href="{escape(cf.anchorHref(), {chr(34): "&quot;"})}">' \
                   f'{body}</text:a>'
        return body

    def _table(self, qt, out):
        rows, cols = qt.rows(), qt.columns()
        tf = qt.format()
        border = tf.border() > 0
        n = len(self.tblstyles) + 1
        tname = f"Tabla{n}"
        width_mm = self.page["w"] - self.page["margins"][1] - self.page["margins"][3]
        self.tblstyles.append((tname, width_mm))
        cons = tf.columnWidthConstraints()
        ws = [c.rawValue() if c.type() == QTextLength.PercentageLength else 0 for c in cons] if len(cons) == cols else []
        if not ws or not all(ws):
            ws = [100 / cols] * cols
        tot = sum(ws)
        xml = [f'<table:table table:name="{tname}" table:style-name="{tname}">']
        for c in range(cols):
            cname = f"{tname}.C{c + 1}"
            self.colstyles[cname] = (width_mm * ws[c] / tot, int(ws[c] * 1000 / tot))
            xml.append(f'<table:table-column table:style-name="{cname}"/>')
        for r in range(rows):
            xml.append("<table:table-row>")
            for c in range(cols):
                cell = qt.cellAt(r, c)
                if (cell.row(), cell.column()) != (r, c):
                    xml.append("<table:covered-table-cell/>")
                    continue
                bg = cell.format().background()
                bgc = bg.color().name() if bg.style() != Qt.NoBrush and bg.color().alpha() > 0 else None
                ck = (border, bgc)
                if ck not in self.cstyles:
                    self.cstyles[ck] = f"C{len(self.cstyles) + 1}"
                attrs = f' table:style-name="{self.cstyles[ck]}" office:value-type="string"'
                if cell.columnSpan() > 1:
                    attrs += f' table:number-columns-spanned="{cell.columnSpan()}"'
                if cell.rowSpan() > 1:
                    attrs += f' table:number-rows-spanned="{cell.rowSpan()}"'
                inner = []
                self._frame_cell(cell, inner)
                xml.append(f"<table:table-cell{attrs}>{''.join(inner) or '<text:p/>'}</table:table-cell>")
            xml.append("</table:table-row>")
        xml.append("</table:table>")
        out.append("".join(xml))

    def _frame_cell(self, cell, out):
        it = cell.begin()
        run = []
        while not it.atEnd():
            b = it.currentBlock()
            if b.isValid():
                if b.textList() is not None:
                    run.append(b)
                else:
                    self._flush_list(run, out)
                    out.append(self._block(b))
            it += 1
        self._flush_list(run, out)

    # ------------------------------------------------------------ partes del archivo
    def _font_decls(self):
        return "<office:font-face-decls>" + "".join(
            f'<style:font-face style:name="{escape(f, {chr(34): "&quot;"})}" '
            f'svg:font-family="{escape(_quote_font(f), {chr(34): "&quot;"})}"/>'
            for f in sorted(self.fonts)) + "</office:font-face-decls>"

    def _content(self):
        auto = []
        for (parent, props, tabs), name in self.pstyles.items():
            attrs = "".join(f' {k}="{v}"' for k, v in props)
            tab_xml = ""
            if tabs:
                tab_xml = "<style:tab-stops>" + "".join(
                    f'<style:tab-stop style:position="{pos}" style:type="{kind}"'
                    + (' style:leader-style="dotted" style:leader-text="."' if dots else "") + "/>"
                    for pos, kind, dots in tabs) + "</style:tab-stops>"
            auto.append(f'<style:style style:name="{name}" style:family="paragraph" '
                        f'style:parent-style-name="{parent}"><style:paragraph-properties{attrs}>{tab_xml}'
                        f'</style:paragraph-properties></style:style>')
        for props, name in self.tstyles.items():
            attrs = "".join(f' {k}="{escape(v, {chr(34): "&quot;"})}"' for k, v in props)
            auto.append(f'<style:style style:name="{name}" style:family="text">'
                        f'<style:text-properties{attrs}/></style:style>')
        for name, width_mm in self.tblstyles:
            auto.append(f'<style:style style:name="{name}" style:family="table"><style:table-properties '
                        f'style:width="{_mm(width_mm)}" table:align="margins"/></style:style>')
        for name, (w, rel) in self.colstyles.items():
            auto.append(f'<style:style style:name="{name}" style:family="table-column"><style:table-column-properties '
                        f'style:column-width="{_mm(w)}" style:rel-column-width="{rel}*"/></style:style>')
        for (border, bg), name in self.cstyles.items():
            attrs = ' fo:padding="0.1cm"'
            attrs += ' fo:border="0.5pt solid #9aa0a6"' if border else ' fo:border="none"'
            if bg:
                attrs += f' fo:background-color="{bg}"'
            auto.append(f'<style:style style:name="{name}" style:family="table-cell">'
                        f'<style:table-cell-properties{attrs}/></style:style>')
        for name, levels in self.lstyles:
            lv = []
            for n in range(1, 11):
                st = levels.get(n)
                if st is None:
                    st = levels.get(1, QTextListFormat.ListDisc)
                indent = 0.635 * n
                pos = ('<style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
                       f'<style:list-level-label-alignment text:label-followed-by="listtab" '
                       f'text:list-tab-stop-position="{indent:.3f}cm" fo:text-indent="-0.635cm" '
                       f'fo:margin-left="{indent:.3f}cm"/></style:list-level-properties>')
                if st in BULLET_CHARS:
                    lv.append(f'<text:list-level-style-bullet text:level="{n}" text:bullet-char="{BULLET_CHARS[st]}">'
                              f'{pos}</text:list-level-style-bullet>')
                else:
                    lv.append(f'<text:list-level-style-number text:level="{n}" style:num-suffix="." '
                              f'style:num-format="{NUM_BY_STYLE.get(st, "1")}">{pos}'
                              f'</text:list-level-style-number>')
            auto.append(f'<text:list-style style:name="{name}">{"".join(lv)}</text:list-style>')
        return ('<?xml version="1.0" encoding="UTF-8"?>\n'
                f'<office:document-content {NS_DECL} office:version="1.3">'
                f'{self._font_decls()}<office:automatic-styles>{"".join(auto)}</office:automatic-styles>'
                f'<office:body><office:text>{"".join(self.body) or "<text:p/>"}</office:text></office:body>'
                '</office:document-content>').encode("utf-8")

    def _named_styles(self):
        f, size = self.def_font, self.def_size
        fq = escape(f, {chr(34): "&quot;"})
        out = [f'<style:default-style style:family="paragraph"><style:paragraph-properties '
               f'style:tab-stop-distance="1.25cm"/><style:text-properties style:font-name="{fq}" '
               f'fo:font-size="{_pt(size)}" fo:language="es" fo:country="ES"/></style:default-style>',
               '<style:style style:name="Standard" style:family="paragraph" style:class="text"/>',
               '<style:style style:name="Heading" style:family="paragraph" style:parent-style-name="Standard" '
               'style:next-style-name="Standard" style:class="text"><style:paragraph-properties '
               'fo:keep-with-next="always"/></style:style>']
        for key, (name, display) in NAMED.items():
            if key == "normal":
                continue
            st = S.STYLES[key]
            lvl = st.get("heading", 0)
            parent = "Heading" if lvl or key in ("title", "subtitle") else "Standard"
            tp = []
            fam = st.get("font")
            if fam and fam != "major":
                tp.append(f'style:font-name="{escape(fam)}"')
                self.fonts.add(fam)
            if st.get("size"):
                tp.append(f'fo:font-size="{_pt(st["size"])}"')
            if st.get("bold"):
                tp.append('fo:font-weight="bold"')
            if st.get("italic"):
                tp.append('fo:font-style="italic"')
            if st.get("color"):
                tp.append(f'fo:color="{st["color"]}"')
            pp = [f'fo:margin-top="{_pt(st.get("before", 0))}"', f'fo:margin-bottom="{_pt(st.get("after", 8))}"']
            if st.get("indent"):
                pp.append(f'fo:margin-left="{_pt(st["indent"])}"')
            if st.get("bg"):
                pp.append(f'fo:background-color="{st["bg"]}"')
            extra = f' style:default-outline-level="{lvl}"' if lvl else ""
            out.append(f'<style:style style:name="{name}" style:display-name="{display}" style:family="paragraph" '
                       f'style:parent-style-name="{parent}" style:next-style-name="Standard"{extra} '
                       f'style:class="text"><style:paragraph-properties {" ".join(pp)}/>'
                       f'<style:text-properties {" ".join(tp)}/></style:style>')
        for n in range(1, 4):
            out.append(f'<style:style style:name="Contents_20_{n}" style:display-name="Contents {n}" '
                       f'style:family="paragraph" style:parent-style-name="Standard" style:class="index">'
                       f'<style:paragraph-properties fo:margin-left="{_pt(11 * (n - 1))}" fo:margin-bottom="5pt"/>'
                       f'</style:style>')
        for side in ("Header", "Footer"):
            out.append(f'<style:style style:name="{side}" style:family="paragraph" style:parent-style-name="Standard" '
                       f'style:class="extra"><style:text-properties fo:font-size="{headfoot.SIZE_PT}pt"/>'
                       f'</style:style>')
        return "".join(out)

    def _styles(self):
        named = self._named_styles()       # (antes de las fuentes: puede añadir alguna)
        pg = self.page
        t, r, b, l = pg["margins"]
        head, foot = headfoot.effective(pg)
        has_h, has_f = any(x.strip() for x in head), any(x.strip() for x in foot)
        width = pg["w"] - l - r
        # en OpenDocument el encabezado va dentro del margen: se reparte para que el texto empiece donde siempre
        hf_props = {}
        top, bottom = t, b
        if has_h:
            top = max(5.0, t / 2)
            hf_props["header"] = (t - top)
        if has_f:
            bottom = max(5.0, b / 2)
            hf_props["footer"] = (b - bottom)
        auto = [f'<style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="{_mm(pg["w"])}" '
                f'fo:page-height="{_mm(pg["h"])}" style:print-orientation="'
                f'{"landscape" if pg["w"] > pg["h"] else "portrait"}" fo:margin-top="{_mm(top)}" '
                f'fo:margin-bottom="{_mm(bottom)}" fo:margin-left="{_mm(l)}" fo:margin-right="{_mm(r)}"/>']
        for side, key in (("header", "header"), ("footer", "footer")):
            if key in hf_props:
                total = hf_props[key]
                gap = min(total / 2, 5.0)
                mattr = "fo:margin-bottom" if side == "header" else "fo:margin-top"
                auto.append(f'<style:{side}-style><style:header-footer-properties fo:min-height="{_mm(total - gap)}" '
                            f'{mattr}="{_mm(gap)}" style:dynamic-spacing="false"/></style:{side}-style>')
            else:
                auto.append(f"<style:{side}-style/>")
        auto.append("</style:page-layout>")
        auto.append(f'<style:style style:name="MP1" style:family="paragraph" style:parent-style-name="Header">'
                    f'<style:paragraph-properties><style:tab-stops>'
                    f'<style:tab-stop style:position="{_mm(width / 2)}" style:type="center"/>'
                    f'<style:tab-stop style:position="{_mm(width)}" style:type="right"/>'
                    f'</style:tab-stops></style:paragraph-properties></style:style>')
        for k, al in enumerate(("start", "center", "end")):
            auto.append(f'<style:style style:name="MP{k + 2}" style:family="paragraph" '
                        f'style:parent-style-name="Header"><style:paragraph-properties fo:text-align="{al}"/>'
                        f'</style:style>')
        master = '<style:master-page style:name="Standard" style:page-layout-name="pm1">'
        for side, vals, on in (("header", head, has_h), ("footer", foot, has_f)):
            if on:
                master += f"<style:{side}>{_hf_xml(vals)}</style:{side}>"
        master += "</style:master-page>"
        return ('<?xml version="1.0" encoding="UTF-8"?>\n'
                f'<office:document-styles {NS_DECL} office:version="1.3">{self._font_decls()}'
                f'<office:styles>{named}</office:styles>'
                f'<office:automatic-styles>{"".join(auto)}</office:automatic-styles>'
                f'<office:master-styles>{master}</office:master-styles></office:document-styles>').encode("utf-8")

    def _meta(self):
        props = self.page.get("props") or {}
        m = [f"<meta:generator>TextoFácil/{__version__}</meta:generator>"]
        if props.get("title"):
            m.append(f"<dc:title>{escape(props['title'])}</dc:title>")
        if props.get("subject"):
            m.append(f"<dc:subject>{escape(props['subject'])}</dc:subject>")
        if props.get("author"):
            m.append(f"<meta:initial-creator>{escape(props['author'])}</meta:initial-creator>")
        for k in re.split(r"\s*[,;]\s*", props.get("keywords") or ""):
            if k:
                m.append(f"<meta:keyword>{escape(k)}</meta:keyword>")
        return ('<?xml version="1.0" encoding="UTF-8"?>\n'
                f'<office:document-meta {NS_DECL} office:version="1.3"><office:meta>{"".join(m)}</office:meta>'
                '</office:document-meta>').encode("utf-8")

    def _manifest(self):
        ent = ['<manifest:file-entry manifest:full-path="/" manifest:version="1.3" '
               f'manifest:media-type="{MIME}"/>']
        for f in ("content.xml", "styles.xml", "meta.xml"):
            ent.append(f'<manifest:file-entry manifest:full-path="{f}" manifest:media-type="text/xml"/>')
        for name in self.pictures:
            ent.append(f'<manifest:file-entry manifest:full-path="{name}" manifest:media-type="image/png"/>')
        return ('<?xml version="1.0" encoding="UTF-8"?>\n'
                f'<manifest:manifest xmlns:manifest="{NS["manifest"]}" manifest:version="1.3">{"".join(ent)}'
                '</manifest:manifest>').encode("utf-8")


def _quote_font(f):
    return f"'{f}'" if " " in f else f


def _text_xml(text):
    """Texto → XML de OpenDocument (espacios seguidos, tabuladores y saltos de línea con sus etiquetas)."""
    out = []
    for piece in re.split(r"(\t| | |\n| {2,})", text):
        if not piece:
            continue
        if piece == "\t":
            out.append("<text:tab/>")
        elif piece in (" ", " ", "\n"):
            out.append("<text:line-break/>")
        elif piece.startswith("  "):
            out.append(f' <text:s text:c="{len(piece) - 1}"/>')
        else:
            out.append(escape(piece))
    s = "".join(out)
    # un espacio al principio o al final también se perdería
    if s.startswith(" "):
        s = '<text:s/>' + s[1:]
    if s.endswith(" ") and not s.endswith("/> "):
        s = s[:-1] + '<text:s/>'
    return s


def _hf_xml(vals):
    """Encabezado o pie [izquierda, centro, derecha] → párrafos con tabulaciones y campos."""
    cols = [v.split("\n") if v.strip() else [] for v in vals]
    n = max(len(c) for c in cols)
    used = [k for k in range(3) if cols[k]]
    out = []

    def fields(text):
        res = []
        for piece in re.split(r"(\{p\}|\{n\}|\{fecha\})", text):
            if piece == "{p}":
                res.append('<text:page-number text:select-page="current">1</text:page-number>')
            elif piece == "{n}":
                res.append("<text:page-count>1</text:page-count>")
            elif piece == "{fecha}":
                res.append(f'<text:date text:fixed="false">{headfoot.today()}</text:date>')
            elif piece:
                res.append(_text_xml(piece))
        return "".join(res)
    for i in range(n):
        if len(used) == 1:
            k = used[0]
            out.append(f'<text:p text:style-name="MP{k + 2}">{fields(cols[k][i] if i < len(cols[k]) else "")}</text:p>')
            continue
        parts = [fields(cols[k][i] if i < len(cols[k]) else "") for k in range(3)]
        out.append(f'<text:p text:style-name="MP1">{parts[0]}<text:tab/>{parts[1]}<text:tab/>{parts[2]}</text:p>')
    return "".join(out)


def write_odt(doc, page):
    """QTextDocument + Page → bytes del .odt."""
    return _Writer(doc, page).write()
