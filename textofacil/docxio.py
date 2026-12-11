"""Abrir y guardar documentos de Word (.docx) con python-docx.

El editor trabaja con un QTextDocument de Qt. Al abrir, cada párrafo y cada trozo de texto (run) de Word se
convierte a formatos de Qt resolviendo la herencia de Word (run → estilo de carácter → estilo de párrafo →
valores por defecto del documento → tema), para que se vea como en Word. Al guardar se hace al revés.

Se conservan: texto, negrita, cursiva, subrayado, tachado, fuente, tamaño, color, resaltado, superíndice y
subíndice, alineación, sangrías, espaciado, interlineado, títulos (Título, Título 1-6, Cita…), listas con
viñetas y numeradas (con niveles), tablas (con celdas combinadas), imágenes, enlaces, saltos de página,
tamaño y márgenes de la página, encabezado y pie de página (texto y campos de página, total y fecha),
tabulaciones, sombreado de celdas, índice (estilos «toc N») y propiedades del documento.
No se conservan (y se avisa al abrir): imágenes en el encabezado o el pie, notas al pie, comentarios, cuadros de texto.
"""
import io
import re
import uuid

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Mm, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, Qt, QUrl
from PySide6.QtGui import (QBrush, QColor, QFont, QImage, QTextBlockFormat, QTextCharFormat, QTextCursor,
                           QTextDocument, QTextFormat, QTextImageFormat, QTextLength,
                           QTextListFormat, QTextOption, QTextTableFormat)

from . import headfoot
from . import styles as S

PX_PER_PT = 96 / 72
EMU_PER_PX = 9525

HIGHLIGHT = {
    "yellow": "#ffff00", "green": "#00ff00", "cyan": "#00ffff", "magenta": "#ff00ff", "blue": "#0000ff",
    "red": "#ff0000", "darkBlue": "#000080", "darkCyan": "#008080", "darkGreen": "#008000",
    "darkMagenta": "#800080", "darkRed": "#800000", "darkYellow": "#808000", "darkGray": "#808080",
    "lightGray": "#c0c0c0", "black": "#000000", "white": "#ffffff",
}
HIGHLIGHT_BY_HEX = {v: k for k, v in HIGHLIGHT.items()}

THEME_COLORS = {"text1": "#000000", "dark1": "#000000", "text2": "#44546a", "dark2": "#44546a",
                "background1": "#ffffff", "light1": "#ffffff", "accent1": "#4472c4", "accent2": "#ed7d31",
                "accent3": "#a5a5a5", "accent4": "#ffc000", "accent5": "#5b9bd5", "accent6": "#70ad47",
                "hyperlink": "#0563c1"}

LIST_STYLES = {"bullet": QTextListFormat.ListDisc, "decimal": QTextListFormat.ListDecimal,
               "lowerLetter": QTextListFormat.ListLowerAlpha, "upperLetter": QTextListFormat.ListUpperAlpha,
               "lowerRoman": QTextListFormat.ListLowerRoman, "upperRoman": QTextListFormat.ListUpperRoman}
BULLETS_BY_LEVEL = [QTextListFormat.ListDisc, QTextListFormat.ListCircle, QTextListFormat.ListSquare]

ALIGN_IN = {WD_ALIGN_PARAGRAPH.CENTER: "center", WD_ALIGN_PARAGRAPH.RIGHT: "right",
            WD_ALIGN_PARAGRAPH.JUSTIFY: "justify", WD_ALIGN_PARAGRAPH.DISTRIBUTE: "justify"}


class Page(dict):
    """Tamaño (mm), márgenes (mm: arriba, derecha, abajo, izquierda), número de página, encabezado y pie
    (tres textos cada uno: izquierda, centro, derecha) y propiedades del documento."""

    def __init__(self, **kw):
        super().__init__(w=210.0, h=297.0, margins=[25.0, 25.0, 25.0, 25.0], page_numbers=False,
                         header=["", "", ""], footer=["", "", ""], props={})
        self.update(kw)


PROPS = (("title", "Título"), ("subject", "Asunto"), ("author", "Autor"), ("keywords", "Palabras clave"))
TAB_ALIGN = {"left": 0, "right": 1, "center": 2}      # QTextOption.TabType


# ---------------------------------------------------------- encabezado y pie
def _field_token(instr):
    w = (instr or "").strip().split()
    w = w[0].upper() if w else ""
    if w == "PAGE":
        return "{p}"
    if w in ("NUMPAGES", "SECTIONPAGES"):
        return "{n}"
    if w in ("DATE", "TIME", "CREATEDATE", "SAVEDATE", "PRINTDATE"):
        return "{fecha}"
    return None


def hf_paragraph_text(p_el):
    """Texto de un párrafo de encabezado o pie, con los campos convertidos en {p}, {n} y {fecha}."""
    out = []
    st = {"mode": None, "instr": ""}

    def walk(el):
        for ch in el:
            t = ch.tag
            if t in (qn("w:pPr"), qn("w:rPr")):
                continue
            if t == qn("w:fldSimple"):
                tok = _field_token(ch.get(qn("w:instr")))
                if tok:
                    out.append(tok)
                else:
                    walk(ch)
                continue
            if t == qn("w:fldChar"):
                typ = ch.get(qn("w:fldCharType"))
                if typ == "begin":
                    st["mode"], st["instr"] = "instr", ""
                elif typ == "separate":
                    tok = _field_token(st["instr"])
                    if tok:
                        out.append(tok)
                        st["mode"] = "skip"
                    else:
                        st["mode"] = None
                elif typ == "end":
                    st["mode"] = None
                continue
            if t == qn("w:instrText"):
                st["instr"] += ch.text or ""
                continue
            if t == qn("w:t"):
                if st["mode"] not in ("skip", "instr"):
                    out.append(ch.text or "")
                continue
            if t == qn("w:tab"):
                out.append("\t")
                continue
            if t in (qn("w:br"), qn("w:cr")):
                out.append("\n")
                continue
            walk(ch)
    walk(p_el)
    return "".join(out)


def read_hf(part):
    """Encabezado o pie de python-docx → [izquierda, centro, derecha]."""
    res = [[], [], []]
    for para in part.paragraphs:
        text = hf_paragraph_text(para._p)
        for line in text.split("\n"):
            if not line.strip():
                continue
            parts = line.split("\t")
            if len(parts) == 1:
                al = para.alignment
                if al is None and para.style is not None:
                    al = para.style.paragraph_format.alignment
                pos = {WD_ALIGN_PARAGRAPH.CENTER: 1, WD_ALIGN_PARAGRAPH.RIGHT: 2}.get(al, 0)
                vals = ["", "", ""]
                vals[pos] = parts[0]
            elif len(parts) == 2:
                stops = [t.alignment for t in para.paragraph_format.tab_stops]
                only_right = stops and all(s == WD_TAB_ALIGNMENT.RIGHT for s in stops if s != WD_TAB_ALIGNMENT.CLEAR)
                vals = [parts[0], "", parts[1]] if only_right else [parts[0], parts[1], ""]
            else:
                vals = [parts[0], parts[1], " ".join(x for x in parts[2:] if x)]
            for k in range(3):
                if vals[k].strip():
                    res[k].append(vals[k].strip())
    return ["\n".join(x) for x in res]


# ================================================================ abrir
class _Reader:
    def __init__(self, data):
        self.d = Document(io.BytesIO(data))
        self.warnings = []
        self.lists = {}
        self.pending_break = False
        self.images = 0
        self._defaults()
        self._numbering()

    # ---------------------------------------------------------- valores por defecto
    def _defaults(self):
        self.def_font, self.def_size = "Calibri", 11.0
        self.def_after, self.def_line = 0.0, 1.0
        theme_minor, theme_major = None, None
        try:
            for rel in self.d.part.rels.values():
                if rel.reltype.endswith("/theme"):
                    xml = rel.target_part.blob.decode("utf-8", "ignore")
                    m = re.search(r"<a:minorFont>\s*<a:latin typeface=\"([^\"]+)\"", xml)
                    theme_minor = m.group(1) if m else None
                    m = re.search(r"<a:majorFont>\s*<a:latin typeface=\"([^\"]+)\"", xml)
                    theme_major = m.group(1) if m else None
        except Exception:
            pass
        self.theme_minor = theme_minor or "Calibri"
        self.theme_major = theme_major or self.theme_minor
        dd = self.d.styles.element.find(qn("w:docDefaults"))
        if dd is not None:
            rpr = dd.find(qn("w:rPrDefault") + "/" + qn("w:rPr"))
            if rpr is not None:
                f = rpr.find(qn("w:rFonts"))
                if f is not None:
                    self.def_font = f.get(qn("w:ascii")) or self._theme_font(f.get(qn("w:asciiTheme"))) or self.def_font
                sz = rpr.find(qn("w:sz"))
                if sz is not None:
                    self.def_size = int(sz.get(qn("w:val"))) / 2
            ppr = dd.find(qn("w:pPrDefault") + "/" + qn("w:pPr"))
            if ppr is not None:
                sp = ppr.find(qn("w:spacing"))
                if sp is not None:
                    if sp.get(qn("w:after")):
                        self.def_after = int(sp.get(qn("w:after"))) / 20
                    if sp.get(qn("w:line")) and sp.get(qn("w:lineRule"), "auto") == "auto":
                        self.def_line = int(sp.get(qn("w:line"))) / 240

    def _theme_font(self, name):
        if not name:
            return None
        return self.theme_major if name.startswith("major") else self.theme_minor

    def _numbering(self):
        self.num_fmt = {}
        try:
            numbering = self.d.part.numbering_part.element
        except Exception:
            return
        abstract = {}
        for an in numbering.findall(qn("w:abstractNum")):
            lv = {}
            for l in an.findall(qn("w:lvl")):
                f = l.find(qn("w:numFmt"))
                lv[int(l.get(qn("w:ilvl")))] = f.get(qn("w:val")) if f is not None else "decimal"
            abstract[an.get(qn("w:abstractNumId"))] = lv
        for n in numbering.findall(qn("w:num")):
            a = n.find(qn("w:abstractNumId"))
            if a is not None:
                self.num_fmt[n.get(qn("w:numId"))] = abstract.get(a.get(qn("w:val")), {})

    # ---------------------------------------------------------- herencia de estilos
    @staticmethod
    def _chain(style):
        while style is not None:
            yield style
            style = style.base_style

    def _run_attr(self, run, para, get):
        v = get(run.font)
        if v is not None:
            return v
        rpr = run.element.rPr
        if rpr is not None and rpr.rStyle is not None:
            for st in self._chain(run.style):
                v = get(st.font)
                if v is not None:
                    return v
        for st in self._chain(para.style):
            v = get(st.font)
            if v is not None:
                return v
        return None

    def _para_attr(self, para, get):
        v = get(para.paragraph_format)
        if v is not None:
            return v
        for st in self._chain(para.style):
            v = get(st.paragraph_format)
            if v is not None:
                return v
        return None

    def _font_name(self, run, para):
        def get(font):
            rpr = getattr(font._element, "rPr", None)
            if rpr is None or rpr.rFonts is None:
                return None
            f = rpr.rFonts
            return f.get(qn("w:ascii")) or f.get(qn("w:hAnsi")) or self._theme_font(f.get(qn("w:asciiTheme")))
        return self._run_attr(run, para, get) or self.def_font

    def _color(self, run, para):
        def get(font):
            c = font.color
            if c is None or c.type is None:
                return None
            if c.rgb is not None:
                return "#" + str(c.rgb)
            name = str(c.theme_color).split(".")[-1].split(" ")[0].lower().replace("_", "") if c.theme_color else ""
            for k, v in THEME_COLORS.items():
                if k.replace("_", "") == name:
                    return v
            return None
        return self._run_attr(run, para, get)

    # ---------------------------------------------------------- recorrido
    def read(self):
        doc = QTextDocument()
        doc.setDefaultFont(QFont(self.def_font, round(self.def_size)))
        S.setup_document(doc)
        self.doc = doc
        page = self._page()
        cur = QTextCursor(doc)
        self._body(self.d.element.body, cur, first=[True])
        self._check_unsupported(page)
        return doc, page, self.warnings

    def _page(self):
        page = Page()
        try:
            s = self.d.sections[0]
            page["w"], page["h"] = s.page_width.mm, s.page_height.mm
            page["margins"] = [s.top_margin.mm, s.right_margin.mm, s.bottom_margin.mm, s.left_margin.mm]
        except Exception:
            pass
        try:
            cp = self.d.core_properties
            page["props"] = {k: (getattr(cp, k) or "") for k, _ in PROPS if getattr(cp, k, None)}
        except Exception:
            pass
        return page

    def _body(self, parent, cur, first):
        for el in parent.iterchildren():
            tag = el.tag
            if tag == qn("w:p"):
                self._paragraph(Paragraph(el, self.d), cur, first)
            elif tag == qn("w:tbl"):
                self._table(Table(el, self.d), cur, first)
            elif tag == qn("w:sdt"):
                content = el.find(qn("w:sdtContent"))
                if content is not None:
                    self._body(content, cur, first)

    def _block_format(self, para):
        bf = QTextBlockFormat()
        key = S.key_for_docx_style(para.style.name if para.style is not None else "")
        bf.setProperty(S.STYLE_PROP, key)
        lvl = S.STYLES[key].get("heading", 0)
        if lvl:
            bf.setHeadingLevel(lvl)
        al = self._para_attr(para, lambda pf: pf.alignment)
        bf.setAlignment(S.ALIGN[ALIGN_IN.get(al, "left")])
        li = self._para_attr(para, lambda pf: pf.left_indent)
        if li:
            bf.setLeftMargin(max(0.0, li.pt * PX_PER_PT))
        fi = self._para_attr(para, lambda pf: pf.first_line_indent)
        if fi:
            bf.setTextIndent(fi.pt * PX_PER_PT)
        sb = self._para_attr(para, lambda pf: pf.space_before)
        sa = self._para_attr(para, lambda pf: pf.space_after)
        bf.setTopMargin((sb.pt if sb is not None else 0) * PX_PER_PT)
        bf.setBottomMargin((sa.pt if sa is not None else self.def_after) * PX_PER_PT)
        ls = self._para_attr(para, lambda pf: pf.line_spacing)
        if isinstance(ls, float):
            bf.setLineHeight(ls * 100, S.LH_PROPORTIONAL)
        elif ls is not None:
            bf.setLineHeight(ls.pt * PX_PER_PT, S.LH_MINIMUM)
        elif self.def_line != 1.0:
            bf.setLineHeight(self.def_line * 100, S.LH_PROPORTIONAL)
        try:
            tabs = []
            for ts in para.paragraph_format.tab_stops:
                if ts.alignment in (WD_TAB_ALIGNMENT.CLEAR,):
                    continue
                kind = {WD_TAB_ALIGNMENT.RIGHT: "right", WD_TAB_ALIGNMENT.CENTER: "center"}.get(ts.alignment, "left")
                tabs.append(QTextOption.Tab(ts.position.pt * PX_PER_PT, QTextOption.TabType(TAB_ALIGN[kind])))
            if tabs:
                bf.setTabPositions(tabs)
        except Exception:
            pass
        sname = (para.style.name or "").lower() if para.style is not None else ""
        m = re.match(r"toc (\d)$", sname)
        if m:
            bf.setProperty(S.TOC_PROP, min(3, int(m.group(1))))
        if self._para_attr(para, lambda pf: pf.page_break_before) or self.pending_break:
            bf.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
            self.pending_break = False
        return bf

    def _list_info(self, para):
        ppr = para._p.pPr
        num = ppr.numPr if ppr is not None else None
        if num is None:
            for st in self._chain(para.style):
                spr = st.element.pPr
                if spr is not None and spr.numPr is not None:
                    num = spr.numPr
                    break
        if num is None or num.numId is None:
            return None
        nid = str(num.numId.val)
        if nid == "0":
            return None
        ilvl = int(num.ilvl.val) if num.ilvl is not None else 0
        # «List Bullet 2», «List Number 3»…: el nivel va en el nombre del estilo
        m = re.match(r"list (bullet|number|paragraph)? ?(\d)$", (para.style.name or "").lower()) if para.style else None
        fmt = self.num_fmt.get(nid, {}).get(ilvl, "decimal")
        if m and ilvl == 0:
            ilvl = int(m.group(2)) - 1
        return nid, ilvl, fmt

    def _paragraph(self, para, cur, first):
        bf = self._block_format(para)
        if first[0]:
            cur.setBlockFormat(bf)
            first[0] = False
        else:
            cur.insertBlock(bf)
        info = self._list_info(para)
        if info:
            nid, ilvl, fmt = info
            key = (nid, ilvl)
            lst = self.lists.get(key)
            if lst is None:
                lf = QTextListFormat()
                lf.setStyle(BULLETS_BY_LEVEL[ilvl % 3] if fmt == "bullet" else LIST_STYLES.get(fmt, QTextListFormat.ListDecimal))
                lf.setIndent(ilvl + 1)
                self.lists[key] = cur.createList(lf)
            else:
                lst.add(cur.block())
            b = cur.blockFormat()
            b.setLeftMargin(0)
            b.setTextIndent(0)
            cur.setBlockFormat(b)
        for item in para.iter_inner_content():
            if hasattr(item, "address"):        # enlace
                for r in item.runs:
                    self._run(r, para, cur, href=item.address or (("#" + item.fragment) if item.fragment else ""))
            else:
                self._run(item, para, cur)

    def _char_format(self, run, para):
        cf = QTextCharFormat()
        cf.setFontFamilies([self._font_name(run, para)])
        size = self._run_attr(run, para, lambda f: f.size)
        cf.setFontPointSize(size.pt if size is not None else self.def_size)
        if self._run_attr(run, para, lambda f: f.bold):
            cf.setFontWeight(QFont.Bold)
        if self._run_attr(run, para, lambda f: f.italic):
            cf.setFontItalic(True)
        u = self._run_attr(run, para, lambda f: f.underline)
        if u:
            cf.setFontUnderline(True)
        if self._run_attr(run, para, lambda f: f.strike):
            cf.setFontStrikeOut(True)
        if self._run_attr(run, para, lambda f: f.superscript):
            cf.setVerticalAlignment(QTextCharFormat.AlignSuperScript)
        elif self._run_attr(run, para, lambda f: f.subscript):
            cf.setVerticalAlignment(QTextCharFormat.AlignSubScript)
        c = self._color(run, para)
        if c:
            cf.setForeground(QColor(c))
        rpr = run.element.rPr
        if rpr is not None:
            h = rpr.find(qn("w:highlight"))
            if h is not None and h.get(qn("w:val")) in HIGHLIGHT:
                cf.setBackground(QColor(HIGHLIGHT[h.get(qn("w:val"))]))
            shd = rpr.find(qn("w:shd"))
            if shd is not None and shd.get(qn("w:fill")) not in (None, "auto"):
                cf.setBackground(QColor("#" + shd.get(qn("w:fill"))))
        return cf

    def _run(self, run, para, cur, href=None):
        cf = self._char_format(run, para)
        if href:
            cf.setAnchor(True)
            cf.setAnchorHref(href)
            cf.setForeground(QColor("#0563c1"))
            cf.setFontUnderline(True)
        r = run.element
        for child in r.iterchildren():
            tag = child.tag
            if tag == qn("w:t"):
                cur.insertText(child.text or "", cf)
            elif tag == qn("w:tab"):
                cur.insertText("\t", cf)
            elif tag in (qn("w:br"), qn("w:cr")):
                if child.get(qn("w:type")) == "page":
                    self.pending_break = True
                else:
                    cur.insertText(" ", cf)
            elif tag == qn("w:drawing"):
                self._image(child, cur)
            elif tag == qn("w:noBreakHyphen"):
                cur.insertText("‑", cf)
            elif tag == qn("w:sym"):
                ch = child.get(qn("w:char"))
                if ch:
                    try:
                        cur.insertText(chr(int(ch, 16)), cf)
                    except ValueError:
                        pass
        if self.pending_break and not cur.block().text():
            b = cur.blockFormat()
            b.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
            cur.setBlockFormat(b)
            self.pending_break = False

    def _image(self, drawing, cur):
        blip = drawing.find(".//" + qn("a:blip"))
        if blip is None:
            return
        rid = blip.get(qn("r:embed"))
        try:
            blob = self.d.part.related_parts[rid].blob
        except Exception:
            return
        img = QImage.fromData(QByteArray(blob))
        if img.isNull():
            return
        ext = drawing.find(".//" + qn("wp:extent"))
        w, h = img.width(), img.height()
        if ext is not None:
            w, h = int(ext.get("cx")) / EMU_PER_PX, int(ext.get("cy")) / EMU_PER_PX
        name = f"img://{uuid.uuid4().hex}.png"
        self.doc.addResource(QTextDocument.ImageResource, QUrl(name), img)
        f = QTextImageFormat()
        f.setName(name)
        f.setWidth(w)
        f.setHeight(h)
        cur.insertImage(f)
        self.images += 1

    def _table(self, table, cur, first):
        rows = table._tbl.tr_lst
        if not rows:
            return
        # rejilla: posición de cada celda teniendo en cuenta las combinadas
        grid_cols = len(table._tbl.tblGrid.gridCol_lst) if table._tbl.tblGrid is not None else 0
        layout = []        # (fila, columna, tc, colspan, vmerge)
        ncols = grid_cols
        for ri, tr in enumerate(rows):
            c = 0
            for tc in tr.tc_lst:
                span = tc.grid_span
                vm = tc.vMerge
                layout.append((ri, c, tc, span, vm))
                c += span
            ncols = max(ncols, c)
        if first[0]:
            first[0] = False
        tf = QTextTableFormat()
        tf.setBorderCollapse(True)
        style_name = table.style.name if table.style is not None else "Normal Table"
        tblpr = table._tbl.tblPr
        no_borders = (style_name in ("Normal Table", "Tabla normal")
                      and (tblpr is None or tblpr.find(qn("w:tblBorders")) is None)
                      and table._tbl.find(".//" + qn("w:tcBorders")) is None)
        tf.setBorder(0 if no_borders else 1)
        tf.setBorderBrush(QBrush(QColor("#9aa0a6")))
        tf.setCellPadding(4)
        tf.setCellSpacing(0)
        tf.setWidth(QTextLength(QTextLength.PercentageLength, 100))
        if table._tbl.tblGrid is not None:
            ws = [g.w for g in table._tbl.tblGrid.gridCol_lst]
            if ws and all(ws) and len(ws) == ncols:
                tot = sum(ws)
                tf.setColumnWidthConstraints([QTextLength(QTextLength.PercentageLength, w * 100 / tot) for w in ws])
        qt = cur.insertTable(len(rows), max(1, ncols), tf)
        # combinar celdas
        for ri, c, tc, span, vm in layout:
            if vm == "continue":
                continue
            rs = 1
            if vm == "restart":
                for rj in range(ri + 1, len(rows)):
                    cont = next((x for x in layout if x[0] == rj and x[1] == c), None)
                    if cont and cont[4] == "continue":
                        rs += 1
                    else:
                        break
            if span > 1 or rs > 1:
                qt.mergeCells(ri, c, rs, span)
        for ri, c, tc, span, vm in layout:
            if vm == "continue":
                continue
            cell = qt.cellAt(ri, c)
            tcpr = tc.tcPr
            shd = tcpr.find(qn("w:shd")) if tcpr is not None else None
            if shd is not None and shd.get(qn("w:fill")) not in (None, "auto", "FFFFFF", "ffffff"):
                cfmt = cell.format().toTableCellFormat()
                cfmt.setBackground(QColor("#" + shd.get(qn("w:fill"))))
                cell.setFormat(cfmt)
            cc = cell.firstCursorPosition()
            f = [True]
            for el in tc.iterchildren():
                if el.tag == qn("w:p"):
                    self._paragraph(Paragraph(el, self.d), cc, f)
                elif el.tag == qn("w:tbl"):
                    # tabla dentro de tabla: se aplana a texto
                    for p in el.iter(qn("w:p")):
                        self._paragraph(Paragraph(p, self.d), cc, f)
        # Qt deja un párrafo vacío tras la tabla: lo usa el siguiente párrafo
        cur.movePosition(QTextCursor.End)
        first[0] = True

    def _check_unsupported(self, page):
        body = self.d.element.body
        xml_has = lambda tag: body.find(".//" + qn(tag)) is not None  # noqa: E731
        try:
            sec = self.d.sections[0]
            for part, key in ((sec.header, "header"), (sec.footer, "footer")):
                if part.is_linked_to_previous:
                    continue
                page[key] = read_hf(part)
                el = part._element
                if el.find(".//" + qn("w:drawing")) is not None or el.find(".//" + qn("w:pict")) is not None:
                    self.warnings.append("imágenes o formas en el encabezado o el pie")
            if page["footer"][1].strip() == "{p}":
                page["page_numbers"] = True
                page["footer"][1] = ""
        except Exception:
            pass
        if xml_has("w:footnoteReference") or xml_has("w:endnoteReference"):
            self.warnings.append("notas al pie")
        if xml_has("w:commentReference"):
            self.warnings.append("comentarios")
        if xml_has("w:txbxContent"):
            self.warnings.append("cuadros de texto o formas")
        if len(self.d.sections) > 1:
            self.warnings.append("varias secciones (se usa la configuración de la primera)")
        self.warnings = list(dict.fromkeys(self.warnings))


def read_docx(data):
    """bytes del .docx → (QTextDocument, Page, avisos)."""
    return _Reader(data).read()


# ================================================================ guardar
class _Writer:
    def __init__(self, doc, page):
        self.q = doc
        self.page = page
        self.d = Document()
        self._setup()

    def _setup(self):
        s = self.d.sections[0]
        s.page_width, s.page_height = Mm(self.page["w"]), Mm(self.page["h"])
        t, r, b, l = self.page["margins"]
        s.top_margin, s.right_margin, s.bottom_margin, s.left_margin = Mm(t), Mm(r), Mm(b), Mm(l)
        f = self.q.defaultFont()
        normal = self.d.styles["Normal"]
        normal.font.name = f.family()
        normal.font.size = Pt(f.pointSizeF() if f.pointSizeF() > 0 else 11)
        rpr = normal.element.get_or_add_rPr()
        rf = rpr.get_or_add_rFonts()
        for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(k), f.family())
        head, foot = headfoot.effective(self.page)
        width = self.page["w"] - l - r
        for part, vals in ((s.header, head), (s.footer, foot)):
            if any(v.strip() for v in vals):
                self._write_hf(part, vals, width)
        cp = self.d.core_properties
        props = self.page.get("props") or {}
        for k, _ in PROPS:
            setattr(cp, k, props.get(k, "") or "")
        cp.comments = ""
        cp.last_modified_by = ""
        cp.revision = 1
        # el documento base trae un párrafo vacío: se quita
        for p in list(self.d.paragraphs):
            p._p.getparent().remove(p._p)

    def _write_hf(self, part, vals, width_mm):
        """Escribe un encabezado o pie: una línea por párrafo, con tabulaciones centrada y derecha."""
        part.is_linked_to_previous = False
        cols = [v.split("\n") if v.strip() else [] for v in vals]
        n = max(len(c) for c in cols)
        used = [k for k in range(3) if cols[k]]
        first = part.paragraphs[0]
        for i in range(n):
            p = first if i == 0 else part.add_paragraph()
            if len(used) == 1:
                k = used[0]
                p.alignment = (WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT)[k]
                self._hf_text(p, cols[k][i] if i < len(cols[k]) else "")
                continue
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            ppr = p._p.get_or_add_pPr()
            tabs = OxmlElement("w:tabs")
            for pos in (4680, 9360):            # las del estilo Encabezado/Pie de la plantilla: se anulan
                t = OxmlElement("w:tab")
                t.set(qn("w:val"), "clear")
                t.set(qn("w:pos"), str(pos))
                tabs.append(t)
            for val, pos in (("center", width_mm / 2), ("right", width_mm)):
                t = OxmlElement("w:tab")
                t.set(qn("w:val"), val)
                t.set(qn("w:pos"), str(int(round(pos * 1440 / 25.4))))
                tabs.append(t)
            ppr.append(tabs)
            for k in range(3):
                if k:
                    p.add_run().add_tab()
                self._hf_text(p, cols[k][i] if i < len(cols[k]) else "")

    @staticmethod
    def _hf_text(p, text):
        for piece in re.split(r"(\{p\}|\{n\}|\{fecha\})", text):
            if not piece:
                continue
            instr = {"{p}": "PAGE", "{n}": "NUMPAGES", "{fecha}": 'DATE \\@ "dd/MM/yyyy"'}.get(piece)
            if instr is None:
                r = p.add_run(piece)
                r.font.size = Pt(headfoot.SIZE_PT)
                continue
            fld = OxmlElement("w:fldSimple")
            fld.set(qn("w:instr"), instr)
            r = OxmlElement("w:r")
            rpr = OxmlElement("w:rPr")
            sz = OxmlElement("w:sz")
            sz.set(qn("w:val"), str(headfoot.SIZE_PT * 2))
            rpr.append(sz)
            r.append(rpr)
            t = OxmlElement("w:t")
            t.text = headfoot.today() if piece == "{fecha}" else "1"
            r.append(t)
            fld.append(r)
            p._p.append(fld)

    def write(self):
        self._frame(self.q.rootFrame(), self.d)
        out = io.BytesIO()
        self.d.save(out)
        return out.getvalue()

    def _frame(self, frame, container):
        it = frame.begin()
        while not it.atEnd():
            child = it.currentFrame()
            block = it.currentBlock()
            if child is not None:
                tbl = child if hasattr(child, "cellAt") else None
                if tbl is not None:
                    self._table(tbl, container)
            elif block.isValid():
                self._block(block, container)
            it += 1

    def _style_name(self, key, block):
        lst = block.textList()
        if lst is not None:
            fmt = lst.format()
            bullet = fmt.style() in (QTextListFormat.ListDisc, QTextListFormat.ListCircle, QTextListFormat.ListSquare)
            lvl = max(1, fmt.indent())
            base = "List Bullet" if bullet else "List Number"
            return base if lvl == 1 else f"{base} {min(lvl, 3)}"
        return S.STYLES.get(key, S.STYLES["normal"]).get("docx", "Normal")

    def _block(self, block, container):
        bf = block.blockFormat()
        key = bf.property(S.STYLE_PROP) or ("h%d" % bf.headingLevel() if bf.headingLevel() else "normal")
        if key not in S.STYLES:
            key = "normal"
        p = container.add_paragraph()
        try:
            p.style = self.d.styles[self._style_name(key, block)]
        except KeyError:
            pass
        toc = bf.property(S.TOC_PROP)
        if toc:
            p.style = self._toc_style(int(toc))
        pf = p.paragraph_format
        for tab in bf.tabPositions():
            kind = {1: WD_TAB_ALIGNMENT.RIGHT, 2: WD_TAB_ALIGNMENT.CENTER}.get(int(tab.type.value), WD_TAB_ALIGNMENT.LEFT)
            pf.tab_stops.add_tab_stop(Pt(tab.position / PX_PER_PT), kind,
                                      WD_TAB_LEADER.DOTS if toc and kind == WD_TAB_ALIGNMENT.RIGHT else WD_TAB_LEADER.SPACES)
        al = S.align_name(bf.alignment())
        if al != "left":
            p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT,
                           "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}[al]
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if block.textList() is None:
            if bf.leftMargin():
                pf.left_indent = Pt(bf.leftMargin() / PX_PER_PT)
            if bf.textIndent():
                pf.first_line_indent = Pt(bf.textIndent() / PX_PER_PT)
        pf.space_before = Pt(round(bf.topMargin() / PX_PER_PT, 1))
        pf.space_after = Pt(round(bf.bottomMargin() / PX_PER_PT, 1))
        if bf.lineHeightType() == S.LH_PROPORTIONAL and bf.lineHeight() > 0:
            pf.line_spacing = bf.lineHeight() / 100
        elif bf.lineHeightType() == S.LH_MINIMUM and bf.lineHeight() > 0:
            pf.line_spacing = Pt(bf.lineHeight() / PX_PER_PT)
        if bf.pageBreakPolicy() & QTextFormat.PageBreak_AlwaysBefore:
            pf.page_break_before = True
        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                self._fragment(frag, p)
            it += 1
        if bf.pageBreakPolicy() & QTextFormat.PageBreak_AlwaysAfter:
            p.add_run().add_break(WD_BREAK.PAGE)

    def _toc_style(self, lvl):
        name = f"toc {lvl}"
        try:
            return self.d.styles[name]
        except KeyError:
            st = self.d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            st.base_style = self.d.styles["Normal"]
            st.paragraph_format.left_indent = Pt(11 * (lvl - 1))
            st.paragraph_format.space_after = Pt(5)
            return st

    def _fragment(self, frag, p):
        cf = frag.charFormat()
        text = frag.text()
        if cf.isImageFormat():
            imf = cf.toImageFormat()
            img = self.q.resource(QTextDocument.ImageResource, QUrl(imf.name()))
            if isinstance(img, QImage) and not img.isNull():
                buf = QBuffer()
                buf.open(QIODevice.WriteOnly)
                img.save(buf, "PNG")
                w = imf.width() or img.width()
                h = imf.height() or (img.height() * w / img.width())
                for _ in text:          # un carácter por imagen
                    p.add_run().add_picture(io.BytesIO(bytes(buf.data())), width=Emu(int(w * EMU_PER_PX)),
                                            height=Emu(int(h * EMU_PER_PX)))
            return
        text = text.replace(" ", "\n").replace(" ", "\n").replace("￼", "")
        if not text:
            return
        if cf.isAnchor() and cf.anchorHref():
            self._hyperlink(p, cf.anchorHref(), text, cf)
            return
        run = p.add_run(text)
        self._apply(run, cf)

    def _apply(self, run, cf, link=False):
        f = run.font
        fams = cf.fontFamilies()
        fam = fams[0] if fams else None    # (cf.fontFamily() revienta en PySide6 6.12 si no hay familia)
        if fam:
            f.name = fam
            rf = run.element.get_or_add_rPr().get_or_add_rFonts()
            rf.set(qn("w:hAnsi"), fam)
            rf.set(qn("w:cs"), fam)
        if cf.fontPointSize() > 0:
            f.size = Pt(cf.fontPointSize())
        if cf.fontWeight() >= QFont.DemiBold:
            f.bold = True
        if cf.fontItalic():
            f.italic = True
        if cf.fontUnderline() and not link:
            f.underline = True
        if cf.fontStrikeOut():
            f.strike = True
        va = cf.verticalAlignment()
        if va == QTextCharFormat.AlignSuperScript:
            f.superscript = True
        elif va == QTextCharFormat.AlignSubScript:
            f.subscript = True
        fg = cf.foreground()
        if fg.style() != Qt.NoBrush and not link:
            c = fg.color()
            f.color.rgb = RGBColor(c.red(), c.green(), c.blue())
        bg = cf.background()
        if bg.style() != Qt.NoBrush and bg.color().alpha() > 0:
            hexc = bg.color().name().lower()
            rpr = run.element.get_or_add_rPr()
            if hexc in HIGHLIGHT_BY_HEX:
                h = OxmlElement("w:highlight")
                h.set(qn("w:val"), HIGHLIGHT_BY_HEX[hexc])
                rpr.append(h)
            else:
                shd = OxmlElement("w:shd")
                shd.set(qn("w:val"), "clear")
                shd.set(qn("w:color"), "auto")
                shd.set(qn("w:fill"), hexc[1:].upper())
                rpr.append(shd)

    def _hyperlink(self, p, url, text, cf):
        hl = OxmlElement("w:hyperlink")
        if url.startswith("#"):
            hl.set(qn("w:anchor"), url[1:])
        else:
            hl.set(qn("r:id"), p.part.relate_to(url, RT.HYPERLINK, is_external=True))
        run = p.add_run(text)
        self._apply(run, cf, link=True)
        try:
            run.style = self.d.styles["Hyperlink"]
        except KeyError:
            run.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
            run.font.underline = True
        p._p.remove(run._r)
        hl.append(run._r)
        p._p.append(hl)

    def _table(self, qt, container):
        rows, cols = qt.rows(), qt.columns()
        t = container.add_table(rows=rows, cols=cols)
        if qt.format().border() > 0:
            try:
                t.style = self.d.styles["Table Grid"]
            except KeyError:
                pass
        done = set()
        for r in range(rows):
            for c in range(cols):
                cell = qt.cellAt(r, c)
                if (cell.row(), cell.column()) in done:
                    continue
                done.add((cell.row(), cell.column()))
                dc = t.cell(cell.row(), cell.column())
                if cell.rowSpan() > 1 or cell.columnSpan() > 1:
                    dc = dc.merge(t.cell(cell.row() + cell.rowSpan() - 1, cell.column() + cell.columnSpan() - 1))
                bg = cell.format().background()
                if bg.style() != Qt.NoBrush and bg.color().alpha() > 0:
                    tcpr = dc._tc.get_or_add_tcPr()
                    shd = OxmlElement("w:shd")
                    shd.set(qn("w:val"), "clear")
                    shd.set(qn("w:color"), "auto")
                    shd.set(qn("w:fill"), bg.color().name()[1:].upper())
                    tcpr.append(shd)
                # contenido: los bloques de la celda
                first_p = dc.paragraphs[0]
                first_p._p.getparent().remove(first_p._p)
                it = cell.begin()
                while not it.atEnd():
                    b = it.currentBlock()
                    if b.isValid():
                        self._block(b, dc)
                    it += 1
                if not dc.paragraphs:
                    dc.add_paragraph()


def write_docx(doc, page):
    """QTextDocument + Page → bytes del .docx."""
    return _Writer(doc, page).write()


def frame_margins(doc, page):
    """Aplica los márgenes de la página al marco raíz del documento (en píxeles a 96 ppp)."""
    mm = 96 / 25.4
    t, r, b, l = page["margins"]
    was = doc.isModified()
    fresh = doc.availableUndoSteps() == 0     # documento recién abierto: que no quede un paso de deshacer
    if fresh:
        doc.setUndoRedoEnabled(False)
    ff = doc.rootFrame().frameFormat()
    ff.setTopMargin(t * mm)
    ff.setRightMargin(r * mm)
    ff.setBottomMargin(b * mm)
    ff.setLeftMargin(l * mm)
    doc.rootFrame().setFrameFormat(ff)
    if fresh:
        doc.setUndoRedoEnabled(True)
    doc.setModified(was)

