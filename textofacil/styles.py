"""Estilos de párrafo de TextoFácil (equivalen a los estilos integrados de Word)."""
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont, QTextBlockFormat, QTextCharFormat, QTextFormat

STYLE_PROP = QTextFormat.UserProperty + 1      # clave del estilo guardada en el formato del bloque
TOC_PROP = QTextFormat.UserProperty + 2        # nivel (1-3) de una línea del índice
PX_PER_PT = 96 / 72
LH_PROPORTIONAL = QTextBlockFormat.LineHeightTypes.ProportionalHeight.value
LH_MINIMUM = QTextBlockFormat.LineHeightTypes.MinimumHeight.value
LH_SINGLE = QTextBlockFormat.LineHeightTypes.SingleHeight.value

DEFAULT_FONT = "Calibri"
DEFAULT_SIZE = 11

ALIGN = {"left": Qt.AlignLeft | Qt.AlignAbsolute, "center": Qt.AlignHCenter, "right": Qt.AlignRight | Qt.AlignAbsolute,
         "justify": Qt.AlignJustify}

def align_name(al):
    """Nombre de la alineación de un QTextBlockFormat (left, center, right o justify)."""
    v = int(al.value) if hasattr(al, "value") else int(al)
    if v & int(Qt.AlignHCenter.value):
        return "center"
    if v & int(Qt.AlignJustify.value):
        return "justify"
    if v & int(Qt.AlignRight.value):
        return "right"
    return "left"


# clave: nombre visible, estilo de Word, tamaño, negrita, cursiva, color, nivel de título, espacio antes/después (pt)
STYLES = {
    "normal": dict(name="Normal", docx="Normal", size=None, before=0, after=8),
    "title": dict(name="Título", docx="Title", size=28, color="#1f2937", before=0, after=8, font="major"),
    "subtitle": dict(name="Subtítulo", docx="Subtitle", size=15, color="#5a6270", before=0, after=8),
    "h1": dict(name="Título 1", docx="Heading 1", size=16, bold=True, color="#2f5496", heading=1, before=12, after=4),
    "h2": dict(name="Título 2", docx="Heading 2", size=13, bold=True, color="#2f5496", heading=2, before=10, after=4),
    "h3": dict(name="Título 3", docx="Heading 3", size=12, bold=True, color="#1f3763", heading=3, before=8, after=4),
    "quote": dict(name="Cita", docx="Quote", italic=True, color="#5a6270", before=8, after=8, indent=36),
    "code": dict(name="Código", docx="Normal", font="Consolas", size=10, before=0, after=0, bg="#f2f3f5"),
}

_DOCX_TO_KEY = {"title": "title", "subtitle": "subtitle", "quote": "quote", "intense quote": "quote"}


def key_for_docx_style(name):
    n = (name or "").strip().lower()
    if n.startswith("heading "):
        try:
            lvl = int(n.split()[1])
            return "h%d" % min(lvl, 3)
        except (IndexError, ValueError):
            return "normal"
    return _DOCX_TO_KEY.get(n, "normal")


def setup_document(doc):
    """Valores por defecto de un documento nuevo."""
    doc.setDocumentMargin(0)
    doc.setIndentWidth(36 * PX_PER_PT / 1.6)
    doc.setUseDesignMetrics(True)


def default_block_format():
    bf = QTextBlockFormat()
    bf.setBottomMargin(8 * PX_PER_PT)
    bf.setLineHeight(115, LH_PROPORTIONAL)
    bf.setProperty(STYLE_PROP, "normal")
    return bf


def apply_style(cursor, key, base_font):
    """Aplica el estilo `key` a los párrafos de la selección (formato del párrafo y de todo su texto)."""
    st = STYLES[key]
    cursor.beginEditBlock()
    start, end = cursor.selectionStart(), cursor.selectionEnd()
    c = cursor.__class__(cursor.document())
    c.setPosition(start)
    c.movePosition(c.MoveOperation.StartOfBlock)
    while True:
        bf = c.blockFormat()
        bf.setProperty(STYLE_PROP, key)
        bf.setHeadingLevel(st.get("heading", 0))
        bf.setTopMargin(st.get("before", 0) * PX_PER_PT)
        bf.setBottomMargin(st.get("after", 8) * PX_PER_PT)
        bf.setLeftMargin(st.get("indent", 0) * PX_PER_PT)
        bg = st.get("bg")
        if bg:
            bf.setBackground(QColor(bg))
        else:
            bf.clearBackground()
        c.setBlockFormat(bf)
        # formato del texto del párrafo
        c.movePosition(c.MoveOperation.StartOfBlock)
        c.movePosition(c.MoveOperation.EndOfBlock, c.MoveMode.KeepAnchor)
        cf = char_format_for(key, base_font)
        c.setCharFormat(cf)
        c.clearSelection()
        if c.block().position() + c.block().length() > end or not c.movePosition(c.MoveOperation.NextBlock):
            break
    # que lo que se escriba a continuación también lleve el estilo
    cursor.setBlockCharFormat(char_format_for(key, base_font))
    cursor.endEditBlock()


def char_format_for(key, base_font):
    st = STYLES[key]
    cf = QTextCharFormat()
    fam = st.get("font")
    if fam == "major" or fam is None:
        fam = base_font.family()
    cf.setFontFamilies([fam])
    cf.setFontPointSize(st.get("size") or (base_font.pointSizeF() if base_font.pointSizeF() > 0 else DEFAULT_SIZE))
    cf.setFontWeight(QFont.Bold if st.get("bold") else QFont.Normal)
    cf.setFontItalic(bool(st.get("italic")))
    if st.get("color"):
        cf.setForeground(QColor(st["color"]))
    else:
        cf.clearForeground()
    cf.clearBackground()
    return cf
