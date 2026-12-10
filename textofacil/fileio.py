"""Abrir y guardar documentos (DOCX, ODT, TXT, Markdown, HTML), exportar a PDF e imprimir."""
import base64
import os
import re

from PySide6.QtCore import QBuffer, QIODevice, QMarginsF, QRectF, QSizeF, Qt, QUrl
from PySide6.QtGui import (QAbstractTextDocumentLayout, QFont, QPageLayout, QPageSize, QPainter, QPdfWriter,
                           QTextCursor, QTextDocument, QTextDocumentWriter)

from . import docxio
from . import styles as S
from .docxio import Page

MM = 96 / 25.4

OPEN_FILTER = ("Documentos (*.docx *.txt *.md *.html *.htm);;Word (*.docx);;Texto (*.txt);;Markdown (*.md);;"
               "Página web (*.html *.htm);;Todos los archivos (*.*)")
SAVE_FILTERS = ["Documento de Word (*.docx)", "OpenDocument (*.odt)", "Texto sin formato (*.txt)",
                "Markdown (*.md)", "Página web (*.html)"]


class OpenError(Exception):
    pass


def new_document(font_family=S.DEFAULT_FONT, size=S.DEFAULT_SIZE):
    doc = QTextDocument()
    doc.setDefaultFont(QFont(font_family, size))
    S.setup_document(doc)
    c = QTextCursor(doc)
    c.setBlockFormat(S.default_block_format())
    c.setBlockCharFormat(S.char_format_for("normal", doc.defaultFont()))
    doc.setModified(False)
    doc.clearUndoRedoStacks()
    return doc


def open_file(path):
    """→ (QTextDocument, Page, avisos)."""
    ext = os.path.splitext(path)[1].lower()
    with open(path, "rb") as f:
        data = f.read()
    if ext == ".doc" or data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise OpenError("Es un documento del Word antiguo (.doc). Ábrelo en Word y guárdalo como .docx, "
                        "o usa «Guardar como» en LibreOffice.")
    if ext == ".odt":
        raise OpenError("TextoFácil todavía no abre documentos .odt. Guárdalo como .docx en LibreOffice.")
    if ext == ".docx" or data[:2] == b"PK":
        try:
            doc, page, warnings = docxio.read_docx(data)
        except Exception as e:
            raise OpenError(f"El documento de Word está dañado o no se reconoce ({e}).")
    else:
        text = _decode(data)
        doc = new_document()
        if ext == ".md":
            doc.setMarkdown(text)
        elif ext in (".html", ".htm"):
            doc.setHtml(text)
        else:
            doc.setPlainText(text)
            c = QTextCursor(doc)
            c.select(QTextCursor.Document)
            c.setBlockFormat(S.default_block_format())
            c.setCharFormat(S.char_format_for("normal", doc.defaultFont()))
        page, warnings = Page(), []
    doc.setModified(False)
    doc.clearUndoRedoStacks()
    return doc, page, warnings


def _decode(data):
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            pass
    return data.decode("latin-1")


def save_file(doc, page, path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        data = docxio.write_docx(doc, page)
    elif ext == ".txt":
        data = doc.toPlainText().replace(" ", "\n").replace("￼", "").replace("\n", "\r\n").encode("utf-8")
    elif ext == ".md":
        data = doc.toMarkdown().encode("utf-8")
    elif ext in (".html", ".htm"):
        data = html_with_images(doc).encode("utf-8")
    elif ext == ".odt":
        tmp = path + ".guardando"
        w = QTextDocumentWriter(tmp, b"odf")
        if not w.write(doc):
            raise OSError("No se pudo escribir el documento OpenDocument.")
        os.replace(tmp, path)
        return
    else:
        raise ValueError(f"Formato no admitido: {ext}")
    tmp = path + ".guardando"
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, path)


def html_with_images(doc):
    html = doc.toHtml()

    def repl(m):
        name = m.group(1)
        img = doc.resource(QTextDocument.ImageResource, QUrl(name))
        if img is None or not hasattr(img, "save"):
            return m.group(0)
        buf = QBuffer()
        buf.open(QIODevice.WriteOnly)
        img.save(buf, "PNG")
        return 'src="data:image/png;base64,' + base64.b64encode(bytes(buf.data())).decode() + '"'
    return re.sub(r'src="(img://[^"]+)"', repl, html)


# ================================================================ páginas: PDF e impresión
def print_copy(doc, page):
    """Copia del documento para imprimir (sin el subrayado del corrector) con su paginación."""
    c = doc.clone()
    # las imágenes se copian a mano (clone no garantiza los recursos)
    b = doc.begin()
    while b.isValid():
        it = b.begin()
        while not it.atEnd():
            f = it.fragment()
            if f.isValid() and f.charFormat().isImageFormat():
                name = f.charFormat().toImageFormat().name()
                res = doc.resource(QTextDocument.ImageResource, QUrl(name))
                if res is not None:
                    c.addResource(QTextDocument.ImageResource, QUrl(name), res)
            it += 1
        b = b.next()
    docxio.frame_margins(c, page)
    c.setPageSize(QSizeF(page["w"] * MM, page["h"] * MM))
    return c


def render_pages(doc, page, device, page_numbers=None, pages=None, new_page=None):
    """Dibuja las páginas en un QPdfWriter o QPrinter. `pages`: lista de índices (desde 0) o None = todas."""
    c = print_copy(doc, page)
    pw, ph = page["w"] * MM, page["h"] * MM
    n = c.pageCount()
    want = [i for i in range(n) if pages is None or i in pages]
    numbers = page.get("page_numbers") if page_numbers is None else page_numbers
    p = QPainter(device)
    if not p.isActive():
        raise OSError("No se pudo empezar a dibujar las páginas.")
    rect = device.pageLayout().fullRectPixels(device.resolution()) if hasattr(device, "pageLayout") else None
    scale = (rect.width() / pw) if rect is not None and rect.width() > 0 else device.logicalDpiX() / 96
    layout = c.documentLayout()
    for k, i in enumerate(want):
        if k:
            (new_page or device.newPage)()
        p.save()
        p.scale(scale, scale)
        p.translate(0, -i * ph)
        clip = QRectF(0, i * ph, pw, ph)
        p.setClipRect(clip)
        ctx = QAbstractTextDocumentLayout.PaintContext()
        ctx.clip = clip
        layout.draw(p, ctx)
        p.restore()
        if numbers:
            p.save()
            p.scale(scale, scale)
            f = QFont(c.defaultFont().family())
            f.setPointSizeF(10)
            p.setFont(f)
            p.setPen(Qt.black)
            bottom = page["margins"][2] * MM
            p.drawText(QRectF(0, ph - bottom / 2 - 10, pw, 20), Qt.AlignCenter, str(i + 1))
            p.restore()
    p.end()
    return len(want)


def page_layout(page):
    size = QPageSize(QSizeF(page["w"], page["h"]), QPageSize.Millimeter, "", QPageSize.ExactMatch)
    orient = QPageLayout.Landscape if page["w"] > page["h"] else QPageLayout.Portrait
    if orient == QPageLayout.Landscape:
        size = QPageSize(QSizeF(page["h"], page["w"]), QPageSize.Millimeter, "", QPageSize.ExactMatch)
    return QPageLayout(size, orient, QMarginsF(0, 0, 0, 0), QPageLayout.Millimeter)


def export_pdf(doc, page, path, title=""):
    w = QPdfWriter(path)
    w.setResolution(300)
    w.setPageLayout(page_layout(page))
    w.setTitle(title)
    w.setCreator("TextoFácil")
    return render_pages(doc, page, w)
