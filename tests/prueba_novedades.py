"""Prueba de lo nuevo de la 1.1: encabezado y pie, índice, navegación, autocorrección, copiar formato, ordenar,
sombreado de celdas, propiedades, plantillas y voz. Sin pantalla.

Uso:  set PYTHONIOENCODING=utf-8 & .venv\\Scripts\\python tests\\prueba_novedades.py <carpeta_temporal>
Termina con «TODO OK» si todo va bien.
"""
import io
import os
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
os.environ.setdefault("TEXTOFACIL_SIN_CORRECTOR", "1")

OUT = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "tests", "_salida"))
os.makedirs(OUT, exist_ok=True)
os.environ["TEXTOFACIL_INI"] = os.path.join(OUT, "ajustes_nov.ini")
os.environ["LOCALAPPDATA"] = OUT

from docx import Document  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtGui import QColor, QFont, QTextCharFormat, QTextCursor, QTextFormat, QTextListFormat  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

app = QApplication(sys.argv)
from textofacil import dialogs, fileio, headfoot, speech, templates, theme  # noqa: E402
from textofacil import main_window as MW  # noqa: E402
from textofacil import styles as S  # noqa: E402
from textofacil.docxio import Page, read_docx, write_docx  # noqa: E402

theme.install_spanish(app)
theme.apply(app, "light")
fails = []


def _blocks(doc):
    b = doc.begin()
    while b.isValid():
        yield b
        b = b.next()


def check(name, ok, extra=""):
    print(("  ok  " if ok else "FALLO ") + name + (f"  ({extra})" if extra else ""))
    if not ok:
        fails.append(name)


def patch(cls, setup=None):
    """El diálogo se acepta solo (y `setup` rellena sus campos antes)."""
    def fake_exec(self):
        if setup:
            setup(self)
        return cls.Accepted
    cls.exec = fake_exec


w = MW.MainWindow()
w.resize(1200, 900)
w.show()

# ------------------------------------------------------------------ encabezado y pie
print("Encabezado y pie")
doc = fileio.new_document()
QTextCursor(doc).insertText("Hola")
pg = Page(header=["Agencia de prueba", "", "{fecha}"], footer=["Confidencial", "", "Página {p} de {n}"])
d2, p2, warn = read_docx(write_docx(doc, pg))
check("encabezado guardado y leído", p2["header"] == ["Agencia de prueba", "", "{fecha}"], p2["header"])
check("pie guardado y leído", p2["footer"] == ["Confidencial", "", "Página {p} de {n}"], p2["footer"])
check("sin avisos al abrir", not warn, warn)
pg = Page(header=["Línea 1\nLínea 2", "", ""], page_numbers=True)
d2, p2, _ = read_docx(write_docx(doc, pg))
check("encabezado de dos líneas", p2["header"][0] == "Línea 1\nLínea 2", repr(p2["header"][0]))
check("número de página sigue siendo la casilla", p2["page_numbers"] and p2["footer"] == ["", "", ""], p2["footer"])

# encabezado al estilo de Word: campo complejo PAGE y tabulaciones
wd = Document()
wd.add_paragraph("Cuerpo")
sec = wd.sections[0]
hp = sec.header.paragraphs[0]
hp.add_run("Informe anual")
hp.add_run().add_tab()
hp.add_run().add_tab()
hp.add_run("Pág. ")
for typ, txt in (("begin", None), ("instr", " PAGE \\* MERGEFORMAT "), ("separate", None), ("res", "7"), ("end", None)):
    r = hp.add_run()
    if typ == "instr":
        it = OxmlElement("w:instrText")
        it.text = txt
        r._r.append(it)
    elif typ == "res":
        r.text = txt
    else:
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), typ)
        r._r.append(fc)
buf = io.BytesIO()
wd.save(buf)
_, p3, warn3 = read_docx(buf.getvalue())
check("encabezado de Word con campo PAGE", p3["header"] == ["Informe anual", "", "Pág. {p}"], p3["header"])
check("sin aviso de encabezado", not warn3, warn3)
check("campos expandidos", headfoot.expand("Página {p} de {n}", 3, 9) == "Página 3 de 9")

# en el editor y en el PDF
v = w.new_doc()
ed = v.ed
patch(dialogs.HeaderFooterDialog, lambda d: (d.edits[("header", 0)].setText("Mi empresa"),
                                              d.edits[("footer", 2)].setText("Página {p} de {n}")))
w.header_footer()
check("diálogo de encabezado aplicado", v.page["header"][0] == "Mi empresa" and v.page["footer"][2] == "Página {p} de {n}")
check("documento marcado como cambiado", v.doc.isModified())
ed.repaint()
pdf = os.path.join(OUT, "encabezado.pdf")
n = fileio.export_pdf(v.doc, v.page, pdf, "prueba")
check("PDF con encabezado", n == 1 and os.path.getsize(pdf) > 1000)

# ------------------------------------------------------------------ propiedades
print("Propiedades")
patch(dialogs.PropertiesDialog, lambda d: (d.edits["title"].setText("Informe de prueba"),
                                            d.edits["author"].setText("Departamento")))
w.doc_properties()
check("propiedades en la página", v.page["props"] == {"title": "Informe de prueba", "author": "Departamento"},
      v.page["props"])
data = write_docx(v.doc, v.page)
core = zipfile.ZipFile(io.BytesIO(data)).read("docProps/core.xml").decode("utf-8")
check("título en el docx", "Informe de prueba" in core)
check("sin rastro de python-docx", "python-docx" not in core)
_, p4, _ = read_docx(data)
check("propiedades leídas", p4["props"].get("title") == "Informe de prueba" and p4["props"].get("author") == "Departamento",
      p4["props"])

# ------------------------------------------------------------------ índice y navegación
print("Índice y navegación")
v = w.new_doc()
ed = v.ed
c = ed.textCursor()
for k, (style, text) in enumerate((("normal", "Portada"), ("h1", "Introducción"), ("normal", "Texto"),
                                   ("h2", "Detalle"), ("h1", "Conclusiones"))):
    if k:
        c.insertBlock(S.default_block_format())
    S.apply_style(c, style, v.doc.defaultFont())
    c.insertText(text)
    if text == "Conclusiones":
        bf = c.blockFormat()
        from PySide6.QtGui import QTextFormat
        bf.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
        c.setBlockFormat(bf)
ed.setTextCursor(c)
c.movePosition(QTextCursor.Start)
c.movePosition(QTextCursor.EndOfBlock)
ed.setTextCursor(c)
w.insert_toc()
QApplication.processEvents()
toc = [b for b in (v.doc.findBlockByNumber(i) for i in range(v.doc.blockCount())) if b.blockFormat().property(S.TOC_PROP)]
check("índice con tres entradas", len(toc) == 3, [b.text() for b in toc])
texts = [b.text() for b in toc]
check("páginas en el índice", texts and texts[0].endswith("\t1") and texts[-1].endswith("\t2"), texts)
check("niveles del índice", [b.blockFormat().property(S.TOC_PROP) for b in toc] == [1, 2, 1])
check("un solo paso de deshacer", (v.doc.undo(), len([b for b in (v.doc.findBlockByNumber(i) for i in range(v.doc.blockCount()))
                                                    if b.blockFormat().property(S.TOC_PROP)]))[1] == 0)
v.doc.redo()
data = write_docx(v.doc, v.page)
xml = zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml").decode("utf-8")
check("índice con estilo «toc» en Word", 'w:pstyle w:val="toc1"' in xml.lower())
check("puntos hasta el número", 'w:leader="dot"' in xml)
d5, p5, _ = read_docx(data)
toc5 = [b for b in (d5.findBlockByNumber(i) for i in range(d5.blockCount())) if b.blockFormat().property(S.TOC_PROP)]
check("índice reconocido al abrir", len(toc5) == 3, len(toc5))
check("tabulación leída", toc5 and toc5[0].blockFormat().tabPositions() != [])
# añadir un título y actualizar
c = ed.textCursor()
c.movePosition(QTextCursor.End)
c.insertBlock(S.default_block_format())
S.apply_style(c, "h2", v.doc.defaultFont())
c.insertText("Anexo")
w.update_toc()
toc = [b for b in (v.doc.findBlockByNumber(i) for i in range(v.doc.blockCount())) if b.blockFormat().property(S.TOC_PROP)]
check("índice actualizado", len(toc) == 4 and toc[-1].text().startswith("Anexo"), [b.text() for b in toc])
w.nav_dock.show()
w.refresh_nav()
items = []
it_ = w.nav_tree.invisibleRootItem()


def walk(item):
    for i in range(item.childCount()):
        items.append(item.child(i).text(0))
        walk(item.child(i))


walk(it_)
check("panel de navegación", items == ["Introducción", "Detalle", "Conclusiones", "Anexo"], items)
top = w.nav_tree.topLevelItem(1)
w._nav_go(top)
check("ir a un título", ed.textCursor().block().text() == "Conclusiones", ed.textCursor().block().text())
w.nav_dock.hide()

# ------------------------------------------------------------------ autocorrección
print("Autocorrección")
v = w.new_doc()
ed = v.ed
ed.setFocus()
QTest.keyClicks(ed, "hola mundo. esto va (c) -> HOla y etc. bien... ")
txt = v.doc.toPlainText()
check("autocorrección", txt == "Hola mundo. Esto va © → Hola y etc. bien… ", repr(txt))
v.doc.setModified(False)
w.toggle_autocorrect(False)
ed2 = w.new_doc().ed
QTest.keyClicks(ed2, "hola. adios ")  # (keyClicks se cae con letras con tilde)
check("autocorrección apagada", ed2.document().toPlainText() == "hola. adios ", ed2.document().toPlainText())
w.toggle_autocorrect(True)
ed2.document().setModified(False)

# ------------------------------------------------------------------ copiar formato
print("Copiar formato")
v = w.new_doc()
ed = v.ed
c = ed.textCursor()
c.insertText("primera segunda")
c.setPosition(0)
c.setPosition(7, QTextCursor.KeepAnchor)
f = QTextCharFormat()
f.setFontWeight(QFont.Bold)
f.setForeground(QColor("#c00000"))
c.mergeCharFormat(f)
c.setPosition(2)
ed.setTextCursor(c)
w.a_painter.setChecked(True)
w.toggle_painter(True)
c.setPosition(8)
c.setPosition(15, QTextCursor.KeepAnchor)
ed.setTextCursor(c)
ed.apply_painter()
c.setPosition(10)
cf = c.charFormat()
check("formato copiado", cf.fontWeight() >= QFont.DemiBold and cf.foreground().color().name() == "#c00000")
check("botón soltado", not w.a_painter.isChecked() and ed.paint_fmt is None)

# ------------------------------------------------------------------ ordenar párrafos
print("Ordenar")
v = w.new_doc()
ed = v.ed
c = ed.textCursor()
c.insertText("pera\nÁrbol\nzanahoria\nmanzana")
c.select(QTextCursor.Document)
ed.setTextCursor(c)
w.sort_paragraphs(False)
check("ordenar de la A a la Z", v.doc.toPlainText().split("\n") == ["Árbol", "manzana", "pera", "zanahoria"],
      v.doc.toPlainText().split("\n"))
c.select(QTextCursor.Document)
ed.setTextCursor(c)
w.sort_paragraphs(True)
check("ordenar de la Z a la A", v.doc.toPlainText().split("\n")[0] == "zanahoria")

# ------------------------------------------------------------------ tablas
print("Tablas")
v = w.new_doc()
ed = v.ed
patch(dialogs.TableDialog)
w.insert_table()
t = ed.textCursor().currentTable()
from PySide6.QtWidgets import QColorDialog  # noqa: E402
QColorDialog.getColor = staticmethod(lambda *a, **k: QColor("#ffe699"))
ed.table_op("shade")
check("color de fondo de celda", t.cellAt(0, 0).format().background().color().name() == "#ffe699")
ed.table_op("borders")
check("bordes ocultos", t.format().border() == 0)
data = write_docx(v.doc, v.page)
d6, _, _ = read_docx(data)
root = d6.rootFrame()
tables = [f for f in root.childFrames() if hasattr(f, "cellAt")]
check("sombreado guardado y leído", tables and tables[0].cellAt(0, 0).format().background().color().name() == "#ffe699")
check("tabla sin bordes guardada y leída", tables and tables[0].format().border() == 0)

# ------------------------------------------------------------------ plantillas
print("Plantillas")
for key, name, _d in templates.TEMPLATES:
    doc, page = templates.build(key)
    ok = doc.blockCount() > 5 and not doc.isModified()
    try:
        d7, p7, w7 = read_docx(write_docx(doc, page))
        ok = ok and d7.toPlainText()[:10] == doc.toPlainText()[:10]
    except Exception as e:
        ok = False
        name += f" ({e})"
    check(f"plantilla {name}", ok)
patch(dialogs.TemplateDialog, lambda d: d.list.setCurrentRow(2))
v = w.new_from_template()
check("nueva desde plantilla", v is not None and v.name == "Informe" and v.page["footer"][2] == "Página {p} de {n}")

# ------------------------------------------------------------------ OpenDocument (.odt)
print("OpenDocument")
from textofacil import odtio  # noqa: E402
for key, name, _d in templates.TEMPLATES:
    doc, page = templates.build(key)
    d8, p8, w8 = odtio.read_odt(odtio.write_odt(doc, page))
    same = [(b.text(), b.blockFormat().headingLevel()) for b in _blocks(doc)] == \
           [(b.text(), b.blockFormat().headingLevel()) for b in _blocks(d8)]
    check(f"plantilla {name} en .odt", same and p8["margins"] == page["margins"] and p8["header"] == page["header"]
          and p8["footer"] == page["footer"] and not w8)
pg = Page(header=["Izquierda", "", "{fecha}"], footer=["", "Página {p} de {n}", ""], props={"title": "Uno & dos"})
_d, p8, _w = odtio.read_odt(odtio.write_odt(fileio.new_document(), pg))
check("encabezado, pie y propiedades en .odt", p8["header"] == pg["header"] and p8["footer"] == pg["footer"]
      and p8["props"].get("title") == "Uno & dos", (p8["header"], p8["footer"], p8["props"]))
# un .odt como los de LibreOffice: listas anidadas, títulos con text:h y estilos con nombre
LO = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content %s office:version="1.3"><office:automatic-styles>
<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#ff0000"/></style:style>
<style:style style:name="P1" style:family="paragraph" style:parent-style-name="Text_20_body">
<style:paragraph-properties fo:text-align="center" fo:break-before="page"/></style:style>
<text:list-style style:name="L1"><text:list-level-style-number text:level="1" style:num-format="1"/>
<text:list-level-style-bullet text:level="2" text:bullet-char="-"/></text:list-style>
</office:automatic-styles><office:body><office:text>
<text:h text:style-name="Heading_20_1" text:outline-level="1">Capítulo</text:h>
<text:p text:style-name="Text_20_body">Hola <text:span text:style-name="T1">rojo</text:span>   y<text:s text:c="2"/>fin</text:p>
<text:list text:style-name="L1"><text:list-item><text:p>uno</text:p>
<text:list><text:list-item><text:p>uno.a</text:p></text:list-item></text:list></text:list-item>
<text:list-item><text:p>dos</text:p></text:list-item></text:list>
<text:soft-page-break/><text:p text:style-name="P1">Centrado en otra página</text:p>
<table:table><table:table-column table:number-columns-repeated="2"/><table:table-row>
<table:table-cell table:number-columns-spanned="2"><text:p>Junta</text:p></table:table-cell><table:covered-table-cell/>
</table:table-row><table:table-row><table:table-cell><text:p>a</text:p></table:table-cell>
<table:table-cell><text:p>b</text:p></table:table-cell></table:table-row></table:table>
<text:p>Nota<text:note><text:note-body><text:p>al pie</text:p></text:note-body></text:note></text:p>
</office:text></office:body></office:document-content>""" % odtio.NS_DECL
buf = io.BytesIO()
with zipfile.ZipFile(buf, "w") as z:
    z.writestr("mimetype", odtio.MIME)
    z.writestr("content.xml", LO)
d9, p9, w9 = odtio.read_odt(buf.getvalue())
bl = {b.text(): b for b in _blocks(d9)}
check("título de LibreOffice", bl.get("Capítulo") is not None and bl["Capítulo"].blockFormat().headingLevel() == 1)
check("espacios de LibreOffice", "Hola rojo y  fin" in bl, list(bl))
lst = [(b.text(), b.textList().format().indent(), b.textList().format().style()) for b in _blocks(d9) if b.textList()]
check("listas anidadas de LibreOffice", lst == [("uno", 1, QTextListFormat.ListDecimal),
                                                ("uno.a", 2, QTextListFormat.ListCircle),
                                                ("dos", 1, QTextListFormat.ListDecimal)], lst)
b = bl.get("Centrado en otra página")
check("salto de página y centrado", b is not None and bool(b.blockFormat().pageBreakPolicy()
                                                             & QTextFormat.PageBreak_AlwaysBefore)
      and S.align_name(b.blockFormat().alignment()) == "center")
t9 = [f for f in d9.rootFrame().childFrames() if hasattr(f, "cellAt")]
check("tabla con celda combinada", t9 and t9[0].cellAt(0, 1).column() == 0 and t9[0].cellAt(1, 1).column() == 1)
check("aviso de notas al pie", "notas al pie" in w9, w9)
path = os.path.join(OUT, "doc.odt")
fileio.save_file(d9, p9, path)
with zipfile.ZipFile(path) as z:
    check("mimetype el primero y sin comprimir", z.namelist()[0] == "mimetype"
          and z.infolist()[0].compress_type == zipfile.ZIP_STORED)
    check("títulos como text:h", b"<text:h " in z.read("content.xml"))
check("abrir .odt desde la ventana", w.open_path(path) is not None)

# ------------------------------------------------------------------ voz
print("Voz")
check("voz de Windows", speech.get() is not None, speech.error() or speech.voice_name())

for v in w.views():
    v.doc.setModified(False)
w.close()
print()
print("TODO OK" if not fails else f"FALLOS: {len(fails)}: " + ", ".join(fails))
sys.exit(1 if fails else 0)
