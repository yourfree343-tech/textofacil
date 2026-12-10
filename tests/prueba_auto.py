"""Prueba automática de TextoFácil, sin pantalla.

Uso:  set PYTHONIOENCODING=utf-8 & .venv\\Scripts\\python tests\\prueba_auto.py <carpeta_temporal>
Termina con «TODO OK» si todo va bien.
"""
import os
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

OUT = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "tests", "_salida"))
os.makedirs(OUT, exist_ok=True)
os.environ["TEXTOFACIL_INI"] = os.path.join(OUT, "ajustes.ini")
os.environ["LOCALAPPDATA"] = OUT          # la recuperación va a la carpeta de pruebas

from PySide6.QtGui import QColor, QImage, QTextCursor, QTextListFormat  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

app = QApplication(sys.argv)
from textofacil import fileio, theme  # noqa: E402
from textofacil import styles as S  # noqa: E402
from textofacil.docxio import Page, read_docx, write_docx  # noqa: E402
from textofacil.main_window import MainWindow, recovery_dir  # noqa: E402

theme.install_spanish(app)
theme.apply(app, "light")
fails = []


def check(name, ok, extra=""):
    print(("  ok  " if ok else "FALLO ") + name + (f"  ({extra})" if extra else ""))
    if not ok:
        fails.append(name)


w = MainWindow()
w.resize(1300, 900)
w.show()
app.processEvents()

# ------------------------------------------------------------------ documento nuevo y escritura
v = w.new_doc()
ed = v.ed
check("documento nuevo sin cambios", not v.doc.isModified())
check("fuente del documento: Calibri 11 (no la de la interfaz)",
      v.doc.defaultFont().family() == "Calibri" and v.doc.defaultFont().pointSizeF() == 11,
      f"{v.doc.defaultFont().family()} {v.doc.defaultFont().pointSizeF()}")
w.set_style("title")
QTest.keyClicks(ed, "Mi informe")
c = QTextCursor(v.doc)
c.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
check("título escrito en documento vacío con su tamaño", c.charFormat().fontPointSize() == 28,
      c.charFormat().fontPointSize())
check("estilo título", ed.textCursor().blockFormat().property(S.STYLE_PROP) == "title")
ed.textCursor().insertBlock()
c = ed.textCursor()
S.apply_style(c, "normal", v.doc.defaultFont())
ed.setTextCursor(c)
ed.insertPlainText("Primer párrafo con palabra ")
w.set_char(weight=True)
ed.insertPlainText("negrita")
w.set_char(weight=False)
ed.insertPlainText(" y ")
w.apply_text_color(QColor("#c00000"))
ed.insertPlainText("roja")
w.apply_text_color(None)
ed.insertPlainText(".")
check("documento modificado", v.doc.isModified())
check("título de la pestaña con punto", w.tabs.tabText(w.tabs.indexOf(v)).startswith("●"))

# listas
ed.textCursor().insertBlock()
ed.insertPlainText("Elemento uno")
w.list_toggle(QTextListFormat.ListDisc)
check("viñetas", ed.textCursor().currentList() is not None)
ed.textCursor().insertBlock()
ed.insertPlainText("Subelemento")
ed.change_list_level(1)
check("subnivel de lista", ed.textCursor().currentList().format().indent() == 2)
ed.change_list_level(-1)
check("volver al nivel 1", ed.textCursor().currentList().format().indent() == 1)
ed.textCursor().insertBlock()
w.list_toggle(QTextListFormat.ListDisc)
check("quitar viñeta", ed.textCursor().currentList() is None)

# alineación y párrafo
ed.insertPlainText("Texto centrado")
w.set_align("center")
check("centrado", S.align_name(ed.textCursor().blockFormat().alignment()) == "center")
w.set_line_spacing(1.5)
check("interlineado 1,5", ed.textCursor().blockFormat().lineHeight() == 150)
c = ed.textCursor()
c.insertBlock()
ed.setTextCursor(c)
w.set_align("left")

# tabla
from textofacil import dialogs  # noqa: E402

orig_exec = dialogs.TableDialog.exec
dialogs.TableDialog.exec = lambda self: dialogs.TableDialog.Accepted
w.insert_table()
dialogs.TableDialog.exec = orig_exec
t = ed.textCursor().currentTable()
check("tabla insertada 3×3", t is not None and t.rows() == 3 and t.columns() == 3)
ed.insertPlainText("A1")
ed.table_op("row_below")
ed.table_op("col_right")
check("filas y columnas añadidas", t.rows() == 4 and t.columns() == 4)
ed.table_op("del_row")
check("fila eliminada", t.rows() == 3)
# salir de la tabla
c = ed.textCursor()
c.movePosition(QTextCursor.End)
ed.setTextCursor(c)

# imagen
img = QImage(300, 150, QImage.Format_RGB32)
img.fill(QColor("orange"))
ed.insert_image(img)
check("imagen insertada", "￼" in v.doc.toPlainText())

# enlace
c = ed.textCursor()
c.insertBlock()
f = c.charFormat()
f.setAnchor(True)
f.setAnchorHref("https://example.com")
c.insertText("un enlace", f)
ed.setTextCursor(c)
ed.setCurrentCharFormat(c.charFormat())
QTest.keyClicks(ed, " fin")
app.processEvents()
blk = ed.textCursor().block()
it = blk.begin()
link_text = ""
while not it.atEnd():
    if it.fragment().charFormat().isAnchor():
        link_text += it.fragment().text()
    it += 1
check("lo escrito tras un enlace no es enlace", link_text == "un enlace", repr(link_text))

# salto de página y segunda página
ed.insert_page_break()
ed.insertPlainText("Segunda página. " * 20)
app.processEvents()
check("dos páginas o más", ed.page_count() >= 2, ed.page_count())

# buscar y reemplazar
fd = dialogs.FindDialog(w, lambda: w.ed)
fd.find.setText("párrafo")
check("buscar", fd.find_step())
fd.find.setText("Segunda")
fd.repl.setText("2.ª")
fd.replace_all()
check("reemplazar todo", "Segunda" not in v.doc.toPlainText() and "2.ª página" in v.doc.toPlainText())
v.doc.undo()
check("deshacer el reemplazo de golpe", "Segunda página" in v.doc.toPlainText())

# mayúsculas
c = QTextCursor(v.doc)
c.movePosition(QTextCursor.NextBlock)
c.movePosition(QTextCursor.EndOfWord, QTextCursor.KeepAnchor)
ed.setTextCursor(c)
w.change_case("upper")
check("mayúsculas", v.doc.findBlockByNumber(1).text().startswith("PRIMER "))
w.change_case("lower")

# ------------------------------------------------------------------ guardar y volver a abrir
text0 = v.doc.toPlainText()
p_docx = os.path.join(OUT, "prueba.docx")
check("guardar docx", w._save_to(v, p_docx) and os.path.getsize(p_docx) > 3000)
check("sin cambios tras guardar", not v.doc.isModified())
with zipfile.ZipFile(p_docx) as z:
    xml = z.read("word/document.xml").decode("utf-8")
check("un solo enlace en el docx", xml.count("<w:hyperlink") == 1, xml.count("<w:hyperlink"))
check("docx con título, tabla, imagen y enlace",
      'w:val="Title"' in xml and "<w:tbl>" in xml and "<w:drawing>" in xml and "w:hyperlink" in xml)
check("docx con salto de página", 'w:type="page"' in xml or "pageBreakBefore" in xml)
d2, p2, warn = fileio.open_file(p_docx)
check("reabrir docx: mismo texto", d2.toPlainText().strip() == text0.strip())
check("reabrir docx: sin avisos", not warn, warn)

for ext in (".odt", ".txt", ".md", ".html"):
    pth = os.path.join(OUT, "prueba" + ext)
    fileio.save_file(v.doc, v.page, pth)
    ok = os.path.getsize(pth) > 100
    if ext != ".odt":
        d3, _, _ = fileio.open_file(pth)
        ok = ok and "párrafo con palabra negrita" in d3.toPlainText()
    check(f"guardar {ext}", ok)
with open(os.path.join(OUT, "prueba.html"), encoding="utf-8") as fh:
    check("html con la imagen dentro", "data:image/png;base64," in fh.read())

# abrir en la ventana: no debe salir como modificado
v2 = w.open_path(p_docx)
check("abrir en la ventana", v2 is not None and w.tabs.count() == 2)
v2 = w.view
check("recién abierto sin cambios", not v2.doc.isModified())
check("recién abierto sin deshacer", not v2.doc.isUndoAvailable())

# ------------------------------------------------------------------ página y PDF
pg = Page(w=210, h=148.5, margins=[15, 15, 15, 15], page_numbers=True)
v.ed.page = pg
v.ed.apply_page()
app.processEvents()
check("página apaisada", v.ed.page["w"] > v.ed.page["h"])
pdf = os.path.join(OUT, "prueba.pdf")
n = fileio.export_pdf(v.doc, v.page, pdf, "Prueba")
check("exportar PDF", os.path.getsize(pdf) > 2000 and n >= 2, n)
with open(pdf, "rb") as fh:
    data = fh.read()
check("PDF con las páginas indicadas", data.count(b"/Type /Page\n") + data.count(b"/Type /Page ") +
      data.count(b"/Type /Page>") + data.count(b"/Type/Page") >= n or b"/Count %d" % n in data, n)
d4 = read_docx(write_docx(v.doc, pg))
check("docx guarda tamaño, márgenes y número de página",
      abs(d4[1]["w"] - 210) < 1 and abs(d4[1]["h"] - 148.5) < 1 and abs(d4[1]["margins"][0] - 15) < 0.5
      and d4[1]["page_numbers"])

# ------------------------------------------------------------------ formatos sencillos
p_txt = os.path.join(OUT, "nota.txt")
with open(p_txt, "w", encoding="cp1252") as fh:
    fh.write("Línea con eñe\nSegunda línea\n")
d5, _, _ = fileio.open_file(p_txt)
check("abrir txt en cp1252", "Línea con eñe" in d5.toPlainText())
try:
    p_doc = os.path.join(OUT, "viejo.doc")
    with open(p_doc, "wb") as fh:
        fh.write(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 600)
    fileio.open_file(p_doc)
    check("aviso con .doc antiguo", False)
except fileio.OpenError as e:
    check("aviso con .doc antiguo", ".docx" in str(e))

# ------------------------------------------------------------------ recuperación
w.tabs.setCurrentWidget(v)
v.ed.insertPlainText("cambio sin guardar")
w.autosave()
rec = os.path.join(recovery_dir(), v.rid + ".docx")
check("copia de recuperación", os.path.exists(rec))
d6 = read_docx(open(rec, "rb").read())[0]
check("la copia tiene el cambio", "cambio sin guardar" in d6.toPlainText())
w._save_to(v, p_docx)
check("al guardar se borra la copia", not os.path.exists(rec))

# ------------------------------------------------------------------ cerrar
for vv in w.views():
    vv.doc.setModified(False)
w.close()
check("ventana cerrada", not w.isVisible())
check("sin copias de recuperación al cerrar", not any(f.endswith(".docx") for f in os.listdir(recovery_dir()))
      if os.path.isdir(recovery_dir()) else True)

print()
if fails:
    print(f"FALLOS: {len(fails)}")
    for f in fails:
        print("  - " + f)
    sys.exit(1)
print("TODO OK")
sys.exit(0)
