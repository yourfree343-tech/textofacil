"""Plantillas para empezar un documento: carta, currículum, informe, factura y acta de reunión.

Se construyen con el cursor (no con HTML) para que cada párrafo lleve su estilo de TextoFácil.
Los textos entre corchetes son para cambiarlos.
"""
from PySide6.QtCore import QDate
from PySide6.QtGui import QColor, QFont, QTextCursor, QTextFormat, QTextFrameFormat, QTextLength, QTextTableFormat

from . import fileio
from . import styles as S
from .docxio import Page

TEMPLATES = [
    ("carta", "Carta formal", "Remitente, destinatario, fecha, asunto y firma."),
    ("cv", "Currículum", "Datos, perfil, experiencia, formación e idiomas."),
    ("informe", "Informe", "Portada, índice y apartados con títulos."),
    ("factura", "Factura sencilla", "Datos del emisor y del cliente, tabla de conceptos e IVA."),
    ("acta", "Acta de reunión", "Asistentes, orden del día, acuerdos y tareas."),
]

TOC_MARK = "[Índice]"        # aquí la ventana pone el índice al crear el documento
MONTHS = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
          "noviembre", "diciembre"]


def _today():
    d = QDate.currentDate()
    return f"{d.day()} de {MONTHS[d.month() - 1]} de {d.year()}"


class _B:
    def __init__(self):
        self.doc = fileio.new_document()
        self.cur = QTextCursor(self.doc)
        self.first = True
        self.font = self.doc.defaultFont()

    def p(self, text="", style="normal", align="left", bold=False, color=None):
        c = self.cur
        if not self.first:
            c.insertBlock(S.default_block_format())
        self.first = False
        S.apply_style(c, style, self.font)
        bf = c.blockFormat()
        bf.setAlignment(S.ALIGN[align])
        c.setBlockFormat(bf)
        cf = S.char_format_for(style, self.font)
        if bold:
            cf.setFontWeight(QFont.Bold)
        if color:
            cf.setForeground(QColor(color))
        c.insertText(text, cf)
        return self

    def table(self, rows, header=True, widths=None, border=True):
        c = self.cur
        tf = QTextTableFormat()
        tf.setBorder(1 if border else 0)
        tf.setBorderStyle(QTextFrameFormat.BorderStyle.BorderStyle_Solid)
        tf.setBorderBrush(QColor("#000000"))
        tf.setBorderCollapse(True)
        tf.setCellPadding(5)
        tf.setCellSpacing(0)
        tf.setWidth(QTextLength(QTextLength.PercentageLength, 100))
        if widths:
            tf.setColumnWidthConstraints([QTextLength(QTextLength.PercentageLength, w) for w in widths])
        c.insertBlock(S.default_block_format())
        t = c.insertTable(len(rows), len(rows[0]), tf)
        for r, row in enumerate(rows):
            for k, text in enumerate(row):
                cell = t.cellAt(r, k)
                cc = cell.firstCursorPosition()
                cf = S.char_format_for("normal", self.font)
                if header and r == 0:
                    cf.setFontWeight(QFont.Bold)
                    f = cell.format().toTableCellFormat()
                    f.setBackground(QColor("#d9e2f3"))
                    cell.setFormat(f)
                cc.insertText(text, cf)
        c.movePosition(QTextCursor.End)
        self.first = True        # el párrafo de después de la tabla ya existe
        return self

    def done(self, page=None):
        self.doc.setModified(False)
        self.doc.clearUndoRedoStacks()
        return self.doc, page or Page()


def build(key):
    b = _B()
    if key == "carta":
        for line in ("[Tu nombre]", "[Dirección]", "[Código postal y ciudad]", "[Teléfono · correo]"):
            b.p(line)
        b.p("")
        for line in ("[Nombre del destinatario]", "[Empresa u organismo]", "[Dirección]", "[Código postal y ciudad]"):
            b.p(line, align="right")
        b.p("")
        b.p(f"[Ciudad], {_today()}", align="right")
        b.p("")
        b.p("Asunto: [motivo de la carta]", bold=True)
        b.p("")
        b.p("Estimado/a [nombre]:")
        b.p("[Primer párrafo: explica en una o dos frases por qué escribes.]", align="justify")
        b.p("[Segundo párrafo: los detalles, datos o peticiones.]", align="justify")
        b.p("[Despedida: qué esperas que pase ahora.]", align="justify")
        b.p("")
        b.p("Atentamente,")
        b.p("")
        b.p("")
        b.p("[Firma]")
        return b.done()
    if key == "cv":
        b.p("[Nombre y apellidos]", "title")
        b.p("[Profesión o puesto que buscas]", "subtitle")
        b.p("[Teléfono] · [correo] · [ciudad] · [web o LinkedIn]")
        b.p("Perfil", "h1")
        b.p("[Dos o tres frases sobre ti: experiencia, lo que sabes hacer bien y lo que buscas.]", align="justify")
        b.p("Experiencia", "h1")
        b.p("[Puesto] — [Empresa]", "h3")
        b.p("[Mes año] – [mes año o «actualidad»] · [Ciudad]", color="#5a6270")
        b.p("[Qué hacías y qué conseguiste, con cifras si las tienes.]")
        b.p("[Puesto] — [Empresa]", "h3")
        b.p("[Mes año] – [mes año] · [Ciudad]", color="#5a6270")
        b.p("[Qué hacías y qué conseguiste.]")
        b.p("Formación", "h1")
        b.p("[Título] — [Centro]", "h3")
        b.p("[Año de inicio] – [año de fin]", color="#5a6270")
        b.p("Idiomas", "h1")
        b.p("[Español: nativo] · [Inglés: nivel B2] · [otro]")
        b.p("Otros datos", "h1")
        b.p("[Carné de conducir, disponibilidad, programas que manejas…]")
        return b.done(Page(margins=[20.0, 20.0, 20.0, 20.0]))
    if key == "informe":
        for _ in range(6):
            b.p("")
        b.p("[Título del informe]", "title", align="center")
        b.p("[Subtítulo o tema]", "subtitle", align="center")
        for _ in range(8):
            b.p("")
        b.p("[Autor o departamento]", align="center")
        b.p(_today(), align="center")
        b.cur.insertBlock(S.default_block_format())
        bf = b.cur.blockFormat()
        bf.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
        b.cur.setBlockFormat(bf)
        b.cur.insertText(TOC_MARK, S.char_format_for("normal", b.font))
        b.p("1. Introducción", "h1")
        b.p("[Para qué es este informe y qué se ha analizado.]", align="justify")
        b.p("2. Situación actual", "h1")
        b.p("[Datos y hechos.]", align="justify")
        b.p("2.1. [Apartado]", "h2")
        b.p("[Texto.]", align="justify")
        b.p("3. Conclusiones", "h1")
        b.p("[Lo más importante en pocas frases.]", align="justify")
        b.p("4. Recomendaciones", "h1")
        b.p("[Qué se propone hacer y cuándo.]", align="justify")
        doc, page = b.done()
        page["footer"] = ["", "", "Página {p} de {n}"]
        return doc, page
    if key == "factura":
        b.p("FACTURA", "title")
        b.p("Nº [2026-001] · Fecha: " + QDate.currentDate().toString("dd/MM/yyyy"), bold=True)
        b.p("")
        b.table([["Emisor", "Cliente"],
                 ["[Nombre o empresa]\n[NIF]\n[Dirección]\n[Teléfono · correo]",
                  "[Nombre o empresa]\n[NIF]\n[Dirección]"]], header=True, widths=[50, 50])
        b.p("")
        b.table([["Concepto", "Cantidad", "Precio", "Importe"],
                 ["[Descripción]", "1", "0,00 €", "0,00 €"],
                 ["[Descripción]", "1", "0,00 €", "0,00 €"],
                 ["[Descripción]", "1", "0,00 €", "0,00 €"]], widths=[55, 15, 15, 15])
        b.p("")
        b.p("Base imponible: [0,00 €]", align="right")
        b.p("IVA (21 %): [0,00 €]", align="right")
        b.p("TOTAL: [0,00 €]", align="right", bold=True)
        b.p("")
        b.p("Forma de pago: [transferencia a la cuenta ES00 0000 0000 0000 0000 0000]", color="#5a6270")
        return b.done()
    if key == "acta":
        b.p("Acta de reunión", "title")
        b.p(f"Fecha: {_today()} · Hora: [00:00] · Lugar: [sala o videollamada]")
        b.p("Asistentes", "h1")
        b.p("[Nombre — cargo]")
        b.p("[Nombre — cargo]")
        b.p("Orden del día", "h1")
        b.p("1. [Tema]")
        b.p("2. [Tema]")
        b.p("Desarrollo y acuerdos", "h1")
        b.p("[Resumen de lo hablado en cada punto y lo que se acordó.]", align="justify")
        b.p("Tareas", "h1")
        b.table([["Tarea", "Responsable", "Fecha límite"],
                 ["[Qué hay que hacer]", "[Quién]", "[Cuándo]"],
                 ["[Qué hay que hacer]", "[Quién]", "[Cuándo]"]], widths=[56, 22, 22])
        b.p("")
        b.p("Próxima reunión: [fecha y hora]")
        return b.done()
    return None

