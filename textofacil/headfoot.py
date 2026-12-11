"""Encabezado y pie de página: tres huecos (izquierda, centro, derecha) con texto y campos.

Campos: {p} = número de página, {n} = total de páginas, {fecha} = fecha de hoy.
`page["header"]` y `page["footer"]` son listas de tres textos (pueden tener varias líneas).
`page["page_numbers"]` (la casilla de «Configurar página») equivale a «{p}» en el centro del pie si está vacío.
"""
from PySide6.QtCore import QDate, QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QFontMetricsF

MM = 96 / 25.4
SIZE_PT = 10
EMPTY = ["", "", ""]
TOKENS = (("{p}", "Número de página"), ("{n}", "Total de páginas"), ("{fecha}", "Fecha de hoy"))


def today():
    return QDate.currentDate().toString("dd/MM/yyyy")


def boxes(page, part):
    v = page.get(part) or EMPTY
    v = [str(x or "") for x in list(v)[:3]]
    return v + [""] * (3 - len(v))


def effective(page):
    """(encabezado, pie) tal como se dibujan, con el número de página de la casilla incluido."""
    head, foot = boxes(page, "header"), boxes(page, "footer")
    if page.get("page_numbers") and not foot[1].strip():
        foot[1] = "{p}"
    return head, foot


def has_any(page):
    head, foot = effective(page)
    return any(x.strip() for x in head + foot)


def expand(text, p, n):
    return text.replace("{p}", str(p)).replace("{n}", str(n)).replace("{fecha}", today())


def font_for(family):
    f = QFont(family)
    f.setPixelSize(round(SIZE_PT * 96 / 72))   # en píxeles: vale igual en pantalla y en el PDF escalado
    return f


def draw(painter, page, index, total, family, top=0.0, color="#000000", left=0.0):
    """Dibuja encabezado y pie de la página `index` (desde 0). `top` = y de la parte de arriba de la página."""
    head, foot = effective(page)
    if not any(x.strip() for x in head + foot):
        return
    pw, ph = page["w"] * MM, page["h"] * MM
    t, r, b, l = (m * MM for m in page["margins"])
    painter.save()
    painter.setFont(font_for(family))
    painter.setPen(QColor(color))
    fm = QFontMetricsF(painter.font())
    for part, y0, y1 in ((head, top, top + t), (foot, top + ph - b, top + ph)):
        lines = max((x.count("\n") + 1 for x in part if x.strip()), default=0)
        if not lines:
            continue
        hgt = fm.height() * lines
        y = y0 + max(0.0, (y1 - y0 - hgt) / 2)
        rect = QRectF(left + l, y, max(10.0, pw - l - r), hgt)
        for text, al in zip(part, (Qt.AlignLeft, Qt.AlignHCenter, Qt.AlignRight)):
            if text.strip():
                painter.drawText(rect, al | Qt.AlignTop, expand(text, index + 1, total))
    painter.restore()


def area_at(page, y_in_page):
    """'header' o 'footer' si la altura (en px dentro de la página) cae en ese margen."""
    ph = page["h"] * MM
    t, _, b, _ = (m * MM for m in page["margins"])
    if 0 <= y_in_page < t:
        return "header"
    if ph - b < y_in_page <= ph:
        return "footer"
    return None


def draw_leaders(painter, doc, y0, y1, dy=0.0, color="#000000"):
    """Puntos del índice entre el título y el número de página (Qt no dibuja «líderes» de tabulación).
    Dibuja los de los bloques entre y0 e y1 (coordenadas del documento); `dy` = desplazamiento al pintar."""
    from . import styles as S
    layout = doc.documentLayout()
    painter.save()
    painter.setPen(QColor(color))
    b = doc.begin()
    while b.isValid():
        if b.blockFormat().property(S.TOC_PROP):
            r = layout.blockBoundingRect(b)
            if r.bottom() >= y0 and r.top() <= y1:
                text = b.text()
                i = text.rfind("\t")
                lay = b.layout()
                if i >= 0 and lay is not None and lay.lineCount():
                    line = lay.lineForTextPosition(i)
                    if line.isValid():
                        x0 = r.left()
                        x1 = x0 + _x(line.cursorToX(i)) + 4
                        x2 = x0 + _x(line.cursorToX(i + 1)) - 4
                        frags = b.begin()
                        f = frags.fragment().charFormat() if not frags.atEnd() else None
                        font = QFont(f.font()) if f is not None else QFont(doc.defaultFont())
                        font.setBold(False)
                        pt = font.pointSizeF() if font.pointSizeF() > 0 else 11
                        font.setPixelSize(max(1, round(pt * 96 / 72)))   # en píxeles: igual en pantalla y en PDF
                        painter.setFont(font)
                        fm = QFontMetricsF(font)
                        step = fm.horizontalAdvance(". ")
                        y = r.top() + line.y() + line.ascent() + dy
                        x = x1
                        while x + step <= x2 and step > 0:
                            painter.drawText(QPointF(x, y), ".")
                            x += step
        b = b.next()
    painter.restore()


def _x(v):
    return v[0] if isinstance(v, tuple) else v
