"""Icono de TextoFácil (SVG dibujado con Qt, sin archivos externos).

Fondo redondeado con degradado azul claro → azul → añil, una hoja blanca con la esquina doblada, una «T»
y líneas de texto, y un destello, a juego con los de PDFácil y FotoFácil.
"""
from PySide6.QtCore import QByteArray, QRectF, Qt
from PySide6.QtGui import QIcon, QImage, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer

GRADIENT = ("#4FA8FF", "#2F6BEA", "#2A3FB8")

_DEFS = f"""
<defs>
  <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">
    <stop offset="0" stop-color="{GRADIENT[0]}"/><stop offset="0.55" stop-color="{GRADIENT[1]}"/><stop offset="1" stop-color="{GRADIENT[2]}"/>
  </linearGradient>
  <linearGradient id="shine" x1="0" y1="0" x2="0" y2="1">
    <stop offset="0" stop-color="#FFFFFF" stop-opacity="0.28"/><stop offset="0.5" stop-color="#FFFFFF" stop-opacity="0"/>
  </linearGradient>
  <linearGradient id="ink" x1="0" y1="0" x2="1" y2="1">
    <stop offset="0" stop-color="#3B82F6"/><stop offset="1" stop-color="#2A3FB8"/>
  </linearGradient>
  <linearGradient id="paper" x1="0" y1="0" x2="0" y2="1">
    <stop offset="0" stop-color="#FFFFFF"/><stop offset="1" stop-color="#EEF3FF"/>
  </linearGradient>
</defs>"""

SVG_FULL = f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256">{_DEFS}
  <rect x="12" y="12" width="232" height="232" rx="58" fill="url(#bg)"/>
  <rect x="12" y="12" width="232" height="232" rx="58" fill="url(#shine)"/>
  <path d="M84 52h62l36 36v108a14 14 0 0 1-14 14H84a14 14 0 0 1-14-14V66a14 14 0 0 1 14-14z" fill="#13206B" opacity="0.28" transform="translate(5 7)"/>
  <path d="M84 52h62l36 36v108a14 14 0 0 1-14 14H84a14 14 0 0 1-14-14V66a14 14 0 0 1 14-14z" fill="url(#paper)"/>
  <path d="M146 52v24a12 12 0 0 0 12 12h24z" fill="#BFD3FF"/>
  <path d="M92 94h44M114 94v46" fill="none" stroke="url(#ink)" stroke-width="13" stroke-linecap="round"/>
  <path d="M92 162h68M92 186h48" fill="none" stroke="#9DB6F2" stroke-width="10" stroke-linecap="round"/>
  <path d="M206 40c2.5 13 6 16.5 19 19-13 2.5-16.5 6-19 19-2.5-13-6-16.5-19-19 13-2.5 16.5-6 19-19z" fill="#FFFFFF"/>
  <circle cx="222" cy="92" r="5" fill="#FFFFFF" opacity="0.85"/>
</svg>"""

SVG_SMALL = f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256">{_DEFS}
  <rect x="8" y="8" width="240" height="240" rx="56" fill="url(#bg)"/>
  <path d="M74 40h76l42 42v126a12 12 0 0 1-12 12H74a12 12 0 0 1-12-12V52a12 12 0 0 1 12-12z" fill="#FFFFFF"/>
  <path d="M150 40v30a12 12 0 0 0 12 12h30z" fill="#BFD3FF"/>
  <path d="M86 96h60M116 96v70" fill="none" stroke="#2F5FE0" stroke-width="24" stroke-linecap="round"/>
</svg>"""


def render(size, small=None):
    """QImage del icono a `size` píxeles (usa el diseño simplificado por debajo de 48 px)."""
    svg = SVG_SMALL if (small if small is not None else size < 48) else SVG_FULL
    img = QImage(size, size, QImage.Format_ARGB32_Premultiplied)
    img.fill(Qt.transparent)
    p = QPainter(img)
    p.setRenderHint(QPainter.Antialiasing)
    QSvgRenderer(QByteArray(svg.encode())).render(p, QRectF(0, 0, size, size))
    p.end()
    return img


def make_pixmap(size=256):
    return QPixmap.fromImage(render(size))


def make_icon():
    icon = QIcon()
    for sz in (16, 20, 24, 32, 40, 48, 64, 128, 256):
        icon.addPixmap(QPixmap.fromImage(render(sz)))
    return icon
