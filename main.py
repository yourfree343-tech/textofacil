import os
import sys

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication


def diagnostico(out):
    """Comprueba el programa empaquetado (DOCX, PDF, corrector) y escribe el resultado en un archivo."""
    import tempfile
    import traceback
    lines = []
    try:
        from PySide6.QtGui import QGuiApplication, QTextCursor
        _app = QGuiApplication.instance() or QGuiApplication([])
        from textofacil import __version__, fileio, spell
        from textofacil.docxio import Page
        lines.append(f"Versión {__version__} ({_app.platformName()})")
        doc = fileio.new_document()
        QTextCursor(doc).insertText("Prueba de diagnóstico con eñes y tildes: canción, pingüino.")
        folder = tempfile.mkdtemp()
        for ext in (".docx", ".odt", ".txt", ".md", ".html"):
            pth = os.path.join(folder, "diag" + ext)
            fileio.save_file(doc, Page(), pth)
            d2, _p, w = fileio.open_file(pth)
            lines.append(f"{ext}: {os.path.getsize(pth)} bytes, texto igual: "
                         f"{d2.toPlainText().strip() == doc.toPlainText().strip()}")
            os.remove(pth)
        pdf = os.path.join(folder, "diag.pdf")
        n = fileio.export_pdf(doc, Page(), pdf)
        lines.append(f"PDF: {n} página(s), {os.path.getsize(pdf)} bytes")
        os.remove(pdf)
        os.rmdir(folder)
        from textofacil import speech, templates
        from textofacil.docxio import read_docx, write_docx
        pg = Page(header=["Encabezado", "", "{fecha}"], footer=["", "", "Página {p} de {n}"])
        _d, p2, _w = read_docx(write_docx(doc, pg))
        lines.append(f"Encabezado y pie: {p2['header'] == pg['header'] and p2['footer'] == pg['footer']}")
        from textofacil.odtio import read_odt, write_odt
        _d, p3, _w = read_odt(write_odt(doc, pg))
        lines.append(f"Encabezado y pie en ODT: {p3['header'] == pg['header'] and p3['footer'] == pg['footer']}")
        lines.append(f"Plantillas: {sum(1 for k, _n, _d in templates.TEMPLATES if templates.build(k))}")
        lines.append(f"Voz: {speech.voice_name() or 'no disponible: ' + str(speech.error())}")
        sp = spell.get()
        lines.append(f"Corrector: {sp.tag if sp else 'no disponible: ' + str(spell.error())}")
        if sp:
            lines.append(f"  errores en «Hola mundo cazza»: {[(e.start, e.length) for e in sp.check('Hola mundo cazza')]}")
    except Exception:
        lines.append("ERROR " + traceback.format_exc())
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    if len(sys.argv) == 3 and sys.argv[1] == "--diagnostico":   # app sin consola: escribe en un archivo
        diagnostico(sys.argv[2])
        return
    try:  # icono propio en la barra de tareas
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("TextoFacil.App")
    except Exception:
        pass
    app = QApplication(sys.argv)
    from textofacil import APP_NAME, SETTINGS, __publisher__, __version__, theme
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(__version__)
    app.setOrganizationName(__publisher__)
    theme.install_spanish(app)
    theme.apply(app, QSettings(*SETTINGS).value("theme", "system"))
    from textofacil.main_window import MainWindow
    w = MainWindow()
    w.show()
    for a in sys.argv[1:]:
        if os.path.isfile(a):
            w.open_path(a)
    sys.exit(app.exec())


def _log_errors():
    """El .exe no tiene consola: los fallos se guardan en %TEMP%\\TextoFacil-error.txt."""
    import faulthandler
    import tempfile
    path = os.path.join(tempfile.gettempdir(), "TextoFacil-error.txt")
    f = open(path, "w", encoding="utf-8")
    faulthandler.enable(f)

    def hook(t, v, tb):
        import traceback
        traceback.print_exception(t, v, tb, file=f)
        f.flush()
        sys.__excepthook__(t, v, tb)
    sys.excepthook = hook


if __name__ == "__main__":
    if getattr(sys, "frozen", False):
        _log_errors()
    main()
