"""Ventana principal de TextoFácil: menús, barras de formato, pestañas, guardado, recuperación e impresión."""
import json
import os
import re
import unicodedata
import uuid

from PySide6.QtCore import QDate, QSettings, QSize, Qt, QTimer
from PySide6.QtGui import (QAction, QActionGroup, QColor, QFont, QIcon, QImage, QKeySequence, QPainter, QPixmap, QShortcut,
                           QTextBlockFormat, QTextCharFormat, QTextCursor, QTextFormat, QTextFrameFormat, QTextLength,
                           QTextListFormat, QTextTableFormat)
from PySide6.QtWidgets import (QApplication, QColorDialog, QComboBox, QFileDialog, QFontComboBox, QFontDialog, QFrame,
                               QHBoxLayout, QLabel, QMainWindow, QMenu, QMessageBox, QProgressDialog, QPushButton,
                               QSizePolicy, QStackedWidget, QTabWidget, QToolBar, QToolButton, QVBoxLayout, QWidget,
                               QDockWidget, QTreeWidget, QTreeWidgetItem)

from . import APP_NAME, SETTINGS, __publisher__, __version__, fileio, headfoot, icons, speech, spell, templates, theme
from . import styles as S
from .dialogs import (FindDialog, HeaderFooterDialog, ImageSizeDialog, LinkDialog, PageSetupDialog, ParagraphDialog,
                      PropertiesDialog, TableDialog, TemplateDialog, symbol_list)
from .docxio import Page
from .editor import PageEdit
from .icon import make_icon, make_pixmap

APP = APP_NAME
MAX_RECENT = 10
SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72]
TEXT_COLORS = ["#000000", "#404040", "#7f7f7f", "#c00000", "#ff0000", "#ffc000", "#00b050", "#0070c0", "#002060",
               "#7030a0", "#2f5496", "#ffffff"]
MARK_COLORS = ["#ffff00", "#00ff00", "#00ffff", "#ff00ff", "#ff0000", "#0000ff", "#c0c0c0", "#808000"]
LINE_SPACINGS = [1.0, 1.15, 1.5, 2.0, 2.5, 3.0]


def recovery_dir():
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(base, "TextoFacil", "recuperacion")


def _spacer():
    w = QWidget()
    w.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
    return w


class DocView(QWidget):
    """Una pestaña: aviso opcional arriba y el editor de páginas."""

    def __init__(self, doc, page, path, name, speller, pal):
        super().__init__()
        self.path = path
        self.name = name
        self.rid = uuid.uuid4().hex          # nombre de su copia de recuperación
        self.saved_once = path is not None
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.info = QFrame()
        self.info.setObjectName("infobar")
        il = QHBoxLayout(self.info)
        il.setContentsMargins(14, 8, 8, 8)
        self.info_text = QLabel()
        self.info_text.setWordWrap(True)
        il.addWidget(self.info_text, 1)
        close = QToolButton()
        close.setText("✕")
        close.setAutoRaise(True)
        close.clicked.connect(self.info.hide)
        il.addWidget(close)
        self.info.hide()
        lay.addWidget(self.info)
        self.ed = PageEdit(doc, page, speller, pal)
        self.ed.set_theme(pal)
        lay.addWidget(self.ed, 1)

    @property
    def page(self):
        return self.ed.page

    @property
    def doc(self):
        return self.ed.document()

    def show_info(self, text, pal):
        self.info_text.setText(text)
        self.info.setStyleSheet(f"QFrame#infobar {{ background: {pal['accent_soft']}; "
                                f"border-bottom: 1px solid {pal['border']}; }}")
        self.info.show()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        ini = os.environ.get("TEXTOFACIL_INI")     # las pruebas usan un archivo aparte
        self.settings = QSettings(ini, QSettings.IniFormat) if ini else QSettings(*SETTINGS)
        self._iconed = []
        self.theme_mode = self.settings.value("theme", "system")
        self.pal = theme.palette_for(self.theme_mode)
        self.setWindowIcon(make_icon())
        self.resize(1360, 900)
        self.setAcceptDrops(True)
        self.speller = spell.get() if os.environ.get("TEXTOFACIL_SIN_CORRECTOR") is None else None
        self.spell_on = self.settings.value("spell", True) in (True, "true")
        self.text_color = QColor(self.settings.value("color/text", "#c00000"))
        self.mark_color = QColor(self.settings.value("color/mark", "#ffff00"))
        self.find_dlg = None
        self._syncing = False
        self.auto_on = self.settings.value("autocorrect", True) in (True, "true")

        self.stack = QStackedWidget()
        self.welcome_host = QWidget()
        self.welcome_host.setObjectName("welcome")
        QVBoxLayout(self.welcome_host).setContentsMargins(0, 0, 0, 0)
        self.tabs = QTabWidget()
        self.tabs.setTabsClosable(True)
        self.tabs.setMovable(True)
        self.tabs.setDocumentMode(True)
        self.tabs.tabCloseRequested.connect(self.close_tab)
        self.tabs.currentChanged.connect(self._tab_changed)
        self.stack.addWidget(self.welcome_host)
        self.stack.addWidget(self.tabs)
        self.setCentralWidget(self.stack)

        self.doc_actions = []
        self._build_nav()
        self._build_actions()
        self.status_page = QLabel("")
        self.status_words = QLabel("")
        self.status_lang = QLabel("")
        for w in (self.status_page, self.status_words, self.status_lang):
            self.statusBar().addPermanentWidget(w)
        self.statusBar().setSizeGripEnabled(False)
        self._count_timer = QTimer(self, singleShot=True, interval=400, timeout=self._update_counts)
        self._nav_timer = QTimer(self, singleShot=True, interval=700, timeout=self.refresh_nav)
        self._esc = QShortcut(QKeySequence(Qt.Key_Escape), self, activated=lambda: self.toggle_fullscreen(False))
        self._esc.setEnabled(False)
        self.apply_theme(self.theme_mode)
        self._update_ui()
        state = self.settings.value("window/state")
        if state is not None:
            self.restoreState(state)
        self._autosave = QTimer(self, interval=60000, timeout=self.autosave)
        self._autosave.start()
        QTimer.singleShot(400, self.offer_recovery)
        if self.settings.value("update/auto", True) in (True, "true"):
            QTimer.singleShot(3000, lambda: self.check_updates(manual=False))

    # ================================================================ documento actual
    @property
    def view(self):
        w = self.tabs.currentWidget()
        return w if isinstance(w, DocView) else None

    @property
    def ed(self):
        v = self.view
        return v.ed if v else None

    def views(self):
        return [self.tabs.widget(i) for i in range(self.tabs.count())]

    # ================================================================ tema e iconos
    def _ic(self, obj, name, size=20):
        obj.setIcon(icons.icon(name, self.pal, size))
        self._iconed.append((obj, name, size))
        return obj

    def apply_theme(self, mode):
        self.theme_mode = mode
        self.settings.setValue("theme", mode)
        self.pal = theme.apply(QApplication.instance(), mode)
        alive = []
        for obj, name, size in self._iconed:
            try:
                obj.setIcon(icons.icon(name, self.pal, size))
                alive.append((obj, name, size))
            except RuntimeError:
                pass
        self._iconed = alive
        self.theme_btn.setIcon(icons.icon("sun" if self.pal["dark"] else "moon", self.pal))
        self._color_icons()
        for v in self.views():
            v.ed.set_theme(self.pal)
            if v.info.isVisible():
                v.show_info(v.info_text.text(), self.pal)
        for k, a in self.theme_actions.items():
            a.setChecked(k == mode)
        self._build_welcome()

    def toggle_theme(self):
        self.apply_theme("light" if self.pal["dark"] else "dark")

    def _color_icons(self):
        for btn, name, col in ((self.color_btn, "color", self.text_color), (self.mark_btn, "marker", self.mark_color)):
            pm = icons.pixmap(name, self.pal["text"], 20)
            out = QPixmap(pm.size())
            out.setDevicePixelRatio(pm.devicePixelRatio())
            out.fill(Qt.transparent)
            p = QPainter(out)
            p.drawPixmap(0, -2, pm)
            p.fillRect(2, 17, 16, 3, col)
            p.end()
            btn.setIcon(QIcon(out))

    # ================================================================ bienvenida
    def recent_files(self):
        v = self.settings.value("recent", [])
        if isinstance(v, str):
            v = [v]
        return [p for p in (v or []) if os.path.exists(p)]

    def add_recent(self, path):
        path = os.path.abspath(path)
        r = [p for p in self.recent_files() if os.path.abspath(p) != path]
        self.settings.setValue("recent", ([path] + r)[:MAX_RECENT])

    def _build_welcome(self):
        lay = self.welcome_host.layout()
        while lay.count():
            w = lay.takeAt(0).widget()
            if w:
                w.deleteLater()
        outer = QWidget()
        ol = QHBoxLayout(outer)
        ol.addStretch(1)
        col = QWidget()
        col.setMaximumWidth(780)
        col.setMinimumWidth(560)
        cl = QVBoxLayout(col)
        cl.setSpacing(18)
        cl.addStretch(1)
        head = QHBoxLayout()
        logo = QLabel()
        logo.setPixmap(make_pixmap(128).scaled(64, 64, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        head.addWidget(logo)
        tl = QVBoxLayout()
        t = QLabel(APP)
        t.setObjectName("title")
        s = QLabel("Escribe cartas, trabajos e informes, y ábrelos o guárdalos en formato Word.")
        s.setObjectName("subtitle")
        tl.addWidget(t)
        tl.addWidget(s)
        head.addLayout(tl)
        head.addStretch()
        cl.addLayout(head)
        row = QHBoxLayout()
        row.setSpacing(12)
        for text, ic, slot, primary in (("Documento en blanco", "file_plus", self.new_doc, True),
                                        ("Desde plantilla", "template", self.new_from_template, False),
                                        ("Abrir documento", "open", self.open_dialog, False)):
            b = QPushButton("  " + text)
            b.setObjectName("bigaction")
            b.setIconSize(QSize(22, 22))
            if primary:
                b.setProperty("primary", True)
                b.setIcon(icons.icon(ic, dict(self.pal, text=self.pal["accent_text"]), 22))
            else:
                self._ic(b, ic, 22)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(slot)
            row.addWidget(b, 1)
        cl.addLayout(row)
        drop = QFrame()
        drop.setObjectName("dropzone")
        dl = QVBoxLayout(drop)
        dl.setContentsMargins(20, 26, 20, 26)
        di = QLabel()
        di.setPixmap(icons.pixmap("drop", self.pal["muted"], 34))
        di.setAlignment(Qt.AlignCenter)
        dt = QLabel("Arrastra aquí tus documentos (Word .docx, texto, Markdown…)")
        dt.setObjectName("subtitle")
        dt.setAlignment(Qt.AlignCenter)
        dl.addWidget(di)
        dl.addWidget(dt)
        cl.addWidget(drop)
        rec = self.recent_files()[:8]
        if rec:
            sec = QLabel("RECIENTES")
            sec.setObjectName("section")
            cl.addWidget(sec)
            card = QFrame()
            card.setObjectName("card")
            rl = QVBoxLayout(card)
            rl.setContentsMargins(6, 6, 6, 6)
            rl.setSpacing(0)
            for p in rec:
                b = QPushButton(f"  {os.path.basename(p)}")
                b.setFlat(True)
                b.setProperty("flat", True)
                b.setToolTip(p)
                b.setIconSize(QSize(18, 18))
                self._ic(b, "file", 18)
                b.setCursor(Qt.PointingHandCursor)
                b.clicked.connect(lambda _=False, p=p: self.open_path(p))
                h = QHBoxLayout()
                h.setContentsMargins(0, 0, 0, 0)
                h.addWidget(b, 1)
                folder = QLabel()
                folder.setObjectName("muted")
                folder.setMaximumWidth(330)
                folder.setText(folder.fontMetrics().elidedText(os.path.dirname(p), Qt.ElideMiddle, 320))
                h.addWidget(folder)
                h.addSpacing(10)
                rl.addLayout(h)
            cl.addWidget(card)
        cl.addStretch(2)
        foot = QLabel(f"Versión {__version__} · {__publisher__}")
        foot.setObjectName("muted")
        foot.setAlignment(Qt.AlignCenter)
        cl.addWidget(foot)
        ol.addWidget(col, 4)
        ol.addStretch(1)
        lay.addWidget(outer)

    # ================================================================ acciones, menús y barras
    def _act(self, text, slot, shortcut=None, needs_doc=True, tip=None, icon=None, checkable=False):
        a = QAction(text, self)
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
        if tip or shortcut:
            sc = QKeySequence(shortcut).toString(QKeySequence.NativeText) if shortcut else ""
            a.setToolTip(f"{tip or text.rstrip('…')}" + (f"  ({sc})" if sc else ""))
        if icon:
            self._ic(a, icon)
        a.setCheckable(checkable)
        if checkable:
            a.triggered.connect(lambda on: slot(on))
        else:
            a.triggered.connect(lambda _=False: slot())
        if needs_doc:
            self.doc_actions.append(a)
        return a

    def _tbtn(self, action):
        b = QToolButton()
        b.setDefaultAction(action)
        b.setIconSize(QSize(18, 18))
        b.setAutoRaise(True)
        return b

    def _build_actions(self):
        A = self._act
        mb = self.menuBar()
        # ----- Archivo
        m = mb.addMenu("&Archivo")
        self.a_new = A("Nuevo", self.new_doc, "Ctrl+N", False, icon="file_plus")
        self.a_open = A("Abrir…", self.open_dialog, "Ctrl+O", False, icon="open")
        self.a_template = A("Nuevo desde plantilla…", self.new_from_template, "Ctrl+Shift+N", False, icon="template")
        m.addAction(self.a_new)
        m.addAction(self.a_template)
        m.addAction(self.a_open)
        self.recent_menu = m.addMenu("Abrir recientes")
        self.recent_menu.aboutToShow.connect(self._fill_recent)
        m.addSeparator()
        self.a_save = A("Guardar", self.save, "Ctrl+S", icon="save")
        self.a_save_as = A("Guardar como…", self.save_as, "Ctrl+Shift+S")
        self.a_pdf = A("Exportar a PDF…", self.export_pdf, "Ctrl+Shift+E", icon="pdf")
        m.addAction(self.a_save)
        m.addAction(self.a_save_as)
        m.addAction(self.a_pdf)
        m.addSeparator()
        self.a_page = A("Configurar página…", self.page_setup, icon="page")
        self.a_print = A("Imprimir…", self.print_doc, "Ctrl+P", icon="print")
        m.addAction(self.a_page)
        m.addAction(self.a_print)
        m.addSeparator()
        m.addAction(A("Propiedades del documento…", self.doc_properties))
        m.addSeparator()
        m.addAction(A("Cerrar pestaña", lambda: self.close_tab(self.tabs.currentIndex()), "Ctrl+W"))
        m.addAction(A("Salir", self.close, "Alt+F4", False))
        # ----- Editar
        m = mb.addMenu("&Editar")
        self.a_undo = A("Deshacer", lambda: self.ed.undo(), "Ctrl+Z", icon="undo")
        self.a_redo = A("Rehacer", lambda: self.ed.redo(), "Ctrl+Y", icon="redo")
        m.addAction(self.a_undo)
        m.addAction(self.a_redo)
        m.addSeparator()
        m.addAction(A("Cortar", lambda: self.ed.cut(), "Ctrl+X"))
        m.addAction(A("Copiar", lambda: self.ed.copy(), "Ctrl+C"))
        m.addAction(A("Pegar", lambda: self.ed.paste(), "Ctrl+V"))
        m.addAction(A("Pegar sin formato", self.paste_plain, "Ctrl+Shift+V"))
        m.addAction(A("Seleccionar todo", lambda: self.ed.selectAll(), "Ctrl+A"))
        m.addSeparator()
        self.a_find = A("Buscar…", lambda: self.show_find(False), "Ctrl+F", icon="find")
        m.addAction(self.a_find)
        m.addAction(A("Reemplazar…", lambda: self.show_find(True), "Ctrl+H"))
        m.addAction(A("Buscar siguiente", lambda: self.find_dlg and self.find_dlg.find_step(False), "F3"))
        # ----- Insertar
        m = mb.addMenu("&Insertar")
        self.a_image = A("Imagen…", self.insert_image, icon="image")
        self.a_table = A("Tabla…", self.insert_table, icon="table")
        self.a_link = A("Enlace…", self.insert_link, "Ctrl+K", icon="link")
        self.a_break = A("Salto de página", lambda: self.ed.insert_page_break(), "Ctrl+Return", icon="pagebreak")
        for a in (self.a_image, self.a_table, self.a_link, self.a_break):
            m.addAction(a)
        m.addSeparator()
        self.a_headfoot = A("Encabezado y pie de página…", lambda: self.header_footer(), icon="headfoot")
        m.addAction(self.a_headfoot)
        self.a_toc = A("Índice (tabla de contenido)", self.insert_toc, icon="toc")
        m.addAction(self.a_toc)
        m.addSeparator()
        m.addAction(A("Fecha de hoy", self.insert_date))
        sm = m.addMenu("Símbolo")
        self.doc_actions.append(sm.menuAction())
        for s in symbol_list():
            sm.addAction(s).triggered.connect(lambda _=False, s=s: self.ed and self.ed.insertPlainText(s))
        m.addAction(A("Línea horizontal", self.insert_rule))
        # ----- Formato
        m = mb.addMenu("&Formato")
        self.a_bold = A("Negrita", lambda on: self.set_char(weight=on), "Ctrl+B", icon="bold", checkable=True)
        self.a_italic = A("Cursiva", lambda on: self.set_char(italic=on), "Ctrl+I", icon="italic", checkable=True)
        self.a_under = A("Subrayado", lambda on: self.set_char(underline=on), "Ctrl+U", icon="underline", checkable=True)
        self.a_strike = A("Tachado", lambda on: self.set_char(strike=on), icon="strike", checkable=True)
        self.a_sup = A("Superíndice", lambda on: self.set_char(valign="sup" if on else None), "Ctrl+Shift++",
                       checkable=True)
        self.a_sub = A("Subíndice", lambda on: self.set_char(valign="sub" if on else None), "Ctrl+=", checkable=True)
        for a in (self.a_bold, self.a_italic, self.a_under, self.a_strike, self.a_sup, self.a_sub):
            m.addAction(a)
        self.a_painter = A("Copiar formato", self.toggle_painter, "Ctrl+Shift+C", icon="brush", checkable=True,
                           tip="Copiar formato: copia el formato de donde está el cursor y aplícalo a otro texto")
        m.addAction(self.a_painter)
        m.addAction(A("Fuente…", self.font_dialog, "Ctrl+D"))
        m.addAction(A("Aumentar tamaño", lambda: self.step_size(1), "Ctrl+]"))
        m.addAction(A("Reducir tamaño", lambda: self.step_size(-1), "Ctrl+["))
        cm = m.addMenu("Mayúsculas y minúsculas")
        self.doc_actions.append(cm.menuAction())
        for text, k in (("MAYÚSCULAS", "upper"), ("minúsculas", "lower"), ("Tipo oración", "sentence"),
                        ("Cada Palabra En Mayúscula", "title")):
            cm.addAction(text).triggered.connect(lambda _=False, k=k: self.change_case(k))
        m.addSeparator()
        self.align_group = QActionGroup(self)
        self.a_align = {}
        for key, text, sc in (("left", "Alinear a la izquierda", "Ctrl+L"), ("center", "Centrar", "Ctrl+E"),
                              ("right", "Alinear a la derecha", "Ctrl+R"), ("justify", "Justificar", "Ctrl+J")):
            a = A(text, lambda on, k=key: self.set_align(k), sc, icon="align_" + key, checkable=True)
            self.align_group.addAction(a)
            self.a_align[key] = a
            m.addAction(a)
        m.addSeparator()
        self.a_bullets = A("Viñetas", lambda on: self.list_toggle(QTextListFormat.ListDisc), "Ctrl+Shift+L",
                           icon="list_bullet", checkable=True)
        self.a_numbers = A("Numeración", lambda on: self.list_toggle(QTextListFormat.ListDecimal), icon="list_number",
                           checkable=True)
        self.a_outdent = A("Disminuir sangría", lambda: self.ed.change_list_level(-1), icon="outdent")
        self.a_indent = A("Aumentar sangría", lambda: self.ed.change_list_level(1), icon="indent")
        for a in (self.a_bullets, self.a_numbers, self.a_outdent, self.a_indent):
            m.addAction(a)
        m.addAction(A("Párrafo…", self.paragraph_dialog))
        m.addSeparator()
        stm = m.addMenu("Estilo")
        self.doc_actions.append(stm.menuAction())
        for i, (key, st) in enumerate(S.STYLES.items()):
            sc = {"normal": "Ctrl+0", "h1": "Ctrl+1", "h2": "Ctrl+2", "h3": "Ctrl+3"}.get(key)
            a = A(st["name"], lambda k=key: self.set_style(k), sc)
            stm.addAction(a)
            self.addAction(a)
        self.a_clear = A("Borrar formato", self.clear_format, "Ctrl+Space", icon="clear")
        m.addAction(self.a_clear)
        # ----- Herramientas
        m = mb.addMenu("&Herramientas")
        self.a_spell = A("Revisar la ortografía mientras escribo", self.toggle_spell, needs_doc=False,
                         checkable=True)
        self.a_spell.setChecked(self.spell_on)
        self.a_spell.setEnabled(self.speller is not None)
        m.addAction(self.a_spell)
        self.a_next_err = A("Siguiente falta de ortografía", self.next_error, "F7", icon="spell")
        m.addAction(self.a_next_err)
        m.addAction(A("Contar palabras…", self.word_count))
        self.a_auto = A("Autocorrección mientras escribo", self.toggle_autocorrect, needs_doc=False, checkable=True,
                        tip="Mayúscula al empezar la frase, DOs MAyúsculas, (c) → ©, -> → →, ... → …")
        self.a_auto.setChecked(self.auto_on)
        m.addAction(self.a_auto)
        m.addSeparator()
        m.addAction(A("Actualizar índice", self.update_toc))
        som = m.addMenu("Ordenar párrafos")
        self.doc_actions.append(som.menuAction())
        som.addAction(A("De la A a la Z", lambda: self.sort_paragraphs(False)))
        som.addAction(A("De la Z a la A", lambda: self.sort_paragraphs(True)))
        m.addSeparator()
        self.a_read = A("Leer en voz alta", self.read_aloud, "Ctrl+Shift+Space", icon="speaker",
                        tip="Lee la selección o desde el cursor")
        m.addAction(self.a_read)
        m.addAction(A("Detener la lectura", self.stop_reading, needs_doc=False))
        m.addAction(A("Dictar (Windows + H)", self.dictate, icon="mic"))
        # ----- Ver
        m = mb.addMenu("&Ver")
        self.a_nav = self.nav_dock.toggleViewAction()
        self.a_nav.setText("Panel de navegación")
        self._ic(self.a_nav, "nav")
        m.addAction(self.a_nav)
        self.a_full = A("Pantalla completa", lambda on: self.toggle_fullscreen(on), "F11", needs_doc=False,
                        checkable=True)
        m.addAction(self.a_full)
        self.addAction(self.a_full)
        m.addSeparator()
        tm = m.addMenu("Tema")
        self.theme_actions = {}
        g = QActionGroup(self)
        for key, text in (("system", "Como Windows"), ("light", "Claro"), ("dark", "Oscuro")):
            a = QAction(text, self, checkable=True)
            a.triggered.connect(lambda _=False, k=key: self.apply_theme(k))
            g.addAction(a)
            tm.addAction(a)
            self.theme_actions[key] = a
        # ----- Ayuda
        m = mb.addMenu("A&yuda")
        m.addAction(A("Atajos de teclado", self.show_shortcuts, needs_doc=False))
        m.addAction(A("Buscar actualizaciones…", lambda: self.check_updates(manual=True), needs_doc=False))
        a_auto = QAction("Buscar actualizaciones al abrir", self, checkable=True)
        a_auto.setChecked(self.settings.value("update/auto", True) in (True, "true"))
        a_auto.toggled.connect(lambda on: self.settings.setValue("update/auto", on))
        m.addAction(a_auto)
        m.addSeparator()
        m.addAction(A(f"Acerca de {APP}", self.about, needs_doc=False))

        # ----- barra principal
        tb = QToolBar("Principal")
        tb.setObjectName("header")
        tb.setMovable(False)
        tb.setIconSize(QSize(20, 20))
        tb.setToolButtonStyle(Qt.ToolButtonIconOnly)
        logo = QLabel()
        logo.setPixmap(make_pixmap(64).scaled(26, 26, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        tb.addWidget(logo)
        name = QLabel(f"  {APP}   ")
        name.setObjectName("toolname")
        tb.addWidget(name)
        for a in (self.a_new, self.a_open, self.a_save):
            tb.addAction(a)
        tb.addSeparator()
        for a in (self.a_undo, self.a_redo):
            tb.addAction(a)
        tb.addSeparator()
        for a in (self.a_print, self.a_pdf, self.a_page):
            tb.addAction(a)
        tb.addSeparator()
        for a in (self.a_image, self.a_table, self.a_link, self.a_break):
            tb.addAction(a)
        tb.addSeparator()
        tb.addAction(self.a_find)
        tb.addAction(self.a_next_err)
        tb.addAction(self.a_read)
        tb.addAction(self.a_nav)
        tb.addWidget(_spacer())
        self.theme_btn = QToolButton()
        self.theme_btn.setToolTip("Cambiar entre tema claro y oscuro")
        self.theme_btn.clicked.connect(self.toggle_theme)
        tb.addWidget(self.theme_btn)
        self.addToolBar(Qt.TopToolBarArea, tb)
        self.addToolBarBreak()

        # ----- barra de formato
        fb = QToolBar("Formato")
        fb.setObjectName("props")
        fb.setMovable(False)
        fb.setIconSize(QSize(18, 18))
        self.style_box = QComboBox()
        self.style_box.setMinimumWidth(130)
        self.style_box.setToolTip("Estilo del párrafo")
        for key, st in S.STYLES.items():
            self.style_box.addItem(st["name"], key)
        self.style_box.activated.connect(lambda i: self.set_style(self.style_box.itemData(i)))
        fb.addWidget(self.style_box)
        fb.addSeparator()
        self.font_box = QFontComboBox()
        self.font_box.setMaximumWidth(200)
        self.font_box.setToolTip("Fuente")
        self.font_box.currentFontChanged.connect(self._font_chosen)
        fb.addWidget(self.font_box)
        self.size_box = QComboBox()
        self.size_box.setEditable(True)
        self.size_box.setMaximumWidth(72)
        self.size_box.setToolTip("Tamaño de la letra")
        for s in SIZES:
            self.size_box.addItem(f"{s:g}".replace(".", ","))
        self.size_box.activated.connect(lambda _i: self._size_chosen())
        self.size_box.lineEdit().returnPressed.connect(self._size_chosen)
        fb.addWidget(self.size_box)
        fb.addSeparator()
        for a in (self.a_bold, self.a_italic, self.a_under, self.a_strike):
            fb.addAction(a)
        self.color_btn = self._color_button("Color del texto", TEXT_COLORS, self.apply_text_color, auto=True)
        fb.addWidget(self.color_btn)
        self.mark_btn = self._color_button("Resaltar", MARK_COLORS, self.apply_mark, auto=False)
        fb.addWidget(self.mark_btn)
        fb.addSeparator()
        for a in self.a_align.values():
            fb.addAction(a)
        fb.addSeparator()
        for a in (self.a_bullets, self.a_numbers, self.a_outdent, self.a_indent):
            fb.addAction(a)
        self.line_btn = QToolButton()
        self.line_btn.setText("↕")
        self.line_btn.setToolTip("Interlineado")
        self.line_btn.setPopupMode(QToolButton.InstantPopup)
        lm = QMenu(self.line_btn)
        for v in LINE_SPACINGS:
            lm.addAction(f"{v:g}".replace(".", ",")).triggered.connect(lambda _=False, v=v: self.set_line_spacing(v))
        lm.addSeparator()
        lm.addAction("Opciones de párrafo…").triggered.connect(self.paragraph_dialog)
        self.line_btn.setMenu(lm)
        fb.addWidget(self.line_btn)
        fb.addSeparator()
        fb.addAction(self.a_painter)
        fb.addAction(self.a_clear)
        fb.setStyleSheet("QToolButton::menu-button { border: none; background: transparent; width: 12px; }")
        self.format_bar = fb
        self.addToolBar(Qt.TopToolBarArea, fb)

    def _color_button(self, tip, colors, slot, auto):
        b = QToolButton()
        b.setToolTip(tip)
        b.setPopupMode(QToolButton.MenuButtonPopup)
        b.setIconSize(QSize(20, 20))
        m = QMenu(b)
        if auto:
            m.addAction("Automático (negro)").triggered.connect(lambda: slot(None))
        else:
            m.addAction("Sin resaltado").triggered.connect(lambda: slot(None))
        m.addSeparator()
        for c in colors:
            pm = QPixmap(16, 16)
            pm.fill(QColor(c))
            m.addAction(QIcon(pm), c).triggered.connect(lambda _=False, c=c: slot(QColor(c)))
        m.addSeparator()
        m.addAction("Más colores…").triggered.connect(lambda: self._more_colors(slot, auto))
        b.setMenu(m)
        b.clicked.connect(lambda: slot(self.text_color if auto else self.mark_color))
        return b

    def _more_colors(self, slot, auto):
        c = QColorDialog.getColor(self.text_color if auto else self.mark_color, self, "Elegir color")
        if c.isValid():
            slot(c)

    def _fill_recent(self):
        self.recent_menu.clear()
        rec = self.recent_files()
        if not rec:
            a = self.recent_menu.addAction("(ninguno)")
            a.setEnabled(False)
            return
        for p in rec:
            a = self.recent_menu.addAction(os.path.basename(p))
            a.setToolTip(p)
            a.triggered.connect(lambda _=False, p=p: self.open_path(p))
        self.recent_menu.addSeparator()
        self.recent_menu.addAction("Vaciar la lista").triggered.connect(lambda: self.settings.setValue("recent", []))

    # ================================================================ pestañas y estado
    def add_view(self, doc, page, path=None, name=None, warnings=None):
        if name is None:
            n = sum(1 for v in self.views() if v.path is None) + 1
            name = f"Documento {n}"
        v = DocView(doc, page, path, name, self.speller, self.pal)
        if v.ed.highlighter:
            v.ed.highlighter.enabled = self.spell_on
        ed = v.ed
        ed.cursorPositionChanged.connect(lambda v=v: v is self.view and self._sync_format())
        ed.currentCharFormatChanged.connect(lambda _f, v=v: v is self.view and self._sync_format())
        ed.pagesChanged.connect(lambda v=v: v is self.view and self._count_timer.start())
        ed.openRequested.connect(self.open_path)
        ed.headerRequested.connect(lambda part, v=v: v is self.view and self.header_footer(part))
        ed.painterDone.connect(lambda: self.a_painter.setChecked(False))
        ed.autocorrect = self.auto_on
        doc.contentsChanged.connect(lambda v=v: v is self.view and self.nav_dock.isVisible() and self._nav_timer.start())
        doc.modificationChanged.connect(lambda _m, v=v: self._doc_state(v))
        doc.contentsChanged.connect(lambda v=v: v is self.view and self._count_timer.start())
        doc.undoAvailable.connect(lambda _a, v=v: v is self.view and self._update_undo())
        doc.redoAvailable.connect(lambda _a, v=v: v is self.view and self._update_undo())
        i = self.tabs.addTab(v, name)
        self.tabs.setTabToolTip(i, path or name)
        self.tabs.setCurrentIndex(i)
        self.stack.setCurrentWidget(self.tabs)
        if warnings:
            v.show_info("Este documento tiene partes que TextoFácil todavía no muestra: " + "; ".join(warnings)
                        + ". Si lo guardas aquí, esas partes se perderán. Para no perderlas, guárdalo con otro "
                          "nombre.", self.pal)
        ed.setFocus()
        return v

    def _tab_changed(self, _i):
        self.refresh_nav()
        if self.view is None:
            self.stack.setCurrentWidget(self.welcome_host)
            self._build_welcome()
        else:
            self.view.ed.setFocus()
        self._update_ui()

    def _doc_state(self, v):
        i = self.tabs.indexOf(v)
        if i >= 0:
            self.tabs.setTabText(i, ("● " if v.doc.isModified() else "") + v.name)
        if v is self.view:
            self._update_title()

    def _update_title(self):
        v = self.view
        if v:
            self.setWindowTitle(f"{'● ' if v.doc.isModified() else ''}{v.name} — {APP}")
        else:
            self.setWindowTitle(APP)

    def _update_undo(self):
        d = self.view.doc if self.view else None
        self.a_undo.setEnabled(bool(d and d.isUndoAvailable()))
        self.a_redo.setEnabled(bool(d and d.isRedoAvailable()))

    def _update_ui(self):
        on = self.view is not None
        for a in self.doc_actions:
            a.setEnabled(on)
        self.a_spell.setEnabled(self.speller is not None)
        for w in (self.style_box, self.font_box, self.size_box, self.color_btn, self.mark_btn, self.line_btn):
            w.setEnabled(on)
        self._update_title()
        if on:
            self._update_undo()
            self._sync_format()
            self._update_counts()
        else:
            for w in (self.status_page, self.status_words, self.status_lang):
                w.setText("")
            self.size_box.setEditText("")
            self.font_box.setEditText("")

    def _update_counts(self):
        ed = self.ed
        if not ed:
            return
        self.status_page.setText(f"Página {ed.current_page()} de {ed.page_count()}")
        n = len(re.findall(r"\w+", ed.document().toPlainText()))
        self.status_words.setText(f"{n:,} palabras".replace(",", ".") if n != 1 else "1 palabra")
        if self.speller and self.spell_on:
            self.status_lang.setText(f"Ortografía: {self.speller.tag}")
        else:
            self.status_lang.setText("Ortografía apagada" if self.speller else "Sin corrector")

    def _sync_format(self):
        ed = self.ed
        if not ed:
            return
        self._syncing = True
        try:
            c = ed.textCursor()
            cf = c.charFormat()
            if not c.hasSelection() and c.atBlockStart() and c.block().length() > 1:
                nc = QTextCursor(c)      # al principio del párrafo: el formato de su primera letra
                nc.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
                cf = nc.charFormat()
            bf = c.blockFormat()
            self.a_bold.setChecked(cf.fontWeight() >= QFont.DemiBold)
            self.a_italic.setChecked(cf.fontItalic())
            self.a_under.setChecked(cf.fontUnderline())
            self.a_strike.setChecked(cf.fontStrikeOut())
            va = cf.verticalAlignment()
            self.a_sup.setChecked(va == QTextCharFormat.AlignSuperScript)
            self.a_sub.setChecked(va == QTextCharFormat.AlignSubScript)
            fams = cf.fontFamilies() or []
            fam = (fams[0] if fams else None) or ed.document().defaultFont().family()
            self.font_box.blockSignals(True)
            self.font_box.setCurrentFont(QFont(fam))
            self.font_box.setEditText(fam)
            self.font_box.blockSignals(False)
            size = cf.fontPointSize() or ed.document().defaultFont().pointSizeF()
            self.size_box.setEditText(f"{size:g}".replace(".", ","))
            self.a_align[S.align_name(bf.alignment())].setChecked(True)
            lst = c.currentList()
            st = lst.format().style() if lst else None
            self.a_bullets.setChecked(st in (QTextListFormat.ListDisc, QTextListFormat.ListCircle,
                                             QTextListFormat.ListSquare))
            self.a_numbers.setChecked(lst is not None and not self.a_bullets.isChecked())
            key = bf.property(S.STYLE_PROP) or "normal"
            i = self.style_box.findData(key)
            self.style_box.setCurrentIndex(max(0, i))
            self.status_page.setText(f"Página {ed.current_page()} de {ed.page_count()}")
        finally:
            self._syncing = False

    # ================================================================ formato de caracteres
    def _merge(self, cf):
        ed = self.ed
        if not ed:
            return
        c = ed.textCursor()
        if not c.hasSelection():
            # sin selección: se aplica a la palabra entera si el cursor está dentro de ella (como Word)
            w = QTextCursor(c)
            w.select(QTextCursor.WordUnderCursor)
            if w.hasSelection() and w.selectionStart() < c.position() < w.selectionEnd():
                w.mergeCharFormat(cf)
        c.mergeCharFormat(cf)
        ed.mergeCurrentCharFormat(cf)
        ed.setFocus()

    def set_char(self, weight=None, italic=None, underline=None, strike=None, valign=False):
        if self._syncing:
            return
        cf = QTextCharFormat()
        if weight is not None:
            cf.setFontWeight(QFont.Bold if weight else QFont.Normal)
        if italic is not None:
            cf.setFontItalic(italic)
        if underline is not None:
            cf.setFontUnderline(underline)
        if strike is not None:
            cf.setFontStrikeOut(strike)
        if valign is not False:
            cf.setVerticalAlignment({"sup": QTextCharFormat.AlignSuperScript, "sub": QTextCharFormat.AlignSubScript,
                                     None: QTextCharFormat.AlignNormal}[valign])
        self._merge(cf)

    def _font_chosen(self, font):
        if self._syncing or not self.ed:
            return
        cf = QTextCharFormat()
        cf.setFontFamilies([font.family()])
        self._merge(cf)

    def _size_chosen(self):
        if self._syncing or not self.ed:
            return
        try:
            s = float(self.size_box.currentText().replace(",", "."))
        except ValueError:
            return
        s = max(1.0, min(400.0, s))
        cf = QTextCharFormat()
        cf.setFontPointSize(s)
        self._merge(cf)

    def step_size(self, d):
        ed = self.ed
        cur = ed.textCursor().charFormat().fontPointSize() or ed.document().defaultFont().pointSizeF()
        if d > 0:
            new = next((s for s in SIZES if s > cur), cur + 10)
        else:
            new = next((s for s in reversed(SIZES) if s < cur), max(1, cur - 1))
        cf = QTextCharFormat()
        cf.setFontPointSize(new)
        self._merge(cf)

    def apply_text_color(self, color):
        cf = QTextCharFormat()
        if color is None:
            cf.setForeground(QColor("black"))
        else:
            self.text_color = QColor(color)
            self.settings.setValue("color/text", self.text_color.name())
            self._color_icons()
            cf.setForeground(self.text_color)
        self._merge(cf)

    def apply_mark(self, color):
        ed = self.ed
        if not ed:
            return
        c = ed.textCursor()
        if color is None:
            # quitar el fondo: mergeCharFormat no borra, hay que reponer el formato sin fondo
            if c.hasSelection():
                c.beginEditBlock()
                start, end = c.selectionStart(), c.selectionEnd()
                pos = start
                while pos < end:
                    t = QTextCursor(ed.document())
                    t.setPosition(pos)
                    t.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
                    f = t.charFormat()
                    f.clearBackground()
                    t.setCharFormat(f)
                    pos += 1
                c.endEditBlock()
            f = ed.currentCharFormat()
            f.clearBackground()
            ed.setCurrentCharFormat(f)
            return
        self.mark_color = QColor(color)
        self.settings.setValue("color/mark", self.mark_color.name())
        self._color_icons()
        cf = QTextCharFormat()
        cf.setBackground(self.mark_color)
        self._merge(cf)

    def font_dialog(self):
        ed = self.ed
        r = QFontDialog.getFont(ed.currentFont(), self, "Fuente")
        ok, font = (r[0], r[1]) if isinstance(r[0], bool) else (r[1], r[0])   # el orden cambia según la versión
        if not ok:
            return
        cf = QTextCharFormat()
        cf.setFont(font, QTextCharFormat.FontPropertiesSpecifiedOnly)
        cf.setFontFamilies([font.family()])
        cf.setFontPointSize(font.pointSizeF())
        cf.setFontWeight(font.weight())
        cf.setFontItalic(font.italic())
        cf.setFontUnderline(font.underline())
        cf.setFontStrikeOut(font.strikeOut())
        self._merge(cf)

    def change_case(self, kind):
        ed = self.ed
        c = ed.textCursor()
        if not c.hasSelection():
            c.select(QTextCursor.WordUnderCursor)
        t = c.selectedText()
        if not t:
            return
        if kind == "upper":
            new = t.upper()
        elif kind == "lower":
            new = t.lower()
        elif kind == "title":
            new = re.sub(r"\w+", lambda m: m.group(0)[:1].upper() + m.group(0)[1:].lower(), t)
        else:
            low = t.lower()
            new = re.sub(r"(^\s*|[.!?¡¿]\s+|\u2029\s*)(\w)", lambda m: m.group(1) + m.group(2).upper(), low)
        start, end = c.selectionStart(), c.selectionEnd()
        c.beginEditBlock()
        # carácter a carácter, para conservar el formato de cada trozo
        for k, ch in enumerate(new):
            if ch != t[k]:
                cc = QTextCursor(ed.document())
                cc.setPosition(start + k)
                cc.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
                cc.insertText(ch, cc.charFormat())
        c.endEditBlock()
        c.setPosition(start)
        c.setPosition(end, QTextCursor.KeepAnchor)
        ed.setTextCursor(c)

    def clear_format(self):
        ed = self.ed
        c = ed.textCursor()
        c.beginEditBlock()
        if not c.hasSelection():
            c.select(QTextCursor.BlockUnderCursor)
        key = c.blockFormat().property(S.STYLE_PROP) or "normal"
        base = S.char_format_for(key, ed.document().defaultFont())
        c.setCharFormat(base)
        c.endEditBlock()
        ed.setCurrentCharFormat(base)
        ed.setFocus()

    # ================================================================ formato de párrafo
    def _blocks_merge(self, bf):
        ed = self.ed
        c = ed.textCursor()
        c.mergeBlockFormat(bf)
        ed.setFocus()

    def set_align(self, key):
        if self._syncing or not self.ed:
            return
        bf = QTextBlockFormat()
        bf.setAlignment(S.ALIGN[key])
        self._blocks_merge(bf)

    def set_line_spacing(self, v):
        bf = QTextBlockFormat()
        bf.setLineHeight(round(v * 100), S.LH_PROPORTIONAL)
        self._blocks_merge(bf)

    def list_toggle(self, style):
        if self._syncing or not self.ed:
            return
        self.ed.toggle_list(style)
        self._sync_format()
        self.ed.setFocus()

    def set_style(self, key):
        ed = self.ed
        if not ed or self._syncing:
            return
        c = ed.textCursor()
        S.apply_style(c, key, ed.document().defaultFont())
        ed.setTextCursor(c)
        if not c.hasSelection():     # lo que se escriba ahora, con el estilo nuevo
            ed.setCurrentCharFormat(S.char_format_for(key, ed.document().defaultFont()))
        self._sync_format()
        ed.setFocus()

    def paragraph_dialog(self):
        ed = self.ed
        bf = ed.textCursor().blockFormat()
        dlg = ParagraphDialog(self, bf, S.PX_PER_PT)
        if dlg.exec() != ParagraphDialog.Accepted:
            return
        cm = 96 / 2.54
        nb = QTextBlockFormat()
        nb.setLeftMargin(max(0.0, dlg.left.value() * cm))
        nb.setTextIndent(dlg.first.value() * cm)
        nb.setTopMargin(dlg.before.value() * S.PX_PER_PT)
        nb.setBottomMargin(dlg.after.value() * S.PX_PER_PT)
        nb.setLineHeight(round(dlg.line_value() * 100), S.LH_PROPORTIONAL)
        self._blocks_merge(nb)

    # ================================================================ insertar
    def insert_image(self):
        path, _ = QFileDialog.getOpenFileName(self, "Insertar imagen", self._last_dir("img_dir"),
                                              "Imágenes (*.png *.jpg *.jpeg *.gif *.bmp *.webp *.tif *.tiff)")
        if not path:
            return
        img = QImage(path)
        if img.isNull():
            QMessageBox.warning(self, APP, "No se pudo abrir la imagen.")
            return
        self.settings.setValue("img_dir", os.path.dirname(path))
        self.ed.insert_image(img)
        self.ed.setFocus()

    def image_size(self):
        ed = self.ed
        cc = ed._image_at_cursor()
        if cc is None:
            return
        if not cc.hasSelection():
            cc = QTextCursor(cc)
            cc.movePosition(QTextCursor.PreviousCharacter, QTextCursor.KeepAnchor)
        f = cc.charFormat().toImageFormat()
        w, h = f.width(), f.height()
        if w <= 0 or h <= 0:
            res = ed.document().resource(1, f.name())
            if res is not None and hasattr(res, "width"):
                w, h = res.width(), res.height()
        dlg = ImageSizeDialog(self, w or 100, h or 100)
        if dlg.exec() != ImageSizeDialog.Accepted:
            return
        cm = 96 / 2.54
        f.setWidth(dlg.w.value() * cm)
        f.setHeight(dlg.h.value() * cm)
        cc.setCharFormat(f)

    def insert_table(self):
        dlg = TableDialog(self)
        if dlg.exec() != TableDialog.Accepted:
            return
        ed = self.ed
        tf = QTextTableFormat()
        tf.setBorder(1)
        tf.setBorderStyle(QTextFrameFormat.BorderStyle.BorderStyle_Solid)
        tf.setBorderBrush(QColor("#000000"))
        tf.setBorderCollapse(True)
        tf.setCellPadding(5)
        tf.setCellSpacing(0)
        tf.setWidth(QTextLength(QTextLength.PercentageLength, 100))
        c = ed.textCursor()
        c.beginEditBlock()
        t = c.insertTable(dlg.rows.value(), dlg.cols.value(), tf)
        if dlg.header.isChecked():
            for col in range(t.columns()):
                cell = t.cellAt(0, col)
                cur = cell.firstCursorPosition()
                f = QTextCharFormat()
                f.setFontWeight(QFont.Bold)
                cur.setBlockCharFormat(f)
        c.endEditBlock()
        ed.setTextCursor(t.cellAt(0, 0).firstCursorPosition())
        ed.setFocus()

    def insert_link(self):
        ed = self.ed
        c = ed.textCursor()
        cf = c.charFormat()
        text = c.selectedText()
        url = cf.anchorHref() if cf.isAnchor() else ""
        dlg = LinkDialog(self, text, url)
        if dlg.exec() != LinkDialog.Accepted:
            return
        href = dlg.href()
        t = dlg.text.text() or href
        if not href:
            return
        f = QTextCharFormat(c.charFormat())
        f.setAnchor(True)
        f.setAnchorHref(href)
        f.setForeground(QColor("#0563c1"))
        f.setFontUnderline(True)
        c.beginEditBlock()
        c.insertText(t, f)
        plain = QTextCharFormat(f)
        plain.setAnchor(False)
        plain.setAnchorHref("")
        plain.clearForeground()
        plain.setFontUnderline(False)
        c.endEditBlock()
        ed.setCurrentCharFormat(plain)
        ed.setFocus()

    def insert_date(self):
        months = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
                  "noviembre", "diciembre"]
        d = QDate.currentDate()
        self.ed.insertPlainText(f"{d.day()} de {months[d.month() - 1]} de {d.year()}")

    def insert_rule(self):
        c = self.ed.textCursor()
        c.insertHtml("<hr/>")
        c.insertBlock(S.default_block_format())

    def paste_plain(self):
        t = QApplication.clipboard().text()
        if t:
            self.ed.insertPlainText(t)

    # ================================================================ buscar y ortografía
    def show_find(self, replace):
        if self.find_dlg is None:
            self.find_dlg = FindDialog(self, lambda: self.ed)
        c = self.ed.textCursor()
        if c.hasSelection() and "\u2029" not in c.selectedText():
            self.find_dlg.find.setText(c.selectedText())
        self.find_dlg.show()
        self.find_dlg.raise_()
        (self.find_dlg.repl if replace and self.find_dlg.find.text() else self.find_dlg.find).setFocus()
        self.find_dlg.find.selectAll()

    def toggle_spell(self, on):
        self.spell_on = on
        self.settings.setValue("spell", on)
        for v in self.views():
            h = v.ed.highlighter
            if h:
                h.enabled = on
                h.rehighlight()
        self._update_counts()

    def next_error(self):
        ed = self.ed
        if not self.speller:
            QMessageBox.information(self, APP, "El corrector de Windows no está disponible en este equipo"
                                    + (f":\n{spell.error()}" if spell.error() else "."))
            return
        c = ed.textCursor()
        start_block = c.block()
        start_pos = c.selectionEnd() - start_block.position()
        b = start_block
        wrapped = False
        while True:
            text = b.text().replace("￼", " ")
            for e in self.speller.check(text):
                if b == start_block and not wrapped and e.start < start_pos:
                    continue
                if b == start_block and wrapped and e.start >= start_pos:
                    break
                nc = QTextCursor(b)
                nc.setPosition(b.position() + e.start)
                nc.setPosition(b.position() + e.start + e.length, QTextCursor.KeepAnchor)
                ed.setTextCursor(nc)
                ed.ensureCursorVisible()
                word = text[e.start:e.start + e.length]
                sug = [e.replacement] if e.replacement else self.speller.suggest(word, 4)
                self.statusBar().showMessage(f"«{word}»: " + (", ".join(sug) if sug else "sin sugerencias")
                                             + "   (clic derecho para corregir)", 8000)
                return
            if wrapped and b == start_block:
                break
            b = b.next()
            if not b.isValid():
                if wrapped:
                    break
                wrapped = True
                b = ed.document().begin()
        QMessageBox.information(self, APP, "No se han encontrado faltas de ortografía.")

    def word_count(self):
        ed = self.ed
        c = ed.textCursor()
        text = c.selectedText() if c.hasSelection() else ed.document().toPlainText()
        words = len(re.findall(r"\w+", text))
        chars = len(text.replace("\u2029", "").replace("\n", ""))
        nospace = len(re.sub(r"\s", "", text.replace("\u2029", "")))
        paras = len([p for p in re.split(r"[\u2029\n]", text) if p.strip()])
        where = "en la selección" if c.hasSelection() else "en el documento"
        QMessageBox.information(self, "Contar palabras",
                                f"<b>Recuento {where}</b><table cellpadding='3'>"
                                f"<tr><td>Páginas</td><td align='right'>{ed.page_count()}</td></tr>"
                                f"<tr><td>Palabras</td><td align='right'>{words:,}</td></tr>"
                                f"<tr><td>Caracteres (sin espacios)</td><td align='right'>{nospace:,}</td></tr>"
                                f"<tr><td>Caracteres (con espacios)</td><td align='right'>{chars:,}</td></tr>"
                                f"<tr><td>Párrafos</td><td align='right'>{paras:,}</td></tr></table>"
                                .replace(",", "."))

    # ================================================================ página, PDF e impresión
    def page_setup(self):
        v = self.view
        dlg = PageSetupDialog(self, v.page)
        if dlg.exec() != PageSetupDialog.Accepted:
            return
        new = dlg.result_page(v.page)
        if dict(new) == dict(v.page):
            return
        v.ed.page = new
        v.ed.apply_page()
        v.doc.setModified(True)
        self._update_counts()

    def export_pdf(self):
        v = self.view
        base = os.path.splitext(v.path)[0] if v.path else os.path.join(self._last_dir(), os.path.splitext(v.name)[0])
        path, _ = QFileDialog.getSaveFileName(self, "Exportar a PDF", base + ".pdf", "PDF (*.pdf)")
        if not path:
            return
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            n = fileio.export_pdf(v.doc, v.page, path, os.path.splitext(v.name)[0])
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP, f"No se pudo exportar a PDF:\n{e}")
            return
        QApplication.restoreOverrideCursor()
        self.statusBar().showMessage(f"PDF guardado ({n} páginas): {path}", 8000)
        box = QMessageBox(self)
        box.setWindowTitle(APP)
        box.setIcon(QMessageBox.Information)
        box.setText(f"PDF guardado ({n} {'página' if n == 1 else 'páginas'}).")
        b_open = box.addButton("Abrir el PDF", QMessageBox.AcceptRole)
        box.addButton("Cerrar", QMessageBox.RejectRole)
        theme.fit_buttons(box)
        box.exec()
        if box.clickedButton() == b_open:
            os.startfile(path)

    def print_doc(self):
        """Cuadro de impresión de Windows con la vista previa de las páginas (winprint)."""
        from . import winprint
        v = self.view
        cache = {}

        class Pages:
            @staticmethod
            def count():
                if "n" not in cache:
                    cache["n"] = fileio.page_count(v.doc, v.page)
                return cache["n"]

            @staticmethod
            def page(i, dpi):
                return fileio.page_image(v.doc, v.page, i, dpi), (v.page["w"] / 25.4, v.page["h"] / 25.4)

        try:
            sent = winprint.print_pages(self, v.name, Pages(), landscape=v.page["w"] > v.page["h"])
        except winprint.Unsupported:
            return self._print_qt()
        except Exception as e:
            QMessageBox.warning(self, APP, f"No se pudo imprimir:\n{e}")
            return
        if sent:
            self.statusBar().showMessage("Enviado a la impresora.", 5000)

    def _print_qt(self):
        """Impresión de Qt (Windows sin el cuadro moderno)."""
        from PySide6.QtPrintSupport import QPrinter, QPrintPreviewDialog
        v = self.view
        pr = QPrinter(QPrinter.HighResolution)
        pr.setFullPage(True)
        pr.setPageLayout(fileio.page_layout(v.page))
        pr.setDocName(v.name)
        dlg = QPrintPreviewDialog(pr, self)
        dlg.setWindowTitle(f"{APP} - Vista previa de impresión")
        dlg.resize(max(900, self.width() * 3 // 4), max(700, self.height() * 9 // 10))
        dlg.paintRequested.connect(lambda p: self._paint_pages(v, p))
        if dlg.exec():                   # la vista previa se cierra aceptada al imprimir
            self.statusBar().showMessage("Enviado a la impresora.", 5000)

    def _paint_pages(self, v, pr):
        from PySide6.QtPrintSupport import QPrinter
        pages = None
        if pr.printRange() == QPrinter.PageRange:
            n = v.ed.page_count()
            pages = list(range(max(0, pr.fromPage() - 1), min(n, pr.toPage())))
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            fileio.render_pages(v.doc, v.page, pr, pages=pages)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP, f"No se pudo imprimir:\n{e}")
            return
        QApplication.restoreOverrideCursor()

    # ================================================================ abrir, nuevo y guardar
    def _last_dir(self, key="last_dir"):
        d = self.settings.value(key, "") or self.settings.value("last_dir", "")
        if d and os.path.isdir(d):
            return d
        docs = os.path.join(os.path.expanduser("~"), "Documents")
        return docs if os.path.isdir(docs) else os.path.expanduser("~")

    def new_doc(self):
        return self.add_view(fileio.new_document(), Page())

    def open_dialog(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "Abrir documento", self._last_dir(), fileio.OPEN_FILTER)
        for p in paths:
            self.open_path(p)

    def open_path(self, path):
        path = os.path.abspath(path)
        for v in self.views():
            if v.path and os.path.abspath(v.path) == path:
                self.tabs.setCurrentWidget(v)
                return v
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            doc, page, warnings = fileio.open_file(path)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP, f"No se pudo abrir «{os.path.basename(path)}»:\n{e}")
            return None
        QApplication.restoreOverrideCursor()
        # si la única pestaña es un documento nuevo sin tocar, se sustituye
        cur = self.view
        if cur and self.tabs.count() == 1 and cur.path is None and not cur.doc.isModified() \
                and not cur.doc.toPlainText().strip():
            self._remove_view(cur)
        self.settings.setValue("last_dir", os.path.dirname(path))
        self.add_recent(path)
        return self.add_view(doc, page, path, os.path.basename(path), warnings)

    def save(self):
        v = self.view
        if not v:
            return False
        if not v.path:
            return self.save_as()
        ext = os.path.splitext(v.path)[1].lower()
        if ext not in (".docx", ".odt", ".html", ".htm", ".md", ".txt"):
            return self.save_as()
        if ext in (".txt", ".md") and self._has_rich(v.doc):
            box = QMessageBox(self)
            box.setWindowTitle(APP)
            box.setIcon(QMessageBox.Question)
            box.setText(f"<b>El formato {ext[1:].upper()} no guarda todo el formato</b> (colores, tablas, imágenes…).")
            box.setInformativeText("Puedes guardarlo como documento de Word para no perder nada.")
            b_docx = box.addButton("Guardar como Word…", QMessageBox.AcceptRole)
            b_keep = box.addButton(f"Guardar en {ext[1:].upper()}", QMessageBox.DestructiveRole)
            box.addButton("Cancelar", QMessageBox.RejectRole)
            box.setDefaultButton(b_docx)
            theme.fit_buttons(box)
            box.exec()
            if box.clickedButton() == b_docx:
                return self.save_as(os.path.splitext(v.path)[0] + ".docx")
            if box.clickedButton() != b_keep:
                return False
        return self._save_to(v, v.path)

    @staticmethod
    def _has_rich(doc):
        if doc.rootFrame().childFrames():
            return True
        b = doc.begin()
        while b.isValid():
            it = b.begin()
            while not it.atEnd():
                f = it.fragment().charFormat()
                if f.isImageFormat() or f.hasProperty(QTextFormat.ForegroundBrush) or f.fontUnderline() \
                        or f.fontPointSize() not in (0, doc.defaultFont().pointSizeF()):
                    return True
                it += 1
            b = b.next()
        return False

    def save_as(self, suggested=None):
        v = self.view
        if not v:
            return False
        if suggested is None:
            base = os.path.splitext(v.path)[0] if v.path else os.path.join(self._last_dir(), self._title_guess(v))
            ext = os.path.splitext(v.path)[1].lower() if v.path else ".docx"
            if ext in (".txt", ".md") and self._has_rich(v.doc):
                ext = ".docx"
            suggested = base + (ext if ext in (".docx", ".odt", ".txt", ".md", ".html") else ".docx")
        filters = fileio.SAVE_FILTERS
        sel_ext = os.path.splitext(suggested)[1].lower()
        sel = next((f for f in filters if f"*{sel_ext}" in f), filters[0])
        path, chosen = QFileDialog.getSaveFileName(self, "Guardar como", suggested, ";;".join(filters), sel)
        if not path:
            return False
        ext = os.path.splitext(path)[1].lower()
        if ext not in (".docx", ".odt", ".txt", ".md", ".html", ".htm"):
            ext = "." + chosen.split("*.")[1].split()[0].rstrip(")")
            path += ext
        if not self._save_to(v, path):
            return False
        v.path = path
        v.name = os.path.basename(path)
        v.info.hide()
        self.settings.setValue("last_dir", os.path.dirname(path))
        self.add_recent(path)
        self.tabs.setTabToolTip(self.tabs.indexOf(v), path)
        self._doc_state(v)
        return True

    @staticmethod
    def _title_guess(v):
        """Nombre propuesto: el comienzo del primer párrafo con texto (como Word)."""
        for line in v.doc.toPlainText().splitlines():
            line = re.sub(r'[\\/:*?"<>|￼]', "", line).strip()
            if line:
                return line[:40].strip()
        return v.name

    def _save_to(self, v, path):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            fileio.save_file(v.doc, v.page, path)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP, f"No se pudo guardar:\n{e}")
            return False
        QApplication.restoreOverrideCursor()
        v.doc.setModified(False)
        self._drop_recovery(v)
        self.statusBar().showMessage(f"Guardado: {path}", 5000)
        return True

    def maybe_save(self, v):
        if not v.doc.isModified():
            return True
        self.tabs.setCurrentWidget(v)
        box = QMessageBox(self)
        box.setWindowTitle(APP)
        box.setIcon(QMessageBox.Question)
        box.setText(f"¿Guardar los cambios de «{v.name}»?")
        b_save = box.addButton("Guardar", QMessageBox.AcceptRole)
        b_no = box.addButton("No guardar", QMessageBox.DestructiveRole)
        box.addButton("Cancelar", QMessageBox.RejectRole)
        box.setDefaultButton(b_save)
        theme.fit_buttons(box)
        box.exec()
        if box.clickedButton() == b_save:
            return self.save()
        return box.clickedButton() == b_no

    def _remove_view(self, v):
        self._drop_recovery(v)
        self.tabs.removeTab(self.tabs.indexOf(v))
        v.deleteLater()

    def close_tab(self, i):
        if i < 0:
            return
        v = self.tabs.widget(i)
        if not self.maybe_save(v):
            return
        self._remove_view(v)

    def closeEvent(self, e):
        for v in self.views():
            if not self.maybe_save(v):
                e.ignore()
                return
        for v in self.views():
            self._drop_recovery(v)
        self.settings.setValue("window/state", self.saveState())
        self.stop_reading()
        if self.find_dlg:
            self.find_dlg.close()
        e.accept()

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            if u.isLocalFile() and os.path.isfile(u.toLocalFile()):
                self.open_path(u.toLocalFile())

    # ================================================================ recuperación
    def autosave(self):
        folder = recovery_dir()
        for v in self.views():
            if not v.doc.isModified():
                continue
            try:
                os.makedirs(folder, exist_ok=True)
                data = fileio.docxio.write_docx(v.doc, v.page)
                with open(os.path.join(folder, v.rid + ".docx.tmp"), "wb") as f:
                    f.write(data)
                os.replace(os.path.join(folder, v.rid + ".docx.tmp"), os.path.join(folder, v.rid + ".docx"))
                with open(os.path.join(folder, v.rid + ".json"), "w", encoding="utf-8") as f:
                    json.dump({"path": v.path, "name": v.name}, f)
            except Exception:
                pass

    def _drop_recovery(self, v):
        for ext in (".docx", ".json"):
            try:
                os.remove(os.path.join(recovery_dir(), v.rid + ext))
            except OSError:
                pass

    def offer_recovery(self):
        folder = recovery_dir()
        if not os.path.isdir(folder):
            return
        mine = {v.rid for v in self.views()}
        items = []
        for fn in sorted(os.listdir(folder)):
            if fn.endswith(".docx") and fn[:-5] not in mine:
                rid = fn[:-5]
                meta = {}
                try:
                    with open(os.path.join(folder, rid + ".json"), encoding="utf-8") as f:
                        meta = json.load(f)
                except Exception:
                    pass
                items.append((rid, meta))
        if not items:
            return
        names = "\n".join("• " + (m.get("name") or "Documento sin guardar") for _, m in items)
        box = QMessageBox(self)
        box.setWindowTitle(APP)
        box.setIcon(QMessageBox.Question)
        box.setText("<b>TextoFácil se cerró sin guardar algunos documentos.</b>")
        box.setInformativeText(f"Se puede recuperar la última copia automática (de hace un minuto como mucho):\n\n"
                               f"{names}")
        b_yes = box.addButton("Recuperar", QMessageBox.AcceptRole)
        b_no = box.addButton("Descartar", QMessageBox.DestructiveRole)
        box.addButton("Ahora no", QMessageBox.RejectRole)
        box.setDefaultButton(b_yes)
        theme.fit_buttons(box)
        box.exec()
        if box.clickedButton() == b_no:
            for rid, _ in items:
                for ext in (".docx", ".json"):
                    try:
                        os.remove(os.path.join(folder, rid + ext))
                    except OSError:
                        pass
            return
        if box.clickedButton() != b_yes:
            return
        for rid, meta in items:
            try:
                with open(os.path.join(folder, rid + ".docx"), "rb") as f:
                    doc, page, _w = fileio.docxio.read_docx(f.read())
            except Exception:
                continue
            name = (meta.get("name") or "Documento") + " (recuperado)"
            v = self.add_view(doc, page, meta.get("path"), name)
            v.rid = rid
            v.doc.setModified(True)
            self._doc_state(v)
            v.show_info("Documento recuperado de la copia automática. Revisa que esté todo y guárdalo.", self.pal)

    # ================================================================ navegación e índice
    def _build_nav(self):
        self.nav_dock = QDockWidget("Navegación", self)
        self.nav_dock.setObjectName("nav")
        self.nav_dock.setFeatures(QDockWidget.DockWidgetClosable | QDockWidget.DockWidgetMovable)
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(6, 6, 6, 6)
        self.nav_tree = QTreeWidget()
        self.nav_tree.setHeaderHidden(True)
        self.nav_tree.itemClicked.connect(self._nav_go)
        self.nav_tree.itemActivated.connect(self._nav_go)
        lay.addWidget(self.nav_tree, 1)
        self.nav_empty = QLabel("Los títulos del documento aparecen aquí.\nUsa los estilos «Título 1», «Título 2» "
                                "y «Título 3» (Ctrl+1, Ctrl+2, Ctrl+3) para que salgan.")
        self.nav_empty.setWordWrap(True)
        self.nav_empty.setObjectName("muted")
        lay.addWidget(self.nav_empty)
        self.nav_dock.setWidget(w)
        self.nav_dock.setMinimumWidth(220)
        self.addDockWidget(Qt.LeftDockWidgetArea, self.nav_dock)
        self.nav_dock.hide()
        self.nav_dock.visibilityChanged.connect(lambda on: on and self.refresh_nav())

    @staticmethod
    def headings(doc, levels=(1, 2, 3), with_title=False):
        """[(nivel, texto, bloque)] de los títulos del documento."""
        out = []
        b = doc.begin()
        while b.isValid():
            bf = b.blockFormat()
            key = bf.property(S.STYLE_PROP)
            lvl = bf.headingLevel()
            if with_title and key == "title":
                lvl = 0
            text = b.text().replace("\ufffc", "").strip()
            if text and not bf.property(S.TOC_PROP) and ((lvl in levels) or (with_title and key == "title")):
                out.append((lvl, text, b))
            b = b.next()
        return out

    def refresh_nav(self):
        if not self.nav_dock.isVisible():
            return
        self.nav_tree.clear()
        ed = self.ed
        hs = self.headings(ed.document(), with_title=True) if ed else []
        stack = []
        for lvl, text, b in hs:
            while stack and stack[-1][0] >= lvl:
                stack.pop()
            it = QTreeWidgetItem([text])
            it.setData(0, Qt.UserRole, b.blockNumber())
            it.setToolTip(0, text)
            if lvl <= 1:
                f = it.font(0)
                f.setBold(True)
                it.setFont(0, f)
            (stack[-1][1].addChild(it) if stack else self.nav_tree.addTopLevelItem(it))
            stack.append((lvl, it))
        self.nav_tree.expandAll()
        self.nav_tree.setVisible(bool(hs))
        self.nav_empty.setVisible(not hs)

    def _nav_go(self, item, _col=0):
        ed = self.ed
        if not ed:
            return
        b = ed.document().findBlockByNumber(item.data(0, Qt.UserRole))
        if b.isValid():
            ed.scroll_to_block(b)

    def _page_of(self, ed, block):
        _, ph = ed.page_px()
        y = ed.document().documentLayout().blockBoundingRect(block).top()
        return int(y // ph) + 1

    def _toc_block_format(self, ed, lvl):
        bf = S.default_block_format()
        bf.setProperty(S.TOC_PROP, lvl)
        bf.setBottomMargin(4 * S.PX_PER_PT)
        bf.setLeftMargin((lvl - 1) * 18)
        pw, _ = ed.page_px()
        t, r, b_, l = ed.page["margins"]
        width = pw - (l + r) * headfoot.MM - 2 - (lvl - 1) * 18    # la tabulación cuenta desde la sangría
        from PySide6.QtGui import QTextOption
        bf.setTabPositions([QTextOption.Tab(width, QTextOption.RightTab)])
        return bf

    def _write_toc(self, ed, c, hs):
        base = ed.document().defaultFont()
        for k, (lvl, text, _b) in enumerate(hs):
            if k:
                c.insertBlock()
            c.setBlockFormat(self._toc_block_format(ed, lvl))
            cf = S.char_format_for("normal", base)
            if lvl == 1:
                cf.setFontWeight(QFont.DemiBold)
            c.setBlockCharFormat(cf)
            c.insertText(f"{text}\t0", cf)

    def _fix_toc_numbers(self, ed):
        """Pone en cada línea del índice la página de su título (después de colocar el índice)."""
        doc = ed.document()
        hs = self.headings(doc)
        toc = []
        b = doc.begin()
        while b.isValid():
            if b.blockFormat().property(S.TOC_PROP):
                toc.append(b)
            b = b.next()
        for _ in range(2):          # dos pasadas: el propio índice puede mover páginas
            for tb, (_l, _t, hb) in zip(toc, hs):
                txt = tb.text()
                i = txt.rfind("\t")
                if i < 0:
                    continue
                num = str(self._page_of(ed, hb))
                if txt[i + 1:] == num:
                    continue
                c = QTextCursor(tb)
                c.setPosition(tb.position() + i + 1)
                c.setPosition(tb.position() + len(txt), QTextCursor.KeepAnchor)
                c.insertText(num, c.charFormat())

    def insert_toc(self):
        ed = self.ed
        hs = self.headings(ed.document())
        if not hs:
            QMessageBox.information(self, APP, "El documento no tiene títulos. Pon los títulos con los estilos "
                                               "«Título 1», «Título 2» o «Título 3» y vuelve a probar.")
            return
        if self._find_toc(ed.document()):
            self.update_toc()
            return
        c = ed.textCursor()
        c.clearSelection()
        c.beginEditBlock()
        if c.block().text().strip():
            c.movePosition(QTextCursor.EndOfBlock)
            c.insertBlock(S.default_block_format())
        S.apply_style(c, "normal", ed.document().defaultFont())
        cf = S.char_format_for("normal", ed.document().defaultFont())
        cf.setFontPointSize(16)
        cf.setForeground(QColor("#2f5496"))
        c.insertText("Índice", cf)
        c.insertBlock(S.default_block_format())
        self._write_toc(ed, c, hs)
        c.insertBlock(S.default_block_format())
        c.setBlockCharFormat(S.char_format_for("normal", ed.document().defaultFont()))
        c.endEditBlock()
        c.joinPreviousEditBlock()
        self._fix_toc_numbers(ed)
        c.endEditBlock()
        ed.setTextCursor(c)
        self.statusBar().showMessage("Índice insertado. Si cambias los títulos, usa Herramientas › Actualizar "
                                     "índice.", 8000)

    @staticmethod
    def _find_toc(doc):
        """(primer bloque, último bloque) del índice, o None."""
        b = doc.begin()
        first = last = None
        while b.isValid():
            if b.blockFormat().property(S.TOC_PROP):
                if first is None:
                    first = b
                last = b
            elif first is not None:
                break
            b = b.next()
        return (first, last) if first is not None else None

    def update_toc(self):
        ed = self.ed
        doc = ed.document()
        rng = self._find_toc(doc)
        if not rng:
            self.insert_toc()
            return
        hs = self.headings(doc)
        first, last = rng
        c = QTextCursor(doc)
        c.beginEditBlock()
        c.setPosition(first.position())
        c.setPosition(last.position() + last.length() - 1, QTextCursor.KeepAnchor)
        c.removeSelectedText()
        if hs:
            self._write_toc(ed, c, hs)
        c.endEditBlock()
        c.joinPreviousEditBlock()
        self._fix_toc_numbers(ed)
        c.endEditBlock()
        self.statusBar().showMessage("Índice actualizado.", 5000)

    # ================================================================ encabezado, propiedades y plantillas
    def header_footer(self, focus="header"):
        v = self.view
        if not v:
            return
        title = (v.page.get("props") or {}).get("title") or os.path.splitext(v.name)[0]
        head, foot = headfoot.effective(v.page)
        dlg = HeaderFooterDialog(self, head, foot, title, focus)
        if dlg.exec() != HeaderFooterDialog.Accepted:
            return
        head, foot = dlg.values()
        new = Page(**v.page)
        new["header"], new["footer"] = head, foot
        new["page_numbers"] = False
        if foot[1].strip() == "{p}" and not foot[0].strip() and not foot[2].strip():
            new["page_numbers"], new["footer"] = True, ["", "", ""]
        if dict(new) == dict(v.page):
            return
        v.ed.page = new
        v.ed.viewport().update()
        v.doc.setModified(True)

    def doc_properties(self):
        v = self.view
        words = len(re.findall(r"\w+", v.doc.toPlainText()))
        info = [("Archivo", v.path or "(sin guardar)"), ("Páginas", str(v.ed.page_count())),
                ("Palabras", f"{words:,}".replace(",", "."))]
        dlg = PropertiesDialog(self, v.page.get("props") or {}, info)
        if dlg.exec() != PropertiesDialog.Accepted:
            return
        props = dlg.values()
        if props != (v.page.get("props") or {}):
            new = Page(**v.page)
            new["props"] = props
            v.ed.page = new
            v.doc.setModified(True)

    def new_from_template(self):
        dlg = TemplateDialog(self, templates.TEMPLATES)
        if dlg.exec() != TemplateDialog.Accepted or not dlg.key():
            return None
        built = templates.build(dlg.key())
        if not built:
            return None
        doc, page = built
        name = next(n for k, n, _d in templates.TEMPLATES if k == dlg.key())
        cur = self.view
        if cur and self.tabs.count() == 1 and cur.path is None and not cur.doc.isModified() \
                and not cur.doc.toPlainText().strip():
            self._remove_view(cur)
        v = self.add_view(doc, page, None, name)
        b = doc.begin()
        while b.isValid() and b.text() != templates.TOC_MARK:
            b = b.next()
        if b.isValid():           # la plantilla lleva el índice ya hecho
            c = QTextCursor(b)
            c.movePosition(QTextCursor.EndOfBlock, QTextCursor.KeepAnchor)
            c.removeSelectedText()
            v.ed.setTextCursor(c)
            self.insert_toc()
            doc.clearUndoRedoStacks()
            doc.setModified(False)
            v.ed.setTextCursor(QTextCursor(doc))
        return v

    # ================================================================ copiar formato, ordenar y autocorrección
    def toggle_painter(self, on):
        ed = self.ed
        if not ed:
            return
        if on:
            c = ed.textCursor()
            cf = c.charFormat()
            if not c.hasSelection() and c.atBlockStart() and c.block().length() > 1:
                nc = QTextCursor(c)
                nc.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
                cf = nc.charFormat()
            ed.start_painter(cf)
            self.statusBar().showMessage("Selecciona el texto al que quieres dar este formato (Esc para cancelar).",
                                         6000)
        else:
            ed.paint_fmt = None
            ed.viewport().setCursor(Qt.IBeamCursor)
        ed.setFocus()

    def toggle_autocorrect(self, on):
        self.auto_on = on
        self.settings.setValue("autocorrect", on)
        for v in self.views():
            v.ed.autocorrect = on

    def sort_paragraphs(self, reverse):
        ed = self.ed
        doc = ed.document()
        c = ed.textCursor()
        b1, b2 = doc.findBlock(c.selectionStart()), doc.findBlock(c.selectionEnd())
        if not c.hasSelection() or b1 == b2:
            QMessageBox.information(self, APP, "Selecciona los párrafos que quieres ordenar.")
            return
        blocks = []
        b = b1
        while b.isValid():
            if QTextCursor(b).currentTable():
                QMessageBox.information(self, APP, "Para ordenar, la selección no puede incluir tablas.")
                return
            blocks.append(b)
            if b == b2:
                break
            b = b.next()
        if c.selectionEnd() == b2.position() and len(blocks) > 1:
            blocks.pop()          # la selección acaba al principio del último: ese no cuenta
        from PySide6.QtGui import QTextDocumentFragment
        items = []
        for b in blocks:
            sc = QTextCursor(b)
            sc.movePosition(QTextCursor.EndOfBlock, QTextCursor.KeepAnchor)
            key = unicodedata.normalize("NFD", b.text()).encode("ascii", "ignore").decode().casefold().strip()
            items.append((key, QTextDocumentFragment(sc), b.blockFormat(), b.charFormat()))
        order = sorted(items, key=lambda x: x[0], reverse=reverse)
        first_num = blocks[0].blockNumber()
        c.beginEditBlock()
        for i, (_k, frag, bf, cf) in enumerate(order):
            tb = doc.findBlockByNumber(first_num + i)
            sc = QTextCursor(tb)
            sc.movePosition(QTextCursor.EndOfBlock, QTextCursor.KeepAnchor)
            sc.removeSelectedText()
            sc.setBlockFormat(bf)
            sc.setBlockCharFormat(cf)
            sc.insertFragment(frag)
        c.endEditBlock()
        self.statusBar().showMessage(f"{len(order)} párrafos ordenados.", 5000)

    # ================================================================ voz y pantalla completa
    def read_aloud(self):
        ed = self.ed
        c = ed.textCursor()
        if c.hasSelection():
            text = c.selectedText()
        else:
            text = ed.document().toPlainText()[c.position():]
        text = text.replace("\u2029", "\n").replace("\u2028", "\n").replace("\ufffc", " ").strip()
        if not text:
            self.statusBar().showMessage("No hay texto que leer desde el cursor.", 5000)
            return
        if not speech.speak(text):
            QMessageBox.information(self, APP, "No se ha encontrado ninguna voz de Windows para leer en voz alta"
                                    + (f":\n{speech.error()}" if speech.error() else "."))
            return
        self.statusBar().showMessage(f"Leyendo con la voz «{speech.voice_name()}»… (Herramientas › Detener la "
                                     "lectura)", 8000)

    def stop_reading(self):
        speech.stop()

    def dictate(self):
        ed = self.ed
        ed.setFocus()

        def press():
            try:
                import ctypes
                u = ctypes.windll.user32
                u.keybd_event(0x5B, 0, 0, 0)
                u.keybd_event(0x48, 0, 0, 0)
                u.keybd_event(0x48, 0, 2, 0)
                u.keybd_event(0x5B, 0, 2, 0)
            except Exception:
                QMessageBox.information(self, APP, "Pulsa Windows + H para dictar.")
        QTimer.singleShot(150, press)
        self.statusBar().showMessage("Dictado de Windows: habla y el texto aparecerá donde está el cursor.", 8000)

    def toggle_fullscreen(self, on):
        if on == self.isFullScreen():
            self.a_full.setChecked(on)
            return
        self._full_state = getattr(self, "_full_state", None)
        if on:
            self._full_state = (self.isMaximized(), [tb.isVisible() for tb in self.findChildren(QToolBar)])
            for tb in self.findChildren(QToolBar):
                tb.hide()
            self.menuBar().hide()
            self.showFullScreen()
            self.statusBar().showMessage("Pantalla completa: pulsa F11 o Esc para salir.", 6000)
        else:
            self.menuBar().show()
            vis = self._full_state[1] if self._full_state else []
            for tb, was in zip(self.findChildren(QToolBar), vis or [True] * 99):
                tb.setVisible(was)
            if self._full_state and self._full_state[0]:
                self.showMaximized()
            else:
                self.showNormal()
        self._esc.setEnabled(on)
        self.a_full.setChecked(on)

    # ================================================================ ayuda
    def show_shortcuts(self):
        rows = [("Formato", ""), ("Negrita / cursiva / subrayado", "Ctrl+B / Ctrl+I / Ctrl+U"),
                ("Aumentar / reducir tamaño", "Ctrl+]  /  Ctrl+["), ("Borrar formato", "Ctrl+Espacio"),
                ("Normal / Título 1 / 2 / 3", "Ctrl+0 / Ctrl+1 / Ctrl+2 / Ctrl+3"),
                ("Izquierda / centrar / derecha / justificar", "Ctrl+L / Ctrl+E / Ctrl+R / Ctrl+J"),
                ("Viñetas", "Ctrl+Mayús+L"), ("Subir o bajar nivel de la lista", "Tab  /  Mayús+Tab"),
                ("", ""), ("Insertar", ""), ("Salto de página", "Ctrl+Intro"), ("Salto de línea", "Mayús+Intro"),
                ("Enlace", "Ctrl+K"), ("Abrir un enlace", "Ctrl + clic"),
                ("", ""), ("Documento", ""), ("Buscar / reemplazar", "Ctrl+F  /  Ctrl+H"),
                ("Siguiente falta de ortografía", "F7"), ("Pegar sin formato", "Ctrl+Mayús+V"),
                ("Exportar a PDF", "Ctrl+Mayús+E"), ("Imprimir", "Ctrl+P"),
                ("", ""), ("Herramientas", ""), ("Copiar formato", "Ctrl+Mayús+C"),
                ("Leer en voz alta", "Ctrl+Mayús+Espacio"), ("Nuevo desde plantilla", "Ctrl+Mayús+N"),
                ("Pantalla completa", "F11"), ("Encabezado y pie", "doble clic en el margen de arriba o de abajo")]
        html = "<table cellspacing='0' cellpadding='3'>"
        for a, b in rows:
            if a and not b:
                html += f"<tr><td colspan='2'><b>{a}</b></td></tr>"
            elif a:
                html += f"<tr><td>{a}</td><td style='padding-left:24px'>{b}</td></tr>"
            else:
                html += "<tr><td>&nbsp;</td></tr>"
        html += "</table>"
        QMessageBox.information(self, "Atajos de teclado", html)

    def about(self):
        QMessageBox.about(self, f"Acerca de {APP}",
                          f"<h3>{APP}</h3><p>Versión {__version__}<br>© 2026 {__publisher__}</p>"
                          "<p>Procesador de textos.<br>Abre y guarda documentos de Word (.docx), y guarda también "
                          "en OpenDocument, texto, Markdown, página web y PDF.</p>")

    # ================================================================ actualizaciones
    def check_updates(self, manual=False):
        from . import updater

        def done(info, err):
            if err:
                if manual:
                    QMessageBox.warning(self, APP, f"No se pudo comprobar si hay actualizaciones:\n{err}")
                return
            if not info or not updater.is_newer(info["version"]):
                if manual:
                    QMessageBox.information(self, APP, f"Tienes la última versión ({__version__}).")
                return
            if not manual and self.settings.value("update/skipped", "") == info["version"]:
                return
            self._offer_update(info)
        if manual:
            self.statusBar().showMessage("Buscando actualizaciones…", 4000)
        self._upd_thread = updater.check_async(self, done)

    def _offer_update(self, info):
        from . import updater
        box = QMessageBox(self)
        box.setWindowTitle("Actualización disponible")
        box.setIcon(QMessageBox.Information)
        box.setText(f"<b>Hay una versión nueva de {APP}: {info['version']}</b><br>Tienes la {__version__}.")
        if info["notes"]:
            box.setInformativeText("Novedades:\n" + info["notes"][:1200])
        can = updater.can_self_update() and info["url"]
        b_now = box.addButton("Actualizar ahora" if can else "Abrir la página de descarga", QMessageBox.AcceptRole)
        b_skip = box.addButton("Saltar esta versión", QMessageBox.DestructiveRole)
        box.addButton("Más tarde", QMessageBox.RejectRole)
        box.setDefaultButton(b_now)
        theme.fit_buttons(box)
        if self.isMinimized():
            self.showNormal()
        self.raise_()
        self.activateWindow()
        box.exec()
        if box.clickedButton() == b_skip:
            self.settings.setValue("update/skipped", info["version"])
            return
        if box.clickedButton() != b_now:
            return
        if not can:
            import webbrowser
            webbrowser.open(info["page"])
            return
        for v in self.views():
            if not self.maybe_save(v):
                return
        prog = QProgressDialog("Descargando la actualización…", "Cancelar", 0, 100, self)
        prog.setWindowTitle(APP)
        prog.setWindowModality(Qt.WindowModal)
        prog.setMinimumDuration(0)

        def progress(done, total):
            if total:
                prog.setValue(int(done * 100 / total))
                prog.setLabelText(f"Descargando la actualización… {done / 1048576:.0f} de {total / 1048576:.0f} MB")
            QApplication.processEvents()
        try:
            path = updater.download(info["url"], info["name"], progress, prog.wasCanceled)
        except Exception as e:
            prog.close()
            if "cancel" not in str(e).lower():
                QMessageBox.warning(self, APP, f"No se pudo descargar la actualización:\n{e}")
            return
        prog.close()
        updater.run_installer(path)
        for v in self.views():
            v.doc.setModified(False)
            self._drop_recovery(v)
        QApplication.quit()

