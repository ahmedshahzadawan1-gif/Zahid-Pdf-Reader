"""Zahid Pdf Reader - main window (loaded by main.py after the splash screen is visible)."""
import os, sys, threading
import fitz
from PySide6.QtCore import Qt, QSize, QVariantAnimation, QEasingCurve, QTimer, QThread, Signal, QSettings
from PySide6.QtGui import QIcon, QKeySequence, QAction, QColor, QPixmap, QShortcut
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
                               QToolButton, QFrame, QStackedWidget, QScrollArea, QSpinBox, QComboBox, QLineEdit,
                               QFileDialog, QMessageBox, QInputDialog, QSplitter, QListWidget, QListWidgetItem,
                               QButtonGroup, QStatusBar, QMenu, QColorDialog, QGridLayout, QSizePolicy)
import qtawesome as qta
import hashlib
import converters as cv
from pdfview import PageView
from tools import TOOLS, TOOL_BY_ID, ConvertPage, ic

APP = "Zahid Pdf Reader"


def res(rel):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)


QSS = """
* { font-family: 'Segoe UI', 'Inter', 'Noto Sans', Arial; font-size: 13px; color: #1f2937; }
QMainWindow, #root { background: #f3f5fb; }
#topbar { background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 #4338ca, stop:0.55 #7c3aed, stop:1 #db2777); }
#topbar QLabel { color: white; }
#appTitle { font-size: 17px; font-weight: 700; color: white; }
#fileName { color: rgba(255,255,255,0.88); font-size: 12px; }
#hamburger { background: rgba(255,255,255,0.14); border: none; border-radius: 10px; }
#hamburger:hover { background: rgba(255,255,255,0.28); }
#sidebar { background: #1b1a3a; }
#sidebar QLabel#secHead { color: #8e8cc4; font-size: 11px; font-weight: 700; letter-spacing: 1px; padding: 14px 18px 4px 18px; }
#sidebar QPushButton { text-align: left; color: #e7e6ff; background: transparent; border: none; border-radius: 10px;
                       padding: 9px 12px; margin: 1px 10px; font-size: 13px; }
#sidebar QPushButton:hover { background: rgba(255,255,255,0.09); }
#sidebar QPushButton:checked { background: rgba(124,58,237,0.55); color: white; font-weight: 600; }
#sidebar QScrollArea { background: transparent; border: none; }
#sidebar QScrollBar:vertical { width: 8px; background: transparent; }
#sidebar QScrollBar::handle:vertical { background: rgba(255,255,255,0.18); border-radius: 4px; }
#sidebar QScrollBar::add-line, #sidebar QScrollBar::sub-line { height: 0; }
#toolbar { background: white; border-bottom: 1px solid #e5e7f1; }
#toolbar QToolButton { border: none; border-radius: 8px; padding: 5px 8px; font-size: 11px; color: #374151; }
#toolbar QToolButton:hover { background: #eef0fb; }
#toolbar QToolButton:checked { background: #e0e7ff; color: #3730a3; font-weight: 600; }
#toolbar QFrame#sep { background: #e5e7eb; max-width: 1px; min-width: 1px; }
QLineEdit, QComboBox, QSpinBox { background: white; border: 1px solid #d6d9e8; border-radius: 8px; padding: 5px 9px; }
QLineEdit:focus, QComboBox:focus, QSpinBox:focus { border: 1.5px solid #6366f1; }
QComboBox::drop-down { border: none; width: 20px; }
QPushButton#bigBtn { color: white; font-size: 15px; font-weight: 600; padding: 12px 30px; border: none; border-radius: 12px;
                     background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 #4f46e5, stop:1 #9333ea); }
QPushButton#bigBtn:hover { background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 #4338ca, stop:1 #7e22ce); }
QPushButton#bigBtn:disabled { background: #b8bbd6; }
QPushButton#okBtn { color: white; background: #16a34a; border: none; border-radius: 9px; padding: 9px 18px; font-weight: 600; }
QPushButton#okBtn:hover { background: #15803d; }
QPushButton#ghostBtn { color: #4338ca; background: #eef0ff; border: none; border-radius: 9px; padding: 9px 16px; font-weight: 600; }
QPushButton#ghostBtn:hover { background: #e0e4ff; }
QPushButton#linkBtn { color: #4f46e5; background: transparent; border: none; text-decoration: underline; padding: 2px 6px; }
#pageTitle { font-size: 26px; font-weight: 800; color: #111827; }
#pageSub { font-size: 14px; color: #6b7280; }
#hint { color: #6b7280; font-size: 12px; }
#dropzone { background: white; border: 2px dashed #b7bcdc; border-radius: 20px; }
#dropzone[hover="true"] { border: 2px dashed #7c3aed; background: #f5f0ff; }
#fileList { background: white; border: 1px solid #e0e3f2; border-radius: 12px; padding: 4px; }
#resultCard { background: #ecfdf3; border: 1px solid #a7e8c1; border-radius: 16px; padding: 10px; }
#resultCard[bad="true"] { background: #fef2f2; border: 1px solid #f5b5b5; }
#resTitle { font-size: 17px; font-weight: 700; }
QProgressBar { background: #e3e6f6; border: none; border-radius: 4px; }
QProgressBar::chunk { background: qlineargradient(x1:0,y1:0,x2:1,y2:0, stop:0 #4f46e5, stop:1 #ec4899); border-radius: 4px; }
#welcome { background: #f3f5fb; }
#wTitle { font-size: 34px; font-weight: 800; color: #111827; }
#wSub { font-size: 15px; color: #6b7280; }
#card { background: white; border: 1px solid #e3e6f4; border-radius: 16px; }
#card:hover { border: 1px solid #8b5cf6; background: #faf8ff; }
#thumbs { background: #eceff8; border: none; border-right: 1px solid #dfe3f1; }
#thumbs::item { padding: 6px; border-radius: 8px; color: #4b5563; }
#thumbs::item:selected { background: #c7d2fe; color: #1e1b4b; }
QStatusBar { background: white; color: #6b7280; border-top: 1px solid #e5e7f1; }
QMenu { background: white; border: 1px solid #dfe3f1; border-radius: 8px; padding: 6px; }
QMenu::item { padding: 7px 22px; border-radius: 6px; }
QMenu::item:selected { background: #e0e7ff; color: #3730a3; }
QScrollBar:vertical { width: 12px; background: transparent; }
QScrollBar::handle:vertical { background: #b9bfdc; border-radius: 6px; min-height: 40px; margin: 2px; }
QScrollBar:horizontal { height: 12px; background: transparent; }
QScrollBar::handle:horizontal { background: #b9bfdc; border-radius: 6px; min-width: 40px; margin: 2px; }
QScrollBar::add-line, QScrollBar::sub-line { width: 0; height: 0; }
QSplitter::handle { background: #d5d8ec; }
QSplitter::handle:hover { background: #7c3aed; }
QToolTip { background: #1f2937; color: white; border: none; padding: 5px 8px; }
"""

HL_COLORS = [("Yellow", (1, 0.92, 0.15)), ("Green", (0.45, 0.95, 0.45)), ("Pink", (1, 0.55, 0.8)),
             ("Blue", (0.5, 0.8, 1)), ("Orange", (1, 0.7, 0.3))]


class Worker(QThread):
    prog = Signal(int, int)
    done = Signal(object)
    failed = Signal(str)

    def __init__(self, fn):
        super().__init__()
        self.fn = fn

    def run(self):
        try:
            self.done.emit(self.fn(lambda i, n: self.prog.emit(i, n)))
        except Exception as ex:
            self.failed.emit(str(ex))


class Main(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP)
        self.setWindowIcon(QIcon(res("assets/icon.png")))
        self.resize(1360, 860)
        self.setAcceptDrops(True)
        self.path, self.dirty, self.undo_stack = None, False, []
        self.pages = {}
        self.speaking = False
        self.theme_i = 0
        self.settings = QSettings("ZahidPdfReader", "App")
        self._last_page = 0

        self.view = PageView()
        self.view.modified.connect(self.snapshot)
        self.view.pageChanged.connect(self.on_page)
        self.view.zoomChanged.connect(self.on_zoom)
        self.view.message.connect(lambda m: self.statusBar().showMessage(m, 4000))

        root = QWidget(); root.setObjectName("root"); self.setCentralWidget(root)
        v = QVBoxLayout(root); v.setContentsMargins(0, 0, 0, 0); v.setSpacing(0)
        v.addWidget(self.make_topbar())
        self.sidebar = self.make_sidebar()
        self.stack = QStackedWidget(); self.stack.setMinimumWidth(320)
        self.split = QSplitter(Qt.Horizontal)
        self.split.setHandleWidth(6); self.split.setChildrenCollapsible(True)
        self.split.addWidget(self.sidebar); self.split.addWidget(self.stack)
        self.split.setStretchFactor(0, 0); self.split.setStretchFactor(1, 1)
        self.split.setSizes([0, 1200])
        self.split.splitterMoved.connect(self.on_split_moved)
        self.side_w = 310
        v.addWidget(self.split, 1)
        self.stack.addWidget(self.make_reader_page())
        self.setStatusBar(QStatusBar())
        self.statusBar().showMessage("Ready")
        self.statusBar().addPermanentWidget(self.hint_lbl)
        self.shortcuts()
        self.refresh_recents()
        self.show_page("reader")
        if len(sys.argv) > 1 and os.path.isfile(sys.argv[1]):
            QTimer.singleShot(100, lambda: self.open_pdf(sys.argv[1]))

    # ------------------------------------------------------------ top bar / sidebar
    def make_topbar(self):
        bar = QFrame(); bar.setObjectName("topbar"); bar.setFixedHeight(58)
        h = QHBoxLayout(bar); h.setContentsMargins(14, 0, 18, 0); h.setSpacing(12)
        self.burger = QToolButton(); self.burger.setObjectName("hamburger"); self.burger.setFixedSize(42, 42)
        self.burger.setIcon(ic("mdi6.menu", "#ffffff")); self.burger.setIconSize(QSize(26, 26))
        self.burger.setCursor(Qt.PointingHandCursor); self.burger.setToolTip("Conversion tools")
        self.burger.clicked.connect(self.toggle_sidebar)
        logo = QLabel(); logo.setPixmap(QPixmap(res("assets/icon.png")).scaled(36, 36, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        t = QLabel(APP); t.setObjectName("appTitle")
        self.fname = QLabel(""); self.fname.setObjectName("fileName")
        h.addWidget(self.burger); h.addWidget(logo); h.addWidget(t); h.addStretch(); h.addWidget(self.fname)
        return bar

    def make_sidebar(self):
        side = QFrame(); side.setObjectName("sidebar"); side.setMinimumWidth(0); side.setMaximumWidth(600)
        self.side_open = False
        lay = QVBoxLayout(side); lay.setContentsMargins(0, 8, 0, 8); lay.setSpacing(0)
        sc = QScrollArea(); sc.setWidgetResizable(True); sc.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        inner = QWidget(); inner.setStyleSheet("background:transparent;")
        il = QVBoxLayout(inner); il.setContentsMargins(0, 0, 0, 12); il.setSpacing(0)
        self.nav = QButtonGroup(self); self.nav.setExclusive(True)
        self.nav_btns = {}

        def add(key, text, icon, color):
            b = QPushButton("   " + text); b.setCheckable(True); b.setIcon(ic(icon, color)); b.setIconSize(QSize(22, 22))
            b.setCursor(Qt.PointingHandCursor); b.clicked.connect(lambda _=False, k=key: self.show_page(k))
            self.nav.addButton(b); self.nav_btns[key] = b; il.addWidget(b)
        add("reader", "PDF Reader && Editor", "mdi6.book-open-page-variant", "#a5b4fc")
        sec = None
        for tid, title, sub, icon, color, *_r, section in TOOLS:
            if section != sec:
                sec = section
                l = QLabel(section.upper()); l.setObjectName("secHead"); il.addWidget(l)
            add(tid, title, icon, color if color != "#2b579a" else "#6ea8ff")
        il.addStretch()
        sc.setWidget(inner); lay.addWidget(sc)
        self.side_anim = QVariantAnimation(self)
        self.side_anim.setDuration(220); self.side_anim.setEasingCurve(QEasingCurve.InOutCubic)
        self.side_anim.valueChanged.connect(lambda v: self._set_side(int(v)))
        return side

    def _set_side(self, w):
        tot = max(self.split.width(), 400)
        self.split.setSizes([w, max(300, tot - w)])

    def toggle_sidebar(self):
        self.side_open = not self.side_open
        self.side_anim.stop()
        self.side_anim.setStartValue(self.split.sizes()[0])
        self.side_anim.setEndValue(self.side_w if self.side_open else 0)
        self.side_anim.start()
        self.burger.setIcon(ic("mdi6.close" if self.side_open else "mdi6.menu", "#ffffff"))

    def on_split_moved(self, pos, idx):
        w = self.split.sizes()[0]
        if w > 60:
            self.side_w, self.side_open = w, True
        else:
            self.side_open = False
        self.burger.setIcon(ic("mdi6.close" if self.side_open else "mdi6.menu", "#ffffff"))

    def show_page(self, key):
        if key == "reader":
            self.stack.setCurrentIndex(0)
        else:
            if key not in self.pages:
                p = ConvertPage(TOOL_BY_ID[key], self)
                p.openInReader.connect(self.open_from_tool)
                sc = QScrollArea(); sc.setWidgetResizable(True); sc.setFrameShape(QFrame.NoFrame); sc.setWidget(p)
                sc.setStyleSheet('QScrollArea{background:#f3f5fb;} QScrollArea > QWidget > QWidget{background:#f3f5fb;}')
                self.pages[key] = sc
                self.stack.addWidget(sc)
            self.stack.setCurrentWidget(self.pages[key])
        self.nav_btns[key].setChecked(True)

    def open_from_tool(self, path):
        self.show_page("reader")
        self.open_pdf(path)

    # ------------------------------------------------------------ reader page
    def tbtn(self, icon, text, tip, slot=None, checkable=False, color="#4338ca"):
        b = QToolButton(); b.setIcon(ic(icon, color)); b.setIconSize(QSize(22, 22)); b.setText(text)
        b.setToolButtonStyle(Qt.ToolButtonTextUnderIcon); b.setToolTip(tip); b.setCheckable(checkable)
        b.setCursor(Qt.PointingHandCursor)
        if slot:
            b.clicked.connect(slot)
        return b

    @staticmethod
    def sep():
        f = QFrame(); f.setObjectName("sep"); f.setFixedHeight(40); return f

    def make_reader_page(self):
        page = QWidget(); v = QVBoxLayout(page); v.setContentsMargins(0, 0, 0, 0); v.setSpacing(0)
        self.rstack = QStackedWidget()
        # --- toolbar row 1 : file / navigation / page tools
        tb = QFrame(); tb.setObjectName("toolbar"); tb.setFixedHeight(68)
        tl = QHBoxLayout(tb); tl.setContentsMargins(12, 4, 12, 4); tl.setSpacing(2)
        tl.addWidget(self.tbtn("mdi6.folder-open", "Open", "Open PDF (Ctrl+O)", self.open_dialog, color="#f59e0b"))
        tl.addWidget(self.tbtn("mdi6.content-save", "Save", "Save (Ctrl+S)", self.save, color="#16a34a"))
        tl.addWidget(self.tbtn("mdi6.content-save-edit", "Save As", "Save a copy", self.save_as, color="#0ea5e9"))
        tl.addWidget(self.tbtn("mdi6.undo", "Undo", "Undo (Ctrl+Z)", self.undo, color="#6b7280"))
        tl.addWidget(self.sep())
        self.thumb_btn = self.tbtn("mdi6.view-grid", "Pages", "Show page thumbnails", self.toggle_thumbs, True, "#6366f1")
        tl.addWidget(self.thumb_btn)
        prev = self.tbtn("mdi6.chevron-left", "", "Previous page", lambda: self.goto(self.view.cur_page - 1), color="#374151")
        nxt = self.tbtn("mdi6.chevron-right", "", "Next page", lambda: self.goto(self.view.cur_page + 1), color="#374151")
        self.spin = QSpinBox(); self.spin.setMinimum(1); self.spin.setMaximum(1); self.spin.setFixedWidth(58)
        self.spin.setButtonSymbols(QSpinBox.NoButtons); self.spin.setAlignment(Qt.AlignCenter)
        self.spin.editingFinished.connect(lambda: self.goto(self.spin.value() - 1))
        self.total = QLabel("/ 0")
        for w in (prev, self.spin, self.total, nxt):
            tl.addWidget(w)
        tl.addWidget(self.sep())
        tl.addWidget(self.tbtn("mdi6.magnify-minus", "", "Zoom out (Ctrl -)", lambda: self.view.set_zoom(self.view.zoom / 1.15), color="#374151"))
        self.zoom_cb = QComboBox(); self.zoom_cb.setEditable(True); self.zoom_cb.setFixedWidth(84)
        self.zoom_cb.addItems(["50%", "75%", "100%", "125%", "150%", "200%", "300%"]); self.zoom_cb.setCurrentText("130%")
        self.zoom_cb.lineEdit().editingFinished.connect(self.zoom_typed)
        self.zoom_cb.activated.connect(lambda _: self.zoom_typed())
        tl.addWidget(self.zoom_cb)
        tl.addWidget(self.tbtn("mdi6.magnify-plus", "", "Zoom in (Ctrl +)", lambda: self.view.set_zoom(self.view.zoom * 1.15), color="#374151"))
        tl.addWidget(self.tbtn("mdi6.arrow-expand-horizontal", "Fit", "Fit to width (Ctrl+0)", self.view.fit_width, color="#374151"))
        tl.addWidget(self.sep())
        tl.addWidget(self.tbtn("mdi6.rotate-right", "Rotate", "Rotate page", self.rotate_page, color="#0d9488"))
        tl.addWidget(self.tbtn("mdi6.file-remove", "Delete", "Delete current page", self.delete_page, color="#ef4444"))
        tl.addWidget(self.tbtn("mdi6.file-plus", "Insert", "Insert pages from another PDF", self.insert_pages, color="#16a34a"))
        tl.addWidget(self.tbtn("mdi6.text-recognition", "OCR", "Scanned pages -> searchable / selectable text (OCR)", self.ocr_current, color="#06b6d4"))
        tl.addStretch()
        self.theme_btn = self.tbtn("mdi6.theme-light-dark", "Read Mode", "Light / Night / Sepia", self.cycle_theme, color="#7c3aed")
        tl.addWidget(self.theme_btn)
        tl.addWidget(self.tbtn("mdi6.volume-high", "Listen", "Read this page aloud", self.read_aloud, color="#db2777"))
        tl.addWidget(self.tbtn("mdi6.fullscreen", "Full", "Full screen (F11)", self.toggle_full, color="#374151"))
        bars = QWidget(); bl = QVBoxLayout(bars); bl.setContentsMargins(0, 0, 0, 0); bl.setSpacing(0)
        bl.addWidget(tb)
        # --- toolbar row 2 : editing tools + search
        tb2 = QFrame(); tb2.setObjectName("toolbar"); tb2.setFixedHeight(66)
        t2 = QHBoxLayout(tb2); t2.setContentsMargins(12, 4, 12, 4); t2.setSpacing(2)
        self.mode_group = QButtonGroup(self); self.mode_group.setExclusive(True)
        for key, icon, text, tip, col in (
                ("select", "mdi6.cursor-text", "Select", "Select & copy text", "#374151"),
                ("highlight", "mdi6.marker", "Highlight", "Highlight text (drag over text)", "#eab308"),
                ("underline", "mdi6.format-underline", "Underline", "Underline text", "#2563eb"),
                ("strike", "mdi6.format-strikethrough", "Strike", "Strikethrough text", "#dc2626"),
                ("edit", "mdi6.text-box-edit", "Edit Text", "Click on any text in the PDF to edit it in place", "#7c3aed"),
                ("addtext", "mdi6.format-text-variant", "Add Text", "Click anywhere to type new text / new lines", "#db2777"),
                ("image", "mdi6.image-plus", "Image", "Insert an image", "#0891b2"),
                ("redact", "mdi6.marker-cancel", "Redact", "Drag a box to permanently black out sensitive content", "#111827"),
                ("erase", "mdi6.eraser", "Erase", "Click a highlight/underline to remove it", "#f97316")):
            b = self.tbtn(icon, text, tip, lambda _=False, k=key: self.set_mode(k), True, col)
            self.mode_group.addButton(b); setattr(self, f"m_{key}", b); t2.addWidget(b)
        self.m_select.setChecked(True)
        t2.addWidget(self.sep())
        self.color_cb = QComboBox(); self.color_cb.setFixedWidth(92); self.color_cb.setToolTip("Highlight colour")
        for n, c in HL_COLORS:
            self.color_cb.addItem(n)
            self.color_cb.setItemData(self.color_cb.count() - 1, QColor.fromRgbF(*c), Qt.DecorationRole)
        self.color_cb.currentIndexChanged.connect(lambda i: setattr(self.view, "hl_color", HL_COLORS[i][1]))
        t2.addWidget(self.color_cb)
        self.size_sp = QSpinBox(); self.size_sp.setRange(6, 96); self.size_sp.setValue(14); self.size_sp.setSuffix(" pt")
        self.size_sp.setButtonSymbols(QSpinBox.NoButtons); self.size_sp.setAlignment(Qt.AlignCenter); self.size_sp.setToolTip("Font size for 'Add Text'"); self.size_sp.setFixedWidth(76)
        self.size_sp.valueChanged.connect(lambda x: setattr(self.view, "text_size", x))
        t2.addWidget(self.size_sp)
        self.txtcol = QToolButton(); self.txtcol.setIcon(ic("mdi6.palette", "#db2777")); self.txtcol.setIconSize(QSize(22, 22))
        self.txtcol.setToolTip("Text colour for 'Add Text'"); self.txtcol.clicked.connect(self.pick_text_color)
        t2.addWidget(self.txtcol)
        t2.addStretch()
        self.search_edit = QLineEdit(); self.search_edit.setPlaceholderText("Search in document…  (Ctrl+F)")
        self.search_edit.setFixedWidth(280); self.search_edit.addAction(ic("mdi6.magnify", "#9ca3af"), QLineEdit.LeadingPosition)
        self.search_edit.returnPressed.connect(self.do_search)
        self.hit_lbl = QLabel("")
        t2.addWidget(self.search_edit)
        for t, ico, d in (("Previous", "mdi6.chevron-up", -1), ("Next", "mdi6.chevron-down", 1)):
            b = QToolButton(); b.setIcon(ic(ico, "#4338ca")); b.setToolTip(t); b.clicked.connect(lambda _=False, d=d: self.step_hit(d)); t2.addWidget(b)
        t2.addWidget(self.hit_lbl)
        bl.addWidget(tb2)
        scr = QScrollArea(); scr.setWidget(bars); scr.setWidgetResizable(True); scr.setFrameShape(QFrame.NoFrame)
        scr.setFixedHeight(68 + 66 + 12); scr.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scr.setStyleSheet("QScrollArea{background:white;} QScrollBar:horizontal{height:8px;background:#f3f4fb;} QScrollBar::handle:horizontal{background:#c4c8e6;border-radius:4px;}")
        v.addWidget(scr)
        self.hint_lbl = QLabel(""); self.hint_lbl.setObjectName("hint")
        # --- viewer + thumbs
        self.thumbs = QListWidget(); self.thumbs.setObjectName("thumbs"); self.thumbs.setViewMode(QListWidget.IconMode)
        self.thumbs.setIconSize(QSize(120, 160)); self.thumbs.setResizeMode(QListWidget.Adjust)
        self.thumbs.setMovement(QListWidget.Static); self.thumbs.setFixedWidth(168); self.thumbs.hide()
        self.thumbs.itemClicked.connect(lambda it: self.goto(it.data(Qt.UserRole)))
        split = QHBoxLayout(); split.setSpacing(0)
        split.addWidget(self.thumbs); split.addWidget(self.view, 1)
        viewer = QWidget(); viewer.setLayout(split)
        self.rstack.addWidget(self.make_welcome()); self.rstack.addWidget(viewer)
        v.addWidget(self.rstack, 1)
        return page

    def make_welcome(self):
        w = QWidget(); w.setObjectName("welcome")
        v = QVBoxLayout(w); v.setAlignment(Qt.AlignHCenter | Qt.AlignTop); v.setSpacing(14)
        v.setContentsMargins(30, 30, 30, 40)
        logo = QLabel(); logo.setPixmap(QPixmap(res("assets/icon.png")).scaled(110, 110, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        logo.setAlignment(Qt.AlignCenter)
        t = QLabel("Welcome to Zahid Pdf Reader"); t.setObjectName("wTitle"); t.setAlignment(Qt.AlignCenter)
        s = QLabel("Read, edit, highlight and convert your PDFs — all in one place"); s.setObjectName("wSub"); s.setAlignment(Qt.AlignCenter)
        b = QPushButton("  Open a PDF"); b.setObjectName("bigBtn"); b.setIcon(ic("mdi6.folder-open", "#fff")); b.setIconSize(QSize(24, 24))
        b.setCursor(Qt.PointingHandCursor); b.clicked.connect(self.open_dialog)
        d = QLabel("or drag & drop a PDF anywhere in this window"); d.setObjectName("hint"); d.setAlignment(Qt.AlignCenter)
        for x in (logo, t, s):
            v.addWidget(x)
        v.addSpacing(6); v.addWidget(b, 0, Qt.AlignCenter); v.addWidget(d); v.addSpacing(22)
        grid = QGridLayout(); grid.setSpacing(14)
        pick = ["pdf2word", "pdf2excel", "img2excel", "ocr", "merge", "compress"]
        for i, tid in enumerate(pick):
            tool = TOOL_BY_ID[tid]
            c = QPushButton(); c.setObjectName("card"); c.setCursor(Qt.PointingHandCursor); c.setFixedSize(190, 78); c.setAutoDefault(False)
            c.setIcon(ic(tool[3], tool[4])); c.setIconSize(QSize(34, 34)); c.setText("  " + tool[1])
            c.setStyleSheet("QPushButton#card{text-align:left;padding:10px 14px;font-weight:600;font-size:13px;}")
            c.clicked.connect(lambda _=False, k=tid: self.show_page(k))
            grid.addWidget(c, i // 3, i % 3)
        gw = QWidget(); gw.setLayout(grid); gw.setFixedSize(3 * 190 + 2 * 14, 2 * 78 + 14); v.addWidget(gw, 0, Qt.AlignHCenter)
        self.recent_wrap = QWidget(); self.recent_lay = QVBoxLayout(self.recent_wrap)
        self.recent_lay.setContentsMargins(0, 8, 0, 0); self.recent_lay.setSpacing(6)
        v.addWidget(self.recent_wrap, 0, Qt.AlignCenter)
        v.addStretch(1)
        sc = QScrollArea(); sc.setWidgetResizable(True); sc.setFrameShape(QFrame.NoFrame); sc.setWidget(w)
        sc.setStyleSheet('QScrollArea{background:#f3f5fb;}')
        return sc

    # ---- recent files / last page memory
    def recents(self):
        v = self.settings.value("recent", [])
        v = [v] if isinstance(v, str) else (v or [])
        return [p for p in v if os.path.isfile(p)]

    def refresh_recents(self):
        while self.recent_lay.count():
            it = self.recent_lay.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
        rec = self.recents()[:5]
        if not rec:
            return
        h = QLabel("RECENT FILES"); h.setObjectName("hint"); h.setAlignment(Qt.AlignCenter)
        self.recent_lay.addWidget(h)
        for p in rec:
            b = QPushButton("  " + os.path.basename(p)); b.setObjectName("ghostBtn"); b.setToolTip(p)
            b.setIcon(ic("mdi6.file-pdf-box", "#ef4444")); b.setCursor(Qt.PointingHandCursor); b.setMinimumWidth(380)
            b.clicked.connect(lambda _=False, p=p: self.open_pdf(p))
            self.recent_lay.addWidget(b, 0, Qt.AlignCenter)

    def page_key(self, path):
        return "page_" + hashlib.md5(os.path.abspath(path).encode()).hexdigest()[:12]

    # ------------------------------------------------------------ shortcuts / dnd
    def shortcuts(self):
        for seq, fn in (("Ctrl+O", self.open_dialog), ("Ctrl+S", self.save), ("Ctrl+Shift+S", self.save_as),
                        ("Ctrl+Z", self.undo), ("Ctrl+F", lambda: self.search_edit.setFocus()),
                        ("Ctrl+C", self.view.copy_selection), ("F11", self.toggle_full),
                        ("Ctrl++", lambda: self.view.set_zoom(self.view.zoom * 1.15)),
                        ("Ctrl+=", lambda: self.view.set_zoom(self.view.zoom * 1.15)),
                        ("Ctrl+-", lambda: self.view.set_zoom(self.view.zoom / 1.15)),
                        ("Ctrl+0", self.view.fit_width), ("Esc", self.escape)):
            QShortcut(QKeySequence(seq), self, activated=fn)

    def escape(self):
        if self.isFullScreen():
            self.showNormal()
        self.view.clear_sel()

    def dragEnterEvent(self, e):
        if any(u.toLocalFile().lower().endswith(".pdf") for u in e.mimeData().urls()):
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            if u.toLocalFile().lower().endswith(".pdf"):
                self.show_page("reader"); self.open_pdf(u.toLocalFile()); break

    # ------------------------------------------------------------ document ops
    def need(self):
        if not self.view.doc:
            QMessageBox.information(self, APP, "Pehle koi PDF open karein.")
            return False
        return True

    def open_dialog(self):
        p, _ = QFileDialog.getOpenFileName(self, "Open PDF", "", "PDF files (*.pdf)")
        if p:
            self.open_pdf(p)

    def open_pdf(self, path):
        if not self.confirm_discard():
            return
        self.save_last_page()
        try:
            with open(path, "rb") as f:
                data = f.read()
            doc = fitz.open("pdf", data)
            if doc.needs_pass:
                pw, ok = QInputDialog.getText(self, APP, "This PDF is password protected.\nPassword:", QLineEdit.Password)
                if not ok or not doc.authenticate(pw):
                    QMessageBox.warning(self, APP, "Password galat hai.")
                    return
        except Exception as ex:
            QMessageBox.critical(self, APP, f"PDF open nahi ho saki:\n{ex}")
            return
        self.path, self.dirty, self.undo_stack = path, False, []
        self.view.set_document(doc)
        self.rstack.setCurrentIndex(1)
        self.show_page("reader")
        self.spin.setMaximum(len(doc)); self.total.setText(f"/ {len(doc)}"); self.spin.setValue(1)
        self.fname.setText(os.path.basename(path)); self.setWindowTitle(f"{os.path.basename(path)} - {APP}")
        rec = [p for p in self.recents() if p != path]
        self.settings.setValue("recent", [path] + rec[:9])
        last = int(self.settings.value(self.page_key(path), 0) or 0)
        if 0 < last < len(doc):
            QTimer.singleShot(350, lambda: self.goto(last))
        self.build_thumbs()

    def snapshot(self):
        if self.view.doc:
            self.undo_stack.append(self.view.doc.tobytes())
            if len(self.undo_stack) > 25:
                self.undo_stack.pop(0)
            self.dirty = True
            self.fname.setText(os.path.basename(self.path or "") + "  •  edited")

    def undo(self):
        if not self.undo_stack:
            return
        self.view.close_editor(False)
        doc = fitz.open("pdf", self.undo_stack.pop())
        self.view.rev += 1
        self.view.doc = doc
        self.view._words = {}
        self.view.rebuild(self.view.cur_page)
        self.build_thumbs()
        self.statusBar().showMessage("Undone", 2500)

    def save(self):
        if not self.need():
            return
        self.view.close_editor(True)
        if not self.path:
            return self.save_as()
        try:
            data = self.view.doc.tobytes(garbage=3, deflate=True)
            with open(self.path, "wb") as f:
                f.write(data)
            self.dirty = False
            self.fname.setText(os.path.basename(self.path))
            self.statusBar().showMessage(f"Saved  {self.path}", 5000)
        except Exception as ex:
            QMessageBox.warning(self, APP, f"Save nahi ho saka:\n{ex}\n\nSave As se doosri jagah save karein.")

    def save_as(self):
        if not self.need():
            return
        self.view.close_editor(True)
        p, _ = QFileDialog.getSaveFileName(self, "Save PDF as", self.path or "document.pdf", "PDF (*.pdf)")
        if p:
            self.path = p
            self.save()
            self.setWindowTitle(f"{os.path.basename(p)} - {APP}")

    def confirm_discard(self):
        if self.view.doc and self.dirty:
            r = QMessageBox.question(self, APP, "Aap ne changes kiye hain. Save karein?",
                                     QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
            if r == QMessageBox.Save:
                self.save()
                return not self.dirty
            return r == QMessageBox.Discard
        return True

    def save_last_page(self):
        if self.path and self.view.doc:
            self.settings.setValue(self.page_key(self.path), self._last_page)

    def closeEvent(self, e):
        if self.confirm_discard():
            self.save_last_page()
            e.accept()
        else:
            e.ignore()

    # ------------------------------------------------------------ view helpers
    def goto(self, n):
        if self.view.doc:
            n = max(0, min(n, len(self.view.doc) - 1))
            self.view.scroll_to_page(n)

    def on_page(self, n):
        self._last_page = n
        self.spin.blockSignals(True); self.spin.setValue(n + 1); self.spin.blockSignals(False)
        if self.thumbs.isVisible() and n < self.thumbs.count():
            self.thumbs.blockSignals(True); self.thumbs.setCurrentRow(n); self.thumbs.blockSignals(False)
        self.statusBar().showMessage(f"Page {n + 1} of {len(self.view.doc)}   •   {int(self.view.zoom * 100)}%")

    def on_zoom(self, z):
        self.zoom_cb.setCurrentText(f"{int(round(z * 100))}%")

    def zoom_typed(self):
        t = self.zoom_cb.currentText().replace("%", "").strip()
        try:
            self.view.set_zoom(float(t) / 100)
        except ValueError:
            pass

    def set_mode(self, k):
        self.view.close_editor(True)
        self.view.mode = k
        tips = {"select": "Drag over text to select, Ctrl+C to copy.",
                "highlight": "Drag over text to highlight it.",
                "underline": "Drag over text to underline it.", "strike": "Drag over text to strike it out.",
                "edit": "Click a line to edit it right where it is (Enter = new line, Ctrl+Enter = apply). Double-click edits the whole paragraph.",
                "addtext": "Click where you want to type. Ctrl+Enter to place the text (Enter = new line).",
                "image": "Click where the image should go.",
                "redact": "Drag a box over private info - it is permanently removed (black box).", "erase": "Click a highlight/underline to remove it."}
        self.hint_lbl.setText(tips[k])

    def pick_text_color(self):
        c = QColorDialog.getColor(QColor.fromRgbF(*self.view.text_color), self, "Text colour")
        if c.isValid():
            self.view.text_color = (c.redF(), c.greenF(), c.blueF())
            self.txtcol.setIcon(ic("mdi6.palette", c.name()))

    def cycle_theme(self):
        order = ["light", "night", "sepia"]
        self.theme_i = (self.theme_i + 1) % 3
        self.view.set_theme(order[self.theme_i])
        self.statusBar().showMessage(f"Read mode: {order[self.theme_i].title()}", 2500)

    def toggle_full(self):
        self.showNormal() if self.isFullScreen() else self.showFullScreen()

    def toggle_thumbs(self):
        self.thumbs.setVisible(self.thumb_btn.isChecked())
        if self.thumb_btn.isChecked():
            self.build_thumbs()

    def build_thumbs(self):
        self.thumbs.clear()
        doc = self.view.doc
        if not doc:
            return
        for i in range(len(doc)):
            it = QListWidgetItem(str(i + 1)); it.setData(Qt.UserRole, i); it.setTextAlignment(Qt.AlignHCenter)
            self.thumbs.addItem(it)
        self._tq = list(range(len(doc)))
        QTimer.singleShot(0, self._thumb_step)

    def _thumb_step(self):
        doc = self.view.doc
        if not doc or not self._tq or not self.thumbs.isVisible():
            return
        for _ in range(3):
            if not self._tq:
                break
            i = self._tq.pop(0)
            if i >= self.thumbs.count() or i >= len(doc):
                continue
            pix = doc[i].get_pixmap(matrix=fitz.Matrix(0.3, 0.3), alpha=False)
            from PySide6.QtGui import QImage
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
            self.thumbs.item(i).setIcon(QIcon(QPixmap.fromImage(img)))
        QTimer.singleShot(15, self._thumb_step)

    # ------------------------------------------------------------ page ops
    def rotate_page(self):
        if self.need():
            self.snapshot()
            p = self.view.doc[self.view.cur_page]; p.set_rotation((p.rotation + 90) % 360)
            self.view.rev += 1; self.view.rebuild()

    def delete_page(self):
        if self.need() and len(self.view.doc) > 1 and QMessageBox.question(self, APP, "Current page delete karein?") == QMessageBox.Yes:
            self.snapshot(); n = self.view.cur_page
            self.view.doc.delete_page(n)
            self.spin.setMaximum(len(self.view.doc)); self.total.setText(f"/ {len(self.view.doc)}")
            self.view.rev += 1; self.view.rebuild(min(n, len(self.view.doc) - 1)); self.build_thumbs()

    def insert_pages(self):
        if not self.need():
            return
        p, _ = QFileDialog.getOpenFileName(self, "Insert pages from", "", "PDF (*.pdf)")
        if p:
            self.snapshot()
            with fitz.open(p) as src:
                self.view.doc.insert_pdf(src, start_at=self.view.cur_page + 1)
            self.spin.setMaximum(len(self.view.doc)); self.total.setText(f"/ {len(self.view.doc)}")
            self.view.rev += 1; self.view.rebuild(); self.build_thumbs()

    def ocr_current(self):
        if not self.need():
            return
        if not cv.ocr_available():
            QMessageBox.information(self, APP, "OCR engine load nahi hua.")
            return
        self.view.close_editor(True)
        data = self.view.doc.tobytes()
        self.statusBar().showMessage("OCR chal raha hai… pehli baar engine load hone mein kuch second lagte hain")
        self.ocr_job = Worker(lambda prog: cv.ocr_bytes(data, prog))
        self.ocr_job.prog.connect(lambda i, n: self.statusBar().showMessage(f"OCR: page {min(i + 1, n)} / {n} …"))
        self.ocr_job.failed.connect(lambda e: QMessageBox.warning(self, APP, f"OCR fail: {e}"))

        def done(res):
            out, n = res
            self.undo_stack.append(data)
            self.dirty = True
            self.view.doc = fitz.open("pdf", out)
            self.view._words = {}
            self.view.rev += 1
            self.view.rebuild(self.view.cur_page)
            self.statusBar().showMessage(f"OCR complete - {n} text lines. Ab search, select aur highlight chalega. Save karna na bhoolen.", 9000)
        self.ocr_job.done.connect(done)
        self.ocr_job.start()

    # ------------------------------------------------------------ search / read aloud
    def do_search(self):
        if not self.need():
            return
        n = self.view.search(self.search_edit.text())
        self.hit_lbl.setText(f"1 / {n}" if n else "No results")

    def step_hit(self, d):
        r = self.view.step_hit(d)
        if r:
            self.hit_lbl.setText(f"{r[0]} / {r[1]}")

    def read_aloud(self):
        if not self.need():
            return
        if self.speaking:
            self.speaking = False
            return
        try:
            import pyttsx3
        except ImportError:
            QMessageBox.information(self, APP, "Read aloud ke liye pyttsx3 install hona chahiye.")
            return
        text = self.view.doc[self.view.cur_page].get_text()
        self.speaking = True
        self.statusBar().showMessage("Reading aloud… dobara 'Listen' dabayein to ruk jayega", 4000)

        def run():
            try:
                eng = pyttsx3.init()
                eng.connect("started-word", lambda *a, **k: eng.stop() if not self.speaking else None)
                eng.say(text); eng.runAndWait()
            except Exception:
                pass
            self.speaking = False
        threading.Thread(target=run, daemon=True).start()


def run(app, splash=None):
    app.setApplicationName(APP)
    app.setStyleSheet(QSS)
    app.setWindowIcon(QIcon(res("assets/icon.png")))
    w = Main()
    w.show()
    if splash is not None:
        splash.finish(w)
    return w


def main():
    QApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(sys.argv)
    w = run(app)
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
