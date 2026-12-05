"""HD continuous PDF viewer: fast rendering, real in-place text editing, highlight / underline / strike."""
import io, os, re, sys, time
import fitz
from PySide6.QtCore import Qt, QTimer, QRect, QRectF, Signal, QPointF
from PySide6.QtGui import QImage, QPixmap, QPainter, QColor, QPen, QBrush, QFont, QCursor
from PySide6.QtWidgets import (QScrollArea, QWidget, QVBoxLayout, QPlainTextEdit, QApplication,
                               QMenu, QFileDialog)

PAD = 10

# ---------------------------------------------------------------- fonts
_WIN = {
    "timesnewroman": ("times", "timesbd", "timesi", "timesbi"),
    "times": ("times", "timesbd", "timesi", "timesbi"),
    "arial": ("arial", "arialbd", "ariali", "arialbi"),
    "helvetica": ("arial", "arialbd", "ariali", "arialbi"),
    "calibri": ("calibri", "calibrib", "calibrii", "calibriz"),
    "carlito": ("calibri", "calibrib", "calibrii", "calibriz"),
    "verdana": ("verdana", "verdanab", "verdanai", "verdanaz"),
    "tahoma": ("tahoma", "tahomabd", "tahoma", "tahomabd"),
    "segoeui": ("segoeui", "segoeuib", "segoeuii", "segoeuiz"),
    "couriernew": ("cour", "courbd", "couri", "courbi"),
    "courier": ("cour", "courbd", "couri", "courbi"),
    "georgia": ("georgia", "georgiab", "georgiai", "georgiaz"),
    "trebuchet": ("trebuc", "trebucbd", "trebucit", "trebucbi"),
    "consolas": ("consola", "consolab", "consolai", "consolaz"),
    "garamond": ("gara", "garabd", "garait", "garabd"),
    "palatino": ("pala", "palab", "palai", "palabi"),
    "comicsans": ("comic", "comicbd", "comic", "comicbd"),
}
_DIRS = [r"C:\Windows\Fonts", os.path.expanduser(r"~\AppData\Local\Microsoft\Windows\Fonts"),
         "/usr/share/fonts/truetype/dejavu", "/usr/share/fonts/truetype/liberation"]


def _find_font_file(stem):
    for d in _DIRS:
        for ext in (".ttf", ".otf", ".TTF"):
            p = os.path.join(d, stem + ext)
            if os.path.exists(p):
                return p
    return None


def pick_font(name, flags=0, need_unicode=False):
    base = re.sub(r"^[A-Z]{6}\+", "", name or "")
    low = re.sub(r"[ \-,_]", "", base.lower())
    bold = bool(flags & 16) or "bold" in low or low.endswith("bd")
    ital = bool(flags & 2) or "italic" in low or "oblique" in low
    idx = (1 if bold else 0) + (2 if ital else 0)
    idx = {0: 0, 1: 1, 2: 2, 3: 3}[idx]
    for key, files in _WIN.items():
        if key in low:
            p = _find_font_file(files[idx])
            if p:
                return ("file", p)
            break
    if need_unicode:
        for stem in ("arial", "tahoma", "DejaVuSans", "LiberationSans-Regular"):
            p = _find_font_file(stem)
            if p:
                return ("file", p)
    if re.search(r"times|serif|roman|georgia|garamond|palatino|cambria|caladea|minion|book", low):
        b = ("tiro", "tibo", "tiit", "tibi")
    elif re.search(r"cour|mono|consol", low):
        b = ("cour", "cobo", "coit", "cobi")
    else:
        b = ("helv", "hebo", "heit", "hebi")
    return ("base", b[idx])


ARABIC = re.compile(r"[\u0590-\u08FF]")


def int_to_rgb(c):
    return (((c >> 16) & 255) / 255, ((c >> 8) & 255) / 255, (c & 255) / 255)


def _no_text_redact(page, rects):
    """Remove only the TEXT under rects (no fill, images and graphics stay untouched)."""
    for r in rects:
        try:
            page.add_redact_annot(r, fill=False)
        except Exception:
            page.add_redact_annot(r, fill=(1, 1, 1))
    try:
        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)
    except TypeError:
        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)


def _tounicode_map(doc, font_xref):
    """glyph-id -> unicode, read from the PDF font's own /ToUnicode table."""
    try:
        k = doc.xref_get_key(font_xref, "ToUnicode")
        if k[0] != "xref":
            return {}
        data = doc.xref_stream(int(k[1].split()[0])).decode("latin-1")
    except Exception:
        return {}
    m = {}
    for blk in re.findall(r"beginbfchar(.*?)endbfchar", data, re.S):
        for a, b in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blk):
            try:
                m[int(a, 16)] = bytes.fromhex(b).decode("utf-16-be")
            except Exception:
                pass
    for blk in re.findall(r"beginbfrange(.*?)endbfrange", data, re.S):
        for a, b, c in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blk):
            for i in range(int(a, 16), min(int(b, 16), int(a, 16) + 600) + 1):
                m[i] = chr(int(c, 16) + i - int(a, 16))
    return m


def _font_with_cmap(buf, code2uni):
    """Subset fonts have no unicode cmap - build one so the original typeface can be reused."""
    try:
        from fontTools.ttLib import TTFont, newTable
        from fontTools.ttLib.tables._c_m_a_p import CmapSubtable
        f = TTFont(io.BytesIO(buf))
        order = f.getGlyphOrder()
        cm = {ord(u): order[g] for g, u in code2uni.items() if len(u) == 1 and g < len(order)}
        if not cm:
            return None
        if "cmap" in f:
            del f["cmap"]
        t = newTable("cmap")
        t.tableVersion = 0
        st = CmapSubtable.newSubtable(4)
        st.platformID, st.platEncID, st.language, st.cmap = 3, 1, 0, cm
        t.tables = [st]
        f["cmap"] = t
        out = io.BytesIO()
        f.save(out)
        return out.getvalue()
    except Exception:
        return None


class FontBook:
    """Best font to re-write PDF text: the PDF's own embedded font -> installed font -> base-14."""

    def __init__(self, doc):
        self.doc, self._emb = doc, {}

    def _embedded(self, page, span_font):
        key = re.sub(r"^[A-Z]{6}\+", "", span_font or "")
        try:
            fonts = page.get_fonts(full=True)
        except Exception:
            return None
        for f in fonts:
            if re.sub(r"^[A-Z]{6}\+", "", f[3] or "") == key:
                xref = f[0]
                if xref not in self._emb:
                    try:
                        content = self.doc.extract_font(xref)[3]
                        fnt = fitz.Font(fontbuffer=content) if content else None
                        if fnt is not None and not any(fnt.has_glyph(ord(c)) for c in "eaoTt1 0"):
                            fixed = _font_with_cmap(content, _tounicode_map(self.doc, xref))
                            if fixed:
                                content, fnt = fixed, fitz.Font(fontbuffer=fixed)
                        self._emb[xref] = (xref, content, fnt) if fnt is not None else None
                    except Exception:
                        self._emb[xref] = None
                return self._emb[xref]
        return None

    def spec(self, page, span_font, flags, text):
        chars = [c for c in text if not c.isspace()]
        emb = self._embedded(page, span_font)
        if emb:
            try:
                if all(emb[2].has_glyph(ord(c)) for c in chars):
                    return dict(kind="buf", name=f"E{emb[0]}", buf=emb[1], font=emb[2])
            except Exception:
                pass
        kind, val = pick_font(span_font, flags, any(ord(c) > 255 for c in chars))
        if kind == "file":
            return dict(kind="file", name="F" + re.sub(r"\W", "", os.path.basename(val)), file=val, font=fitz.Font(fontfile=val))
        return dict(kind="base", name=val, font=fitz.Font(val))

    @staticmethod
    def register(page, spec):
        if spec["kind"] == "buf":
            page.insert_font(fontname=spec["name"], fontbuffer=spec["buf"])
        elif spec["kind"] == "file":
            page.insert_font(fontname=spec["name"], fontfile=spec["file"])


def rebuild_spans(spans, new):
    """Apply the user's edit to the line but keep each span's own font/size/colour (bold words stay bold)."""
    old = "".join(s["text"] for s in spans)
    m = min(len(old), len(new))
    i = 0
    while i < m and old[i] == new[i]:
        i += 1
    j = 0
    while j < m - i and old[len(old) - 1 - j] == new[len(new) - 1 - j]:
        j += 1
    mid, d0, d1 = new[i:len(new) - j], i, len(old) - j
    ch = d0 - 1 if (d0 == d1 and d0 > 0) else d0
    ch = min(max(ch, 0), max(len(old) - 1, 0))
    pos, target = 0, len(spans) - 1
    for k, s in enumerate(spans):
        if pos <= ch < pos + len(s["text"]):
            target = k
            break
        pos += len(s["text"])
    out, pos = [], 0
    for k, s in enumerate(spans):
        t = s["text"]
        a, b = pos, pos + len(t)
        pos = b
        pre = t[:max(0, min(len(t), d0 - a))]
        suf = t[max(0, min(len(t), d1 - a)):] if b > d1 else ""
        out.append((pre + (mid if k == target else "") + suf, s))
    return out


def put_wrapped(page, rect, text, spec, size, color, align=0, lineheight=None, baseline=None):
    """Wrapped text in rect with first baseline at `baseline`; grows downward, then shrinks."""
    FontBook.register(page, spec)
    r = fitz.Rect(rect)
    if baseline is not None:
        r.y0 = baseline - spec["font"].ascender * size
    limit = page.rect.y1 - 12
    s = size
    for _ in range(40):
        try:
            kw = dict(fontname=spec["name"], fontsize=s, color=color, align=align)
            if lineheight:
                kw["lineheight"] = lineheight
            if page.insert_textbox(r, text, **kw) >= 0:
                return True
        except Exception:
            return False
        if r.y1 + s * 1.25 <= limit:
            r.y1 += s * 1.25
        else:
            s *= 0.94
            if s < 4:
                return False
    return False


def put_text(page, rect, text, name="", flags=0, size=12.0, color=(0, 0, 0), align=0):
    """Add new text (used by the Add Text tool). Handles Arabic/Urdu through the HTML engine."""
    spec = FontBook(page.parent).spec(page, name, flags, text)
    if ARABIC.search(text) and spec["kind"] == "file":
        try:
            rtl = len(ARABIC.findall(text)) > len(text) / 2
            fam = os.path.basename(spec["file"])
            css = ("@font-face{font-family:zf;src:url(%s);}*{font-family:zf;font-size:%.1fpt;color:rgb(%d,%d,%d);}"
                   % (fam, size, *[int(c * 255) for c in color]))
            body = "<br>".join(text.replace("&", "&amp;").replace("<", "&lt;").split("\n"))
            page.insert_htmlbox(fitz.Rect(rect), f'<div dir="{"rtl" if rtl else "ltr"}">{body}</div>', css=css,
                                archive=fitz.Archive(os.path.dirname(spec["file"])))
            return True
        except Exception:
            pass
    return put_wrapped(page, rect, text, spec, size, color, align)


# ---------------------------------------------------------------- inline editor
class InlineEditor(QPlainTextEdit):
    committed = Signal(str)
    cancelled = Signal()

    def __init__(self, parent, text, font_family, px, color, bg, border="#4f46e5", wrap=True, min_h=20):
        super().__init__(parent)
        self._done, self._min_h = False, min_h
        self.setPlainText(text)
        f = QFont(font_family)
        f.setPixelSize(max(6, int(px)))
        self.setFont(f)
        self.setStyleSheet(
            f"QPlainTextEdit{{background:{bg};color:{color};border:1.5px solid {border};"
            f"border-radius:2px;padding:0px;selection-background-color:#c7d2fe;}}")
        self.document().setDocumentMargin(0)
        self.setLineWrapMode(QPlainTextEdit.WidgetWidth if wrap else QPlainTextEdit.NoWrap)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setToolTip("Enter = new line   |   Ctrl+Enter or click outside = apply   |   Esc = cancel")
        self.textChanged.connect(self.autosize)
        QTimer.singleShot(0, self.autosize)

    def autosize(self):
        lines, b = 0, self.document().firstBlock()
        while b.isValid():
            lines += max(1, b.lineCount())
            b = b.next()
        self.setFixedHeight(max(self._min_h, int(lines * self.fontMetrics().lineSpacing()) + 6))

    def finish(self, ok):
        if self._done:
            return
        self._done = True
        (self.committed.emit(self.toPlainText()) if ok else self.cancelled.emit())

    def keyPressEvent(self, e):
        if e.key() == Qt.Key_Escape:
            self.finish(False)
        elif e.key() in (Qt.Key_Return, Qt.Key_Enter) and e.modifiers() & Qt.ControlModifier:
            self.finish(True)
        else:
            super().keyPressEvent(e)

    def focusOutEvent(self, e):
        super().focusOutEvent(e)
        QTimer.singleShot(0, lambda: self.finish(True))


# ---------------------------------------------------------------- page widget
class PageLabel(QWidget):
    def __init__(self, view, no, w, h):
        super().__init__()
        self.view, self.no, self.pw, self.ph = view, no, w, h
        self.pix, self.key, self.img = None, None, None
        self.hits, self.cur_hit, self.hover_rect = [], None, None
        self.sel_rects, self.drag_rect = [], None
        self.setFixedSize(int(w) + 2 * PAD, int(h) + 2 * PAD)
        self.setMouseTracking(True)

    def resize_to(self, w, h):
        self.pw, self.ph = w, h
        self.setFixedSize(int(w) + 2 * PAD, int(h) + 2 * PAD)
        self.pix, self.key = None, None

    def paintEvent(self, e):
        p = QPainter(self)
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        p.setPen(Qt.NoPen)
        for i in (1, 3, 5):
            p.setBrush(QColor(20, 20, 60, 16 - i * 2))
            p.drawRect(QRect(PAD - i, PAD - i + 2, int(self.pw) + 2 * i, int(self.ph) + 2 * i))
        p.fillRect(PAD, PAD, int(self.pw), int(self.ph), QColor("white"))
        if self.pix:
            p.drawPixmap(PAD, PAD, self.pix)
        z = self.view.zoom

        def R(r):
            return QRectF(PAD + r.x0 * z, PAD + r.y0 * z, r.width * z, r.height * z)
        for r in self.hits:
            cur = self.cur_hit is not None and r == self.cur_hit
            p.setBrush(QColor(255, 140, 0, 110) if cur else QColor(255, 220, 0, 90))
            p.setPen(QPen(QColor("#ff8c00"), 1.5) if cur else Qt.NoPen)
            p.drawRect(R(r))
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(79, 70, 229, 70))
        for r in self.sel_rects:
            p.drawRect(R(r))
        if self.hover_rect is not None:
            p.setBrush(QColor(99, 102, 241, 28))
            p.setPen(QPen(QColor("#6366f1"), 1.2, Qt.DashLine))
            p.drawRect(R(self.hover_rect))
        if self.drag_rect:
            p.setBrush(QColor(79, 70, 229, 30))
            p.setPen(QPen(QColor("#4f46e5"), 1, Qt.DashLine))
            p.drawRect(R(self.drag_rect))

    def pt(self, e):
        z = self.view.zoom
        pos = e.position()
        return fitz.Point((pos.x() - PAD) / z, (pos.y() - PAD) / z)

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            self.view.on_press(self, self.pt(e))
        elif e.button() == Qt.RightButton:
            self.view.on_context(self, self.pt(e), e.globalPosition().toPoint())

    def mouseDoubleClickEvent(self, e):
        if e.button() == Qt.LeftButton:
            self.view.on_double(self, self.pt(e))

    def mouseMoveEvent(self, e):
        self.view.on_move(self, self.pt(e), bool(e.buttons() & Qt.LeftButton))

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.LeftButton:
            self.view.on_release(self, self.pt(e))

    def leaveEvent(self, e):
        if self.hover_rect is not None:
            self.hover_rect = None
            self.update()


SEL_MODES = ("select", "highlight", "underline", "strike")


# ---------------------------------------------------------------- viewer
class PageView(QScrollArea):
    pageChanged = Signal(int)
    modified = Signal()
    zoomChanged = Signal(float)
    message = Signal(str)

    def __init__(self):
        super().__init__()
        self.setWidgetResizable(True)
        self.setFrameShape(QScrollArea.NoFrame)
        self.container = QWidget()
        self.lay = QVBoxLayout(self.container)
        self.lay.setContentsMargins(20, 14, 20, 30)
        self.lay.setSpacing(0)
        self.lay.setAlignment(Qt.AlignHCenter | Qt.AlignTop)
        self.setWidget(self.container)
        self.doc, self.labels, self.fontbook = None, [], None
        self.zoom, self.mode, self.theme = 1.3, "select", "light"
        self.hl_color = (1.0, 0.92, 0.15)
        self.text_size, self.text_color = 14, (0, 0, 0)
        self._wc, self._lc, self.cur_page, self.rev = {}, {}, 0, 0
        self.sel, self.start_idx, self.press_label, self.drag_start = None, None, None, None
        self.marquee = False
        self.hits, self.hit_i, self.editor = [], -1, None
        self._queue, self._last_move, self._zoom_target = [], 0.0, None
        self.lazy = QTimer(self); self.lazy.setSingleShot(True); self.lazy.setInterval(15)
        self.lazy.timeout.connect(self.render_visible)
        self._ztimer = QTimer(self); self._ztimer.setSingleShot(True); self._ztimer.setInterval(70)
        self._ztimer.timeout.connect(lambda: self._apply_zoom(self._zoom_target))
        self.verticalScrollBar().valueChanged.connect(lambda *_: self.lazy.start())
        self.set_bg()

    # caches ------------------------------------------------------------
    @property
    def _words(self):
        return self._wc

    @_words.setter
    def _words(self, v):
        self._wc, self._lc = {}, {}
        if self.doc is not None:
            self.fontbook = FontBook(self.doc)

    def invalidate(self, no=None):
        if no is None:
            self._words = {}
        else:
            self._wc.pop(no, None)
            self._lc.pop(no, None)

    # theme / background ---------------------------------------------------
    def set_bg(self):
        bg = {"light": "#e8ecf4", "night": "#14151c", "sepia": "#cdbf9f"}[self.theme]
        self.setStyleSheet(f"QScrollArea{{background:{bg};}}")
        self.container.setStyleSheet(f"background:{bg};")

    def set_theme(self, t):
        self.theme = t
        self.set_bg()
        for l in self.labels:
            l.pix, l.key = None, None
        self.render_visible()

    # document --------------------------------------------------------------
    def set_document(self, doc):
        self.close_editor(False)
        self.doc = doc
        self.hits, self.hit_i, self.sel = [], -1, None
        self._words = {}
        self.rebuild(0, fit=True)

    def rebuild(self, keep_page=None, fit=False):
        keep = self.cur_page if keep_page is None else keep_page
        for l in self.labels:
            l.setParent(None)
            l.deleteLater()
        self.labels = []
        if not self.doc:
            return
        for i, pg in enumerate(self.doc):
            r = pg.rect
            lab = PageLabel(self, i, r.width * self.zoom, r.height * self.zoom)
            self.lay.addWidget(lab, 0, Qt.AlignHCenter)
            self.labels.append(lab)
        self.container.adjustSize()

        def finish():
            if fit and self.doc:                       # choose fit-width zoom BEFORE the first render
                z = max(0.5, min((self.viewport().width() - 90) / self.doc[0].rect.width, 1.8))
                if abs(z - self.zoom) > 1e-3:
                    self.zoom = z
                    for l in self.labels:
                        r = self.doc[l.no].rect
                        l.resize_to(r.width * z, r.height * z)
                    self.container.adjustSize()
                    self.lay.activate()
                    self.zoomChanged.emit(z)
            self.scroll_to_page(keep)
            self.render_visible()
            if fit:                                    # safety: layout may not have been final yet
                QTimer.singleShot(150, self._refit_if_needed)
        QTimer.singleShot(0, finish)

    def _refit_if_needed(self):
        if self.doc and self.labels:
            z = max(0.5, min((self.viewport().width() - 90) / self.doc[0].rect.width, 1.8))
            if abs(z - self.zoom) > 0.06:
                self.set_zoom(z)

    def refresh_page(self, no):
        self.invalidate(no)
        if 0 <= no < len(self.labels):
            r = self.doc[no].rect
            self.labels[no].resize_to(r.width * self.zoom, r.height * self.zoom)
            self.render_visible()

    # zoom (debounced, no widget rebuild) ---------------------------------------
    def set_zoom(self, z, debounce=False):
        z = max(0.25, min(float(z), 6.0))
        if debounce:
            self._zoom_target = z
            self._ztimer.start()
        else:
            self._apply_zoom(z)

    def _apply_zoom(self, z):
        if z is None or abs(z - self.zoom) < 1e-3 or not self.labels:
            return
        cur = self.labels[min(self.cur_page, len(self.labels) - 1)]
        frac = (self.verticalScrollBar().value() - cur.y()) / max(cur.height(), 1)
        self.zoom = z
        for l in self.labels:
            r = self.doc[l.no].rect
            l.resize_to(r.width * z, r.height * z)
        self.container.adjustSize()
        self.lay.activate()
        self.verticalScrollBar().setValue(int(cur.y() + frac * cur.height()))
        self.render_visible()
        self.zoomChanged.emit(z)

    def fit_width(self):
        if self.doc:
            w = self.doc[0].rect.width
            self.set_zoom(max(0.5, min((self.viewport().width() - 90) / w, 1.8)))

    def scroll_to_page(self, no, offset=0):
        if 0 <= no < len(self.labels):
            self.verticalScrollBar().setValue(self.labels[no].y() - 6 + offset)

    def wheelEvent(self, e):
        if e.modifiers() & Qt.ControlModifier:
            base = self._zoom_target if self._ztimer.isActive() and self._zoom_target else self.zoom
            self.set_zoom(base * (1.1 if e.angleDelta().y() > 0 else 1 / 1.1), debounce=True)
            e.accept()
        else:
            super().wheelEvent(e)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self.lazy.start()

    # rendering: visible pages now, neighbours one-by-one while idle ---------------
    def render_visible(self):
        if not self.labels:
            return
        top, vh = self.verticalScrollBar().value(), self.viewport().height()
        best, best_vis, near = self.cur_page, -1, []
        for l in self.labels:
            y0, y1 = l.y(), l.y() + l.height()
            vis = min(y1, top + vh) - max(y0, top)
            if vis > best_vis:
                best, best_vis = l.no, vis
            if vis > 0:
                self.ensure(l)
            elif y1 > top - vh * 1.2 and y0 < top + vh * 2.2:
                near.append(l)
            elif l.pix is not None and (y1 < top - 3 * vh or y0 > top + 4 * vh):
                l.pix, l.key, l.img = None, None, None
        self._queue = [l for l in near if l.pix is None]
        if self._queue:
            QTimer.singleShot(0, self._prefetch)
        if best != self.cur_page:
            self.cur_page = best
            self.pageChanged.emit(best)

    def _prefetch(self):
        if self._queue:
            self.ensure(self._queue.pop(0))
            if self._queue:
                QTimer.singleShot(8, self._prefetch)

    def ensure(self, lab):
        key = (round(self.zoom, 3), self.theme, self.rev, lab.no)
        if lab.pix is not None and lab.key == key:
            return
        page = self.doc[lab.no]
        s = self.zoom * max(self.devicePixelRatioF(), 1.0)       # exact device pixels: sharp and fast
        s = min(s, 2400 / max(page.rect.width, 1))
        pix = page.get_pixmap(matrix=fitz.Matrix(s, s), alpha=False)
        img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
        if self.theme == "night":
            img = img.copy()
            img.invertPixels()
        elif self.theme == "sepia":
            img = img.copy()
            p = QPainter(img)
            p.setCompositionMode(QPainter.CompositionMode_Multiply)
            p.fillRect(img.rect(), QColor(244, 232, 205))
            p.end()
        pm = QPixmap.fromImage(img)
        pm.setDevicePixelRatio(s / self.zoom)
        lab.pix, lab.key, lab.img = pm, key, None
        lab.update()

    # text data (cached) -------------------------------------------------------
    def words(self, no):
        if no not in self._wc:
            self._wc[no] = self.doc[no].get_text("words", sort=True)
        return self._wc[no]

    def lines(self, no):
        """Visual text lines of a page: [{bbox, spans, block, idx, nlines}]"""
        if no not in self._lc:
            out = []
            for bi, b in enumerate(self.doc[no].get_text("dict")["blocks"]):
                if b["type"] != 0:
                    continue
                for li, l in enumerate(b["lines"]):
                    sp = [s for s in l["spans"] if s["text"] != ""]
                    if sp and abs(l["dir"][1]) < 0.01:
                        out.append(dict(bbox=fitz.Rect(l["bbox"]), spans=sp, block=bi, idx=li, nlines=len(b["lines"]),
                                        bbox_block=fitz.Rect(b["bbox"])))
            self._lc[no] = out
        return self._lc[no]

    def line_at(self, no, pt, pad=3):
        best, bd = None, 1e9
        for ln in self.lines(no):
            r = ln["bbox"]
            if r.x0 - pad <= pt.x <= r.x1 + pad and r.y0 - pad <= pt.y <= r.y1 + pad:
                d = abs(pt.y - (r.y0 + r.y1) / 2)
                if d < bd:
                    best, bd = ln, d
        return best

    def nearest_word(self, no, pt, maxd=1e9):
        best, bd = None, maxd
        x, y = pt.x, pt.y
        for i, w in enumerate(self.words(no)):
            dx = max(w[0] - x, 0, x - w[2])
            dy = max(w[1] - y, 0, y - w[3])
            d = (dx * dx + dy * dy) ** 0.5
            if d < bd:
                best, bd = i, d
                if d == 0:
                    break
        return best

    def line_rects(self, no, idxs):
        groups, ws = {}, self.words(no)
        for i in idxs:
            w = ws[i]
            r, k = fitz.Rect(w[:4]), (w[5], w[6])
            groups[k] = (groups[k] | r) if k in groups else r
        return list(groups.values())

    def selected_text(self):
        if not self.sel:
            return ""
        no, idxs = self.sel
        ws, out, last = self.words(no), [], None
        for i in idxs:
            k = (ws[i][5], ws[i][6])
            out.append((("\n" if k != last else " ") if last is not None else "") + ws[i][4])
            last = k
        return "".join(out)

    def clear_sel(self):
        self.sel = None
        for l in self.labels:
            if l.sel_rects or l.drag_rect:
                l.sel_rects, l.drag_rect = [], None
                l.update()

    # mouse ----------------------------------------------------------------------
    def on_press(self, lab, pt):
        self.close_editor(True)
        self.clear_sel()
        m, self.press_label, self.marquee = self.mode, lab, False
        if m in SEL_MODES:
            self.start_idx = self.nearest_word(lab.no, pt, 28)
            if self.start_idx is None:          # started on white space -> box selection
                self.marquee, self.drag_start = True, pt
        elif m == "edit":
            self.open_line_editor(lab, pt)
        elif m == "addtext":
            self.open_add_editor(lab, pt)
        elif m == "image":
            self.add_image(lab, pt)
        elif m == "erase":
            self.erase_at(lab, pt)
        elif m == "redact":
            self.drag_start = pt

    def on_double(self, lab, pt):
        if self.mode == "edit":
            self.close_editor(False)
            self.open_para_editor(lab, pt)
        elif self.mode == "select":
            i = self.nearest_word(lab.no, pt, 6)
            if i is not None:
                self.sel = (lab.no, [i])
                lab.sel_rects = self.line_rects(lab.no, [i])
                lab.update()

    def on_move(self, lab, pt, down):
        m = self.mode
        if m in SEL_MODES:
            now = time.monotonic()
            if not down and now - self._last_move > 0.03:
                self._last_move = now
                lab.setCursor(Qt.IBeamCursor if self.nearest_word(lab.no, pt, 5) is not None else Qt.ArrowCursor)
            if down and lab is self.press_label:
                if self.marquee and self.drag_start is not None:
                    r = fitz.Rect(min(self.drag_start.x, pt.x), min(self.drag_start.y, pt.y),
                                  max(self.drag_start.x, pt.x), max(self.drag_start.y, pt.y))
                    lab.drag_rect = r
                    idxs = [i for i, w in enumerate(self.words(lab.no))
                            if r.x0 <= (w[0] + w[2]) / 2 <= r.x1 and r.y0 <= (w[1] + w[3]) / 2 <= r.y1]
                    self.sel = (lab.no, idxs) if idxs else None
                    lab.sel_rects = self.line_rects(lab.no, idxs) if idxs else []
                    lab.update()
                elif self.start_idx is not None:
                    end = self.nearest_word(lab.no, pt)
                    if end is not None:
                        a, b = sorted((self.start_idx, end))
                        if not self.sel or self.sel[1][0] != a or self.sel[1][-1] != b:
                            idxs = list(range(a, b + 1))
                            self.sel = (lab.no, idxs)
                            lab.sel_rects = self.line_rects(lab.no, idxs)
                            lab.update()
        elif m == "redact":
            lab.setCursor(Qt.CrossCursor)
            if down and lab is self.press_label and self.drag_start is not None:
                lab.drag_rect = fitz.Rect(min(self.drag_start.x, pt.x), min(self.drag_start.y, pt.y),
                                          max(self.drag_start.x, pt.x), max(self.drag_start.y, pt.y))
                lab.update()
        elif m == "edit":
            now = time.monotonic()
            if now - self._last_move > 0.03:
                self._last_move = now
                ln = self.line_at(lab.no, pt)
                new = ln["bbox"] if ln else None
                if new != lab.hover_rect:
                    lab.hover_rect = new
                    lab.setCursor(Qt.IBeamCursor if ln else Qt.ArrowCursor)
                    lab.update()
        elif m in ("addtext", "image"):
            lab.setCursor(Qt.CrossCursor)
        else:
            lab.setCursor(Qt.ArrowCursor)

    def on_release(self, lab, pt):
        m = self.mode
        if m == "redact" and self.drag_start is not None and lab is self.press_label:
            r = lab.drag_rect
            lab.drag_rect, self.drag_start = None, None
            lab.update()
            if r and r.width > 4 and r.height > 4:
                from PySide6.QtWidgets import QMessageBox
                if QMessageBox.question(self, "Redact", "Ye hissa hamesha ke liye hata kar black kar diya jayega.\nContinue?") == QMessageBox.Yes:
                    self.modified.emit()
                    page = self.doc[lab.no]
                    page.add_redact_annot(r, fill=(0, 0, 0))
                    try:
                        page.apply_redactions(graphics=fitz.PDF_REDACT_LINE_ART_NONE)
                    except TypeError:
                        page.apply_redactions()
                    self.refresh_page(lab.no)
            return
        if self.marquee:
            lab.drag_rect, self.drag_start, self.marquee = None, None, False
            lab.update()
        if m in ("highlight", "underline", "strike") and self.sel and self.sel[0] == lab.no:
            self.annotate(lab.no, self.sel[1], m)

    def on_context(self, lab, pt, gpos):
        menu = QMenu(self)
        if self.sel:
            menu.addAction("Copy", self.copy_selection)
            menu.addSeparator()
            for name, key in (("Highlight", "highlight"), ("Underline", "underline"), ("Strikeout", "strike")):
                menu.addAction(name, lambda k=key: self.annotate(self.sel[0], self.sel[1], k))
        menu.addAction("Remove annotation here", lambda: self.erase_at(lab, pt))
        menu.exec(gpos)

    def copy_selection(self):
        t = self.selected_text()
        if t:
            QApplication.clipboard().setText(t)
            self.message.emit("Copied to clipboard")

    # annotations ----------------------------------------------------------------------
    def annotate(self, no, idxs, kind):
        rects = self.line_rects(no, idxs)
        if not rects:
            return
        self.modified.emit()
        page = self.doc[no]
        quads = [r.quad for r in rects]
        if kind == "highlight":
            a = page.add_highlight_annot(quads=quads)
            a.set_colors(stroke=self.hl_color)
        elif kind == "underline":
            a = page.add_underline_annot(quads=quads)
            a.set_colors(stroke=(0.1, 0.35, 0.95))
        else:
            a = page.add_strikeout_annot(quads=quads)
            a.set_colors(stroke=(0.9, 0.1, 0.1))
        a.update()
        self.clear_sel()
        self.refresh_page(no)

    def erase_at(self, lab, pt):
        page = self.doc[lab.no]
        probe = fitz.Rect(pt.x - 2, pt.y - 2, pt.x + 2, pt.y + 2)
        for a in page.annots() or []:
            if a.rect.intersects(probe):
                self.modified.emit()
                page.delete_annot(a)
                self.refresh_page(lab.no)
                return

    def add_image(self, lab, pt):
        path, _ = QFileDialog.getOpenFileName(self, "Insert image", "", "Images (*.png *.jpg *.jpeg *.bmp *.webp)")
        if not path:
            return
        from PIL import Image
        w, h = Image.open(path).size
        width = min(220.0, w)
        r = fitz.Rect(pt.x, pt.y, pt.x + width, pt.y + width * h / w)
        self.modified.emit()
        self.doc[lab.no].insert_image(r, filename=path)
        self.refresh_page(lab.no)

    # in-place editing -------------------------------------------------------------------------
    def _qt_family(self, font):
        f = (font or "").lower()
        if re.search(r"times|serif|roman|georgia|garamond|palatino|cambria|caladea|minion|book", f):
            return "Times New Roman"
        if re.search(r"cour|mono|consol", f):
            return "Courier New"
        return "Arial"

    def sample_bg(self, lab, rect):
        if lab.pix is None:
            return (1, 1, 1)
        img = lab.pix.toImage()
        s = img.width() / max(lab.pw, 1)
        x = min(max(0, int((rect.x0 - 2) * self.zoom * s)), img.width() - 1)
        y = min(max(0, int((rect.y0 - 2) * self.zoom * s)), img.height() - 1)
        c = img.pixelColor(x, y)
        if self.theme == "night":
            c = QColor(255 - c.red(), 255 - c.green(), 255 - c.blue())
        return (c.redF(), c.greenF(), c.blueF())

    def _check_page_ok(self, no):
        if self.doc[no].rotation:
            self.message.emit("Rotated page ko edit karne se pehle Rotate se seedha (0°) kar lein.")
            return False
        return True

    def open_line_editor(self, lab, pt):
        """Click = edit this LINE exactly where it is (same font / size / colour / position)."""
        if not self._check_page_ok(lab.no):
            return
        ln = self.line_at(lab.no, pt)
        if not ln:
            self.message.emit("Is jagah text nahi mila. Kisi text par click karein.")
            return
        spans, r, z = ln["spans"], ln["bbox"], self.zoom
        text = "".join(s["text"] for s in spans)
        sp = spans[0]
        info = dict(kind="line", lab=lab, line=ln, rect=r, old=text, page_w=self.doc[lab.no].rect.width)
        col = QColor.fromRgbF(*int_to_rgb(sp["color"]))
        bg = QColor.fromRgbF(*self.sample_bg(lab, r))
        ed = InlineEditor(lab, text, self._qt_family(sp["font"]), sp["size"] * z, col.name(), bg.name(), wrap=False,
                          min_h=int(r.height * z) + 4)
        w = max(r.width * z + 160, 220)
        ed.setGeometry(int(PAD + r.x0 * z - 2), int(PAD + r.y0 * z - 2), int(w), int(r.height * z) + 4)
        ed.committed.connect(lambda t, i=info: self.commit_line(t, i))
        ed.cancelled.connect(self.close_editor_widget)
        ed.show(); ed.setFocus(); ed.moveCursor(ed.textCursor().MoveOperation.End)
        self.editor = ed

    def commit_line(self, text, info):
        self.close_editor_widget()
        lab, ln, old = info["lab"], info["line"], info["old"]
        if text == old:
            return
        self.modified.emit()
        page, spans = self.doc[lab.no], ln["spans"]
        r = ln["bbox"]
        h = r.height
        _no_text_redact(page, [fitz.Rect(r.x0 - 0.6, r.y0 + h * 0.10, r.x1 + 0.6, r.y1 - h * 0.10)])
        lines_new = text.split("\n")
        first = spans[0]
        if any(ARABIC.search(t) for t in lines_new):
            spec = self.fontbook.spec(page, first["font"], first["flags"], text)
            put_wrapped(page, fitz.Rect(r.x0, r.y0, page.rect.x1 - 24, r.y1 + 4), text, spec, first["size"],
                        int_to_rgb(first["color"]), 0, baseline=first["origin"][1])
        else:
            centered = abs((r.x0 + r.x1) / 2 - info["page_w"] / 2) < 8 and ln["nlines"] == 1
            pitch = first["size"] * 1.2
            blk = self.lines(lab.no)
            same = [l for l in blk if l["block"] == ln["block"]]
            if len(same) > 1:
                ys = [l["spans"][0]["origin"][1] for l in same]
                pitch = abs(ys[1] - ys[0]) or pitch
            base_y = first["origin"][1]
            for k, line_text in enumerate(lines_new):
                parts = rebuild_spans(spans, line_text) if k == 0 else [(line_text, spans[-1])]
                total = 0.0
                specs = []
                for t, st in parts:
                    if t:
                        sp_ = self.fontbook.spec(page, st["font"], st["flags"], t)
                        specs.append((t, st, sp_))
                        total += sp_["font"].text_length(t, fontsize=st["size"])
                x = ((r.x0 + r.x1) / 2 - total / 2) if centered else first["origin"][0]
                for t, st, sp_ in specs:
                    FontBook.register(page, sp_)
                    page.insert_text(fitz.Point(x, base_y), t, fontname=sp_["name"], fontsize=st["size"],
                                     color=int_to_rgb(st["color"]))
                    x += sp_["font"].text_length(t, fontsize=st["size"])
                base_y += pitch
        self.refresh_page(lab.no)

    def open_para_editor(self, lab, pt):
        """Double-click = edit the whole paragraph (text re-flows inside the same box)."""
        if not self._check_page_ok(lab.no):
            return
        ln = self.line_at(lab.no, pt)
        if not ln:
            return
        group = [l for l in self.lines(lab.no) if l["block"] == ln["block"]]
        r = fitz.Rect(ln["bbox_block"])
        z = self.zoom
        texts = ["".join(s["text"] for s in l["spans"]) for l in group]
        widths = [l["bbox"].width for l in group]
        unwrap = len(group) > 1 and all(w >= 0.86 * r.width for w in widths[:-1])
        text = " ".join(t.strip() for t in texts) if unwrap else "\n".join(texts)
        sp = group[0]["spans"][0]
        align = 0
        if len(group) == 1 and abs((r.x0 + r.x1) / 2 - self.doc[lab.no].rect.width / 2) < 8:
            align = 1
        elif len(group) > 2 and max(l["bbox"].x1 for l in group[:-1]) - min(l["bbox"].x1 for l in group[:-1]) < 2.0:
            align = 3
        info = dict(kind="para", lab=lab, group=group, rect=r, old=text, align=align, unwrap=unwrap)
        col = QColor.fromRgbF(*int_to_rgb(sp["color"]))
        bg = QColor.fromRgbF(*self.sample_bg(lab, r))
        ed = InlineEditor(lab, text, self._qt_family(sp["font"]), sp["size"] * z, col.name(), bg.name(),
                          border="#db2777", wrap=True, min_h=int(r.height * z) + 4)
        ed.setGeometry(int(PAD + r.x0 * z - 2), int(PAD + r.y0 * z - 2), int(r.width * z + 6), int(r.height * z) + 4)
        ed.committed.connect(lambda t, i=info: self.commit_para(t, i))
        ed.cancelled.connect(self.close_editor_widget)
        ed.show(); ed.setFocus(); ed.selectAll()
        self.editor = ed

    def commit_para(self, text, info):
        self.close_editor_widget()
        lab, group, r = info["lab"], info["group"], info["rect"]
        if " ".join(text.split()) == " ".join(info["old"].split()):
            return
        self.modified.emit()
        page = self.doc[lab.no]
        _no_text_redact(page, [fitz.Rect(l["bbox"].x0 - 0.6, l["bbox"].y0 + l["bbox"].height * 0.1,
                                         l["bbox"].x1 + 0.6, l["bbox"].y1 - l["bbox"].height * 0.1) for l in group])
        if text.strip():
            sp = group[0]["spans"][0]
            spec = self.fontbook.spec(page, sp["font"], sp["flags"], text)
            lh = None
            if len(group) > 1:
                ys = [l["spans"][0]["origin"][1] for l in group]
                lh = max(1.0, abs(ys[1] - ys[0]) / sp["size"])
            box = fitz.Rect(r.x0, r.y0, r.x1 + 1.5, r.y1 + sp["size"] * 0.4)
            put_wrapped(page, box, text, spec, sp["size"], int_to_rgb(sp["color"]), info["align"], lh,
                        baseline=sp["origin"][1])
        self.refresh_page(lab.no)

    # add text -----------------------------------------------------------------------------------------
    def open_add_editor(self, lab, pt):
        z = self.zoom
        col = QColor.fromRgbF(*self.text_color)
        ed = InlineEditor(lab, "", "Arial", self.text_size * z, col.name(), "rgba(255,255,255,235)", "#ec4899",
                          wrap=True, min_h=int(self.text_size * z * 1.6))
        ed.setGeometry(int(PAD + pt.x * z - 3), int(PAD + pt.y * z - 3), int(280 * z / 1.3), int(self.text_size * z * 1.7))
        info = dict(pt=pt, lab=lab)
        ed.committed.connect(lambda t, i=info: self.commit_add(t, i))
        ed.cancelled.connect(self.close_editor_widget)
        ed.show(); ed.setFocus()
        self.editor = ed

    def commit_add(self, text, info):
        ed = self.editor
        w = (ed.width() / self.zoom) if ed else 260
        self.close_editor_widget()
        if not text.strip():
            return
        lab, pt = info["lab"], info["pt"]
        self.modified.emit()
        box = fitz.Rect(pt.x, pt.y, pt.x + w, pt.y + self.text_size * 1.3)
        put_text(self.doc[lab.no], box, text, "arial", 0, self.text_size, self.text_color, 0)
        self.refresh_page(lab.no)

    def close_editor_widget(self):
        if self.editor:
            ed, self.editor = self.editor, None
            ed._done = True
            ed.hide()
            ed.deleteLater()

    def close_editor(self, commit=True):
        if self.editor:
            if commit:
                self.editor.finish(True)
            else:
                self.close_editor_widget()

    # search ------------------------------------------------------------------------------------------------
    def search(self, text):
        for l in self.labels:
            l.hits, l.cur_hit = [], None
            l.update()
        self.hits, self.hit_i = [], -1
        if not self.doc or not text.strip():
            return 0
        for i, pg in enumerate(self.doc):
            rs = pg.search_for(text)
            self.labels[i].hits = rs
            self.hits += [(i, r) for r in rs]
            self.labels[i].update()
        if self.hits:
            self.step_hit(1)
        return len(self.hits)

    def step_hit(self, d):
        if not self.hits:
            return
        self.hit_i = (self.hit_i + d) % len(self.hits)
        no, r = self.hits[self.hit_i]
        for l in self.labels:
            l.cur_hit = r if l.no == no else None
            l.update()
        self.verticalScrollBar().setValue(int(self.labels[no].y() + PAD + r.y0 * self.zoom - self.viewport().height() * 0.3))
        return self.hit_i + 1, len(self.hits)
