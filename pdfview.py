"""HD continuous PDF viewer with highlight, inline text editing and annotations."""
import os, re, sys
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
    if re.search(r"times|serif|roman|georgia|garamond|palatino|cambria|minion|book", low):
        b = ("tiro", "tibo", "tiit", "tibi")
    elif re.search(r"cour|mono|consol", low):
        b = ("cour", "cobo", "coit", "cobi")
    else:
        b = ("helv", "hebo", "heit", "hebi")
    return ("base", b[idx])


def put_text(page, rect, text, name="", flags=0, size=12.0, color=(0, 0, 0), align=0):
    """Insert (wrapped) text into rect; grows downward / shrinks font if needed."""
    unicode_needed = any(ord(ch) > 255 for ch in text)
    spec = pick_font(name, flags, unicode_needed)
    if re.search(r"[\u0590-\u08FF]", text) and spec[0] == "file":
        try:
            rtl = len(re.findall(r"[\u0590-\u08FF]", text)) > len(text) / 2
            fam = os.path.basename(spec[1])
            css = ("@font-face{font-family:zf;src:url(%s);}*{font-family:zf;font-size:%.1fpt;color:rgb(%d,%d,%d);}"
                   % (fam, size, *[int(c * 255) for c in color]))
            body = "<br>".join(text.replace("&", "&amp;").replace("<", "&lt;").split("\n"))
            html = f'<div dir="{"rtl" if rtl else "ltr"}" style="text-align:{"right" if rtl else "left"}">{body}</div>'
            page.insert_htmlbox(fitz.Rect(rect), html, css=css, archive=fitz.Archive(os.path.dirname(spec[1])))
            return True
        except Exception:
            pass
    kw = dict(fontsize=size, color=color, align=align)
    if spec[0] == "file":
        kw.update(fontname="zf", fontfile=spec[1])
    else:
        kw.update(fontname=spec[1])
    r = fitz.Rect(rect)
    limit = page.rect.y1 - 14
    s = size
    for _ in range(40):
        kw["fontsize"] = s
        try:
            if page.insert_textbox(r, text, **kw) >= 0:
                return True
        except Exception:
            break
        if r.y1 + s * 1.25 <= limit:
            r.y1 += s * 1.25          # grow downward for new lines
        else:
            s *= 0.94                  # then shrink
            if s < 4:
                break
    return False


def int_to_rgb(c):
    return (((c >> 16) & 255) / 255, ((c >> 8) & 255) / 255, (c & 255) / 255)


# ---------------------------------------------------------------- inline editor
class InlineEditor(QPlainTextEdit):
    committed = Signal(str)
    cancelled = Signal()

    def __init__(self, parent, text, font_family, px, color, bg, border="#4f46e5"):
        super().__init__(parent)
        self._done = False
        self.setPlainText(text)
        f = QFont(font_family)
        f.setPixelSize(max(6, int(px)))
        self.setFont(f)
        self.setStyleSheet(
            f"QPlainTextEdit{{background:{bg};color:{color};border:2px solid {border};"
            f"border-radius:3px;padding:0px;selection-background-color:#c7d2fe;}}")
        self.document().setDocumentMargin(1)
        self.setLineWrapMode(QPlainTextEdit.WidgetWidth)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setToolTip("Ctrl+Enter = apply   |   Esc = cancel   |   Enter = new line")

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
        self.pix = None
        self.key = None
        self.img = None
        self.hits, self.cur_hit = [], None
        self.sel_rects, self.drag_rect = [], None
        self.setFixedSize(int(w) + 2 * PAD, int(h) + 2 * PAD)
        self.setMouseTracking(True)

    def paintEvent(self, e):
        p = QPainter(self)
        p.setRenderHint(QPainter.SmoothPixmapTransform)
        p.setPen(Qt.NoPen)
        for i in range(1, 8):
            p.setBrush(QColor(20, 20, 60, max(2, 20 - i * 2)))
            p.drawRoundedRect(QRect(PAD - i, PAD - i + 3, int(self.pw) + 2 * i, int(self.ph) + 2 * i), 3, 3)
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

    def mouseMoveEvent(self, e):
        self.view.on_move(self, self.pt(e), bool(e.buttons() & Qt.LeftButton))

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.LeftButton:
            self.view.on_release(self, self.pt(e))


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
        self.doc, self.labels = None, []
        self.zoom, self.mode, self.theme = 1.3, "select", "light"
        self.hl_color = (1.0, 0.92, 0.15)
        self.text_size, self.text_color = 14, (0, 0, 0)
        self._words, self.cur_page = {}, 0
        self.sel = None            # (page_no, [word indexes])
        self.start_idx, self.press_label = None, None
        self.drag_start = None
        self.hits, self.hit_i = [], -1
        self.editor = None
        self.rev = 0
        self.lazy = QTimer(self)
        self.lazy.setSingleShot(True)
        self.lazy.setInterval(25)
        self.lazy.timeout.connect(self.render_visible)
        self.verticalScrollBar().valueChanged.connect(lambda *_: self.lazy.start())
        self.set_bg()

    # ---- theme / background
    def set_bg(self):
        bg = {"light": "#e8ecf4", "night": "#14151c", "sepia": "#cdbf9f"}[self.theme]
        self.setStyleSheet(f"QScrollArea{{background:{bg};}}")
        self.container.setStyleSheet(f"background:{bg};")

    def set_theme(self, t):
        self.theme = t
        self.set_bg()
        for l in self.labels:
            l.pix = None
            l.key = None
        self.render_visible()

    # ---- document
    def set_document(self, doc):
        self.close_editor(False)
        self.doc = doc
        self.hits, self.hit_i, self.sel, self._words = [], -1, None, {}
        self.rebuild(0)

    def rebuild(self, keep_page=None):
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
        QTimer.singleShot(0, lambda: (self.scroll_to_page(keep), self.render_visible()))

    def refresh_page(self, no):
        self._words.pop(no, None)
        if 0 <= no < len(self.labels):
            lab = self.labels[no]
            r = self.doc[no].rect
            lab.pw, lab.ph = r.width * self.zoom, r.height * self.zoom
            lab.setFixedSize(int(lab.pw) + 2 * PAD, int(lab.ph) + 2 * PAD)
            lab.pix, lab.key = None, None
            self.render_visible()

    def set_zoom(self, z, anchor=True):
        z = max(0.25, min(float(z), 6.0))
        if abs(z - self.zoom) < 1e-3:
            return
        self.zoom = z
        self.rebuild()
        self.zoomChanged.emit(z)

    def fit_width(self):
        if not self.doc:
            return
        w = self.doc[0].rect.width
        self.set_zoom(max(0.5, min((self.viewport().width() - 90) / w, 1.8)))

    def scroll_to_page(self, no, offset=0):
        if 0 <= no < len(self.labels):
            self.verticalScrollBar().setValue(self.labels[no].y() - 6 + offset)

    def wheelEvent(self, e):
        if e.modifiers() & Qt.ControlModifier:
            self.set_zoom(self.zoom * (1.1 if e.angleDelta().y() > 0 else 1 / 1.1))
            e.accept()
        else:
            super().wheelEvent(e)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self.lazy.start()

    # ---- rendering
    def render_visible(self):
        if not self.labels:
            return
        top = self.verticalScrollBar().value()
        vh = self.viewport().height()
        best, best_vis = self.cur_page, -1
        for l in self.labels:
            y0, y1 = l.y(), l.y() + l.height()
            if y1 > top - vh and y0 < top + 2 * vh:
                self.ensure(l)
            elif l.pix is not None and (y1 < top - 4 * vh or y0 > top + 5 * vh):
                l.pix, l.key, l.img = None, None, None
            vis = min(y1, top + vh) - max(y0, top)
            if vis > best_vis:
                best, best_vis = l.no, vis
        if best != self.cur_page:
            self.cur_page = best
            self.pageChanged.emit(best)

    def ensure(self, lab):
        key = (round(self.zoom, 3), self.theme, self.rev, lab.no)
        if lab.pix is not None and lab.key == key:
            return
        page = self.doc[lab.no]
        dpr = max(self.devicePixelRatioF(), 2.0)
        s = self.zoom * dpr
        s = min(s, 4200 / max(page.rect.width, 1))
        pix = page.get_pixmap(matrix=fitz.Matrix(s, s), alpha=False)
        img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
        if self.theme == "night":
            img.invertPixels()
        elif self.theme == "sepia":
            p = QPainter(img)
            p.setCompositionMode(QPainter.CompositionMode_Multiply)
            p.fillRect(img.rect(), QColor(244, 232, 205))
            p.end()
        pm = QPixmap.fromImage(img)
        pm.setDevicePixelRatio(s / self.zoom)
        lab.pix, lab.key, lab.img = pm, key, img
        lab.update()

    # ---- text helpers
    def words(self, no):
        if no not in self._words:
            self._words[no] = self.doc[no].get_text("words")
        return self._words[no]

    @staticmethod
    def _dist(r, pt):
        dx = max(r.x0 - pt.x, 0, pt.x - r.x1)
        dy = max(r.y0 - pt.y, 0, pt.y - r.y1)
        return (dx * dx + dy * dy) ** 0.5

    def nearest_word(self, no, pt, maxd=1e9):
        best, bd = None, maxd
        for i, w in enumerate(self.words(no)):
            d = self._dist(fitz.Rect(w[:4]), pt)
            if d < bd:
                best, bd = i, d
        return best

    def line_rects(self, no, idxs):
        groups = {}
        ws = self.words(no)
        for i in idxs:
            w = ws[i]
            r = fitz.Rect(w[:4])
            k = (w[5], w[6])
            groups[k] = (groups[k] | r) if k in groups else r
        return list(groups.values())

    def selected_text(self):
        if not self.sel:
            return ""
        no, idxs = self.sel
        ws = self.words(no)
        out, last = [], None
        for i in idxs:
            k = (ws[i][5], ws[i][6])
            out.append(("\n" if last and k != last else " ") + ws[i][4] if out else ws[i][4])
            last = k
        return "".join(out)

    def clear_sel(self):
        self.sel = None
        for l in self.labels:
            if l.sel_rects or l.drag_rect:
                l.sel_rects, l.drag_rect = [], None
                l.update()

    # ---- mouse handling
    def on_press(self, lab, pt):
        self.close_editor(True)
        self.clear_sel()
        m = self.mode
        self.press_label = lab
        if m in ("select", "highlight", "underline", "strike"):
            self.start_idx = self.nearest_word(lab.no, pt, 40)
        elif m == "edit":
            self.open_edit_editor(lab, pt)
        elif m == "addtext":
            self.open_add_editor(lab, pt)
        elif m == "image":
            self.add_image(lab, pt)
        elif m == "erase":
            self.erase_at(lab, pt)
        elif m == "redact":
            self.drag_start = pt

    def on_move(self, lab, pt, down):
        m = self.mode
        if m in ("select", "highlight", "underline", "strike"):
            inside = self.nearest_word(lab.no, pt, 6) is not None
            lab.setCursor(Qt.IBeamCursor if inside else Qt.ArrowCursor)
            if down and lab is self.press_label and self.start_idx is not None:
                end = self.nearest_word(lab.no, pt)
                if end is not None:
                    a, b = sorted((self.start_idx, end))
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
            lab.setCursor(Qt.IBeamCursor if self.block_at(lab.no, pt) else Qt.ArrowCursor)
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
        if m in ("highlight", "underline", "strike") and self.sel and self.sel[0] == lab.no:
            self.annotate(lab.no, self.sel[1], m)
            self.clear_sel()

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

    # ---- annotations
    def annotate(self, no, idxs, kind):
        self.modified.emit()   # snapshot hook (called BEFORE change by main window)
        page = self.doc[no]
        quads = [r.quad for r in self.line_rects(no, idxs)]
        if not quads:
            return
        if kind == "redact":     # permanent black-out: the text is really removed from the file
            for r in self.line_rects(no, idxs):
                page.add_redact_annot(r + (-1, -1, 1, 1), fill=(0, 0, 0))
            try:
                page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)
            except TypeError:
                page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)
            self.clear_sel()
            self.refresh_page(no)
            return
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
        for a in page.annots() or []:
            if a.rect.contains(pt) or a.rect.intersects(fitz.Rect(pt.x - 2, pt.y - 2, pt.x + 2, pt.y + 2)):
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

    # ---- inline editing
    def block_at(self, no, pt):
        page = self.doc[no]
        for b in page.get_text("dict")["blocks"]:
            if b["type"] == 0 and (fitz.Rect(b["bbox"]) + (-4, -4, 4, 4)).contains(pt):
                return b
        return None

    def sample_bg(self, lab, rect):
        if lab.img is None:
            return (1, 1, 1)
        s = lab.img.width() / (lab.pw)
        x = max(0, int((rect.x0 - 2) * self.zoom * s))
        y = max(0, int((rect.y0 - 2) * self.zoom * s))
        c = lab.img.pixelColor(min(x, lab.img.width() - 1), min(y, lab.img.height() - 1))
        if self.theme == "night":
            c = QColor(255 - c.red(), 255 - c.green(), 255 - c.blue())
        return (c.redF(), c.greenF(), c.blueF())

    def open_edit_editor(self, lab, pt):
        b = self.block_at(lab.no, pt)
        if not b:
            self.message.emit("Is jagah text nahi mila. Kisi text par click karein.")
            return
        r = fitz.Rect(b["bbox"])
        lines = b["lines"]
        texts = ["".join(s["text"] for s in l["spans"]) for l in lines]
        widths = [fitz.Rect(l["bbox"]).width for l in lines]
        unwrap = len(lines) > 1 and all(w >= 0.86 * r.width for w in widths[:-1])
        text = " ".join(t.strip() for t in texts) if unwrap else "\n".join(texts)
        sp = lines[0]["spans"][0]
        info = dict(rect=r, name=sp["font"], flags=sp["flags"], size=sp["size"],
                    color=int_to_rgb(sp["color"]), single=len(lines) == 1,
                    align=0, lab=lab, bg=self.sample_bg(lab, r), unwrap=unwrap)
        page_w = self.doc[lab.no].rect.width
        if len(lines) == 1 and abs((r.x0 + r.x1) / 2 - page_w / 2) < 8:
            info["align"] = 1                                   # centred heading
        elif len(lines) > 2:
            rights = [fitz.Rect(l["bbox"]).x1 for l in lines[:-1]]
            if max(rights) - min(rights) < 2.0:
                info["align"] = 3                               # justified paragraph
        z = self.zoom
        width = r.width * z + (160 if info["single"] else 14)
        height = max(r.height * z + 8, sp["size"] * z * 1.6)
        fam = "Times New Roman" if re.search(r"times|serif|roman|georgia", sp["font"].lower()) else \
            ("Courier New" if re.search(r"cour|mono", sp["font"].lower()) else "Arial")
        col = QColor.fromRgbF(*info["color"])
        bg = QColor.fromRgbF(*info["bg"])
        ed = InlineEditor(lab, text, fam, sp["size"] * z * 1.0, col.name(), bg.name())
        ed.setGeometry(int(PAD + r.x0 * z - 4), int(PAD + r.y0 * z - 3), int(width), int(height))
        ed.committed.connect(lambda t, i=info: self.commit_edit(t, i))
        ed.cancelled.connect(self.close_editor_widget)
        ed.show()
        ed.setFocus()
        ed.selectAll()
        self.editor = ed

    def commit_edit(self, text, info):
        self.close_editor_widget()
        r, lab = info["rect"], info["lab"]
        old = None
        page = self.doc[lab.no]
        old = page.get_textbox(r).strip()
        if text.strip() == old.strip() or (info["unwrap"] and " ".join(old.split()) == " ".join(text.split())):
            return
        self.modified.emit()
        pad = fitz.Rect(r.x0 - 1.5, r.y0 - 1, r.x1 + 1.5, r.y1 + 1)
        page.add_redact_annot(pad, fill=info["bg"])
        try:
            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)
        except TypeError:
            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)
        if text.strip():
            box = fitz.Rect(r)
            if info["single"] and info["align"] == 1:
                cx = (r.x0 + r.x1) / 2
                half = min(cx - 30, page.rect.x1 - 30 - cx)
                box.x0, box.x1 = cx - half, cx + half
            elif info["single"]:
                box.x1 = max(box.x1, min(page.rect.x1 - 24, box.x0 + 700))
            box.x1 += 2
            box.y1 += info["size"] * 0.35
            box.y0 -= info["size"] * 0.12
            put_text(page, box, text, info["name"], info["flags"], info["size"], info["color"], info["align"])
        self._words.pop(lab.no, None)
        self.refresh_page(lab.no)

    def open_add_editor(self, lab, pt):
        z = self.zoom
        col = QColor.fromRgbF(*self.text_color)
        ed = InlineEditor(lab, "", "Arial", self.text_size * z, col.name(), "rgba(255,255,255,235)", "#ec4899")
        ed.setGeometry(int(PAD + pt.x * z - 3), int(PAD + pt.y * z - 3), int(280 * z / 1.3), int(max(60, self.text_size * z * 3)))
        info = dict(pt=pt, lab=lab)
        ed.committed.connect(lambda t, i=info: self.commit_add(t, i))
        ed.cancelled.connect(self.close_editor_widget)
        ed.show()
        ed.setFocus()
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

    # ---- search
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
