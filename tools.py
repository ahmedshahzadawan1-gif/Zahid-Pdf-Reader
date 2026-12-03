"""Conversion tool registry + the 'Add file -> convert' page."""
import os, subprocess, sys, tempfile
from PySide6.QtCore import Qt, QThread, Signal, QUrl, QSize
from PySide6.QtGui import QDesktopServices, QColor
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QFrame, QFileDialog,
                               QProgressBar, QComboBox, QLineEdit, QListWidget, QListWidgetItem,
                               QAbstractItemView, QMessageBox)
import converters as cv
import qtawesome as qta

PDF, DOCX, XLSX, PPTX = "*.pdf", "*.docx *.doc", "*.xlsx *.xlsm *.xls", "*.pptx *.ppt"
IMGS = "*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff"


def unique(path):
    base, ext = os.path.splitext(path)
    n, p = 1, path
    while os.path.exists(p):
        p = f"{base} ({n}){ext}"
        n += 1
    return p


def stem(f):
    return os.path.splitext(os.path.basename(f))[0]


def ocr_note(used):
    if used:
        return "Text recognised - cells / text are fully editable"
    return ("Image mein text nahi mila, isliye image embed ki gayi" if cv.ocr_available()
            else "OCR engine load nahi hua, isliye image embed ki gayi")


def t_ocr(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + "_searchable.pdf")); n = cv.make_searchable(f[0], out)
    return [out], (f"{n} text lines recognised - ab search, copy aur highlight kar sakte hain" if n else "Is PDF mein pehle se text hai")

def t_pdf2txt(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + ".txt")); cv.pdf_to_text(f[0], out); return [out], ""

def t_watermark(f, d, o):
    if not o.get("text"): raise RuntimeError("Watermark ka text likhein.")
    out = unique(os.path.join(d, stem(f[0]) + "_watermarked.pdf")); cv.add_watermark(f[0], out, o["text"], o.get("opacity", 0.18)); return [out], ""

def t_pagenum(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + "_numbered.pdf")); cv.add_page_numbers(f[0], out, o.get("pos", "bottom-center")); return [out], ""


BATCH = {"pdf2word", "pdf2ppt", "pdf2excel", "pdf2img", "word2pdf", "ppt2pdf", "excel2pdf", "word2excel",
         "excel2word", "compress", "protect", "unlock", "ocr", "pdf2txt", "watermark", "pagenum", "img2txt"}


def run_batch(fn):
    """Single tools also accept many files at once (batch mode)."""
    def w(files, d, o):
        if len(files) == 1:
            return fn(files, d, o)
        outs, bad = [], []
        for f in files:
            try:
                outs += fn([f], d, o)[0]
            except Exception as ex:
                bad.append(f"{os.path.basename(f)}: {ex}")
        if not outs:
            raise RuntimeError("; ".join(bad))
        return outs, f"{len(outs)} of {len(files)} files converted" + (("   |   Failed: " + "; ".join(bad)) if bad else "")
    return w


# --- tool functions: fn(files, outdir, opts) -> (list_of_outputs, note) -------------
def t_pdf2word(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + ".docx")); cv.pdf_to_word(f[0], out); return [out], ""

def t_pdf2ppt(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + ".pptx")); cv.pdf_to_ppt(f[0], out, o.get("mode", 0) == 0); return [out], ""

def t_pdf2excel(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + ".xlsx")); cv.pdf_to_excel(f[0], out); return [out], ""

def t_pdf2img(f, d, o):
    folder = unique(os.path.join(d, stem(f[0]) + " images"))
    outs = cv.pdf_to_images(f[0], folder, o.get("fmt", "png"), o.get("dpi", 200))
    return [folder], f"{len(outs)} image(s) saved"

def t_office2pdf(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + ".pdf")); eng = cv.office_to_pdf(f[0], out)
    return [out], f"Engine: {eng}"

def t_img2pdf(f, d, o):
    out = unique(os.path.join(d, (stem(f[0]) if len(f) == 1 else "images") + ".pdf")); cv.images_to_pdf(f, out); return [out], ""

def t_img2word(f, d, o):
    out = unique(os.path.join(d, (stem(f[0]) if len(f) == 1 else "images") + ".docx")); ocr = cv.images_to_word(f, out)
    return [out], ocr_note(ocr)

def t_img2ppt(f, d, o):
    out = unique(os.path.join(d, (stem(f[0]) if len(f) == 1 else "images") + ".pptx"))
    ocr = cv.images_to_ppt(f, out, o.get("mode", 0) == 0)
    return [out], ("Text recognised - every text box is editable in PowerPoint" if ocr else "Images slides par rakh di gayi")

def t_img2excel(f, d, o):
    out = unique(os.path.join(d, (stem(f[0]) if len(f) == 1 else "images") + ".xlsx")); ocr = cv.images_to_excel(f, out)
    return [out], ocr_note(ocr)

def t_word2excel(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + ".xlsx")); cv.word_to_excel(f[0], out); return [out], ""

def t_excel2word(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + ".docx")); cv.excel_to_word(f[0], out); return [out], ""

def t_img2txt(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + ".txt")); n = cv.image_to_text(f[0], out); return [out], f"{n} line(s) of text extracted"

def t_merge(f, d, o):
    out = unique(os.path.join(d, "merged.pdf")); cv.merge_pdfs(f, out); return [out], f"{len(f)} PDFs merged"

def t_split(f, d, o):
    folder = unique(os.path.join(d, stem(f[0]) + " pages")); os.makedirs(folder)
    n = cv.split_pdf(f[0], folder); return [folder], f"{n} pages saved as separate PDFs"

def t_compress(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + "_compressed.pdf")); a, b = cv.compress_pdf(f[0], out)
    return [out], f"{a/1024:.0f} KB  →  {b/1024:.0f} KB"

def t_protect(f, d, o):
    if not o.get("password"): raise RuntimeError("Pehle password likhein.")
    out = unique(os.path.join(d, stem(f[0]) + "_protected.pdf")); cv.protect_pdf(f[0], out, o["password"]); return [out], "Password lag gaya"

def t_unlock(f, d, o):
    out = unique(os.path.join(d, stem(f[0]) + "_unlocked.pdf")); cv.unlock_pdf(f[0], out, o.get("password", "")); return [out], ""


# id, title, subtitle, icon, color, file filter, multiple, fn, section
TOOLS = [
    ("pdf2word", "PDF to Word", "Convert PDF into an editable Word document", "mdi6.file-word-box", "#2b579a", PDF, False, t_pdf2word, "PDF  →  Office"),
    ("pdf2ppt", "PDF to PowerPoint", "Turn every PDF page into a PowerPoint slide", "mdi6.file-powerpoint-box", "#d24726", PDF, False, t_pdf2ppt, "PDF  →  Office"),
    ("pdf2excel", "PDF to Excel", "Extract tables and text into an Excel workbook", "mdi6.file-excel-box", "#217346", PDF, False, t_pdf2excel, "PDF  →  Office"),
    ("pdf2img", "PDF to Image", "Save each PDF page as a high-quality PNG / JPG", "mdi6.file-image", "#8b5cf6", PDF, False, t_pdf2img, "PDF  →  Office"),
    ("word2pdf", "Word to PDF", "Convert .docx documents to PDF", "mdi6.file-word-box", "#2b579a", DOCX, False, t_office2pdf, "Office  →  PDF"),
    ("ppt2pdf", "PowerPoint to PDF", "Convert presentations to PDF", "mdi6.file-powerpoint-box", "#d24726", PPTX, False, t_office2pdf, "Office  →  PDF"),
    ("excel2pdf", "Excel to PDF", "Convert spreadsheets to PDF", "mdi6.file-excel-box", "#217346", XLSX, False, t_office2pdf, "Office  →  PDF"),
    ("img2pdf", "Image to PDF", "Combine one or more images into a PDF", "mdi6.file-image", "#8b5cf6", IMGS, True, t_img2pdf, "Office  →  PDF"),
    ("img2word", "Image to Word", "Image to Word (text via OCR if available)", "mdi6.image-text", "#2b579a", IMGS, True, t_img2word, "Image Tools"),
    ("img2ppt", "Image to PowerPoint", "Put images on PowerPoint slides", "mdi6.image-area", "#d24726", IMGS, True, t_img2ppt, "Image Tools"),
    ("img2excel", "Image to Excel", "Image to Excel (table text via OCR if available)", "mdi6.table-large", "#217346", IMGS, True, t_img2excel, "Image Tools"),
    ("word2excel", "Word to Excel", "Move Word tables and text into Excel", "mdi6.swap-horizontal-bold", "#0ea5e9", DOCX, False, t_word2excel, "Word  ↔  Excel"),
    ("excel2word", "Excel to Word", "Move Excel sheets into a Word document", "mdi6.swap-horizontal-bold", "#0ea5e9", XLSX, False, t_excel2word, "Word  ↔  Excel"),
    ("img2txt", "Image to Text", "Read text from a photo or screenshot (OCR)", "mdi6.text-recognition", "#06b6d4", IMGS, False, t_img2txt, "Smart OCR Tools"),
    ("merge", "Merge PDF", "Join several PDFs into one file", "mdi6.call-merge", "#ec4899", PDF, True, t_merge, "PDF Tools"),
    ("split", "Split PDF", "Save every page as its own PDF", "mdi6.call-split", "#f59e0b", PDF, False, t_split, "PDF Tools"),
    ("compress", "Compress PDF", "Reduce the size of a PDF file", "mdi6.arrow-collapse-all", "#14b8a6", PDF, False, t_compress, "PDF Tools"),
    ("ocr", "Scanned PDF to Searchable (OCR)", "Scanned PDF mein search, copy aur highlight chalane ke liye", "mdi6.text-recognition", "#06b6d4", PDF, False, t_ocr, "PDF Tools"),
    ("pdf2txt", "PDF to Text", "Extract all text (scanned pages use OCR)", "mdi6.file-document-outline", "#64748b", PDF, False, t_pdf2txt, "PDF Tools"),
    ("watermark", "Add Watermark", "Stamp a diagonal text watermark on every page", "mdi6.water", "#0ea5e9", PDF, False, t_watermark, "PDF Tools"),
    ("pagenum", "Add Page Numbers", "Number every page of your PDF", "mdi6.numeric", "#f97316", PDF, False, t_pagenum, "PDF Tools"),
    ("protect", "Protect PDF", "Lock a PDF with a password", "mdi6.lock", "#ef4444", PDF, False, t_protect, "PDF Tools"),
    ("unlock", "Unlock PDF", "Remove the password from a PDF", "mdi6.lock-open-variant", "#22c55e", PDF, False, t_unlock, "PDF Tools"),
]
TOOL_BY_ID = {t[0]: t for t in TOOLS}


def ic(name, color="#ffffff"):
    try:
        return qta.icon(name, color=color)
    except Exception:
        return qta.icon("mdi6.file", color=color)


class Job(QThread):
    done = Signal(list, str)
    failed = Signal(str)

    def __init__(self, fn, files, outdir, opts, batch=False):
        super().__init__()
        self.fn, self.files, self.outdir, self.opts, self.batch = fn, files, outdir, opts, batch

    def run(self):
        try:
            os.makedirs(self.outdir, exist_ok=True)
            if not self.batch:
                outs, note = self.fn(self.files, self.outdir, self.opts)
                self.done.emit(outs, note)
                return
            outs, notes, fails = [], [], []
            for f in self.files:
                try:
                    o, n = self.fn([f], self.outdir, self.opts)
                    outs += o
                    if n and len(self.files) == 1:
                        notes.append(n)
                except Exception as ex:
                    fails.append(f"{os.path.basename(f)}: {ex}")
            if not outs:
                raise RuntimeError("\n".join(fails))
            note = (notes[0] if notes else "")
            if len(self.files) > 1:
                note = f"{len(outs)} of {len(self.files)} files converted"
            if fails:
                note += "\nFailed:\n" + "\n".join(fails)
            self.done.emit(outs, note.strip())
        except Exception as ex:
            self.failed.emit(str(ex) or ex.__class__.__name__)


class DropZone(QFrame):
    dropped = Signal(list)

    def __init__(self, exts):
        super().__init__()
        self.exts = [e.replace("*", "").lower() for e in exts.split()]
        self.setAcceptDrops(True)
        self.setObjectName("dropzone")

    def _ok(self, urls):
        return [u.toLocalFile() for u in urls if os.path.splitext(u.toLocalFile())[1].lower() in self.exts]

    def dragEnterEvent(self, e):
        if self._ok(e.mimeData().urls()):
            e.acceptProposedAction()
            self.setProperty("hover", True); self.style().polish(self)

    def dragLeaveEvent(self, e):
        self.setProperty("hover", False); self.style().polish(self)

    def dropEvent(self, e):
        self.setProperty("hover", False); self.style().polish(self)
        f = self._ok(e.mimeData().urls())
        if f:
            self.dropped.emit(f)


class ConvertPage(QWidget):
    openInReader = Signal(str)

    def __init__(self, tool, main):
        super().__init__()
        (self.tid, self.title, self.sub, self.icon, self.color, self.filter,
         self.multi, self.fn, _sec) = tool
        self.batch = self.tid in BATCH
        if self.batch:
            self.fn = run_batch(self.fn)
        self.main, self.files, self.job, self.last_outs = main, [], None, []
        self.outdir_override, self.src_dir = None, None
        self.batch = not self.multi
        root = QVBoxLayout(self)
        root.setContentsMargins(48, 36, 48, 30)
        root.setSpacing(16)

        head = QHBoxLayout()
        badge = QLabel()
        badge.setFixedSize(64, 64)
        badge.setPixmap(ic(self.icon, "#ffffff").pixmap(36, 36))
        badge.setAlignment(Qt.AlignCenter)
        badge.setStyleSheet(f"background:{self.color};border-radius:18px;")
        head.addWidget(badge)
        tl = QVBoxLayout(); tl.setSpacing(2)
        t = QLabel(self.title); t.setObjectName("pageTitle")
        s = QLabel(self.sub); s.setObjectName("pageSub")
        tl.addWidget(t); tl.addWidget(s)
        head.addLayout(tl); head.addStretch()
        root.addLayout(head)

        self.zone = DropZone(self.filter)
        zl = QVBoxLayout(self.zone)
        zl.setAlignment(Qt.AlignCenter); zl.setSpacing(10)
        zi = QLabel(); zi.setPixmap(ic("mdi6.cloud-upload-outline", self.color).pixmap(64, 64)); zi.setAlignment(Qt.AlignCenter)
        self.add_btn = QPushButton("  Add files" if (self.multi or self.batch) else "  Add file")
        self.add_btn.setIcon(ic("mdi6.plus-circle", "#ffffff")); self.add_btn.setIconSize(QSize(22, 22))
        self.add_btn.setObjectName("bigBtn"); self.add_btn.setCursor(Qt.PointingHandCursor)
        self.add_btn.clicked.connect(self.browse)
        hint = QLabel(("many files allowed  •  " if self.batch else "") + "or drag & drop here   •   " + self.filter.replace("*", "").replace(" ", "  ")
                      + ("   •   select many files to convert them all at once" if self.batch else ""))
        hint.setObjectName("hint"); hint.setAlignment(Qt.AlignCenter)
        zl.addWidget(zi); zl.addWidget(self.add_btn, 0, Qt.AlignCenter); zl.addWidget(hint)
        self.use_open = QPushButton("Use the PDF currently open in Reader")
        self.use_open.setObjectName("linkBtn"); self.use_open.setCursor(Qt.PointingHandCursor)
        self.use_open.clicked.connect(self.use_open_pdf)
        zl.addWidget(self.use_open, 0, Qt.AlignCenter)
        self.zone.setMinimumHeight(230)
        self.zone.dropped.connect(self.add_files)
        root.addWidget(self.zone)

        # options
        self.opts = {}
        row = QHBoxLayout(); row.setSpacing(10)
        if self.tid == "pdf2ppt":
            self.mode_cb = QComboBox(); self.mode_cb.addItems(["Editable text slides (recommended)", "Exact look (page images)"])
            row.addWidget(QLabel("Slides:")); row.addWidget(self.mode_cb)
        if self.tid == "pdf2img":
            self.fmt_cb = QComboBox(); self.fmt_cb.addItems(["PNG", "JPG"])
            self.dpi_cb = QComboBox(); self.dpi_cb.addItems(["150 DPI", "200 DPI", "300 DPI"]); self.dpi_cb.setCurrentIndex(1)
            row.addWidget(QLabel("Format:")); row.addWidget(self.fmt_cb); row.addWidget(QLabel("Quality:")); row.addWidget(self.dpi_cb)
        if self.tid == "img2ppt":
            self.mode_cb = QComboBox(); self.mode_cb.addItems(["Editable text slides (OCR)", "Picture slides"])
            row.addWidget(QLabel("Slides:")); row.addWidget(self.mode_cb)
        if self.tid == "watermark":
            self.wm_text = QLineEdit("CONFIDENTIAL"); self.wm_text.setMinimumWidth(240)
            self.wm_op = QComboBox(); self.wm_op.addItems(["Light", "Medium", "Strong"])
            row.addWidget(QLabel("Text:")); row.addWidget(self.wm_text); row.addWidget(QLabel("Strength:")); row.addWidget(self.wm_op)
        if self.tid == "pagenum":
            self.pos_cb = QComboBox(); self.pos_cb.addItems(["Bottom centre", "Bottom right", "Bottom left", "Top centre", "Top right", "Top left"])
            row.addWidget(QLabel("Position:")); row.addWidget(self.pos_cb)
        if self.tid in ("protect", "unlock"):
            self.pw = QLineEdit(); self.pw.setEchoMode(QLineEdit.Password); self.pw.setPlaceholderText("Password")
            self.pw.setMinimumWidth(240)
            row.addWidget(QLabel("Password:")); row.addWidget(self.pw)
        row.addStretch()
        root.addLayout(row)

        # file list for multi tools
        self.listw = QListWidget(); self.listw.setObjectName("fileList")
        self.listw.setDragDropMode(QAbstractItemView.InternalMove)
        self.listw.setMaximumHeight(170)
        self.btn_row = QWidget(); br = QHBoxLayout(self.btn_row); br.setContentsMargins(0, 0, 0, 0)
        self.rm_btn = QPushButton("Remove selected"); self.rm_btn.setObjectName("ghostBtn"); self.rm_btn.clicked.connect(self.remove_sel)
        self.go_btn = QPushButton("  Convert now"); self.go_btn.setObjectName("bigBtn")
        self.go_btn.setIcon(ic("mdi6.rocket-launch", "#ffffff")); self.go_btn.clicked.connect(self.start)
        br.addWidget(self.rm_btn); br.addStretch(); br.addWidget(self.go_btn)
        root.addWidget(self.listw); root.addWidget(self.btn_row)
        self.listw.hide(); self.btn_row.hide()

        # output folder
        self.out_lbl = QLabel(); self.out_lbl.setObjectName("hint")
        ch = QPushButton("Change output folder"); ch.setObjectName("linkBtn"); ch.setCursor(Qt.PointingHandCursor)
        ch.clicked.connect(self.change_out)
        orow = QHBoxLayout(); orow.addWidget(self.out_lbl); orow.addWidget(ch); orow.addStretch()
        root.addLayout(orow)
        self.update_out_label()

        # progress + result
        self.bar = QProgressBar(); self.bar.setRange(0, 0); self.bar.setTextVisible(False); self.bar.setFixedHeight(8); self.bar.hide()
        root.addWidget(self.bar)
        self.card = QFrame(); self.card.setObjectName("resultCard"); self.card.hide()
        cl = QVBoxLayout(self.card)
        self.res_title = QLabel(); self.res_title.setObjectName("resTitle")
        self.res_note = QLabel(); self.res_note.setObjectName("hint"); self.res_note.setWordWrap(True)
        self.res_path = QLabel(); self.res_path.setObjectName("hint"); self.res_path.setWordWrap(True)
        self.res_path.setTextInteractionFlags(Qt.TextSelectableByMouse)
        cl.addWidget(self.res_title); cl.addWidget(self.res_note); cl.addWidget(self.res_path)
        br2 = QHBoxLayout()
        self.b_open = QPushButton("  Open"); self.b_open.setIcon(ic("mdi6.open-in-new", "#fff")); self.b_open.setObjectName("okBtn")
        self.b_folder = QPushButton("  Show in folder"); self.b_folder.setIcon(ic("mdi6.folder-open", "#4f46e5")); self.b_folder.setObjectName("ghostBtn")
        self.b_reader = QPushButton("  Open in Reader"); self.b_reader.setIcon(ic("mdi6.book-open-page-variant", "#4f46e5")); self.b_reader.setObjectName("ghostBtn")
        self.b_again = QPushButton("Convert another"); self.b_again.setObjectName("ghostBtn")
        for b in (self.b_open, self.b_folder, self.b_reader, self.b_again):
            br2.addWidget(b)
        br2.addStretch(); cl.addLayout(br2)
        self.b_open.clicked.connect(self.open_result)
        self.b_folder.clicked.connect(self.show_folder)
        self.b_reader.clicked.connect(lambda: self.openInReader.emit(self.last_outs[0]))
        self.b_again.clicked.connect(self.reset)
        root.addWidget(self.card)
        root.addStretch()

    # ---- helpers
    def showEvent(self, e):
        self.use_open.setVisible(self.filter == "*.pdf" and not self.multi and bool(self.main.view.doc))
        if self.main.view.doc:
            self.use_open.setText(f"Use the PDF open in Reader:  {os.path.basename(self.main.path or 'document.pdf')}")
        super().showEvent(e)

    def default_outdir(self):
        if self.outdir_override:
            return self.outdir_override
        if self.files:
            return os.path.join(os.path.dirname(self.files[0]), "Zahid Converted")
        return os.path.join(os.path.expanduser("~"), "Documents", "Zahid Converted")

    def update_out_label(self):
        self.out_lbl.setText("Saved in:  " + (self.outdir_override or "a 'Zahid Converted' folder next to your file"))

    def change_out(self):
        d = QFileDialog.getExistingDirectory(self, "Choose output folder")
        if d:
            self.outdir_override = d
            self.update_out_label()

    def browse(self):
        flt = f"Files ({self.filter})"
        if self.multi or self.batch:
            fs, _ = QFileDialog.getOpenFileNames(self, "Choose files", "", flt)
        else:
            f, _ = QFileDialog.getOpenFileName(self, "Choose a file", "", flt)
            fs = [f] if f else []
        if fs:
            self.add_files(fs)

    def use_open_pdf(self):
        v = self.main.view
        if not v.doc:
            return
        p = os.path.join(tempfile.gettempdir(), os.path.basename(self.main.path or "document.pdf"))
        v.doc.save(p)
        self.add_files([p], source_dir=os.path.dirname(self.main.path) if self.main.path else None)

    def add_files(self, fs, source_dir=None):
        self.card.hide()
        self.src_dir = source_dir
        if self.multi:
            for f in fs:
                if f not in self.files:
                    self.files.append(f)
            self.listw.clear()
            for f in self.files:
                it = QListWidgetItem(ic("mdi6.file", self.color), os.path.basename(f)); it.setData(Qt.UserRole, f)
                self.listw.addItem(it)
            self.listw.show(); self.btn_row.show()
        else:
            self.files = list(fs)
            self.start()

    def remove_sel(self):
        for it in self.listw.selectedItems():
            self.files.remove(it.data(Qt.UserRole))
            self.listw.takeItem(self.listw.row(it))
        if not self.files:
            self.listw.hide(); self.btn_row.hide()

    # ---- run
    def gather_opts(self):
        o = {}
        if self.tid in ("pdf2ppt", "img2ppt"):
            o["mode"] = self.mode_cb.currentIndex()
        if self.tid == "watermark":
            o["text"] = self.wm_text.text().strip()
            o["opacity"] = (0.12, 0.22, 0.38)[self.wm_op.currentIndex()]
        if self.tid == "pagenum":
            o["pos"] = ("bottom-center", "bottom-right", "bottom-left", "top-center", "top-right", "top-left")[self.pos_cb.currentIndex()]
        if self.tid == "pdf2img":
            o["fmt"] = self.fmt_cb.currentText().lower()
            o["dpi"] = int(self.dpi_cb.currentText().split()[0])
        if self.tid in ("protect", "unlock"):
            o["password"] = self.pw.text()
        return o

    def start(self):
        if self.multi:
            self.files = [self.listw.item(i).data(Qt.UserRole) for i in range(self.listw.count())]
            if self.tid == "merge" and len(self.files) < 2:
                QMessageBox.information(self, "Merge PDF", "Kam az kam 2 PDF files add karein.")
                return
        if not self.files:
            return
        if self.tid == "watermark" and not self.wm_text.text().strip():
            QMessageBox.information(self, self.title, "Pehle watermark ka text likhein.")
            self.files = []
            return
        if self.tid in ("protect",) and not self.pw.text():
            QMessageBox.information(self, self.title, "Pehle password likhein, phir file add karein.")
            self.files = []
            return
        outdir = self.outdir_override or os.path.join(self.src_dir or os.path.dirname(self.files[0]), "Zahid Converted")
        self.card.hide(); self.bar.show()
        self.zone.setEnabled(False); self.go_btn.setEnabled(False)
        self.job = Job(self.fn, list(self.files), outdir, self.gather_opts(), self.batch)
        self.job.done.connect(self.on_done); self.job.failed.connect(self.on_fail)
        self.job.start()

    def finish_ui(self):
        self.bar.hide(); self.zone.setEnabled(True); self.go_btn.setEnabled(True)
        self.card.show()

    def on_done(self, outs, note):
        self.finish_ui()
        self.last_outs = outs
        self.card.setProperty("bad", False); self.card.style().polish(self.card)
        self.res_title.setText("✔  Conversion complete")
        self.res_note.setText(note); self.res_note.setVisible(bool(note))
        self.res_path.setText(outs[0] if len(outs) == 1 else f"{len(outs)} files saved in:  {os.path.dirname(outs[0])}")
        self.b_open.show(); self.b_folder.show()
        self.b_reader.setVisible(len(outs) == 1 and outs[0].lower().endswith(".pdf") and os.path.isfile(outs[0]))
        self.files = [] if not self.multi else self.files

    def on_fail(self, msg):
        self.finish_ui()
        self.card.setProperty("bad", True); self.card.style().polish(self.card)
        self.res_title.setText("✖  Conversion failed")
        self.res_note.setText(msg); self.res_note.show(); self.res_path.setText("")
        for b in (self.b_open, self.b_folder, self.b_reader):
            b.hide()
        self.files = []

    def reset(self):
        self.files = []
        self.listw.clear(); self.listw.hide(); self.btn_row.hide(); self.card.hide()

    def open_result(self):
        p = self.last_outs[0] if len(self.last_outs) == 1 else os.path.dirname(self.last_outs[0])
        QDesktopServices.openUrl(QUrl.fromLocalFile(p))

    def show_folder(self):
        p = self.last_outs[0]
        if sys.platform.startswith("win"):
            subprocess.Popen(["explorer", "/select,", os.path.normpath(p)])
        else:
            QDesktopServices.openUrl(QUrl.fromLocalFile(p if os.path.isdir(p) else os.path.dirname(p)))
