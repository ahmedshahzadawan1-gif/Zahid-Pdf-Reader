"""Zahid Pdf Reader - desktop PDF reader/editor/converter (Tkinter + PyMuPDF)."""
import os, sys, threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import fitz
import converters as cv

APP = "Zahid Pdf Reader"
IMG_TYPES = [("Images", "*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff")]


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP)
        self.geometry("1200x800")
        self.doc = None
        self.path = None
        self.page_no = 0
        self.zoom = 1.3
        self.mode = tk.StringVar(value="select")
        self.theme = "light"
        self.undo_stack = []
        self.hits = []          # search results [(page, rect)]
        self.hit_i = -1
        self.start = None
        self.tkimg = None
        self.speaking = False
        self._build_menu()
        self._build_ui()
        self.bind("<Control-o>", lambda e: self.open_pdf())
        self.bind("<Control-s>", lambda e: self.save())
        self.bind("<Control-f>", lambda e: self.search_entry.focus_set())
        self.bind("<Control-z>", lambda e: self.undo())
        self.bind("<Left>", lambda e: self.goto(self.page_no - 1))
        self.bind("<Right>", lambda e: self.goto(self.page_no + 1))
        self.bind("<F11>", lambda e: self.toggle_fullscreen())
        self.bind("<Escape>", lambda e: self.attributes("-fullscreen", False))
        if len(sys.argv) > 1 and os.path.exists(sys.argv[1]):
            self.open_pdf(sys.argv[1])

    # ---------- UI ----------
    def _build_menu(self):
        m = tk.Menu(self)
        f = tk.Menu(m, tearoff=0)
        f.add_command(label="Open PDF...  Ctrl+O", command=self.open_pdf)
        f.add_command(label="Save  Ctrl+S", command=self.save)
        f.add_command(label="Save As...", command=self.save_as)
        f.add_separator()
        f.add_command(label="Exit", command=self.destroy)
        m.add_cascade(label="File", menu=f)

        e = tk.Menu(m, tearoff=0)
        e.add_command(label="Undo  Ctrl+Z", command=self.undo)
        e.add_command(label="Rotate page", command=self.rotate_page)
        e.add_command(label="Delete current page", command=self.delete_page)
        e.add_command(label="Insert pages from another PDF...", command=self.insert_pages)
        e.add_command(label="Remove all highlights on this page", command=self.clear_highlights)
        m.add_cascade(label="Edit", menu=e)

        t = tk.Menu(m, tearoff=0)
        t.add_command(label="Merge PDFs...", command=self.merge)
        t.add_command(label="Split PDF (each page)...", command=self.split)
        t.add_separator()
        t.add_command(label="PDF  →  Word", command=lambda: self.convert_pdf("word"))
        t.add_command(label="PDF  →  PowerPoint", command=lambda: self.convert_pdf("ppt"))
        t.add_command(label="PDF  →  Excel", command=lambda: self.convert_pdf("excel"))
        t.add_separator()
        t.add_command(label="Word  →  PDF", command=lambda: self.word_convert("pdf"))
        t.add_command(label="Word  →  Excel", command=lambda: self.word_convert("excel"))
        t.add_separator()
        t.add_command(label="Image(s)  →  PDF", command=lambda: self.image_convert("pdf"))
        t.add_command(label="Image(s)  →  Word", command=lambda: self.image_convert("word"))
        t.add_command(label="Image(s)  →  PowerPoint", command=lambda: self.image_convert("ppt"))
        t.add_command(label="Image(s)  →  Excel", command=lambda: self.image_convert("excel"))
        m.add_cascade(label="Tools", menu=t)

        v = tk.Menu(m, tearoff=0)
        v.add_command(label="Zoom in", command=lambda: self.set_zoom(self.zoom * 1.2))
        v.add_command(label="Zoom out", command=lambda: self.set_zoom(self.zoom / 1.2))
        v.add_command(label="Light / Night / Sepia (Read mode)", command=self.cycle_theme)
        v.add_command(label="Full screen  F11", command=self.toggle_fullscreen)
        v.add_command(label="Read aloud (start/stop)", command=self.toggle_read_aloud)
        m.add_cascade(label="View", menu=v)
        self.config(menu=m)

    def _build_ui(self):
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=4, pady=4)
        ttk.Button(bar, text="Open", command=self.open_pdf).pack(side="left")
        ttk.Button(bar, text="Save", command=self.save).pack(side="left", padx=2)
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=6)
        ttk.Button(bar, text="◀", width=3, command=lambda: self.goto(self.page_no - 1)).pack(side="left")
        self.page_var = tk.StringVar(value="0")
        pe = ttk.Entry(bar, textvariable=self.page_var, width=5, justify="center")
        pe.pack(side="left")
        pe.bind("<Return>", lambda e: self.goto(int(self.page_var.get() or 1) - 1))
        self.total_lbl = ttk.Label(bar, text="/ 0")
        self.total_lbl.pack(side="left", padx=2)
        ttk.Button(bar, text="▶", width=3, command=lambda: self.goto(self.page_no + 1)).pack(side="left")
        ttk.Button(bar, text="−", width=3, command=lambda: self.set_zoom(self.zoom / 1.2)).pack(side="left", padx=(8, 0))
        ttk.Button(bar, text="+", width=3, command=lambda: self.set_zoom(self.zoom * 1.2)).pack(side="left")
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=6)
        for txt, val in (("Select", "select"), ("Highlight", "highlight"),
                         ("Underline", "underline"), ("Add Text", "addtext"),
                         ("Edit Text", "edittext")):
            ttk.Radiobutton(bar, text=txt, value=val, variable=self.mode,
                            style="Toolbutton").pack(side="left", padx=1)
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=6)
        ttk.Button(bar, text="🔊 Read", command=self.toggle_read_aloud).pack(side="left")
        ttk.Button(bar, text="🌙 Mode", command=self.cycle_theme).pack(side="left", padx=2)

        sb = ttk.Frame(self)
        sb.pack(fill="x", padx=4)
        ttk.Label(sb, text="Search:").pack(side="left")
        self.search_entry = ttk.Entry(sb, width=30)
        self.search_entry.pack(side="left", padx=4)
        self.search_entry.bind("<Return>", lambda e: self.search())
        ttk.Button(sb, text="Find", command=self.search).pack(side="left")
        ttk.Button(sb, text="Prev", command=lambda: self.step_hit(-1)).pack(side="left", padx=2)
        ttk.Button(sb, text="Next", command=lambda: self.step_hit(1)).pack(side="left")
        self.search_lbl = ttk.Label(sb, text="")
        self.search_lbl.pack(side="left", padx=8)

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True, pady=4)
        self.canvas = tk.Canvas(body, bg="#777777", highlightthickness=0)
        vs = ttk.Scrollbar(body, orient="vertical", command=self.canvas.yview)
        hs = ttk.Scrollbar(body, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        vs.pack(side="right", fill="y")
        hs.pack(side="bottom", fill="x")
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<ButtonPress-1>", self.on_press)
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self.canvas.bind("<MouseWheel>", self.on_wheel)
        self.canvas.bind("<Control-MouseWheel>", lambda e: self.set_zoom(self.zoom * (1.1 if e.delta > 0 else 0.9)))
        self.status = ttk.Label(self, text="Open a PDF to start (Ctrl+O)", anchor="w")
        self.status.pack(fill="x", padx=4)

    # ---------- document handling ----------
    def need_doc(self):
        if not self.doc:
            messagebox.showinfo(APP, "Pehle koi PDF open karein.")
            return False
        return True

    def open_pdf(self, path=None):
        path = path or filedialog.askopenfilename(filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        try:
            doc = fitz.open(path)
            if doc.needs_pass:
                pw = simpledialog.askstring(APP, "PDF password:", show="*")
                if not pw or not doc.authenticate(pw):
                    messagebox.showerror(APP, "Wrong password.")
                    return
        except Exception as ex:
            messagebox.showerror(APP, f"Open nahi ho saki:\n{ex}")
            return
        self.doc, self.path = doc, path
        self.undo_stack.clear()
        self.hits, self.hit_i = [], -1
        self.title(f"{os.path.basename(path)} - {APP}")
        self.goto(0)

    def snapshot(self):
        self.undo_stack.append(self.doc.tobytes())
        if len(self.undo_stack) > 30:
            self.undo_stack.pop(0)

    def undo(self):
        if not self.undo_stack:
            return
        data = self.undo_stack.pop()
        self.doc = fitz.open("pdf", data)
        self.page_no = min(self.page_no, len(self.doc) - 1)
        self.render()

    def save(self):
        if not self.need_doc():
            return
        try:
            self.doc.save(self.path, incremental=True, encryption=fitz.PDF_ENCRYPT_KEEP)
            self.status.config(text=f"Saved: {self.path}")
        except Exception:
            self.save_as()

    def save_as(self):
        if not self.need_doc():
            return
        out = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if out:
            try:
                self.doc.save(out, garbage=3, deflate=True)
                self.path = out
                self.title(f"{os.path.basename(out)} - {APP}")
                self.status.config(text=f"Saved: {out}")
            except Exception as ex:
                messagebox.showerror(APP, str(ex))

    # ---------- rendering ----------
    def goto(self, n):
        if not self.doc:
            return
        self.page_no = max(0, min(n, len(self.doc) - 1))
        self.render()
        self.canvas.yview_moveto(0)

    def set_zoom(self, z):
        self.zoom = max(0.3, min(z, 6))
        if self.doc:
            self.render()

    def render(self):
        page = self.doc[self.page_no]
        pix = page.get_pixmap(matrix=fitz.Matrix(self.zoom, self.zoom))
        if self.theme == "night":
            pix.invert_irect(pix.irect)
        self.tkimg = tk.PhotoImage(data=pix.tobytes("ppm"))
        self.canvas.delete("all")
        self.canvas.create_image(10, 10, anchor="nw", image=self.tkimg, tags="page")
        self.canvas.configure(scrollregion=(0, 0, pix.width + 20, pix.height + 20))
        for pg, r in self.hits:
            if pg == self.page_no:
                cur = self.hits[self.hit_i] == (pg, r) if self.hit_i >= 0 else False
                self.canvas.create_rectangle(
                    r.x0 * self.zoom + 10, r.y0 * self.zoom + 10,
                    r.x1 * self.zoom + 10, r.y1 * self.zoom + 10,
                    outline="#ff6a00" if cur else "#ffcc00", width=2)
        self.page_var.set(str(self.page_no + 1))
        self.total_lbl.config(text=f"/ {len(self.doc)}")
        self.status.config(text=f"{os.path.basename(self.path or '')}  |  Page {self.page_no + 1}/{len(self.doc)}  |  {int(self.zoom * 100 / 1.33)}%")

    def on_wheel(self, e):
        top, bottom = self.canvas.yview()
        if e.delta < 0 and bottom >= 1.0:
            if self.page_no < len(self.doc or []) - 1:
                self.goto(self.page_no + 1)
                return
        if e.delta > 0 and top <= 0.0 and self.page_no > 0:
            self.goto(self.page_no - 1)
            self.canvas.yview_moveto(1)
            return
        self.canvas.yview_scroll(-1 if e.delta > 0 else 1, "units")

    def cycle_theme(self):
        order = ["light", "night", "sepia"]
        self.theme = order[(order.index(self.theme) + 1) % 3]
        self.canvas.configure(bg={"light": "#777777", "night": "#1b1b1b", "sepia": "#d8c9a8"}[self.theme])
        if self.doc:
            self.render()

    def toggle_fullscreen(self):
        self.attributes("-fullscreen", not self.attributes("-fullscreen"))

    # ---------- mouse tools ----------
    def to_pdf(self, x, y):
        cx, cy = self.canvas.canvasx(x), self.canvas.canvasy(y)
        return (cx - 10) / self.zoom, (cy - 10) / self.zoom

    def on_press(self, e):
        if not self.doc:
            return
        self.start = (self.canvas.canvasx(e.x), self.canvas.canvasy(e.y))
        self.rect_id = None

    def on_drag(self, e):
        if not self.start:
            return
        x, y = self.canvas.canvasx(e.x), self.canvas.canvasy(e.y)
        if self.rect_id:
            self.canvas.delete(self.rect_id)
        self.rect_id = self.canvas.create_rectangle(*self.start, x, y, outline="#0078d7", dash=(4, 2))

    def on_release(self, e):
        if not self.start or not self.doc:
            return
        x0, y0 = (self.start[0] - 10) / self.zoom, (self.start[1] - 10) / self.zoom
        x1, y1 = self.to_pdf(e.x, e.y)
        self.start = None
        rect = fitz.Rect(min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1))
        mode = self.mode.get()
        page = self.doc[self.page_no]
        try:
            if mode in ("highlight", "underline") and rect.width > 2:
                words = [w for w in page.get_text("words") if fitz.Rect(w[:4]).intersects(rect)]
                if words:
                    self.snapshot()
                    quads = [fitz.Rect(w[:4]).quad for w in words]
                    (page.add_highlight_annot if mode == "highlight" else page.add_underline_annot)(quads)
            elif mode == "addtext":
                txt = simpledialog.askstring(APP, "Text likhein:")
                if txt:
                    self.snapshot()
                    r = rect if rect.width > 30 and rect.height > 10 else fitz.Rect(x1, y1, x1 + 300, y1 + 60)
                    page.insert_textbox(r, txt, fontsize=12, fontname="helv", color=(0, 0, 0))
            elif mode == "edittext" and rect.width > 5:
                old = page.get_textbox(rect)
                new = simpledialog.askstring(APP, "Is area ka naya text:", initialvalue=old.strip())
                if new is not None:
                    self.snapshot()
                    size = 11
                    for b in page.get_text("dict", clip=rect)["blocks"]:
                        for l in b.get("lines", []):
                            for s in l["spans"]:
                                size = s["size"]
                    page.add_redact_annot(rect, fill=(1, 1, 1))
                    page.apply_redactions()
                    page.insert_textbox(rect, new, fontsize=size, fontname="helv", color=(0, 0, 0))
        except Exception as ex:
            messagebox.showerror(APP, str(ex))
        self.render()

    def clear_highlights(self):
        if not self.need_doc():
            return
        self.snapshot()
        page = self.doc[self.page_no]
        for a in list(page.annots() or []):
            if a.type[0] in (8, 9, 10, 11):  # highlight/underline/squiggly/strikeout
                page.delete_annot(a)
        self.render()

    # ---------- page ops ----------
    def rotate_page(self):
        if self.need_doc():
            self.snapshot()
            p = self.doc[self.page_no]
            p.set_rotation((p.rotation + 90) % 360)
            self.render()

    def delete_page(self):
        if self.need_doc() and len(self.doc) > 1 and messagebox.askyesno(APP, "Is page ko delete karein?"):
            self.snapshot()
            self.doc.delete_page(self.page_no)
            self.goto(self.page_no)

    def insert_pages(self):
        if not self.need_doc():
            return
        p = filedialog.askopenfilename(filetypes=[("PDF", "*.pdf")])
        if p:
            self.snapshot()
            with fitz.open(p) as src:
                self.doc.insert_pdf(src, start_at=self.page_no + 1)
            self.render()

    # ---------- search ----------
    def search(self):
        if not self.need_doc():
            return
        q = self.search_entry.get().strip()
        if not q:
            return
        self.hits = [(i, r) for i, pg in enumerate(self.doc) for r in pg.search_for(q)]
        self.hit_i = -1
        self.search_lbl.config(text=f"{len(self.hits)} result(s)" if self.hits else "Nothing found")
        if self.hits:
            self.step_hit(1)

    def step_hit(self, d):
        if not self.hits:
            return
        self.hit_i = (self.hit_i + d) % len(self.hits)
        pg, r = self.hits[self.hit_i]
        self.page_no = pg
        self.render()
        h = self.canvas.bbox("all")[3]
        self.canvas.yview_moveto(max(0, (r.y0 * self.zoom - 100) / max(h, 1)))
        self.search_lbl.config(text=f"{self.hit_i + 1} / {len(self.hits)}")

    # ---------- read aloud ----------
    def toggle_read_aloud(self):
        if not self.need_doc():
            return
        if self.speaking:
            self.speaking = False
            return
        try:
            import pyttsx3
        except ImportError:
            messagebox.showinfo(APP, "Read aloud ke liye: pip install pyttsx3")
            return
        text = self.doc[self.page_no].get_text()
        self.speaking = True

        def run():
            try:
                eng = pyttsx3.init()
                eng.connect("started-word", lambda *a, **k: (eng.stop() if not self.speaking else None))
                eng.say(text)
                eng.runAndWait()
            finally:
                self.speaking = False
        threading.Thread(target=run, daemon=True).start()

    # ---------- converters ----------
    def run_task(self, fn, done_msg):
        self.status.config(text="Working... please wait")
        self.config(cursor="watch")

        def worker():
            try:
                res = fn()
                self.after(0, lambda: self._done(done_msg + (f"\n{res}" if isinstance(res, str) else "")))
            except Exception as ex:
                self.after(0, lambda ex=ex: self._done(f"Error:\n{ex}", True))
        threading.Thread(target=worker, daemon=True).start()

    def _done(self, msg, err=False):
        self.config(cursor="")
        self.status.config(text="Done" if not err else "Failed")
        (messagebox.showerror if err else messagebox.showinfo)(APP, msg)

    def ask_pdf_source(self):
        if self.doc and self.path:
            if self.doc.is_dirty or self.undo_stack:
                tmp = os.path.join(os.path.dirname(self.path), "._zpr_tmp.pdf")
                self.doc.save(tmp)
                return tmp
            return self.path
        return filedialog.askopenfilename(filetypes=[("PDF", "*.pdf")])

    def convert_pdf(self, kind):
        src = self.ask_pdf_source()
        if not src:
            return
        ext = {"word": ".docx", "ppt": ".pptx", "excel": ".xlsx"}[kind]
        base = os.path.splitext(self.path or src)[0]
        out = filedialog.asksaveasfilename(defaultextension=ext, initialfile=os.path.basename(base) + ext,
                                           filetypes=[(kind.upper(), "*" + ext)])
        if not out:
            return
        if kind == "word":
            fn = lambda: cv.pdf_to_word(src, out)
        elif kind == "ppt":
            editable = messagebox.askyesno(APP, "Editable text slides banayein?\n\nYes = text edit ho sakega\nNo = exact look (image slides)")
            fn = lambda: cv.pdf_to_ppt(src, out, editable)
        else:
            fn = lambda: cv.pdf_to_excel(src, out)
        self.run_task(fn, f"Saved:\n{out}")

    def word_convert(self, kind):
        src = filedialog.askopenfilename(filetypes=[("Word", "*.docx *.doc")])
        if not src:
            return
        ext = ".pdf" if kind == "pdf" else ".xlsx"
        out = filedialog.asksaveasfilename(defaultextension=ext, initialfile=os.path.splitext(os.path.basename(src))[0] + ext)
        if out:
            fn = (lambda: "Converted using " + cv.word_to_pdf(src, out)) if kind == "pdf" else (lambda: cv.word_to_excel(src, out))
            self.run_task(fn, f"Saved:\n{out}")

    def image_convert(self, kind):
        files = filedialog.askopenfilenames(filetypes=IMG_TYPES)
        if not files:
            return
        ext = {"pdf": ".pdf", "word": ".docx", "ppt": ".pptx", "excel": ".xlsx"}[kind]
        out = filedialog.asksaveasfilename(defaultextension=ext, initialfile="images" + ext)
        if not out:
            return

        def fn():
            if kind == "pdf":
                cv.images_to_pdf(files, out)
            elif kind == "ppt":
                cv.images_to_ppt(files, out)
            else:
                used = (cv.images_to_word if kind == "word" else cv.images_to_excel)(files, out)
                if not used:
                    return "Note: Tesseract OCR installed nahi, isliye image as-is embed hui. Editable text ke liye Tesseract install karein."
        self.run_task(fn, f"Saved:\n{out}")

    def merge(self):
        files = filedialog.askopenfilenames(title="Merge ke liye PDFs select karein (order = selection order)",
                                            filetypes=[("PDF", "*.pdf")])
        if len(files) < 2:
            messagebox.showinfo(APP, "Kam az kam 2 PDFs select karein.")
            return
        out = filedialog.asksaveasfilename(defaultextension=".pdf", initialfile="merged.pdf")
        if out:
            self.run_task(lambda: cv.merge_pdfs(files, out), f"Merged:\n{out}")

    def split(self):
        src = self.ask_pdf_source()
        if not src:
            return
        d = filedialog.askdirectory(title="Output folder")
        if d:
            self.run_task(lambda: f"{cv.split_pdf(src, d)} files created", "Split complete")


if __name__ == "__main__":
    App().mainloop()
