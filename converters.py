"""Backend tools for Zahid Pdf Reader (no GUI code here)."""
import io, os, shutil, subprocess, tempfile
import fitz  # PyMuPDF
from PIL import Image


# ---------- PDF tools ----------
def merge_pdfs(paths, out):
    doc = fitz.open()
    for p in paths:
        with fitz.open(p) as src:
            doc.insert_pdf(src)
    doc.save(out)
    doc.close()


def split_pdf(path, out_dir):
    base = os.path.splitext(os.path.basename(path))[0]
    n = 0
    with fitz.open(path) as src:
        for i in range(len(src)):
            d = fitz.open()
            d.insert_pdf(src, from_page=i, to_page=i)
            d.save(os.path.join(out_dir, f"{base}_page{i + 1}.pdf"))
            d.close()
            n += 1
    return n


# ---------- PDF -> Word / PPT / Excel ----------
def pdf_to_word(pdf, out):
    from pdf2docx import Converter
    cv = Converter(pdf)
    try:
        cv.convert(out)
    finally:
        cv.close()


def pdf_to_ppt(pdf, out, editable=True):
    from pptx import Presentation
    from pptx.util import Emu, Pt
    prs = Presentation()
    blank = prs.slide_layouts[6]
    with fitz.open(pdf) as doc:
        first = doc[0].rect
        prs.slide_width = Emu(int(first.width * 12700))
        prs.slide_height = Emu(int(first.height * 12700))
        for page in doc:
            slide = prs.slides.add_slide(blank)
            if not editable:
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
                slide.shapes.add_picture(io.BytesIO(pix.tobytes("png")), 0, 0,
                                         prs.slide_width, prs.slide_height)
                continue
            # editable: images first, then text boxes
            for img in page.get_images(full=True):
                try:
                    for r in page.get_image_rects(img[0]):
                        pix = fitz.Pixmap(doc, img[0])
                        if pix.n - pix.alpha >= 4:
                            pix = fitz.Pixmap(fitz.csRGB, pix)
                        slide.shapes.add_picture(io.BytesIO(pix.tobytes("png")),
                                                 Emu(int(r.x0 * 12700)), Emu(int(r.y0 * 12700)),
                                                 Emu(int(r.width * 12700)), Emu(int(r.height * 12700)))
                except Exception:
                    pass
            for b in page.get_text("dict")["blocks"]:
                if b.get("type") != 0:
                    continue
                x0, y0, x1, y1 = b["bbox"]
                tb = slide.shapes.add_textbox(Emu(int(x0 * 12700)), Emu(int(y0 * 12700)),
                                              Emu(int((x1 - x0 + 6) * 12700)), Emu(int((y1 - y0) * 12700)))
                tf = tb.text_frame
                tf.word_wrap = True
                tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                first_para = True
                for line in b["lines"]:
                    p = tf.paragraphs[0] if first_para else tf.add_paragraph()
                    first_para = False
                    for s in line["spans"]:
                        run = p.add_run()
                        run.text = s["text"]
                        run.font.size = Pt(max(4, round(s["size"])))
                        run.font.bold = bool(s["flags"] & 16)
                        run.font.italic = bool(s["flags"] & 2)
    prs.save(out)


def pdf_to_excel(pdf, out):
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    with fitz.open(pdf) as doc:
        for i, page in enumerate(doc, 1):
            ws = wb.create_sheet(f"Page {i}")
            rows = []
            try:
                for t in page.find_tables().tables:
                    rows.extend(t.extract())
                    rows.append([])
            except Exception:
                pass
            if not rows:
                rows = [[ln] for ln in page.get_text().splitlines() if ln.strip()]
            for r in rows:
                ws.append([("" if c is None else c) for c in r])
    wb.save(out)


# ---------- Word -> PDF / Excel ----------
def word_to_pdf(docx, out):
    try:  # needs Microsoft Word installed
        from docx2pdf import convert
        convert(docx, out)
        if os.path.exists(out):
            return "Microsoft Word"
    except Exception:
        pass
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                  r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
            if os.path.exists(p):
                exe = p
    if not exe:
        raise RuntimeError("Word to PDF ke liye Microsoft Word ya LibreOffice install hona zaroori hai.")
    tmp = tempfile.mkdtemp()
    subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", tmp, docx],
                   check=True, timeout=180)
    produced = os.path.join(tmp, os.path.splitext(os.path.basename(docx))[0] + ".pdf")
    shutil.move(produced, out)
    return "LibreOffice"


def word_to_excel(docx, out):
    from docx import Document
    from openpyxl import Workbook
    d = Document(docx)
    wb = Workbook()
    ws = wb.active
    ws.title = "Tables"
    if d.tables:
        for t in d.tables:
            for row in t.rows:
                ws.append([c.text for c in row.cells])
            ws.append([])
    ws2 = wb.create_sheet("Text")
    for p in d.paragraphs:
        if p.text.strip():
            ws2.append([p.text])
    wb.save(out)


# ---------- Image -> PDF / Word / PPT / Excel ----------
def _ocr(path):
    """Return OCR text, or None if Tesseract is not installed."""
    try:
        import pytesseract
        for p in (r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                  r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"):
            if os.path.exists(p):
                pytesseract.pytesseract.tesseract_cmd = p
        return pytesseract.image_to_string(Image.open(path))
    except Exception:
        return None


def _norm_image(path):
    """Convert any image to PNG bytes (handles webp/bmp/rgba)."""
    im = Image.open(path).convert("RGB")
    b = io.BytesIO()
    im.save(b, "PNG")
    b.seek(0)
    return b, im.size


def images_to_pdf(paths, out):
    doc = fitz.open()
    for p in paths:
        b, (w, h) = _norm_image(p)
        page = doc.new_page(width=w * 0.75, height=h * 0.75)
        page.insert_image(page.rect, stream=b.getvalue())
    doc.save(out)
    doc.close()


def images_to_word(paths, out, use_ocr=True):
    from docx import Document
    from docx.shared import Inches
    d = Document()
    ocr_used = False
    for p in paths:
        text = _ocr(p) if use_ocr else None
        if text and text.strip():
            ocr_used = True
            for line in text.splitlines():
                d.add_paragraph(line)
        else:
            b, _ = _norm_image(p)
            d.add_picture(b, width=Inches(6))
        d.add_page_break()
    d.save(out)
    return ocr_used


def images_to_ppt(paths, out):
    from pptx import Presentation
    from pptx.util import Emu
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    for p in paths:
        s = prs.slides.add_slide(prs.slide_layouts[6])
        b, (w, h) = _norm_image(p)
        sw, sh = prs.slide_width, prs.slide_height
        scale = min(sw / w, sh / h)
        nw, nh = int(w * scale), int(h * scale)
        s.shapes.add_picture(b, (sw - nw) // 2, (sh - nh) // 2, nw, nh)
    prs.save(out)


def images_to_excel(paths, out):
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    wb = Workbook()
    wb.remove(wb.active)
    ocr_used = False
    for i, p in enumerate(paths, 1):
        ws = wb.create_sheet(f"Image {i}")
        text = _ocr(p)
        if text and text.strip():
            ocr_used = True
            for line in text.splitlines():
                if line.strip():
                    # split columns on 2+ spaces / tabs -> table-like cells
                    import re
                    ws.append(re.split(r"\s{2,}|\t", line.strip()))
        else:
            b, (w, h) = _norm_image(p)
            tmp = os.path.join(tempfile.gettempdir(), f"zpr_{i}.png")
            Image.open(b).save(tmp)
            img = XLImage(tmp)
            img.width, img.height = min(w, 800), min(w, 800) * h / w
            ws.add_image(img, "A1")
    wb.save(out)
    return ocr_used
