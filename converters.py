"""Backend tools for Zahid Pdf Reader (no GUI code here)."""
import io, os, shutil, subprocess, sys, tempfile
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


# ---------- Word / Excel / PowerPoint -> PDF ----------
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


# ======================================================================
#  Office  ->  PDF   (MS Office -> LibreOffice -> built-in engine)
# ======================================================================
import html as _html
import re as _re


def _com_to_pdf(src, out):
    import pythoncom
    import win32com.client as w
    pythoncom.CoInitialize()
    src, out = os.path.abspath(src), os.path.abspath(out)
    ext = os.path.splitext(src)[1].lower()
    if ext in (".doc", ".docx"):
        app = w.DispatchEx("Word.Application")
        app.Visible = False
        try:
            d = app.Documents.Open(src, ReadOnly=True)
            d.ExportAsFixedFormat(out, 17)
            d.Close(False)
        finally:
            app.Quit()
    elif ext in (".xls", ".xlsx", ".xlsm"):
        app = w.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        try:
            wb = app.Workbooks.Open(src, ReadOnly=True)
            for ws in wb.Worksheets:
                try:
                    ws.PageSetup.Zoom = False
                    ws.PageSetup.FitToPagesWide = 1
                    ws.PageSetup.FitToPagesTall = False
                except Exception:
                    pass
            wb.ExportAsFixedFormat(0, out)
            wb.Close(False)
        finally:
            app.Quit()
    elif ext in (".ppt", ".pptx"):
        app = w.DispatchEx("PowerPoint.Application")
        try:
            pres = app.Presentations.Open(src, ReadOnly=True, WithWindow=False)
            pres.SaveAs(out, 32)
            pres.Close()
        finally:
            app.Quit()
    else:
        raise RuntimeError("Unsupported file type")
    if not os.path.exists(out):
        raise RuntimeError("Office did not produce a PDF")


def _find_soffice():
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if exe:
        return exe
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


def _lo_to_pdf(src, out):
    exe = _find_soffice()
    if not exe:
        raise RuntimeError("LibreOffice not found")
    tmp = tempfile.mkdtemp()
    subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", tmp, src],
                   check=True, timeout=240,
                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    produced = os.path.join(tmp, os.path.splitext(os.path.basename(src))[0] + ".pdf")
    shutil.move(produced, out)


def _html_to_pdf(html, out, archive_dir=None, landscape=False, margin=40):
    page = fitz.paper_rect("a4-l" if landscape else "a4")
    where = page + (margin, margin, -margin, -margin)
    story = fitz.Story(html=html, archive=fitz.Archive(archive_dir) if archive_dir else None)
    writer = fitz.DocumentWriter(out)
    more = 1
    while more:
        dev = writer.begin_page(page)
        more, _ = story.place(where)
        story.draw(dev)
        writer.end_page()
    writer.close()


def _esc(t):
    return _html.escape(str(t), quote=False)


def _word_html(docx, imgdir):
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
    d = Document(docx)
    counter = [0]

    def run_html(r):
        out = ""
        for blip in r._element.iter(A + "blip"):
            rid = blip.get(R + "embed")
            try:
                blob = d.part.related_parts[rid].blob
                counter[0] += 1
                name = f"img{counter[0]}.png"
                Image.open(io.BytesIO(blob)).convert("RGBA").save(os.path.join(imgdir, name))
                w = ""
                ext = next(r._element.iter(WP + "extent"), None)
                if ext is not None:
                    pts = min(int(ext.get("cx")) / 12700, 480)
                    w = f' style="width:{pts:.0f}pt"'
                out += f'<img src="{name}"{w}/>'
            except Exception:
                pass
        t = _esc(r.text).replace("\t", "&nbsp;&nbsp;&nbsp;&nbsp;")
        if t:
            st = []
            if r.font.size:
                st.append(f"font-size:{r.font.size.pt}pt")
            try:
                if r.font.color is not None and r.font.color.rgb is not None:
                    st.append(f"color:#{r.font.color.rgb}")
            except Exception:
                pass
            if r.font.name:
                nm = r.font.name.lower()
                if "times" in nm or "serif" in nm or "georgia" in nm:
                    st.append("font-family:serif")
                elif "courier" in nm or "mono" in nm or "consolas" in nm:
                    st.append("font-family:monospace")
            if r.bold:
                t = f"<b>{t}</b>"
            if r.italic:
                t = f"<i>{t}</i>"
            if r.underline:
                t = f"<u>{t}</u>"
            out += f'<span style="{";".join(st)}">{t}</span>' if st else t
        return out

    def para_html(p):
        inner = "".join(run_html(r) for r in p.runs)
        sname = (p.style.name or "").lower() if p.style is not None else ""
        if not inner.strip():
            return "<p>&nbsp;</p>"
        if "list" in sname:
            inner = "&#8226; " + inner
        tag = "p"
        if sname == "title":
            tag = "h1"
        elif sname.startswith("heading"):
            tag = "h" + (sname[-1] if sname[-1] in "123456" else "2")
        align = {1: "center", 2: "right", 3: "justify"}.get(p.alignment, "left")
        return f'<{tag} style="text-align:{align}">{inner}</{tag}>'

    body = []
    for el in d.element.body.iterchildren():
        if el.tag.endswith("}p"):
            body.append(para_html(Paragraph(el, d)))
        elif el.tag.endswith("}tbl"):
            t = Table(el, d)
            rows = ""
            for row in t.rows:
                cells, seen = "", set()
                for c in row.cells:
                    if id(c._tc) in seen:
                        continue
                    seen.add(id(c._tc))
                    cells += "<td>" + "".join(para_html(p) for p in c.paragraphs) + "</td>"
                rows += f"<tr>{cells}</tr>"
            body.append(f'<table style="width:100%">{rows}</table>')
    css = ("body{font-family:sans-serif;font-size:11pt;line-height:1.3}"
           "h1{font-size:22pt}h2{font-size:17pt}h3{font-size:14pt}p{margin:0 0 6pt 0}"
           "table{border-collapse:collapse}td{border:0.6pt solid #888;padding:3pt;vertical-align:top}")
    return f"<html><head><style>{css}</style></head><body>{''.join(body)}</body></html>"


def _word_fallback_pdf(docx, out):
    tmp = tempfile.mkdtemp()
    _html_to_pdf(_word_html(docx, tmp), out, archive_dir=tmp)


def _excel_fallback_pdf(xlsx, out):
    from openpyxl import load_workbook
    wb = load_workbook(xlsx, data_only=True)
    parts, wide = [], False
    for ws in wb.worksheets:
        if ws.max_row < 1 or ws.max_column < 1:
            continue
        mr, mc = min(ws.max_row, 3000), min(ws.max_column, 40)
        wide = wide or mc > 6
        parts.append(f"<h2>{_esc(ws.title)}</h2><table>")
        for row in ws.iter_rows(min_row=1, max_row=mr, max_col=mc):
            tds = ""
            for c in row:
                v = c.value
                if v is None:
                    txt = "&nbsp;"
                elif hasattr(v, "strftime"):
                    txt = v.strftime("%d-%b-%Y")
                elif isinstance(v, float):
                    txt = f"{v:,.2f}".rstrip("0").rstrip(".")
                else:
                    txt = _esc(v)
                st = []
                try:
                    if c.font and c.font.b:
                        st.append("font-weight:bold")
                    if c.fill and c.fill.fill_type == "solid" and isinstance(c.fill.fgColor.rgb, str):
                        st.append("background-color:#" + c.fill.fgColor.rgb[-6:])
                    if c.font and c.font.color is not None and isinstance(c.font.color.rgb, str):
                        st.append("color:#" + c.font.color.rgb[-6:])
                    if isinstance(v, (int, float)):
                        st.append("text-align:right")
                except Exception:
                    pass
                tds += f'<td style="{";".join(st)}">{txt}</td>'
            parts.append(f"<tr>{tds}</tr>")
        parts.append("</table>")
    css = ("body{font-family:sans-serif;font-size:8.5pt}h2{font-size:14pt;color:#1f3a8a}"
           "table{border-collapse:collapse}td{border:0.5pt solid #9aa;padding:2pt 4pt}")
    html = f"<html><head><style>{css}</style></head><body>{''.join(parts)}</body></html>"
    _html_to_pdf(html, out, landscape=wide, margin=28)


def _ppt_fallback_pdf(pptx, out):
    from pptx import Presentation
    from pptx.util import Emu
    prs = Presentation(pptx)
    pw, ph = prs.slide_width / 12700, prs.slide_height / 12700
    doc = fitz.open()

    def rgb_of(fill):
        try:
            if fill.type == 1:
                c = fill.fore_color.rgb
                return (c[0] / 255, c[1] / 255, c[2] / 255)
        except Exception:
            pass
        return None

    for slide in prs.slides:
        page = doc.new_page(width=pw, height=ph)
        bg = rgb_of(slide.background.fill) if slide.background else None
        if bg:
            page.draw_rect(page.rect, color=None, fill=bg)
        for sh in slide.shapes:
            try:
                x, y = (sh.left or 0) / 12700, (sh.top or 0) / 12700
                w, h = (sh.width or 0) / 12700, (sh.height or 0) / 12700
            except Exception:
                continue
            r = fitz.Rect(x, y, x + w, y + h)
            if sh.shape_type == 13:  # picture
                try:
                    page.insert_image(r, stream=sh.image.blob)
                except Exception:
                    pass
                continue
            try:
                f = rgb_of(sh.fill)
                if f:
                    page.draw_rect(r, color=None, fill=f)
            except Exception:
                pass
            if getattr(sh, "has_table", False) and sh.has_table:
                tbl = sh.table
                ry = y
                for row in tbl.rows:
                    rx = x
                    rh = row.height / 12700
                    for ci, cell in enumerate(row.cells):
                        cw = tbl.columns[ci].width / 12700
                        cr = fitz.Rect(rx, ry, rx + cw, ry + rh)
                        page.draw_rect(cr, color=(0.6, 0.6, 0.6), width=0.5)
                        page.insert_textbox(cr + (3, 2, -3, -2), cell.text, fontsize=11, fontname="helv")
                        rx += cw
                    ry += rh
                continue
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                ty = r.y0
                for p in sh.text_frame.paragraphs:
                    txt = "".join(rn.text for rn in p.runs)
                    if not txt.strip():
                        ty += 14
                        continue
                    fr = p.runs[0].font
                    size = fr.size.pt if fr.size else 18
                    bold = bool(fr.bold)
                    col = (0, 0, 0)
                    try:
                        if fr.color and fr.color.rgb is not None:
                            c = fr.color.rgb
                            col = (c[0] / 255, c[1] / 255, c[2] / 255)
                    except Exception:
                        pass
                    align = {2: 1, 3: 2}.get(p.alignment, 0)
                    fn = "hebo" if bold else "helv"
                    box = fitz.Rect(r.x0, ty, r.x1, page.rect.y1)
                    for _ in range(12):
                        rc = page.insert_textbox(box, txt, fontsize=size, fontname=fn, color=col, align=align)
                        if rc >= 0:
                            break
                        size *= 0.9
                    lines = max(1, int(fitz.get_text_length(txt, fn, size) / max(w, 10)) + 1)
                    ty += lines * size * 1.25 + 4
    doc.save(out)
    doc.close()


def office_to_pdf(src, out):
    """Word / Excel / PowerPoint -> PDF. Returns the engine used."""
    ext = os.path.splitext(src)[1].lower()
    errors = []
    if sys.platform.startswith("win"):
        try:
            _com_to_pdf(src, out)
            return "Microsoft Office"
        except Exception as ex:
            errors.append(ex)
    try:
        _lo_to_pdf(src, out)
        return "LibreOffice"
    except Exception as ex:
        errors.append(ex)
    if ext == ".docx":
        _word_fallback_pdf(src, out)
    elif ext in (".xlsx", ".xlsm"):
        _excel_fallback_pdf(src, out)
    elif ext == ".pptx":
        _ppt_fallback_pdf(src, out)
    else:
        raise RuntimeError("Is format ke liye Microsoft Office ya LibreOffice install karein (.doc/.xls/.ppt).")
    return "built-in engine"


def word_to_pdf(docx, out):
    return office_to_pdf(docx, out)


# ---------- extra tools ----------
def excel_to_word(xlsx, out):
    from docx import Document
    from openpyxl import load_workbook
    wb = load_workbook(xlsx, data_only=True)
    d = Document()
    for ws in wb.worksheets:
        if ws.max_row < 1:
            continue
        d.add_heading(ws.title, level=2)
        mc = min(ws.max_column, 30)
        t = d.add_table(rows=0, cols=mc)
        t.style = "Table Grid"
        for row in ws.iter_rows(max_col=mc):
            cells = t.add_row().cells
            for i, c in enumerate(row):
                v = c.value
                cells[i].text = "" if v is None else (v.strftime("%d-%b-%Y") if hasattr(v, "strftime") else str(v))
        d.add_page_break()
    d.save(out)


def pdf_to_images(pdf, out_dir, fmt="png", dpi=200):
    base = os.path.splitext(os.path.basename(pdf))[0]
    os.makedirs(out_dir, exist_ok=True)
    outs = []
    with fitz.open(pdf) as doc:
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72, dpi / 72), alpha=False)
            p = os.path.join(out_dir, f"{base}_page{i}.{fmt}")
            if fmt in ("jpg", "jpeg"):
                pix.save(p, jpg_quality=92)
            else:
                pix.save(p)
            outs.append(p)
    return outs


def compress_pdf(pdf, out):
    before = os.path.getsize(pdf)
    with fitz.open(pdf) as doc:
        try:
            doc.rewrite_images(dpi_threshold=160, dpi_target=130, quality=72)
        except Exception:
            pass
        doc.save(out, garbage=4, deflate=True, clean=True)
    return before, os.path.getsize(out)


def protect_pdf(pdf, out, password):
    with fitz.open(pdf) as doc:
        doc.save(out, encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=password, owner_pw=password,
                 garbage=3, deflate=True)


def unlock_pdf(pdf, out, password):
    with fitz.open(pdf) as doc:
        if doc.needs_pass and not doc.authenticate(password):
            raise RuntimeError("Password galat hai.")
        doc.save(out, encryption=fitz.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
