"""Backend tools for Zahid Pdf Reader (no GUI code here)."""
import io, os, shutil, subprocess, sys, tempfile
import re as _re0
import copy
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
    if pdf_is_scanned(pdf) and ocr_available():          # scanned PDF -> OCR into Word
        tmp = tempfile.mkdtemp()
        imgs = pdf_to_images(pdf, tmp, "png", 200)
        images_to_word(imgs, out)
        return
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
    """PDF -> Excel keeping the layout: table structure, merged cells, fills, borders, fonts, number formats."""
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    with fitz.open(pdf) as doc:
        for i, page in enumerate(doc, 1):
            ws = wb.create_sheet(f"Page {i}")
            if len(page.get_text().strip()) < 20 and ocr_available():       # scanned page -> OCR
                grid, _ = ocr_grid(ocr_boxes(_page_image(page)))
                _write_grid(ws, grid)
                continue
            try:
                _page_to_sheet(page, ws)
            except Exception:
                rows = [[ln] for ln in page.get_text().splitlines() if ln.strip()]
                for r in rows:
                    ws.append(r)
    wb.save(out)


_PAREN = _re0.compile(r"^\(\s*([\d,]+(?:\.\d+)?)\s*\)$")
_PCT = _re0.compile(r"^[-+]?\d+(?:\.\d+)?\s*%$")


def _num_cell(text):
    """'4,500.50' -> (4500.5, '#,##0.00');  '(1,200)' -> (-1200, '#,##0;(#,##0)');  '12%' -> (0.12, '0%')"""
    s = (text or "").strip()
    if not s or len(s) > 22:
        return None
    m = _PAREN.match(s)
    if m:
        v = m.group(1).replace(",", "")
        dec = len(v.split(".")[1]) if "." in v else 0
        f = "#,##0" + ("." + "0" * dec if dec else "")
        return -(float(v) if dec else int(v)), f"{f};({f})"
    if _PCT.match(s):
        v = float(s.replace("%", "").strip())
        dec = len(s.replace("%", "").strip().split(".")[1]) if "." in s else 0
        return v / 100, "0" + ("." + "0" * dec if dec else "") + "%"
    if _num.match(s.replace(" ", "")):
        t = s.replace(" ", "")
        if len(t) > 1 and t[0] == "0" and "." not in t and "," not in t:
            return None
        v = t.replace(",", "")
        dec = len(v.split(".")[1]) if "." in v else 0
        val = float(v) if dec else int(v)
        if "," in t:
            return val, "#,##0" + ("." + "0" * dec if dec else "")
        return val, ("0." + "0" * dec) if dec else "General"
    return None


def _xl_font_name(pdf_font):
    f = (pdf_font or "").lower()
    if _re0.search(r"cambria|caladea", f):
        return "Cambria"
    if _re0.search(r"times|serif|roman|georgia|garamond|palatino", f):
        return "Times New Roman"
    if _re0.search(r"cour|mono|consol", f):
        return "Courier New"
    if _re0.search(r"arial|helvet|liberation ?sans|dejavu", f):
        return "Arial"
    return "Calibri"


def _hex(rgb):
    return "%02X%02X%02X" % tuple(int(round(c * 255)) for c in rgb[:3])


def _style_cell(cell, st, fill=None, border=False, align=None, wrap=False):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    cell.font = Font(name=_xl_font_name(st.get("font")), size=max(7, min(22, round(st.get("size", 11) * 2) / 2)),
                     bold=st.get("bold", False), italic=st.get("italic", False), color=st.get("color", "000000"))
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    if border:
        t = Side(style="thin", color="808080")
        cell.border = Border(left=t, right=t, top=t, bottom=t)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)


def _span_style(sp):
    c = sp["color"]
    return dict(font=sp["font"], size=sp["size"], bold=bool(sp["flags"] & 16) or "bold" in sp["font"].lower(),
                italic=bool(sp["flags"] & 2) or "italic" in sp["font"].lower() or "oblique" in sp["font"].lower(),
                color="%02X%02X%02X" % ((c >> 16) & 255, (c >> 8) & 255, c & 255))


def _page_fills(page):
    out = []
    pa = page.rect.width * page.rect.height
    try:
        for d in page.get_drawings():
            f = d.get("fill")
            r = d.get("rect")
            if f and r and 4 < r.width * r.height < pa * 0.85 and not all(x > 0.97 for x in f[:3]):
                out.append((fitz.Rect(r), f))
    except Exception:
        pass
    return out


def _fill_at(fills, rect):
    c = fitz.Point((rect.x0 + rect.x1) / 2, (rect.y0 + rect.y1) / 2)
    best = None
    for r, f in fills:
        if r.contains(c) and (best is None or r.width * r.height < best[0].width * best[0].height):
            best = (r, f)
    return _hex(best[1]) if best else None


def _cell_info(page, bbox):
    """text, style and horizontal alignment of the text found inside a rectangle."""
    spans, boxes = [], []
    d = page.get_text("dict", clip=bbox)
    for b in d["blocks"]:
        if b["type"] != 0:
            continue
        for l in b["lines"]:
            for sp in l["spans"]:
                if sp["text"].strip():
                    spans.append(sp)
                    boxes.append(fitz.Rect(sp["bbox"]))
    if not spans:
        return "", None, None
    u = boxes[0]
    for r in boxes[1:]:
        u |= r
    left, right = u.x0 - bbox.x0, bbox.x1 - u.x1
    w = bbox.width or 1
    cx = (u.x0 + u.x1) / 2 - (bbox.x0 + bbox.x1) / 2
    if abs(cx) < 0.06 * w and u.width < 0.9 * w:
        al = "center"
    elif right < left * 0.45 and u.width < 0.95 * w:
        al = "right"
    else:
        al = "left"
    return spans, _span_style(spans[0]), al


def _page_to_sheet(page, ws):
    from openpyxl.utils import get_column_letter
    fills = _page_fills(page)
    tabs = []
    try:
        tabs = [t for t in page.find_tables().tables if t.row_count >= 2 and t.col_count >= 2]
    except Exception:
        pass
    tab_rects = [fitz.Rect(t.bbox) + (-2, -2, 2, 2) for t in tabs]
    col_w = {}

    def need_width(ci, chars):
        col_w[ci] = max(col_w.get(ci, 8), min(70, chars))

    # ---- free text (everything outside tables) -> chunks with style
    chunks = []
    for b in page.get_text("dict")["blocks"]:
        if b["type"] != 0:
            continue
        for l in b["lines"]:
            sp = [s for s in l["spans"] if s["text"].strip()]
            if not sp:
                continue
            cur = None
            for s in sorted(sp, key=lambda s: s["bbox"][0]):
                r = fitz.Rect(s["bbox"])
                if any(tr.contains(fitz.Point((r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2)) for tr in tab_rects):
                    continue
                if cur and r.x0 - cur["x1"] < 0.9 * s["size"]:
                    cur["text"] += s["text"]
                    cur["x1"], cur["y0"], cur["y1"] = max(cur["x1"], r.x1), min(cur["y0"], r.y0), max(cur["y1"], r.y1)
                else:
                    cur = dict(x0=r.x0, y0=r.y0, x1=r.x1, y1=r.y1, text=s["text"], st=_span_style(s))
                    chunks.append(cur)
    for c in chunks:
        c["text"] = c["text"].strip()
    chunks = [c for c in chunks if c["text"]]
    rows, mh = ocr_rows([dict(c, **{}) for c in chunks]) if chunks else ([], 10)
    def style_of(cell):
        return cell.get("st") or {}
    # column clusters for free text
    width = (max([c["x1"] for r in rows for c in r] or [1]) - min([c["x0"] for r in rows for c in r] or [0])) or 1
    tol, cols = 0.35 * mh, []
    for c in sorted((c for r in rows for c in r if (c["x1"] - c["x0"]) < 0.55 * width or len(r) > 1), key=lambda c: c["x0"]):
        for col in cols:
            if c["x0"] <= col[1] + tol and c["x1"] >= col[0] - tol:
                col[0], col[1] = min(col[0], c["x0"]), max(col[1], c["x1"])
                break
        else:
            cols.append([c["x0"], c["x1"]])
    cols.sort()
    merged = []
    for c in cols:
        if merged and c[0] <= merged[-1][1] + tol:
            merged[-1][1] = max(merged[-1][1], c[1])
        else:
            merged.append(list(c))
    cols = merged or [[0, width]]

    def col_of(cell):
        txt = cell["text"]
        if _num_cell(txt) is not None:                       # numbers are right aligned: use overlap
            mid = (cell["x0"] + cell["x1"]) / 2
            return min(range(len(cols)), key=lambda i: 0 if cols[i][0] - tol <= mid <= cols[i][1] + tol
                       else min(abs(mid - cols[i][0]), abs(mid - cols[i][1])))
        idx = 0
        for i, c in enumerate(cols):
            if c[0] <= cell["x0"] + tol:
                idx = i
        return idx

    # ---- order everything top -> bottom
    items = [("row", r[0]["y0"] if r else 0, r) for r in rows] + [("tab", t.bbox[1], t) for t in tabs]
    items.sort(key=lambda x: x[1])
    cur_row, last_y = 1, None
    for kind, y, obj in items:
        if last_y is not None and y - last_y > 26:
            cur_row += 1                                       # keep a blank line where the PDF has a gap
        if kind == "row":
            used = set()
            for cell in obj:
                ci = col_of(cell)
                while ci in used:
                    ci += 1
                used.add(ci)
                st = style_of(cell)
                c = ws.cell(row=cur_row, column=ci + 1)
                num = _num_cell(cell["text"])
                if num:
                    c.value, c.number_format = num
                else:
                    c.value = cell["text"]
                _style_cell(c, st, fill=None, align="right" if num else None)
                need_width(ci, (cell["x1"] - cell["x0"]) / 5.2 + 2 if len(obj) > 1 else min(18, len(cell["text"]) * 0.55 + 2))
            last_y = obj[0]["y1"]
            cur_row += 1
        else:
            t = obj
            data = t.extract()
            rws = t.rows
            base = cur_row
            claimed = set()
            for r, row in enumerate(rws):
                ws.row_dimensions[base + r].height = max(15, min(120, (row.bbox[3] - row.bbox[1]) * 0.95))
                for ci, bb in enumerate(row.cells):
                    if bb is None or (r, ci) in claimed:
                        continue
                    bb = fitz.Rect(bb)
                    cs = 1
                    while ci + cs < len(row.cells) and row.cells[ci + cs] is None:
                        cs += 1
                    rs = 1
                    while r + rs < len(rws) and rws[r + rs].cells[ci] is None:
                        rs += 1
                    for rr in range(r, r + rs):
                        for cc in range(ci, ci + cs):
                            claimed.add((rr, cc))
                    txt = (data[r][ci] if r < len(data) and ci < len(data[r]) else "") or ""
                    txt = txt.strip()
                    spans, st, al = _cell_info(page, bb)
                    c = ws.cell(row=base + r, column=ci + 1)
                    num = _num_cell(txt) if "\n" not in txt else None
                    if num:
                        c.value, c.number_format = num
                    else:
                        c.value = txt
                    fill = _fill_at(fills, bb)
                    _style_cell(c, st or dict(size=10), fill=fill, border=True,
                                align=("right" if num and not al else al) or ("right" if num else None), wrap="\n" in txt or bb.width < 60)
                    if cs > 1 or rs > 1:
                        ws.merge_cells(start_row=base + r, start_column=ci + 1, end_row=base + r + rs - 1, end_column=ci + cs)
                        for rr in range(r, r + rs):
                            for cc in range(ci, ci + cs):
                                ws.cell(row=base + rr, column=cc + 1).border = copy.copy(c.border)
                                if fill:
                                    ws.cell(row=base + rr, column=cc + 1).fill = copy.copy(c.fill)
                    elif r == 0 or ci not in col_w:
                        need_width(ci, bb.width / 5.2)
            for ci in range(t.col_count):
                widths = [fitz.Rect(rr.cells[ci]).width for rr in rws if ci < len(rr.cells) and rr.cells[ci] is not None]
                if widths:
                    need_width(ci, max(widths) / 5.2)
            cur_row = base + len(rws)
            last_y = t.bbox[3]
    for ci, w in col_w.items():
        ws.column_dimensions[get_column_letter(ci + 1)].width = w
    ws.sheet_view.showGridLines = not tabs
    try:                                   # print the whole width on one page
        from openpyxl.worksheet.properties import PageSetupProperties
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        if len(col_w) > 6:
            ws.page_setup.orientation = "landscape"
    except Exception:
        pass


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


# ======================================================================
#  OCR  (built-in RapidOCR engine - no separate install needed)
# ======================================================================
import re as _re0
_engine = None


def _get_engine():
    global _engine
    if _engine is None:
        from rapidocr_onnxruntime import RapidOCR
        _engine = RapidOCR()
    return _engine


def ocr_available():
    try:
        import rapidocr_onnxruntime  # noqa: F401
        return True
    except Exception:
        return False


def ocr_boxes(pil_img):
    """Return [{x0,y0,x1,y1,text}] for an image (pixel coords)."""
    import numpy as np
    im = pil_img.convert("RGB")
    if im.width < 1100:                      # small screenshots OCR better when enlarged
        f = 1100 / im.width
        im = im.resize((int(im.width * f), int(im.height * f)), Image.LANCZOS)
    else:
        f = 1.0
    res, _ = _get_engine()(np.array(im))
    out = []
    for box, text, conf in (res or []):
        xs = [p[0] / f for p in box]
        ys = [p[1] / f for p in box]
        if text.strip():
            out.append(dict(x0=min(xs), y0=min(ys), x1=max(xs), y1=max(ys), text=text.strip()))
    return out


def ocr_rows(boxes):
    """Group OCR boxes into text rows (list of lists of boxes, left to right)."""
    if not boxes:
        return [], 10
    hs = sorted(b["y1"] - b["y0"] for b in boxes)
    mh = hs[len(hs) // 2] or 10
    rows = []
    for b in sorted(boxes, key=lambda b: (b["y0"] + b["y1"]) / 2):
        cy = (b["y0"] + b["y1"]) / 2
        if rows and abs(cy - rows[-1]["cy"]) < 0.6 * mh:
            rows[-1]["items"].append(b)
            n = len(rows[-1]["items"])
            rows[-1]["cy"] = (rows[-1]["cy"] * (n - 1) + cy) / n
        else:
            rows.append(dict(cy=cy, items=[b]))
    out = []
    for r in rows:
        items = sorted(r["items"], key=lambda b: b["x0"])
        merged = [dict(items[0])]
        for b in items[1:]:                  # join pieces of the same cell
            m = merged[-1]
            if b["x0"] - m["x1"] < 0.7 * mh:
                m["text"] += " " + b["text"]
                m["x1"], m["y0"], m["y1"] = max(m["x1"], b["x1"]), min(m["y0"], b["y0"]), max(m["y1"], b["y1"])
            else:
                merged.append(dict(b))
        out.append(merged)
    return out, mh


def ocr_grid(boxes):
    """Rebuild a table: returns (grid[rows][cols] of str, is_table)."""
    rows, mh = ocr_rows(boxes)
    if not rows:
        return [], False
    width = max(b["x1"] for r in rows for b in r) - min(b["x0"] for r in rows for b in r)
    tol = 0.35 * mh
    cols = []
    cells = sorted((c for r in rows for c in r if (c["x1"] - c["x0"]) < 0.55 * width or len(r) > 1),
                   key=lambda c: c["x0"])
    for c in cells:
        for col in cols:
            if c["x0"] <= col[1] + tol and c["x1"] >= col[0] - tol:
                col[0], col[1] = min(col[0], c["x0"]), max(col[1], c["x1"])
                break
        else:
            cols.append([c["x0"], c["x1"]])
    cols.sort()
    merged = []                               # merge columns that ended up overlapping
    for c in cols:
        if merged and c[0] <= merged[-1][1] + tol:
            merged[-1][1] = max(merged[-1][1], c[1])
        else:
            merged.append(list(c))
    cols = merged or [[0, width]]
    grid = []
    for r in rows:
        line = [""] * len(cols)
        for c in r:
            mid = (c["x0"] + c["x1"]) / 2
            idx = min(range(len(cols)), key=lambda i: 0 if cols[i][0] - tol <= mid <= cols[i][1] + tol
                      else min(abs(mid - cols[i][0]), abs(mid - cols[i][1])))
            line[idx] = (line[idx] + " " + c["text"]).strip()
        grid.append(line)
    multi = sum(1 for g in grid if sum(1 for x in g if x) >= 2)
    return grid, len(cols) >= 2 and multi >= max(2, 0.5 * len(grid))


_num = _re0.compile(r"^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$|^[-+]?\d+(\.\d+)?$")


def _to_value(t):
    s = t.strip().replace(" ", "")
    if _num.match(s) and not (len(s) > 1 and s[0] == "0" and "." not in s and "," not in s):
        v = s.replace(",", "")
        return float(v) if "." in v else int(v)
    return t


def _ocr_file(path):
    im = Image.open(path)
    return ocr_boxes(im), im.size


# ---------- Image -> PDF / Word / PPT / Excel ----------
def _norm_image(path):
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
    for k, p in enumerate(paths):
        boxes = _ocr_file(p)[0] if (use_ocr and ocr_available()) else []
        if boxes:
            ocr_used = True
            grid, is_table = ocr_grid(boxes)
            if is_table:
                t = d.add_table(rows=len(grid), cols=len(grid[0]))
                t.style = "Table Grid"
                for i, row in enumerate(grid):
                    for j, v in enumerate(row):
                        t.cell(i, j).text = v
            else:
                for row in ocr_rows(boxes)[0]:
                    d.add_paragraph("    ".join(c["text"] for c in row))
        else:
            b, _ = _norm_image(p)
            d.add_picture(b, width=Inches(6))
        if k < len(paths) - 1:
            d.add_page_break()
    d.save(out)
    return ocr_used


def images_to_ppt(paths, out, editable=True):
    from pptx import Presentation
    from pptx.util import Emu, Pt
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    used = False
    for p in paths:
        s = prs.slides.add_slide(prs.slide_layouts[6])
        sw, sh = prs.slide_width, prs.slide_height
        boxes, (w, h) = ([], Image.open(p).size)
        if editable and ocr_available():
            boxes = _ocr_file(p)[0]
        scale = min(sw / w, sh / h)
        nw, nh = int(w * scale), int(h * scale)
        ox, oy = (sw - nw) // 2, (sh - nh) // 2
        if boxes:
            used = True
            for b in boxes:
                tb = s.shapes.add_textbox(Emu(int(ox + b["x0"] * scale)), Emu(int(oy + b["y0"] * scale)),
                                          Emu(int((b["x1"] - b["x0"]) * scale + 90000)), Emu(int((b["y1"] - b["y0"]) * scale)))
                tf = tb.text_frame
                tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                tf.word_wrap = False
                run = tf.paragraphs[0].add_run()
                run.text = b["text"]
                run.font.size = Pt(max(6, (b["y1"] - b["y0"]) * scale / 12700 * 0.78))
        else:
            bio, _ = _norm_image(p)
            s.shapes.add_picture(bio, ox, oy, nw, nh)
    prs.save(out)
    return used


def _write_grid(ws, grid):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    thin = Side(style="thin", color="BBBBBB")
    for r in grid:
        ws.append([_to_value(c) if c else None for c in r])
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                if isinstance(c.value, (int, float)):
                    c.alignment = Alignment(horizontal="right")
    for c in ws[1]:
        if c.value is not None:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="4F46E5")
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(60, max(10, max(len(str(c.value or "")) for c in col) + 3))


def images_to_excel(paths, out):
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    wb = Workbook()
    wb.remove(wb.active)
    used = False
    for i, p in enumerate(paths, 1):
        ws = wb.create_sheet(f"Image {i}")
        boxes = _ocr_file(p)[0] if ocr_available() else []
        if boxes:
            used = True
            _write_grid(ws, ocr_grid(boxes)[0])
        else:
            b, (w, h) = _norm_image(p)
            tmp = os.path.join(tempfile.gettempdir(), f"zpr_{i}.png")
            Image.open(b).save(tmp)
            img = XLImage(tmp)
            img.width, img.height = min(w, 800), min(w, 800) * h / w
            ws.add_image(img, "A1")
    wb.save(out)
    return used


# ---------- scanned PDF helpers ----------
def pdf_is_scanned(pdf):
    with fitz.open(pdf) as d:
        return sum(len(p.get_text().strip()) for p in d) < 20 * max(1, len(d))


def _page_image(page, dpi=200):
    pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72, dpi / 72), alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def ocr_document(doc, progress=None, dpi=200):
    """Add an invisible text layer to pages that have no text (searchable / selectable)."""
    n = 0
    for i, page in enumerate(doc):
        if progress:
            progress(i, len(doc))
        if len(page.get_text().strip()) >= 20:
            continue
        img = _page_image(page, dpi)
        k = 72 / dpi
        for b in ocr_boxes(img):
            txt = "".join(ch if ord(ch) < 256 else "?" for ch in b["text"])
            fs = max(3.0, (b["y1"] - b["y0"]) * k * 0.82)
            wid = fitz.get_text_length(txt, "helv", fs)
            target = (b["x1"] - b["x0"]) * k
            if wid > 0 and target > 0:
                fs = max(3.0, min(fs * 1.4, fs * target / wid))
            pt = fitz.Point(b["x0"] * k, b["y1"] * k - (b["y1"] - b["y0"]) * k * 0.2) * page.derotation_matrix
            page.insert_text(pt, txt, fontsize=fs, fontname="helv", render_mode=3)
            n += 1
    if progress:
        progress(len(doc), len(doc))
    return n


def make_searchable(pdf, out, progress=None):
    with fitz.open(pdf) as doc:
        n = ocr_document(doc, progress)
        doc.save(out, garbage=3, deflate=True)
    return n


def pdf_to_text(pdf, out):
    parts = []
    with fitz.open(pdf) as doc:
        for i, page in enumerate(doc, 1):
            t = page.get_text().strip()
            if len(t) < 20 and ocr_available():
                rows, _ = ocr_rows(ocr_boxes(_page_image(page)))
                t = "\n".join("   ".join(c["text"] for c in r) for r in rows)
            parts.append(f"----- Page {i} -----\n{t}\n")
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(parts))


def add_watermark(pdf, out, text, opacity=0.18):
    font_file = None
    if any(ord(c) > 255 for c in text):
        for p in (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\tahoma.ttf",
                  "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
            if os.path.exists(p):
                font_file = p
                break
    font = fitz.Font(fontfile=font_file) if font_file else fitz.Font("hebo")
    with fitz.open(pdf) as doc:
        for page in doc:
            r = page.rect
            diag = (r.width ** 2 + r.height ** 2) ** 0.5
            unit = font.text_length(text, fontsize=1) or 1
            fs = min(150, 0.62 * diag / unit)
            c = fitz.Point(r.width / 2, r.height / 2)
            tw = fitz.TextWriter(r, opacity=opacity, color=(0.45, 0.45, 0.5))
            tw.append(fitz.Point(c.x - font.text_length(text, fontsize=fs) / 2, c.y + fs / 3), text, font=font, fontsize=fs)
            tw.write_text(page, morph=(c, fitz.Matrix(45)), overlay=True)
        doc.save(out, garbage=3, deflate=True)


def add_page_numbers(pdf, out, position="bottom-center"):
    with fitz.open(pdf) as doc:
        total = len(doc)
        for i, page in enumerate(doc, 1):
            r = page.rect
            box_w = r.width
            al = {"left": 0, "center": 1, "right": 2}[position.split("-")[1]]
            y = r.height - 34 if position.startswith("bottom") else 14
            page.insert_textbox(fitz.Rect(36, y, box_w - 36, y + 22), f"Page {i} of {total}",
                                fontsize=10, fontname="helv", color=(0.25, 0.25, 0.3), align=al)
        doc.save(out, garbage=3, deflate=True)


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


def ocr_bytes(data, progress=None):
    doc = fitz.open("pdf", data)
    n = ocr_document(doc, progress)
    out = doc.tobytes(garbage=3, deflate=True)
    doc.close()
    return out, n


def image_to_text(path, out):
    boxes = _ocr_file(path)[0] if ocr_available() else []
    rows, _ = ocr_rows(boxes)
    lines = ["   ".join(c["text"] for c in r) for r in rows]
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return len(lines)
