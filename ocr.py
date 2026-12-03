"""Built-in OCR (RapidOCR / ONNX) -> text lines, tables, editable output. No external install needed."""
import os, re
from PIL import Image

_engine = None


def available():
    try:
        import rapidocr_onnxruntime  # noqa
        return True
    except Exception:
        return False


def _eng():
    global _engine
    if _engine is None:
        from rapidocr_onnxruntime import RapidOCR
        _engine = RapidOCR()
    return _engine


def ocr_image(img):
    """img: PIL.Image or path. Returns (items, (w, h)); item = dict(x0,y0,x1,y1,text) in image pixels."""
    import numpy as np
    if isinstance(img, (str, os.PathLike)):
        img = Image.open(img)
    img = img.convert("RGB")
    w, h = img.size
    scale = 1.0
    if max(w, h) < 1400:
        scale = 2.0
    elif max(w, h) > 3200:
        scale = 3200 / max(w, h)
    work = img if scale == 1 else img.resize((int(w * scale), int(h * scale)), Image.LANCZOS)
    res, _ = _eng()(np.array(work))
    items = []
    for box, text, score in (res or []):
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        t = str(text).strip()
        if t:
            items.append(dict(x0=min(xs) / scale, y0=min(ys) / scale, x1=max(xs) / scale, y1=max(ys) / scale, text=t))
    return items, (w, h)


def build_rows(items, width):
    """Group OCR boxes into rows and columns -> list of rows (list of cell strings)."""
    if not items:
        return []
    hs = sorted(i["y1"] - i["y0"] for i in items)
    mh = max(hs[len(hs) // 2], 6)
    items = sorted(items, key=lambda i: (i["y0"] + i["y1"]) / 2)
    rows = []
    for it in items:
        cy = (it["y0"] + it["y1"]) / 2
        if rows and abs(cy - rows[-1]["cy"]) < mh * 0.6:
            rows[-1]["items"].append(it)
            rows[-1]["cy"] = sum((i["y0"] + i["y1"]) / 2 for i in rows[-1]["items"]) / len(rows[-1]["items"])
        else:
            rows.append(dict(cy=cy, items=[it]))
    # columns = merged horizontal projections of narrow boxes
    narrow = [i for i in items if (i["x1"] - i["x0"]) < width * 0.55]
    ivs = sorted((i["x0"], i["x1"]) for i in (narrow or items))
    cols = []
    for a, b in ivs:
        if cols and a <= cols[-1][1] + mh * 0.5:
            cols[-1][1] = max(cols[-1][1], b)
        else:
            cols.append([a, b])
    out = []
    for r in rows:
        cells = [""] * len(cols)
        for it in sorted(r["items"], key=lambda i: i["x0"]):
            cx = it["x0"] if (it["x1"] - it["x0"]) >= width * 0.55 else (it["x0"] + it["x1"]) / 2
            ci = next((k for k, c in enumerate(cols) if c[0] - mh * 0.3 <= cx <= c[1] + mh * 0.3), None)
            if ci is None:
                ci = min(range(len(cols)), key=lambda k: abs((cols[k][0] + cols[k][1]) / 2 - cx))
            cells[ci] = (cells[ci] + " " + it["text"]).strip()
        out.append(cells)
    # drop columns that are completely empty
    keep = [k for k in range(len(cols)) if any(r[k] for r in out)]
    return [[r[k] for k in keep] for r in out]


_NUM = re.compile(r"^\(?-?\s?\d{1,3}(,\d{3})+(\.\d+)?\)?$|^\(?-?\d+(\.\d+)?\)?$")


def to_value(s):
    """'12,500' -> 12500 (real Excel number), '(1,200)' -> -1200, otherwise text."""
    t = s.strip().replace(" ", "")
    if _NUM.match(t):
        neg = t.startswith("(") and t.endswith(")") or t.startswith("-")
        n = t.strip("()-").replace(",", "")
        try:
            v = float(n) if "." in n else int(n)
            return -v if neg else v
        except ValueError:
            pass
    return s


def is_table(rows):
    if len(rows) < 2:
        return False
    ncols = max(len(r) for r in rows)
    multi = sum(1 for r in rows if sum(1 for c in r if c) >= 2)
    return ncols >= 2 and multi >= max(2, len(rows) // 2)
