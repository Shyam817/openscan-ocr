"""OpenScan OCR engine: Tesseract-based OCR with searchable PDF, DOCX and table->XLSX export.

Clean-room implementation built on open-source components only
(Tesseract, OpenCV, PyMuPDF, python-docx, openpyxl).
"""
import os
import statistics
import subprocess
import tempfile
from concurrent.futures import ThreadPoolExecutor

import cv2
import fitz  # PyMuPDF
import numpy as np
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image

DPI = 300
MAX_EDGE = 6000  # px, safety cap for huge scans
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif"}

LANG_NAMES = {
    "eng": "English", "deu": "German", "fra": "French", "spa": "Spanish", "ita": "Italian",
    "por": "Portuguese", "nld": "Dutch", "pol": "Polish", "rus": "Russian", "ara": "Arabic",
    "heb": "Hebrew", "hin": "Hindi", "ind": "Indonesian", "chi_sim": "Chinese (Simplified)",
    "chi_tra": "Chinese (Traditional)", "jpn": "Japanese", "jpn_vert": "Japanese (vertical)",
    "kor": "Korean", "tur": "Turkish", "ukr": "Ukrainian", "vie": "Vietnamese", "tha": "Thai",
    "ell": "Greek", "swe": "Swedish", "dan": "Danish", "fin": "Finnish", "nor": "Norwegian",
    "ces": "Czech", "ron": "Romanian", "hun": "Hungarian", "ben": "Bengali", "tam": "Tamil",
}


# --------------------------------------------------------------------------- input
def available_languages():
    try:
        out = subprocess.run(["tesseract", "--list-langs"], capture_output=True, text=True, timeout=20)
        codes = [l.strip() for l in out.stdout.splitlines()[1:] if l.strip() and l.strip() != "osd"]
    except Exception:
        codes = ["eng"]
    return [{"code": c, "name": LANG_NAMES.get(c, c)} for c in sorted(codes)]


def validate_langs(langs):
    ok = {l["code"] for l in available_languages()}
    langs = [l for l in langs if l in ok]
    return langs or (["eng"] if "eng" in ok else sorted(ok)[:1])


def count_pages(path):
    if os.path.splitext(path)[1].lower() == ".pdf":
        with fitz.open(path) as d:
            return d.page_count
    with Image.open(path) as im:
        return getattr(im, "n_frames", 1)


def load_page(path, index, dpi=DPI):
    """Return page `index` as an RGB PIL image."""
    if os.path.splitext(path)[1].lower() == ".pdf":
        with fitz.open(path) as d:
            pix = d[index].get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    else:
        with Image.open(path) as im:
            im.seek(index)
            img = im.convert("RGB")
    longest = max(img.size)
    if longest > MAX_EDGE:
        s = MAX_EDGE / longest
        img = img.resize((int(img.width * s), int(img.height * s)), Image.LANCZOS)
    return img


# --------------------------------------------------------------------------- preprocessing
def estimate_skew(img, max_angle=6.0):
    """Projection-profile skew estimate in degrees (apply with PIL rotate)."""
    g = np.array(img.convert("L"))
    s = 900.0 / g.shape[1]
    if s < 1:
        g = cv2.resize(g, None, fx=s, fy=s, interpolation=cv2.INTER_AREA)
    bw = cv2.threshold(g, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    h, w = bw.shape
    center = (w / 2, h / 2)

    def score(a):
        m = cv2.getRotationMatrix2D(center, a, 1.0)
        r = cv2.warpAffine(bw, m, (w, h), flags=cv2.INTER_NEAREST)
        return float(np.var(r.sum(axis=1)))

    coarse = np.arange(-max_angle, max_angle + 0.01, 0.5)
    best = max(coarse, key=score)
    fine = np.arange(best - 0.5, best + 0.51, 0.1)
    best = max(fine, key=score)
    return 0.0 if abs(best) < 0.2 else float(best)


def deskew(img):
    a = estimate_skew(img)
    if a == 0.0:
        return img, 0.0
    return img.rotate(a, resample=Image.BICUBIC, fillcolor=(255, 255, 255)), a


# --------------------------------------------------------------------------- OCR
def _run_tesseract(img, lang, workdir, stem):
    """One Tesseract pass producing a searchable one-page PDF plus word-level TSV."""
    src = os.path.join(workdir, stem + ".jpg")
    img.save(src, "JPEG", quality=90, dpi=(DPI, DPI))
    base = os.path.join(workdir, stem)
    env = dict(os.environ, OMP_THREAD_LIMIT="1")
    cmd = ["tesseract", src, base, "-l", "+".join(lang), "--psm", "3", "--dpi", str(DPI), "pdf", "tsv"]
    p = subprocess.run(cmd, capture_output=True, text=True, env=env, timeout=600)
    if p.returncode != 0:
        raise RuntimeError("tesseract failed: " + p.stderr.strip()[:300])
    words = []
    with open(base + ".tsv", encoding="utf-8") as f:
        next(f, None)
        for row in f:
            c = row.rstrip("\n").split("\t", 11)
            if len(c) < 12 or c[0] != "5":
                continue
            text = c[11].strip()
            conf = float(c[10])
            if not text or conf < 0:
                continue
            words.append({"text": text, "conf": conf, "x": int(c[6]), "y": int(c[7]), "w": int(c[8]),
                          "h": int(c[9]), "b": int(c[2]), "p": int(c[3]), "l": int(c[4])})
    return words, base + ".pdf"


def build_paragraphs(words):
    """Group words into paragraphs/lines, preserving Tesseract's reading order."""
    paras = {}
    for w in words:
        paras.setdefault((w["b"], w["p"]), {}).setdefault(w["l"], []).append(w)
    out = []
    for lines in paras.values():
        ls = []
        for ws in lines.values():
            ws.sort(key=lambda w: w["x"])
            ls.append({
                "text": " ".join(w["text"] for w in ws),
                "x0": min(w["x"] for w in ws), "y0": min(w["y"] for w in ws),
                "x1": max(w["x"] + w["w"] for w in ws), "y1": max(w["y"] + w["h"] for w in ws),
                "h": statistics.median(w["h"] for w in ws),
            })
        ls.sort(key=lambda l: l["y0"])
        out.append({
            "lines": ls, "text": " ".join(l["text"] for l in ls),
            "x0": min(l["x0"] for l in ls), "y0": min(l["y0"] for l in ls),
            "x1": max(l["x1"] for l in ls), "y1": max(l["y1"] for l in ls),
            "h": statistics.median(l["h"] for l in ls),
        })
    return out


# --------------------------------------------------------------------------- tables
def _cluster(values, tol):
    values = sorted(values)
    groups = []
    for v in values:
        if groups and v - groups[-1][-1] <= tol:
            groups[-1].append(v)
        else:
            groups.append([v])
    return [sum(g) / len(g) for g in groups]


def detect_tables(img, words):
    """Find ruled tables via line morphology and fill cells with OCR words."""
    g = np.array(img.convert("L"))
    H, W = g.shape
    bw = cv2.adaptiveThreshold(cv2.bitwise_not(g), 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY, 15, -2)
    horiz = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (max(W // 40, 25), 1)))
    vert = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(H // 50, 25))))
    mask = cv2.dilate(cv2.add(horiz, vert), np.ones((3, 3), np.uint8), iterations=2)
    contours, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    tables = []
    for c in sorted(contours, key=lambda c: cv2.boundingRect(c)[1]):
        x, y, w, h = cv2.boundingRect(c)
        if w < W * 0.12 or h < 40 or w * h > 0.97 * W * H:
            continue
        crop = cv2.bitwise_not(mask[y:y + h, x:x + w])
        cc, _ = cv2.findContours(crop, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        cells = []
        for k in cc:
            cx, cy, cw, ch = cv2.boundingRect(k)
            if cw < 15 or ch < 15 or cw * ch > 0.9 * w * h:
                continue
            cells.append((cx + x, cy + y, cw, ch))
        if len(cells) < 4:
            continue
        tol = max(8, int(statistics.median(c[3] for c in cells) * 0.25))
        rows = _cluster([c[1] for c in cells], tol)
        cols = _cluster([c[0] for c in cells], max(8, int(statistics.median(c[2] for c in cells) * 0.25)))
        if len(rows) < 2 or len(cols) < 2:
            continue
        grid = [["" for _ in cols] for _ in rows]
        for cx, cy, cw, ch in cells:
            r = min(range(len(rows)), key=lambda i: abs(rows[i] - cy))
            cl = min(range(len(cols)), key=lambda i: abs(cols[i] - cx))
            inside = [w_ for w_ in words
                      if cx <= w_["x"] + w_["w"] / 2 <= cx + cw and cy <= w_["y"] + w_["h"] / 2 <= cy + ch]
            inside.sort(key=lambda w_: (w_["y"] + w_["h"] / 2, w_["x"]))
            lines, cur, last = [], [], None
            for w_ in inside:
                mid = w_["y"] + w_["h"] / 2
                if last is not None and abs(mid - last) > 0.6 * w_["h"]:
                    lines.append(cur)
                    cur = []
                cur.append(w_)
                last = mid
            if cur:
                lines.append(cur)
            grid[r][cl] = "\n".join(" ".join(x_["text"] for x_ in sorted(l, key=lambda q: q["x"])) for l in lines)
        if not any(any(cell for cell in row) for row in grid):
            continue
        tables.append({"bbox": (x, y, w, h), "grid": grid})
    return tables


def _in_bbox(w, bbox):
    x, y, bw, bh = bbox
    cx, cy = w["x"] + w["w"] / 2, w["y"] + w["h"] / 2
    return x - 4 <= cx <= x + bw + 4 and y - 4 <= cy <= y + bh + 4


# --------------------------------------------------------------------------- job pipeline
def process_document(path, outdir, langs, do_deskew=True, do_tables=True, progress=None, workers=4):
    """OCR every page. Returns {'pages': [...], 'files': {...}} and writes all exports to outdir."""
    os.makedirs(outdir, exist_ok=True)
    langs = validate_langs(langs)
    total = count_pages(path)
    work = tempfile.mkdtemp(prefix="ocr_", dir=outdir)
    done = [0]

    def do_page(i):
        img = load_page(path, i)
        angle = 0.0
        if do_deskew:
            img, angle = deskew(img)
        words, pdf_path = _run_tesseract(img, langs, work, f"p{i:04d}")
        paras = build_paragraphs(words)
        tables = detect_tables(img, words) if do_tables else []
        thumb = img.copy()
        thumb.thumbnail((1400, 1400))
        thumb.save(os.path.join(outdir, f"page{i + 1}.jpg"), "JPEG", quality=80)
        done[0] += 1
        if progress:
            progress(done[0], total)
        return {"n": i + 1, "size": img.size, "angle": angle, "words": words, "paras": paras,
                "tables": tables, "pdf": pdf_path}

    with ThreadPoolExecutor(max_workers=max(1, min(workers, total))) as ex:
        pages = list(ex.map(do_page, range(total)))

    files = {
        "pdf": write_pdf(pages, os.path.join(outdir, "result.pdf")),
        "docx": write_docx(pages, os.path.join(outdir, "result.docx")),
        "xlsx": write_xlsx(pages, os.path.join(outdir, "result.xlsx")),
        "txt": write_txt(pages, os.path.join(outdir, "result.txt")),
    }
    return {"pages": pages, "files": files, "langs": langs}


def page_text(page):
    """Plain text for a page: paragraphs in reading order with tables rendered as tab-separated rows."""
    tables = page["tables"]
    out, placed = [], set()
    for p in page["paras"]:
        if any(_in_bbox({"x": p["x0"], "y": p["y0"], "w": p["x1"] - p["x0"], "h": p["y1"] - p["y0"]}, t["bbox"])
               for t in tables):
            continue
        for ti, t in enumerate(tables):
            if ti not in placed and t["bbox"][1] <= p["y0"]:
                out.append("\n".join("\t".join(c.replace("\n", " ") for c in r) for r in t["grid"]))
                placed.add(ti)
        out.append("\n".join(l["text"] for l in p["lines"]))
    for ti, t in enumerate(tables):
        if ti not in placed:
            out.append("\n".join("\t".join(c.replace("\n", " ") for c in r) for r in t["grid"]))
    return "\n\n".join(out)


# --------------------------------------------------------------------------- writers
def write_txt(pages, path):
    with open(path, "w", encoding="utf-8") as f:
        for i, p in enumerate(pages):
            if i:
                f.write("\n\n\f")
            f.write(page_text(p))
    return path


def write_pdf(pages, path):
    out = fitz.open()
    for p in pages:
        with fitz.open(p["pdf"]) as src:
            out.insert_pdf(src)
    out.save(path, garbage=3, deflate=True)
    out.close()
    return path


def _align(par, page_w):
    left, right = par["x0"] / page_w, 1 - par["x1"] / page_w
    center_off = abs((par["x0"] + par["x1"]) / 2 - page_w / 2) / page_w
    if center_off < 0.03 and left > 0.1:
        return WD_ALIGN_PARAGRAPH.CENTER
    if right < 0.08 and left > 0.35:
        return WD_ALIGN_PARAGRAPH.RIGHT
    return WD_ALIGN_PARAGRAPH.LEFT


def write_docx(pages, path):
    doc = Document()
    sec = doc.sections[0]
    ow, oh = pages[0]["size"]
    landscape = ow > oh
    sec.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = (Inches(11.69), Inches(8.27)) if landscape else (Inches(8.27), Inches(11.69))
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Inches(0.8))
    doc.styles["Normal"].paragraph_format.space_after = Pt(6)

    for pi, page in enumerate(pages):
        pw, ph = page["size"]
        tables, placed = page["tables"], set()

        def emit_table(ti):
            t = tables[ti]
            rows, cols = len(t["grid"]), len(t["grid"][0])
            tbl = doc.add_table(rows=rows, cols=cols)
            tbl.style = "Table Grid"
            for r in range(rows):
                for c in range(cols):
                    tbl.cell(r, c).text = t["grid"][r][c]
            doc.add_paragraph()

        for par in page["paras"]:
            box = {"x": par["x0"], "y": par["y0"], "w": par["x1"] - par["x0"], "h": par["y1"] - par["y0"]}
            if any(_in_bbox(box, t["bbox"]) for t in tables):
                continue
            for ti, t in enumerate(tables):
                if ti not in placed and t["bbox"][1] <= par["y0"]:
                    emit_table(ti)
                    placed.add(ti)
            para = doc.add_paragraph()
            para.alignment = _align(par, pw)
            pt = max(8.0, min(28.0, par["h"] / DPI * 72 / 0.85))
            run = para.add_run(par["text"])
            run.font.size = Pt(round(pt * 2) / 2)
            if pt >= 15 and len(par["lines"]) <= 2:
                run.bold = True
        for ti in range(len(tables)):
            if ti not in placed:
                emit_table(ti)
        if pi < len(pages) - 1:
            doc.add_page_break()
    doc.save(path)
    return path


def write_xlsx(pages, path):
    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    n_tables = 0
    for page in pages:
        for ti, t in enumerate(page["tables"], 1):
            n_tables += 1
            ws = wb.create_sheet(f"P{page['n']}-T{ti}")
            for r, row in enumerate(t["grid"], 1):
                for c, val in enumerate(row, 1):
                    v = val
                    s = val.replace(",", "").replace(" ", "")
                    try:
                        if s and s.lstrip("-").replace(".", "", 1).isdigit():
                            v = float(s) if "." in s else int(s)
                    except ValueError:
                        pass
                    cell = ws.cell(row=r, column=c, value=v)
                    cell.border = border
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                    if r == 1:
                        cell.font = Font(bold=True)
                        cell.fill = PatternFill("solid", fgColor="EDEDED")
            for c in range(1, len(t["grid"][0]) + 1):
                width = max((len(str(ws.cell(row=r, column=c).value or "").split("\n")[0]) for r in range(1, ws.max_row + 1)), default=8)
                ws.column_dimensions[get_column_letter(c)].width = min(max(width + 2, 8), 60)
    if n_tables == 0:  # fallback: one text line per row so the export is still useful
        ws = wb.create_sheet("Text")
        ws.append(["Page", "Line"])
        for page in pages:
            for par in page["paras"]:
                for l in par["lines"]:
                    ws.append([page["n"], l["text"]])
        ws.column_dimensions["B"].width = 100
    wb.save(path)
    return path
