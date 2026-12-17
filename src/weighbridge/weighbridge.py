r"""Extract quarry ticket numbers and weighbridge check data from scanned PDFs.

Usage:
    uv run read  [INPUT_DIR] [--out OUTPUT_DIR] [--workers N]
    uv run train [INPUT_DIR]
    uv run split [--results WORKBOOK]   (default: check-split.xlsx)

Default folders: Documents\weighbridge (output), Documents\weighbridge\scans (input).

Folder rules:
    * Folders named "only bills": every page is a weighbridge check.
    * Any other folder: odd pages (1, 3, 5, ...) are quarry tickets and each
      is followed by its weighbridge check on the next (even) page. Every PDF
      in such a folder must have an even page count; the script waits until
      the user fixes the files that do not.

Ticket numbers are printed in red. They are isolated by colour, split into
single digits and recognised with a nearest-neighbour model built by the
`train` command (digit_templates.npz). Without a model, Tesseract is used.
"""

from __future__ import annotations

import argparse
import datetime as dt
import os
import re
import shutil
import sys
from collections import Counter
from concurrent.futures import ProcessPoolExecutor
from itertools import product
from pathlib import Path

import numpy as np
import pymupdf
import pytesseract
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from PIL import Image, ImageFilter, ImageOps

# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------
def _documents_dir() -> Path:
    """The user's real Documents folder (follows OneDrive / folder redirection on Windows)."""
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes
        buf = ctypes.create_unicode_buffer(wintypes.MAX_PATH)
        # CSIDL_PERSONAL = 5 (My Documents), SHGFP_TYPE_CURRENT = 0
        if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0 and buf.value:
            return Path(buf.value)
    return Path.home() / "Documents"


def _find_tesseract() -> str | None:
    """Tesseract on PATH, else the default Windows install locations."""
    found = shutil.which("tesseract")
    if found:
        return found
    for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"),
                 os.environ.get("LOCALAPPDATA") and str(Path(os.environ["LOCALAPPDATA"]) / "Programs")):
        if base and (exe := Path(base) / "Tesseract-OCR" / "tesseract.exe").exists():
            return str(exe)
    return None


SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_OUTPUT_DIR = _documents_dir() / "weighbridge"
DEFAULT_INPUT_DIR = DEFAULT_OUTPUT_DIR / "scans"
MODEL_PATH = SCRIPT_DIR / "digit_templates.npz"
TESSERACT_CMD = _find_tesseract()
BILLS_ONLY_FOLDER = "only bills"

DPI = 300
MAX_WEIGHT_KG = 150_000          # anything above is treated as an OCR error
MIN_WEIGHT_KG = 1_000
DIGIT_SIZE = (21, 28)            # (w, h) of a normalised digit glyph
UNCERTAIN_SIMILARITY = 0.80      # below this a ticket digit is flagged

if TESSERACT_CMD:
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_CMD


def require_tesseract() -> None:
    if not TESSERACT_CMD:
        sys.exit("Tesseract OCR was not found.\n"
                 "Install it from https://github.com/UB-Mannheim/tesseract/wiki "
                 "(default location C:\\Program Files\\Tesseract-OCR) or add tesseract.exe to PATH.")


# --------------------------------------------------------------------------
# Rendering helpers
# --------------------------------------------------------------------------
def render_rgb(page: pymupdf.Page) -> Image.Image:
    pix = page.get_pixmap(dpi=DPI, colorspace=pymupdf.csRGB)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def render_gray(page: pymupdf.Page) -> Image.Image:
    pix = page.get_pixmap(dpi=DPI, colorspace=pymupdf.csGRAY)
    return Image.frombytes("L", (pix.width, pix.height), pix.samples)


def runs(mask: np.ndarray, max_gap: int) -> list[tuple[int, int]]:
    """Group the True indices of a 1-D mask into (start, end) runs."""
    idx = np.nonzero(mask)[0]
    if not len(idx):
        return []
    out, start, prev = [], idx[0], idx[0]
    for k in idx[1:]:
        if k - prev > max_gap:
            out.append((start, prev))
            start = k
        prev = k
    out.append((start, prev))
    return out


# --------------------------------------------------------------------------
# Quarry ticket: red number
# --------------------------------------------------------------------------
def red_map(img: Image.Image) -> np.ndarray:
    """Per-pixel 'red ink' strength (0 = not red). Pink paper and blue/purple
    pen are rejected by requiring a red hue and a saturation above paper level."""
    hsv = np.asarray(img.convert("HSV")).astype(np.int16)
    h, s, v = hsv[..., 0], hsv[..., 1], hsv[..., 2]
    red_hue = (h >= 215) | (h <= 20)
    # Paper colour: on pink paper the background itself has a red hue with
    # saturation ~80, so the ink threshold must be higher than on other papers.
    paper = (s > 25) & (v > 150)
    pink_paper = False
    if paper.mean() > 0.10:
        ph = int(np.median(h[paper]))
        pink_paper = ph >= 215 or ph <= 10
    floor = 85 if pink_paper else 50
    return np.where(red_hue & (v >= 90), np.clip(s - floor, 0, None), 0)


def locate_number(rm: np.ndarray) -> np.ndarray | None:
    """Crop of the red-strength map around the printed ticket number."""
    mask = rm > 12
    best = None
    for top, bottom in runs(mask.sum(1) >= 8, 6):
        if not 25 <= bottom - top <= 200:
            continue
        band = mask[top:bottom + 1]
        for left, right in runs(band.sum(0) > 0, 60):
            if right - left <= 80:
                continue
            score = band[:, left:right + 1].sum()
            if best is None or score > best[0]:
                best = (score, top, bottom, left, right)
    if best is None:
        return None
    _, top, bottom, left, right = best
    return rm[max(top - 15, 0):bottom + 15, max(left - 20, 0):right + 20]


def segment_digits(crop: np.ndarray) -> list[np.ndarray]:
    mask = crop > 12
    spans = [(l, r) for l, r in runs(mask.sum(0) > 0, 3)
             if r - l >= 4 and mask[:, l:r + 1].sum() >= 40]
    if not spans:
        return []
    # A faint digit can break into a wide piece and a sliver: join them back.
    med_w = np.median([r - l + 1 for l, r in spans])
    merged = [spans[0]]
    for l, r in spans[1:]:
        pl, pr = merged[-1]
        if (min(pr - pl + 1, r - l + 1) < 0.35 * med_w) and (r - pl + 1) <= 1.3 * med_w:
            merged[-1] = (pl, r)
        else:
            merged.append((l, r))
    glyphs = []
    for left, right in merged:
        rows = np.nonzero(mask[:, left:right + 1].any(1))[0]
        glyphs.append(crop[rows.min():rows.max() + 1, left:right + 1])
    med = np.median([g.shape[0] for g in glyphs])
    return [g for g in glyphs if abs(g.shape[0] - med) <= 0.25 * med]


def glyph_feature(glyph: np.ndarray) -> np.ndarray:
    """Normalised glyph vector. Narrow glyphs (the digit 1) are centred in a
    box instead of being stretched, so they keep their shape."""
    scaled = np.clip(glyph.astype(np.int32) * 255 // max(int(glyph.max()), 1), 0, 255)
    h, w = scaled.shape
    box_w = max(w, int(round(h * DIGIT_SIZE[0] / DIGIT_SIZE[1])))
    box = np.zeros((h, box_w), np.uint8)
    x = (box_w - w) // 2
    box[:, x:x + w] = scaled
    img = Image.fromarray(box).resize(DIGIT_SIZE, Image.BILINEAR)
    v = np.asarray(img, float).ravel()
    v -= v.mean()
    n = np.linalg.norm(v)
    return v / n if n else v


class DigitModel:
    def __init__(self, features: np.ndarray, labels: np.ndarray):
        self.features, self.labels = features, labels

    @classmethod
    def load(cls) -> "DigitModel | None":
        if not MODEL_PATH.exists():
            return None
        data = np.load(MODEL_PATH)
        return cls(data["features"], data["labels"])

    def save(self) -> None:
        np.savez_compressed(MODEL_PATH, features=self.features, labels=self.labels)

    def classify(self, glyphs: list[np.ndarray]) -> tuple[str, float]:
        text, sims = "", []
        for g in glyphs:
            sim = self.features @ glyph_feature(g)
            votes = Counter()
            for k in np.argsort(sim)[-3:]:      # 3 nearest, similarity-weighted
                votes[int(self.labels[k])] += float(sim[k])
            text += str(votes.most_common(1)[0][0])
            sims.append(float(sim.max()))
        return text, (min(sims) if sims else 0.0)


def tesseract_number(crop: np.ndarray) -> str:
    scaled = np.clip(crop.astype(np.int32) * 255 // max(int(crop.max()), 1), 0, 255)
    img = ImageOps.expand(Image.fromarray((255 - scaled).astype(np.uint8)), 30, fill=255)
    txt = pytesseract.image_to_string(
        img, config="--psm 7 -c tessedit_char_whitelist=0123456789")
    return re.sub(r"\D", "", txt)


def page_orientation(img: Image.Image) -> int | None:
    """0 or 180 when Tesseract's orientation detection is confident, else None."""
    try:
        osd = pytesseract.image_to_osd(img, config="--psm 0")
    except pytesseract.TesseractError:
        return None
    rotate = re.search(r"Rotate:\s*(\d+)", osd)
    conf = re.search(r"Orientation confidence:\s*([\d.]+)", osd)
    if rotate and conf and float(conf.group(1)) >= 1.5 and rotate.group(1) in ("0", "180"):
        return int(rotate.group(1))
    return None


def ticket_glyphs(page: pymupdf.Page) -> tuple[np.ndarray | None, list[np.ndarray], int | None]:
    """Red number crop, its digit glyphs (upright when the page is detected as
    upside down) and the detected orientation."""
    img = render_rgb(page)
    crop = locate_number(red_map(img))
    if crop is None:
        return None, [], None
    orientation = page_orientation(render_gray(page))
    if orientation == 180:
        crop = np.rot90(crop, 2)
    return crop, segment_digits(crop), orientation


def read_ticket(page: pymupdf.Page, model: DigitModel | None) -> tuple[str, str]:
    """Returns (ticket number, note)."""
    crop, glyphs, orientation = ticket_glyphs(page)
    if crop is None or not glyphs:
        return "", "Ticket No not found"
    if model is None:
        num = tesseract_number(crop)
        return num, "" if num else "Ticket No not read"
    num, sim = model.classify(glyphs)
    if orientation is None:
        # Orientation unknown: try upside down too; it must clearly win
        # (0s look the same both ways).
        flipped = model.classify([np.rot90(g, 2) for g in reversed(glyphs)])
        if flipped[1] > sim + 0.05:
            num, sim = flipped
    note = "" if sim >= UNCERTAIN_SIMILARITY else "Ticket No uncertain"
    return num, note


# --------------------------------------------------------------------------
# Weighbridge check
# --------------------------------------------------------------------------
def check_variants(gray: Image.Image):
    """Image variants that suit the dark (format 1) and faint (format 2) prints."""
    g = np.asarray(gray).astype(np.float32)
    for lo, hi in ((200, 250), (170, 240)):
        s = np.clip((g - lo) / (hi - lo) * 255, 0, 255).astype(np.uint8)
        yield Image.fromarray(s).filter(ImageFilter.MedianFilter(3))
    yield gray


def weight_candidates(raw: str) -> list[tuple[int, float]]:
    """Possible weights from an OCR'd digit string. Leading junk digits (dot
    leaders read as digits) are handled by also offering shorter suffixes."""
    digits = re.sub(r"\D", "", raw)
    out = []
    for k in range(len(digits)):
        part = digits[k:]
        if len(part) < 3:
            break
        val = int(part)
        if MIN_WEIGHT_KG <= val <= MAX_WEIGHT_KG:
            out.append((val, 1.0 if k == 0 else 0.4))
    return out


DIGIT_LOOKALIKES = str.maketrans("LIl|iOoDQSsBZ", "1111100005582")


def parse_check_text(text: str) -> dict[str, list]:
    t = text.upper().replace("İ", "I").replace("Ş", "S")
    found: dict[str, list] = {"kayit": [], "irs": [], "t1": [], "t2": [], "net": []}

    for m in re.finditer(r"KAYIT\s*N\S*\s*(\d{4,6})", t):
        found["kayit"].append(m.group(1))
    for m in re.finditer(r"F[I1L]?[S$]\s*N[O0]\s*\W*\s*(\d{4,6})", t):
        found["kayit"].append(m.group(1))

    for line in t.splitlines():
        m = re.search(r"R[SG]A[LI1]\w*", line)
        if m and "KANTAR" not in line:
            # The value is the first real token after the label. Skip "NO",
            # dot leaders and the 1-char remains of the ':' separator.
            for tok in line[m.end():].split():
                tok = tok.split(":")[-1].strip("|()[]¢;,'\"«»")
                if len(tok) <= 1 or re.fullmatch(r"[\W_]*|N[O0]G?\W*|[.\w]*\.{2,}\w?", tok):
                    continue
                tok = tok.translate(DIGIT_LOOKALIKES)
                if re.fullmatch(r"\d{2,7}", tok):
                    found["irs"].append(tok)
                break

        # "1.TARTIM" / "2.Tartı" (OCR may garble the word); skip KANTAR, TARIHI.
        for m in re.finditer(r"(\S?)\s*[.,]?\s*(?<!KAN)TA[RT](?!IH)\w*(.*?)(?:K\s*[GQ9A]\b|$)", line):
            if not re.search(r"\d{3}", m.group(2)):
                continue
            which = "t2" if "2" in m.group(1) else "t1"
            val = m.group(2).split(":")[-1]
            found[which].extend(weight_candidates(val))

        m = re.search(r"\b(?:N[EI]T|HET)\w*(.*?)(?:K\s*[GQ9A]\b|$)", line)
        if m:
            found["net"].extend(weight_candidates(m.group(1).split(":")[-1]))
    return found


def choose_weights(c1: Counter, c2: Counter, cn: Counter):
    """Pick (tare1, tare2, net) preferring a combination where |t1 - t2| = net."""
    def top(c, n=6):
        return [v for v, _ in c.most_common(n)]
    best = None
    for a, b, n in product(top(c1), top(c2), top(cn)):
        if abs(a - b) == n:
            score = c1[a] + c2[b] + cn[n]
            if best is None or score > best[0]:
                best = (score, a, b, n)
    if best:
        return best[1], best[2], best[3], True
    # The "1"/"2" before TARTI is sometimes lost; pool both tares and retry.
    pool = c1 + c2
    for a, b, n in product(top(pool, 8), top(pool, 8), top(cn)):
        if a != b and abs(a - b) == n:
            score = pool[a] + pool[b] + cn[n] + (c1[a] > c1[b]) * 0.1
            if best is None or score > best[0]:
                best = (score, a, b, n)
    if best:
        return best[1], best[2], best[3], True
    pick = lambda c: c.most_common(1)[0][0] if c else None
    return pick(c1), pick(c2), pick(cn), False


MAX_ROW_H = 75


def split_rows(profile: np.ndarray, top: int, bottom: int) -> list[tuple[int, int]]:
    """Split a block of touching text rows at the emptiest scan line."""
    if bottom - top <= MAX_ROW_H:
        return [(top, bottom)]
    lo, hi = top + 20, bottom - 20
    cut = lo + int(np.argmin(profile[lo:hi]))
    return split_rows(profile, top, cut) + split_rows(profile, cut + 1, bottom)


def ocr_digits(img: Image.Image) -> str:
    return pytesseract.image_to_string(
        ImageOps.expand(img, 20, fill=255),
        config="--psm 7 -c tessedit_char_whitelist=0123456789.kg").strip()


def read_rows(gray: Image.Image) -> tuple[str, dict[str, list]]:
    """OCR each printed text row separately (much better on the faint format,
    where whole-page OCR loses rows). Also reads the value next to the TARTI /
    NET labels, and the Irsaliye value left of 1.TARTI, as digit-only crops."""
    g = np.asarray(gray).astype(np.float32)
    s = np.clip((g - 200) / 50 * 255, 0, 255).astype(np.uint8)
    dark = s < 140
    width = dark.shape[1]
    dark[:, :int(width * 0.06)] = False          # sprocket-hole margins
    dark[:, int(width * 0.90):] = False
    profile = dark.sum(1)
    rows: list[tuple[Image.Image, str]] = []
    for top, bottom in runs(profile > 15, 6):
        if bottom - top < 18:
            continue
        for a, b in split_rows(profile, top, bottom):
            if b - a < 18:
                continue
            row = Image.fromarray(s[max(a - 8, 0):b + 8]).filter(ImageFilter.MedianFilter(3))
            rows.append((row, pytesseract.image_to_string(
                ImageOps.expand(row, 20, fill=255), config="--psm 7").strip()))
    text = "\n".join(t for _, t in rows)
    extra: dict[str, list] = {"kayit": [], "irs": [], "t1": [], "t2": [], "net": []}

    net_rows = [k for k, (_, t) in enumerate(rows)
                if re.search(r"(?i)\b(n[ei]t|het)\w*\W+.*\d", t)]
    if not net_rows:
        return text, extra
    n = net_rows[-1]
    faint_format = re.search(r"(?i)navegia|f[il1][s$]\s*n[o0]", text)
    # Row order: format 1 = 2.TARTIM, 1.TARTIM, NET; faint format = 1.Tarti, 2.Tarti, Net.
    order = (("t1", n - 2), ("t2", n - 1)) if faint_format else (("t2", n - 2), ("t1", n - 1))
    targets = [("net", n)] + [(key, k) for key, k in order if k >= 0]

    anchors = {key: _label_box(rows[k][0], net=(key == "net")) for key, k in targets}
    found = [b for b in anchors.values() if b]
    if not found:
        return text, extra
    col_x0 = int(np.median([b[0] for b in found]))
    col_x1 = int(np.median([b[1] for b in found]))
    for key, k in targets:
        row = rows[k][0]
        x0, x1 = anchors[key] or (col_x0, col_x1)
        val = ocr_digits(row.crop((x1, 0, min(x1 + int(row.width * 0.2), row.width), row.height)))
        extra[key].extend(weight_candidates(val.split("k")[0]))
        if faint_format and key == "t1":       # Irsaliye is on the same row, left side
            left = ocr_digits(row.crop((max(x0 - int(row.width * 0.22), 0), 0,
                                        max(x0 - 5, 1), row.height)))
            groups = re.findall(r"\d{3,7}", left.split(".")[-1])
            if groups:
                extra["irs"].append(groups[-1])
    return text, extra


def _label_box(row: Image.Image, net: bool) -> tuple[int, int] | None:
    """x-range of the TARTI / NET label in a row image, if OCR can find it."""
    d = pytesseract.image_to_data(ImageOps.expand(row, 20, fill=255), config="--psm 7",
                                  output_type=pytesseract.Output.DICT)
    for k, word in enumerate(d["text"]):
        u = word.upper()
        x0 = d["left"][k] - 20
        hit = (re.match(r"^\W*(N[EI]T|HET)", u) if net
               else re.search(r"(?<!KAN)TA[RT](?!IH)", u) and x0 > row.width * 0.3)
        if hit:
            return x0, x0 + d["width"][k]
    return None


def read_check(page: pymupdf.Page) -> dict:
    gray = render_gray(page)
    kayit, irs, t1, t2, net = Counter(), Counter(), Counter(), Counter(), Counter()
    texts = [pytesseract.image_to_string(img, config="--psm 6") for img in check_variants(gray)]
    row_text, row_extra = read_rows(gray)
    texts.append(row_text)
    for f in [parse_check_text(t) for t in texts] + [row_extra]:
        kayit.update(f["kayit"])
        irs.update(f["irs"])
        for counter, key in ((t1, "t1"), (t2, "t2"), (net, "net")):
            for val, w in f[key]:
                counter[val] += w
    a, b, n, consistent = choose_weights(t1, t2, net)
    return {
        "kayit": kayit.most_common(1)[0][0] if kayit else "",
        "irs": irs.most_common(1)[0][0] if irs else "",
        "irs_candidates": set(irs),
        "t1": a, "t2": b, "net": n,
        "net_ok": consistent,
    }


# --------------------------------------------------------------------------
# Job processing
# --------------------------------------------------------------------------
_MODEL: DigitModel | None = None


def _init_worker():
    global _MODEL
    if TESSERACT_CMD:
        pytesseract.pytesseract.tesseract_cmd = TESSERACT_CMD
    _MODEL = DigitModel.load()


def strip_zeros(s: str) -> str:
    return s.lstrip("0") or ("0" if s else "")


def process_job(job: dict) -> dict:
    doc = pymupdf.open(job["path"])
    row = {k: job[k] for k in ("folder", "file", "ticket_page", "check_page")}
    notes = []

    row["ticket_no"] = ""
    if job["ticket_page"]:
        num, note = read_ticket(doc[job["ticket_page"] - 1], _MODEL)
        row["ticket_no"] = num
        if note:
            notes.append(note)
    elif job["expects_ticket"]:
        notes.append("No ticket for this check")

    row.update(kayit="", irs="", t1=None, t2=None, net=None, net_ok=True)
    if job["check_page"]:
        chk = read_check(doc[job["check_page"] - 1])
        # Tie-break only: if one of the Irsaliye readings equals the ticket
        # number, prefer it. A genuinely different Irsaliye No never produces
        # the ticket number, so real mismatches are still reported.
        ticket = strip_zeros(row["ticket_no"])
        for cand in chk.pop("irs_candidates"):
            if ticket and strip_zeros(cand) == ticket:
                chk["irs"] = cand
        row.update(chk)
        missing = [name for name, key in (("Kayit No", "kayit"), ("Irsaliye No", "irs"),
                                          ("Tare 1", "t1"), ("Tare 2", "t2"), ("NET", "net"))
                   if chk[key] in ("", None)]
        if len(missing) == 5:
            notes.append("Page does not look like a check")
        elif missing:
            notes.append(", ".join(missing) + " not read")
        if not chk["net_ok"] and chk["net"] is not None:
            notes.append("NET check failed")
    else:
        notes.append("No check for this ticket")

    if row["ticket_no"] and row["irs"]:
        row["match"] = strip_zeros(row["ticket_no"]) == strip_zeros(row["irs"])
    else:
        row["match"] = None
    row["note"] = "; ".join(notes)
    return row


def is_bills_only(pdf: Path) -> bool:
    return pdf.parent.name.lower() == BILLS_ONLY_FOLDER


def find_pdfs(input_dir: Path) -> list[Path]:
    return sorted(input_dir.rglob("*.pdf"), key=lambda p: (str(p.parent).lower(), p.name.lower()))


def wait_for_even_page_counts(input_dir: Path) -> list[Path]:
    while True:
        pdfs = find_pdfs(input_dir)
        odd = []
        for pdf in pdfs:
            if is_bills_only(pdf):
                continue
            with pymupdf.open(pdf) as doc:
                if len(doc) % 2:
                    odd.append((pdf, len(doc)))
        if not odd:
            return pdfs
        print("\nThe following files have an odd number of pages (ticket/check pairs are broken):")
        for pdf, n in odd:
            print(f"  - {pdf.relative_to(input_dir)}  ({n} pages)")
        input("Fix these files, then press Enter to check again... ")


def build_jobs(pdfs: list[Path], input_dir: Path) -> list[dict]:
    jobs = []
    for pdf in pdfs:
        with pymupdf.open(pdf) as doc:
            n = len(doc)
        base = dict(path=str(pdf), file=pdf.name,
                    folder=str(pdf.parent.relative_to(input_dir)) if pdf.parent != input_dir else ".")
        if is_bills_only(pdf):
            for p in range(1, n + 1):
                jobs.append(dict(base, ticket_page=None, check_page=p, expects_ticket=False))
        else:
            for p in range(1, n + 1, 2):
                jobs.append(dict(base, ticket_page=p, check_page=p + 1 if p + 1 <= n else None,
                                 expects_ticket=True))
    return jobs


# --------------------------------------------------------------------------
# Excel output
# --------------------------------------------------------------------------
HEADERS = ["Folder", "File", "Ticket Page", "Check Page", "Ticket No", "Kayit No",
           "Irsaliye No", "Tare 1", "Tare 2", "NET (kg)", "Match", "Note"]
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
YELLOW_FILL = PatternFill("solid", fgColor="FFEB9C")


RESULTS_SHEET = "Results"
SPLIT_WORKBOOK = "check-split.xlsx"      # split reads its list from this file
# Pulls the checked columns of check-split.xlsx next to the results (spills).
M1_FORMULA = ('=_xlfn.LET(_xlpm.x,INDIRECT("\'[check-split.xlsx]Results\'!$O1:$AF"&COUNTA($A:$A)),'
              'IF(_xlpm.x=0,"",_xlpm.x))')

_DA_METADATA = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
    '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" '
    'pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" '
    'clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'
    '<futureMetadata name="XLDAPR" count="1"><bk><extLst>'
    '<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
    '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
    '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>')


def _make_dynamic_array(path: Path, sheet: str, cell: str) -> None:
    """openpyxl writes array formulas the old (Ctrl+Shift+Enter) way. Mark the
    cell as a dynamic array so Excel spills it like a typed-in formula."""
    import zipfile
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wbxml = files["xl/workbook.xml"].decode("utf-8")
    rels = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
    m = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(sheet), wbxml)
    if not m:
        return
    t = re.search(r'<Relationship [^>]*Id="%s"[^>]*Target="([^"]+)"' % m.group(1), rels) or \
        re.search(r'<Relationship [^>]*Target="([^"]+)"[^>]*Id="%s"' % m.group(1), rels)
    target = t.group(1).lstrip("/")
    sheet_part = target if target.startswith("xl/") else "xl/" + target
    xml = files[sheet_part].decode("utf-8")
    xml = re.sub(r'<c r="%s"(?![^>]*\bcm=)([^>]*)>' % cell, r'<c r="%s" cm="1"\1>' % cell, xml, count=1)
    files[sheet_part] = xml.encode("utf-8")
    files["xl/metadata.xml"] = _DA_METADATA.encode("utf-8")
    if "sheetMetadata" not in rels:
        rels = rels.replace("</Relationships>",
                            '<Relationship Id="rIdDynArr" Type="http://schemas.openxmlformats.org/'
                            'officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>'
                            "</Relationships>")
        files["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
    ct = files["[Content_Types].xml"].decode("utf-8")
    if "/xl/metadata.xml" not in ct:
        ct = ct.replace("</Types>", '<Override PartName="/xl/metadata.xml" ContentType="application/'
                                    'vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>')
        files["[Content_Types].xml"] = ct.encode("utf-8")
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    tmp.replace(path)


def write_excel(rows: list[dict], path: Path) -> None:
    """Write the Results sheet. If the workbook already exists only that sheet
    is replaced; other sheets (e.g. daily, mapping) are kept."""
    wb = None
    if path.exists():
        from openpyxl import load_workbook
        while True:
            try:
                wb = load_workbook(path)
                break
            except PermissionError:
                input(f"Cannot open {path} (is it open in Excel?). Close it and press Enter... ")
    if wb is None:
        wb = Workbook()
        ws = wb.active
        ws.title = RESULTS_SHEET
    else:
        pos = wb.sheetnames.index(RESULTS_SHEET) if RESULTS_SHEET in wb.sheetnames else 0
        if RESULTS_SHEET in wb.sheetnames:
            del wb[RESULTS_SHEET]
        ws = wb.create_sheet(RESULTS_SHEET, pos)
        wb.active = pos
    ws.append(HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for r in rows:
        match = {True: "YES", False: "NO", None: ""}[r["match"]]
        ws.append([r["folder"], r["file"], r["ticket_page"], r["check_page"], r["ticket_no"],
                   r["kayit"], r["irs"], r["t1"], r["t2"], r["net"], match, r["note"]])
        fill = RED_FILL if r["match"] is False else YELLOW_FILL if "NET check failed" in r["note"] else None
        if fill:
            for cell in ws[ws.max_row]:
                cell.fill = fill
    for row in ws.iter_rows(min_row=2):
        for idx in (4, 5, 6):           # keep numbers like 0002869 as text
            row[idx].number_format = "@"
    widths = [14, 16, 11, 11, 12, 10, 12, 10, 10, 10, 8, 45]
    for col, w in zip("ABCDEFGHIJKL", widths):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:L{ws.max_row}"
    from openpyxl.worksheet.formula import ArrayFormula
    ws["M1"] = ArrayFormula("M1", M1_FORMULA)

    path.parent.mkdir(parents=True, exist_ok=True)
    while True:
        try:
            wb.save(path)
            _make_dynamic_array(path, RESULTS_SHEET, "M1")
            return
        except PermissionError:
            input(f"Cannot write {path} (is it open in Excel?). Close it and press Enter... ")


# --------------------------------------------------------------------------
# Commands
# --------------------------------------------------------------------------
def run_jobs(jobs: list[dict], workers: int, init=_init_worker, fn=process_job) -> list[dict]:
    results = [None] * len(jobs)
    with ProcessPoolExecutor(max_workers=workers, initializer=init) as pool:
        for k, res in enumerate(pool.map(fn, jobs, chunksize=1)):
            results[k] = res
            print(f"\r  {k + 1}/{len(jobs)} pages processed", end="", flush=True)
    print()
    return results


def cmd_extract(args) -> None:
    input_dir = Path(args.input_dir).resolve()
    pdfs = wait_for_even_page_counts(input_dir)
    if not pdfs:
        sys.exit(f"No PDF files found in {input_dir}")
    if not MODEL_PATH.exists():
        print(f"Warning: {MODEL_PATH.name} not found, ticket numbers are read with Tesseract "
              f"(less accurate). Run 'python weighbridge.py train' to build it.")
    jobs = build_jobs(pdfs, input_dir)
    print(f"{len(pdfs)} PDF files, {len(jobs)} rows to extract")
    rows = run_jobs(jobs, args.workers)

    yesterday = dt.date.today() - dt.timedelta(days=2)
    out = Path(args.out) / f"results-{yesterday:%Y-%m-%d}.xlsx"
    write_excel(rows, out)
    mism = sum(r["match"] is False for r in rows)
    netf = sum("NET check failed" in r["note"] for r in rows)
    print(f"Saved {out}\n  rows: {len(rows)}, ticket/irsaliye mismatches: {mism}, NET check failed: {netf}")


COMPARE_SUBDIR = "compare"      # corrected results ("... fixed.xlsx") live here


def _train_job(job: dict) -> dict:
    doc = pymupdf.open(job["path"])
    _, glyphs, _ = ticket_glyphs(doc[job["ticket_page"] - 1])
    irs = read_check(doc[job["check_page"] - 1])["irs"] if job.get("check_page") else None
    return {"glyphs": glyphs, "irs": irs}


def _digits_of(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    s = str(value).strip()
    return s if s.isdigit() else ""


def corrected_ticket_jobs(input_dir: Path) -> list[dict]:
    """Tickets whose number the user corrected by hand: every xlsx in
    <input_dir>/compare with "fixed" in its name, Results sheet, columns
    Folder, File, Ticket Page and Ticket No. The scans come from input_dir."""
    from openpyxl import load_workbook
    jobs, missing = [], set()
    for xlsx in sorted((input_dir / COMPARE_SUBDIR).glob("*.xlsx")):
        if xlsx.name.startswith("~$") or "fixed" not in xlsx.name.lower():
            continue
        wb = load_workbook(xlsx, read_only=True, data_only=True)
        if RESULTS_SHEET not in wb.sheetnames:
            print(f"  {xlsx.name}: no {RESULTS_SHEET} sheet, skipped")
            wb.close()
            continue
        rows = wb[RESULTS_SHEET].iter_rows(values_only=True)
        header = [str(h).strip() if h is not None else "" for h in next(rows, ())]
        need = ["Folder", "File", "Ticket Page", "Ticket No"]
        if any(h not in header for h in need):
            print(f"  {xlsx.name}: columns {', '.join(need)} not all found, skipped")
            wb.close()
            continue
        col = {h: header.index(h) for h in need}
        n = 0
        for row in rows:
            if len(row) <= max(col.values()):
                continue
            truth = _digits_of(row[col["Ticket No"]])
            page = row[col["Ticket Page"]]
            if not truth or not isinstance(page, (int, float)):
                continue
            pdf = input_dir / str(row[col["Folder"]]) / str(row[col["File"]])
            if not pdf.exists():
                missing.add(str(pdf))
                continue
            jobs.append(dict(path=str(pdf), ticket_page=int(page), check_page=None, truth=truth))
            n += 1
        wb.close()
        print(f"  {xlsx.name}: {n} corrected tickets")
    for m in sorted(missing):
        print(f"  Scan not found, its rows skipped: {m}")
    return jobs


def cmd_train(args) -> None:
    """Build digit templates from two sources:
    * tickets corrected by hand (input_dir/compare/*fixed*.xlsx) - exact labels;
    * other ticket/check pairs, labelled by the check's Irsaliye No. These
      labels can be wrong, so inconsistent tickets are removed afterwards."""
    input_dir = Path(args.input_dir).resolve()
    print(f"Reading corrected results from {input_dir / COMPARE_SUBDIR}")
    gt_jobs = corrected_ticket_jobs(input_dir)
    gt_keys = {(j["path"], j["ticket_page"]) for j in gt_jobs}

    pdfs = [p for p in wait_for_even_page_counts(input_dir) if not is_bills_only(p)]
    auto_jobs = [j for j in build_jobs(pdfs, input_dir)
                 if j["check_page"] and (j["path"], j["ticket_page"]) not in gt_keys]
    print(f"Collecting digits from {len(gt_jobs)} corrected tickets "
          f"and {len(auto_jobs)} other ticket/check pairs")
    samples = run_jobs(gt_jobs + auto_jobs, args.workers, init=None, fn=_train_job)

    def labelled(sample_list, label_key):
        feats, labels, groups = [], [], []
        for gi, (s, label) in enumerate(zip(sample_list, label_key)):
            glyphs = s["glyphs"]
            if not glyphs or not label or len(label.lstrip("0")) > len(glyphs):
                continue
            for g, ch in zip(glyphs, label.zfill(len(glyphs))[-len(glyphs):]):
                feats.append(glyph_feature(g))
                labels.append(int(ch))
                groups.append(gi)
        return np.array(feats).reshape(-1, DIGIT_SIZE[0] * DIGIT_SIZE[1]), np.array(labels, int), np.array(groups, int)

    gt_f, gt_l, gt_g = labelled(samples[:len(gt_jobs)], [j["truth"] for j in gt_jobs])
    au_f, au_l, au_g = labelled(samples[len(gt_jobs):], [s["irs"] for s in samples[len(gt_jobs):]])
    print(f"{len(gt_f)} digits from {len(set(gt_g.tolist()))} corrected tickets, "
          f"{len(au_f)} digits from {len(set(au_g.tolist()))} other tickets")

    # Drop whole auto-labelled tickets whose digits disagree with the rest.
    for _ in range(2):
        if not len(au_f):
            break
        keep = np.ones(len(au_f), bool)
        for gi in np.unique(au_g):
            sel = au_g == gi
            ref_f = np.vstack([gt_f, au_f[~sel]])
            ref_l = np.concatenate([gt_l, au_l[~sel]])
            pred = ref_l[(au_f[sel] @ ref_f.T).argmax(1)]
            if (pred != au_l[sel]).sum() > 1:
                keep &= ~sel
        au_f, au_l, au_g = au_f[keep], au_l[keep], au_g[keep]

    feats = np.vstack([gt_f, au_f])
    labels = np.concatenate([gt_l, au_l])
    print(f"{len(feats)} digits kept ({len(gt_f)} corrected, {len(au_f)} auto); "
          f"per digit: {dict(sorted(Counter(labels.tolist()).items()))}")
    DigitModel(feats, labels).save()
    print(f"Saved {MODEL_PATH}")


# --------------------------------------------------------------------------
# split: copy listed checks into one PDF per file name
# --------------------------------------------------------------------------
LIST_SHEET = "daily"                      # the list of received checks, in check-split.xlsx
LIST_COLUMNS = {                          # key -> header text (matched loosely, see _norm)
    "kayit": "Kayıt no",
    "date": "Tk. Date",
    "material": "Material",
    "supplier": "Company",                # header is "Company (Supplier)"
    "transport": "Transportation",
    "loading": "Loading Point",
}
OWN_TRANSPORT = "CEVAHİR"                 # Transportation value written as "Cevahir"
OWN_TRANSPORT_NAME, OTHER_TRANSPORT_NAME = "Cevahir", "Dis Nakliye"

# Supplier + Loading Point -> Firma and Yer (place) parts of the file name.
# Read from a "mapping" sheet in check-split.xlsx, or else from mapping.xlsx
# next to it. An empty Firma means: no PDF for these rows (they are skipped);
# an empty Yer is left out of the name.
MAPPING_SHEET = "mapping"
MAPPING_WORKBOOK = "mapping.xlsx"
MAPPING_HEADERS = ["Supplier", "Loading Point", "Firma", "Yer", "Note"]
DEFAULT_MAPPING = [
    ("AL MUHİB", "AJDABIA", "Al Muhib", "Ajdabia", ""),
    ("CEVAHİR", "AJDABIA", "Al Muhib", "Ajdabia Konkasor", "separate unit rate"),
    ("AL MUHİB", "CEVAHİR NAVEGİA", "Al Muhib_1", "", ""),
    ("ALDOLIA COMPANY", "AJDABIA", "Aldolia Company", "Ajdabia", ""),
    ("ALRAAYID", "SULTAN BORROWPIT", "Alraayid", "Sultan", ""),
    ("ALRAAYID", "ASAD LIBYA", "Alraayid - Libya Esed Sirketi", "Alabyar", ""),
    ("ALRAAYID", "SALABAT ALJIBAL BORROWPIT", "Alraayid - Salabat Aljibal", "Alabyar", ""),
    ("ALRAAYID", "ZILITNI OCAGI", "Alraayid - Zilitni Ocagi", "Alabyar", ""),
    ("EL BANAN", "ALABYAR BORROWPIT", "El Banan", "Alabyar", ""),
    ("CEVAHİR", "GANFUDA", "", "", "Cement / Rebar / Admixture: no PDF"),
    ("CEVAHİR", "BRP CIMENTO SILOLARI", "", "", "Cement: no PDF"),
    ("HADAVAT ESSIGA", "HADAVAT ESSIGA", "", "", "Cement: no PDF"),
    ("EL HABIR", "EL HABIR", "", "", "Admixture: no PDF"),
]
BILLS_SUBDIR = "bills"
KAYIT_META_PREFIX = "weighbridge-kayit:"
BASE_META_PREFIX = "weighbridge-name:"
BAD_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*]')


def norm_kayit(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def _norm(value) -> str:
    """Loose text key: no accents/dotted İ, case-insensitive, single spaces."""
    import unicodedata
    s = unicodedata.normalize("NFKD", str(value or "").replace("ı", "i"))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return " ".join(s.casefold().split())


def _find_columns(header: tuple, wanted: dict[str, str]) -> tuple[dict[str, int], list[str]]:
    """Column index for each wanted header; a cell matches when it starts with the header text."""
    cells = [_norm(h) for h in header]
    cols, missing = {}, []
    for key, title in wanted.items():
        t = _norm(title)
        idx = next((i for i, c in enumerate(cells) if c == t), None)
        if idx is None:
            idx = next((i for i, c in enumerate(cells) if c.startswith(t)), None)
        if idx is None:
            missing.append(title)
        else:
            cols[key] = idx
    return cols, missing


def write_default_mapping(path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.worksheet.table import Table, TableStyleInfo
    wb = Workbook()
    ws = wb.active
    ws.title = MAPPING_SHEET
    ws.append(MAPPING_HEADERS)
    for row in DEFAULT_MAPPING:
        ws.append(list(row))
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for col, width in zip("ABCDE", (22, 30, 34, 22, 40)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    table = Table(displayName="mapping", ref=f"A1:E{ws.max_row}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    wb.save(path)


def read_mapping(results_path: Path) -> tuple[dict[tuple[str, str], tuple[str, str]], str, list[str]]:
    """(Supplier, Loading Point) -> (Firma, Yer), where it was read from, problems.
    The "mapping" sheet of the results workbook wins over mapping.xlsx; when
    neither exists mapping.xlsx is created with the known pairs."""
    from openpyxl import load_workbook
    src = None
    for path in (results_path, results_path.parent / MAPPING_WORKBOOK):
        if not path.exists():
            continue
        wb = load_workbook(path, read_only=True, data_only=True)
        if MAPPING_SHEET in wb.sheetnames:
            src = (path, wb)
            break
        wb.close()
    if src is None:
        new = results_path.parent / MAPPING_WORKBOOK
        if new.exists():
            return {}, str(new), [f'{new.name}: "{MAPPING_SHEET}" sheet not found']
        write_default_mapping(new)
        print(f"Created {new} with the known Supplier / Loading Point pairs")
        src = (new, load_workbook(new, read_only=True, data_only=True))

    path, wb = src
    where = f'{path.name} / "{MAPPING_SHEET}"'
    rows = wb[MAPPING_SHEET].iter_rows(values_only=True)
    cols, missing = _find_columns(next(rows, ()), {"supplier": "Supplier", "loading": "Loading Point",
                                                   "firma": "Firma", "yer": "Yer"})
    if missing:
        wb.close()
        return {}, where, [f"{where}: column(s) {', '.join(missing)} not found"]
    mapping: dict[tuple[str, str], tuple[str, str]] = {}
    problems = []
    for n, row in enumerate(rows, 2):
        get = lambda k: row[cols[k]] if cols[k] < len(row) else None
        sup, load = _norm(get("supplier")), _norm(get("loading"))
        value = (str(get("firma") or "").strip(), str(get("yer") or "").strip())
        if not sup and not load:
            continue
        key = (sup, load)
        if key in mapping and mapping[key] != value:
            problems.append(f"{where} row {n}: {get('supplier')} / {get('loading')} is listed twice "
                            f"with different Firma / Yer ({' - '.join(mapping[key])} and {' - '.join(value)})")
        mapping[key] = value
    wb.close()
    return mapping, where, problems


def read_list(path: Path) -> tuple[list[tuple[int, str, str]], list[str], list[tuple[int, str, str]]]:
    """Rows of the daily sheet with the file name built from the mapping.
    Returns ([(excel_row, kayit, file_name)], problems, [(excel_row, kayit, what)] skipped)."""
    from openpyxl import load_workbook
    from openpyxl.utils.datetime import from_excel
    mapping, map_where, problems = read_mapping(path)
    if problems and not mapping:            # mapping unreadable: report only that
        return [], problems, []
    wb = load_workbook(path, read_only=True, data_only=True)
    if LIST_SHEET not in wb.sheetnames:
        wb.close()
        return [], problems + [f'{path.name}: "{LIST_SHEET}" sheet not found'], []
    rows = wb[LIST_SHEET].iter_rows(values_only=True)
    cols, missing = _find_columns(next(rows, ()), LIST_COLUMNS)
    if missing:
        wb.close()
        return [], problems + [f'{path.name} / "{LIST_SHEET}": column(s) {", ".join(missing)} not found'], []

    items, skipped = [], []
    unmapped: dict[tuple[str, str], list[int]] = {}
    for n, row in enumerate(rows, 2):
        v = {k: (row[i] if i < len(row) else None) for k, i in cols.items()}
        kayit = norm_kayit(v["kayit"])
        if not kayit and not v["supplier"] and not v["material"]:
            continue
        label = f'{LIST_SHEET} row {n}'
        if not kayit:
            problems.append(f"{label}: Kayıt no is empty")
            continue
        key = (_norm(v["supplier"]), _norm(v["loading"]))
        if key not in mapping:
            unmapped.setdefault((str(v["supplier"] or "").strip(), str(v["loading"] or "").strip()), []).append(n)
            continue
        firma, yer = mapping[key]
        if not firma:
            skipped.append((n, kayit, f"{v['supplier']} / {v['loading']} / {v['material']}"))
            continue
        date = v["date"]
        if isinstance(date, (int, float)) and not isinstance(date, bool):
            date = from_excel(date)
        if not isinstance(date, (dt.date, dt.datetime)):
            problems.append(f"{label}: Kayit {kayit}: Tk. Date is not a date ({date!r})")
            continue
        material = str(v["material"] or "").strip()
        transport = str(v["transport"] or "").strip()
        if not material or not transport:
            problems.append(f"{label}: Kayit {kayit}: Material or Transportation is empty")
            continue
        carrier = OWN_TRANSPORT_NAME if _norm(transport) == _norm(OWN_TRANSPORT) else OTHER_TRANSPORT_NAME
        parts = [firma, carrier, yer, material, f"{date:%Y%m%d}"]
        items.append((n, kayit, " - ".join(p for p in parts if p)))
    wb.close()

    for (sup, load), ns in sorted(unmapped.items()):
        problems.append(f'Supplier "{sup}" / Loading Point "{load}" is not in {map_where} '
                        f"({len(ns)} row(s), first: {LIST_SHEET} row {ns[0]}). "
                        f"Add it there; leave Firma empty if these rows need no PDF.")
    if not items and not problems and not skipped:
        problems.append(f'{path.name}: "{LIST_SHEET}" sheet is empty')
    return items, problems, skipped


def read_results_index(path: Path) -> tuple[dict[str, list[dict]], list[str]]:
    """Index result rows by Kayit No; columns are found by header name."""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    if RESULTS_SHEET not in wb.sheetnames:
        wb.close()
        return {}, [f'{path.name}: "{RESULTS_SHEET}" sheet not found']
    rows = wb[RESULTS_SHEET].iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else "" for h in next(rows, ())]
    need = ["Folder", "File", "Check Page", "Kayit No"]
    # A header cell left empty (e.g. filled by a formula) falls back to the
    # column where this script writes it.
    col = {h: header.index(h) if h in header else HEADERS.index(h) for h in need}
    taken = [h for h in need if h not in header and col[h] < len(header) and header[col[h]]]
    if taken:
        wb.close()
        return {}, [f"{path.name}: column(s) {', '.join(taken)} not found"]
    index: dict[str, list[dict]] = {}
    empty = 0
    for row in rows:
        kayit = norm_kayit(row[col["Kayit No"]]) if len(row) > col["Kayit No"] else ""
        if not kayit:
            empty += 1
            if empty > 1000:            # far past the data
                break
            continue
        empty = 0
        index.setdefault(kayit, []).append({
            "folder": row[col["Folder"]], "file": row[col["File"]], "page": row[col["Check Page"]]})
    wb.close()
    return index, []


def bills_base_name(pdf: Path) -> str:
    """The name built by split, stored in the PDF metadata when the
    file was saved. Files without it are taken under their full name, so a
    trailing number such as a date is never mistaken for the page count."""
    try:
        with pymupdf.open(pdf) as d:
            subject = (d.metadata or {}).get("subject") or ""
    except Exception:
        subject = ""
    if subject.startswith(BASE_META_PREFIX) and subject[len(BASE_META_PREFIX):]:
        return subject[len(BASE_META_PREFIX):]
    return pdf.stem


def existing_bills(bills_dir: Path) -> tuple[dict[str, Path], list[str]]:
    found: dict[str, list[Path]] = {}
    for p in sorted(bills_dir.glob("*.pdf")):
        found.setdefault(bills_base_name(p), []).append(p)
    problems = [f"Several files for \"{base}\" in {bills_dir}: " + ", ".join(p.name for p in ps)
                for base, ps in found.items() if len(ps) > 1]
    return {b: ps[0] for b, ps in found.items()}, problems


def check_split_inputs(results_path: Path, input_dir: Path, bills_dir: Path):
    """Validate everything before touching any PDF. Returns (plan, problems, skipped).
    The list comes from the daily sheet and is matched against the Results
    sheet of the same workbook only."""
    items, problems, skipped = read_list(results_path)
    index, res_problems = read_results_index(results_path)
    problems += res_problems
    _, bill_problems = existing_bills(bills_dir)
    problems += bill_problems
    plan = []
    if res_problems:
        return plan, problems, skipped
    for n, kayit, name in items:
        hits = index.get(kayit, [])
        if not hits:
            problems.append(f"{LIST_SHEET} row {n}: Kayit {kayit} not found in the Results sheet")
        elif len(hits) > 1:
            where = ", ".join(f"{h['file']} p.{h['page']}" for h in hits)
            problems.append(f"{LIST_SHEET} row {n}: Kayit {kayit} found more than once in the Results sheet ({where})")
        else:
            h = hits[0]
            src = input_dir / str(h["folder"]) / str(h["file"])
            try:
                page = int(h["page"])
            except (TypeError, ValueError):
                problems.append(f"{LIST_SHEET} row {n}: Kayit {kayit} has no check page in results")
                continue
            if not src.exists():
                problems.append(f"{LIST_SHEET} row {n}: Kayit {kayit}: source file {src} not found")
                continue
            plan.append({"kayit": kayit, "name": BAD_FILENAME_CHARS.sub("_", name), "src": src, "page": page})
    return plan, problems, skipped


def read_kayit_meta(doc: pymupdf.Document) -> list[str]:
    kw = (doc.metadata or {}).get("keywords") or ""
    if kw.startswith(KAYIT_META_PREFIX):
        return [k for k in kw[len(KAYIT_META_PREFIX):].split(",") if k]
    return []


def save_pdf(doc: pymupdf.Document, path: Path) -> None:
    tmp = path.with_suffix(".tmp")
    doc.save(tmp, garbage=3, deflate=True)
    doc.close()
    while True:
        try:
            tmp.replace(path)
            return
        except PermissionError:
            input(f"Cannot write {path} (is it open?). Close it and press Enter... ")


def cmd_split(args) -> None:
    out_dir = Path(args.out).resolve()
    input_dir = Path(args.input_dir).resolve()
    bills_dir = out_dir / BILLS_SUBDIR
    bills_dir.mkdir(parents=True, exist_ok=True)

    while True:
        results_path = Path(args.results).resolve() if args.results else out_dir / SPLIT_WORKBOOK
        problems = []
        if not results_path.exists():
            problems.append(f"{results_path} not found")
        if not problems:
            print(f"Results: {results_path}")
            plan, problems, skipped = check_split_inputs(results_path, input_dir, bills_dir)
        if not problems:
            break
        print(f"\n{len(problems)} problem(s) must be fixed before any PDF is changed:")
        for p in problems:
            print("  " + p)
        input("Fix them, save the files and press Enter to check again... ")

    existing, _ = existing_bills(bills_dir)
    by_name: dict[str, list[dict]] = {}
    for item in plan:                       # keeps list order within each file
        by_name.setdefault(item["name"], []).append(item)

    sources: dict[Path, pymupdf.Document] = {}
    report = []
    for name, items in by_name.items():
        print(name)
        path = existing.get(name)
        doc = pymupdf.open(path) if path else pymupdf.open()
        done = read_kayit_meta(doc)
        added = skipped = 0
        for it in items:
            if it["kayit"] in done:
                print(f"  Kayit {it['kayit']}: already in \"{name}\", skipped")
                skipped += 1
                continue
            src = sources.get(it["src"]) or sources.setdefault(it["src"], pymupdf.open(it["src"]))
            doc.insert_pdf(src, from_page=it["page"] - 1, to_page=it["page"] - 1)
            done.append(it["kayit"])
            added += 1
        if added:
            meta = dict(doc.metadata or {})
            meta["keywords"] = KAYIT_META_PREFIX + ",".join(done)
            meta["subject"] = BASE_META_PREFIX + name
            doc.set_metadata(meta)
            target = path or bills_dir / f"{name}.pdf"
            save_pdf(doc, target)
        else:
            doc.close()
        report.append((name, added, skipped))
    for d in sources.values():
        d.close()

    # Final pass: put the page count at the end of every file name.
    for base, path in existing_bills(bills_dir)[0].items():
        with pymupdf.open(path) as d:
            count = d.page_count
        target = bills_dir / f"{base} - {count}.pdf"
        if target != path:
            while True:
                try:
                    path.rename(target)
                    break
                except PermissionError:
                    input(f"Cannot rename {path.name} (is it open?). Close it and press Enter... ")

    print(f"\nSaved to {bills_dir}")
    for name, added, skipped in report:
        extra = f", {skipped} skipped (already in file)" if skipped else ""
        print(f"  {name}: {added} added{extra}")
    print(f"Total: {sum(r[1] for r in report)} added, {sum(r[2] for r in report)} skipped")
    if skipped:
        print(f"\n{len(skipped)} row(s) have an empty Firma in the mapping (no PDF):")
        for n, kayit, what in skipped:
            print(f"  {LIST_SHEET} row {n}: Kayit {kayit} ({what})")


def _parse_split(argv: list[str], prog: str) -> argparse.Namespace:
    ap = argparse.ArgumentParser(prog=prog,
                                 description="Copy the checks listed in the daily sheet of a results workbook into "
                                             "one PDF per name (Firma - transport - Yer - material - date; Firma and Yer from the mapping sheet).")
    ap.add_argument("--results", help=f"workbook with Results and daily sheets (default: {SPLIT_WORKBOOK} in --out)")
    ap.add_argument("--input-dir", default=str(DEFAULT_INPUT_DIR), help="folder with the scanned PDFs")
    ap.add_argument("--out", default=str(DEFAULT_OUTPUT_DIR), help="output folder (PDFs go to its bills subfolder)")
    return ap.parse_args(argv)


def _parse_extract(argv: list[str], prog: str | None = None) -> argparse.Namespace:
    ap = argparse.ArgumentParser(prog=prog, description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input_dir", nargs="?", default=str(DEFAULT_INPUT_DIR))
    ap.add_argument("--out", default=str(DEFAULT_OUTPUT_DIR), help="output folder")
    ap.add_argument("--workers", type=int, default=max(1, (__import__("os").cpu_count() or 2) - 1))
    return ap.parse_args(argv)


def read_main(argv: list[str] | None = None) -> None:
    """Entry point for `uv run read`: extract ticket/check data from the scanned PDFs."""
    require_tesseract()
    cmd_extract(_parse_extract(sys.argv[1:] if argv is None else argv, prog="read"))


def train_main(argv: list[str] | None = None) -> None:
    """Entry point for `uv run train`: build the digit recognition model."""
    require_tesseract()
    cmd_train(_parse_extract(sys.argv[1:] if argv is None else argv, prog="train"))


def split_main(argv: list[str] | None = None) -> None:
    """Entry point for `uv run split`: copy the received checks into per-name PDFs."""
    cmd_split(_parse_split(sys.argv[1:] if argv is None else argv, prog="split"))


def main(argv: list[str] | None = None) -> None:
    argv = sys.argv[1:] if argv is None else argv
    commands = {"read": read_main, "train": train_main, "split": split_main}
    if argv and argv[0] in commands:
        commands[argv[0]](argv[1:])
    else:
        read_main(argv)


if __name__ == "__main__":
    main()
