
from pathlib import Path
import re
import difflib
import pdfplumber
import shutil
import sqlite3
import json
import hashlib
import os
import io
from datetime import datetime
from collections import Counter
from decimal import Decimal, InvalidOperation
import pymupdf
from PIL import Image

try:
    import pytesseract
except ImportError:
    pytesseract = None
if pytesseract is not None:
    pytesseract.pytesseract.tesseract_cmd =  (
     r"C:\Program Files\Tesseract-OCR\tesseract.exe"
)
# PDF processing improvements
ENABLE_AMOUNT_CROPS = True
SNAP_ZERO_CENTS = False
OCR_VARIANTS = ((2.0, 4), (2.0, 6), (3.0, 4), (3.0, 6))

CACHE_VERSION = 1               # raise this number whenever the READING logic changes
_CACHE_DB = None                # set by configure_cache() from app.py

REQUIRED_MASTER_FOLDERS = (
    "Invoices",
    "Receipts",
    "Corrupted Files",
    "Unidentified - Review",
)
SUPPORTED_EXTENSIONS = {
    ".pdf", ".txt", ".csv", ".docx", ".doc", ".xlsx", ".xlsm", ".xls",
    ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp",
}


def is_supported_file(path):
    """Supported document type, ignoring Office temp files (~$name.docx)."""
    p = Path(path)
    return p.suffix.lower() in SUPPORTED_EXTENSIONS and not p.name.startswith("~$")


def clean_number(value):
    """Normalize an extracted identifier without removing meaningful hyphens/slashes."""
    if value is None:
        return None
    value = str(value).strip()
    value = re.sub(r"^[\s:;#.,\-]+|[\s:;#.,]+$", "", value)
    value = re.sub(r"\s+", "", value)
    return value or None
def normalize_identifier(value):
    """Compatibility helper used by app.py."""
    return clean_number(value)
def record_amount(record):
    """Return the available amount from a document record."""
    if not isinstance(record, dict):
        return None

    for field in ("total_amount", "bill_amount", "amount"):
        value = record.get(field)
        if value is not None and str(value).strip() != "":
            return value
def plan_duplicate_deletions(records):
    """
    Document numbers, parcel identifiers and amounts must never
    determine which PDF files are deleted.

    Actual duplicate PDF deletion is handled separately in app.py
    using exact file-content comparison.
    """
    return [], []
    from decimal import Decimal, InvalidOperation

    def clean(value):
        if value is None:
            return ""
        return str(value).strip().casefold()

    def amount_value(record):
        value = record.get("total_amount")
        if value in (None, ""):
            value = record.get("bill_amount")

        if value in (None, ""):
            return None

        try:
            return Decimal(
                str(value).replace(",", "").replace("KES", "").strip()
            ).quantize(Decimal("0.01"))
        except (InvalidOperation, ValueError):
            return None

    delete_indexes = set()
    conflict_indexes = set()

    # Group invoice and receipt records by document number.
    number_groups = {}

    for index, record in enumerate(records):
        classification = clean(record.get("classification"))

        if classification == "invoice":
            number = clean(record.get("invoice_number"))
            kind = "invoice"
        elif classification == "receipt":
            number = clean(record.get("receipt_number"))
            kind = "receipt"
        else:
            continue

        if number:
            number_groups.setdefault((kind, number), []).append(index)

    for indexes in number_groups.values():
        if len(indexes) < 2:
            continue

        amounts = [amount_value(records[i]) for i in indexes]

        # Do not delete if any amount is missing or invalid.
        if any(amount is None for amount in amounts):
            continue

        # Different amounts for the same number must be reviewed.
        if len(set(amounts)) > 1:
            conflict_indexes.update(indexes)
            continue

        # Amounts match: retain the first record.
        delete_indexes.update(indexes[1:])

    # Group block bills by Block + Plot + Amount.
    block_groups = {}

    for index, record in enumerate(records):
        classification = clean(record.get("classification"))

        if classification not in {"block + plot", "block only"}:
            continue

        block = clean(record.get("block_number"))
        plot = clean(record.get("plot_number"))
        amount = amount_value(record)

        # Only delete when all three values are available.
        if not block or not plot or amount is None:
            continue

        key = (block, plot, amount)
        block_groups.setdefault(key, []).append(index)

    for indexes in block_groups.values():
        if len(indexes) > 1:
            delete_indexes.update(indexes[1:])

    # Never delete a record flagged as an amount conflict.
    delete_indexes.difference_update(conflict_indexes)

    return sorted(delete_indexes), sorted(conflict_indexes)

def detect_block_plot_from_filename(file_path):
    """Extract Block and Plot from filenames such as 136_2844.pdf or 136/2844.pdf."""
    if not file_path:
        return None, None
 
    stem = Path(file_path).stem.strip()
 
    match = re.fullmatch(r"(\d+(?:\.\d+)?)\s*[_-]\s*(\d+)", stem)
    if match:
        return clean_number(match.group(1)), clean_number(match.group(2))
 
    match = re.fullmatch(r"(\d+(?:\.\d+)?)\s*/\s*(\d+)", stem)
    if match:
        return clean_number(match.group(1)), clean_number(match.group(2))
 
    return None, None
def detect_standalone_parcel_number(text):
    """Detect an explicitly labelled standalone Parcel Number."""
    if not text:
        return None

    match = re.search(
        r"(?im)^\s*Parcel\s+Number\s*[:#-]?\s*(\d{1,12})\s*$",
        text
    )

    return clean_number(match.group(1)) if match else None
 
 

 
def folder_rank(name):
    """Block folders first, then 'x only', Invoices, Receipts, Unidentified, Corrupted."""
    low = str(name).casefold()
    if re.fullmatch(r"\d+(?:\.\d+)?", low):
        return 0
    if low.endswith(" only"):
        return 1
    return {
        "invoices": 2, "receipts": 3,
        "unidentified - review": 4, "corrupted files": 5,
    }.get(low, 2)

def _ocr_page(page):
    """Run OCR only when needed for scanned PDF pages."""
    if pytesseract is None:
        return ""

    try:
        # Lower resolution is faster while still suitable for many documents.
        matrix = pymupdf.Matrix(1.5, 1.5)
        pixmap = page.get_pixmap(matrix=matrix, alpha=False)

        image = Image.open(io.BytesIO(pixmap.tobytes("png")))

        return (pytesseract.image_to_string(image) or "").strip()

    except Exception as error:
        print(f"OCR error on page: {error}")
        return ""




# ============================================================
# 3. PDF HEALTH  (damaged PDFs go to Corrupted Files, never Unidentified)
# ============================================================
 
def check_pdf_health(pdf_path):
    """
    Return (True, "") for a readable PDF, else (False, reason).
    Catches: empty file, all-zero bytes, missing %PDF header, password protected,
    cannot open, zero pages, pages that cannot be rendered, repaired files with no content.
    """
    path = Path(pdf_path)
    try:
        size = path.stat().st_size
        if size == 0:
            return False, "Empty file (0 bytes)"
        with open(path, "rb") as fh:
            head = fh.read(1024)
            fh.seek(max(0, size - 4096))
            tail = fh.read()
    except OSError as error:
        return False, f"Cannot read file: {error}"
 
    if not head.strip(b"\x00"):
        return False, "File is blank (only zero bytes)"
    if b"%PDF-" not in head:
        return False, "Missing %PDF header - not a valid PDF"
 
    try:
        with pymupdf.open(str(path)) as pdf:
            if pdf.needs_pass:
                return False, "PDF is password-protected"
            if len(pdf) == 0:
                return False, "PDF contains no pages"
 
            repaired = bool(getattr(pdf, "is_repaired", False))
            has_content = False
            for page in pdf:
                try:
                    page.get_pixmap(matrix=pymupdf.Matrix(0.3, 0.3), alpha=False)
                except Exception as error:
                    return False, f"Page {page.number + 1} cannot be rendered: {error}"
                if (
                    (page.get_text("text") or "").strip()
                    or page.get_images()
                    or page.get_drawings()
                ):
                    has_content = True
 
            if repaired and (b"%%EOF" not in tail or not has_content):
                return False, "PDF structure damaged (repaired on open, no usable content)"
    except Exception as error:
        return False, f"Cannot open PDF: {error}"
 
    return True, ""


# ============================================================
# 2. TEXT READING  (layout-aware + multi-pass OCR for image PDFs)
# ============================================================

# ============================================================
# 4. PDF READING
# ============================================================
 
# ---- read cache: re-processing 11,000 PDFs must not repeat OCR ----------
 
def configure_cache(db_path):
    """Called once from app.py. Pass None to disable the cache."""
    global _CACHE_DB
    _CACHE_DB = Path(db_path) if db_path else None
 
 
def _cache_connect():
    if _CACHE_DB is None:
        return None
    _CACHE_DB.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(_CACHE_DB), timeout=30)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute(
        "CREATE TABLE IF NOT EXISTS read_cache ("
        "path TEXT PRIMARY KEY, size INTEGER, mtime_ns INTEGER, "
        "version INTEGER, payload TEXT)"
    )
    return conn
 
 
def _cache_get(pdf_path):
    try:
        conn = _cache_connect()
        if conn is None:
            return None
        stat = Path(pdf_path).stat()
        with conn:
            row = conn.execute(
                "SELECT payload FROM read_cache "
                "WHERE path=? AND size=? AND mtime_ns=? AND version=?",
                (str(Path(pdf_path).resolve()), stat.st_size, stat.st_mtime_ns, CACHE_VERSION),
            ).fetchone()
        conn.close()
        return json.loads(row[0]) if row else None
    except Exception:
        return None
 
 
def _cache_put(pdf_path, payload):
    try:
        conn = _cache_connect()
        if conn is None:
            return
        stat = Path(pdf_path).stat()
        with conn:
            conn.execute(
                "INSERT OR REPLACE INTO read_cache VALUES (?,?,?,?,?)",
                (str(Path(pdf_path).resolve()), stat.st_size, stat.st_mtime_ns,
                 CACHE_VERSION, json.dumps(payload)),
            )
        conn.close()
    except Exception:
        pass
 
 
# ---- layout-aware text ---------------------------------------------------
 
def _page_layout_text(page, y_tol=4.0, gap=14.0):
    """
    Rebuild visual lines from word positions so 'Receipt No.   UGS6Y0OLHG   Date  28-Jul-26'
    is ONE line whether the value is right of its label or in a right-hand column.
    """
    try:
        words = page.get_text("words")
    except Exception:
        return ""
    if not words:
        return ""
 
    words.sort(key=lambda w: ((w[1] + w[3]) / 2, w[0]))
    rows = []
    for w in words:
        yc = (w[1] + w[3]) / 2
        if rows and abs(yc - rows[-1]["y"]) <= y_tol:
            rows[-1]["words"].append(w)
        else:
            rows.append({"y": yc, "words": [w]})
 
    lines = []
    for row in rows:
        ws = sorted(row["words"], key=lambda w: w[0])
        parts = [ws[0][4]]
        for prev, cur in zip(ws, ws[1:]):
            parts.append(("   " if cur[0] - prev[2] > gap else " ") + cur[4])
        lines.append("".join(parts))
    return "\n".join(lines)
 
 
def _page_to_gray(page, zoom):
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
    return Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")
 
 
def _ocr_variants(page):
    """Several independent OCR reads of one page (zoom / layout mode) for voting."""
    if pytesseract is None:
        return []
    reads = []
    for zoom, psm in OCR_VARIANTS:
        try:
            image = _page_to_gray(page, zoom)
            text = (pytesseract.image_to_string(image, config=f"--psm {psm}") or "").strip()
            if text:
                reads.append(text)
        except Exception as error:
            print(f"OCR variant error (zoom {zoom}, psm {psm}): {error}")
    return reads
 
 
_MONEY2 = r"(?:\d{1,3}(?:,\d{3})+|\d+)\.\d{1,2}"            # needs decimals
_MONEY = r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?"
_MONEY_TOKEN_RE = re.compile(
    rf"(?<![\w./-])(?:(?:KES|KSHS?)\.?\s*)?({_MONEY})(?![\w/-])", re.IGNORECASE
)
_MONEY_LIKE_WORD = re.compile(r"^\d[\d,]*[.,]\d{1,2}$")
_TOTAL_WORDS = {"total", "grand", "received", "amount", "paid", "payable", "due"}
 
 
def _crop_amount_reads(image):
    """
    Re-read every line that holds amounts with a digits-only whitelist at several
    scales/thresholds. Returns {"labelled": [tokens], "rows": [[tokens], ...]}.
    """
    out = {"labelled": [], "rows": []}
    if pytesseract is None:
        return out
    try:
        data = pytesseract.image_to_data(
            image, config="--psm 6", output_type=pytesseract.Output.DICT
        )
    except Exception as error:
        print(f"OCR crop error: {error}")
        return out
 
    lines = {}
    for i, txt in enumerate(data["text"]):
        txt = (txt or "").strip()
        if txt:
            key = (data["block_num"][i], data["par_num"][i], data["line_num"][i])
            lines.setdefault(key, []).append(i)
 
    ordered = sorted(lines.values(), key=lambda idx: min(data["top"][i] for i in idx))
    for idxs in ordered:
        money = [i for i in idxs if _MONEY_LIKE_WORD.match(data["text"][i].strip())]
        if not money:
            continue
        x0 = max(0, min(data["left"][i] for i in money) - 10)
        x1 = min(image.width, max(data["left"][i] + data["width"][i] for i in money) + 10)
        y0 = max(0, min(data["top"][i] for i in idxs) - 8)
        y1 = min(image.height, max(data["top"][i] + data["height"][i] for i in idxs) + 8)
        crop = image.crop((x0, y0, x1, y1))
 
        tokens = []
        for scale in (2, 3):
            big = crop.resize((crop.width * scale, crop.height * scale), Image.LANCZOS)
            for thr in (None, 150, 110):
                img = big if thr is None else big.point(lambda p, t=thr: 255 if p > t else 0)
                try:
                    txt = pytesseract.image_to_string(
                        img, config="--psm 7 -c tessedit_char_whitelist=0123456789.,"
                    )
                except Exception:
                    continue
                tokens += [m.group(1) for m in _MONEY_TOKEN_RE.finditer(txt)]
 
        line_words = {re.sub(r"\W", "", data["text"][i]).lower() for i in idxs}
        if len(money) >= 2:
            out["rows"].append(tokens)
        elif line_words & _TOTAL_WORDS:
            out["labelled"] += tokens
    return out
 
 
def read_pdf_document(pdf_path):
    """
    Everything the pipeline needs from one PDF:
      text         best single text (headings, parcel detection)
      variants     list of full-document texts (1 for text PDFs, several OCR reads for image PDFs)
      crop_amounts None for text PDFs, extra digit-only amount reads for image PDFs
    Results are cached by (path, size, modified time).
    """
    cached = _cache_get(pdf_path)
    if cached:
        return cached
 
    pages, crops, image_based = [], {"labelled": [], "rows": []}, False
 
    with pymupdf.open(str(pdf_path)) as pdf:
        for page in pdf:
            try:
                layout = _page_layout_text(page)
                if len(layout) >= 80:
                    pages.append([layout])
                    continue
 
                image_based = True
                reads = _ocr_variants(page) or ([layout] if layout else [""])
                pages.append(reads)
 
                if ENABLE_AMOUNT_CROPS and pytesseract is not None:
                    found = _crop_amount_reads(_page_to_gray(page, 3.0))
                    crops["labelled"] += found["labelled"]
                    crops["rows"] += found["rows"]
            except Exception as error:
                print(f"Could not read page {page.number + 1} of {Path(pdf_path).name}: {error}")
                pages.append([""])
 
    count = max((len(p) for p in pages), default=1)
    variants = []
    for k in range(count):
        parts = []
        for number, reads in enumerate(pages, start=1):
            text = reads[k] if k < len(reads) else reads[0]
            if text.strip():
                parts.append(f"--- Page {number} ---\n{text}")
        if parts:
            variants.append("\n\n".join(parts))
 
    best = max(variants, key=len) if variants else ""
    result = {
        "text": best,
        "variants": variants or [best],
        "crop_amounts": crops if image_based else None,
        "image_based": image_based,
    }
    _cache_put(pdf_path, result)
    return result
 
 
def extract_pdf_text(pdf_path):
    """Selectable text first, OCR for image pages."""
    try:
        return read_pdf_document(pdf_path)["text"]
    except Exception as error:
        print(f"Could not read {Path(pdf_path).name}: {error}")
        return ""
 
 
def process_pdfs(pdf_files, progress_callback=None):
    """
    Step 5: health check first (corrupted -> own list), then read.
    progress_callback(index, total, file_name) is optional (used for the progress bar).
    """
    processed_pdfs, corrupted_files = [], []
    total_files = len(pdf_files)
 
    for index, pdf_file in enumerate(pdf_files, start=1):
        pdf_path = Path(pdf_file)
 
        if progress_callback:
            progress_callback(index, total_files, pdf_path.name)
 
        ok, reason = check_pdf_health(pdf_path)
        if not ok:
            corrupted_files.append({
                "file_path": str(pdf_path),
                "file_name": pdf_path.name,
                "error": reason,
            })
            continue
 
        try:
            doc = read_pdf_document(pdf_path)
            processed_pdfs.append({
                "file_path": str(pdf_path),
                "file_name": pdf_path.name,
                "text": doc["text"],
                "variants": doc["variants"],
                "crop_amounts": doc["crop_amounts"],
            })
        except Exception as error:
            corrupted_files.append({
                "file_path": str(pdf_path),
                "file_name": pdf_path.name,
                "error": str(error),
            })
 
    return processed_pdfs, corrupted_files


# ============================================================
# 5. BLOCK / PLOT DETECTION
# ============================================================
 
def detect_parcel_identifiers(text):
    """
    Detect Block/Plot identifiers while avoiding numbers that belong to amounts,
    totals or dates. Labelled identifiers win over unlabelled slash numbers.
    """
    if not text:
        return []
 
    text = str(text).replace("\x00", "")
 
    labelled_patterns = [
        r"\bBLOCK\s+NUMBER\s*:\s*BLOCK\s*"
        r"(\d+(?:\.\d+)?)\s*/\s*"
        r"(\d+(?:\s*/\s*\d+)*)",
 
        r"\bBLOCK\s*"
        r"(\d+(?:\.\d+)?)\s*/\s*"
        r"(\d+(?:\s*/\s*\d+)*)",
 
        r"\bPARCEL\s*(?:NUMBER|NO\.?|#)\s*[:\-]?\s*"
        r"(\d+(?:\.\d+)?)\s*/\s*"
        r"(\d+(?:\s*/\s*\d+)*)",
 
        r"\bPARCEL\s*[:\-]\s*"
        r"(\d+(?:\.\d+)?)\s*/\s*"
        r"(\d+(?:\s*/\s*\d+)*)",
    ]
 
    standalone_pattern = (
        r"(?<![\w./-])"
        r"(\d+(?:\.\d+)?)\s*/\s*"
        r"(\d+(?:\s*/\s*\d+)*)"
        r"(?![\w.-])"
    )
 
    amount_or_date_context = re.compile(
        r"\b(?:KES|KSH|KSHS|AMOUNT|TOTAL|GRAND TOTAL|"
        r"BILL TOTAL|BALANCE|PAID|PAYABLE|SUBTOTAL|"
        r"DATE|INVOICE DATE|RECEIPT DATE)\b",
        re.IGNORECASE,
    )
 
    identifiers = []
    seen = set()
 
    def add_matches(pattern, labelled=False):
        for match in re.finditer(pattern, text, re.IGNORECASE):
            start, end = match.span()
 
            surrounding = text[max(0, start - 30):min(len(text), end + 30)]
            if re.search(r"\b(?:https?://|www\.)", surrounding, re.IGNORECASE):
                continue
 
            if not labelled:
                line_start = text.rfind("\n", 0, start) + 1
                line_end = text.find("\n", end)
                if line_end == -1:
                    line_end = len(text)
                if amount_or_date_context.search(text[line_start:line_end]):
                    continue
 
            block = clean_number(match.group(1))
            plot = clean_number(re.sub(r"\s*/\s*", "/", match.group(2).strip()))
 
            if not block or not plot:
                continue
 
            key = (block.casefold(), plot.casefold())
            if key in seen:
                continue
            seen.add(key)
 
            identifiers.append({
                "block_number": block,
                "plot_number": plot,
                "parcel_number": f"{block}/{plot}",
            })
 
    for pattern in labelled_patterns:
        add_matches(pattern, labelled=True)
 
    if identifiers:
        return identifiers
 
    add_matches(standalone_pattern, labelled=False)
    return identifiers
 
 
def detect_parcel_number(text):
    """Return the first detected Block/Plot pair."""
    identifiers = detect_parcel_identifiers(text)
    if identifiers:
        return identifiers[0]["block_number"], identifiers[0]["plot_number"]
    return None, None
 
 
def detect_block_number(text):
    """Detect the Block from a parcel identifier or Block label."""
    if not text:
        return None
 
    identifiers = detect_parcel_identifiers(text)
    if identifiers:
        return identifiers[0]["block_number"]
 
    match = re.search(
        r"\b(?:Block|Blk)\s*(?:No\.?|Number|#)?\s*[:\-]?\s*(\d+(?:\.\d+)?)",
        text, re.IGNORECASE,
    )
    if match:
        return clean_number(match.group(1))

    # Bill with a single parcel number, e.g. "Parcel Number: 15451"
    match = re.search(
        r"\bParcel\s*(?:Number|No\.?|#)?\s*[:\-]?\s*(\d{1,12})(?![\d/\w-]|\.\d)",
        text, re.IGNORECASE,
    )
    return clean_number(match.group(1)) if match else None
 
def detect_plot_number(text):
    """Detect the full Plot identifier, including additional slashes."""
    if not text:
        return None
 
    identifiers = detect_parcel_identifiers(text)
    if identifiers:
        return identifiers[0]["plot_number"]
 
    match = re.search(
        r"\b(?:Plot|Plt)\s*(?:No\.?|Number|#)?\s*[:\-]?\s*([A-Za-z0-9][A-Za-z0-9./-]*)",
        text, re.IGNORECASE,
    )
    return clean_number(match.group(1)) if match else None





# ============================================================
# 3. INVOICE / RECEIPT NUMBERS  (value right of label OR in right column,
#    several OCR reads + repeated occurrences are voted)
# ============================================================

_RECEIPT_LABEL = r"\breceipt\s*(?:no\.?|number|#)\s*[:#\-]?"
_INVOICE_LABEL = r"\binvoice\s*(?:no\.?|number|#)\s*[:#\-]?"
_TOKEN_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9._/\-]*")
_DATE_RE = re.compile(
    r"\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}|\d{1,2}[-/.][A-Za-z]{3,9}[-/.]\d{2,4}",
    re.IGNORECASE,
)
_IGNORED_REFS = {
    "date", "description", "received", "from", "amount", "total", "payment",
    "transaction", "type", "bill", "number", "invoice", "receipt", "grand",
    "service", "details", "application", "payer", "phone", "name", "words",
}
 
 
def _as_variants(text):
    if text is None:
        return []
    if isinstance(text, str):
        return [text]
    return [t for t in text if t]
 
 
def _clean_ref(value):
    return value.strip(" .,:;_-/")
 
 
def _is_reference(value):
    v = _clean_ref(value)
    if len(v) < 5 or not any(c.isdigit() for c in v):
        return False
    if v.casefold() in _IGNORED_REFS:
        return False
    if _DATE_RE.fullmatch(v) or re.fullmatch(_MONEY, v):
        return False
    if re.fullmatch(r"\d+(?:/\d+)+", v):          # parcel style 136/2844
        return False
    return True
 
 
def _refs_after_label(text, label_regex):
    """Value on the same line after the label; else a line that contains ONLY the value."""
    found, lines = [], text.splitlines()
    for i, line in enumerate(lines):
        for match in re.finditer(label_regex, line, re.IGNORECASE):
            value = None
            for cand in _TOKEN_RE.finditer(line[match.end():]):
                if _is_reference(cand.group(0)):
                    value = _clean_ref(cand.group(0))
                    break
            if value is None:
                for nxt in lines[i + 1:i + 3]:
                    s = nxt.strip()
                    if _TOKEN_RE.fullmatch(s) and _is_reference(s):
                        value = _clean_ref(s)
                        break
            if value:
                found.append(value.upper())
    return found
 
 
def _vote_strings(values):
    """Character-by-character majority vote between OCR reads of the same string."""
    values = [v.upper() for v in values if v]
    if not values:
        return None
    lengths = Counter(len(v) for v in values)
    length = max(lengths, key=lambda n: (lengths[n], n))
    group = [v for v in values if len(v) == length]
    return "".join(Counter(col).most_common(1)[0][0] for col in zip(*group))
 
 
def _hamming(a, b):
    return sum(x != y for x, y in zip(a, b)) if len(a) == len(b) else 99
 
 
def _detect_reference(text, label_regex, support_patterns):
    primary, support = [], []
    for v in _as_variants(text):
        primary += _refs_after_label(v, label_regex)
        for pattern in support_patterns:
            if pattern == "send":
                support += [
                    _clean_ref(m).upper() for m in re.findall(
                        r"send\s+the\s+([A-Za-z0-9][A-Za-z0-9._/\-]{4,})\s+to\s+\d+",
                        v, re.IGNORECASE)
                ]
            else:
                support += _refs_after_label(v, pattern)
 
    if not primary:                      # support alone never creates a number
        return None
    first = _vote_strings(primary)
    support = [s for s in support if _hamming(s, first) <= 3]
    return _vote_strings(primary + support)
 
 
def detect_receipt_number(text):
    """Accepts a string OR a list of OCR variants."""
    return _detect_reference(
        text, _RECEIPT_LABEL,
        [r"\bapplication\s*(?:no\.?|number)\s*[:#\-]?",
         r"\bpayment\s*no\.?\s*[:#\-]?", "send"],
    )
 
 
def detect_invoice_number(text):
    """Accepts a string OR a list of OCR variants."""
    return _detect_reference(text, _INVOICE_LABEL, ["send"])




# ============================================================
# DOCUMENT TYPE DETECTION
# ============================================================

def detect_document_type(text, invoice_number=None, receipt_number=None):
    """Identify receipts, invoices, and land-rate bills."""
    if not text:
        return "Other"
 
    first_part = "\n".join(text.splitlines()[:20])
 
    if receipt_number or re.search(
        r"(?im)^\s*(?:OFFICIAL\s+)?RECEIPT(?:\s|:|#|-|/|$)", first_part
    ):
        return "Receipt"
 
    if invoice_number or re.search(
        r"(?im)^\s*(?:TAX\s+)?INVOICE(?:\s|:|#|-|/|$)", first_part
    ):
        return "Invoice"
 
    if re.search(r"(?im)^\s*BILL\s*$", first_part) and re.search(
        r"(?im)\bBill\s+Total\s+Amount\b", text
    ):
        return "Block + Plot"
 
    return "Other"

# ---- exact amounts ---------------------------------------------------------
 
_UNITS = {w: i for i, w in enumerate(
    "ZERO ONE TWO THREE FOUR FIVE SIX SEVEN EIGHT NINE TEN ELEVEN TWELVE THIRTEEN "
    "FOURTEEN FIFTEEN SIXTEEN SEVENTEEN EIGHTEEN NINETEEN".split())}
_TENS = {"TWENTY": 20, "THIRTY": 30, "FORTY": 40, "FIFTY": 50,
         "SIXTY": 60, "SEVENTY": 70, "EIGHTY": 80, "NINETY": 90}
 
 
def _words_to_number(tokens):
    total = current = 0
    for w in tokens:
        if w == "AND":
            continue
        if w in _UNITS:
            current += _UNITS[w]
        elif w in _TENS:
            current += _TENS[w]
        elif w == "HUNDRED":
            current = max(current, 1) * 100
        elif w in ("THOUSAND", "MILLION"):
            total += max(current, 1) * (1000 if w == "THOUSAND" else 1_000_000)
            current = 0
        else:
            return None
    return total + current
 
 
def amount_in_words(text):
    """'****TEN THOUSAND AND 0/100'  ->  Decimal('10000.00')"""
    m = re.search(
        r"((?:[A-Za-z\-]+\s+){1,14}?)AND\s+(\d{1,2})\s*/\s*100", text, re.IGNORECASE
    )
    if not m:
        return None
    words = re.findall(r"[A-Za-z]+", m.group(1).upper())
    for i in range(len(words)):
        value = _words_to_number(words[i:])
        if value is not None and any(w in _UNITS or w in _TENS for w in words[i:]):
            return Decimal(value) + Decimal(int(m.group(2))) / 100
    return None
 
 
def _to_decimal(token):
    t = re.sub(r"^(?:KES|KSHS?)\.?\s*", "", str(token).strip(), flags=re.IGNORECASE)
    if re.fullmatch(r"\d{1,3}(?:\.\d{3})+", t):        # 11.000 -> 11000
        t = t.replace(".", "")
    t = t.replace(",", "").replace(" ", "")
    try:
        d = Decimal(t)
        return d if d.is_finite() and d >= 0 else None
    except InvalidOperation:
        return None
 
 
def _vote_amounts(tokens, snap=False):
    """
    Vote using complete amount readings.

    Only select an amount that OCR actually detected.
    Do not combine individual characters to create a new amount.
    """

    amounts = []

    for token in tokens:
        value = _to_decimal(token)

        if value is not None:
            amounts.append(value.quantize(Decimal("0.01")))

    if not amounts:
        return None

    counts = Counter(amounts)
    highest_count = max(counts.values())

    winners = [
        value for value, count in counts.items()
        if count == highest_count
    ]

    # Do not guess when different amounts have equal support.
    if len(winners) != 1:
        return None

    selected = winners[0]

    return {
        "value": selected,
        "share": highest_count / len(amounts),
        "n": len(amounts),
        "multi_len": False,
        "conflict": len(counts) > 1,
    }
 
 
def _labelled_tokens(text, labels):
    lines, found, seen = text.splitlines(), [], set()
    for i, line in enumerate(lines):
        for label in labels:
            for m in re.finditer(
                rf"\b{re.escape(label)}\b(?:\s*\(\s*KES\s*\))?\s*[:\-]?",
                line, re.IGNORECASE,
            ):
                tok = _MONEY_TOKEN_RE.search(line[m.end():])
                if tok:
                    key, value = (i, m.end() + tok.start(1)), tok.group(1)
                else:
                    nxt = lines[i + 1].strip() if i + 1 < len(lines) else ""
                    nm = _MONEY_TOKEN_RE.fullmatch(nxt)
                    if not nm:
                        continue
                    key, value = (i + 1, 0), nm.group(1)
                if key not in seen:
                    seen.add(key)
                    found.append(value)
    return found
 
 
_ROW_RE = re.compile(rf"(?:^|\s)(\d{{1,3}})\s+({_MONEY2})\s+({_MONEY2})\s*$")
 
 
def _table_rows(text):
    """Lines like '... 1  7,500.00  7,500.00'  ->  (qty, price, line_total)."""
    rows = []
    for line in text.splitlines():
        m = _ROW_RE.search(line.strip())
        if m:
            rows.append((int(m.group(1)), m.group(2), m.group(3)))
    return rows
 
 
_AMOUNT_LABELS = {
    "receipt": ["Amount Received", "Grand Total", "Total Amount", "Amount Paid", "Total"],
    "invoice": ["Grand Total", "Invoice Total", "Total Amount", "Amount Payable",
                "Amount Due", "Balance Due", "Total"],
    "block + plot": ["Bill Total Amount", "Total Amount"],
    "block only": ["Bill Total Amount", "Total Amount"],
}
 
# ---- invoice total: "Total" line cross-checked against item rows (qty x price = line total) ----

_INV_TOTAL_LINE = re.compile(
    r"^\s*(?:grand\s+|invoice\s+)?total(?:\s+amount)?\s*(?:\(\s*KES\s*\))?\s*[:\-]?\s*(.*)$",
    re.IGNORECASE)
_INV_TOTAL_LABEL_ONLY = re.compile(
    r"^\s*(?:grand\s+|invoice\s+)?total(?:\s+amount)?\s*(?:\(\s*KES\s*\))?\s*[:\-]?\s*$",
    re.IGNORECASE)
_INV_ROW = re.compile(rf"(?<![\w./-])(\d{{1,4}})\s+({_MONEY2})\s+({_MONEY2})\s*$")
def _fix_money_spaces(s):
    """OCR often writes '16, 500.00' or '16,500. 00' -> '16,500.00'."""
    s = re.sub(r"(?<=\d)\s*,\s*(?=\d{3}(?!\d))", ",", s)
    s = re.sub(r"(?<=\d)\s*\.\s*(?=\d{2}(?!\d))", ".", s)
    return s


_MONEY_AT_END = re.compile(
    r"(?<![\w./,-])(\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?|\d+(?:\.\d{1,2})?)(?![\w/-]|[.,]\d)")


def _last_money(rest):
    tokens = _MONEY_AT_END.findall(_fix_money_spaces(rest))
    return tokens[-1] if tokens else None


def _invoice_amounts_from_text(text):
    """Returns (total_line_amount, sum_of_valid_item_rows); either may be None."""
    lines = text.splitlines()
    total, rows = None, []
    for i, line in enumerate(lines):
        s = _fix_money_spaces(line.strip())
        if not s or re.match(r"(?i)sub\s*-?\s*total", s):
            continue

        m = _INV_TOTAL_LINE.match(s)
        if m:
            tok = _last_money(m.group(1))
            if tok:
                total = _to_decimal(tok)
                continue
            # label alone on the line: amount is on one of the next lines
            for nxt in lines[i + 1:i + 3]:
                tok = _last_money(nxt.strip())
                if tok and _MONEY_TOKEN_RE.fullmatch(_fix_money_spaces(nxt.strip())):
                    total = _to_decimal(tok)
                    break
            continue

        r = _INV_ROW.search(s)
        if r:
            qty = Decimal(r.group(1))
            price, line_total = _to_decimal(r.group(2)), _to_decimal(r.group(3))
            if price is not None and line_total is not None and qty * price == line_total:
                rows.append(line_total)
    return total, (sum(rows) if rows else None)

def _invoice_row_totals_from_text(text):
    """Collect invoice row candidates with their OCR context."""
    candidates = []

    lines = text.splitlines()
    header = " ".join(lines[:8]).upper()

    has_total_header = bool(
        re.search(r"\bTOTAL\s*\(\s*KES\s*\)", header)
    )
    has_price_header = bool(
        re.search(r"\bPRICE\s*\(\s*KES\s*\)", header)
    )
    has_qty_header = bool(re.search(r"\bQTY\b", header))

    grand_total, _ = _invoice_amounts_from_text(text)

    for line in lines:
        s = _fix_money_spaces(line.strip())
        match = _INV_ROW.search(s)

        if not match:
            continue

        qty = Decimal(match.group(1))
        price = _to_decimal(match.group(2))
        line_total = _to_decimal(match.group(3))

        if price is None or line_total is None:
            continue

        candidates.append({
            "amount": line_total.quantize(Decimal("0.01")),
            "quantity": qty,
            "price": price,
            "grand_total": (
                grand_total.quantize(Decimal("0.01"))
                if grand_total is not None else None
            ),
            "total_header": has_total_header,
            "price_header": has_price_header,
            "qty_header": has_qty_header,
            "row_matches": qty * price == line_total,
        })

    return candidates



def read_invoice_amount(variants, crop_amounts=None):
    totals = []
    sums = []
    row_candidates = []

    for variant_index, v in enumerate(variants):
        total, row_sum = _invoice_amounts_from_text(v)

        if total is not None:
            totals.append(total.quantize(Decimal("0.01")))

        if row_sum is not None:
            sums.append(row_sum.quantize(Decimal("0.01")))

        for candidate in _invoice_row_totals_from_text(v):
            candidate["variant"] = variant_index
            row_candidates.append(candidate)

    words = None

    for v in variants:
        w = amount_in_words(v)
        if w is not None:
            words = w.quantize(Decimal("0.01"))
            break

    def top(values, prefer=()):
        if not values:
            return None

        ranked = Counter(values).most_common()

        if len(ranked) > 1 and ranked[0][1] == ranked[1][1]:
            tied = [
                value for value, count in ranked
                if count == ranked[0][1]
            ]

            for preferred in prefer:
                if preferred in tied:
                    return preferred

            return None

        return ranked[0][0]

    T = top(totals, prefer=[words] if words is not None else [])
    S = top(sums, prefer=[T] if T is not None else [])

    # Preserve the existing successful extraction behaviour.
    if S is not None and S in totals:
        T = S

    # Scored fallback: use row evidence only when normal
    # extraction cannot establish a reliable total.
    if T is None and row_candidates:

        scores = {}

        for candidate in row_candidates:
            amount = candidate["amount"]
            grand_total = candidate["grand_total"]

            score = Decimal("0")

            # Strong evidence: the amount came from a
            # clearly identified TOTAL (KES) column.
            if candidate["total_header"]:
                score += Decimal("3")

            if candidate["price_header"]:
                score += Decimal("1")

            # Supporting evidence: amount in words agrees.
            if words is not None and amount == words:
                score += Decimal("5")

            # Supporting evidence: quantity x price agrees.
            if candidate["row_matches"]:
                score += Decimal("2")

            # Compare the row amount with its own variant's
            # grand total. Smaller differences are stronger.
            if grand_total is not None:
                difference = abs(amount - grand_total)

                score += max(
                    Decimal("0"),
                    Decimal("2") - difference / Decimal("1.00")
                )

            scores.setdefault(amount, []).append(score)

        ranked = []

        for amount, evidence in scores.items():
            # Independent OCR variants provide additional
            # support, without treating repeated text as proof.
            combined_score = sum(evidence)

            ranked.append((
                combined_score,
                len(evidence),
                amount
            ))

        ranked.sort(reverse=True)

        if ranked:
            best = ranked[0]

            # Require a meaningful scoring advantage when
            # competing amounts have been detected.
            if len(ranked) == 1:
                T = best[2]

            elif best[0] > ranked[1][0]:
                T = best[2]

    # Last fallback: labelled crop readings.
    if T is None and crop_amounts:
        crop_values = []

        for token in crop_amounts.get("labelled", []):
            value = _to_decimal(token)

            if value is not None:
                crop_values.append(value.quantize(Decimal("0.01")))

        T = top(crop_values, prefer=[words] if words is not None else [])

    if T is None and S is None:
        if words is not None:
            return {
                "amount": f"{words:.2f}",
                "status": "Check amount",
                "note": "Only the amount in words was readable"
            }

        return None

    if T is not None:
        if S is not None and T == S:
            return {
                "amount": f"{T:.2f}",
                "status": "Verified",
                "note": "Total matches item rows"
            }

        return {
            "amount": f"{T:.2f}",
            "status": "Check amount",
            "note": "OCR readings differ; amount requires confirmation"
        }

    return {
        "amount": f"{S:.2f}",
        "status": "Check amount",
        "note": "Item-row amount found; grand total not confirmed"
    }





def read_total_amount(text, document_type, crop_amounts=None):
    """
    Returns {"amount": "7500.00" | None,
             "status": "Verified" | "Check amount" | "Amount not found",
             "note": str}
    """
    result = {"amount": None, "status": "Amount not found", "note": ""}
    dtype = str(document_type or "").strip().casefold()
    labels = _AMOUNT_LABELS.get(dtype)
    variants = _as_variants(text)
    if not labels or not variants:
        return result

    # Invoices: dedicated reader first; if it finds nothing, fall through.
    if dtype == "invoice":
        inv = read_invoice_amount(variants, crop_amounts)
        if inv:
            result.update(inv)
            return result

    exact = crop_amounts is None and len(variants) == 1
    snap = not exact

    labelled = []
    for v in variants:
        labelled += _labelled_tokens(v, labels)
    if crop_amounts:
        labelled += crop_amounts.get("labelled", [])
    L = _vote_amounts(labelled, snap)

    T = None
    if dtype in ("receipt", "invoice"):
        per_variant = [_table_rows(v) for v in variants]
        counts = Counter(len(r) for r in per_variant if r)
        if counts:
            n_rows = max(counts, key=lambda n: (counts[n], n))
            pools = [[] for _ in range(n_rows)]
            for rows in per_variant:
                if len(rows) == n_rows:
                    for i, (qty, price, total) in enumerate(rows):
                        pools[i] += [price, total] if qty == 1 else [total]

            voted = [_vote_amounts(p, snap) for p in pools]
            if all(voted):
                T = {
                    "value": sum(v["value"] for v in voted),
                    "share": min(v["share"] for v in voted),
                    "n": sum(v["n"] for v in voted),
                    "multi_len": any(v["multi_len"] for v in voted),
                }

    W = None
    for v in variants:
        W = amount_in_words(v)
        if W is not None:
            break

    chosen = L or T
    if chosen is None:
        if W is not None:
            result.update(amount=f"{W:.2f}", status="Check amount",
                          note="Only the amount in words was readable")
        return result

    amount = chosen["value"]
    notes, agree = [], False
    if L and T:
        if L["value"] == T["value"]:
            agree = True
            notes.append("total matches table rows")
        else:
            notes.append(f"total {L['value']:,.2f} differs from rows {T['value']:,.2f}")
    if W is not None:
        if W == amount:
            agree = True
            notes.append("matches amount in words")
        else:
            notes.append(f"words say {W:,.2f}")

    conflict = any("differs" in n or "words say" in n for n in notes)
    strong = (
        agree
        or (exact and chosen["share"] == 1.0 and not chosen["multi_len"])
        or (not exact and chosen["n"] >= 4 and chosen["share"] >= 0.6
            and not chosen["multi_len"])
    )
    result["amount"] = f"{amount:.2f}"
    result["status"] = "Verified" if strong and not conflict else "Check amount"
    result["note"] = "; ".join(notes)
    return result

def detect_total_amount(text, document_type):
    """Same signature as before; returns '7500.00' or None."""
    return read_total_amount(text, document_type)["amount"]

# ---- Invoice / Receipt: Block + Plot from the LR code in the Description part only ----

_LR_RE = re.compile(
    r"(?<![A-Za-z])L\.?\s*R\.?\s*(?:NO\.?|NUMBER|#)?\s*[:.\-]?\s*"
    r"(?:[A-Za-z]+\s*/\s*)?(?:BLOCK\s*)?"
    r"(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\s*/\s*\d+)*)",
    re.IGNORECASE,
)


def _description_section(text):
    m = re.search(r"(?i)\bdescription\b", text)
    if not m:
        return ""
    section = text[m.end():]
    end = re.search(
        r"(?im)^\s*(?:grand\s+|invoice\s+)?total\b|^\s*amount\s+received\b|^\s*amount\s+in\s+words\b",
        section,
    )
    return section[:end.start()] if end else section


def detect_lr_block_plot(text):
    """Accepts a string or a list of OCR variants. Returns (block, plot) or (None, None)."""
    found = []
    for v in _as_variants(text):
        # Description part first; if the heading was not read, the LR label itself is the anchor.
        for part in (_description_section(v), v):
            m = _LR_RE.search(part or "")
            if m:
                block = clean_number(m.group(1))
                plot = clean_number(re.sub(r"\s*/\s*", "/", m.group(2).strip()))
                if block and plot:
                    found.append((block, plot))
                break
    if not found:
        return None, None
    return Counter(found).most_common(1)[0][0]

# ============================================================
# STEP 6 — IDENTIFY DOCUMENT INFORMATION
# ============================================================

def identify_document_information(processed_pdfs):
    """Identify parcel, invoice, receipt, and amount information."""
 
    identified_documents = []
 
    for document in processed_pdfs:
        text = document.get("text", "") or ""
        variants = document.get("variants") or [text]
 
        file_path = document.get("file_path") or document.get("file_name")
 
        invoice_number = detect_invoice_number(variants)
        receipt_number = detect_receipt_number(variants)
 
        document_type = detect_document_type(
            text,
            invoice_number=invoice_number,
            receipt_number=receipt_number,
        )
 
        block_number = None
        plot_number = None
        parcel_number = None
        lr_number = None
        parcel_identifiers = []
        # Detect Parcel Number as a Block Only identifier.
        standalone_parcel_number = None

        if not block_number and not plot_number:
            standalone_parcel_number = (
                detect_standalone_parcel_number(text)
            )

            if standalone_parcel_number:
                block_number = standalone_parcel_number
        # Do not classify invoices or receipts using parcel numbers.
        if document_type not in ("Invoice", "Receipt"):
            parcel_identifiers = detect_parcel_identifiers(text)
 
            if parcel_identifiers:
                block_number = parcel_identifiers[0].get("block_number")
                plot_number = parcel_identifiers[0].get("plot_number")
 
            # Use filename detection only when PDF text
            # has not already identified a parcel.
            if file_path and not parcel_identifiers:
                filename_block, filename_plot = detect_block_plot_from_filename(file_path)

                if filename_block and filename_plot:
                    block_number = filename_block
                    plot_number = filename_plot
 
            if not block_number:
                block_number = detect_block_number(text)
            if not plot_number:
                plot_number = detect_plot_number(text)
 
            if block_number and plot_number:
                parcel_number = f"{block_number}/{plot_number}"
                if document_type == "Other":
                    document_type = "Block + Plot"
            elif block_number and document_type == "Other":
                document_type = "Block only"
 
        # Receipt takes priority over invoice if both references appear.
        if receipt_number:
            document_type = "Receipt"
            block_number = plot_number = parcel_number = None
        elif invoice_number:
            document_type = "Invoice"
            block_number = plot_number = parcel_number = None
        if document_type in ("Invoice", "Receipt"):
            lr_block, lr_plot = detect_lr_block_plot(variants)
            if lr_block and lr_plot:
                block_number, plot_number = lr_block, lr_plot
                parcel_number = f"{lr_block}/{lr_plot}"
                lr_number = f"{lr_block}/{lr_plot}"
        amount_info = read_total_amount(variants, document_type, document.get("crop_amounts"))
 
        identified_documents.append({
            "file_path": document.get("file_path"),
            "file_name": document.get("file_name"),
            "text": text,
            "variants": variants,
            "crop_amounts": document.get("crop_amounts"),
            "parcel_identifiers": parcel_identifiers,
            "parcel_number": parcel_number,
            "lr_number": lr_number,
            "block_number": block_number,
            "plot_number": plot_number,
            "invoice_number": invoice_number,
            "receipt_number": receipt_number,
            "standalone_parcel_number": standalone_parcel_number,
            "total_amount": amount_info["amount"],
            "amount_check": amount_info["status"],
            "amount_status": amount_info["status"],
            "amount_note": amount_info["note"],
                 # Verified / Check amount / Amount not found
            "document_type": document_type,
            "block_found": block_number is not None,
            "plot_found": plot_number is not None,
            "invoice_found": invoice_number is not None,
            "receipt_found": receipt_number is not None,
        })
 
    return identified_documents
 
 


# ============================================================
# STEP 7 — CLASSIFICATION
# ============================================================

def classify_documents(identified_documents, corrupted_files=None):
    """
    Classify documents and keep one common total_amount field.

    Priority:
    1. Corrupted PDF
    2. Receipt
    3. Invoice
    4. Block + Plot
    5. Block only
    6. Unidentified
    """

    classified_documents = []
    corrupted_files = corrupted_files or []

    corrupted_paths = set()

    for item in corrupted_files:
        if isinstance(item, dict):
            path_value = item.get("file_path")
        else:
            path_value = item

        if path_value:
            corrupted_paths.add(str(Path(path_value).resolve()))

    for original_document in identified_documents:
        if not isinstance(original_document, dict):
            continue

        document = dict(original_document)
        # Preserve all parcel identifiers detected in Step 6.
        document["parcel_identifiers"] = (
            original_document.get("parcel_identifiers") or []
      )

        file_path_value = (
            document.get("file_path")
            or document.get("original_path")
        )

        text = str(
            document.get("text")
            or document.get("document_text")
            or ""
        )

        block_number = (
            document.get("block_number")
            or detect_block_number(text)
        )

        plot_number = (
            document.get("plot_number")
            or detect_plot_number(text)
        )

        # Preserve the complete parcel identifier.
        parcel_identifiers = document.get("parcel_identifiers") or []

        if parcel_identifiers:
            detected = parcel_identifiers[0]

            if detected.get("block_number") and detected.get("plot_number"):
                block_number = detected["block_number"]
                plot_number = detected["plot_number"]
        # Parcel Number identifies the block when no plot exists.
        standalone_parcel_number = (
            document.get("standalone_parcel_number")
            or detect_standalone_parcel_number(text)
        )

        if (
            standalone_parcel_number
            and not block_number
            and not plot_number
        ):
            block_number = standalone_parcel_number

        # If text extraction missed parcel numbers, try the filename.
        if file_path_value and (not block_number or not plot_number):
            filename_block, filename_plot = (
                detect_block_plot_from_filename(file_path_value)
            )

            if not block_number:
                block_number = filename_block

            if not plot_number:
                plot_number = filename_plot

        invoice_number = (
            document.get("invoice_number")
            or detect_invoice_number(text)
        )

        receipt_number = (
            document.get("receipt_number")
            or detect_receipt_number(text)
        )

        existing_type = str(
            document.get("document_type")
            or document.get("classification")
            or ""
        ).strip().lower()

        if (
            file_path_value
            and str(Path(file_path_value).resolve()) in corrupted_paths
        ):
            classification = "Corrupted PDF"

        else:
            detected_type = detect_document_type(
                text,
                invoice_number=invoice_number,
                receipt_number=receipt_number,
            )

            # Receipt must always take priority over Invoice No.
            if receipt_number or detected_type == "Receipt" or existing_type == "receipt":
                classification = "Receipt"

            elif invoice_number or detected_type == "Invoice" or existing_type == "invoice":
                classification = "Invoice"

            elif block_number and plot_number:
                classification = "Block + Plot"

            elif block_number:
                classification = "Block only"

            else:
                classification = "Unidentified"

            if classification in ("Invoice", "Receipt"):
                block_number = original_document.get("block_number")
                plot_number = original_document.get("plot_number")
    
        # Reuse all available readings, including OCR variants and amount crops.
        amount_info = read_total_amount(
        document.get("variants") or [text],
        classification,
        document.get("crop_amounts")
        )

        total_amount = amount_info["amount"]
        amount_status = amount_info["status"]
        amount_note = amount_info["note"]


        if classification == "Unidentified":
            block_number = None
            plot_number = None
            invoice_number = None
            receipt_number = None
            total_amount = None
            
        document["parcel_number"] = (
            f"{block_number}/{plot_number}"
            if block_number and plot_number
            else None
        )
        document["block_number"] = block_number
        document["plot_number"] = plot_number
        document["invoice_number"] = invoice_number
        document["receipt_number"] = receipt_number
        document["total_amount"] = total_amount
        document["amount_status"] = amount_status
        document["amount_check"] = amount_status
        document["amount_note"] = amount_note

        # Remove obsolete fields from older records.
        for obsolete in (
            "bill_number",
            "bill_amount",
            "invoice_amount",
            "receipt_amount",
            "document_date",
        ):
            document.pop(obsolete, None)

        document["document_type"] = classification
        document["classification"] = classification
        document["invoice_found"] = classification == "Invoice"
        document["receipt_found"] = classification == "Receipt"

        classified_documents.append(document)

    # Include corrupted PDFs that were not already classified.
    already_included = {
        str(Path(document["file_path"]).resolve())
        for document in classified_documents
        if document.get("file_path")
    }

    for item in corrupted_files:
        if isinstance(item, dict):
            corrupted_path = item.get("file_path")
            error_message = item.get("error", "")
        else:
            corrupted_path = item
            error_message = ""

        if not corrupted_path:
            continue

        resolved_path = str(Path(corrupted_path).resolve())

        if resolved_path in already_included:
            continue

        classified_documents.append({
            "file_path": str(corrupted_path),
            "file_name": Path(corrupted_path).name,
            "text": "",
            "error": error_message,
            "document_type": "Corrupted PDF",
            "classification": "Corrupted PDF",
            "block_number": None,
            "plot_number": None,
            "invoice_number": None,
            "receipt_number": None,
            "total_amount": None,
            "invoice_found": False,
            "receipt_found": False,
        })

    return classified_documents

# ============================================================
# MASTER ORGANIZATION
# ============================================================

def organize_master_from_batches(
    master_name,
    selected_batches,
    masters_folder
):
    """
    Build a Master from selected Separate Batches.

    Classifies PDFs using their contents first, then uses
    the source folder as a fallback.

    Original batch files are never moved or deleted.
    """

    master_name = str(master_name).strip()

    if not master_name:
        raise ValueError("Master name is required.")

    master_folder = Path(masters_folder) / master_name
    master_folder.mkdir(parents=True, exist_ok=True)

    # Always create the essential folders, even when empty.
    required_folders = [
        "Invoices",
        "Receipts",
        "Corrupted Files",
        "Unidentified - Review",
    ]

    for folder_name in required_folders:
        (master_folder / folder_name).mkdir(
            parents=True,
            exist_ok=True
        )

    copied_files = []
    duplicate_files = []
    errors = []
    total_pdfs = 0

    for batch_folder in selected_batches:
        batch_path = Path(batch_folder)

        if not batch_path.exists() or not batch_path.is_dir():
            errors.append({
                "batch": str(batch_path),
                "error": "Batch folder does not exist or is invalid."
            })
            continue

        # Include PDFs in nested folders.
        pdf_files = sorted(
            (
                path for path in batch_path.rglob("*")
                if path.is_file()
                and path.suffix.lower() == ".pdf"
                and master_folder.resolve() not in path.resolve().parents
            ),
            key=lambda path: str(path).lower()
        )

        for source_file in pdf_files:
            total_pdfs += 1

            print(
                f"Processing PDF {total_pdfs}: "
                f"{source_file.name}"
            )

            try:
                # Validate the PDF before attempting text extraction.
                # A PDF that cannot open belongs in Corrupted Files.
                try:
                    with pymupdf.open(str(source_file)) as validation_pdf:
                        if len(validation_pdf) == 0:
                            raise ValueError("PDF contains no pages.")

                        if validation_pdf.needs_pass:
                            raise ValueError("PDF is password-protected and cannot be read.")

                        # Confirm that the pages can be accessed.
                        for page_number in range(len(validation_pdf)):
                            validation_pdf.load_page(page_number)

                except Exception as pdf_error:
                    destination_folder = (
                        master_folder / "Corrupted Files"
                    )
                    destination_folder.mkdir(
                        parents=True,
                        exist_ok=True,
                    )

                    destination_file = (
                        destination_folder / source_file.name
                    )

                    if destination_file.exists():
                        destination_file = get_unique_master_filename(
                            destination_folder,
                            source_file.name,
                        )

                    shutil.copy2(source_file, destination_file)

                    copied_files.append({
                        "source": str(source_file),
                        "destination": str(destination_file),
                    })

                    print(
                        f"Corrupted PDF saved to: {destination_file}. "
                        f"Reason: {pdf_error}"
                    )

                    continue

                relative_parts = (
                    source_file.relative_to(batch_path).parts[:-1]
                )

                folder_names = [
                    part.strip().lower()
                    for part in relative_parts
                ]

                # ------------------------------------------------
                # STEP 1: Extract actual document text.
                # OCR runs on pages with little selectable text.
                # ------------------------------------------------

                text = extract_pdf_text(source_file)

                invoice_number = detect_invoice_number(text)
                receipt_number = detect_receipt_number(text)

                first_part = "\n".join(
                    text.splitlines()[:20]
                ).strip()

                invoice_heading = bool(re.search(
                    r"(?im)^\s*(?:TAX\s+)?INVOICE"
                    r"(?:\s|:|#|-|/|$)",
                    first_part
                ))

                receipt_heading = bool(re.search(
                    r"(?im)^\s*(?:OFFICIAL\s+)?RECEIPT"
                    r"(?:\s|:|#|-|/|$)",
                    first_part
                ))
                # Detect Block and Plot from the PDF text.
                parcel_identifiers = detect_parcel_identifiers(text)

                block_number = None
                plot_number = None

                if parcel_identifiers:
                    block_number = parcel_identifiers[0].get("block_number")
                    plot_number = parcel_identifiers[0].get("plot_number")

                # ------------------------------------------------
                # STEP 1: Detect standalone Parcel Number.
                # Parcel Number is the block identity, not a
                # separate folder identity.
                # ------------------------------------------------

                standalone_parcel_number = None

                if not block_number and not plot_number:
                    standalone_parcel_number = (
                        detect_standalone_parcel_number(text)
                    )

                    if standalone_parcel_number:
                        block_number = standalone_parcel_number

                # ------------------------------------------------
                # STEP 1B: Filename fallback.
                # Do not allow filename detection to override
                # a verified standalone Parcel Number.
                # ------------------------------------------------

                if (
                    not standalone_parcel_number
                    and (not block_number or not plot_number)
                ):
                    filename_block, filename_plot = (
                        detect_block_plot_from_filename(source_file)
                    )

                    if not block_number:
                        block_number = filename_block

                    if not plot_number:
                        plot_number = filename_plot
                # Detect a standalone Parcel Number, not Ref No.
                parcel_match = re.search(
                    r"(?im)^\s*Parcel\s+Number\s*[:#-]?\s*(\d+)\s*$",
                    text
                )

                standalone_parcel_number = (
                    parcel_match.group(1).strip()
                    if parcel_match
                    else None
               )

                # If text extraction missed either identifier, check the filename.
                if not block_number or not plot_number:
                    filename_block, filename_plot = (
                        detect_block_plot_from_filename(source_file)
                    )

                if not block_number:
                         block_number = filename_block

                if not plot_number:
                         plot_number = filename_plot

                 # ------------------------------------------------
                # STEP 2: Determine the destination.
                #
                # Block identity determines the folder.
                # Plot identity determines the filename.
                # Block Only does NOT mean a separate folder.
                # ------------------------------------------------

                target_filename = source_file.name

                if receipt_heading or receipt_number:
                    destination_folder = master_folder / "Receipts"

                elif invoice_heading or invoice_number:
                    destination_folder = master_folder / "Invoices"

                elif any("corrupted" in name for name in folder_names):
                    destination_folder = (
                        master_folder / "Corrupted Files"
                    )

                elif block_number and plot_number:

                    safe_block = re.sub(
                        r'[<>:"/\\|?*]',
                        "_",
                        str(block_number).strip(),
                    )

                    safe_plot = re.sub(
                        r'[<>:"/\\|?*]',
                        "_",
                        str(plot_number).strip(),
                    )

                    destination_folder = master_folder / safe_block

                    # Plot number is the filename.
                    # Even when plot equals block, retain it.
                    target_filename = f"{safe_plot}.pdf"

                elif block_number:

                    safe_block = re.sub(
                        r'[<>:"/\\|?*]',
                        "_",
                        str(block_number).strip(),
                    )

                    destination_folder = master_folder / safe_block

                    # Block Only stays inside its normal block folder.
                    target_filename = f"{safe_block}_No_Plot.pdf"

                else:

                    # Fallback for older Separate Batches already
                    # classified using the "15451 only" folder name.
                    matching_folder = next(
                        (
                            name for name in reversed(folder_names)
                            if re.fullmatch(
                                r"\d+\s+only",
                                name,
                            )
                        ),
                        None,
                    )

                    if matching_folder:

                        fallback_block = re.sub(
                            r"\s+only$",
                            "",
                            matching_folder,
                            flags=re.IGNORECASE,
                        ).strip()

                        safe_block = re.sub(
                            r'[<>:"/\\|?*]',
                            "_",
                            fallback_block,
                        )

                        destination_folder = master_folder / safe_block

                        target_filename = f"{safe_block}_No_Plot.pdf"

                    else:
                        destination_folder = (
                            master_folder / "Unidentified - Review"
                        )
                # ------------------------------------------------
                # STEP 3: Copy without overwriting.
                # ------------------------------------------------

                destination_folder.mkdir(
                    parents=True,
                    exist_ok=True,
                )

                destination_file = (
                    destination_folder / target_filename
                )

                if destination_file.exists():
                    original_destination = destination_file

                    destination_file = get_unique_master_filename(
                        destination_folder,
                        target_filename,
                    )

                    duplicate_files.append({
                        "source": str(source_file),
                        "original_destination": str(
                            original_destination
                        ),
                        "saved_as": str(destination_file),
                    })

                shutil.copy2(source_file, destination_file)

                copied_files.append({
                    "source": str(source_file),
                    "destination": str(destination_file),
                })

                print(
                    f"Saved to: {destination_file}"
                )
            except Exception as error:
                errors.append({
                    "file": str(source_file),
                    "error": str(error),
                })

                print(
                    f"ERROR processing {source_file.name}: {error}"
                )

    # --------------------------------------------------------
    # STEP 4: Save metadata.
    # --------------------------------------------------------

    metadata = {
        "master_name": master_name,
        "number_of_batches": len(selected_batches),
        "number_of_pdfs_found": total_pdfs,
        "number_of_pdfs_copied": len(copied_files),
        "source_batches": [
            Path(batch).name for batch in selected_batches
        ],
        "duplicate_files": len(duplicate_files),
        "errors": len(errors),
        "error_details": errors
    }

    metadata_file = master_folder / "master_metadata.json"

    with open(metadata_file, "w", encoding="utf-8") as file:
        json.dump(
            metadata,
            file,
            indent=4,
            ensure_ascii=False
        )

    return {
        "master_folder": master_folder,
        "copied_files": copied_files,
        "duplicate_files": duplicate_files,
        "errors": errors,
        "metadata": metadata
    }

# ============================================================
# UNIQUE MASTER FILE NAME
# ============================================================

def get_unique_master_filename(
    folder,
    filename
):
    """
    Generate a unique filename without overwriting
    an existing PDF.
    """

    folder = Path(folder)
    original = Path(filename)

    stem = original.stem
    suffix = original.suffix

    counter = 1

    while True:

        new_name = (
            f"{stem}_{counter}{suffix}"
        )

        new_path = (
            folder / new_name
        )

        if not new_path.exists():
            return new_path

        counter += 1


# ============================================================
# 5. MASTER: destination + file names (receipt/invoice saved by their number)
# ============================================================

def safe_name(value):
    return re.sub(r'[<>:"/\\|?*\s]+', "_", str(value).strip()).strip("._") or "unnamed"


def resolve_master_destination(source_file, variants, text, folder_names, master_folder):
    """
    Returns (destination_folder, target_filename, info).
    Receipts -> Receipts/<RECEIPT_NO>.pdf        Invoices -> Invoices/<INVOICE_NO>.pdf
    Block+Plot -> <block>/<plot>.pdf              Block only -> '<block> only'
    Nothing found -> Unidentified - Review (corrupted files never get here)
    """
    master_folder = Path(master_folder)
    source_file = Path(source_file)
    first_part = "\n".join(text.splitlines()[:20])

    receipt_no = detect_receipt_number(variants)
    invoice_no = detect_invoice_number(variants)
    receipt_heading = bool(re.search(
        r"(?im)^\s*(?:OFFICIAL\s+)?RECEIPT(?:\s|:|#|-|/|$)", first_part))
    invoice_heading = bool(re.search(
        r"(?im)^\s*(?:TAX\s+)?INVOICE(?:\s|:|#|-|/|$)", first_part))

    info = {"type": "Unidentified", "number": None, "amount": None,
            "amount_status": None, "file_name": source_file.name}

    if receipt_no or receipt_heading:
        info.update(type="Receipt", number=receipt_no)
        amount = read_total_amount(variants, "Receipt")
        info.update(amount=amount["amount"], amount_status=amount["status"])
        name = f"{safe_name(receipt_no)}.pdf" if receipt_no else source_file.name
        return master_folder / "Receipts", name, info

    if invoice_no or invoice_heading:
        info.update(type="Invoice", number=invoice_no)
        amount = read_total_amount(variants, "Invoice")
        info.update(amount=amount["amount"], amount_status=amount["status"])
        name = f"{safe_name(invoice_no)}.pdf" if invoice_no else source_file.name
        return master_folder / "Invoices", name, info

    if any("corrupted" in n for n in folder_names):
        info["type"] = "Corrupted PDF"
        return master_folder / "Corrupted Files", source_file.name, info

    block, plot = detect_block_number(text), detect_plot_number(text)
    if not block or not plot:
        fb, fp = detect_block_plot_from_filename(source_file)
        block, plot = block or fb, plot or fp

    if block and plot:
        info.update(type="Block + Plot", number=f"{block}/{plot}")
        return master_folder / safe_name(block), f"{safe_name(plot)}.pdf", info
    if block:
        info.update(type="Block", number=str(block))
        return master_folder / safe_name(block), source_file.name, info

    return master_folder / "Unidentified - Review", source_file.name, info


# ============================================================
# 6. DUPLICATE DETECTION TABLES
#    Invoices:  Invoice No | Amount | Status
#    Receipts:  Receipt No | Amount | Status      (no Block / Plot columns)
# ============================================================

def build_duplicate_tables(documents):
    """
    `documents`: classified documents (keys: classification/document_type, invoice_number,
    receipt_number, total_amount, amount_status, file_name) OR the `info` dicts returned by
    resolve_master_destination (keys: type, number, amount, amount_status, file_name).
    """
    groups = {"Invoice": {}, "Receipt": {}}
    for d in documents:
        kind = d.get("classification") or d.get("document_type") or d.get("type")
        if kind not in groups:
            continue
        number = (d.get("invoice_number") if kind == "Invoice" else d.get("receipt_number")) \
            or d.get("number")
        file_name = d.get("file_name") or Path(d.get("file_path", "")).name
        key = number or f"(no number) {file_name}"
        groups[kind].setdefault(key, []).append({
            "file": file_name,
            "amount": d.get("total_amount") or d.get("amount"),
            "amount_status": d.get("amount_status") or "Amount not found",
        })

    def rows_for(kind):
        rows = []
        for number, items in sorted(groups[kind].items(), key=lambda kv: natural_key(kv[0])):
            amounts = sorted({i["amount"] for i in items if i["amount"]})
            status = []
            if len(amounts) > 1:
                status.append("Duplicate - amounts differ")
            elif len(items) > 1:
                status.append(f"Duplicate ({len(items)} files)")
            if any(i["amount_status"] != "Verified" for i in items):
                status.append("Check amount" if amounts else "Amount not found")
            if number.startswith("(no number)"):
                status.append("Number not found")
            rows.append({
                "number": number,
                "amount": " / ".join(f"{float(a):,.2f}" for a in amounts) if amounts else "-",
                "status": " | ".join(status) or "Unique",
                "files": [i["file"] for i in items],
                "is_duplicate": len(items) > 1,
            })
        return rows

    return {"invoices": rows_for("Invoice"), "receipts": rows_for("Receipt")}

def duplicate_statuses(records):
    """
    Return one duplicate-status label for each record.
    Checks Block/Plot identifiers and invoice/receipt numbers.
    """
    statuses = ["OK"] * len(records)

    def normalize(value):
        if value is None:
            return ""
        return str(value).strip().casefold()

    # Count how often each identifier appears.
    counts = {}

    for record in records:
        block = normalize(record.get("block_number"))
        plot = normalize(record.get("plot_number"))
        invoice = normalize(record.get("invoice_number"))
        receipt = normalize(record.get("receipt_number"))

        if block and plot:
            key = ("block_plot", block, plot)
            counts[key] = counts.get(key, 0) + 1

        if invoice:
            key = ("invoice", invoice)
            counts[key] = counts.get(key, 0) + 1

        if receipt:
            key = ("receipt", receipt)
            counts[key] = counts.get(key, 0) + 1

    # Label records whose identifiers occur more than once.
    for index, record in enumerate(records):
        block = normalize(record.get("block_number"))
        plot = normalize(record.get("plot_number"))
        invoice = normalize(record.get("invoice_number"))
        receipt = normalize(record.get("receipt_number"))

        duplicate_labels = []

        if block and plot:
            if counts.get(("block_plot", block, plot), 0) > 1:
                duplicate_labels.append("DUPLICATE BLOCK/PLOT")

        if invoice:
            if counts.get(("invoice", invoice), 0) > 1:
                duplicate_labels.append("DUPLICATE INVOICE")

        if receipt:
            if counts.get(("receipt", receipt), 0) > 1:
                duplicate_labels.append("DUPLICATE RECEIPT")

        if duplicate_labels:
            statuses[index] = " | ".join(duplicate_labels)

    return statuses
def summarize_duplicate_groups(documents):
    """
    Summarize repeated invoice numbers, receipt numbers,
    and Block + Plot + Amount combinations.
    """
    from decimal import Decimal, InvalidOperation

    invoice_groups = {}
    receipt_groups = {}
    bill_groups = {}

    def clean(value):
        if value is None:
            return ""
        return str(value).strip().casefold()

    def amount_key(value):
        if value is None or str(value).strip() == "":
            return None
        try:
            return Decimal(
                str(value).replace(",", "").replace("KES", "").strip()
            ).quantize(Decimal("0.01"))
        except (InvalidOperation, ValueError):
            return None

    for document in documents:
        filename = (
            document.get("file_name")
            or Path(document.get("file_path") or "").name
            or "Unknown file"
        )

        invoice = clean(document.get("invoice_number"))
        receipt = clean(document.get("receipt_number"))
        block = clean(document.get("block_number"))
        plot = clean(document.get("plot_number"))
        amount = amount_key(record_amount(document))

        if invoice:
            invoice_groups.setdefault(invoice, []).append(filename)

        if receipt:
            receipt_groups.setdefault(receipt, []).append(filename)

        if (block and plot and amount is not None
                and str(document.get("classification", "")).casefold() == "block + plot"):
            key = (block, plot, amount)
            bill_groups.setdefault(key, []).append(filename)

    return {
        "invoice_numbers": [
            {
                "number": number,
                "files": files,
                "count": len(files),
            }
            for number, files in invoice_groups.items()
            if len(files) > 1
        ],
        "receipt_numbers": [
            {
                "number": number,
                "files": files,
                "count": len(files),
            }
            for number, files in receipt_groups.items()
            if len(files) > 1
        ],
        "combined_bill_duplicates": [
            {
                "block_number": key[0],
                "plot_number": key[1],
                "amount": str(key[2]),
                "files": files,
                "count": len(files),
            }
            for key, files in bill_groups.items()
            if len(files) > 1
        ],
    }
# ============================================================
# 10. RELIABLE STORAGE FOR LARGE MASTERS (11,000+ PDFs)
#     * every copy goes to <name>.part, is size-checked, then renamed (atomic)
#     * SHA-256 index (SQLite) -> identical files are detected instantly, never copied twice
#     * the index can be synced / verified against the disk at any time
# ============================================================
 
_CHUNK = 1024 * 1024
_INDEX_NAME = ".master_index.sqlite"
 
 
def file_sha256(path):
    sha = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(_CHUNK), b""):
            sha.update(chunk)
    return sha.hexdigest()
 
def _alike_key(path):
    try:
        text = (extract_pdf_text(path) or "").casefold()
    except Exception:
        return None
    text = re.sub(r"--- page \d+ ---", " ", text)
    return re.sub(r"[\W_]+", "", text), re.findall(r"\d+", text)


def documents_alike(a, b):
    """Same document scanned/saved twice (bytes may differ)."""
    if Path(a).suffix.lower() != ".pdf" or Path(b).suffix.lower() != ".pdf":
        return False
    ka, kb = _alike_key(a), _alike_key(b)
    if not ka or not kb or not ka[0] or not kb[0]:
        return False
    if ka[0] == kb[0]:
        return True
    if ka[1] != kb[1]:                  # any different number = not alike
        return False
    matcher = difflib.SequenceMatcher(None, ka[0], kb[0], autojunk=False)
    return matcher.quick_ratio() >= 0.95 and matcher.ratio() >= 0.95

def _is_word_placeholder(path):
    """One-page record generated from a Word/non-PDF parcel list."""
    try:
        return "PARCEL RECORD (from a non-PDF source list)" in (extract_pdf_text(path) or "")
    except Exception:
        return False
    
def remove_alike_numbered_copies(root):
    """Delete X_1.pdf, X_2.pdf ... when alike to X.pdf. Keeps the plain-named file."""
    removed = []
    for current, _dirs, files in os.walk(root):
        if "corrupted" in Path(current).name.casefold():
            continue
        names = set(files)
        for name in sorted(files):
            m = re.fullmatch(r"(.+)_(\d+)(\.[^.]+)", name)
            if not m:
                continue
            base = m.group(1) + m.group(3)
            if base not in names:
                continue
            copy_path, base_path = Path(current) / name, Path(current) / base
            try:
                if (
                    file_sha256(copy_path) == file_sha256(base_path)
                    or documents_alike(copy_path, base_path)
                    or (_is_word_placeholder(copy_path) and not _is_word_placeholder(base_path))
                ):
                    copy_path.unlink()
                    removed.append(str(copy_path))
            except OSError:
                pass
    return removed
def _copy_to_temp(source, temp):
    """Copy to a temporary file, hashing while copying, then verify the size."""
    sha, size = hashlib.sha256(), 0
    with open(source, "rb") as src, open(temp, "wb") as dst:
        for chunk in iter(lambda: src.read(_CHUNK), b""):
            dst.write(chunk)
            sha.update(chunk)
            size += len(chunk)
        dst.flush()
        os.fsync(dst.fileno())
 
    if Path(temp).stat().st_size != size or Path(source).stat().st_size != size:
        raise OSError(f"Copy verification failed for {Path(source).name}")
    shutil.copystat(source, temp)
    return sha.hexdigest(), size
 
 
def safe_copy_file(source, destination):
    """Atomic copy: never leaves a half-written PDF under the final name."""
    source, destination = Path(source), Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    if destination.exists():
        raise FileExistsError(str(destination))
 
    temp = destination.with_name(destination.name + ".part")
    try:
        sha, size = _copy_to_temp(source, temp)
        os.replace(temp, destination)
    except BaseException:
        try:
            temp.unlink()
        except OSError:
            pass
        raise
    return sha, size
 
 
def cleanup_partial_files(root):
    """Remove leftovers from an interrupted copy."""
    removed = 0
    for current, _dirs, files in os.walk(root):
        for name in files:
            if name.endswith(".part"):
                try:
                    os.remove(os.path.join(current, name))
                    removed += 1
                except OSError:
                    pass
    return removed
 
 
def _iter_master_pdfs(root):
    for current, _dirs, files in os.walk(root):
        for name in files:
            if is_supported_file(name):
                yield Path(current) / name
 
 
class MasterIndex:
    """SQLite index of every PDF in a Master: relative path, sha256, size, source batch."""
 
    def __init__(self, master_path):
        self.root = Path(master_path)
        self.root.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.root / _INDEX_NAME), timeout=30)
        self.conn.execute("PRAGMA journal_mode=WAL")
        self.conn.execute(
            "CREATE TABLE IF NOT EXISTS files ("
            "rel_path TEXT PRIMARY KEY, sha256 TEXT, size INTEGER, "
            "source_batch TEXT, added_at TEXT)"
        )
        self.conn.execute(
            "CREATE TABLE IF NOT EXISTS bills ("
            "block TEXT, plot TEXT, amount TEXT, rel_path TEXT, "
            "PRIMARY KEY (block, plot, amount))"
        )
        self.conn.execute("CREATE INDEX IF NOT EXISTS idx_sha ON files(sha256)")
        self.conn.commit()
 
    def __enter__(self):
        return self
 
    def __exit__(self, *exc):
        self.close()
 
    def close(self):
        try:
            self.conn.commit()
            self.conn.close()
        except Exception:
            pass
 
    def commit(self):
        self.conn.commit()
 
    def find_by_hash(self, sha):
        row = self.conn.execute(
            "SELECT rel_path FROM files WHERE sha256=? LIMIT 1", (sha,)
        ).fetchone()
        return row[0] if row else None
 
    def add(self, rel_path, sha, size, source_batch=""):
        self.conn.execute(
            "INSERT OR REPLACE INTO files VALUES (?,?,?,?,?)",
            (rel_path, sha, size, source_batch, datetime.now().isoformat(timespec="seconds")),
        )
 
    def count(self):
        return self.conn.execute("SELECT COUNT(*) FROM files").fetchone()[0]

    def find_bill(self, block, plot, amount):
            row = self.conn.execute(
                "SELECT rel_path FROM bills WHERE block=? AND plot=? AND amount=?",
                (block, plot, amount),
            ).fetchone()
            return row[0] if row else None
    
    def add_bill(self, block, plot, amount, rel_path):
        self.conn.execute(
            "INSERT OR REPLACE INTO bills VALUES (?,?,?,?)",
            (block, plot, amount, rel_path),
        )
 
    def all_rows(self):
        return self.conn.execute("SELECT rel_path, sha256, size FROM files").fetchall()
 
    def sync_with_disk(self):
        """Index PDFs that are on disk but missing from the index; drop rows of deleted files."""
        indexed = {row[0] for row in self.conn.execute("SELECT rel_path FROM files")}
        on_disk, added = set(), 0
    
 
        for path in _iter_master_pdfs(self.root):
            rel = path.relative_to(self.root).as_posix()
            on_disk.add(rel)
            if rel not in indexed:
                self.add(rel, file_sha256(path), path.stat().st_size, "(existing)")
                added += 1
                if added % 200 == 0:
                    self.conn.execute(
                        "DELETE FROM bills WHERE rel_path NOT IN (SELECT rel_path FROM files)"
                    )
                    self.conn.commit()
 
        removed = indexed - on_disk
        for rel in removed:
            self.conn.execute("DELETE FROM files WHERE rel_path=?", (rel,))
        self.conn.commit()
        return added, len(removed)
 
 
def copy_into_master(source_file, destination_file, master_path, index, batch_name=""):
    """
    Copy one PDF into the Master.
    returns ("copied", final_path)  or  ("skipped", path_of_identical_file)
    Identical content anywhere in the Master is skipped; same name but different
    content is kept as name_1.pdf, name_2.pdf ...
    """
    master_path = Path(master_path)
    destination_file = Path(destination_file)
    destination_file.parent.mkdir(parents=True, exist_ok=True)
 
    temp = destination_file.with_name(destination_file.name + ".part")
    try:
        sha, size = _copy_to_temp(source_file, temp)
 
        existing = index.find_by_hash(sha)
        if existing and (master_path / existing).is_file():
            temp.unlink()
            return "skipped", master_path / existing
 
        final, counter = destination_file, 1
        while final.exists():
            if documents_alike(source_file, final):      # alike: keep the existing one
                temp.unlink()
                return "skipped", final
            final = destination_file.with_name(
                f"{destination_file.stem}_{counter}{destination_file.suffix}"
            )
            counter += 1
 
        os.replace(temp, final)
        index.add(final.relative_to(master_path).as_posix(), sha, size, batch_name)
        return "copied", final
    except BaseException:
        try:
            temp.unlink()
        except OSError:
            pass
        raise
def _merge_legacy_master_folder(source_folder, destination_folder):
    """
    Merge a legacy '* only' folder into its normal folder.

    Preserves nested folders and PDF contents.
    Existing files are never overwritten.
    """
    source_folder = Path(source_folder)
    destination_folder = Path(destination_folder)

    destination_folder.mkdir(parents=True, exist_ok=True)

    for source_item in sorted(source_folder.iterdir()):
        destination_item = destination_folder / source_item.name

        if source_item.is_dir():
            if destination_item.exists() and destination_item.is_dir():
                _merge_legacy_master_folder(
                    source_item,
                    destination_item
                )
            elif destination_item.exists():
                raise FileExistsError(
                    f"Cannot merge folder because a file already exists: "
                    f"{destination_item}"
                )
            else:
                shutil.move(
                    str(source_item),
                    str(destination_item)
                )

        else:
            if destination_item.exists():
                destination_item = get_unique_master_filename(
                    destination_folder,
                    source_item.name
                )

            shutil.move(
                str(source_item),
                str(destination_item)
            )

    source_folder.rmdir()
def _batch_bill_keys(batch_path):
    """stored path inside the batch -> (block, plot, amount) for Block + Plot bills."""
    keys = {}
    verification_file = Path(batch_path) / "verification.json"
    if not verification_file.is_file():
        return keys
    try:
        with open(verification_file, "r", encoding="utf-8") as handle:
            data = json.load(handle)
    except Exception:
        return keys

    for doc in data.get("documents", []):
        stored = doc.get("stored_path")
        if not stored or doc.get("classification") != "Block + Plot":
            continue
        block = str(doc.get("block_number") or "").strip().casefold()
        plot = str(doc.get("plot_number") or "").strip().casefold()
        raw = str(doc.get("bill_amount") or "").replace(",", "").replace("KES", "").strip()
        try:
            amount = f"{Decimal(raw).quantize(Decimal('0.01'))}"
        except (InvalidOperation, ValueError):
            continue
        if block and plot:
            keys[stored] = (block, plot, amount)
    return keys
def add_batches_to_master_folder(
    selected_batch_paths,
    master_path,
    progress_callback=None
):
    """
    Copy already-classified PDFs from Separate Batches into Stored Master.

    Preserves the existing folder structure:
        2345/
            2345.pdf
            8.pdf

    Merges matching block folders from different batches.

    Removes legacy '* only' folders from the existing Master.

    Does not re-read PDFs or perform document classification.

    Original Separate Batch files are never moved or deleted.
    SHA-256 duplicate handling remains unchanged.
    """

    master_path = Path(master_path)
    master_path.mkdir(parents=True, exist_ok=True)

    for name in REQUIRED_MASTER_FOLDERS:
        (master_path / name).mkdir(parents=True, exist_ok=True)

    cleanup_partial_files(master_path)

    errors = []
    jobs = []

    # --------------------------------------------------------
    # STEP 1: Remove legacy "only" folders from Stored Master.
    # Preserve their existing folder and PDF contents.
    # --------------------------------------------------------

    legacy_folders = sorted(
        (
            path for path in master_path.rglob("*")
            if path.is_dir()
            and re.fullmatch(
                r"(\d+(?:\.\d+)?)\s+only",
                path.name.strip(),
                flags=re.IGNORECASE
            )
        ),
        key=lambda path: len(path.parts),
        reverse=True
    )

    for old_folder in legacy_folders:
        match = re.fullmatch(
            r"(\d+(?:\.\d+)?)\s+only",
            old_folder.name.strip(),
            flags=re.IGNORECASE
        )

        if not match:
            continue

        block_number = match.group(1)

        new_folder = old_folder.parent / block_number

        try:
            _merge_legacy_master_folder(
                old_folder,
                new_folder
            )

        except Exception as error:
            errors.append(
                f"Legacy folder {old_folder.name}: {error}"
            )

    # STEP 2: Collect PDFs from selected Separate Batches.
    bill_keys = {}

    for batch in selected_batch_paths:
        batch = Path(batch)

        if not batch.is_dir():
            errors.append(f"Batch not found: {batch.name}")
            continue

        bill_keys[batch] = _batch_bill_keys(batch)

        for pdf in _iter_master_pdfs(batch):
            jobs.append((batch, pdf))

    copied = 0
    skipped = 0
    skipped_files = []
    shared_identifier_kept = []
    total = len(jobs)

    # STEP 3: Copy PDFs, skipping duplicates.
    with MasterIndex(master_path) as index:

        index.sync_with_disk()

        for number, (batch, source_file) in enumerate(jobs, start=1):

            try:
                relative = source_file.relative_to(batch)
                key = bill_keys.get(batch, {}).get(relative.as_posix())
                existing_bill = index.find_bill(*key) if key else None

                if existing_bill and (master_path / existing_bill).is_file():
                    # Same Block + Plot + Amount. Is it byte-identical or not?
                    exact = (
                        index.find_by_hash(file_sha256(source_file))
                        == existing_bill
                    )
                    skipped += 1
                    skipped_files.append({
                        "file_name": source_file.name,
                        "batch": batch.name,
                        "source": str(source_file),
                        "identical_to": existing_bill,
                        "duplicate_type": (
                            "Exact duplicate" if exact else "Same bill details"
                        ),
                        "reason": (
                            "Identical file content (SHA-256)" if exact
                            else "Same Block + Plot + Amount (file content differs)"
                        ),
                    })
                else:
                    intended = master_path / relative
                    outcome, final_path = copy_into_master(
                        source_file,
                        intended,
                        master_path,
                        index,
                        batch.name
                    )
                    final_rel = final_path.relative_to(master_path).as_posix()

                    if outcome == "copied":
                        copied += 1
                        # Same location/identifier already used by a
                        # DIFFERENT file -> kept as name_1.pdf, not a duplicate.
                        if final_path.name != intended.name:
                            shared_identifier_kept.append({
                                "file_name": source_file.name,
                                "batch": batch.name,
                                "saved_as": final_rel,
                                "reason": (
                                    "Shares a name/parcel identifier with an "
                                    "existing PDF but the content is different"
                                ),
                            })
                    else:
                        skipped += 1
                        skipped_files.append({
                            "file_name": source_file.name,
                            "batch": batch.name,
                            "source": str(source_file),
                            "identical_to": final_rel,
                            "duplicate_type": "Exact duplicate",
                            "reason": "Identical file content (SHA-256)",
                        })

                    if key:
                        index.add_bill(*key, final_rel)

            except Exception as error:
                errors.append(f"{source_file.name}: {error}")

            if number % 200 == 0:
                index.commit()

            if progress_callback:
                progress_callback(number, total)

        index.commit()

    return {
        "success": True,
        "total_checked": total,
        "new_copied": copied,
        "copied_files": copied,            # kept for existing code
        "skipped_identical": skipped,
        "skipped_files": skipped_files,
        "shared_identifier_kept": shared_identifier_kept,
        "errors": errors,
        "error_count": len(errors),
        "total_seen": total,               # kept for existing code
    }
 
def verify_master(master_path, deep=False):
    """
    Compare the Master with its index.
    deep=False : files exist and sizes match (fast)
    deep=True  : also re-hash every file (slow, detects silent corruption)
    """
    master = Path(master_path)
    report = {"checked": 0, "missing": [], "changed": [], "unindexed": []}
 
    with MasterIndex(master) as index:
        indexed = set()
        for rel, sha, size in index.all_rows():
            indexed.add(rel)
            report["checked"] += 1
            path = master / rel
            if not path.is_file():
                report["missing"].append(rel)
            elif path.stat().st_size != size:
                report["changed"].append(rel)
            elif deep and file_sha256(path) != sha:
                report["changed"].append(rel)
 
        for path in _iter_master_pdfs(master):
            rel = path.relative_to(master).as_posix()
            if rel not in indexed:
                report["unindexed"].append(rel)
    return report
 
 
def rebuild_master_index(master_path):
    with MasterIndex(master_path) as index:
        return index.sync_with_disk()
 
 
def master_index_count(master_path):
    """Fast PDF count for a Master (None when no index exists yet)."""
    if not (Path(master_path) / _INDEX_NAME).is_file():
        return None
    with MasterIndex(master_path) as index:
        return index.count()
# ============================================================
# 7. MASTER FOLDER VIEW (natural order 1,2,3...10) + PRINT HELPERS
# ============================================================

def natural_key(value):
    return [int(t) if t.isdigit() else t.casefold() for t in re.split(r"(\d+)", str(value))]


def _folder_rank(name):
    low = name.casefold()
    if re.fullmatch(r"\d+(?:\.\d+)?", low):
        return 0                       # block folders first: 1, 2, ... 136 ...
    if low.endswith(" only"):
        return 1
    return {"invoices": 2, "receipts": 3, "unidentified - review": 4,
            "corrupted files": 5}.get(low, 2)


def build_master_tree(master_folder):
    """
    Nested dict for the page:
      folder: {"type","name","path","count","folders":[...],"files":[...]}
      file:   {"type":"file","name","label","path"}      (path uses '/' and is relative to master)
    """
    root = Path(master_folder)

    def walk(folder):
        rel = folder.relative_to(root).as_posix() if folder != root else ""
        subfolders = sorted(
            (p for p in folder.iterdir() if p.is_dir()),
            key=lambda p: (_folder_rank(p.name), natural_key(p.name)),
        )
        files = sorted(
            (p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"),
            key=lambda p: natural_key(p.stem),
        )
        node = {
            "type": "folder", "name": folder.name, "path": "" if folder == root else rel,
            "folders": [walk(p) for p in subfolders],
            "files": [{"type": "file", "name": p.name, "label": p.stem,
                       "path": p.relative_to(root).as_posix()} for p in files],
        }
        node["count"] = len(node["files"]) + sum(f["count"] for f in node["folders"])
        return node

    return walk(root)


def safe_master_path(master_folder, relative_path):
    """Resolve a user-supplied relative path and refuse anything outside the master folder."""
    root = Path(master_folder).resolve()
    target = (root / relative_path).resolve()
    if root != target and root not in target.parents:
        raise ValueError("Path is outside the master folder.")
    return target



# ============================================================
# 11. FOLDER HELPERS
# ============================================================
 
def sorted_pdfs(folder, pdf_only=False):
    """Documents of one folder in natural order: 1, 2, 3 ... 10."""
    folder = Path(folder)
    try:
        files = [
            p for p in folder.iterdir()
            if p.is_file() and (
                p.suffix.lower() == ".pdf" if pdf_only else is_supported_file(p)
            )
        ]
    except OSError:
        return []
    return sorted(files, key=lambda p: natural_key(p.stem))
 
 
def list_pdf_folders(root):
    """[{rel, pdfs}] for every folder under root (pdfs = PDFs directly inside)."""
    root = Path(root)
    folders = []
    for current, dirs, files in os.walk(root):
        dirs[:] = [d for d in dirs if d.lower() != "viewer_review"]
        rel = Path(current).relative_to(root).as_posix()
        rel = "" if rel == "." else rel
        folders.append({
            "rel": rel,
            "pdfs": sum(1 for f in files if is_supported_file(f)),
        })
    folders.sort(key=lambda f: (
        folder_rank(f["rel"].split("/")[0]) if f["rel"] else -1,
        natural_key(f["rel"]),
    ))
    return folders
 
 
def merge_folder_pdfs(folder_path):
    """All PDFs of one folder (plot 1, 2, 3 ... order) as ONE PDF (bytes), for printing."""
    files = sorted_pdfs(folder_path, pdf_only=True)
    merged = pymupdf.open()
    pages = 0
    for pdf_file in files:
        try:
            with pymupdf.open(str(pdf_file)) as src:
                merged.insert_pdf(src)
                pages += len(src)
        except Exception as error:
            print(f"Skipped {pdf_file.name} while merging: {error}")
    if pages == 0:
        merged.close()
        raise ValueError("No printable PDFs in this folder.")
    data = merged.tobytes()
    merged.close()
    return data
 
def debug_pdf_detection(pdf_path):
    """Show what the reader sees and what is detected."""
    pdf_path = Path(pdf_path)
    doc = read_pdf_document(pdf_path)
    text, variants = doc["text"], doc["variants"]
 
    block = detect_block_number(text)
    plot = detect_plot_number(text)
    filename_block, filename_plot = detect_block_plot_from_filename(pdf_path)
    block = block or filename_block
    plot = plot or filename_plot
 
    invoice = detect_invoice_number(variants)
    receipt = detect_receipt_number(variants)
    doc_type = detect_document_type(text, invoice, receipt)
 
    print("\n" + "=" * 60)
    print("FILE:", pdf_path.name, "| image based:", doc["image_based"],
          "| reads:", len(variants))
    print(text[:2500] if text else "[NO TEXT EXTRACTED]")
    print("\nBlock:", block, "| Plot:", plot)
    print("Invoice:", invoice, "| Receipt:", receipt, "| Type:", doc_type)
    print("Amount:", read_total_amount(variants, doc_type, doc["crop_amounts"]))
    print("Health:", check_pdf_health(pdf_path))
    print("=" * 60)

if __name__ == "__main__":
    debug_pdf_detection(
        r"C:\Users\PC\ParcelWebsite\PARCEL_DOCUMENT_SYSTEM\SEPARATE BATCHES\east\12422\326.pdf"
    )
