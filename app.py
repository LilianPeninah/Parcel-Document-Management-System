import streamlit as st
from pathlib import Path
import shutil
import pandas as pd
import re
import hashlib
import pymupdf
import zipfile
import sqlite3
from datetime import datetime
import json
import filecmp
import csv
from docx import Document
from openpyxl import load_workbook
import subprocess
import tempfile

import pytesseract
from PIL import Image
import xlrd
import socket
import ctypes
from ctypes import wintypes
import html as html_lib
import os
import mimetypes
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import quote, unquote, urlsplit
from decimal import Decimal, InvalidOperation
# ============================================================
# PARCEL DOCUMENT MANAGEMENT SYSTEM
# STEP 1–3
# ============================================================

st.set_page_config(
    page_title="Parcel Document Management System",
    page_icon="📁",
    layout="wide"
)
from pdf_processor import (
    REQUIRED_MASTER_FOLDERS,
    SUPPORTED_EXTENSIONS,
    add_batches_to_master_folder,
    classify_documents,
    configure_cache,
    duplicate_statuses,
    folder_rank,
    documents_alike,
    remove_alike_numbered_copies,
    identify_document_information,
    is_supported_file,
    list_pdf_folders,
    master_index_count,
    merge_folder_pdfs,
    natural_key,
    normalize_identifier,
    plan_duplicate_deletions,
    process_pdfs,
    rebuild_master_index,
    record_amount,
    check_pdf_health,
    file_sha256,
    safe_copy_file,
    sorted_pdfs,
    summarize_duplicate_groups,
    verify_master,
)

# ============================================================
# SYSTEM FOLDERS
# ============================================================

BASE_FOLDER = Path(__file__).resolve().parent / "PARCEL_DOCUMENT_SYSTEM"
 
MASTERS_FOLDER = BASE_FOLDER / "MASTERS"
SEPARATE_BATCHES_FOLDER = BASE_FOLDER / "SEPARATE BATCHES"
CORRUPTED_FOLDER = BASE_FOLDER / "CORRUPTED FILES"
 
MASTERS_FOLDER.mkdir(parents=True, exist_ok=True)
SEPARATE_BATCHES_FOLDER.mkdir(parents=True, exist_ok=True)
CORRUPTED_FOLDER.mkdir(parents=True, exist_ok=True)
 
# OCR results are cached here, so re-processing thousands of PDFs is fast.
configure_cache(BASE_FOLDER / "read_cache.sqlite")
 
TREE_LIMIT = 300   # folders with more PDFs than this use the fast folder browser

def read_non_pdf_file(file_path):
    """
    Read supported non-PDF files without changing
    the existing PDF processing pipeline.

    Supported:
        TXT, CSV
        DOCX, DOC
        XLSX, XLSM, XLS
        PNG, JPG, JPEG, TIFF, BMP, WEBP
    """

    file_path = Path(file_path)
    extension = file_path.suffix.lower()

    try:

        # ----------------------------------------------------
        # TEXT FILES
        # ----------------------------------------------------

        if extension == ".txt":

            return file_path.read_text(
                encoding="utf-8",
                errors="replace"
            )

        # ----------------------------------------------------
        # CSV FILES
        # ----------------------------------------------------

        elif extension == ".csv":

            with open(
                file_path,
                "r",
                encoding="utf-8-sig",
                errors="replace",
                newline=""
            ) as file:

                return "\n".join(
                    " | ".join(row)
                    for row in csv.reader(file)
                )

        # ----------------------------------------------------
        # MODERN WORD DOCUMENTS
        # ----------------------------------------------------

        elif extension == ".docx":

            document = Document(str(file_path))

            paragraphs = [
                paragraph.text
                for paragraph in document.paragraphs
                if paragraph.text.strip()
            ]

            for table in document.tables:

                for row in table.rows:

                    paragraphs.append(
                        " | ".join(
                            cell.text
                            for cell in row.cells
                        )
                    )

            return "\n".join(paragraphs)

        # ----------------------------------------------------
        # LEGACY WORD DOCUMENTS (.DOC)
        # Requires LibreOffice
        # ----------------------------------------------------

        elif extension == ".doc":

            soffice = shutil.which("soffice")

            if not soffice:
                possible_paths = [
                    Path(
                        r"C:\Program Files\LibreOffice\program\soffice.exe"
                    ),
                    Path(
                        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"
                    ),
                ]

                soffice = next(
                    (
                        str(path)
                        for path in possible_paths
                        if path.is_file()
                    ),
                    None
                )

            if not soffice:
                return {
                    "error": (
                        "LibreOffice was not found. "
                        "Install LibreOffice to read legacy DOC files."
                    )
                }

            with tempfile.TemporaryDirectory() as temp_dir:

                subprocess.run(
                    [
                        soffice,
                        "--headless",
                        "--convert-to",
                        "txt:Text",
                        "--outdir",
                        temp_dir,
                        str(file_path),
                    ],
                    check=True,
                    capture_output=True,
                    text=True,
                    timeout=120
                )

                converted_file = (
                    Path(temp_dir) /
                    f"{file_path.stem}.txt"
                )

                if not converted_file.is_file():
                    return {
                        "error": "DOC conversion did not produce a text file."
                    }

                return converted_file.read_text(
                    encoding="utf-8",
                    errors="replace"
                )

        # ----------------------------------------------------
        # MODERN EXCEL WORKBOOKS
        # ----------------------------------------------------

        elif extension in (".xlsx", ".xlsm"):

            workbook = load_workbook(
                file_path,
                read_only=True,
                data_only=True
            )

            content = []

            for sheet in workbook.worksheets:

                content.append(
                    f"\nSHEET: {sheet.title}"
                )

                for row in sheet.iter_rows(values_only=True):

                    values = [
                        str(value)
                        for value in row
                        if value is not None
                    ]

                    if values:
                        content.append(
                            " | ".join(values)
                        )

            workbook.close()

            return "\n".join(content)

        # ----------------------------------------------------
        # LEGACY EXCEL WORKBOOKS (.XLS)
        # ----------------------------------------------------

        elif extension == ".xls":

            workbook = xlrd.open_workbook(
                str(file_path)
            )

            content = []

            for sheet in workbook.sheets():

                content.append(
                    f"\nSHEET: {sheet.name}"
                )

                for row_number in range(sheet.nrows):

                    values = [
                        str(value)
                        for value in sheet.row_values(row_number)
                        if value != ""
                    ]

                    if values:
                        content.append(
                            " | ".join(values)
                        )

            return "\n".join(content)

        # ----------------------------------------------------
        # IMAGE OCR
        # ----------------------------------------------------

        elif extension in (
            ".png",
            ".jpg",
            ".jpeg",
            ".tif",
            ".tiff",
            ".bmp",
            ".webp"
        ):

            pytesseract.pytesseract.tesseract_cmd = (
                r"C:\Program Files\Tesseract-OCR\tesseract.exe"
            )

            content = []

            with Image.open(file_path) as image:

                frame_count = getattr(
                    image,
                    "n_frames",
                    1
                )

                for frame_number in range(frame_count):

                    image.seek(frame_number)

                    frame = image.convert("RGB")

                    extracted_text = (
                        pytesseract.image_to_string(
                            frame,
                            lang="eng",
                            config="--oem 3 --psm 6"
                        )
                    )

                    if extracted_text.strip():

                        if frame_count > 1:
                            content.append(
                                f"\nIMAGE PAGE {frame_number + 1}"
                            )

                        content.append(
                            extracted_text.strip()
                        )

            return "\n".join(content)

        # ----------------------------------------------------
        # UNSUPPORTED FILE
        # ----------------------------------------------------

        else:

            return None

    except Exception as error:

        return {
            "error": str(error)
        }

# ============================================================
# MULTI-PARCEL NON-PDF FILES (Word table of parcels, etc.)
# One entry per parcel -> grouped in Block folders like PDFs
# ============================================================

MULTI_PARCEL_EXTENSIONS = {".docx", ".doc", ".txt", ".csv", ".xlsx", ".xlsm", ".xls"}
STAGING_FOLDER = BASE_FOLDER / "_NONPDF_STAGING"
STAGED_ORIGIN = {}          # staged placeholder path -> original source file

_PAGE_NOISE_RE = re.compile(r"\b\d{4}_\d{5,7}\b")          # e.g. 2020_337788
_PARCEL_RE = re.compile(
    r"(?<![\w/.])(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\s*/\s*\d+)*)(?![\w/])"
)


def extract_parcel_entries(text):
    """[(block, plot), ...] in order, no repeats. Needs a BLOCK header and 3+ parcels."""
    if not text or not re.search(r"\bBLOCK", text, re.IGNORECASE):
        return []
    cleaned = _PAGE_NOISE_RE.sub(" ", str(text))
    cleaned = re.sub(r"\bBLOCK", " ", cleaned, flags=re.IGNORECASE)

    entries, seen = [], set()
    for m in _PARCEL_RE.finditer(cleaned):
        block = m.group(1).strip()
        plot = re.sub(r"\s*/\s*", "/", m.group(2).strip())
        key = (block.casefold(), plot.casefold())
        if key not in seen:
            seen.add(key)
            entries.append((block, plot))
    return entries if len(entries) >= 3 else []


def stage_parcel_file(origin, block, plot, number):
    """One-page PDF for one parcel (copied into the batch like any other PDF)."""
    origin = Path(origin)
    tag = hashlib.md5(str(origin.resolve()).encode()).hexdigest()[:8]
    folder = STAGING_FOLDER / tag
    folder.mkdir(parents=True, exist_ok=True)

    staged = folder / f"{tag}_parcel_{number}.pdf"
    if not staged.exists():
        doc = pymupdf.open()
        page = doc.new_page()
        page.insert_text((72, 100), "PARCEL RECORD (from a non-PDF source list)", fontsize=14)
        page.insert_text((72, 140), f"Parcel Number: {block}/{plot}", fontsize=18)
        page.insert_text((72, 180), f"Block: {block}     Plot: {plot}", fontsize=12)
        page.insert_text(
            (72, 210),
            "Generated from a non-PDF document that lists this parcel.",
            fontsize=10,
        )
        doc.save(str(staged))
        doc.close()
    return staged

# ============================================================
# LOCAL PDF SERVER - OPEN / PRINT PDFs IN CHROME
#   /<path>.pdf                  one PDF
#   /__merge__/<folder>          every PDF of a folder as ONE PDF (plot 1, 2, 3 ... order)
#   /__print__/<file-or-folder>  page that loads the PDF and opens the print dialog
# NOTE: the server thread survives Streamlit reruns. After editing this class,
#       stop Streamlit (Ctrl+C) and start it again.
# ============================================================
 
PDF_ROOT = BASE_FOLDER.resolve()
PDF_SERVER_PORT = 8765
 
 
class LocalPDFHandler(BaseHTTPRequestHandler):
 
    def _inside_root(self, path):
        return path == PDF_ROOT or PDF_ROOT in path.parents
 
    def _send_bytes(self, data, content_type):
        try:
            self.send_response(200)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Disposition", "inline")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
        except (BrokenPipeError, ConnectionResetError):
            pass
 
    def do_GET(self):
        relative_path = unquote(urlsplit(self.path).path).lstrip("/")
 
        # ---- folder merged into one PDF ---------------------------------
        if relative_path.startswith("__merge__/"):
            folder = (PDF_ROOT / relative_path[len("__merge__/"):]).resolve()
            if not self._inside_root(folder) or not folder.is_dir():
                self.send_error(404, "Folder not found")
                return
            try:
                data = merge_folder_pdfs(folder)
            except Exception:
                self.send_error(404, "No printable PDFs in this folder")
                return
            self._send_bytes(data, "application/pdf")
            return
 
        # ---- print page ---------------------------------------------------
        if relative_path.startswith("__print__/"):
            rel = relative_path[len("__print__/"):]
            target = (PDF_ROOT / rel).resolve()
            if not self._inside_root(target):
                self.send_error(404, "Not found")
                return
            if target.is_dir():
                src = "/__merge__/" + quote(rel, safe="/")
            elif target.is_file() and target.suffix.lower() == ".pdf":
                src = "/" + quote(rel, safe="/")
            else:
                self.send_error(404, "Not found")
                return
            page = (
                "<!doctype html><meta charset='utf-8'><title>Print</title>"
                "<style>html,body,iframe{margin:0;width:100%;height:100%;border:0}</style>"
                f"<iframe id='f' src='{html_lib.escape(src, quote=True)}'></iframe>"
                "<script>var f=document.getElementById('f');"
                "f.onload=function(){setTimeout(function(){"
                "try{f.contentWindow.focus();f.contentWindow.print();}"
                "catch(e){window.print();}},600);};</script>"
            )
            self._send_bytes(page.encode("utf-8"), "text/html; charset=utf-8")
            return
 
        # ---- single document ---------------------------------------------
        pdf_path = (PDF_ROOT / relative_path).resolve()
        if (
            not self._inside_root(pdf_path)
            or not pdf_path.is_file()
            or not is_supported_file(pdf_path)
        ):
            self.send_error(404, "File not found")
            return

        content_type = mimetypes.guess_type(pdf_path.name)[0] or "application/octet-stream"
        try:
            with pdf_path.open("rb") as pdf:
                self.send_response(200)
                self.send_header("Content-Type", content_type)
                self.send_header("Content-Disposition", "inline")
                self.send_header("Content-Length", str(pdf_path.stat().st_size))
                self.end_headers()
                while True:
                    chunk = pdf.read(64 * 1024)
                    if not chunk:
                        break
                    self.wfile.write(chunk)
        except (BrokenPipeError, ConnectionResetError):
            pass
 
    def log_message(self, format, *args):
        pass
 
 
def start_local_pdf_server():
    try:
        server = ThreadingHTTPServer(("127.0.0.1", PDF_SERVER_PORT), LocalPDFHandler)
        server.daemon_threads = True
        threading.Thread(target=server.serve_forever, daemon=True).start()
    except OSError:
        # Already running after a Streamlit rerun.
        pass
 
 
start_local_pdf_server()
 
 
def pdf_url(path, prefix=""):
    """URL of a PDF/folder on the local PDF server (prefix: '', '__print__/', '__merge__/')."""
    relative = Path(path).resolve().relative_to(PDF_ROOT).as_posix()
    return f"http://127.0.0.1:{PDF_SERVER_PORT}/{prefix}{quote(relative, safe='/')}"

NO_PRINT_FOLDERS = {"corrupted files", "unidentified - review"}


def print_allowed(path):
    """False for non-PDFs and anything in Corrupted Files / Unidentified - Review."""
    path = Path(path)
    if path.is_file() and path.suffix.lower() != ".pdf":
        return False
    try:
        parts = path.resolve().relative_to(PDF_ROOT).parts
    except ValueError:
        return True
    return not any(p.casefold() in NO_PRINT_FOLDERS for p in parts)
# ============================================================
# COUNTING / LISTING  (cached: Streamlit reruns the script on every click,
# and walking 11,000 files each time would make the app crawl)
# ============================================================
 
def _storage_version():
    return st.session_state.get("storage_version", 0) + get_job_registry()["version"]
 
 
def bump_storage_version():
    """Call after anything that adds / removes / renames files."""
    st.session_state["storage_version"] = _storage_version() + 1
 
 
@st.cache_data(ttl=300, show_spinner=False)
def _cached_pdf_count(folder, version):
    """Count stored PDF files only."""
    return sum(
        1
        for current, _dirs, files in os.walk(folder)
        for name in files
        if Path(name).suffix.lower() == ".pdf"
        and is_supported_file(name)
    )


@st.cache_data(ttl=300, show_spinner=False)
def _cached_non_pdf_count(folder, version):
    """Count all supported non-PDF documents."""
    return sum(
        1
        for current, _dirs, files in os.walk(folder)
        for name in files
        if Path(name).suffix.lower() != ".pdf"
        and is_supported_file(name)
    )


@st.cache_data(ttl=300, show_spinner=False)
def _cached_supported_document_count(folder, version):
    """Count all supported documents."""
    return sum(
        1
        for current, _dirs, files in os.walk(folder)
        for name in files
        if is_supported_file(name)
    )
    
 
 
@st.cache_data(ttl=300, show_spinner=False)
def _cached_folder_listing(folder, version):
    return list_pdf_folders(folder)
 
 
def count_stored_pdfs(folder_path):
    """PDFs inside a stored folder (recursive, cached)."""
    folder_path = Path(folder_path)
    if not folder_path.exists():
        return 0
    return _cached_pdf_count(str(folder_path), _storage_version())
 
def count_stored_non_pdfs(folder_path):
    folder_path = Path(folder_path)
    if not folder_path.exists():
        return 0
    return _cached_non_pdf_count(
        str(folder_path), _storage_version()
    )


def count_stored_documents(folder_path):
    folder_path = Path(folder_path)
    if not folder_path.exists():
        return 0
    return _cached_supported_document_count(
        str(folder_path), _storage_version()
    )
 
def make_progress(label):
    bar = st.progress(0.0, text=label)
 
    def update(index, total, *_unused):
        bar.progress(min(index / max(total, 1), 1.0), text=f"{label} {index}/{total}")
 
    return bar, update
 
 
def clean_folder_name(name):
    """Letters, digits, space, - _ . only (no path tricks)."""
    cleaned = "".join(c for c in str(name) if c.isalnum() or c in (" ", "-", "_", ".")).strip()
    return cleaned.strip(".")

# ============================================================
# PHASE 2 — STEP 5
# CONNECT PDF PROCESSING
# ============================================================




def phase_2_step_5_process_pdfs(pdf_files, progress_callback=None):
    """Step 5: open and read the selected PDF files (corrupted ones are detected here)."""
    return process_pdfs(pdf_files, progress_callback)
def phase_2_step_5_process_all_files(
    pdf_files,
    non_pdf_files,
    progress_callback=None
):
    """
    Step 5: Process PDFs using the existing PDF processor
    and extract text from supported non-PDF files.

    Both are returned in the same document structure
    for identification and classification.
    """

    # --------------------------------------------------------
    # PROCESS PDF FILES USING THE EXISTING PIPELINE
    # --------------------------------------------------------

    processed_pdfs, corrupted_files = process_pdfs(
        pdf_files,
        progress_callback
    )

    # Start with the documents already extracted from PDFs.
    processed_documents = list(processed_pdfs)

    non_pdf_errors = []

    # --------------------------------------------------------
    # PROCESS NON-PDF FILES
    # --------------------------------------------------------

    for file_path in non_pdf_files:

        file_path = Path(file_path)

        try:

            extracted_text = read_non_pdf_file(file_path)

            # Reader returned an error.
            if isinstance(extracted_text, dict):

                non_pdf_errors.append({
                    "file_name": file_path.name,
                    "source": str(file_path),
                    "error": extracted_text.get(
                        "error",
                        "Unable to read file."
                    )
                })

                continue

            # Unsupported file or no result.
            if extracted_text is None:

                non_pdf_errors.append({
                    "file_name": file_path.name,
                    "source": str(file_path),
                    "error": "Unsupported file format."
                })

                continue
            if file_path.suffix.lower() in MULTI_PARCEL_EXTENSIONS:
                parcels = extract_parcel_entries(extracted_text)
                if parcels:
                    for number, (block, plot) in enumerate(parcels, start=1):
                        staged = stage_parcel_file(file_path, block, plot, number)
                        parcel_text = f"Parcel Number: {block}/{plot}"
                        processed_documents.append({
                            "file_path": str(staged),
                            "file_name": staged.name,
                            "text": parcel_text,
                            "variants": [parcel_text],
                            "crop_amounts": None,
                        })
                        STAGED_ORIGIN[str(staged.resolve())] = str(file_path.resolve())
                    continue
            # ------------------------------------------------
            # NORMALIZE NON-PDF DOCUMENT
            # ------------------------------------------------

            processed_documents.append({
                "file_path": str(file_path),
                "file_name": file_path.name,
                "text": extracted_text,
                "variants": [extracted_text],
                "crop_amounts": None,
            })

        except Exception as error:

            non_pdf_errors.append({
                "file_name": file_path.name,
                "source": str(file_path),
                "error": str(error)
            })

    return (
        processed_documents,
        corrupted_files,
        non_pdf_errors
    )

 
def phase_2_step_6_identify_documents(processed_pdfs):
    """Step 6: identify information from the text extracted in Step 5."""
    return identify_document_information(processed_pdfs)
 
 
def phase_2_step_7_classify_documents(identified_documents, corrupted_files=None):
    """Step 7: classify each processed PDF."""
    return classify_documents(identified_documents, corrupted_files)



def phase_2_step_9_organize_pdfs(classified_documents, destination_folder):
    """Copy PDFs into their correct folders without deleting sources."""
 
    destination = Path(destination_folder)
    destination.mkdir(parents=True, exist_ok=True)
 
    for folder_name in REQUIRED_MASTER_FOLDERS:
        (destination / folder_name).mkdir(parents=True, exist_ok=True)
 
    
    copied_files, skipped_files, errors = [], [], []
    seen_bills = {}     # (block, plot, amount) -> path of the copy that was kept
    def clean_identifier(value):
        if value is None:
            return ""
        value = str(value).strip()
        if value.lower() in {"", "none", "null", "nan", "unknown", "not found"}:
            return ""
        return value
 
    def safe_filename(value):
        invalid = '<>:"/\\|?*'
        result = "".join(
            "_" if char in invalid or ord(char) < 32 else char for char in str(value)
        ).strip().rstrip(".")
        return result or "Unnamed"
  # Block + Plot of every real (non-Word) document in this run
    real_parcels = set()
    for d in classified_documents:
        fp = d.get("file_path")
        if (
            d.get("classification") == "Block + Plot"
            and fp
            and str(Path(fp).resolve()) not in STAGED_ORIGIN
        ):
            b = clean_identifier(d.get("block_number"))
            p = clean_identifier(d.get("plot_number"))
            if b and p:
                real_parcels.add((b.casefold(), p.casefold()))
    staged_seen = set()
    for document in classified_documents:
        file_path = document.get("file_path")
        original_name = document.get("file_name") or "Unknown.pdf"

        if not file_path:
            errors.append({"file_name": original_name, "error": "Source file path is missing."})
            continue

        source = Path(file_path)

        if not source.is_file() or source.suffix.lower() not in SUPPORTED_EXTENSIONS:
            errors.append({"file_name": original_name, "error": "Source file is missing or unsupported."})
            continue

        original_name = source.name
        ext = source.suffix.lower()          # keep the real extension

        classification = str(
            document.get("classification") or document.get("document_type") or "Unidentified"
        ).strip()

        block = clean_identifier(document.get("block_number"))
        plot = clean_identifier(document.get("plot_number"))
        invoice = clean_identifier(document.get("invoice_number"))
        receipt = clean_identifier(document.get("receipt_number"))

        # Choose the folder and filename. Invoices / receipts are saved by their own number.
        if classification == "Corrupted PDF":
            target_folder = destination / "Corrupted Files"
            counter = 1
            while (target_folder / f"Corrupted File {counter}{ext}").exists():
                counter += 1
            preferred_name = f"Corrupted File {counter}{ext}"

        elif classification == "Invoice":
            target_folder = destination / "Invoices"
            preferred_name = f"{safe_filename(invoice)}{ext}" if invoice else original_name

        elif classification == "Receipt":
            target_folder = destination / "Receipts"
            preferred_name = f"{safe_filename(receipt)}{ext}" if receipt else original_name

        elif classification == "Block + Plot" and block and plot:
            target_folder = destination / safe_filename(block)
            preferred_name = f"{safe_filename(plot)}{ext}"
            
        elif classification == "Block only" and block:
            target_folder = destination / safe_filename(block)
            preferred_name = f"{safe_filename(block)}{ext}"

        else:
            target_folder = destination / "Unidentified - Review"
            preferred_name = original_name

        # Block + Plot + Amount key (all three must be present)
        bill_key = None
        if classification == "Block + Plot" and block and plot:
            amount_value = record_amount(document)
            if amount_value:
                try:
                    bill_key = (
                        block.casefold(),
                        plot.casefold(),
                        Decimal(
                            str(amount_value).replace(",", "").replace("KES", "").strip()
                        ).quantize(Decimal("0.01")),
                    )
                except (InvalidOperation, ValueError):
                    bill_key = None
        # Word-list parcel with the same Block + Plot as a real PDF
        # (or as an earlier Word list) -> duplicate, skip it
        if (
            classification == "Block + Plot" and block and plot
            and str(source.resolve()) in STAGED_ORIGIN
        ):
            parcel_key = (block.casefold(), plot.casefold())
            if parcel_key in real_parcels or parcel_key in staged_seen:
                skipped_files.append({
                    "file_name": original_name,
                    "source": str(source),
                    "identical_to": f"{block}/{plot}",
                    "classification": classification,
                    "reason": "Same Block + Plot already present (PDF or another list)",
                })
                continue
            staged_seen.add(parcel_key)
        try:
            target_folder.mkdir(parents=True, exist_ok=True)

            # Same Block + Plot + Amount already kept -> skip, do not copy
            if bill_key and bill_key in seen_bills:
                skipped_files.append({
                    "file_name": original_name,
                    "source": str(source),
                    "identical_to": seen_bills[bill_key],
                    "classification": classification,
                    "reason": "Same Block + Plot + Amount",
                })
                continue

            if classification == "Corrupted PDF":
                destination_file, identical = target_folder / preferred_name, False
            else:
                destination_file, identical = resolve_destination(
                    target_folder, preferred_name, source
                )

            if identical:
                skipped_files.append({
                    "file_name": original_name,
                    "source": str(source),
                    "identical_to": str(destination_file),
                    "classification": classification,
                    "reason": "Identical file",
                })
                continue

            safe_copy_file(source, destination_file)

            if bill_key:
                seen_bills[bill_key] = str(destination_file)

            copied_files.append({
                "file_name": original_name,
                "source": str(source),
                "destination": str(destination_file),
                "classification": classification,
                "block_number": block,
                "plot_number": plot,
                "invoice_number": invoice,
                "receipt_number": receipt,
                "bill_amount": record_amount(document) or None,
            })

        except Exception as error:
            errors.append({"file_name": original_name, "error": str(error)})

    copied_counts = {}
    for item in copied_files:
        kind = item["classification"]
        copied_counts[kind] = copied_counts.get(kind, 0) + 1

    return {
        "copied_files": copied_files,
        "skipped_files": skipped_files,
        "errors": errors,
        "total_copied": len(copied_files),
        "total_skipped": len(skipped_files),
        "total_errors": len(errors),
        "duplicates": [],
        "total_duplicates": 0,
        "folder_status": {
            "Invoices": copied_counts.get("Invoice", 0),
            "Receipts": copied_counts.get("Receipt", 0),
            "Block documents": (
                copied_counts.get("Block + Plot", 0) + copied_counts.get("Block only", 0)
            ),
        },
    }
 
def phase_2_remove_duplicate_destination_copies(
    classified_documents,
    organization_result
):
    """Count identical PDFs as skipped. Never delete destination files."""

    skipped_files = organization_result.get("skipped_files", [])

    organization_result["total_duplicate_skipped"] = len(skipped_files)
    organization_result["duplicate_files_skipped"] = skipped_files

    return len(skipped_files)

    def make_key(document, classification):
        if classification == "Block + Plot":
            block = normalize_identifier(document.get("block_number"))
            plot = normalize_identifier(document.get("plot_number"))
            amount = record_amount(document)

            if not block or not plot or not amount:
                return None

            return ("Block + Plot", block, plot, str(amount))

        if classification == "Invoice":
            number = normalize_identifier(document.get("invoice_number"))
            return ("Invoice", number) if number else None

        if classification == "Receipt":
            number = normalize_identifier(document.get("receipt_number"))
            return ("Receipt", number) if number else None

        return None

    for copied in copied_files:
        destination = Path(copied["destination"])

        if not destination.is_file():
            continue

        source = copied.get("source")
        document = documents_by_source.get(
            str(Path(source).resolve()), {}
        ) if source else {}

        classification = (
            copied.get("classification")
            or document.get("classification")
        )

        if classification not in {
            "Block + Plot", "Invoice", "Receipt"
        }:
            continue

        healthy, reason = check_pdf_health(destination)

        if not healthy:
            continue

        key = make_key(document, classification)

        if key is None:
            continue

        try:
            content_hash = file_sha256(destination)
        except (OSError, IOError):
            continue

        if key not in seen:
            seen[key] = {
                "path": destination,
                "hash": content_hash,
            }
            continue

        original = seen[key]

        if content_hash == original["hash"]:
            try:
                destination.unlink()

                deleted_destinations.add(
                    str(destination.resolve())
                )

                deleted_files.append({
                    "file_name": destination.name,
                    "file_path": str(destination),
                    "classification": classification,
                    "duplicate_of": original["path"].name,
                })

            except OSError as error:
                st.warning(
                    f"Could not delete duplicate {destination.name}: {error}"
                )

    organization_result["copied_files"] = [
        item for item in copied_files
        if str(Path(item["destination"]).resolve())
        not in deleted_destinations
    ]

    organization_result["total_copied"] = len(
        organization_result["copied_files"]
    )

    organization_result["total_duplicates_deleted"] = len(
        deleted_destinations
    )

    organization_result["deleted_files"] = deleted_files

    return len(deleted_destinations)


# ============================================================
# STEP 10 — SAVE BATCH VERIFICATION
# ============================================================

import json


def phase_2_step_10_save_batch_verification(
    classified_documents,
    corrupted_files,
    destination_folder,
    duplicate_skipped_count=0,
    duplicate_skipped_files=None,
    copied_files=None,
):
    """Save the automatic verification information for the processed Separate Batch."""
 
    destination = Path(destination_folder)
    destination.mkdir(parents=True, exist_ok=True)
    stored_by_source = {}
    for item in (copied_files or []):
        try:
            stored_by_source[str(Path(item["source"]))] = (
                Path(item["destination"]).relative_to(destination).as_posix()
            )
        except (KeyError, ValueError):
            continue
 
    verification_documents = []
 
    for document in classified_documents:
        block_number = document.get("block_number")
        plot_number = document.get("plot_number")
        lr_number = document.get("lr_number")
        invoice_number = document.get("invoice_number")
        receipt_number = document.get("receipt_number")
 
        bill_amount = document.get("total_amount")
        if bill_amount is None:
            bill_amount = document.get("bill_amount")
 
        verification_documents.append({
            "file_name": document.get("file_name", ""),
            "file_path": document.get("file_path", ""),
            "stored_path": stored_by_source.get(str(Path(document.get("file_path") or ""))),
            "lr_number": lr_number,
            "file_type": Path(document.get("file_path") or "").suffix.lower().lstrip("."),
 
            "block_found": bool(document.get("block_found") or block_number),
            "block_number": block_number,
            "block_status": "Found" if block_number else "Unavailable",
            
 
            "plot_found": bool(document.get("plot_found") or plot_number),
            "plot_number": plot_number,
            "plot_status": "Found" if plot_number else "Unavailable",
            
            "invoice_found": bool(document.get("invoice_found") or invoice_number),
            "invoice_number": invoice_number,
            "invoice_status": "Found" if invoice_number else "Unavailable",
           
 
            "receipt_found": bool(document.get("receipt_found") or receipt_number),
            "receipt_number": receipt_number,
            "receipt_status": "Found" if receipt_number else "Unavailable",
            
 
            "bill_amount": bill_amount,
            "amount_status": "Found" if bill_amount is not None else "Unavailable",
            # Verified / Check amount / Amount not found  (how reliable the reading is)
            "amount_check": document.get("amount_check"),
 
            "document_type": document.get("document_type", ""),
            "classification": document.get("classification", "Unidentified / Review"),
        })
 
    # Land-rate bills that cannot be compared need a human look.
    for document in verification_documents:
        if document["classification"] == "Block + Plot":
            document["combined_bill_review_required"] = not (
                document["block_number"]
                and document["plot_number"]
                and record_amount(document)
            )
 
    duplicates = summarize_duplicate_groups(verification_documents)
 
    corrupted_records = [
        {
            "file_name": c.get("file_name", ""),
            "file_path": c.get("file_path", ""),
            "error": c.get("error", ""),
            "classification": "Corrupted PDF",
        }
        for c in (corrupted_files or [])
    ]
 
    total_duplicates = (
        len(duplicates["invoice_numbers"])
        + len(duplicates["receipt_numbers"])
        + len(duplicates["combined_bill_duplicates"])
    )
 
    verification_data = {
        "batch_name": destination.name,
        "destination_folder": str(destination),
        "summary": {
            "total_documents": len(verification_documents),
            "total_corrupted": len(corrupted_records),
            "duplicate_pdfs_skipped": duplicate_skipped_count,
            "total_duplicate_identifiers": total_duplicates,
            "combined_bill_review_required": sum(
                1 for d in verification_documents if d.get("combined_bill_review_required")
            ),
        },
        "duplicate_files_skipped": duplicate_skipped_files or [],
        "documents": verification_documents,
        "corrupted_files": corrupted_records,
        "duplicates": {
            "block_numbers": {},
            "plot_numbers": {},
            **duplicates,
        },
    }
 
    verification_file = destination / "verification.json"
    temp_file = destination / "verification.json.part"
 
    try:
        with open(temp_file, "w", encoding="utf-8") as handle:
            json.dump(verification_data, handle, indent=4, ensure_ascii=False)
        os.replace(temp_file, verification_file)
    except Exception as error:
        return {"success": False, "error": str(error), "verification_file": None}
 
    return {
        "success": True,
        "error": None,
        "verification_file": str(verification_file),
        "data": verification_data,
    }


 

  # ============================================================
# DUPLICATE TABLES
#   Block / Plot :  Block | Plot | Amount | Status
#   Receipts     :  Receipt No. | Amount | Status
#   Invoices     :  Invoice No. | Amount | Status
# ============================================================
def build_block_rows(records):
    statuses = duplicate_statuses(records)
    rows = []
    for record, duplicate_status in zip(records, statuses):
        parts = [] if duplicate_status == "OK" else [duplicate_status]
        if not record_amount(record):
            parts.append("AMOUNT NOT FOUND")
        rows.append({
            "Block": normalize_identifier(record.get("block_number")),
            "Plot": normalize_identifier(record.get("plot_number")),
            "Amount": record_amount(record),
            "Status": " | ".join(parts) or "OK",
        })
    return rows
 
 
def build_number_rows(records, number_field, number_label):
    statuses = duplicate_statuses(records)
    rows = []
    for record, duplicate_status in zip(records, statuses):
        number = normalize_identifier(record.get(number_field))
        amount = record_amount(record)
 
        parts = [] if duplicate_status == "OK" else [duplicate_status]
        if not number:
            parts.append("NUMBER NOT FOUND")
        if not amount:
            parts.append("AMOUNT NOT FOUND")
        elif record.get("amount_check") not in (None, "Verified"):
            parts.append("CHECK AMOUNT")
 
        rows.append({number_label: number, "Amount": amount, "Status": " | ".join(parts) or "OK"})
    return rows
 
 

 


# ============================================================
# ADD SELECTED SEPARATE BATCHES TO MASTER
# ============================================================

# MASTERS - ADD SELECTED SEPARATE BATCHES
# (all copying is done by pdf_processor.add_batches_to_master_folder:
#  atomic copy, SHA-256 index, identical files skipped, per-file errors collected)
# ============================================================
 
def phase_2_add_batches_to_master(selected_batch_paths, master_name, progress_callback=None):
    """Create a new Master from the selected Separate Batches (batches are never modified)."""
 
    clean_name = clean_folder_name(master_name)
    if not clean_name:
        return {"success": False, "message": "Master name is required."}
 
    master_folder = MASTERS_FOLDER / clean_name
    if master_folder.exists():
        return {"success": False, "message": f"Master '{clean_name}' already exists."}
 
    try:
        master_folder.mkdir(parents=True, exist_ok=False)

        result = add_batches_to_master_folder(
            selected_batch_paths,
            master_folder,
            progress_callback
        )

        # VERIFY MASTER
        verification = verify_master(master_folder)

        verification_ok = (
            not verification.get("missing")
            and not verification.get("changed")
            and not verification.get("unindexed")
            and result.get("error_count", 0) == 0
        )

        result["master_verification"] = verification

        # CREATE MASTER ZIP
        if verification_ok:
            zip_success, zip_message = build_master_package(
                master_folder
            )

            result["zip_success"] = zip_success
            result["zip_message"] = zip_message
        else:
            result["zip_success"] = False
            result["zip_message"] = (
                "ZIP not generated. Master verification or copying "
                "reported errors."
            )

        result.update(
            message=f"Master '{clean_name}' created successfully.",
            master_folder=master_folder,
        )
        return result
    except Exception as error:
        # Remove only a Master that is still empty; never throw away copied PDFs.
        try:
            if master_folder.exists() and not any(master_folder.rglob("*.pdf")):
                shutil.rmtree(master_folder, ignore_errors=True)
        except OSError:
            pass
        return {"success": False, "message": f"Could not create Master: {error}"}



# STEP 11 - DISPLAY ORGANIZED FOLDERS AND PDFs
#   small folders : expander tree (Open / Print per PDF, Print per folder)
#   large folders : folder browser (search + select a folder, files in ONE table)
#   -> 11,000 PDFs would otherwise create thousands of widgets and freeze the page
# ============================================================
 
_LINK_COLUMNS = {}
try:
    _LINK_COLUMNS = {
        "Open": st.column_config.LinkColumn("Open", display_text="Open"),
        "Print": st.column_config.LinkColumn("Print", display_text="Print"),
    }
except Exception:
    _LINK_COLUMNS = {}      # older Streamlit: plain links are shown
 

def is_cloud_mode():
    """Enable cloud-only document viewing through Streamlit Secrets."""
    try:
        return str(st.secrets.get("CLOUD_MODE", "false")).lower() == "true"
    except Exception:
        return False


def render_cloud_pdf(path, key_prefix="cloud_pdf"):
    """Display a PDF in Streamlit Cloud with a download option."""
    path = Path(path)

    if not path.is_file():
        st.error(f"Document not found: {path.name}")
        return

    try:
        pdf_bytes = path.read_bytes()

        if hasattr(st, "pdf"):
            st.pdf(pdf_bytes)
        else:
            st.warning("Inline PDF viewing is unavailable in this Streamlit version.")

        st.download_button(
            label=f"Download {path.name}",
            data=pdf_bytes,
            file_name=path.name,
            mime="application/pdf",
            key=f"{key_prefix}_{hashlib.md5(str(path).encode()).hexdigest()[:10]}",
        )
    except (OSError, PermissionError) as error:
        st.error(f"Could not open {path.name}: {error}")
 
def _link(label, href):
    return f'<a href="{href}" target="_blank" rel="noopener noreferrer">{label}</a>'
 
 
def display_pdf_browser(root_folder, key_prefix):
    """Folder browser for large batches / Masters."""
    root = Path(root_folder)
    folders = _cached_folder_listing(str(root), _storage_version())
 
    with_pdfs = [f for f in folders if f["pdfs"]]
    total_pdfs = sum(f["pdfs"] for f in folders)
 
    metric_col1, metric_col2 = st.columns(2)
    with metric_col1:
        st.metric("Total Folders Found", len([f for f in folders if f["rel"]]))
    with metric_col2:
        st.metric("Total PDFs", total_pdfs)
 
    needle = st.text_input(
        "Find a folder (for example 136)", key=f"{key_prefix}_find"
    ).strip().lower()
 
    matches = [f for f in with_pdfs if needle in (f["rel"] or "(root)").lower()]
    st.caption(f"{len(matches)} folder(s) shown")
 
    if not matches:
        st.info("No folder matches.")
        return
 
    st.dataframe(
        pd.DataFrame({
            "Folder": [m["rel"] or "(root)" for m in matches],
            "PDFs": [m["pdfs"] for m in matches],
        }),
        use_container_width=True,
        hide_index=True,
        height=260,
    )
 
    selected = st.selectbox(
        "Open folder",
        [m["rel"] for m in matches],
        format_func=lambda rel: rel or "(root)",
        key=f"{key_prefix}_folder",
    )
 
    folder_path = root / selected if selected else root
    files = sorted_pdfs(folder_path)
 
    try:
        if print_allowed(folder_path) and not is_cloud_mode():
            st.markdown(
                "🖨️ " + _link("Print whole folder", pdf_url(folder_path, "__print__/"))
                + " &nbsp;|&nbsp; " + _link("Open as one PDF", pdf_url(folder_path, "__merge__/")),
                unsafe_allow_html=True,
            )
    except ValueError:
        pass
 
    page_size = 100
    pages = max(1, -(-len(files) // page_size))
    page_number = 1
    if pages > 1:
        page_number = st.number_input(
            f"Page (1-{pages})", min_value=1, max_value=pages, value=1, step=1,
            key=f"{key_prefix}_page",
        )
 
    chunk = files[(page_number - 1) * page_size: page_number * page_size]

    if is_cloud_mode():
        for pdf in chunk:
            file_id = hashlib.md5(
                str(pdf).encode()
            ).hexdigest()[:10]

            with st.expander(f"📄 {pdf.name}"):
                render_cloud_pdf(
                    pdf,
                    key_prefix=f"{key_prefix}_{file_id}"
                )

    else:
        rows = []
        for pdf in chunk:
            try:
                rows.append({
                    "File": pdf.stem,
                    "Open": pdf_url(pdf),
                    "Print": (
                        pdf_url(pdf, "__print__/")
                        if print_allowed(pdf) else None
                    ),
                })
            except ValueError:
                continue

        st.dataframe(
            pd.DataFrame(rows, columns=["File", "Open", "Print"]),
            column_config=_LINK_COLUMNS or None,
            use_container_width=True,
            hide_index=True,
        )



FILES_INLINE_LIMIT = 40    # folders with <= this many PDFs: one row per PDF (Open / Print)
FILES_PER_PAGE = 100       # bigger folders: one paginated table


def _render_folder_files(folder, root, key_prefix):
    files = sorted_pdfs(folder)
    if not files:
        return

    if print_allowed(folder) and not is_cloud_mode():
        try:
            st.markdown(
                "🖨️ " + _link("Print whole folder", pdf_url(folder, "__print__/"))
                + " &nbsp;|&nbsp; " + _link("Open as one PDF", pdf_url(folder, "__merge__/")),
                unsafe_allow_html=True,
            )
        except ValueError:
            pass

    # ---- small folder: same look as before ----
    if len(files) <= FILES_INLINE_LIMIT:
        for item in files:
            col1, col2, col3 = st.columns([5, 1, 1])

            with col1:
                display_name = (
                    item.name
                    if item.stem == item.parent.name
                    else item.relative_to(root).as_posix()
                )
                st.write(f"📄 {display_name}")

            file_id = hashlib.md5(
                str(item).encode()
            ).hexdigest()[:10]

            try:
                with col2:
                    if is_cloud_mode():
                        if st.button(
                            "Open",
                            key=f"{key_prefix}_open_{file_id}"
                        ):
                            st.session_state[f"view_pdf_{file_id}"] = True
                    else:
                        st.markdown(
                            _link("Open", pdf_url(item)),
                            unsafe_allow_html=True
                        )

                with col3:
                    if print_allowed(item):
                        if not is_cloud_mode():
                            st.markdown(
                                _link("Print", pdf_url(item, "__print__/")),
                                unsafe_allow_html=True
                            )

            except (PermissionError, OSError, ValueError):
                st.warning("Cannot open this PDF.")

            if is_cloud_mode():
                view_key = f"view_pdf_{file_id}"
                if st.session_state.get(view_key, False):
                    with st.expander(
                        f"Viewing: {item.name}",
                        expanded=True
                    ):
                        render_cloud_pdf(item, key_prefix=key_prefix)

        return

    # ---- large folder (e.g. 139 with 966 PDFs): one paginated table ----
    rel = folder.relative_to(root).as_posix() or "root"
    pages = -(-len(files) // FILES_PER_PAGE)
    page = 1

    if pages > 1:
        page = st.number_input(
            f"Page (1-{pages})",
            min_value=1,
            max_value=pages,
            value=1,
            step=1,
            key=f"{key_prefix}_{rel}_page",
        )

    chunk = files[(page - 1) * FILES_PER_PAGE: page * FILES_PER_PAGE]

    if is_cloud_mode():
        for pdf in chunk:
            file_id = hashlib.md5(
                str(pdf).encode()
            ).hexdigest()[:10]

            if st.button(
                f"Open: {pdf.name}",
                key=f"{key_prefix}_large_open_{file_id}"
            ):
                st.session_state[
                    f"view_large_pdf_{file_id}"
                ] = True

            if st.session_state.get(
                f"view_large_pdf_{file_id}", False
            ):
                with st.expander(
                    f"Viewing: {pdf.name}",
                    expanded=True
                ):
                    render_cloud_pdf(
                        pdf,
                        key_prefix=f"{key_prefix}_{file_id}"
                    )
    else:
        rows = []
        for pdf in chunk:
            try:
                rows.append({
                    "File": pdf.stem,
                    "Open": pdf_url(pdf),
                    "Print": (
                        pdf_url(pdf, "__print__/")
                        if print_allowed(pdf) else None
                    ),
                })
            except ValueError:
                continue

        st.dataframe(
            pd.DataFrame(rows, columns=["File", "Open", "Print"]),
            column_config=_LINK_COLUMNS or None,
            use_container_width=True,
            hide_index=True,
        )



def phase_2_step_11_display_pdf_tree(root_folder):

    root = Path(root_folder)

    if not (root.exists() and root.is_dir()):
        st.warning("The selected batch folder does not exist.")
        return

    key_prefix = "tree_" + hashlib.md5(str(root.resolve()).encode()).hexdigest()[:8]

    total_folders = sum(
        1 for folder in root.rglob("*")
        if folder.is_dir()
        and not any(p.lower() == "viewer_review" for p in folder.relative_to(root).parts)
    )
    st.metric(label="Total Folders Found", value=total_folders)

    def display_folder(folder):
        try:
            subfolders = sorted(
                (p for p in folder.iterdir()
                 if p.is_dir() and p.name.lower() != "viewer_review"),
                key=lambda p: (folder_rank(p.name), natural_key(p.name)),
            )
        except (PermissionError, OSError):
            return

        _render_folder_files(folder, root, key_prefix)

        for sub in subfolders:
            label = re.sub(r"\s+only$", "", sub.name, flags=re.IGNORECASE)
            with st.expander(f"📁 {label} ({count_stored_documents(sub)})", expanded=False):
                display_folder(sub)

    display_folder(root)
def render_master_merge_result():
    """Stored Separate Batch page: one-time confirmation + Master verification.
    It is shown once, then cleared, so the next click on the page no longer shows it."""

    job = get_job_registry()["job"]
    saved = job.get("master_result")
    if job["running"] or not saved:
        return
    job["master_result"] = None                     # shown once, never again

    result = saved["result"]
    master_path = Path(saved["master"])
    skipped_files = result.get("skipped_files", [])
    kept_files = result.get("shared_identifier_kept", [])
    errors = result.get("errors", [])
    removed = result.get("removed_batches", [])

    # The added batches are gone from this page, so forget their selection/open state.
    for name in removed:
        st.session_state.pop(f"select_batch_{name}", None)
        if Path(st.session_state.get("open_separate_batch", "")).name == name:
            st.session_state.pop("open_separate_batch", None)

    st.markdown("---")

    # ---------------- SUCCESS CONFIRMATION ----------------
    st.success(
        f"### ✅ Separate Batch Added Successfully\n"
        f"The selected batch has been added to the Master "
        f"**{master_path.name}**.\n\n"
        f"- PDFs copied: **{result.get('new_copied', result.get('copied_files', 0))}**\n"
        f"- Duplicates skipped: **{len(skipped_files)}**\n"
        f"- Errors: **{len(errors)}**\n\n"
        + (f"Removed from Stored Separate Batch: {', '.join(removed)}.\n\n" if removed else "")
        + "Go to **Stored Master** to check it."
    )

    # ---------------- SUMMARY ----------------
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.metric("Total PDFs Checked", result.get("total_checked", result.get("total_seen", 0)))
    with col2:
        st.metric("New PDFs Copied", result.get("new_copied", result.get("copied_files", 0)))
    with col3:
        st.metric("Duplicates Skipped", len(skipped_files))
    with col4:
        st.metric("Errors", len(errors))

    # ---------------- DETAILS (collapsed) ----------------
    columns_map = {
        "batch": "Source Separate Batch",
        "file_name": "Source PDF",
        "identical_to": "Existing Master PDF",
        "duplicate_type": "Type",
        "reason": "Reason Skipped",
    }

    if skipped_files:
        with st.expander(f"Duplicates skipped ({len(skipped_files)})"):
            df = pd.DataFrame(skipped_files)
            cols = [c for c in columns_map if c in df.columns]
            st.dataframe(df[cols].rename(columns=columns_map),
                         use_container_width=True, hide_index=True)

    if kept_files:
        with st.expander(f"Shares an identifier but kept ({len(kept_files)})"):
            st.dataframe(
                pd.DataFrame(kept_files).rename(columns={
                    "batch": "Source Separate Batch",
                    "file_name": "Source PDF",
                    "saved_as": "Saved As",
                    "reason": "Note",
                }),
                use_container_width=True, hide_index=True,
            )

    if errors:
        st.subheader("❌ Errors")
        st.info("Batches with errors were kept here so nothing is lost.")
        for error in errors:
            st.warning(error)

    # ---------------- VERIFICATION ----------------
    st.subheader("🛡️ Master Verification After Copy")

    verification = verify_master(master_path, deep=False)
    missing = verification.get("missing", [])
    changed = verification.get("changed", [])
    unindexed = verification.get("unindexed", [])

    vcol1, vcol2, vcol3, vcol4 = st.columns(4)
    with vcol1:
        st.metric("Indexed Files Checked", verification.get("checked", 0))
    with vcol2:
        st.metric("Missing Files", len(missing))
    with vcol3:
        st.metric("Changed Files", len(changed))
    with vcol4:
        st.metric("Unindexed Files", len(unindexed))

    if missing or changed or unindexed:
        st.warning("Master verification found discrepancies. Review the details below.")
        if missing:
            with st.expander("Missing Master Files"):
                st.write(missing)
        if changed:
            with st.expander("Changed Master Files"):
                st.write(changed)
        if unindexed:
            with st.expander("Unindexed Master Files"):
                st.write(unindexed)
    else:
        st.success("Master verification complete. No discrepancies detected.")
         # ---------------- CREATE MASTER ZIP PACKAGE ----------------
        st.subheader("📦 Master Client Package")

        package_success, package_message = build_master_package(
            master_path
        )

        if package_success:
            st.success(package_message)

            package_path = (
                BASE_FOLDER
                / "CLIENT PACKAGES"
                / f"{master_path.name} (Master).zip"
            )

            if package_path.is_file():
                with open(package_path, "rb") as zip_file:
                    st.download_button(
                        label="⬇️ Download Master ZIP Package",
                        data=zip_file.read(),
                        file_name=package_path.name,
                        mime="application/zip",
                        key=f"download_master_zip_{master_path.name}",
                    )
        else:
            st.warning(package_message)
 


 

   

# ============================================================
# STORED SEPARATE BATCH — HELPER FUNCTIONS
# ============================================================



def load_batch_verification(batch_path):
    """Load verification.json for a Separate Batch."""
    verification_file = Path(batch_path) / "verification.json"
 
    if not verification_file.exists():
        return None
 
    try:
        with open(verification_file, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except Exception:
        return None


def count_batch_pdfs(batch_path):
    """Count all PDFs stored inside a Separate Batch."""

    batch_path = Path(batch_path)

    if not batch_path.exists():
        return 0

    return len(
        list(batch_path.rglob("*.pdf"))
    )

# ============================================================
# STORED SEPARATE BATCH MANAGEMENT
# ============================================================

def rename_separate_batch(batch_path, new_name):
    """Rename an existing Separate Batch folder."""
    batch_path = Path(batch_path)
    new_name = new_name.strip()

    if not new_name:
        return False, "Batch name is required."

    clean_name = "".join(
        c for c in new_name
        if c.isalnum() or c in (" ", "-", "_")
    ).strip()

    if not clean_name:
        return False, "Invalid batch name."

    new_path = SEPARATE_BATCHES_FOLDER / clean_name

    if clean_name.lower() == batch_path.name.lower():
        return False, "The new name is the same as the current name."

    if new_path.exists():
        return False, f"A Separate Batch named '{clean_name}' already exists."

    try:
        batch_path.rename(new_path)
        return True, f"Separate Batch renamed to '{clean_name}'."
    except Exception as e:
        return False, f"Could not rename batch: {e}"


def delete_separate_batch(batch_path):
    """Permanently delete an existing Separate Batch."""
    batch_path = Path(batch_path)

    if not batch_path.exists() or not batch_path.is_dir():
        return False, "Separate Batch was not found."

    try:
        shutil.rmtree(batch_path)
        clear_batch_history(batch_path.name)
        return True, f"Separate Batch '{batch_path.name}' was deleted."
    except Exception as e:
        return False, f"Could not delete batch: {e}"


def add_batches_to_existing_master(selected_batch_paths, master_path, progress_callback=None):
    """Copy selected Separate Batches into an existing Master."""
    master_path = Path(master_path)
 
    if not master_path.is_dir():
        return {
            "success": False, "message": "Selected Master was not found.",
            "copied_files": 0, "skipped_identical": 0, "errors": [],
        }
 
    try:
        result = add_batches_to_master_folder(selected_batch_paths, master_path, progress_callback)
        result["message"] = "Selected Separate Batch(es) added to the Master."
        return result
    except Exception as error:
        return {
            "success": False, "message": f"Could not add batches to Master: {error}",
            "copied_files": 0, "skipped_identical": 0, "errors": [],
        }

def rename_stored_folder(folder_path, new_name, folder_type):
    """Rename a stored Master or Separate Batch."""
    folder_path = Path(folder_path)
    new_name = new_name.strip()
 
    if not new_name:
        return False, f"{folder_type} name is required."
 
    if any(char in new_name for char in '<>:"/\\|?*') or new_name in (".", ".."):
        return False, "Name contains invalid characters."
 
    new_path = folder_path.parent / new_name
 
    if new_path == folder_path:
        return False, "The new name is the same as the current name."
 
    if new_path.exists():
        return False, f"A {folder_type} with that name already exists."
 
    try:
        folder_path.rename(new_path)
        bump_storage_version()
        return True, f"{folder_type} renamed successfully to '{new_name}'."
    except Exception as error:
        return False, f"Unable to rename {folder_type}: {error}"


def delete_stored_folder(folder_path, folder_type):
    """Delete a stored Master or Separate Batch."""
    folder_path = Path(folder_path)

    if not folder_path.exists():
        return False, f"{folder_type} no longer exists."

    try:
        shutil.rmtree(folder_path)
        if folder_type == "Separate Batch":
            clear_batch_history(folder_path.name)
        bump_storage_version()
        return True, f"{folder_type} '{folder_path.name}' was deleted successfully."
    except Exception as error:
        return False, f"Unable to delete {folder_type}: {error}"



def phase_2_step_9_get_destination(batch_name, batch_action, confirm_replace):
    batch_name = clean_folder_name(batch_name)

    if not batch_name:
        st.error("Please enter a batch name.")
        return None

    batch_path = SEPARATE_BATCHES_FOLDER / batch_name

    if not batch_path.exists():
        return batch_path

    if batch_action == "Open":
        return batch_path

    if batch_action == "Replace":
        if not confirm_replace:
            st.error("Please confirm that you want to replace the existing batch.")
            return None

        shutil.rmtree(batch_path)
        batch_path.mkdir(parents=True, exist_ok=True)
        return batch_path

    if batch_action == "Delete":
        st.error("The batch was deleted. Please enter a batch name to continue.")
        return None

    return None

def resolve_destination(folder, filename, source):
    """
    Find a free filename in the destination folder.
    If identical content already exists, return that file and True.
    """
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)

    candidate = folder / filename
    counter = 1

    while candidate.exists():
        try:
            if filecmp.cmp(source, candidate, shallow=False) or documents_alike(source, candidate):
                return candidate, True
        except OSError:
            pass

        candidate = folder / (
            f"{Path(filename).stem}_{counter}{Path(filename).suffix}"
        )
        counter += 1

    return candidate, False
# ============================================================
# CLIENT PACKAGE: ZIP with index.html (Open / Print / Download)
# ============================================================

_INDEX_TEMPLATE = """<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__TITLE__</title>
<style>
 body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#222}
 h1{margin:0 0 4px} .sub{color:#666;margin-bottom:16px}
 .cards{display:flex;flex-wrap:wrap;gap:12px;margin:16px 0}
 .card{border:1px solid #ddd;border-radius:8px;padding:10px 16px;min-width:130px}
 .card b{display:block;font-size:22px}
 .note{background:#fff8e1;border:1px solid #f0d98a;padding:8px 12px;border-radius:6px;margin:12px 0}
 .bar{display:flex;gap:10px;flex-wrap:wrap;margin:12px 0}
 input,select,button{padding:7px 10px;font-size:14px}
 table{border-collapse:collapse;width:100%;font-size:14px}
 th,td{border:1px solid #ddd;padding:6px 8px;text-align:left}
 th{background:#f3f3f3;position:sticky;top:0}
 tr.check td.amt{color:#b45309;font-weight:600}
 a{color:#0b5ed7;text-decoration:none;margin-right:10px}
 @media print{.bar,.noprint{display:none} th{position:static}}
</style></head><body>
<h1>__TITLE__</h1>
<div class="sub">Generated __DATE__</div>
<div class="cards">__CARDS__</div>
<div class="note">Amounts were read automatically from the documents and are
<b>to be verified</b> against each PDF. Rows marked in orange need checking.</div>
<div class="bar noprint">
 <input id="q" placeholder="Search block, plot, number..." size="30">
 <select id="t"><option value="">All types</option>__OPTIONS__</select>
 <button onclick="window.print()">Print this report</button>
</div>
<table id="tbl"><thead><tr>
<th>Block</th><th>Plot</th><th>Type</th><th>Invoice / Receipt No.</th>
<th>Amount (KES)</th><th>Document</th></tr></thead>
<tbody>__ROWS__</tbody></table>
<p id="count" class="sub"></p>
<script>
var q=document.getElementById('q'),t=document.getElementById('t'),
rows=document.querySelectorAll('#tbl tbody tr');
function f(){var s=q.value.toLowerCase(),ty=t.value,n=0;
 rows.forEach(function(r){
  var ok=(!ty||r.dataset.type===ty)&&(!s||r.innerText.toLowerCase().indexOf(s)>-1);
  r.style.display=ok?'':'none'; if(ok)n++;});
 document.getElementById('count').textContent=n+' document(s) shown';}
q.oninput=f;t.onchange=f;f();
</script></body></html>
"""


def _format_amount(value):
    if value is None or str(value).strip() == "":
        return ""
    try:
        return f"{Decimal(str(value).replace(',', '')):,.2f}"
    except (InvalidOperation, ValueError):
        return str(value)


EXCLUDED_PACKAGE_FOLDERS = {"corrupted files"}   # never sent to the client


def _package_pdfs(root_path):
    """Every PDF under root_path except the excluded folders (relative posix paths)."""
    root_path = Path(root_path)
    found = []
    for pdf in root_path.rglob("*"):
        if not pdf.is_file() or not is_supported_file(pdf):
            continue
        rel = pdf.relative_to(root_path)
        if any(p.casefold() in EXCLUDED_PACKAGE_FOLDERS for p in rel.parts):
            continue
        found.append(rel.as_posix())
    return sorted(found, key=natural_key)


def _entry(stored, doc=None):
    """One index row. Uses saved data when available, else the folder/file names."""
    if doc:
        return {
            "stored": stored,
            "kind": doc.get("classification") or "Unidentified",
            "block": doc.get("block_number") or "",
            "plot": doc.get("plot_number") or "",
            "number": doc.get("invoice_number") or doc.get("receipt_number") or "",
            "amount": doc.get("bill_amount"),
            "check": doc.get("amount_check") not in (None, "Verified"),
        }

    parts = stored.split("/")
    top, stem = parts[0].casefold(), Path(stored).stem
    entry = {"stored": stored, "kind": "Unidentified", "block": "", "plot": "",
             "number": "", "amount": None, "check": False}
    if top == "invoices":
        entry.update(kind="Invoice", number=stem)
    elif top == "receipts":
        entry.update(kind="Receipt", number=stem)
    elif len(parts) > 1 and re.fullmatch(r"\d+(?:\.\d+)?", parts[0]):
        entry.update(kind="Block + Plot", block=parts[0], plot=stem)
    return entry


def _batch_entries(batch_path):
    verification = load_batch_verification(batch_path)
    if not verification:
        return None
    by_path = {d["stored_path"]: d for d in verification.get("documents", [])
               if d.get("stored_path")}
    return [_entry(rel, by_path.get(rel)) for rel in _package_pdfs(batch_path)]


def _master_entries(master_path):
    master_path = Path(master_path)

    # Which batch did each PDF come from? (from the Master's own index)
    source_of = {}
    index_file = master_path / ".master_index.sqlite"
    if index_file.is_file():
        try:
            conn = sqlite3.connect(str(index_file), timeout=30)
            source_of = dict(conn.execute("SELECT rel_path, source_batch FROM files"))
            conn.close()
        except Exception:
            source_of = {}

    cache = {}

    def doc_for(rel):
        batch = source_of.get(rel)
        if not batch or batch == "(existing)":
            return None
        if batch not in cache:
            verification = load_batch_verification(SEPARATE_BATCHES_FOLDER / batch)
            cache[batch] = {
                d["stored_path"]: d
                for d in (verification or {}).get("documents", [])
                if d.get("stored_path")
            }
        return cache[batch].get(rel)

    return [_entry(rel, doc_for(rel)) for rel in _package_pdfs(master_path)]


def _write_package(root_path, entries, title, zip_name):
    root_path = Path(root_path)
    esc = html_lib.escape

    rows, counts, to_verify = [], {}, 0
    for e in entries:
        counts[e["kind"]] = counts.get(e["kind"], 0) + 1
        if e["check"] and e["amount"]:
            to_verify += 1

        href = esc(quote(e["stored"], safe="/"), quote=True)
        rows.append(
            f'<tr data-type="{esc(e["kind"], quote=True)}"'
            f'{" class=check" if e["check"] else ""}>'
            f'<td>{esc(str(e["block"]))}</td>'
            f'<td>{esc(str(e["plot"]))}</td>'
            f'<td>{esc(e["kind"])}</td>'
            f'<td>{esc(str(e["number"]))}</td>'
            f'<td class="amt">{esc(_format_amount(e["amount"]))}</td>'
            f'<td><a href="{href}" target="_blank">Open</a>'
            f'<a href="{href}" target="_blank" title="Opens the PDF. Press Ctrl+P to print">Print</a>'
            f'<a href="{href}" download>Download</a></td></tr>'
        )

    if not rows:
        return False, "No PDFs were found to list in the index."

    cards = [f'<div class="card"><b>{len(rows)}</b>Documents</div>']
    for kind, n in sorted(counts.items()):
        cards.append(f'<div class="card"><b>{n}</b>{esc(kind)}</div>')
    cards.append(f'<div class="card"><b>{to_verify}</b>Amounts to verify</div>')

    options = "".join(
        f'<option value="{esc(k, quote=True)}">{esc(k)}</option>' for k in sorted(counts)
    )

    page = (
        _INDEX_TEMPLATE
        .replace("__TITLE__", esc(title))
        .replace("__DATE__", datetime.now().strftime("%d %B %Y"))
        .replace("__CARDS__", "".join(cards))
        .replace("__OPTIONS__", options)
        .replace("__ROWS__", "\n".join(rows))
    )

    output_dir = BASE_FOLDER / "CLIENT PACKAGES"
    output_dir.mkdir(parents=True, exist_ok=True)
    zip_path = output_dir / f"{zip_name}.zip"
    temp_zip = zip_path.with_name(zip_path.name + ".part")
    top_folder = root_path.name

    try:
        with zipfile.ZipFile(temp_zip, "w", zipfile.ZIP_STORED) as archive:
            archive.writestr(f"{top_folder}/index.html", page)
            for e in entries:
                archive.write(root_path / e["stored"], f"{top_folder}/{e['stored']}")
        os.replace(temp_zip, zip_path)
    except Exception as error:
        try:
            temp_zip.unlink()
        except OSError:
            pass
        return False, f"Could not create the package: {error}"

    return True, (
        f"Package created with {len(entries)} PDF(s).\n\n"
        f"Location: {zip_path}"
    )


def build_client_package(batch_path):
    """ZIP + index.html for a Separate Batch."""
    batch_path = Path(batch_path)
    entries = _batch_entries(batch_path)
    if entries is None:
        return False, "This batch has no verification.json, so no index can be built."
    return _write_package(
        batch_path, entries, f"Parcel Documents - {batch_path.name}", f"{batch_path.name}"
    )


def build_master_package(master_path):
    """ZIP + index.html for a Master."""
    master_path = Path(master_path)
    return _write_package(
        master_path, _master_entries(master_path),
        f"Parcel Documents - {master_path.name}", f"{master_path.name} (Master)"
    )
    

UI_STATE_FILE = BASE_FOLDER / "ui_state.json"

def load_ui_state():
    try:
        with open(UI_STATE_FILE, "r", encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_ui_state(key, value):
    state = load_ui_state()
    if value is None:
        state.pop(key, None)
    else:
        state[key] = value
    try:
        temp = UI_STATE_FILE.with_suffix(".tmp")
        with open(temp, "w", encoding="utf-8") as handle:
            json.dump(state, handle, indent=2)
        temp.replace(UI_STATE_FILE)
    except Exception:
        pass


# Restore the opened Separate Batch after a refresh or restart.
if "open_separate_batch" not in st.session_state:
    _saved_open = load_ui_state().get("open_separate_batch")
    if _saved_open and Path(_saved_open).is_dir():
        st.session_state["open_separate_batch"] = _saved_open
# ============================================================
# SIDEBAR NAVIGATION
# ============================================================

st.sidebar.title("Navigation")

page = st.sidebar.radio(
    "Go to",
    [
       "Process Source Folder",
       "Stored Separate Batch",
       "Stored Master",
    ]
)


# ============================================================
# SOURCE PDF PROCESSING HISTORY
# ============================================================

SOURCE_PROCESSING_HISTORY = (
    Path(__file__).resolve().parent
    / "source_processing_history.json"
)


def get_source_pdf_hash(pdf_path):
    """
    Generate a SHA-256 hash for a source PDF.
    """

    sha256 = hashlib.sha256()

    with open(pdf_path, "rb") as pdf_file:

        for chunk in iter(
            lambda: pdf_file.read(1024 * 1024),
            b""
        ):
            sha256.update(chunk)

    return sha256.hexdigest()


def load_source_processing_history():
    """
    Load previously processed source PDFs.
    """

    if not SOURCE_PROCESSING_HISTORY.exists():
        return {}

    with open(
        SOURCE_PROCESSING_HISTORY,
        "r",
        encoding="utf-8"
    ) as history_file:

        history = json.load(history_file)

    if not isinstance(history, dict):
        raise ValueError(
            "Source processing history has an invalid format."
        )

    return history
def _history_key(batch_name, pdf_path):
    return f"{str(batch_name).casefold()}::{Path(pdf_path).resolve()}"

def _batch_hashes(batch_path, wanted_sizes):
    found = set()
    for p in Path(batch_path).rglob("*"):
        if p.is_file() and p.name != "verification.json":
            try:
                if p.stat().st_size in wanted_sizes:
                    found.add(get_source_pdf_hash(p))
            except OSError:
                pass
    return found


def filter_unprocessed_source_pdfs(pdf_files, batch_name):
    batch_path = SEPARATE_BATCHES_FOLDER / batch_name
    if not batch_path.exists():
        return list(pdf_files), []
    history = load_source_processing_history()
    new_files, skipped, candidates = [], [], []
    for pdf_path in pdf_files:
        current_hash = get_source_pdf_hash(pdf_path)
        if history.get(_history_key(batch_name, pdf_path)) == current_hash:
            candidates.append((pdf_path, current_hash))
        else:
            new_files.append(pdf_path)
    if candidates:
        sizes = {Path(p).stat().st_size for p, _ in candidates}
        present = _batch_hashes(batch_path, sizes)
        for pdf_path, current_hash in candidates:
            (skipped if current_hash in present else new_files).append(pdf_path)
    return new_files, skipped

def save_processed_source_pdfs(pdf_files, batch_name):
    history = load_source_processing_history()

    for pdf_path in pdf_files:
        history[_history_key(batch_name, pdf_path)] = get_source_pdf_hash(pdf_path)

    temporary_file = SOURCE_PROCESSING_HISTORY.with_suffix(".tmp")
    with open(temporary_file, "w", encoding="utf-8") as history_file:
        json.dump(history, history_file, indent=4)
    temporary_file.replace(SOURCE_PROCESSING_HISTORY)
def clear_batch_history(batch_name):
    """Forget what was processed into a batch (used when it is replaced or deleted)."""
    history = load_source_processing_history()
    prefix = f"{str(batch_name).casefold()}::"
    history = {k: v for k, v in history.items() if not k.startswith(prefix)}
    with open(SOURCE_PROCESSING_HISTORY, "w", encoding="utf-8") as history_file:
        json.dump(history, history_file, indent=4)
# ============================================================
# MULTI-SESSION SOURCE PROCESSING LOCK
# ============================================================

SOURCE_PROCESSING_LOCK = (
    Path(__file__).resolve().parent
    / ".source_processing.lock"
)

_SOURCE_PROCESSING_THREAD_LOCK = threading.Lock()

_SOURCE_PROCESSING_LOCK_HANDLE = None


def acquire_source_processing_lock():
    """
    Prevent simultaneous Source Folder processing.

    Uses:
    - Thread lock for sessions in the same application process.
    - OS file lock for separate application processes.

    The operating system automatically releases its file lock
    when the owning process exits or crashes.
    """

    global _SOURCE_PROCESSING_LOCK_HANDLE

    if not _SOURCE_PROCESSING_THREAD_LOCK.acquire(
        blocking=False
    ):
        return False

    lock_file = None

    try:

        SOURCE_PROCESSING_LOCK.parent.mkdir(
            parents=True,
            exist_ok=True
        )

        lock_file = open(
            SOURCE_PROCESSING_LOCK,
            "a+b"
        )

        # Ensure the lock file contains at least one byte.
        lock_file.seek(0, os.SEEK_END)

        if lock_file.tell() == 0:
            lock_file.write(b"\0")
            lock_file.flush()

        lock_file.seek(0)

        if os.name == "nt":

            import msvcrt

            msvcrt.locking(
                lock_file.fileno(),
                msvcrt.LK_NBLCK,
                1
            )

        else:

            import fcntl

            fcntl.flock(
                lock_file.fileno(),
                fcntl.LOCK_EX | fcntl.LOCK_NB
            )

        _SOURCE_PROCESSING_LOCK_HANDLE = lock_file

        return True

    except OSError:

        if lock_file is not None:
            lock_file.close()

        _SOURCE_PROCESSING_THREAD_LOCK.release()

        return False

    except Exception:

        if lock_file is not None:
            lock_file.close()

        _SOURCE_PROCESSING_THREAD_LOCK.release()

        raise


def release_source_processing_lock():
    """
    Release the processing lock after completion or failure.
    """

    global _SOURCE_PROCESSING_LOCK_HANDLE

    lock_file = _SOURCE_PROCESSING_LOCK_HANDLE

    if lock_file is None:
        return

    try:

        if os.name == "nt":

            import msvcrt

            lock_file.seek(0)

            msvcrt.locking(
                lock_file.fileno(),
                msvcrt.LK_UNLCK,
                1
            )

        else:

            import fcntl

            fcntl.flock(
                lock_file.fileno(),
                fcntl.LOCK_UN
            )

    finally:

        lock_file.close()

        _SOURCE_PROCESSING_LOCK_HANDLE = None

        _SOURCE_PROCESSING_THREAD_LOCK.release()

# ============================================================
# BACKGROUND JOB  (one job at a time; keeps running when you change page)
# ============================================================

REMOVE_BATCH_AFTER_MASTER =  False  # False = keep batches after adding them to a Master


@st.cache_resource
def get_job_registry():
    return {
        "lock": threading.Lock(),
        "version": 0,
        "job": {
            "running": False, "kind": None, "label": "", "phase": "",
            "done": 0, "total": 0, "current": "",
            "result": None, "master_result": None, "notice": None, "error": None,
        },
    }


def start_job(kind, label, worker, *args):
    reg = get_job_registry()
    job = reg["job"]
    with reg["lock"]:
        if job["running"]:
            return False
        job.update(running=True, kind=kind, label=label, phase="Starting",
                   done=0, total=0, current="", result=None, master_result=None,
                   notice=None, error=None)

    def runner():
        try:
            job["result"] = worker(reg, *args)
        except Exception as error:
            job["error"] = f"{label} failed: {type(error).__name__}: {error}"
        finally:
            reg["version"] += 1
            job["running"] = False

    threading.Thread(target=runner, daemon=True).start()
    return True


def warn_if_busy():
    job = get_job_registry()["job"]
    if not job["running"]:
        return False
    st.warning(
        f"⏳ A file is still loading: **{job['label']}** "
        f"({job['done']}/{job['total']}). Please wait a moment until it is "
        "completely done, then try again."
    )
    return True


def _job_progress_body():
    job = get_job_registry()["job"]
    if job["running"]:
        st.session_state["_job_was_running"] = True
        st.info(f"⏳ {job['label']}. loading...")
        st.progress(
            min(job["done"] / max(job["total"], 1), 1.0),
            text=f"{job['phase']} {job['done']}/{job['total']}  {job['current']}",
        )
    elif st.session_state.get("_job_was_running"):
        st.session_state["_job_was_running"] = False
        st.rerun()


_job_progress = (
    st.fragment(run_every=2)(_job_progress_body)
    if hasattr(st, "fragment") else _job_progress_body
)


def render_job_banner():
    job = get_job_registry()["job"]
    if job["running"] or st.session_state.get("_job_was_running"):
        _job_progress()
        return
    message, is_error = job.get("error"), True
    if not message:
        message, is_error = job.get("notice"), False
    if message:
        col1, col2 = st.columns([8, 1])
        (col1.error if is_error else col1.success)(message)
        if col2.button("Dismiss", key="dismiss_job_message"):
            job["error"] = None
            job["notice"] = None
            st.rerun()


def _process_worker(reg, new_pdf_files, new_non_pdf_files, destination_folder,
                    clean_batch, source_file_count, previously_processed_count):
    job = reg["job"]
    try:
        def on_progress(index, total, name):
            job.update(phase="Reading documents", done=index, total=total, current=name)

        processed_documents, corrupted_files, non_pdf_errors = (
            phase_2_step_5_process_all_files(new_pdf_files, new_non_pdf_files, on_progress)
        )
        job.update(phase="Saving to batch", current="")
        # each parcel taken from a Word/non-PDF list counts as one file
        source_file_count = (
            source_file_count
            - len(set(STAGED_ORIGIN.values()))
            + len(STAGED_ORIGIN)
        )
        for err in non_pdf_errors:
            corrupted_files.append({
                "file_path": err.get("source"),
                "file_name": err.get("file_name"),
                "error": err.get("error", ""),
            })

        non_pdf_results = [
            {"File": d["file_name"], "Extracted Text": (d.get("text") or "")[:5000]}
            for d in processed_documents
            if Path(d["file_path"]).suffix.lower() != ".pdf"
        ]

        identified = phase_2_step_6_identify_documents(processed_documents)
        classified = phase_2_step_7_classify_documents(identified, corrupted_files)
        organization_result = phase_2_step_9_organize_pdfs(classified, destination_folder)
        duplicate_skipped_count = phase_2_remove_duplicate_destination_copies(
            classified, organization_result
        )
        phase_2_step_10_save_batch_verification(
            classified, corrupted_files, destination_folder,
            duplicate_skipped_count,
            organization_result.get("duplicate_files_skipped", []),
            organization_result.get("copied_files", []),
        )

        handled_sources = {
            str(Path(item["source"]).resolve())
            for key in ("copied_files", "skipped_files")
            for item in organization_result.get(key, [])
            if item.get("source")
        }
        handled_sources |= {
            STAGED_ORIGIN[s] for s in list(handled_sources) if s in STAGED_ORIGIN
        }
        handled = [
            p for p in (list(new_pdf_files) + list(new_non_pdf_files))
            if str(Path(p).resolve()) in handled_sources
        ]
        if handled:
            save_processed_source_pdfs(handled, clean_batch)

        reg["version"] += 1
        job["notice"] = (
            f"✅ Batch '{clean_batch}' finished processing. "
            "Open Stored Separate Batch to review it."
        )
        return {
            "destination": str(destination_folder),
            "non_pdf_found": len(new_non_pdf_files),
            "non_pdf_results": non_pdf_results,
            "non_pdf_errors": non_pdf_errors,
            "folder_status": organization_result.get("folder_status", {}),
            "source_file_count": source_file_count,
            "total_copied": organization_result.get("total_copied", 0),
            "total_errors": organization_result.get("total_errors", 0),
            "previously_processed": previously_processed_count,
            "skipped_files": organization_result.get("duplicate_files_skipped", []),
            "failed_deletions": organization_result.get("failed_duplicate_deletions", []),
        }
    finally:
        STAGED_ORIGIN.clear()
        shutil.rmtree(STAGING_FOLDER, ignore_errors=True)
        release_source_processing_lock()


def _master_worker(reg, selected_batches, master_path, new_master_name):
    job = reg["job"]

    def on_progress(index, total):
        job.update(phase="Adding to Master", done=index, total=total, current="")

    if new_master_name:
        result = phase_2_add_batches_to_master(selected_batches, new_master_name, on_progress)
        master_folder = result.get("master_folder")
    else:
        result = add_batches_to_existing_master(selected_batches, master_path, on_progress)
        master_folder = master_path

    if not result.get("success"):
        job["error"] = result.get("message", "Could not add to Master.")
        return None

    removed = []
    if REMOVE_BATCH_AFTER_MASTER and result.get("error_count", 0) == 0:
        for batch in selected_batches:
            try:
                shutil.rmtree(batch)
                clear_batch_history(Path(batch).name)
                removed.append(Path(batch).name)
            except OSError as error:
                result.setdefault("errors", []).append(f"Could not remove batch {Path(batch).name}: {error}")
    result["removed_batches"] = removed

    reg["version"] += 1
    job["notice"] = (
        f"✅ Added successfully to Master '{Path(master_folder).name}'. "
        "Open Stored Master to see it."
    )
    job["master_result"] = {"master": str(master_folder), "result": result}
    return None


def render_process_result(res):
    st.success("Document processing completed.")
    st.write(f"Destination: `{res['destination']}`")

    st.subheader("Non-PDF File Reading Results")
    c1, c2, c3 = st.columns(3)
    c1.metric("Non-PDF Files Found", res["non_pdf_found"])
    c2.metric("Successfully Read", len(res["non_pdf_results"]))
    c3.metric("Reading Errors", len(res["non_pdf_errors"]))

    if res["non_pdf_results"]:
        with st.expander("View Extracted Non-PDF Content"):
            for item in res["non_pdf_results"]:
                st.markdown(f"**{item['File']}**")
                st.text_area("Extracted content", item["Extracted Text"],
                             height=150, key=f"non_pdf_{item['File']}")
    if res["non_pdf_errors"]:
        with st.expander("View Non-PDF Reading Errors"):
            st.dataframe(pd.DataFrame(res["non_pdf_errors"]),
                         use_container_width=True, hide_index=True)

    st.subheader("Document Folder Status")
    for folder_name, count in res["folder_status"].items():
        if count > 0:
            st.success(f"{folder_name}: {count} document(s) copied.")
        else:
            st.info(f"{folder_name}: No matching documents found.")

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Files Found", res["source_file_count"])
    c2.metric("Files Copied", res["total_copied"])
    c3.metric("Errors", res["total_errors"])
    c4.metric("Previously Processed", res["previously_processed"])

    st.divider()
    st.subheader("Duplicate PDFs Successfully Skipped")
    st.metric("Files Skipped", len(res["skipped_files"]))
    if res["skipped_files"]:
        st.dataframe(pd.DataFrame(res["skipped_files"]),
                     use_container_width=True, hide_index=True)
    else:
        st.info("No identical duplicate PDF copies were Found.")
    if res["failed_deletions"]:
        st.warning("Some duplicate files could not be deleted.")
        st.dataframe(pd.DataFrame(res["failed_deletions"]),
                     use_container_width=True, hide_index=True)

    st.divider()
    st.header("Processed Folder Structure")
    phase_2_step_11_display_pdf_tree(Path(res["destination"]))

# ============================================================
# DEMO SOURCE FOLDER
# ============================================================

DEMO_SOURCE_FOLDER = (
    Path(__file__).resolve().parent
    / "parcel_demo_data"
    / "DEMO_SOURCE"
)
from demo_mode import run_demo_if_enabled

run_demo_if_enabled(
    _process_worker,
    start_job,
    acquire_source_processing_lock,
    release_source_processing_lock,
    DEMO_SOURCE_FOLDER,
    SEPARATE_BATCHES_FOLDER,
)
# Shown on every page: live progress while running, then the result message.
render_job_banner()


# ============================================================
# PROCESS SOURCE FOLDER
# ============================================================

if page == "Process Source Folder":

    st.title("📁 Parcel Document Management System")

    st.header("Process Source Folder")


    # ========================================================
    # SOURCE FOLDER
    # ========================================================

    source_folder = st.text_input(
        "Source Folder",
        placeholder=r"C:\Users\PC\Downloads\NOTHERN",
        key="source_folder"
    )


    # ========================================================
    # STEP 2 — SOURCE FOLDER DETECTION
    # ========================================================

    pdf_files = []
    non_pdf_files = []

    if source_folder.strip():

        source_path = Path(source_folder.strip())

        if not source_path.exists():

            st.error("Source folder not found.")

        elif not source_path.is_dir():

            st.error("The selected source is not a folder.")

        else:

             # ------------------------------------------------
            # DISCOVER SOURCE FILES
            # ------------------------------------------------

            supported_extensions = {
                ".txt", ".csv", ".docx", ".doc",
                ".xlsx", ".xlsm", ".xls",
                ".png", ".jpg", ".jpeg",
                ".tif", ".tiff", ".bmp", ".webp",
            }

            all_files = sorted(
                (
                    p for p in source_path.rglob("*")
                    if p.is_file()
                    and not p.name.startswith("~$")
                ),
                key=lambda x: str(x).lower()
            )

            pdf_files = [
                p for p in all_files
                if p.suffix.lower() == ".pdf"
            ]

            non_pdf_files = [
                p for p in all_files
                if p.suffix.lower() in supported_extensions
            ]

            st.success(f"Source folder found: `{source_path}`")

            st.info(
                f"{len(pdf_files)} PDF file(s) and "
                f"{len(non_pdf_files)} non-PDF file(s) found."
            )

            st.caption(
                f"Total supported files: "
                f"{len(pdf_files) + len(non_pdf_files):,}"
            )

            # ------------------------------------------------
            # DISCOVER SUPPORTED NON-PDF FILES
            # ------------------------------------------------

            supported_extensions = {
                ".txt",
                ".csv",
                ".docx",
                ".doc",
                ".xlsx",
                ".xlsm",
                ".xls",
                ".png",
                ".jpg",
                ".jpeg",
                ".tif",
                ".tiff",
                ".bmp",
                ".webp",
            }

            non_pdf_files = sorted(
                (
                    file_path
                    for file_path in source_path.rglob("*")
                    if file_path.is_file()
                    and file_path.suffix.lower() in supported_extensions
                ),
                key=lambda x: str(x).lower()
            )
            st.info(
                f"{len(non_pdf_files)} supported, Ttl. non-PDF file(s)."
            )

    # ========================================================
    # DESTINATION
    # ========================================================

    st.subheader("Destination")

    destination = "Separate Batch"

    st.info(
        "Documents will be processed into a Separate Batch."
    )

    st.subheader("Separate Batch")

    batch_name_input = st.text_input(
        "Batch name",
        placeholder="Enter batch name",
        key="batch_name_input"
    )

    batch_name = batch_name_input.strip()

    batch_action = None
    selected_batch_path = None

    if batch_name:
        selected_batch_path = (
            SEPARATE_BATCHES_FOLDER / batch_name
        )

        # ====================================================
        # CHECK WHETHER BATCH ALREADY EXISTS
        # ====================================================

        if selected_batch_path.exists():
            st.warning(
                f"Existing Separate Batch detected: `{batch_name}`"
            )

            st.caption(
                f"Location: `{selected_batch_path}`"
            )

            batch_action = st.radio(
                "Select action",
                [
                    "Open",
                    "Replace",
                    "Delete"
                ],
                key="existing_batch_action"
            )

            # -----------------------------------------------
            # OPEN
            # -----------------------------------------------

            if batch_action == "Open":
                st.info(
                    f"Existing batch `{batch_name}` will be opened "
                    "and the processed documents will be added to it."
                )

            # -----------------------------------------------
            # REPLACE
            # -----------------------------------------------

            elif batch_action == "Replace":
                st.warning(
                    f"Replacing `{batch_name}` will remove its "
                    "currently stored documents before processing."
                )

                confirm_replace = st.checkbox(
                    f"I understand that `{batch_name}` "
                    "will be replaced.",
                    key="confirm_batch_replace"
                )

                if not confirm_replace:
                    st.info(
                        "Confirm replacement before processing."
                    )

            # -----------------------------------------------
            # DELETE
            # -----------------------------------------------

            elif batch_action == "Delete":
                st.error(
                    f"⚠️ You are about to permanently delete "
                    f"the stored batch `{batch_name}`."
                )

                st.caption(
                    "The original source PDFs will NOT be deleted."
                )

                confirm_delete = st.checkbox(
                    f"Yes, I am sure I want to delete "
                    f"`{batch_name}`.",
                    key="confirm_batch_delete"
                )

                if confirm_delete:
                    delete_batch = st.button(
                        "🗑️ Yes, Delete Batch",
                        type="secondary",
                        key="delete_batch_button"
                    )

                    if delete_batch:
                        try:
                            import shutil

                            shutil.rmtree(selected_batch_path)
                            clear_batch_history(clean_folder_name(batch_name))

                            st.success(
                                f"Separate Batch `{batch_name}` "
                                "has been deleted."
                            )

                            st.rerun()

                        except Exception as error:
                            st.error(
                                f"Could not delete batch: {error}"
                            )

        # ====================================================
        # NEW BATCH
        # ====================================================

        else:
            st.success(
                f"New Separate Batch: `{batch_name}`"
            )

            st.caption(
                f"Location: `{selected_batch_path}`"
            )

            st.info(
                "This batch does not exist yet. "
                "Processing will create it automatically."
            )

# ========================================================
# PROCESS BUTTON
# ========================================================
    st.divider()

    if st.button("Process Source Folder", type="primary", key="process_source_folder"):
        if warn_if_busy():
            pass
        elif not pdf_files and not non_pdf_files:
            st.error("No supported files found in the source folder.")
        elif not batch_name:
            st.error("Please enter a batch name.")
        else:
            clean_batch = clean_folder_name(batch_name)
            source_file_count = len(pdf_files) + len(non_pdf_files)

            if batch_action == "Replace" and st.session_state.get("confirm_batch_replace", False):
                clear_batch_history(clean_batch)

            new_pdf_files, prev_pdfs = filter_unprocessed_source_pdfs(pdf_files, clean_batch)
            new_non_pdf_files, prev_other = filter_unprocessed_source_pdfs(non_pdf_files, clean_batch)
            previously_processed_count = len(prev_pdfs) + len(prev_other)

            if not new_pdf_files and not new_non_pdf_files:
                st.info(
                    f"There are no new documents to process "
                    f"({previously_processed_count} already in this batch)."
                )
            elif not acquire_source_processing_lock():
                st.warning(
                    "Another session is currently processing a Source Folder. "
                    "Please wait until it finishes."
                )
            else:
                destination_folder = phase_2_step_9_get_destination(
                    batch_name, batch_action,
                    st.session_state.get("confirm_batch_replace", False),
                )
                if destination_folder is None:
                    release_source_processing_lock()
                    st.error("Please complete the destination selection.")
                elif start_job(
                    "process",
                    f"Processing '{clean_batch}' "
                    f"({len(new_pdf_files) + len(new_non_pdf_files)} file(s))",
                    _process_worker,
                    new_pdf_files, new_non_pdf_files, destination_folder,
                    clean_batch, source_file_count, previously_processed_count,
                ):
                    st.rerun()
                else:
                    release_source_processing_lock()
                    warn_if_busy()

    # Result of the last finished processing (stays until cleared)
    _job = get_job_registry()["job"]
    if not _job["running"] and _job["kind"] == "process" and _job["result"]:
        render_process_result(_job["result"])
        if st.button("Clear result", key="clear_process_result"):
            _job["result"] = None
            st.rerun()
                
                                
# ============================================================
# STORED SEPARATE BATCH
# ============================================================
elif page == "Stored Separate Batch":

    st.title("📦 Stored Separate Batch")

    st.write(
        "verify and add stored to master "
        "Separate Batches to a Master."
    )
    st.warning(
    "Invoice and Receipt Numbers are Accurate, AmountsAreInaccurate, PleaseVerify."
    )
    # ========================================================
    # READ STORED BATCHES DIRECTLY FROM DISK
    # ========================================================

    SEPARATE_BATCHES_FOLDER.mkdir(
        parents=True,
        exist_ok=True
    )

    batch_folders = sorted(
        [
            item
            for item in SEPARATE_BATCHES_FOLDER.iterdir()
            if item.is_dir()
        ],
        key=lambda item: item.name.lower()
    )

    # ========================================================
    # SEARCH
    # ========================================================

    search_text = st.text_input(
        "Search Separate Batches",
        placeholder="Enter batch name...",
        key="stored_batch_search"
    ).strip().lower()

    if search_text:
        batch_folders = [
            batch
            for batch in batch_folders
            if search_text in batch.name.lower()
        ]

    # ========================================================
    # NO BATCHES
    # ========================================================

    if not batch_folders:

        if search_text:
            st.info(
                "No Separate Batches match your search."
            )
        else:
            st.info(
                "No Separate Batches have been stored yet."
            )

    else:

        st.write(
            f"**{len(batch_folders)} Separate Batch(es) found.**"
        )

        # ====================================================
        # EACH STORED BATCH
        # ====================================================

        for batch_path in batch_folders:

            st.markdown("---")

            pdf_count = count_stored_pdfs(batch_path)

            non_pdf_count = count_stored_non_pdfs(batch_path)

            stored_document_count = count_stored_documents(batch_path)

            verification = load_batch_verification(
                batch_path
            )

            verified_count = 0

            if verification:
                summary = verification.get(
                    "summary",
                    {}
                )
                verified_count = summary.get(
                    "total_documents",
                    0
                )

            # BATCH HEADER
            st.subheader(
                f"📦 {batch_path.name}"
            )

            st.caption(
                f"{pdf_count:,} PDF(s)  •  "
                f"{non_pdf_count:,} non-PDF document(s)  •  "
                f"{stored_document_count:,} total stored document(s)  •  "
                f"{verified_count:,} verified document record(s)"
            )

            # ------------------------------------------------
            # SELECT BATCH
            # ------------------------------------------------

            st.checkbox(
                "Select this batch",
                key=f"select_batch_{batch_path.name}"
            )

            # ------------------------------------------------
            # ACTIONS DIRECTLY UNDER THIS BATCH
            # ------------------------------------------------

            action_col1, action_col2, action_col3 = st.columns(3)

            with action_col1:

                if st.button(
                    "📂 Open",
                    key=f"open_batch_{batch_path.name}"
                ):

                    st.session_state["open_separate_batch"] = str(batch_path)
                    save_ui_state("open_separate_batch", str(batch_path))

                    st.rerun()

            with action_col2:

                if st.button(
                    "✏️ Rename",
                    key=f"rename_batch_{batch_path.name}"
                ):

                    st.session_state[
                        "rename_separate_batch"
                    ] = str(batch_path)

                    st.rerun()

            with action_col3:

                if st.button(
                    "🗑️ Delete",
                    key=f"delete_batch_{batch_path.name}"
                ):

                    st.session_state[
                        "delete_separate_batch"
                    ] = str(batch_path)

                    st.rerun()

            # ------------------------------------------------
            # RENAME
            # ------------------------------------------------

            if (
                st.session_state.get(
                    "rename_separate_batch"
                )
                == str(batch_path)
            ):

                st.info(
                    f"Rename batch: {batch_path.name}"
                )

                new_name = st.text_input(
                    "New batch name",
                    value=batch_path.name,
                    key=f"rename_input_{batch_path.name}"
                )

                rename_col1, rename_col2 = st.columns(2)

                with rename_col1:

                    if st.button(
                        "Save Rename",
                        type="primary",
                        key=f"save_rename_{batch_path.name}"
                    ):

                        success, message = (
                            rename_stored_folder(
                                batch_path,
                                new_name,
                                "Separate Batch"
                            )
                        )

                        if success:

                            st.session_state.pop(
                                "rename_separate_batch",
                                None
                            )

                            st.success(message)
                            st.rerun()

                        else:
                            st.error(message)

                with rename_col2:

                    if st.button(
                        "Cancel",
                        key=f"cancel_rename_{batch_path.name}"
                    ):

                        st.session_state.pop(
                            "rename_separate_batch",
                            None
                        )

                        st.rerun()

            # ------------------------------------------------
            # DELETE
            # ------------------------------------------------

            if (
                st.session_state.get(
                    "delete_separate_batch"
                )
                == str(batch_path)
            ):

                st.warning(
                    f"Delete '{batch_path.name}' "
                    "and all PDFs inside it?"
                )

                delete_col1, delete_col2 = st.columns(2)

                with delete_col1:

                    if st.button(
                        "🗑️ Yes, Delete",
                        type="primary",
                        key=f"confirm_delete_{batch_path.name}"
                    ):

                        success, message = (
                            delete_stored_folder(
                                batch_path,
                                "Separate Batch"
                            )
                        )

                        if success:

                            st.session_state.pop(
                                "delete_separate_batch",
                                None
                            )

                            st.success(message)
                            st.rerun()

                        else:
                            st.error(message)

                with delete_col2:

                    if st.button(
                        "Cancel",
                        key=f"cancel_delete_{batch_path.name}"
                    ):

                        st.session_state.pop(
                            "delete_separate_batch",
                            None
                        )

                        st.rerun()

            # ------------------------------------------------
            # OPEN
            # ------------------------------------------------

            if (
                st.session_state.get(
                    "open_separate_batch"
                )
                == str(batch_path)
            ):

                st.markdown(
                    f"### 📂 {batch_path.name}"
                )

                total_folder_pdfs = count_stored_pdfs(batch_path)

                st.write(
                    f"**Total PDFs in folder structure: "
                    f"{total_folder_pdfs}**"
                )

                if verification:

                    st.write("### Verification")

                    summary = verification.get(
                        "summary",
                        {}
                    )

                    st.write(
                        f"Verified documents: "
                        f"**{summary.get('total_documents', 0)}**"
                    )

                else:

                    st.info(
                        "No verification file is available "
                        "for this batch."
                    )
                # ------------------------------------------------
                # ALL / DUPLICATES + THREE DOCUMENT TABLES
                # ------------------------------------------------

                if verification:
                    documents = verification.get("documents", [])

                    def clean_value(value):
                        if value is None:
                            return ""
                        value = str(value).strip()
                        if value.lower() in {
                            "", "none", "null", "nan",
                            "unknown", "not found"
                        }:
                            return ""
                        return value

                    def normalized_amount(value):
                        value = clean_value(value)
                        if not value:
                            return ""

                        value = re.sub(
                            r"(?i)\bKES\b|\bKSHS?\b",
                            "",
                            value
                        ).replace(",", "").strip()

                        try:
                            return f"{Decimal(value):.2f}"
                        except (InvalidOperation, ValueError):
                            return value.upper()

                    def duplicate_key(values):
                        # Missing values cannot confirm a duplicate.
                        if any(not value for value in values):
                            return None
                        return tuple(
                            str(value).strip().upper()
                            for value in values
                        )
                    def build_table(records, fields, key_fields):
                        prepared = []
                        seen_keys = set()

                        for doc in records:
                            row = {
                                field: (
                                    normalized_amount(doc.get(source))
                                    if source == "bill_amount"
                                    else clean_value(doc.get(source))
                                )
                                for field, source in fields.items()
                            }

                            row["_key"] = duplicate_key([
                                (
                                    normalized_amount(doc.get(source))
                                    if source == "bill_amount"
                                    else clean_value(doc.get(source))
                                )
                                for source in key_fields
                            ])

                            # Keep the first matching record as OK.
                            if row["_key"] is None:
                                row["Status"] = "OK"

                            elif row["_key"] in seen_keys:
                                row["Status"] = "DUPLICATE"

                            else:
                                row["Status"] = "OK"
                                seen_keys.add(row["_key"])
                            row["Check"] = (
                                "" if doc.get("amount_check") in (None, "Verified")
                                else "CHECK AMOUNT"
                            )
                            prepared.append(row)

                        return prepared
                    

                
                    
                    block_records = [
                        doc for doc in documents
                        if doc.get("classification") == "Block + Plot"
                        and clean_value(doc.get("block_number"))
                        and clean_value(doc.get("plot_number"))
                    ]

                    receipt_records = [
                        doc for doc in documents
                        if (
                            doc.get("classification") == "Receipt"
                            or doc.get("document_type") == "Receipt"
                            or doc.get("receipt_number")
                        )
                    ]

                    invoice_records = [
                        doc for doc in documents
                        if (
                            doc.get("classification") == "Invoice"
                            or doc.get("document_type") == "Invoice"
                            or doc.get("invoice_number")
                        )
                    ]

                    block_rows = build_table(
                        block_records,
                        {
                            "Block": "block_number",
                            "Plot": "plot_number",
                            "Amount": "bill_amount",
                        },
                        [
                            "block_number",
                            "plot_number",
                            "bill_amount",
                        ],
                    )

                    receipt_rows = build_table(
                        receipt_records,
                        {
                            "Block": "block_number",
                            "Plot": "plot_number",
                            "Receipt No.": "receipt_number",
                            "Amount": "bill_amount",
                        },
                        [
                            "receipt_number",
                            "bill_amount",
                        ],
                    )


                    invoice_rows = build_table(
                        invoice_records,
                        {
                            "LR Number": "lr_number",
                            "Block": "block_number",
                            "Plot": "plot_number",
                            "Invoice No.": "invoice_number",
                            "Amount": "bill_amount",
                        },
                        ["invoice_number"],
                    )
                    for row in invoice_rows:
                        if row.get("Amount") is None or str(row.get("Amount")).strip() == "":
                            row["Amount"] = "CHECK AMOUNT"
                    view_mode = st.radio(
                        "Display records",
                        ["ALL", "DUPLICATES"],
                        horizontal=True,
                        key=f"duplicate_view_{batch_path.name}",
                        label_visibility="collapsed",
                    )

                    def display_table(title, rows, columns):
                        st.markdown(f"#### {title}")

                        visible_rows = [
                            {column: row.get(column, "") for column in columns}
                            for row in rows
                            if view_mode == "ALL" or row.get("Status") == "DUPLICATE"
                        ]

                        if visible_rows:
                            df = pd.DataFrame(visible_rows, columns=columns)

                            if "LR Number" in df.columns:
                                styled_df = df.style.map(
                                    lambda value: (
                                        "color: red; font-weight: bold;"
                                        if value and str(value).strip()
                                        else ""
                                    ),
                                    subset=["LR Number"],
                                )
                                st.dataframe(
                                    styled_df,
                                    use_container_width=True,
                                    hide_index=True,
                                )
                            else:
                                st.dataframe(
                                    df,
                                    use_container_width=True,
                                    hide_index=True,
                                )

                        elif view_mode == "DUPLICATES":
                            st.info(f"No confirmed duplicates in {title.lower()}.")
                        else:
                            st.info(f"No records available for {title.lower()}.")

                    display_table(
                        "Block / Plot",
                        block_rows,
                        ["Block", "Plot", "Amount", "Status"],
                    )

                    display_table(
                        "Receipts",
                        receipt_rows,
                        ["Receipt No.", "Amount", "Status"],
                    )

                    display_table(
                        "Invoices",
                        invoice_rows,
                        ["Invoice No.", "Amount", "Status",],
                    )

                    st.caption(
                        "Invoices and receipts are duplicates when their "
                        "document numbers match. Block and Plot bills are "
                        "duplicates when Block, Plot, and Amount match."
                    )
                    st.markdown("### 🔎 Document Record Checks")
                    st.caption(
                        "These tables display document information for review."
                        "Matching identifiers or amounts do not cause PDF files to be deleted. "
                        "Only identical PDF file contents are eligible for duplicate deletion by being Skipped."
                    )
                    
                # RESULTS — directly below Duplicate Detection

                else:
                    st.info(
                        "No saved verification results are available. "
                        "Reprocess this batch to generate them."
                    )

                summary = (
                    verification.get("summary", {})
                    if verification
                    else {}
                )

                skipped_count = summary.get("duplicate_pdfs_skipped", 0)

                skipped_files = (
                    verification.get("duplicate_files_skipped", [])
                    if verification
                    else []
                )

                if verification:
                    remaining_count = max(
                        summary.get("total_documents", 0) - skipped_count, 0
                    )
                else:
                    remaining_count = count_stored_pdfs(batch_path)

                st.markdown("### Results")

                result_col1, result_col2 = st.columns(2)

                with result_col1:
                    st.metric("PDFs Skipped", skipped_count)

                with result_col2:
                    st.metric("PDFs Remaining", remaining_count)

                if skipped_files:
                    st.dataframe(
                        pd.DataFrame(skipped_files),
                        use_container_width=True,
                        hide_index=True
                    )
                else:
                    st.info(
                        "No identical duplicate PDF copies were skipped."
                    )

                st.markdown("### 📂 Folder Structure")

                total_folder_pdfs = count_stored_pdfs(batch_path)

                st.metric(
                    label="Total PDFs in Folder Structure",
                    value=total_folder_pdfs,
                )
                if st.button("🧹 Remove alike copies (_1, _2 ...)",
                             key=f"dedupe_batch_{batch_path.name}"):
                    if not warn_if_busy():
                        with st.spinner("Comparing numbered copies..."):
                            removed_copies = remove_alike_numbered_copies(batch_path)
                        bump_storage_version()
                        st.success(f"{len(removed_copies)} alike copy(ies) removed.")
                phase_2_step_11_display_pdf_tree(batch_path)
                if st.button(
                    "📦 Create client package (ZIP)",
                    key=f"make_package_{batch_path.name}"
                ):
                    with st.spinner("Building the ZIP. This can take a few minutes for thousands of PDFs..."):
                        ok, message = build_client_package(batch_path)
                    if ok:
                        st.success(message)
                    else:
                        st.error(message)
                if st.button("Close", key=f"close_batch_{batch_path.name}"):
                    st.session_state.pop("open_separate_batch", None)
                    save_ui_state("open_separate_batch", None)
                    st.rerun()
                # ------------------------------------------------
                # DISPLAY INVOICE, RECEIPT AND DUPLICATE RESULTS
                # ------------------------------------------------




        # ====================================================
        # SELECTED BATCHES
        # ====================================================

        selected_batches = [
            batch_path
            for batch_path in batch_folders
            if st.session_state.get(
                f"select_batch_{batch_path.name}",
                False
            )
        ]

        # ====================================================
        # ADD SELECTED BATCHES TO MASTER
        # ====================================================

        if selected_batches:

            st.markdown("---")

            st.subheader(
                "Add Selected Batches to Master"
            )

            st.info(
                f"{len(selected_batches)} "
                f"Separate Batch(es) selected."
            )

            MASTERS_FOLDER.mkdir(parents=True, exist_ok=True)

            existing_masters = sorted(
                [item for item in MASTERS_FOLDER.iterdir() if item.is_dir()],
                key=lambda item: item.name.lower()
            )

            # ------------------------------------------------
            # ONE BATCH
            # ------------------------------------------------

            if len(selected_batches) == 1:

                st.caption(
                    "One batch is selected. It can only be "
                    "added to an existing Master."
                )
                if not existing_masters:

                    st.warning("No existing Master is available.")

                else:

                    selected_master = st.selectbox(
                        "Select Existing Master",
                        existing_masters,
                        format_func=lambda path: path.name,
                        key="single_batch_existing_master"
                    )

                    if st.button(
                        "➕ Add to Existing Master",
                        type="primary",
                        key="add_one_batch_existing_master",
                    ):
                        if not warn_if_busy():
                            if start_job(
                                "master",
                                f"Adding '{selected_batches[0].name}' to Master '{selected_master.name}'",
                                _master_worker, selected_batches, selected_master, None,
                            ):
                                st.rerun()
                # ------------------------------------------------
            # TWO OR MORE BATCHES
            # ------------------------------------------------
            else:

                choices = ["Create New Master"]
                if existing_masters:
                    choices.append("Add to Existing Master")

                master_choice = st.radio(
                    "Where should these batches go?",
                    choices,
                    horizontal=True,
                    key="multi_batch_choice"
                )

                new_name = None
                selected_master = None

                if master_choice == "Create New Master":
                    new_name = st.text_input(
                        "New Master name",
                        key="multi_batch_new_master"
                    ).strip()
                    button_label = "➕ Create Master"
                else:
                    selected_master = st.selectbox(
                        "Select Existing Master",
                        existing_masters,
                        format_func=lambda path: path.name,
                        key="multi_batch_existing_master"
                    )
                    button_label = "➕ Add to Existing Master"

                if st.button(
                    button_label,
                    type="primary",
                    key="add_many_batches_to_master"
                ):
                    if master_choice == "Create New Master" and not clean_folder_name(new_name):
                        st.error("Please enter a Master name.")
                    elif not warn_if_busy():
                        target = new_name or selected_master.name
                        if start_job(
                            "master",
                            f"Adding {len(selected_batches)} batches to Master '{target}'",
                            _master_worker, selected_batches, selected_master, new_name,
                        ):
                            st.rerun()                
                                
    render_master_merge_result()
        
# ============================================================
# STORED MASTERS
# ============================================================

elif page == "Stored Master":

    st.title("🗂️ Stored Master")

    st.write(
        "View, open, rename, or delete stored Masters."
    )

    # ========================================================
    # READ MASTERS DIRECTLY FROM DISK
    # ========================================================

    MASTERS_FOLDER.mkdir(
        parents=True,
        exist_ok=True
    )

    master_folders = sorted(
        [
            item
            for item in MASTERS_FOLDER.iterdir()
            if item.is_dir()
        ],
        key=lambda item: item.name.lower()
    )

    # ========================================================
    # SEARCH
    # ========================================================

    search_text = st.text_input(
        "Search Masters",
        placeholder="Enter Master name...",
        key="stored_master_search"
    ).strip().lower()

    if search_text:

        master_folders = [
            master
            for master in master_folders
            if search_text in master.name.lower()
        ]

    # ========================================================
    # NO MASTERS
    # ========================================================

    if not master_folders:

        if search_text:

            st.info(
                "No Masters match your search."
            )

        else:

            st.info(
                "No Masters have been stored yet."
            )

    else:

        st.write(
            f"**{len(master_folders)} Master(s) found.**"
        )

        # ====================================================
        # EACH MASTER
        # ====================================================

        for master_path in master_folders:

            st.markdown("---")

            pdf_count = count_stored_pdfs(
                master_path
            )

            # ------------------------------------------------
            # MASTER HEADER
            # ------------------------------------------------

            st.subheader(
                f"🗂️ {master_path.name}"
            )

            st.caption(
                f"{pdf_count} PDF(s)"
            )

            # ------------------------------------------------
            # ACTIONS DIRECTLY UNDER MASTER
            # ------------------------------------------------

            action_col1, action_col2, action_col3 = st.columns(3)

            with action_col1:

                if st.button(
                    "📂 Open",
                    key=f"open_master_{master_path.name}"
                ):

                    st.session_state[
                        "open_stored_master"
                    ] = str(master_path)

                    st.rerun()

            with action_col2:

                if st.button(
                    "✏️ Rename",
                    key=f"rename_master_{master_path.name}"
                ):

                    st.session_state[
                        "rename_stored_master"
                    ] = str(master_path)

                    st.rerun()

            with action_col3:

                if st.button(
                    "🗑️ Delete",
                    key=f"delete_master_{master_path.name}"
                ):

                    st.session_state[
                        "delete_stored_master"
                    ] = str(master_path)

                    st.rerun()

            # ------------------------------------------------
            # RENAME MASTER
            # ------------------------------------------------

            if (
                st.session_state.get(
                    "rename_stored_master"
                )
                == str(master_path)
            ):

                st.info(
                    f"Rename Master: {master_path.name}"
                )

                new_name = st.text_input(
                    "New Master name",
                    value=master_path.name,
                    key=f"rename_master_input_{master_path.name}"
                )

                rename_col1, rename_col2 = st.columns(2)

                with rename_col1:

                    if st.button(
                        "Save Rename",
                        type="primary",
                        key=f"save_master_rename_{master_path.name}"
                    ):

                        success, message = (
                            rename_stored_folder(
                                master_path,
                                new_name,
                                "Master"
                            )
                        )

                        if success:

                            st.session_state.pop(
                                "rename_stored_master",
                                None
                            )

                            st.success(message)
                            st.rerun()

                        else:

                            st.error(message)

                with rename_col2:

                    if st.button(
                        "Cancel",
                        key=f"cancel_master_rename_{master_path.name}"
                    ):

                        st.session_state.pop(
                            "rename_stored_master",
                            None
                        )

                        st.rerun()

            # ------------------------------------------------
            # DELETE MASTER
            # ------------------------------------------------

            if (
                st.session_state.get(
                    "delete_stored_master"
                )
                == str(master_path)
            ):

                st.warning(
                    f"Delete Master '{master_path.name}' "
                    "and all PDFs inside it?"
                )

                st.write(
                    "This permanently deletes the stored Master "
                    "and its contents."
                )

                delete_col1, delete_col2 = st.columns(2)

                with delete_col1:

                    if st.button(
                        "🗑️ Yes, Delete",
                        type="primary",
                        key=f"confirm_master_delete_{master_path.name}"
                    ):

                        success, message = (
                            delete_stored_folder(
                                master_path,
                                "Master"
                            )
                        )

                        if success:

                            st.session_state.pop(
                                "delete_stored_master",
                                None
                            )

                            st.success(message)
                            st.rerun()

                        else:

                            st.error(message)

                with delete_col2:

                    if st.button(
                        "Cancel",
                        key=f"cancel_master_delete_{master_path.name}"
                    ):

                        st.session_state.pop(
                            "delete_stored_master",
                            None
                        )

                        st.rerun()

            # ------------------------------------------------
            # OPEN MASTER
            # ------------------------------------------------

            if (
                st.session_state.get(
                    "open_stored_master"
                )
                == str(master_path)
            ):

                st.markdown(
                    f"### 📂 {master_path.name}"
                )

                st.write(
                    f"**{pdf_count} PDF(s)** stored in this Master."
                )
                # ------------------------------------------------
                # MASTER FOLDER STRUCTURE SUMMARY
                # ------------------------------------------------

                master_pdf_files = sorted(
                    [p for p in master_path.rglob("*") if p.is_file() and is_supported_file(p)],
                    key=lambda path: [
                        int(part) if part.isdigit() else part.lower()
                        for part in re.split(
                            r"(\d+)",
                            path.relative_to(master_path).as_posix()
                        )
                    ]
                )

                block_folders = sorted(
                    [
                        folder
                        for folder in master_path.iterdir()
                        if folder.is_dir()
                        and folder.name.isdigit()
                    ],
                    key=lambda folder: int(folder.name)
                )

                st.markdown("### 📊 Master Structure Summary")

                summary_col1, summary_col2 = st.columns(2)

                with summary_col1:
                    st.metric(
                        "PDF Files",
                        len(master_pdf_files)
                    )

                with summary_col2:
                    st.metric(
                        "Numeric Block Folders",
                        len(block_folders)
                    )
                # ------------------------------------------------
                # MASTER ZIP PACKAGE
                # ------------------------------------------------

                st.markdown("### 📦 Master ZIP Package")

                if st.button(
                    "🔄 Generate / Refresh Master ZIP",
                    key=f"refresh_master_zip_{master_path.name}"
                ):
                    with st.spinner("Preparing Master ZIP package..."):
                        package_success, package_message = (
                            build_master_package(master_path)
                        )

                    if package_success:
                        st.success(package_message)
                    else:
                        st.warning(package_message)

                package_path = (
                    BASE_FOLDER
                    / "CLIENT PACKAGES"
                    / f"{master_path.name} (Master).zip"
                )

                if package_path.is_file():
                    with open(package_path, "rb") as zip_file:
                        st.download_button(
                            label="⬇️ Download Master ZIP Package",
                            data=zip_file.read(),
                            file_name=package_path.name,
                            mime="application/zip",
                            key=f"stored_master_download_{master_path.name}",
                        )
                else:
                    st.info(
                        "No ZIP package exists yet. "
                        "Generate one to make it available for download."
                    )
                if st.button("🧹 Remove alike copies (_1, _2 ...)",
                             key=f"dedupe_master_{master_path.name}"):
                    if not warn_if_busy():
                        with st.spinner("Comparing numbered copies..."):
                            removed_copies = remove_alike_numbered_copies(master_path)
                            rebuild_master_index(master_path)
                        bump_storage_version()
                        st.success(f"{len(removed_copies)} alike copy(ies) removed.")
                # Read actual saved Master from disk
                phase_2_step_11_display_pdf_tree(
                    master_path
                )

                if st.button(
                    "Close",
                    key=f"close_master_{master_path.name}"
                ):

                    st.session_state.pop(
                        "open_stored_master",
                        None
                    )

                    st.rerun()
