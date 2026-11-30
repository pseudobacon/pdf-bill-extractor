"""Text extraction shared by extractpdfs.py and classifypdfs.py.

Two sources:
  * extract_text_pdf  -- the PDF's embedded text layer (fast, via pdfplumber)
  * extract_text_ocr  -- Tesseract OCR of rendered pages (slow, for scans)
"""

import os
import re
import tempfile
from pathlib import Path

# Tesseract multi-threads each page via OpenMP. We already run one OCR job per
# worker process, so letting each one also spawn a thread per core
# oversubscribes the CPU and makes the whole run slower. Must be set before
# tesseract is launched; a user-provided value wins.
os.environ.setdefault("OMP_THREAD_LIMIT", "1")

import pdfplumber
import pytesseract
from pdf2image import convert_from_path

from ocr_deps import poppler_path

OCR_DPI = 300

_SPACES_RE = re.compile(r"[ \t]+")
_BLANK_LINES_RE = re.compile(r"\n{3,}")


def clean_text(text: str) -> str:
    text = text.replace("\r", "\n")
    text = _SPACES_RE.sub(" ", text)
    return _BLANK_LINES_RE.sub("\n\n", text).strip()


def get_lines(text: str):
    return [x.strip() for x in text.splitlines() if x.strip()]


def extract_text_pdf(pdf_path: Path) -> str:
    parts = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            txt = page.extract_text(layout=True) or ""
            if txt.strip():
                parts.append(txt)
            # pdfplumber caches every parsed page on the document; release it
            # so long PDFs don't hold all pages in memory at once.
            page.close()
    return clean_text("\n".join(parts))


def extract_text_ocr(pdf_path: Path, config: str = "") -> str:
    """OCR every page of a PDF.

    Pages are rendered to grayscale image files in a temp directory and OCR'd
    one at a time, instead of decoding every page into RAM as a full-colour
    300 DPI image up front (~25 MB per page). Tesseract converts to grayscale
    internally, so the result is the same.
    """
    parts = []
    with tempfile.TemporaryDirectory(prefix="ocr_") as tmp:
        page_files = convert_from_path(
            str(pdf_path),
            dpi=OCR_DPI,
            grayscale=True,
            output_folder=tmp,
            paths_only=True,
            poppler_path=poppler_path(),
        )
        for page_file in page_files:
            txt = pytesseract.image_to_string(page_file, config=config)
            if txt.strip():
                parts.append(txt)
    return clean_text("\n".join(parts))
