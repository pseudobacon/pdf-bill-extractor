"""Shared fixtures: point extractpdfs.Config at a throwaway directory tree.

Tests must never touch the real Input/, Output/ or _debug/ directories, so
every Config path is monkeypatched to live under pytest's tmp_path.
"""

import re
from pathlib import Path

import pytest

import extractpdfs

# Tesseract misreads glyphs differently between versions and fonts; normalise
# the usual confusables before comparing OCR-derived text, so tests track
# behaviour changes rather than one font's quirks.
_OCR_CONFUSABLES = str.maketrans({"O": "0", "o": "0", "I": "1", "l": "1",
                                  "i": "1", "S": "5", "s": "5", "B": "8", "|": "1"})


def ocr_normalise(text) -> str:
    """Collapse OCR-derived text to alphanumerics with glyph swaps unified."""
    return re.sub(r"[^A-Z0-9]", "", str(text).upper().translate(_OCR_CONFUSABLES))


def _sandbox_paths(base: Path) -> dict:
    """Config attribute -> sandbox location under `base`."""
    return {
        "BASE_DIR": base,
        "INPUT_DIR": base / "Input",
        "OUTPUT_DIR": base / "Output",
        "DUPLICATES_DIR": base / "Output" / "Duplicates",
        "INDIVIDUAL_FLATS_DIR": base / "Output" / "Individual Flats",
        "NOT_MORELLO_DIR": base / "Output" / "Not Morello",
        "FAILED_DIR": base / "Output" / "Failed",
        "DEBUG_DIR": base / "_debug",
        "OUTPUT_XLSX": base / "Output" / "invoice_extraction.xlsx",
        "OUTPUT_HTML": base / "Output" / "invoice_extraction.html",
        "EXCEPTIONS_HTML": base / "Output" / "extraction_exceptions.html",
    }


def make_sandbox(base: Path) -> None:
    """Point extractpdfs.Config at `base` permanently (for standalone scripts)."""
    for name, value in _sandbox_paths(base).items():
        setattr(extractpdfs.Config, name, value)


@pytest.fixture
def sandbox(tmp_path, monkeypatch):
    """A fake project root with an empty Input/ under a temp directory."""
    base = tmp_path / "project"
    (base / "Input" / "2021").mkdir(parents=True)

    for name, value in _sandbox_paths(base).items():
        monkeypatch.setattr(extractpdfs.Config, name, value)

    # OCR binaries are not required: the pipeline under test uses the
    # text-layer path only, and the tests stub extraction where needed.
    monkeypatch.setattr(extractpdfs, "ensure_ocr_ready", lambda: None)
    return base


@pytest.fixture
def make_result():
    """Build a process_pdf()-shaped result with one consistent line item.

    line_amount + vat_amount always equals invoice_amount so the
    mismatch check in the exceptions report stays quiet.
    """

    def _make(rel_path, invoice_number, date, amount):
        line = round(amount - amount * 0.20, 2)
        vat = round(amount - line, 2)
        return {
            "pdf": rel_path,
            "rows": [{
                "file": "",
                "document_type": "invoice",
                "invoice_date": date,
                "invoice_number": invoice_number,
                "credit_number": "",
                "invoice_amount": f"{amount:.2f}",
                "detail": "",
                "line_description": "Time Charges",
                "category": "Routine",
                "line_amount": f"{line:.2f}",
                "vat_amount": f"{vat:.2f}",
                "line_total": f"{amount:.2f}",
                "in_scope": "Y",
                "line_index": 1,
            }],
            "error": None,
            "missing_fields": [],
        }

    return _make


class InlineExecutor:
    """Drop-in stand-in for ProcessPoolExecutor that runs in-process.

    Keeps the pipeline tests hermetic: no child processes, no worker
    re-import of the module (which would see the real Config paths).
    """

    def __init__(self, *args, **kwargs):
        pass

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False

    def submit(self, fn, *args, **kwargs):
        import concurrent.futures as cf
        future = cf.Future()
        try:
            future.set_result(fn(*args, **kwargs))
        except BaseException as e:
            future.set_exception(e)
        return future
