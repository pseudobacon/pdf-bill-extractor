"""OCR-path integration test.

Exercises the real OCR branch of the pipeline (image-only PDF -> Poppler
renders pages -> Tesseract -> field parsing -> Excel/HTML reports).

Skips automatically when the external binaries are missing, so the main
test suite stays hermetic and green without Poppler/Tesseract installed.
Run it deliberately with:

    brew install poppler tesseract        # or the README's Linux/Windows steps
    python -m pytest tests/test_ocr_path.py -v

The fixture is generated at test time from tests/make_fixtures.py — no
binary fixture is checked in.
"""

import re
from pathlib import Path
import shutil

import pandas as pd
import pytest

import extractpdfs
import make_fixtures as fx
from conftest import InlineExecutor

needs_ocr_binaries = pytest.mark.skipif(
    shutil.which("pdftoppm") is None or shutil.which("tesseract") is None,
    reason="OCR path needs Poppler (pdftoppm) and Tesseract on PATH "
           "(see README); skipping keeps the suite hermetic",
)

# Tesseract can misread glyphs differently between versions; normalise the
# usual confusables before comparing, so the test tracks behaviour changes
# rather than one font's quirks.
_CONFUSABLES = str.maketrans({"O": "0", "o": "0", "I": "1", "l": "1",
                              "i": "1", "S": "5", "s": "5", "B": "8", "|": "1"})


def _ocr_normalise(text: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", text.upper().translate(_CONFUSABLES))


@pytest.fixture
def ocr_run(sandbox, monkeypatch, tmp_path):
    """Run the real pipeline end to end over one scanned (image-only) PDF."""
    pdf = fx.build_scanned_pdf(sandbox / "Input" / "2024" / "scan_fixture.pdf")
    assert pdf.is_file()

    # Guard: the fixture must have no text layer, or this would test the
    # pdfplumber path instead of OCR.
    from pdf_text import extract_text_pdf
    assert extract_text_pdf(pdf).strip() == "", "fixture unexpectedly has a text layer"

    monkeypatch.setattr(extractpdfs, "ProcessPoolExecutor", InlineExecutor)
    extractpdfs.main()

    xlsx = sandbox / "Output" / "invoice_extraction.xlsx"
    assert xlsx.is_file(), "pipeline produced no Excel report"
    df = pd.read_excel(xlsx)
    dump = sandbox / "_debug" / "scan_fixture.txt"
    return {"df": df, "dump": dump.read_text(encoding="utf-8"), "sandbox": sandbox}


@needs_ocr_binaries
class TestOcrPath:
    def test_ocr_source_was_used(self, ocr_run):
        assert "CHOSEN_SOURCE: ocr" in ocr_run["dump"]

    def test_invoice_number_extracted(self, ocr_run):
        assert "invoice_number: " + fx.INVOICE_NUMBER in ocr_run["dump"]
        assert fx.INVOICE_NUMBER in ocr_run["df"]["invoice_number"].astype(str).tolist()

    def test_date_and_amount_extracted(self, ocr_run):
        row = ocr_run["df"].iloc[0]
        assert str(row["invoice_date"]) == "04/02/24"
        assert float(row["invoice_amount"]) == 150.00

    def test_line_item_extracted_from_ocr_text(self, ocr_run):
        row = ocr_run["df"].iloc[0]
        assert _ocr_normalise(str(row["line_description"])) == _ocr_normalise(fx.LINE_DESCRIPTION)
        assert float(row["line_amount"]) == 125.00
        assert float(row["line_total"]) == 150.00

    def test_reports_written_and_pdf_filed(self, ocr_run):
        out = ocr_run["sandbox"] / "Output"
        assert (out / "invoice_extraction.html").is_file()
        assert (out / "extraction_exceptions.html").is_file()
        assert (out / "2024" / "scan_fixture.pdf").is_file()

    def test_no_exceptions_raised_for_clean_ocr_invoice(self, ocr_run):
        html = (ocr_run["sandbox"] / "Output" / "extraction_exceptions.html").read_text(encoding="utf-8")
        for section in ("Errors", "Missing Data", "Mismatches"):
            block = re.search(r"<h2>" + section + r"</h2>\s*(.*?)(?=</div>)", html, re.S)
            assert block is not None, section
            assert "None." in block.group(1), f"{section} should be empty: {block.group(1)[:200]}"
