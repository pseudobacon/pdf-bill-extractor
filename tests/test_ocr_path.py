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

import json
import re
import shutil

import pandas as pd
import pytest

import extractpdfs
import make_fixtures as fx
from conftest import InlineExecutor, ocr_normalise
from test_golden_report import OCR_GOLDEN_PATH, _fail_with_diff, normalized_ocr_report

needs_ocr_binaries = pytest.mark.skipif(
    shutil.which("pdftoppm") is None or shutil.which("tesseract") is None,
    reason="OCR path needs Poppler (pdftoppm) and Tesseract on PATH "
           "(see README); skipping keeps the suite hermetic",
)

# Tesseract can misread glyphs differently between versions; the shared
# normaliser in conftest folds the usual confusables so the tests track
# behaviour changes rather than one font's quirks.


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
    dumps = {p.name: p.read_text(encoding="utf-8")
             for p in sorted(extractpdfs.Config.DEBUG_DIR.glob("*.txt"))}
    return {
        "df": df,
        "dump": dumps["scan_fixture.txt"],
        "sandbox": sandbox,
        "normalized": normalized_ocr_report(df, extractpdfs.Config.OUTPUT_DIR, dumps),
    }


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
        assert ocr_normalise(str(row["line_description"])) == ocr_normalise(fx.LINE_DESCRIPTION)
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


@needs_ocr_binaries
def test_ocr_report_matches_golden(ocr_run):
    """OCR golden baseline: chosen source, parsed fields, normalized line
    items, statuses and filed layout — not the raw OCR text."""
    expected = json.loads(OCR_GOLDEN_PATH.read_text(encoding="utf-8"))
    actual = ocr_run["normalized"]
    if actual == expected:
        return
    _fail_with_diff(OCR_GOLDEN_PATH, expected, actual)
