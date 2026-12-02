"""Integration tests for extractpdfs.main().

The post-extraction pipeline (dedupe, classify, copy to Output/, Excel +
HTML + exceptions reports) is run end to end with the real copy and
report code; only PDF extraction is stubbed (process_pdf returns canned
results and the process pool is replaced by an in-process executor), so
the tests need no network, no OCR binaries and no real PDFs.
"""

from pathlib import Path

import pandas as pd

import extractpdfs
from conftest import InlineExecutor


def _stub_pipeline(sandbox, monkeypatch, make_result):
    (sandbox / "Input" / "2021" / "keep.pdf").write_bytes(b"%PDF-1.4 stub")
    (sandbox / "Input" / "2021" / "broken.pdf").write_bytes(b"%PDF-1.4 stub")

    monkeypatch.setattr(extractpdfs, "ProcessPoolExecutor", InlineExecutor)

    def fake_process(pdf_path_str):
        rel = str(Path(pdf_path_str).relative_to(sandbox))
        if Path(rel).name == "keep.pdf":
            return make_result(rel, "INV-1", "2021-02-04", 120.00)
        return make_result(rel, "INV-2", "2021-03-05", 99.90)

    monkeypatch.setattr(extractpdfs, "process_pdf", fake_process)


def test_main_writes_reports_and_files_pdfs(sandbox, monkeypatch, make_result):
    _stub_pipeline(sandbox, monkeypatch, make_result)

    extractpdfs.main()

    out = sandbox / "Output"
    assert (out / "2021" / "keep.pdf").is_file()
    assert (out / "2021" / "broken.pdf").is_file()

    xlsx = pd.read_excel(out / "invoice_extraction.xlsx")
    files = dict(zip(xlsx["invoice_number"], xlsx["file"]))
    # Successful copies are referenced relative to Output/
    assert files["INV-1"] == "2021/keep.pdf"
    assert files["INV-2"] == "2021/broken.pdf"

    assert (out / "invoice_extraction.html").is_file()
    assert (out / "extraction_exceptions.html").is_file()


def test_master_copy_failure_does_not_abort_reports(
    sandbox, monkeypatch, make_result, capsys
):
    _stub_pipeline(sandbox, monkeypatch, make_result)

    real_copy = extractpdfs.copy_pdf_to_output

    def flaky_copy(source_rel_path, category, row=None):
        if source_rel_path.endswith("broken.pdf"):
            raise PermissionError(13, "simulated: disk full")
        return real_copy(source_rel_path, category, row)

    monkeypatch.setattr(extractpdfs, "copy_pdf_to_output", flaky_copy)

    # Must not raise even though one master copy fails.
    extractpdfs.main()

    out = sandbox / "Output"

    # The good copy still lands in Output/; the failed one stays in Input/.
    assert (out / "2021" / "keep.pdf").is_file()
    assert not (out / "2021" / "broken.pdf").exists()

    # The report is still written, and the failed invoice keeps its row
    # with the original input path in the file column.
    xlsx = pd.read_excel(out / "invoice_extraction.xlsx")
    files = dict(zip(xlsx["invoice_number"], xlsx["file"]))
    assert files["INV-1"] == "2021/keep.pdf"
    assert files["INV-2"] == "Input/2021/broken.pdf"

    # The failure is surfaced in the exceptions report with the exception.
    exceptions = (out / "extraction_exceptions.html").read_text(encoding="utf-8")
    assert "Copy to Output failed" in exceptions
    assert "broken.pdf" in exceptions
    assert "PermissionError" in exceptions

    # And a clear, actionable error went to the console.
    printed = capsys.readouterr().out
    assert "ERROR:" in printed
    assert "broken.pdf" in printed
    assert "disk full" in printed
