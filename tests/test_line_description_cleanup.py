"""A fallback line item must not repeat its own amount inside its description.

A contract line on a scanned invoice arrives as "Hire Contract £120.00
£120.00": one item of 120.00. ``_TRAILING_AMOUNT_RE`` consumes only the trailing
figure, so the other copy used to sit in ``line_description`` next to a
``line_amount`` identical to it. Only that exact duplicate is dropped now.

Everything that carries information survives -- rates, unit prices, quantities,
references, bare numbers -- and the change is presentation only: amounts, VAT,
totals, statuses and the filed destination are pinned here as unchanged.
"""

import re
from pathlib import Path

import pandas as pd
import pytest

import extractpdfs
import make_fixtures as fx
from conftest import InlineExecutor, _sandbox_paths
from test_golden_report import _exceptions_sections


# ---------------------------------------------------------------------------
# extract_line_items(): the fallback branch is the only one that produced these
# ---------------------------------------------------------------------------
@pytest.mark.parametrize("detail, expected", [
    pytest.param("Service Contract Agreement £120.00 £120.00",
                 [("Service Contract Agreement", "120.00")],
                 id="duplicate-figure-dropped"),
    pytest.param("Boiler Replacement £1,250.00 £1,250.00",
                 [("Boiler Replacement", "1250.00")],
                 id="thousands-separator-still-a-duplicate"),
    pytest.param("Service Contract Agreement £120.00 £120.00\nHeat meter T100",
                 [("Service Contract Agreement Heat meter T100", "120.00")],
                 id="continuation-merges-into-the-cleaned-text"),
    pytest.param("Labour two hours at £60.00 £120.00",
                 [("Labour two hours at £60.00", "120.00")],
                 id="rate-unlike-the-amount-is-kept"),
    pytest.param("Pump Overhaul 250.00 250.00",
                 [("Pump Overhaul 250.00", "250.00")],
                 id="bare-number-is-kept"),
    pytest.param("Annual Fee = £0.00 (4 units at £5.83 per unit per month)",
                 [("Annual Fee = £0.00 (4 units at £5.83 per unit per month)", "0.00")],
                 id="zero-fee-unit-rate-is-kept"),
    pytest.param("Work £120.00 £120.00",
                 [("Work", "120.00")],
                 id="short-description-still-yields-an-item"),
    pytest.param("£120.00 £120.00",
                 [("£120.00", "120.00")],
                 id="description-is-never-emptied"),
])
def test_fallback_line_items(detail, expected):
    items = extractpdfs.extract_line_items(detail)
    assert [(i["line_description"], i["line_amount"]) for i in items] == expected


# ---------------------------------------------------------------------------
# End to end: the description text is all that moves
# ---------------------------------------------------------------------------
# Self-consistent so the reconciliation stays quiet: 120.00 + 20% = 144.00.
INVOICE_LINES = [
    ("ACME PROPERTY MANAGEMENT LTD", 72, 750),
    ("Unit 7, 12 Example Street, Metropolis", 72, 738),
    ("INVOICE", 72, 720),
    ("Invoice Number: ACME-2003", 72, 702),
    ("Invoice Date: 4th March 2024", 72, 690),
    ("Bill To: Example Client Ltd", 72, 678),
    ("Description", 72, 660),
    ("Flat 9 Example House", 72, 642),
    ("Total ex VAT", 72, 540),
    ("VAT 20%", 72, 528),
    ("Total Inc. VAT", 72, 516),
]
INVOICE_AMOUNTS = [
    ("120.00", 400, 540),
    ("24.00", 400, 528),
    ("144.00", 400, 516),
]
CONTRACT_LINE = "Hire Contract £120.00 £120.00"


def _run_invoice(tmp_path: Path, monkeypatch, name: str, contract_line: str) -> dict:
    """One hermetic pipeline run for `contract_line`, as a comparable dict."""
    base = tmp_path / name
    (base / "Input" / "2021").mkdir(parents=True)
    for attr, value in _sandbox_paths(base).items():
        monkeypatch.setattr(extractpdfs.Config, attr, value)
    monkeypatch.setattr(extractpdfs, "ensure_ocr_ready", lambda: None)
    monkeypatch.setattr(extractpdfs, "ProcessPoolExecutor", InlineExecutor)

    fx.build_text_pdf(
        base / "Input" / "2021" / "hire_contract.pdf",
        lines=INVOICE_LINES + [(contract_line, 72, 600)],
        amounts=INVOICE_AMOUNTS,
    )
    extractpdfs.main()

    df = pd.read_excel(extractpdfs.Config.OUTPUT_XLSX)
    out = extractpdfs.Config.OUTPUT_DIR
    cell = lambda v: "" if pd.isna(v) else re.sub(r"\s+", " ", str(v)).strip()
    return {
        "columns": list(df.columns),
        "rows": [{c: cell(v) for c, v in rec.items()} for rec in df.to_dict("records")],
        # includes the filed PDF, so this also pins the destination
        "output_files": sorted(str(p.relative_to(out)) for p in out.rglob("*") if p.is_file()),
        "exceptions": _exceptions_sections(out),
    }


def _derived_fields(report: dict) -> list:
    """Report rows minus the two text fields that legitimately differ here:
    ``line_description`` (the thing under test) and ``detail`` (the verbatim
    source text, which differs by construction between the two invoices).
    """
    skip = {"line_description", "detail"}
    return [{k: v for k, v in row.items() if k not in skip} for row in report["rows"]]


def test_only_the_description_text_changes(tmp_path, monkeypatch):
    """The cleaned row is exactly what the same invoice yields without the
    duplicated figure: same amounts, same statuses, same filed destination."""
    duplicated = _run_invoice(tmp_path, monkeypatch, "with_duplicate", CONTRACT_LINE)
    single = _run_invoice(tmp_path, monkeypatch, "without_duplicate", "Hire Contract £120.00")

    assert len(duplicated["rows"]) == len(single["rows"]) == 1
    assert duplicated["rows"][0]["line_description"] == "Hire Contract"
    assert "£" not in duplicated["rows"][0]["line_description"]
    assert duplicated["rows"][0]["line_description"] == single["rows"][0]["line_description"]

    assert _derived_fields(duplicated) == _derived_fields(single)
    assert duplicated["columns"] == single["columns"]
    assert duplicated["output_files"] == single["output_files"]
    assert duplicated["exceptions"] == single["exceptions"]


def test_amounts_vat_and_statuses_are_unchanged(tmp_path, monkeypatch):
    report = _run_invoice(tmp_path, monkeypatch, "pinned", CONTRACT_LINE)
    row = report["rows"][0]
    amounts = lambda *keys: tuple(round(float(row[k]), 2) for k in keys)
    assert amounts("line_amount", "vat_amount", "line_total", "invoice_amount") == (
        120.00, 24.00, 144.00, 144.00)
    assert report["exceptions"]["Mismatches"] == "none"
    assert report["exceptions"]["Missing Data"] == "none"
    assert any(p.name == "hire_contract.pdf" and p.parent.name != "Failed"
               for p in Path(extractpdfs.Config.OUTPUT_DIR).rglob("*.pdf")), "filed destination moved"
