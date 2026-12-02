"""Golden-output check for the text-layer extraction path.

Runs the real pipeline end to end over a deterministic synthetic invoice and
compares a *normalized* view of the reports (columns + rows, the filed-PDF
layout, dashboard structure, exceptions sections) against the checked-in
baseline in tests/golden/report_golden.json.

Hermetic: the fixture has a text layer, so no Poppler/Tesseract needed, no
network, no private data.

When an output change is intentional, re-baseline with:

    python tests/update_golden.py

and review the diff it prints before committing.
"""

import json
import re
from pathlib import Path

import pandas as pd
import pytest

import extractpdfs
import make_fixtures as fx
from conftest import InlineExecutor

GOLDEN_PATH = Path(__file__).resolve().parent / "golden" / "report_golden.json"

EXCEPTION_SECTIONS = [
    "Duplicate Filenames", "Duplicate Invoice Numbers & Amounts",
    "Errors", "Missing Data", "Mismatches",
]


def _cell(value) -> str:
    """A cell as reported: blank for NaN/None, whitespace collapsed."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    if pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def normalized_report(root: Path) -> dict:
    """Run the pipeline over the synthetic invoice and normalize its reports."""
    fx.build_text_pdf(root / "Input" / "2024" / "golden_text.pdf")
    extractpdfs.main()

    out = extractpdfs.Config.OUTPUT_DIR
    df = pd.read_excel(extractpdfs.Config.OUTPUT_XLSX)
    rows = [{col: _cell(rec[col]) for col in df.columns} for rec in df.to_dict("records")]

    output_files = sorted(
        str(p.relative_to(out)) for p in out.rglob("*") if p.is_file()
    )

    dashboard = (out / "invoice_extraction.html").read_text(encoding="utf-8")
    headers = re.findall(r"<th>(.*?)</th>", dashboard, re.S)
    body_rows = len(re.findall(r"<tr><td>", dashboard))

    exceptions = (out / "extraction_exceptions.html").read_text(encoding="utf-8")
    sections = {}
    for name in EXCEPTION_SECTIONS:
        block = re.search(r"<h2>" + name + r"</h2>\s*(.*?)(?=</div>)", exceptions, re.S)
        if block is None:
            sections[name] = "MISSING SECTION"
        elif "<table>" in block.group(1):
            sections[name] = f"{block.group(1).count('<tr><td>')} row(s)"
        else:
            sections[name] = "none"

    return {
        "columns": list(df.columns),
        "rows": rows,
        "output_files": output_files,
        "dashboard_headers": headers,
        "dashboard_body_rows": body_rows,
        "exceptions_sections": sections,
    }


def _dump(payload: dict) -> str:
    return json.dumps(payload, indent=2, sort_keys=True) + "\n"


@pytest.fixture
def actual(sandbox, monkeypatch):
    monkeypatch.setattr(extractpdfs, "ProcessPoolExecutor", InlineExecutor)
    return normalized_report(sandbox)


def test_columns_are_stable(actual):
    expected = json.loads(GOLDEN_PATH.read_text(encoding="utf-8"))
    assert actual["columns"] == expected["columns"], "report columns changed"


def test_extracted_fields_match_golden(actual):
    expected = json.loads(GOLDEN_PATH.read_text(encoding="utf-8"))
    assert actual["rows"] == expected["rows"], "extracted fields changed"


def test_output_file_layout_matches_golden(actual):
    expected = json.loads(GOLDEN_PATH.read_text(encoding="utf-8"))
    assert actual["output_files"] == expected["output_files"], "filed PDF/report layout changed"


def test_dashboard_and_exceptions_structure_match_golden(actual):
    expected = json.loads(GOLDEN_PATH.read_text(encoding="utf-8"))
    assert actual["dashboard_headers"] == expected["dashboard_headers"], "dashboard headers changed"
    assert actual["dashboard_body_rows"] == expected["dashboard_body_rows"], "dashboard row count changed"
    assert actual["exceptions_sections"] == expected["exceptions_sections"], "exceptions report changed"


def test_whole_report_matches_golden(actual):
    """One clear diff for humans when any part of the output moves."""
    expected = json.loads(GOLDEN_PATH.read_text(encoding="utf-8"))
    if actual == expected:
        return
    import difflib
    diff = "\n".join(difflib.unified_diff(
        _dump(expected).splitlines(), _dump(actual).splitlines(),
        fromfile="tests/golden/report_golden.json", tofile="this run", lineterm="",
    ))
    pytest.fail(
        "Report output differs from the golden baseline.\n"
        "If this change is intentional, re-baseline with: "
        "python tests/update_golden.py\n\n" + diff
    )
