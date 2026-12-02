"""Golden-output checks for the report contract.

Two text-layer cases (hermetic: no Poppler/Tesseract, no network, no private
data) and one OCR case (in tests/test_ocr_path.py, skipped without the OCR
binaries).

Each case runs the real pipeline over a deterministic synthetic invoice and
compares a *normalized* view — report columns and rows, the filed-PDF layout,
dashboard structure, and which exceptions sections are populated — against a
checked-in baseline JSON. A mismatch prints a unified diff and the name of the
command to re-baseline.

Baselines record what the pipeline currently produces, not what it ideally
should produce; re-baselining after an intentional parsing change is expected,
and the diff it prints is what to review.

Regenerate all baselines with:

    python tests/update_golden.py            # text-layer cases (+ OCR if available)
"""

import json
import re
from pathlib import Path

import pandas as pd
import pytest

import extractpdfs
import make_fixtures as fx
from conftest import InlineExecutor, ocr_normalise

GOLDEN_DIR = Path(__file__).resolve().parent / "golden"
GOLDEN_PATH = GOLDEN_DIR / "report_golden.json"                    # single line item
OCR_GOLDEN_PATH = GOLDEN_DIR / "ocr_golden.json"                   # scanned fixture

EXCEPTION_SECTIONS = [
    "Duplicate Filenames", "Duplicate Invoice Numbers & Amounts",
    "Errors", "Missing Data", "Mismatches",
]


def _cell(value) -> str:
    """A cell as reported: blank for NaN/None, whitespace collapsed."""
    if value is None or pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def _exceptions_sections(out: Path) -> dict:
    exceptions = (out / "extraction_exceptions.html").read_text(encoding="utf-8")
    sections = {}
    for name in EXCEPTION_SECTIONS:
        block = re.search(r"<h2>" + re.escape(name) + r"</h2>\s*(.*?)(?=</div>)", exceptions, re.S)
        if block is None:
            sections[name] = "MISSING SECTION"
        elif "<table>" in block.group(1):
            sections[name] = f"{block.group(1).count('<tr><td>')} row(s)"
        else:
            sections[name] = "none"
    return sections


def _run_pipeline_and_collect(root: Path) -> tuple:
    """Run main() in `root` and return (df, output_dir, debug_dump_text)."""
    extractpdfs.main()
    df = pd.read_excel(extractpdfs.Config.OUTPUT_XLSX)
    out = extractpdfs.Config.OUTPUT_DIR
    dumps = {p.name: p.read_text(encoding="utf-8") for p in sorted(extractpdfs.Config.DEBUG_DIR.glob("*.txt"))}
    return df, out, dumps


def normalized_report(df: pd.DataFrame, out: Path, dumps: dict = None) -> dict:
    """The stable, comparable view of a run: fields, layout, statuses."""
    rows = [{col: _cell(rec[col]) for col in df.columns} for rec in df.to_dict("records")]
    dashboard = (out / "invoice_extraction.html").read_text(encoding="utf-8")

    report = {
        "columns": list(df.columns),
        "rows": rows,
        "output_files": sorted(str(p.relative_to(out)) for p in out.rglob("*") if p.is_file()),
        "dashboard_headers": re.findall(r"<th>(.*?)</th>", dashboard, re.S),
        "dashboard_body_rows": len(re.findall(r"<tr><td>", dashboard)),
        "exceptions_sections": _exceptions_sections(out),
    }
    if dumps is not None:
        report["debug_artifacts"] = sorted(dumps)
    return report


def ocr_extras_from_dump(dump: str) -> dict:
    """The OCR-derived part of the baseline: what the parser got out of the
    OCR text. Raw OCR text is deliberately NOT baselined — it moves with
    Poppler/Tesseract versions and scan quality — only these stable values.
    """
    source = re.search(r"CHOSEN_SOURCE: (\S+)", dump)
    parsed = {k: (re.search(rf"^{k}: (.*)$", dump, re.M) or [None, ""])[1]
              for k in ("invoice_number", "credit_number", "invoice_date", "invoice_amount")}
    items = [{"description": ocr_normalise(desc), "amount": _cell(amount)}
             for desc, amount in re.findall(r"^\[\d+\] DESC: (.*)\n\s+AMT : (.*)$", dump, re.M)]
    return {
        "chosen_source": source.group(1) if source else "",
        "parsed_fields": parsed,
        "line_item_count": len(items),
        "line_items": items,
        "ocr_text_baselined": False,
    }


def normalized_ocr_report(df: pd.DataFrame, out: Path, dumps: dict) -> dict:
    """Baseline view for the OCR case (see ocr_extras_from_dump)."""
    dump = next(iter(dumps.values()), "")
    report = normalized_report(df, out, dumps)
    report.update(ocr_extras_from_dump(dump))
    return report


def build_normalized_ocr_report(root: Path) -> dict:
    """Run the OCR case end to end and return its baseline view."""
    fx.build_scanned_pdf(root / "Input" / "2024" / "scan_fixture.pdf")
    df, out, dumps = _run_pipeline_and_collect(root)
    return normalized_ocr_report(df, out, dumps)


# ---------------------------------------------------------------------------
# Text-layer cases (hermetic)
# ---------------------------------------------------------------------------
CASES = {
    "single_line_item": {
        "build": lambda root: fx.build_text_pdf(root / "Input" / "2024" / "golden_text.pdf"),
        "golden": GOLDEN_PATH,
    },
    "multi_line_item": {
        "build": lambda root: fx.build_text_pdf(
            root / "Input" / "multi" / "multiline.pdf",
            fx.MULTILINE_PDF_LINES, fx.MULTILINE_PDF_AMOUNTS),
        "golden": GOLDEN_DIR / "report_multiline_golden.json",
    },
}


def build_normalized_text_report(root: Path, case: str) -> dict:
    """Run one text-layer case and return its normalized report."""
    CASES[case]["build"](root)
    df, out, dumps = _run_pipeline_and_collect(root)
    return normalized_report(df, out, dumps)


def _dump(payload: dict) -> str:
    return json.dumps(payload, indent=2, sort_keys=True) + "\n"


def _fail_with_diff(expected_path: Path, expected: dict, actual: dict) -> None:
    import difflib
    diff = "\n".join(difflib.unified_diff(
        _dump(expected).splitlines(), _dump(actual).splitlines(),
        fromfile=str(expected_path.relative_to(Path(__file__).resolve().parent.parent)),
        tofile="this run", lineterm="",
    ))
    pytest.fail(
        f"Report output differs from the golden baseline {expected_path.name}.\n"
        "If this change is intentional, re-baseline with: "
        "python tests/update_golden.py\n\n" + diff
    )


@pytest.fixture(params=sorted(CASES))
def text_case(request, sandbox, monkeypatch):
    """One run per text-layer case; compared against that case's baseline."""
    monkeypatch.setattr(extractpdfs, "ProcessPoolExecutor", InlineExecutor)
    case = request.param
    return case, build_normalized_text_report(sandbox, case)


def _expected_for(case: str) -> dict:
    return json.loads(CASES[case]["golden"].read_text(encoding="utf-8"))


def test_columns_are_stable(text_case):
    case, actual = text_case
    assert actual["columns"] == _expected_for(case)["columns"], f"{case}: report columns changed"


def test_extracted_fields_match_golden(text_case):
    case, actual = text_case
    assert actual["rows"] == _expected_for(case)["rows"], f"{case}: extracted fields changed"


def test_output_file_layout_matches_golden(text_case):
    case, actual = text_case
    assert actual["output_files"] == _expected_for(case)["output_files"], f"{case}: filed PDF/report layout changed"


def test_dashboard_and_exceptions_structure_match_golden(text_case):
    case, actual = text_case
    expected = _expected_for(case)
    assert actual["dashboard_headers"] == expected["dashboard_headers"], f"{case}: dashboard headers changed"
    assert actual["dashboard_body_rows"] == expected["dashboard_body_rows"], f"{case}: dashboard row count changed"
    assert actual["exceptions_sections"] == expected["exceptions_sections"], f"{case}: exceptions report changed"


def test_whole_report_matches_golden(text_case):
    """One clear diff for humans when any part of the output moves."""
    case, actual = text_case
    expected_path = CASES[case]["golden"]
    expected = _expected_for(case)
    if actual == expected:
        return
    _fail_with_diff(expected_path, expected, actual)
