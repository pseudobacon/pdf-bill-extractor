"""Old annotated workbooks must survive the fallback-description cleanup.

A workbook annotated before the cleanup carries line descriptions the current
parser no longer produces ("Hire Contract £120.00" where the report now says
"Hire Contract"). `merge_reports.py` keys line identity on `line_description`,
so those rows would arrive unmatched and silently lose their `Manual complete`,
`Comment`, hand-set `in_scope` and cell comments.

These tests cover the recovery pass: a confident legacy match keeps everything,
an ambiguous one is reported instead of guessed, and the two description
normalisers cannot drift apart.
"""

from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook
from openpyxl.comments import Comment

import extractpdfs
import merge_reports as MR
from excel_report import write_excel_report

REPORT_COLS = ["file", "document_type", "invoice_date", "invoice_number", "credit_number",
               "invoice_amount", "detail", "line_description", "category", "line_amount",
               "vat_amount", "line_total", "in_scope"]
MANUAL_COLS = ["Manual complete", "Comment"]

LEGACY_DESC = "Hire Contract £120.00"
CLEAN_DESC = "Hire Contract"


def row(desc, amount=120.00, vat=24.00, total=144.00, in_scope="", manual="", comment="",
        invoice="ACME-2003"):
    return {"file": "Input/2024/inv.pdf", "document_type": "invoice",
            "invoice_date": "04/03/24", "invoice_number": invoice, "credit_number": "",
            "invoice_amount": "144.00", "detail": "Flat 9 Example House",
            "line_description": desc, "category": "", "line_amount": amount,
            "vat_amount": vat, "line_total": total, "in_scope": in_scope,
            "Manual complete": manual, "Comment": comment}


@pytest.fixture
def merge(tmp_path, monkeypatch, capsys):
    """Write old/fresh workbooks, run merge_reports.main(), return the result."""
    out = tmp_path / "Output"
    for name, value in [("OUTPUT_DIR", out),
                        ("OLD_REPORT_PATH", out / "invoice_extraction_old.xlsx"),
                        ("FRESH_REPORT_PATH", out / "invoice_extraction.xlsx"),
                        ("MERGED_REPORT_PATH", out / "invoice_extraction_merged.xlsx")]:
        monkeypatch.setattr(MR, name, value)

    def _merge(old_rows, fresh_rows, comment_on=None):
        out.mkdir(parents=True, exist_ok=True)
        old = pd.DataFrame(old_rows, columns=REPORT_COLS + MANUAL_COLS)
        write_excel_report(old, MR.OLD_REPORT_PATH)
        if comment_on is not None:  # (excel_row, column) — row 2 is the first data row
            wb = load_workbook(MR.OLD_REPORT_PATH)
            wb.active.cell(row=comment_on[0],
                           column=REPORT_COLS.index(comment_on[1]) + 1).comment = Comment(
                "flat 9 asked about this", "chris")
            wb.save(MR.OLD_REPORT_PATH)
        write_excel_report(pd.DataFrame(fresh_rows, columns=REPORT_COLS), MR.FRESH_REPORT_PATH)

        MR.main()
        _merge.stdout = capsys.readouterr().out  # cleared here; tests read merge.stdout

        return pd.read_excel(MR.MERGED_REPORT_PATH)
    _merge.stdout = ""
    return _merge


def cell_comments(path: Path) -> list:
    wb = load_workbook(path)
    return [c.comment.text for r in wb.active.iter_rows() for c in r if c.comment]


# ---------------------------------------------------------------------------
# The two normalisers must not drift apart
# ---------------------------------------------------------------------------
@pytest.mark.parametrize("desc, amount", [
    ("Hire Contract £120.00", "120.00"),
    ("Boiler Replacement £1,250.00", "1250.00"),
    ("Labour two hours at £60.00", "120.00"),
    ("Annual Fee = £0.00 (4 units at £5.83 per unit per month)", "0.00"),
    ("Pump Overhaul 250.00", "250.00"),
    ("£120.00", "120.00"),
    ("Flue Inspection", "88.50"),
    (None, "1.00"),
])
def test_legacy_description_matches_the_parser_cleanup(desc, amount):
    """merge_reports must reduce a description exactly as extractpdfs does."""
    assert MR.legacy_description(desc, amount) == extractpdfs._strip_duplicate_currency(
        "" if desc is None else desc, amount)


def test_legacy_description_keeps_figures_that_are_not_the_amount():
    assert MR.legacy_description("Labour two hours at £60.00", "120.00") == "Labour two hours at £60.00"
    assert MR.legacy_description("Annual Fee = £0.00", "120.00") == "Annual Fee = £0.00"
    assert MR.legacy_description("Pump Overhaul 250.00", "250.00") == "Pump Overhaul 250.00"


# ---------------------------------------------------------------------------
# A confident legacy match keeps every annotation
# ---------------------------------------------------------------------------
def test_legacy_row_keeps_its_annotations(merge):
    merged = merge(
        [row(LEGACY_DESC, in_scope="N", manual="Y", comment="checked with agent")],
        [row(CLEAN_DESC)],
        comment_on=(2, "line_description"),
    )
    assert len(merged) == 1
    out = merged.iloc[0]
    assert out["line_description"] == CLEAN_DESC          # stored text is the current one
    assert out["Manual complete"] == "Y"
    assert out["Comment"] == "checked with agent"
    assert out["in_scope"] == "N"                          # the hand override survived
    assert cell_comments(MR.MERGED_REPORT_PATH) == ["flat 9 asked about this"]


def test_recovery_is_reported(merge):
    merge([row(LEGACY_DESC, manual="Y", comment="keep")], [row(CLEAN_DESC)])
    assert "Recovered annotations from 1 legacy description row(s)" in merge.stdout
    assert "Lost Manual=Y rows: 0" in merge.stdout          # not counted as a loss
    assert not (MR.OUTPUT_DIR / "debug_missing_manual_rows.xlsx").exists()


# ---------------------------------------------------------------------------
# Ambiguity is reported, never guessed
# ---------------------------------------------------------------------------
def test_ambiguous_legacy_rows_are_not_guessed(merge):
    """Two indistinguishable legacy lines: pairing them by row order could put a
    note on the wrong line, so they are left unmatched and warned about."""
    merge(
        [row(LEGACY_DESC, manual="Y", comment="first twin"),
         row(LEGACY_DESC, manual="Y", comment="second twin")],
        [row(CLEAN_DESC), row(CLEAN_DESC)],
    )
    assert "WARNING: 1 legacy line(s) had more than one candidate match" in merge.stdout

    merged = pd.read_excel(MR.MERGED_REPORT_PATH)
    assert merged["Manual complete"].isna().all()           # nothing guessed
    assert merged["Comment"].isna().all()

    lost = pd.read_excel(MR.OUTPUT_DIR / "debug_missing_manual_rows.xlsx")
    assert len(lost) == 2
    assert set(lost["Comment"]) == {"first twin", "second twin"}


def test_a_row_that_changed_for_other_reasons_is_not_matched(merge):
    """`£60.00` here is a rate, not the duplicated figure — a different line."""
    merge(
        [row("Boiler Service £60.00", amount=250.00, vat=50.00, total=300.00,
             manual="Y", comment="do not move me")],
        [row("Boiler Service Mapress coupling", amount=250.00, vat=50.00, total=300.00)],
    )
    assert "Recovered annotations" not in merge.stdout
    assert "These annotations did not transfer" in merge.stdout

    merged = pd.read_excel(MR.MERGED_REPORT_PATH)
    assert pd.isna(merged.iloc[0]["Comment"])
    lost = pd.read_excel(MR.OUTPUT_DIR / "debug_missing_manual_rows.xlsx")
    assert lost["line_description"].tolist() == ["Boiler Service £60.00"]


# ---------------------------------------------------------------------------
# Nothing about the matched rows or the report itself changes
# ---------------------------------------------------------------------------
def test_confident_matches_and_fresh_rows_are_untouched(merge):
    merged = merge(
        [row(LEGACY_DESC, in_scope="N", manual="Y", comment="legacy"),
         row("Time charge standard rate", amount=20.00, vat=4.00, total=24.00,
             in_scope="N", manual="Y", comment="ordinary match")],
        [row(CLEAN_DESC),
         row("Time charge standard rate", amount=20.00, vat=4.00, total=24.00, in_scope="Y"),
         row("New line on this invoice", amount=10.00, vat=2.00, total=12.00, in_scope="Y")],
    )
    by_desc = {r["line_description"]: r for _, r in merged.iterrows()}
    assert by_desc[CLEAN_DESC]["Comment"] == "legacy"
    assert by_desc["Time charge standard rate"]["Comment"] == "ordinary match"
    assert by_desc["Time charge standard rate"]["in_scope"] == "N"      # old override wins
    assert by_desc["New line on this invoice"]["in_scope"] == "Y"       # fresh automatic kept
    assert len(merged) == 3


def test_report_structure_is_unchanged(merge):
    merged = merge(
        [row(LEGACY_DESC, manual="Y", comment="keep"),
         row("Time charge standard rate", amount=20.00, vat=4.00, total=24.00, manual="Y")],
        [row(CLEAN_DESC), row("Time charge standard rate", amount=20.00, vat=4.00, total=24.00)],
    )
    assert list(merged.columns) == REPORT_COLS + MANUAL_COLS   # no new or dropped columns
    assert not [c for c in merged.columns if c.startswith("_")]  # helpers stay internal
    assert merged["line_amount"].sum() == 140.0                 # amounts are the fresh ones
