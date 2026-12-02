#!/usr/bin/env python3

import re
import warnings
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment

from excel_report import write_excel_report

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "Output"

OLD_REPORT_PATH = OUTPUT_DIR / "invoice_extraction_old.xlsx"
FRESH_REPORT_PATH = OUTPUT_DIR / "invoice_extraction.xlsx"
MERGED_REPORT_PATH = OUTPUT_DIR / "invoice_extraction_merged.xlsx"

MANUAL_COLS = [
    "Manual complete",
    "Comment",
    "in_scope",
]


def normalize(value):
    """
    Make matching resilient to formatting differences.

    Examples:
        15      -> 15.00
        15.0    -> 15.00
        15.00   -> 15.00
        None    -> ""
        Text    -> lowercase stripped
    """
    if pd.isna(value):
        return ""

    if isinstance(value, (int, float, np.integer, np.floating)):
        return f"{float(value):.2f}"

    text = str(value).strip()

    try:
        return f"{float(text):.2f}"
    except Exception:
        return text.lower()


def build_key(row, cols):
    return "|".join(normalize(row.get(col)) for col in cols)


def extract_metadata_from_excel(filepath):
    comments = {}

    wb = openpyxl.load_workbook(filepath, data_only=False)
    ws = wb.active

    headers = {
        cell.column: cell.value
        for cell in ws[1]
        if cell.value
    }

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if cell.comment:
                col_name = headers.get(cell.column)

                if col_name:
                    comments[(cell.row, col_name)] = {
                        "text": cell.comment.text,
                        "author": cell.comment.author,
                    }

    return comments


def apply_metadata_to_excel(filepath, df, old_comments):
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    headers = {
        cell.value: cell.column
        for cell in ws[1]
        if cell.value
    }

    for idx, row_data in df.iterrows():

        old_row_num = row_data.get("_old_row")

        if pd.isna(old_row_num):
            continue

        new_row_num = idx + 2

        for col_name, col_idx in headers.items():

            comment_data = old_comments.get(
                (int(old_row_num), col_name)
            )

            if comment_data:
                target = ws.cell(row=new_row_num, column=col_idx)
                if isinstance(target, MergedCell):
                    # Only the top-left cell of a merged block can hold a
                    # comment; assigning to the others raises.
                    target = ws.cell(row=_merged_top_row(ws, target), column=col_idx)
                target.comment = Comment(
                    comment_data["text"],
                    comment_data["author"] or "Author",
                )

    anchor_col = 1
    merge_start_col = 1
    merge_end_col = 7

    row = 2
    last_row = ws.max_row

    merge_groups = []

    while row <= last_row:

        value = ws.cell(row=row, column=anchor_col).value

        is_blank = (
            value is None
            or str(value).strip() == ""
        )

        if is_blank:
            row += 1
            continue

        start_row = row
        end_row = row

        next_row = row + 1

        while next_row <= last_row:

            next_value = ws.cell(
                row=next_row,
                column=anchor_col
            ).value

            next_blank = (
                next_value is None
                or str(next_value).strip() == ""
            )

            if next_blank:
                end_row = next_row
                next_row += 1
            else:
                break

        if end_row > start_row:
            merge_groups.append((start_row, end_row))

        row = next_row

    # write_excel_report() has already merged the invoice-level columns.
    # Merging an overlapping range again produces a workbook Excel has to
    # "repair" on open, so only merge cells that aren't merged yet.
    already_merged = {
        (r, c)
        for rng in ws.merged_cells.ranges
        for r in range(rng.min_row, rng.max_row + 1)
        for c in range(rng.min_col, rng.max_col + 1)
    }

    for start_row, end_row in merge_groups:

        for col_idx in range(
            merge_start_col,
            merge_end_col + 1
        ):
            if any((r, col_idx) in already_merged for r in range(start_row, end_row + 1)):
                continue
            ws.merge_cells(
                start_row=start_row,
                start_column=col_idx,
                end_row=end_row,
                end_column=col_idx,
            )

    wb.save(filepath)


def _merged_top_row(ws, cell):
    for rng in ws.merged_cells.ranges:
        if rng.min_col <= cell.column <= rng.max_col and rng.min_row <= cell.row <= rng.max_row:
            return rng.min_row
    return cell.row


INVOICE_LEVEL_COLS = [
    "file", "document_type", "invoice_date", "invoice_number",
    "credit_number", "invoice_amount", "detail",
]


def fill_merged_invoice_cells(df):
    """Restore values of vertically merged invoice-level cells, which
    pd.read_excel returns only on an invoice's first row.

    Fills within each invoice (a new invoice starts at each non-blank `file`)
    rather than a plain ffill, which would leak e.g. a credit note's
    credit_number into the next invoice whose credit_number is blank. With
    `file` filled again, write_excel_report() also groups and merges each
    invoice's rows correctly."""
    cols = [c for c in INVOICE_LEVEL_COLS if c in df.columns]
    if not cols:
        return
    if "file" not in df.columns:
        df[cols] = df[cols].ffill()
        return
    file_col = df["file"].astype(object)
    starts = file_col.notna() & file_col.astype(str).str.strip().ne("")
    df[cols] = df.groupby(starts.cumsum())[cols].ffill()


def is_manual_y(df, col="Manual complete"):
    if col not in df.columns:
        return pd.Series(False, index=df.index)
    return df[col].fillna("").astype(str).str.strip().str.upper().eq("Y")


LEGACY_TRAILING_CURRENCY_RE = re.compile(r"[£$€]\s*[\d,]+\.\d{2}\s*$")


def legacy_description(value, line_amount):
    """`description` as workbooks annotated before the fallback cleanup wrote it.

    extractpdfs used to leave a duplicated trailing currency figure in a
    fallback line item's description -- "Hire Contract £120.00" beside a
    `line_amount` of 120.00 -- and older annotated workbooks still carry it.
    This mirrors ``extractpdfs._strip_duplicate_currency`` (a test pins the two
    together so they cannot drift) so a legacy description and its current twin
    compare equal. Figures that are not the line's own amount -- rates,
    quantities -- are part of the text and stay.

    Used for matching only; stored descriptions are never rewritten.
    """
    if pd.isna(value):
        return ""
    text = str(value).strip()
    match = LEGACY_TRAILING_CURRENCY_RE.search(text)
    if not match:
        return text
    figure = re.sub(r"[£$€,\s]", "", match.group(0))
    try:
        if float(figure) != float(str(line_amount).replace(",", "").strip()):
            return text
    except (TypeError, ValueError):
        return text
    return text[:match.start()].rstrip() or text


def recover_legacy_description_matches(old_df, merged_df, manual_cols):
    """Rescue annotations the primary join dropped over a changed description.

    ``_match_key`` includes `line_description`, so a row whose description lost
    only the duplicated currency figure arrives unmatched and quietly loses its
    `Manual complete`, `Comment`, hand-set `in_scope` and cell comments. Each
    unmatched fresh row is paired with the *single* old row that agrees on every
    key field except the description, and whose description is the same once
    both sides pass through legacy_description().

    Strict about ambiguity: a group with more than one candidate on either side
    is left untouched rather than aligned by row order, because a guess would
    move a hand-written note onto the wrong line. Rows the primary join already
    matched are never touched, and nothing but the manual columns transfers.

    Returns (merged_df, repairs, ambiguous_groups).
    """
    if "line_description" not in old_df.columns or "line_description" not in merged_df.columns:
        return merged_df, 0, 0

    stable_cols = [
        c for c in [
            "document_type", "invoice_date", "invoice_number", "invoice_amount",
            "line_amount", "vat_amount", "line_total",
        ]
        if c in old_df.columns and c in merged_df.columns
    ]
    if not stable_cols:
        return merged_df, 0, 0

    def match_key(row):
        stable = "|".join(normalize(row.get(col)) for col in stable_cols)
        return stable + "|" + normalize(legacy_description(
            row.get("line_description"), row.get("line_amount")))

    claimed = {
        (key, occ) for key, occ in zip(
            merged_df.loc[merged_df["_old_row"].notna(), "_match_key"],
            merged_df.loc[merged_df["_old_row"].notna(), "_match_occurrence"],
        )
    }
    old_free = old_df[[
        (key, occ) not in claimed
        for key, occ in zip(old_df["_match_key"], old_df["_match_occurrence"])
    ]]
    fresh_free = merged_df[merged_df["_old_row"].isna()]
    if old_free.empty or fresh_free.empty:
        return merged_df, 0, 0

    old_keys = old_free.apply(match_key, axis=1)
    fresh_keys = fresh_free.apply(match_key, axis=1)
    old_counts, fresh_counts = old_keys.value_counts(), fresh_keys.value_counts()

    shared = set(old_counts.index) & set(fresh_counts.index)
    confident = {k for k in shared if old_counts[k] == 1 and fresh_counts[k] == 1}
    ambiguous = len(shared - confident)

    if not confident:
        return merged_df, 0, ambiguous

    lookup = old_free.assign(_legacy_key=old_keys).set_index("_legacy_key")
    rescued = merged_df.copy()
    repairs = 0
    for pos, key in fresh_keys[fresh_keys.isin(confident)].items():
        old_row = lookup.loc[key]
        rescued.loc[pos, "_old_row"] = old_row["_old_row"]
        for col in manual_cols:
            if col in old_row.index:
                rescued.loc[pos, col] = old_row[col]
        repairs += 1
    return rescued, repairs, ambiguous


def main():

    if not OLD_REPORT_PATH.exists():
        print(f"Missing: {OLD_REPORT_PATH}")
        return

    if not FRESH_REPORT_PATH.exists():
        print(f"Missing: {FRESH_REPORT_PATH}")
        return

    print("Loading workbooks...")

    old_df = pd.read_excel(OLD_REPORT_PATH)
    fresh_df = pd.read_excel(FRESH_REPORT_PATH)

    old_comments = extract_metadata_from_excel(
        OLD_REPORT_PATH
    )

    old_cols = list(old_df.columns)
    fresh_cols = list(fresh_df.columns)

    old_df["_old_row"] = old_df.index + 2

    #
    # Header-level invoice identity
    #
    header_key_cols = [
        c
        for c in [
            "document_type",
            "invoice_date",
            "invoice_number",
            "invoice_amount",
        ]
        if c in old_df.columns
        and c in fresh_df.columns
    ]

    #
    # Line-level identity
    #
    preferred_line_cols = [
        "line_description",
        "line_amount",
        "vat_amount",
        "line_total",
    ]

    line_key_cols = [
        c
        for c in preferred_line_cols
        if c in old_df.columns
        and c in fresh_df.columns
    ]

    if not header_key_cols:
        raise ValueError(
            "No header key columns found."
        )

    if not line_key_cols:
        raise ValueError(
            "No line key columns found."
        )

    manual_cols = [
        c
        for c in MANUAL_COLS
        if c in old_df.columns
    ]

    print(
        "Header keys:",
        header_key_cols
    )

    print(
        "Line keys:",
        line_key_cols
    )

    #
    # Fill merged invoice headers down (merged cells read back as blank)
    #
    fill_merged_invoice_cells(old_df)
    fill_merged_invoice_cells(fresh_df)

    #
    # Build match keys
    #
    key_cols = (
        header_key_cols +
        line_key_cols
    )

    old_df["_match_key"] = old_df.apply(
        lambda r: build_key(r, key_cols),
        axis=1,
    )

    fresh_df["_match_key"] = fresh_df.apply(
        lambda r: build_key(r, key_cols),
        axis=1,
    )

    #
    # Handle duplicate identical lines
    #
    old_df["_match_occurrence"] = (
        old_df
        .groupby("_match_key")
        .cumcount()
    )

    fresh_df["_match_occurrence"] = (
        fresh_df
        .groupby("_match_key")
        .cumcount()
    )

    #
    # Diagnostics
    #
    old_keys = set(old_df["_match_key"])
    fresh_keys = set(fresh_df["_match_key"])

    matched_keys = len(
        old_keys & fresh_keys
    )

    missing_keys = len(
        fresh_keys - old_keys
    )

    print(
        f"Matched keys: {matched_keys}"
    )

    print(
        f"Fresh-only keys: {missing_keys}"
    )

    #
    # Remove manual columns from fresh file
    #
    fresh_base_df = fresh_df.drop(
        columns=manual_cols,
        errors="ignore",
    )

    mapping_df = old_df[
        [
            "_match_key",
            "_match_occurrence",
            "_old_row",
            *manual_cols,
        ]
    ].copy()

    print(
        "Copying manual values from old workbook..."
    )

    merged_df = fresh_base_df.merge(
        mapping_df,
        on=[
            "_match_key",
            "_match_occurrence",
        ],
        how="left",
        validate="m:1",
    )

    #
    # Workbooks annotated before the fallback-description cleanup carry a
    # line_description the current parser no longer produces, so the join above
    # misses those rows and their manual columns and comments would be dropped.
    #
    merged_df, legacy_repairs, legacy_ambiguous = recover_legacy_description_matches(
        old_df,
        merged_df,
        manual_cols,
    )

    if legacy_repairs:
        print(f"Recovered annotations from {legacy_repairs} legacy description row(s)")

    if legacy_ambiguous:
        print(
            f"WARNING: {legacy_ambiguous} legacy line(s) had more than one candidate match "
            "and were left unmatched rather than guessed -- resolve those annotations "
            "by hand (see debug_missing_manual_rows.xlsx)"
        )

    # in_scope is set automatically by the extractor and can be overridden by
    # hand. Rows with no match in the old workbook (new invoices) have no
    # manual value, so keep the fresh automatic one instead of blanking it.
    if "in_scope" in manual_cols and "in_scope" in fresh_df.columns:
        # (left join with validate="m:1" keeps fresh_df's row order)
        unmatched = merged_df["_old_row"].isna().to_numpy()
        merged_df["in_scope"] = merged_df["in_scope"].astype(object).where(
            ~unmatched, fresh_df["in_scope"].to_numpy(dtype=object)
        )

    matched_rows = (
        merged_df["_old_row"]
        .notna()
        .sum()
    )

    print(
        f"Matched rows: {matched_rows} "
        f"of {len(merged_df)}"
    )

    #
    # Debug manual value transfer
    #
    print("\n" + "=" * 80)
    print("MANUAL VALUE DIAGNOSTICS")
    print("=" * 80)

    old_manual_count = is_manual_y(old_df).sum()
    merged_manual_count = is_manual_y(merged_df).sum()

    print(f"Old Manual=Y    : {old_manual_count}")
    print(f"Merged Manual=Y : {merged_manual_count}")
    print(f"Difference      : {old_manual_count - merged_manual_count}")

    unmatched_rows = merged_df[
        merged_df["_old_row"].isna()
    ].copy()

    print(f"\nRows with no match at all: {len(unmatched_rows)}")

    unmatched_rows.to_excel(
        OUTPUT_DIR / "debug_unmatched_rows.xlsx",
        index=False
    )

    print(
        f"Saved {OUTPUT_DIR / 'debug_unmatched_rows.xlsx'}"
    )

    #
    # Find Manual=Y rows from old file that did not transfer
    #
    old_manual = old_df[is_manual_y(old_df)].copy()

    # Identify a transferred annotation by the old row it came from rather than
    # by key: a row rescued from a legacy description keeps the fresh key but
    # carries the old row's annotations, and must not be counted as lost.
    old_manual["_debug_key"] = (
        old_manual["_old_row"].astype("int64").astype(str)
    )

    merged_manual = merged_df[is_manual_y(merged_df)].copy()

    merged_manual_keys = set(
        merged_manual["_old_row"].dropna().astype("int64").astype(str)
    )

    missing_manual = old_manual[
        ~old_manual["_debug_key"].isin(merged_manual_keys)
    ].copy()

    print(f"\nLost Manual=Y rows: {len(missing_manual)}")

    if len(missing_manual):
        missing_manual.to_excel(
            OUTPUT_DIR / "debug_missing_manual_rows.xlsx",
            index=False
        )

        print(
            f"Saved {OUTPUT_DIR / 'debug_missing_manual_rows.xlsx'}"
        )

        cols = [
            c for c in [
                "invoice_number",
                "credit_number",
                "line_description",
                "line_amount",
                "vat_amount",
                "line_total"
            ]
            if c in missing_manual.columns
        ]

        print("\nFirst 20 missing rows:")
        print(
            missing_manual[cols]
            .head(20)
            .to_string()
        )

        print(
            "\nThese annotations did not transfer. Where the old line_description "
            "differs from the new one only by a repeated amount, that workbook predates "
            "the fallback-description cleanup and the row was not matched confidently; "
            "re-enter them by hand."
        )

    #
    # Preserve old visible column order
    #
    helper_cols = {
        "_old_row",
        "_match_key",
        "_match_occurrence",
    }

    final_cols = []

    for col in old_cols:
        if (
            col in merged_df.columns
            and col not in helper_cols
            and col not in final_cols
        ):
            final_cols.append(col)

    for col in fresh_cols:
        if (
            col in merged_df.columns
            and col not in helper_cols
            and col not in final_cols
        ):
            final_cols.append(col)

    final_export_df = merged_df[
        final_cols
    ].copy()

    print(
        f"Saving: {MERGED_REPORT_PATH}"
    )

    write_excel_report(
        final_export_df,
        MERGED_REPORT_PATH,
    )

    print(
        "Reapplying comments and merges..."
    )

    apply_metadata_to_excel(
        MERGED_REPORT_PATH,
        merged_df,
        old_comments,
    )

    print("Done.")


if __name__ == "__main__":
    main()