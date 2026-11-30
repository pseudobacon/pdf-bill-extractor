import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from report_common import grouped_ranges, safe_str

# Invoice-level columns, merged vertically across an invoice's line-item rows.
MERGE_COLS = [
    "file", "document_type", "invoice_date", "invoice_number",
    "invoice_amount", "detail", "credit_number",
]
MAX_COL_WIDTH = 50
LINE_HEIGHT = 15

# Kept for callers that imported the old private name.
_grouped_ranges = grouped_ranges


def write_excel_report(df: pd.DataFrame, output_path):
    output_path.parent.mkdir(parents=True, exist_ok=True)
    export_df = df.reset_index(drop=True)
    columns = list(export_df.columns)
    merge_col_indexes = {columns.index(c) + 1 for c in MERGE_COLS if c in columns}

    values = [[safe_str(v) for v in row] for row in export_df.itertuples(index=False)]

    wb = Workbook()
    ws = wb.active
    ws.append(columns)
    for row in values:
        ws.append(row)

    # One shared style object instead of a new Alignment per cell.
    top_wrap = Alignment(vertical="top", wrap_text=True)
    for row_cells in ws.iter_rows(min_row=2):
        for cell in row_cells:
            cell.alignment = top_wrap

    for start_idx, end_idx in grouped_ranges(export_df):
        if start_idx == end_idx:
            continue
        for col_idx in merge_col_indexes:
            ws.merge_cells(start_row=start_idx + 2, start_column=col_idx,
                           end_row=end_idx + 2, end_column=col_idx)

    # Column widths: longest line of any value in the column (header included).
    widths = []
    for col_idx, header in enumerate(columns):
        longest = max(
            (len(line) for text in [header, *(r[col_idx] for r in values)]
             for line in text.split("\n")),
            default=0,
        )
        width = min(longest + 2.5, MAX_COL_WIDTH)
        widths.append(width)
        ws.column_dimensions[get_column_letter(col_idx + 1)].width = width

    # Row heights: estimate wrapped line count, ignoring the merged columns.
    for row_idx, row in enumerate([columns, *values], start=1):
        max_lines = 1
        for col_idx, text in enumerate(row):
            if not text or (col_idx + 1) in merge_col_indexes:
                continue
            lines = text.count("\n") + int(len(text) / max(widths[col_idx] - 2, 1)) + 1
            max_lines = max(max_lines, lines)
        if max_lines > 1:
            ws.row_dimensions[row_idx].height = max_lines * LINE_HEIGHT

    wb.save(output_path)
    print(f"Excel report saved to {output_path}")
