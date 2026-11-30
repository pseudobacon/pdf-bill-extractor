from html import escape
import pandas as pd

from report_common import grouped_ranges, safe_str

# Invoice-level columns shown only on the first row of each invoice's group.
GROUP_ONLY_COLS = {
    "file", "document_type", "invoice_date", "invoice_number",
    "credit_number", "invoice_amount", "detail",
}
# Multi-line text columns rendered with <br> line breaks.
MULTILINE_COLS = {"detail", "line_description"}


def _multiline_html(val) -> str:
    text = safe_str(val).replace("\r\n", "\n").replace("\r", "\n")
    return escape(text).replace("\n", "<br>")


def generate_dashboard_html(df: pd.DataFrame, output_path, make_html_link):
    output_path.parent.mkdir(parents=True, exist_ok=True)
    html_df = df.reset_index(drop=True)
    columns = list(html_df.columns)
    thead_top = "".join(f"<th>{escape(col)}</th>" for col in columns)

    filter_cells = []
    for col in columns:
        col_lower = col.lower()
        if col_lower in {"document_type", "category", "in_scope"}:
            filter_cells.append(f'<th><select class="col-filter" data-col="{escape(col)}"><option value="">All</option></select></th>')
        elif col_lower == "invoice_date":
            filter_cells.append(f'<th><input type="text" class="col-filter date-filter" data-col="{escape(col)}" placeholder="dd/mm/yy"></th>')
        else:
            filter_cells.append(f'<th><input type="text" class="col-filter" data-col="{escape(col)}" placeholder="Filter {escape(col)}"></th>')

    def render_cell(col, val) -> str:
        if col == "file":
            text = safe_str(val)
            return make_html_link(text) if text else ""
        if col in MULTILINE_COLS:
            return _multiline_html(val)
        return escape(safe_str(val))

    records = html_df.to_dict("records")
    body_rows = []
    for start_idx, end_idx in grouped_ranges(html_df):
        for i in range(start_idx, end_idx + 1):
            row = records[i]
            tds = "".join(
                "<td></td>" if i > start_idx and col in GROUP_ONLY_COLS
                else f"<td>{render_cell(col, row.get(col))}</td>"
                for col in columns
            )
            body_rows.append(f"<tr>{tds}</tr>")

    table_html = f"""
<table id="invoiceTable" class="display cell-border compact stripe order-column" style="width:100%">
    <thead>
        <tr>{thead_top}</tr>
        <tr>{''.join(filter_cells)}</tr>
    </thead>
    <tbody>
        {''.join(body_rows)}
    </tbody>
</table>
"""

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Invoice Extraction Dashboard</title>
<link rel="stylesheet" href="https://cdn.datatables.net/1.13.8/css/jquery.dataTables.min.css">
<link rel="stylesheet" href="https://cdn.datatables.net/fixedheader/3.4.0/css/fixedHeader.dataTables.min.css">
<script src="https://code.jquery.com/jquery-3.7.1.min.js"></script>
<script src="https://cdn.datatables.net/1.13.8/js/jquery.dataTables.min.js"></script>
<script src="https://cdn.datatables.net/fixedheader/3.4.0/js/dataTables.fixedHeader.min.js"></script>
<style>
body {{ font-family: Arial, sans-serif; margin: 20px; background: #f7f7f7; color: #222; }}
h1 {{ margin-bottom: 10px; }}
.note {{ margin-bottom: 14px; color: #555; font-size: 13px; }}
#invoiceTable {{ width: 100% !important; background: #fff; }}
table.dataTable thead th {{ white-space: nowrap; }}
table.dataTable tbody td {{ vertical-align: top; white-space: normal !important; word-break: break-word; }}
thead input, thead select {{ width: 100%; box-sizing: border-box; padding: 4px 6px; font-size: 12px; }}
.filter-row th {{ padding: 4px !important; }}
td:nth-child(7), td:nth-child(9) {{ max-width: 420px; }}
a {{ color: #1155cc; text-decoration: underline; }}
</style>
</head>
<body>
<h1>Invoice Extraction Dashboard</h1>
<p class="note">Interactive flat table view for filtering, sorting, and searching.</p>
{table_html}
<script>
$(document).ready(function() {{
    const table = $('#invoiceTable').DataTable({{
        orderCellsTop: true, fixedHeader: true, pageLength: 100, order: [], autoWidth: false
    }});
    $('#invoiceTable thead tr:eq(1) th').each(function(index) {{
        const headerCell = $(this), input = headerCell.find('input'), select = headerCell.find('select');
        if (select.length) {{
            const values = new Set();
            table.column(index).data().each(function(d) {{
                const text = $('<div>').html(d).text().trim();
                if (text) values.add(text);
            }});
            Array.from(values).sort().forEach(function(v) {{ select.append($('<option>', {{ value: v, text: v }})); }});
            select.on('change', function() {{
                const val = $.fn.dataTable.util.escapeRegex($(this).val());
                table.column(index).search(val ? '^' + val + '$' : '', true, false).draw();
            }});
        }}
        if (input.length) {{
            input.on('keyup change clear', function() {{
                if (table.column(index).search() !== this.value) {{ table.column(index).search(this.value).draw(); }}
            }});
        }}
    }});
}});
</script>
</body>
</html>
"""
    with open(output_path, "w", encoding="utf-8") as f: f.write(html_doc)
    print(f"HTML dashboard saved to {output_path}")