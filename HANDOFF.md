# HANDOFF — current snapshot

One snapshot only; replace it at the end of a substantial session.

## State

- **Pipeline:** `extractpdfs.py` reads `Input/**/*.pdf`, extracts text
  (pdfplumber text layer, Tesseract OCR fallback for scans), parses invoice
  fields and line items, categorises lines, removes duplicates (same filename,
  then same type + invoice number + amount), sorts the PDFs into `Output/`
  folders and writes `invoice_extraction.xlsx`, `invoice_extraction.html` and
  `extraction_exceptions.html`.
- **Shared modules:** `pdf_text.py` (all text extraction, including OCR),
  `report_common.py` (grouping, mismatch check, which duplicate to keep),
  `excel_report.py`, `html_report.py`, `exceptions_report.py`, `ocr_deps.py`
  (finds Tesseract/Poppler; `poppler_path()` must be passed to pdf2image
  because pdf2image has no global setting for it).
- **Parallelism:** one worker per core minus one (max 8), with
  `OMP_THREAD_LIMIT=1` so each Tesseract process stays single-threaded.
  Override the worker count with `EXTRACT_WORKERS=N`. Results are handled in a
  fixed order (`duplicate_keep_priority`), so the same input always keeps the
  same files.
- **Manual review:** `merge_reports.py` copies the manual columns
  (`Manual complete`, `Comment`, `in_scope`) and cell comments from
  `Output/invoice_extraction_old.xlsx` onto a fresh extraction, producing
  `invoice_extraction_merged.xlsx`. `extractpdfs.py` keeps both files when it
  clears `Output/`.
- **Supported Python:** 3.10+ (all files parse on 3.10).

## Run

```bash
pip install -r requirements.txt
python setup_check.py       # verifies packages + Tesseract/Poppler
python extractpdfs.py
python merge_reports.py     # needs Output/invoice_extraction_old.xlsx
```

## Last session (2026-11-30): review for bugs and performance

Fixed:
- On Python 3.10/3.11, `extractpdfs.py` failed with a SyntaxError
  (backslash in an f-string).
- `POPPLER_PATH` was ignored (`ocr_deps.py` imported a pdf2image module that
  doesn't exist).
- The Excel writer crashed when every invoice had exactly one line item.
- The reconciliation counted filename duplicates twice, which caused a false
  "PDFs unaccounted for" warning.
- Invoices whose lines were all £0.00 were sent to Failed.
- Which duplicate was kept depended on which worker finished first.
- In the HTML report, text was escaped twice and the DataTables option was
  misspelled (`fHeader` instead of `fixedHeader`).
- `merge_reports.py` crashed on its own output. Merged cells now fill within
  each invoice, overlapping merges are skipped, a comment on a merged cell
  goes to the top cell, new rows keep their automatic `in_scope`, and the
  script no longer fails when the `Manual complete` column is missing.
- Re-running wiped the `_old` and `_merged` workbooks.

Performance:
- Tesseract is single-threaded in each worker, and pages are rendered to
  grayscale temp files and OCR'd one at a time.
- `classifypdfs.py` now runs in parallel.
- Report grouping is vectorised, and the regexes in the busiest loops are
  precompiled.

Verified: original and new code were run side by side on generated
text-layer PDFs. Excel, HTML, debug dumps and the classifier CSVs are the same
except where a fix was meant to change them. The merge was tested with a
manual `Y`, an `in_scope` override and a cell comment.

## Pending

1. **The OCR path hasn't been run since the rewrite.** Poppler wasn't
   installed on the dev machine. Run one scanned PDF through
   `extractpdfs.py` and compare its `_debug/*.txt` with a previous run.
2. There are no automated tests. The side-by-side comparison script was
   temporary; turning it into a `tests/` golden-output check would be cheap.
3. `_debug/` is never cleared, so stale dumps from deleted inputs build up.
4. In `main()`, copying kept, flat or not-Morello PDFs isn't wrapped in
   `try`, so a single copy failure stops the run before the reports are
   written.
5. The remaining regexes in `extractpdfs.py` are compiled through `re`'s
   cache rather than ahead of time. This doesn't matter much because OCR
   takes far longer.
