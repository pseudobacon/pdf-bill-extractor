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
- **Robustness:** `clear_stale_debug_artifacts()` prunes `_debug/*.txt` dumps
  whose input PDF no longer exists (matched via `debug_artifact_name()`, the
  same rule `debug_dump` writes with); non-.txt files and subdirectories are
  left alone. A master copy failure (kept/flat/not-Morello/duplicate) no
  longer aborts the run: the row keeps the original input path in `file` and
  the failure is listed in the exceptions report.
- **Tests:** `tests/` (pytest, hermetic, no OCR binaries needed):
  regression tests for the two behaviours above plus an end-to-end `main()`
  run with extraction stubbed. `pip install -r requirements-dev.txt`.
- **Supported Python:** 3.10+ (all files parse on 3.10).

## Run

```bash
pip install -r requirements.txt
python setup_check.py       # verifies packages + Tesseract/Poppler
python extractpdfs.py
python merge_reports.py     # needs Output/invoice_extraction_old.xlsx
python -m pytest tests/     # regression tests (needs requirements-dev.txt)
```

## Last session (2026-12-02): robustness fixes + regression tests

Fixed:
- Stale `_debug/` dumps: `clear_stale_debug_artifacts()` now runs after the
  Output/ cleanup and removes `.txt` artifacts whose input PDF is gone.
- Master-copy failures (disk full, permissions) no longer abort `main()`
  before the reports are written. The invoice keeps its row with the
  original input path in `file`, and the failure (with the exception repr)
  is added to the Errors section of the exceptions report.

Added:
- `tests/` with pytest: stale-cleanup unit tests and an end-to-end `main()`
  test (extraction stubbed, in-process executor) covering report output and
  the copy-failure path. `requirements-dev.txt` for the test deps.
- `.pi/` (agent session state) to `.gitignore`.

Verified: 6/6 tests pass; real text-layer PDF run through
`extract_text_pdf` + `parse_lines` as a smoke test; pyflakes reports nothing
new; all files parse under the Python 3.10 feature gate.

## Pending

1. **The OCR path hasn't been run since the rewrite.** Poppler wasn't
   installed on the dev machine. Run one scanned PDF through
   `extractpdfs.py` and compare its `_debug/*.txt` with a previous run.
2. There is no golden-output test. The 2026-11-30 side-by-side comparison
   script was temporary; the focused regression tests in `tests/` (2026-12-02)
   cover the recent fixes but not a full golden diff of report output.
3. The remaining regexes in `extractpdfs.py` are compiled through `re`'s
   cache rather than ahead of time. This doesn't matter much because OCR
   takes far longer.
