# PDF Bill Extractor

Pipeline that extracts invoice data from PDF bills (OCR for scanned pages),
classifies and de-duplicates them, re-files the PDFs by year/site, and
generates Excel + HTML reports.

## Prerequisites

- **Python 3.10+**
- Two system binaries (the pip packages are only wrappers around them):
  - **Tesseract** — OCR engine
  - **Poppler** (`pdftoppm`) — renders PDF pages to images for OCR

Both are auto-detected on Windows, Linux and macOS (see `ocr_deps.py`).
If they are not found, the scripts fail fast with exact install steps.

## Setup

### 1. Clone and install Python packages (all platforms)

```bash
git clone <repo-url> pdf-bill-extractor
cd pdf-bill-extractor
python -m venv .venv
```

Activate the virtual environment:

- **Windows (PowerShell):** `.venv\Scripts\Activate.ps1`
- **Windows (cmd):** `.venv\Scripts\activate.bat`
- **Linux/macOS:** `source .venv/bin/activate`

Then:

```bash
pip install -r requirements.txt
```

### 2. Install the system binaries

#### Windows

**Tesseract**

1. Download the installer from <https://github.com/UB-Mannheim/tesseract/wiki>
2. Run it with the default options (installs to `C:\Program Files\Tesseract-OCR`)
3. Restart your terminal — it is auto-detected, no configuration needed

**Poppler**

1. Download the latest `Release-xxxx-64bit.zip` from
   <https://github.com/oschwartz10612/poppler-windows/releases>
2. Extract it to a permanent location, e.g. `C:\poppler`
3. Point the pipeline at it with an environment variable:

   ```bat
   setx POPPLER_PATH "C:\poppler\bin"
   ```

4. Restart your terminal (or add `C:\poppler\bin` to your PATH instead)

#### Linux (Debian/Ubuntu)

```bash
sudo apt-get update
sudo apt-get install -y tesseract-ocr poppler-utils
```

#### macOS

```bash
brew install tesseract poppler
```

### 3. Verify

```bash
python setup_check.py
```

It checks the Python version, all pip packages, and both binaries, and prints
the exact fix for anything missing. Exit code `0` means you're ready.

> Overrides: set `TESSERACT_CMD` to a full path of the tesseract executable,
> and/or `POPPLER_PATH` to the directory containing `pdftoppm`.

## Usage

```bash
python extractpdfs.py     # main pipeline: extract, classify, re-file, reports
python classifypdfs.py    # layout/document-type analysis (writes CSVs)
python merge_reports.py   # merge old + fresh extraction reports
python check_merge.py     # diagnose rows lost/changed between report versions
```

Inputs come from `Input/` (or the year folders for `classifypdfs.py`); outputs
go to `Output/` — Excel reports, an HTML dashboard, exceptions report, and
re-filed PDFs. `Output/` is cleared at the start of each run, except
`invoice_extraction_old.xlsx` and `invoice_extraction_merged.xlsx`, which hold
manual review work used by `merge_reports.py`.

### Where each PDF ends up

Every input PDF is accounted for, and a reconciliation summary is printed at
the end of each run:

| Folder | Contents |
|---|---|
| `Output/<year>/` | Processed invoices, by invoice year |
| `Output/Individual Flats/<year>/<site>/` | Invoices for work in a flat |
| `Output/Not Morello/` | Invoices for other sites (Dumont, Corniche, Mono Tower) |
| `Output/Duplicates/` | A second copy with the same filename, or the same type + invoice number + amount |
| `Output/Failed/` | PDFs that errored or yielded no text |

When two files are duplicates, the one kept is the one that isn't a
"Copy of", then the one in the shallowest folder. This doesn't depend on
processing order, so re-runs give the same result. Duplicate detection by
invoice number is skipped for any PDF with missing fields, so a bad extraction
can't hide a real invoice in `Duplicates/`.

`_debug/<name>.txt` holds a per-PDF dump (parsed fields, line items, total
check, raw text). Check it first when a value looks wrong.

### Keeping manual review across re-runs

1. Rename the reviewed workbook to `Output/invoice_extraction_old.xlsx`.
2. Run `python extractpdfs.py` (the `_old` file is kept).
3. Run `python merge_reports.py`. This copies `Manual complete`, `Comment`,
   `in_scope` and cell comments onto matching rows of the fresh extraction and
   writes `Output/invoice_extraction_merged.xlsx`. New invoices keep their
   automatic `in_scope`.
4. If rows didn't carry over, run `python check_merge.py` and open
   `Output/merge_diagnostics.xlsx`.

Rows are matched on invoice fields plus `line_description`, `line_amount`,
`vat_amount` and `line_total`. A workbook reviewed **before** the fallback
line-item description cleanup may say `Hire Contract £120.00` where a fresh
report says `Hire Contract`; `merge_reports.py` recovers those annotations —
including cell comments — and prints `Recovered annotations from N legacy
description row(s)`. Rows it cannot match without guessing (for example two
identical lines, or a description that changed for another reason) are left
alone and listed in `Output/debug_missing_manual_rows.xlsx` with a warning, so
nothing lands on the wrong line; re-enter those by hand.

### Performance

Parallelism: both `extractpdfs.py` and `classifypdfs.py` use one worker
process per CPU core (minus one, max 8). Set `EXTRACT_WORKERS=N` to override,
e.g. on a machine short on RAM. Each worker runs Tesseract single-threaded
(`OMP_THREAD_LIMIT=1`, unless you set it yourself), and OCR pages are rendered
to temporary files one at a time, so memory stays flat on long scans.

Note: the HTML dashboard loads jQuery/DataTables from a CDN, so opening it
requires internet access.

## Tests

```bash
pip install -r requirements-dev.txt   # runtime deps + pytest
python -m pytest tests/
```

The default suite is hermetic (temp directories only, no network, no OCR
binaries): regression tests for stale `_debug/` cleanup, an end-to-end run of
`extractpdfs.main()` with extraction stubbed (reports are written; a failed
master copy does not abort the run), a line-description cleanup check, and a
golden-output check.

### OCR path test

`tests/test_ocr_path.py` runs a generated image-only PDF through the real OCR
branch (Poppler renders the pages, Tesseract reads them). It **skips
automatically** when `pdftoppm` or `tesseract` is missing, so the suite stays
green without them. To exercise OCR deliberately:

```bash
python setup_check.py                  # confirms Poppler + Tesseract
python -m pytest tests/test_ocr_path.py -v
```

### Golden-output baselines

`tests/test_golden_report.py` runs each fixture through the real pipeline and
compares a normalized view of the reports (columns and rows, filed-PDF layout,
dashboard structure, which exceptions sections are populated) against a
baseline per case:

| baseline | fixture | needs OCR |
|---|---|---|
| `tests/golden/report_golden.json` | single-line-item invoice, text layer | no |
| `tests/golden/report_multiline_golden.json` | multi-line invoice: time charge, qty/unit/total, dated value, continuation, zero fee, ordinal date, Total ex/Inc VAT, flat filing | no |
| `tests/golden/ocr_golden.json` | image-only (scanned) invoice, OCR path | yes (skips without it) |

A mismatch prints a unified diff and the name of the command to re-baseline:

```bash
python tests/update_golden.py   # prints each diff, then rewrites the baselines
```

Use it only when an output change is intentional, and review the diff before
committing — the baselines record what the pipeline currently produces, which
is not necessarily what it ideally should. The OCR baseline holds normalized
values (chosen source, parsed fields, line-item count and OCR-normalized line
items, statuses, filed destination), **never raw OCR text**, which moves with
Poppler/Tesseract versions and scan quality.

Fixtures are generated from `tests/make_fixtures.py` — no invoice PDFs or
private data are checked in.

## Project layout

| File | Purpose |
|---|---|
| `extractpdfs.py` | Main extraction pipeline (multi-process) |
| `classifypdfs.py` | Invoice layout / document type classifier |
| `merge_reports.py` | Merges old + fresh Excel reports |
| `check_merge.py` | Row-level diff between report versions |
| `excel_report.py` | Shared Excel writer (merges, widths, heights) |
| `html_report.py` | Interactive HTML dashboard generator |
| `exceptions_report.py` | HTML exceptions report (dups, errors, mismatches) |
| `pdf_text.py` | Shared text extraction (pdfplumber text layer + Tesseract OCR) |
| `report_common.py` | Shared helpers for grouping / mismatch detection |
| `ocr_deps.py` | Tesseract/Poppler detection + friendly error messages |
| `setup_check.py` | Environment diagnostic (`python setup_check.py`) |
| `scripts/debug/` | One-off per-PDF inspection scripts |

## Troubleshooting

- **`ERROR: missing OCR dependency(ies)`** — follow the printed instructions;
  on Windows make sure you restarted the terminal after installing.
- **OCR slow / no text** — Tesseract is only used for scanned PDFs; digitally
  created PDFs are read directly with pdfplumber.
- **OCR fails on Windows although Poppler is installed:** set `POPPLER_PATH`
  to the folder that contains `pdftoppm.exe` (e.g. `C:\poppler\bin`), or add
  that folder to PATH.
- **Run is slow or the machine runs out of memory:** lower the worker count,
  e.g. `EXTRACT_WORKERS=2 python extractpdfs.py`.
- **Reports open but no filter boxes** — the page needs internet access for
  the CDN scripts.

## Project notes

- `HANDOFF.md`: current state, how to run, open items. Read this first.
- `PROGRESS.md`: dated log of past sessions.
