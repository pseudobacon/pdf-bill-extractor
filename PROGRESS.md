# PROGRESS — work log

> A dated log with one entry per session; add new entries at the end and don't
> edit old ones. You don't need to read it to work on the project: the current
> state is in `HANDOFF.md`. Entries before 2026-11-30 were written afterwards
> from the git history.

## 2026-11-21 — Initial import and module split

**Done**
- `fcc4689`: committed the existing pipeline. It was one extractor file
  (pdfplumber with a Tesseract fallback) that sorted the PDFs by flat and year
  and wrote Excel and HTML reports. The client PDFs (`Input/`, `Output/`,
  `*.pdf`) and the debug dumps are git-ignored.
- `73ca483`: moved the Excel, HTML dashboard, exceptions report and mismatch
  helpers out of `extractpdfs.py` into their own modules.
- `797bbf1`: added `Output/Failed/` so unreadable PDFs are filed instead of
  dropped, plus per-run reconciliation counters and case-insensitive PDF
  globbing.
- `02b2f53`: kept the one-off inspection scripts (`scripts/debug/`) that had
  been hidden under the ignored `Input/` tree.

**Notes**
- The link fix in `797bbf1` put a backslash inside an f-string expression.
  That broke Python 3.10 and 3.11 and was fixed on 2026-11-30.

## 2026-11-22 — Cross-platform setup

**Done**
- `64dc6eb`: added `ocr_deps.py` (finds Tesseract and Poppler, reads the
  `TESSERACT_CMD` and `POPPLER_PATH` overrides, and prints install steps when
  either is missing), `requirements.txt`, `setup_check.py`, and a README
  covering setup on Windows, Linux and macOS.

## 2026-11-30 — Review for bugs and performance

**Done** (`258813a`, branch `fix/review-perf-and-bugs`, not pushed)
- **Bugs fixed:**
  - Python 3.10/3.11 SyntaxError.
  - `POPPLER_PATH` was ignored (pdf2image has no global setting for it).
  - The Excel writer crashed when every invoice had one line.
  - Filename duplicates were counted twice in the reconciliation.
  - All-£0.00 invoices went to Failed.
  - Which duplicate was kept depended on worker timing.
  - The HTML report escaped text twice and used `fHeader` instead of
    `fixedHeader`.
  - `merge_reports.py` crashed on its own output. Its fill-down, merging,
    comments and `in_scope` handling were all corrected.
  - Re-runs deleted the `_old` and `_merged` workbooks.
- **Performance:**
  - Tesseract runs single-threaded in each worker, which avoids
    oversubscribing the CPU.
  - OCR pages are rendered to grayscale temp files and OCR'd one at a time.
  - The worker cap is now cores minus one, up to 8 (`EXTRACT_WORKERS`
    overrides it).
  - `classifypdfs.py` runs in parallel.
  - Report grouping is vectorised.
  - The regexes in the busiest loops are precompiled.
- **Cleanup:** text extraction now lives in one shared `pdf_text.py`, and the
  duplicated report helpers were merged into `report_common.py`.
- **Docs:** added `HANDOFF.md` and this file. The README now covers where
  each PDF ends up, the manual-review merge workflow, performance settings
  and troubleshooting.

**Checks**
- Ran the original and new code side by side on generated text-layer PDFs.
  Excel, HTML, `_debug` dumps and the `classifypdfs.py` CSVs match apart from
  the intended fixes.
- The original Excel writer crashed on a frame where every invoice had one
  line; the new one doesn't.
- Tested the merge with a manual `Y`, an `in_scope` override and a cell
  comment. All three carried over, with no overlapping merges.
- All files parse on Python 3.10, and pyflakes reports nothing new.

**Not verified**
- The OCR path hasn't run since the rewrite, because Poppler isn't installed
  on the dev machine. This is the first item in `HANDOFF.md` §Pending.

## 2026-12-02 — Robustness fixes and regression tests

**Done**
- `452cd39`: stale `_debug/` cleanup. `clear_stale_debug_artifacts()` runs
  after the Output/ cleanup and removes `.txt` dumps whose input PDF no
  longer exists. Live names come from `debug_artifact_name()`, the same rule
  `debug_dump` uses to name its files, so the two can't drift apart. Non-.txt
  files and subdirectories are left untouched.
- `781302c`: master-copy exception safety. Kept, flat, not-Morello and
  duplicate-master copies went through `copy_master()`, in the same style as
  the already-wrapped discarded/failed copies. A failure (disk full,
  permissions) logs an actionable ERROR with the exception repr, keeps the
  invoice row with the original input path in `file`, and adds the failure to
  the Errors section of the exceptions report, so the run always reaches the
  report writers.
- `ad32427`: `tests/` (pytest) with regression tests for both fixes plus an
  end-to-end `extractpdfs.main()` test (extraction stubbed, in-process
  executor; hermetic — no network, no OCR binaries). `requirements-dev.txt`
  and a README Tests section.
- `5362388`: ignore `.pi/` agent session state.

**Checks**
- 6/6 tests pass.
- Smoke: a hand-built text-layer PDF through the real `extract_text_pdf` +
  `parse_lines` path (number, date, amount all parsed).
- pyflakes: nothing new (one pre-existing f-string note in the
  reconciliation print remains).
- All files parse under the Python 3.10 feature gate.

**Not verified**
- OCR path still blocked on Poppler (unchanged, still §Pending 1).
