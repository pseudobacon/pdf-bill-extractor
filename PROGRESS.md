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

## 2026-12-02 (later) — OCR validation, golden check, regex precompilation

**Done**
- `3cdbf2c`: **OCR path validated** — Poppler installed (`pdftoppm 26.11.0`),
  and an image-only PDF (text layer empty, so the OCR branch is forced) run
  through `extractpdfs.py`. `CHOSEN_SOURCE: ocr`; invoice number, date and
  amount parsed; detail block and one line item extracted (125.00 + 25.00 VAT
  = 150.00); PDF filed under `Output/<year>/`; Excel, dashboard and exceptions
  reports written and containing the values. `POPPLER_PATH` verified against a
  poppler bin directory that is not on `PATH`. Also fixed `ocr_deps.py`
  reporting an I/O error instead of the Poppler version (`pdftoppm` answers
  `-v`, not `--version`).
- `974a833`: golden-output check (`tests/test_golden_report.py`) comparing a
  normalized report view against `tests/golden/report_golden.json`, with
  `tests/update_golden.py` to re-baseline (prints the diff first). `conftest`
  grew `make_sandbox()` so the script and the fixture share one definition.
- `8bb7659`: per-line regexes precompiled at module scope (29 patterns).
  Five had been rebuilt by string concatenation per call, and
  `extract_line_items` rebuilt a six-pattern skip list per line.
- `0df4b55`: import fixes flagged by pyflakes.

**Checks**
- OCR `_debug` dump compared byte for byte with the pre-rewrite code
  (`64dc6eb`) on the same fixture: **identical** — the rewrite did not change
  OCR extraction. The old code still dies on the single-line-item Excel bug
  the rewrite fixed, so it cannot produce a report for this fixture.
- Regex precompilation checked two ways: pattern text and flags asserted
  identical for all hoisted patterns; and a richer synthetic invoice
  (time-charge line, qty/unit/amount/total line, dated-value line, zero annual
  fee, continuation lines, ordinal date, credit number, Total ex VAT vs
  Total Inc. VAT) produced identical columns, rows, filed-PDF layout and
  `_debug` dump from the pre-change and post-change code.
- 17/17 tests pass with Poppler + Tesseract installed (6 of them the OCR
  path). With the binaries hidden: 11 passed, 6 skipped — still hermetic.
- Golden check verified to fail with a unified diff plus the re-baseline
  command when a field is changed.
- pyflakes: nothing new. All files parse under the Python 3.10 feature gate.

**Noted**
- OCR collapses columns, so a scanned header reading `Description Amount` does
  not anchor the detail block (the parser wants a bare `Description`) and no
  line items are found — the invoice is still extracted and reported, flagged
  as Missing Data + Amount Mismatch. Same in the pre-rewrite code, so not a
  regression; it is a heuristic limit worth checking against a real scan.

## 2026-12-02 (later still) — rewrite validated against the real invoices

**Done**
- `ad8b334`: multi-line-item golden fixture + golden checks run one case per
  baseline file (`tests/golden/report_multiline_golden.json`).
- `57b50d3`: OCR golden baseline (`tests/golden/ocr_golden.json`) +
  `ocr_normalise()` shared helper in `conftest`.

**Validation — `252579.pdf` (real scan) and the Switch2 text-layer PDF**
Run in throwaway worktrees under `/tmp` (baseline `64dc6eb`, current `d6690df`),
each with its own `Input/`, `Output/` and `_debug/`; nothing real is committed.

- Scan: no text layer (0 chars; one 1654×2338 JPEG at 200 dpi) and
  `CHOSEN_SOURCE: ocr` — OCR genuinely used. `POPPLER_PATH` re-checked on it
  against a poppler bin dir not on `PATH`: identical `_debug` dump.
- Scan fields: number, date and amount extracted; detail block and 6 line
  items found; 1 report row (the other 5 lines are £0.00, excluded from rows
  as they always were); totals reconcile to the penny (line sum + VAT = invoice
  amount); filed `Output/2016/`; no false Missing Data / Mismatch flags.
- Scan `_debug` vs `64dc6eb`: PARSED SUMMARY, DETAIL, LINE ITEMS and TOTAL
  CHECK **identical**; raw OCR text and `LINES_REF` differ slightly (98 → 94
  lines) because the rewrite renders grayscale and passes `--oem 3 --psm 6`
  where the old code sent RGB images with no config. Classified as intentional
  improvement + OCR/environment variation — every extracted value matches.
- Text-layer control: text layer used (not OCR); `_debug` dump **byte-identical**
  to `64dc6eb`; same filed destination. The non-OCR path did not regress.
- Collapsed-header case: the real scan reads `Item Detail Quantity Unit Line
  Value` then a bare `Charges` line, which anchors the detail block, so the
  synthetic fixture's limitation did not bite it — same in both versions.
  **Parser left unchanged**, per the no-guessing policy.
- `process_pdf` compared function-for-function with `64dc6eb`: the only
  difference is the all-£0.00-lines fix.
- Notable: `64dc6eb` crashes (`UnboundLocalError` in `excel_report.py`) on
  **both** real invoices and writes no reports at all — so report shape has no
  baseline for them, and the rewrite turns a hard failure into a completed run.

**Checks**
- 23/23 tests pass with the OCR binaries (7 OCR-dependent). With them hidden:
  16 passed, 7 skipped.
- New baselines verified to catch a changed row amount, a flipped status flag,
  a moved filed destination, and a dropped row; the OCR baseline verified to
  catch a changed parsed amount.
- pyflakes: nothing new. All files parse under the Python 3.10 feature gate.

**Committed only:** test code, generated synthetic baselines (JSON), docs. No
invoice PDFs, reports, `_debug` dumps or extracted real values.

## 2026-12-02 (final) — Dated-value diagnosis, then a fallback description cleanup

**Diagnosis, no parser change.** Re-ran both real invoices in throwaway
worktrees to find out whether the dated-value defect — a `<desc> <qty> <date>
<word> <amt> <word> <amt>` line taking the second, VAT, figure as the line
amount — reaches real data. **It does not:** 0/23 detail lines on the scan and
0/12 on the control carry the `<amt> WORD <amt>` tail, the scan has no numeric
date in its detail block at all, and the control's single numeric date is prose.
Both invoices reconcile and raise no flags. Parser left alone; the multi-line
golden baseline stays the tripwire.

**Presentation-only fix (measured first, then approved).** The fallback branch
could leave a currency figure inside a description when a line carried the same
figure twice: on the real scan a line reading `Hire Contract <amount>
<amount>` produced a description starting `Hire Contract <amount> …` beside a
`line_amount` of the same figure. New
`_strip_duplicate_currency()` removes a trailing `£`/`$`/`€` figure only when it
equals that item's own `line_amount`, from the fallback branch only, applied
after `is_valid_charge()` so that no item can ever be dropped. Rates, unit
prices, quantities and symbol-less numbers keep their text. Amounts, VAT,
totals, statuses and filing are untouched.

- Measured on the real invoices in a pristine-vs-changed worktree pair: 1 of 6
  scan descriptions changed (the artefact itself), the control unchanged, item
  counts, amount sequences, totals and filed files identical. All three golden
  baselines unchanged — none re-baselined.
- ⚠️ `merge_reports.py` matches line-level identity on `line_description`, so
  manual annotations on affected rows of an already-annotated workbook need
  re-entering once.
- New `tests/test_line_description_cleanup.py` (8 parsing cases + 2 pipeline
  checks). 33/33 tests pass; pyflakes nothing new; all files parse under the
  Python 3.10 feature gate.

**Committed only:** the parser change, one new test file, docs. No invoice PDFs,
`_debug` dumps, reports or extracted real values.

## 2026-12-02 (final) — Legacy annotated workbooks survive the description cleanup

The cleanup above changed `line_description`, and `merge_reports.py` uses
`line_description` in its line-level match key (`preferred_line_cols`). Measured
first: merging a workbook annotated before the cleanup lost everything hanging
off that join for the affected row — `Manual complete`, `Comment`, a hand-set
`in_scope` and the cell comment (`Old Manual=Y 2 → Merged Manual=Y 1`, comments
carried across 0) — while unaffected rows transferred normally.

**Chosen fix (strict, after review):** the primary join is untouched. A second
pass (`recover_legacy_description_matches()`) looks only at rows the primary
join left unmatched, pairs each with the old row that agrees on every key field
except the description once `legacy_description()` reduces both — i.e. the only
difference may be the cleanup artefact — and refuses to pair at all when a group
has more than one candidate on either side. Row order is never used to guess;
ambiguity is a printed warning plus `debug_missing_manual_rows.xlsx`.

- `legacy_description()` mirrors `extractpdfs._strip_duplicate_currency` rather
  than importing it, so `merge_reports.py` still needs only pandas/openpyxl;
  a parametrised test pins the two together against drift.
- Rescued rows carry their old `_old_row`, so cell comments transfer too.
- `Lost Manual=Y rows` counted match-key strings and would have reported
  rescued rows as lost; it now identifies rows by `_old_row`.
- Left alone deliberately: `category` is not in `MANUAL_COLS`, so hand-edited
  categories are never carried across by `merge_reports.py` even when a row
  matches. Pre-existing, and a different decision from this one.
- New `tests/test_merge_reports_legacy_match.py` — `merge_reports.py` had no
  tests at all. 15 tests: legacy↔current match (values + cell comments),
  identical legacy twins refused with a warning rather than guessed, a row that
  changed for another reason left unmatched and reported, report columns and
  amounts unchanged, normalisers cannot drift. 48/48 suite with and without the
  OCR binaries; pyflakes nothing new; all tracked files parse under the 3.10 gate.

**Committed only:** `merge_reports.py`, one new test file, docs. No workbooks,
invoice PDFs, `_debug` dumps or extracted real values.
