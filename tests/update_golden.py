#!/usr/bin/env python3
"""Regenerate the golden report baselines under tests/golden/.

    python tests/update_golden.py

Runs each fixture through the pipeline, prints a unified diff against the
committed baseline, and rewrites the file. Review the diffs before committing
— these are the intended output contract.

The text-layer cases always run. The OCR baseline (ocr_golden.json) is only
regenerated when Poppler (pdftoppm) and Tesseract are available; otherwise it
is skipped with a notice, so this script works on a machine without OCR.
"""

import difflib
import shutil
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent))

from conftest import InlineExecutor, make_sandbox  # noqa: E402
import extractpdfs  # noqa: E402
from test_golden_report import (  # noqa: E402
    CASES, OCR_GOLDEN_PATH, _dump, build_normalized_ocr_report, build_normalized_text_report,
)

OCR_BINARIES = ("pdftoppm", "tesseract")


def _write_baseline(path: Path, payload: dict) -> str:
    new = _dump(payload)
    old = path.read_text(encoding="utf-8") if path.exists() else ""
    if new == old:
        return f"unchanged: {path.name}"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(new, encoding="utf-8")
    diff = "\n".join(difflib.unified_diff(
        old.splitlines(), new.splitlines(),
        fromfile=f"a/{path.name}", tofile=f"b/{path.name}", lineterm=""))
    return f"rewrote {path.name}\n{diff}"


def main() -> int:
    # Text-layer cases need neither a process pool nor OCR binaries.
    extractpdfs.ProcessPoolExecutor = InlineExecutor
    extractpdfs.ensure_ocr_ready = lambda: None

    for case in sorted(CASES):
        with tempfile.TemporaryDirectory() as td:
            base = Path(td) / "project"
            (base / "Input").mkdir(parents=True)
            make_sandbox(base)
            payload = build_normalized_text_report(base, case)
        print(_write_baseline(CASES[case]["golden"], payload))

    if all(shutil.which(b) for b in OCR_BINARIES):
        # The OCR case needs the real pool semantics only in-process too.
        with tempfile.TemporaryDirectory() as td:
            base = Path(td) / "project"
            (base / "Input").mkdir(parents=True)
            make_sandbox(base)
            payload = build_normalized_ocr_report(base)
        print(_write_baseline(OCR_GOLDEN_PATH, payload))
    else:
        missing = [b for b in OCR_BINARIES if not shutil.which(b)]
        print(f"skipped ocr_golden.json: missing {', '.join(missing)} "
              f"(install Poppler + Tesseract to regenerate it)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
