#!/usr/bin/env python3
"""Regenerate the golden report baseline (tests/golden/report_golden.json).

    python tests/update_golden.py

Runs the pipeline over the synthetic fixture, prints a unified diff against
the committed baseline, and rewrites the file. Review the diff before
committing — it is the intended output contract for the text-layer path.
"""

import difflib
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent))

from test_golden_report import GOLDEN_PATH, _dump, normalized_report  # noqa: E402
from conftest import InlineExecutor, make_sandbox  # noqa: E402
import extractpdfs  # noqa: E402


def main() -> int:
    extractpdfs.ProcessPoolExecutor = InlineExecutor
    # Text-layer fixture only: no OCR binaries needed to re-baseline.
    extractpdfs.ensure_ocr_ready = lambda: None
    with tempfile.TemporaryDirectory() as td:
        base = Path(td) / "project"
        (base / "Input").mkdir(parents=True)
        make_sandbox(base)
        actual = normalized_report(base)

    new = _dump(actual)
    old = GOLDEN_PATH.read_text(encoding="utf-8") if GOLDEN_PATH.exists() else ""

    if new == old:
        print(f"Unchanged: {GOLDEN_PATH}")
        return 0

    diff = "\n".join(difflib.unified_diff(
        old.splitlines(), new.splitlines(),
        fromfile=str(GOLDEN_PATH), tofile="regenerated", lineterm="",
    ))
    GOLDEN_PATH.parent.mkdir(parents=True, exist_ok=True)
    GOLDEN_PATH.write_text(new, encoding="utf-8")
    print(f"Rewrote {GOLDEN_PATH}\n")
    print(diff)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
