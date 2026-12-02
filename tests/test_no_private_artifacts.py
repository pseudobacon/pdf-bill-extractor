"""Nothing derived from a real invoice may end up in the repository.

The pipeline reads client PDFs from `Input/` and writes re-filed PDFs, Excel and
HTML reports, CSV diagnostics and `_debug/` text dumps — every one of those holds
invoice text. `.gitignore` keeps them out; this test is what notices if a rule is
loosened, if a new artifact path appears, or if a PDF is committed under an
innocent-looking name.

It is deliberately name-agnostic: no real invoice filename is written into this
file, because any PDF at all is rejected.
"""

import subprocess
from pathlib import Path

import pytest

REPO = Path(__file__).resolve().parents[1]

DOCUMENT_MAGIC = (b"%PDF", b"PK\x03\x04")  # PDF; zip-based Office/CSV-free containers (xlsx, docx)
ARTIFACT_SUFFIXES = {".xls", ".xlsx", ".htm", ".html", ".csv"}
ARTIFACT_DIRS = ("Input/", "Output/", "_debug/")


def _git(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run(["git", "-C", str(REPO), *args], capture_output=True, text=True)


def _tracked_files() -> list:
    return [line for line in _git("ls-files").stdout.splitlines() if line.strip()]


@pytest.fixture(scope="module")
def tracked():
    if _git("rev-parse", "--git-dir").returncode != 0:
        pytest.skip("not a git repository (source tree without history)")
    return _tracked_files()


def _ignored(paths: list) -> set:
    """The subset of `paths` that git would ignore, in one check-ignore call."""
    if not paths:
        return set()
    result = subprocess.run(
        ["git", "-C", str(REPO), "check-ignore", "--stdin"],
        input="\n".join(paths), capture_output=True, text=True,
    )
    return {line for line in result.stdout.splitlines() if line.strip()}


# ---------------------------------------------------------------------------
# What must never be tracked
# ---------------------------------------------------------------------------
def test_no_pdf_is_tracked(tracked):
    """Any PDF at all — a client invoice is a PDF, and so is every re-filed copy."""
    assert [p for p in tracked if Path(p).suffix.lower() == ".pdf"] == []


def test_no_pipeline_artifact_path_is_tracked(tracked):
    offenders = [
        p for p in tracked
        if p.startswith(ARTIFACT_DIRS) or Path(p).suffix.lower() in ARTIFACT_SUFFIXES
    ]
    assert offenders == []


def test_no_tracked_file_is_a_disguised_document(tracked):
    """Catches `notes.txt` that is really a PDF or an xlsx renamed to dodge the name rules."""
    disguised = []
    for rel in tracked:
        path = REPO / rel
        if not path.is_file():
            continue
        with path.open("rb") as handle:
            head = handle.read(4)
        if any(head.startswith(magic) for magic in DOCUMENT_MAGIC):
            disguised.append(rel)
    assert disguised == []


# ---------------------------------------------------------------------------
# The rules that keep them out
# ---------------------------------------------------------------------------
def test_invoice_pdfs_in_the_working_tree_are_ignored():
    """Whatever real invoices happen to be sitting in the tree right now."""
    present = sorted(str(p.relative_to(REPO)) for p in REPO.glob("*.[pP][dD][fF]"))
    untracked = [
        p for p in present
        if _git("ls-files", "--error-unmatch", p).returncode != 0
    ]
    if not untracked:
        pytest.skip("no invoice PDFs in the working tree to check (fresh clone or worktree)")
    assert _ignored(untracked) == set(untracked)


@pytest.mark.parametrize("path", [
    "some/invoice/2024-01.PDF",
    "Input/2024/invoice.pdf",
    "Input/inbox/copy of invoice.Pdf",
    "Output/invoice_extraction.xlsx",
    "Output/invoice_extraction.html",
    "Output/extraction_exceptions.html",
    "Output/debug_unmatched_rows.xlsx",
    "Output/Individual Flats/2025/site/invoice.pdf",
    "_debug/invoice.txt",
    "invoice_diagnostic.csv",          # classifypdfs.py writes this at the root
    "invoice_layout_summary.csv",      # ... and this
    "merged_report.xlsx",
    "dashboard.html",
    "layout_summary.csv",
    "hire_contract_ocr.txt",           # hand-made OCR text dumps
    "ocr_dump.txt",
])
def test_artifact_paths_are_ignored(path):
    assert path in _ignored([path]), f"{path} is not ignored — a real invoice artifact could be committed"


def test_source_and_fixtures_are_not_ignored(tracked):
    """The guard must not swallow the things the repo does want to keep."""
    keep = [p for p in tracked if Path(p).suffix in {".py", ".md", ".json"} or p.startswith("requirements")]
    assert keep, "expected source, docs and golden fixtures to be tracked"
    assert _ignored(keep) == set()
