"""Deterministic synthetic invoice fixtures for tests.

No real invoices, no private data — all content here is invented. Two kinds:

  build_text_pdf    -- a digitally created PDF with a real text layer
                       (hand-assembled PDF, no third-party writer needed).
                       Hermetic: needs no external binaries.
  build_scanned_pdf -- an image-only PDF (no text layer), so extraction must
                       fall back to OCR. Needs Pillow only to *build*; running
                       the OCR path also needs Poppler + Tesseract.

Both are byte-for-byte reproducible for a given spec.
"""

from pathlib import Path

# ---------------------------------------------------------------------------
# The synthetic invoice both fixture types render. Values are asserted in the
# tests, so keep them in one place.
# ---------------------------------------------------------------------------
INVOICE_NUMBER = "ACME-0001"
INVOICE_DATE = "04/02/2024"          # rendered date; pipeline reports 04/02/24
LINE_DESCRIPTION = "Routine Maintenance - Hours 10.00"
LINE_AMOUNT = "125.00"
VAT_AMOUNT = "25.00"
TOTAL_AMOUNT = "150.00"

# (text, x, y) in PDF points. The amount column sits far right so the text
# layer keeps description and amount on one line but visually separate.
TEXT_PDF_LINES = [
    ("ACME PROPERTY MANAGEMENT LTD", 72, 740),
    ("Unit 7, 12 Example Street, Metropolis", 72, 726),
    ("INVOICE", 72, 700),
    (f"Invoice Number: {INVOICE_NUMBER}", 72, 676),
    (f"Invoice Date: {INVOICE_DATE}", 72, 662),
    ("Bill To: Example Client Ltd", 72, 648),
    ("Description", 72, 616),
    (LINE_DESCRIPTION, 72, 600),
    (f"VAT 20%", 72, 586),
    ("Total Inc. VAT", 72, 572),
    ("Please pay within 30 days.", 72, 548),
]
TEXT_PDF_AMOUNTS = [
    (LINE_AMOUNT, 380, 600),
    (VAT_AMOUNT, 380, 586),
    (TOTAL_AMOUNT, 380, 572),
]

# Same content, as plain lines for the image-only (scanned) fixture.
# The bare "Description" header is what the detail-block parser anchors on.
SCANNED_PDF_LINES = [
    "ACME PROPERTY MANAGEMENT LTD",
    "Unit 7, 12 Example Street, Metropolis",
    "",
    "INVOICE",
    f"Invoice Number: {INVOICE_NUMBER}",
    f"Invoice Date: {INVOICE_DATE}",
    "Bill To: Example Client Ltd",
    "",
    "Description",
    f"{LINE_DESCRIPTION}    {LINE_AMOUNT}",
    f"VAT 20%    {VAT_AMOUNT}",
    f"Total Inc. VAT    {TOTAL_AMOUNT}",
    "",
    "Please pay within 30 days.",
]

# ---------------------------------------------------------------------------
# Multi-line-item invoice: exercises several line-item patterns in one page.
# Invented content. The stated totals are arithmetically coherent (ex VAT
# 380.50 + VAT 76.10 = 456.60); what the parser extracts from each line is
# whatever the current heuristics produce, and the golden baseline records
# that. If a parsing change alters the rows, totals or statuses, the golden
# check fails and the baseline must be reviewed and re-baselined.
#
# Covered by this fixture:
#   - "Invoice Date: 3rd March 2024"   -> ordinal-date normalisation
#   - bare "Description" header        -> detail-block anchor
#   - "Flat 12 ..." in the detail      -> Domestic category, flat filing path
#   - "Time charge ... ( ... ) 0.50"   -> time-charge line pattern
#   - "... 2 hour 120.00 240.00"       -> qty / unit / amount / total pattern
#   - "... 1 12/03/2024 GBP 95.50 VAT" -> dated-value line pattern
#   - "Mapress coupling ..."           -> continuation line appended to the
#                                         previous item
#   - "Annual Fee = £0.00"             -> zero-fee item (dropped from rows)
#   - "Invoice No: ... schedule ..."   -> continuation skip pattern
#   - Total ex VAT / VAT / Total Inc. VAT -> amount priority selection
# ---------------------------------------------------------------------------
MULTILINE_INVOICE_NUMBER = "ACME-2002"
MULTILINE_TOTAL_INCL_VAT = "456.60"

MULTILINE_PDF_LINES = [
    ("ACME PROPERTY MANAGEMENT LTD", 72, 750),
    ("Unit 7, 12 Example Street, Metropolis", 72, 738),
    ("INVOICE", 72, 720),
    (f"Invoice Number: {MULTILINE_INVOICE_NUMBER}", 72, 702),
    ("Invoice Date: 3rd March 2024", 72, 690),
    ("Bill To: Example Client Ltd", 72, 678),
    ("Description", 72, 660),
    ("Flat 12 Example House", 72, 642),
    ("Time charge using Standard rate (Mon-Fri 08:00 - 17:00) 0.50", 72, 624),
    ("Planned Preventative Maintenance 2 hour", 72, 612),
    ("Boiler Service 1 12/03/2024 GBP 95.50 VAT", 72, 600),
    ("Mapress coupling 3/4 inch reduction with tee", 72, 588),
    ("Annual Fee = £0.00", 72, 576),
    (f"Invoice No: {MULTILINE_INVOICE_NUMBER} schedule of works", 72, 564),
    ("Please remit payments", 72, 540),
    ("Total ex VAT", 72, 522),
    ("VAT 20%", 72, 510),
    ("Total Inc. VAT", 72, 498),
]
MULTILINE_PDF_AMOUNTS = [
    ("45.00", 400, 624),
    ("120.00", 400, 612),
    ("240.00", 470, 612),
    ("19.10", 470, 600),
    ("380.50", 400, 522),
    ("76.10", 400, 510),
    ("456.60", 400, 498),
]

_FONT_CANDIDATES = [
    # macOS
    "/System/Library/Fonts/Supplemental/Arial.ttf",
    "/Library/Fonts/Arial.ttf",
    # Linux
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
]


def find_font():
    """First usable TrueType font, or None. OCR needs clean glyphs."""
    for cand in _FONT_CANDIDATES:
        if Path(cand).is_file():
            return cand
    return None


def _escape_pdf_text(text: str) -> str:
    return text.replace("\\", r"\\").replace("(", r"\(").replace(")", r"\)")


def build_text_pdf(dest: Path, lines=None, amounts=None) -> Path:
    """Write a minimal one-page PDF with a text layer. Byte-deterministic."""
    lines = TEXT_PDF_LINES if lines is None else lines
    amounts = TEXT_PDF_AMOUNTS if amounts is None else amounts
    ops = []
    for text, x, y in list(lines) + list(amounts):
        ops.append(f"BT /F1 10 Tf {x} {y} Td ({_escape_pdf_text(text)}) Tj ET")
    # latin-1 so a £ in the content stream round-trips through pdfplumber.
    content = "\n".join(ops).encode("latin-1")

    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
        b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Length " + str(len(content)).encode() + b" >>\nstream\n" + content + b"\nendstream",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets = []
    for i, body in enumerate(objects, 1):
        offsets.append(len(out))
        out += f"{i} 0 obj\n".encode("ascii") + body + b"\nendobj\n"
    xref_pos = len(out)
    out += b"xref\n0 6\n0000000000 65535 f \n"
    for off in offsets:
        out += f"{off:010d} 00000 n \n".encode("ascii")
    out += b"trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n"
    out += str(xref_pos).encode("ascii") + b"\n%%EOF"

    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_bytes(bytes(out))
    return dest


def build_scanned_pdf(dest: Path, dpi: int = 300) -> Path:
    """Write a one-page image-only PDF (no text layer) rendering the invoice.

    Requires Pillow. The result has no text layer, so the pipeline must use
    OCR to extract anything from it.
    """
    from PIL import Image, ImageDraw, ImageFont

    font_path = find_font()
    if font_path is None:
        raise RuntimeError(
            "no usable TrueType font found; searched: " + ", ".join(_FONT_CANDIDATES)
        )

    scale = dpi / 72.0
    width = int(612 * scale)
    height = int(792 * scale)
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)

    y = int(90 * scale)
    for line in SCANNED_PDF_LINES:
        size = int(16 * scale)
        font = ImageFont.truetype(font_path, size)
        if line:
            draw.text((int(60 * scale), y), line, fill="black", font=font)
        y += int(size * 1.9)

    dest.parent.mkdir(parents=True, exist_ok=True)
    img.save(dest, "PDF", resolution=float(dpi))
    return dest
