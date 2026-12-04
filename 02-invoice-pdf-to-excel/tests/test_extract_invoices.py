"""Checks run before every delivery: every invoice read, every total reconciled."""
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(HERE))
from extract_invoices import read_invoice  # noqa: E402

PDFS = sorted((HERE / "data" / "invoices").glob("*.pdf"))


def test_every_invoice_has_header_fields():
    for pdf in PDFS:
        inv = read_invoice(pdf)
        assert inv.number and inv.date and inv.vendor, pdf.name
        assert None not in (inv.subtotal, inv.tax, inv.total), pdf.name


def test_every_line_is_read():
    for pdf in PDFS:
        inv = read_invoice(pdf)
        assert inv.lines, pdf.name
        assert not any(p.startswith("Could not read line") for p in inv.problems), pdf.name


def test_lines_reconcile_with_subtotal():
    for pdf in PDFS:
        inv = read_invoice(pdf)
        assert abs(sum(l[3] for l in inv.lines) - inv.subtotal) < 0.01, pdf.name


def test_the_planted_vendor_error_is_caught():
    flagged = [read_invoice(p).number for p in PDFS if read_invoice(p).problems]
    assert flagged == ["INV-2044"]
