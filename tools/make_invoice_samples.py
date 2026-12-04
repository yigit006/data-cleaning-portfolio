"""Generate synthetic invoice PDFs in two different layouts.

All vendors, customers and figures are invented. One invoice contains a
deliberate arithmetic error so the extractor can show that it catches it.
"""
import random
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

random.seed(7)
OUT = Path(__file__).resolve().parents[1] / "02-invoice-pdf-to-excel" / "data" / "invoices"

ITEMS = [
    ("Printer paper A4 (box)", 18.40), ("Toner cartridge black", 72.00),
    ("Desk organiser", 12.95), ("Ballpoint pens (pack of 20)", 6.80),
    ("Whiteboard markers (set)", 9.60), ("Ergonomic chair mat", 48.50),
    ("USB flash drive 64GB", 11.25), ("Label maker tape", 14.30),
]

VENDORS = [
    ("Greenleaf Office Supply", "grid"),
    ("Brightline Stationers", "plain"),
]


def make_invoice(n: int, vendor: str, layout: str, date: str, break_total: bool = False) -> None:
    styles = getSampleStyleSheet()
    lines = random.sample(ITEMS, random.randint(3, 6))
    rows = []
    for desc, price in lines:
        qty = random.randint(1, 10)
        rows.append((desc, qty, price, round(qty * price, 2)))
    subtotal = round(sum(r[3] for r in rows), 2)
    tax = round(subtotal * 0.20, 2)
    total = round(subtotal + tax, 2)
    if break_total:
        total = round(total + 10.00, 2)  # the vendor's typo

    path = OUT / f"INV-{n}.pdf"
    doc = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=50, rightMargin=50)
    story = [
        Paragraph(f"<b>{vendor}</b>", styles["Title"]),
        Paragraph(f"Invoice No: INV-{n}", styles["Normal"]),
        Paragraph(f"Invoice Date: {date}", styles["Normal"]),
        Paragraph("Bill To: Harbor Point Dental Clinic", styles["Normal"]),
        Spacer(1, 18),
    ]
    data = [["Description", "Qty", "Unit Price", "Amount"]]
    data += [[d, str(q), f"{p:,.2f}", f"{a:,.2f}"] for d, q, p, a in rows]
    t = Table(data, colWidths=[250, 50, 90, 90])
    style = [("ALIGN", (1, 0), (-1, -1), "RIGHT"), ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold")]
    if layout == "grid":
        style += [("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                  ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey)]
    else:
        style += [("LINEBELOW", (0, 0), (-1, 0), 1, colors.black)]
    t.setStyle(TableStyle(style))
    story += [t, Spacer(1, 12)]
    for label, val in [("Subtotal", subtotal), ("VAT 20%", tax), ("Total", total)]:
        story.append(Paragraph(f"{label}: {val:,.2f} GBP", styles["Normal"]))
    doc.build(story)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    dates = ["03/11/2026", "07/11/2026", "12/11/2026", "18/11/2026", "24/11/2026", "28/11/2026"]
    for i, d in enumerate(dates):
        vendor, layout = VENDORS[i % 2]
        make_invoice(2041 + i, vendor, layout, d, break_total=(i == 3))
    print(f"wrote {len(dates)} invoices to {OUT}")


if __name__ == "__main__":
    main()
