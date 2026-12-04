"""Pull line items out of a folder of invoice PDFs into one Excel workbook.

Usage:
    python extract_invoices.py data/invoices output/invoices.xlsx

Works on PDFs whose text can be selected (exported from accounting software,
not scanned). Every invoice is checked: line amounts must add up to the
subtotal, and subtotal + tax must equal the total. Anything that does not
add up is marked "Mismatch" instead of being silently corrected.

Uses pdfplumber (MIT licence), so the script can be handed to a client.
"""
from __future__ import annotations

import re
import sys
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill

NUM = r"[\d,]+\.\d{2}"
LINE_RE = re.compile(rf"^(?P<desc>.+?)\s+(?P<qty>\d+)\s+(?P<price>{NUM})\s+(?P<amount>{NUM})$")


def money(s: str) -> float:
    return float(s.replace(",", ""))


@dataclass
class Invoice:
    file: str
    number: str = ""
    date: datetime | None = None
    vendor: str = ""
    subtotal: float | None = None
    tax: float | None = None
    total: float | None = None
    currency: str = ""
    lines: list[tuple[str, int, float, float]] = field(default_factory=list)
    problems: list[str] = field(default_factory=list)


def read_invoice(pdf: Path) -> Invoice:
    inv = Invoice(file=pdf.name)
    with pdfplumber.open(pdf) as doc:
        text = "\n".join(page.extract_text() or "" for page in doc.pages)
    if not text.strip():
        inv.problems.append("No text layer - looks scanned, needs OCR")
        return inv

    rows = [r.strip() for r in text.splitlines() if r.strip()]
    inv.vendor = rows[0]
    if m := re.search(r"Invoice No:\s*(\S+)", text):
        inv.number = m.group(1)
    if m := re.search(r"Invoice Date:\s*(\d{2}/\d{2}/\d{4})", text):
        inv.date = datetime.strptime(m.group(1), "%d/%m/%Y")
    for label, attr in [("Subtotal", "subtotal"), (r"VAT[^:]*", "tax"), ("Total", "total")]:
        if m := re.search(rf"^{label}:\s*({NUM})\s*([A-Z]{{3}})?", text, re.M):
            setattr(inv, attr, money(m.group(1)))
            inv.currency = m.group(2) or inv.currency

    in_table = False
    for r in rows:
        if r.startswith("Description"):
            in_table = True
            continue
        if r.startswith("Subtotal"):
            break
        if in_table and (m := LINE_RE.match(r)):
            inv.lines.append((m["desc"], int(m["qty"]), money(m["price"]), money(m["amount"])))
        elif in_table:
            inv.problems.append(f"Could not read line: {r!r}")

    for desc, qty, price, amount in inv.lines:
        if abs(qty * price - amount) > 0.01:
            inv.problems.append(f"{desc}: {qty} x {price} != {amount}")
    if inv.subtotal is not None and abs(sum(l[3] for l in inv.lines) - inv.subtotal) > 0.01:
        inv.problems.append("Line amounts do not add up to the subtotal")
    if None not in (inv.subtotal, inv.tax, inv.total) and abs(inv.subtotal + inv.tax - inv.total) > 0.01:
        inv.problems.append(f"Subtotal + tax = {inv.subtotal + inv.tax:,.2f} but invoice says {inv.total:,.2f}")
    return inv


# ---------------------------------------------------------------- Excel output

FONT = "Arial"
HEADER_FILL = PatternFill("solid", start_color="1F3864")
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF")
BODY = Font(name=FONT)
MONEY = "#,##0.00"


def header(ws, names: list[str]) -> None:
    ws.append(names)
    for c in ws[1]:
        c.fill, c.font = HEADER_FILL, HEADER_FONT
        c.alignment = Alignment(horizontal="center")


def write_workbook(invoices: list[Invoice], out: Path) -> None:
    wb = Workbook()
    li = wb.active
    li.title = "Line Items"
    header(li, ["Invoice No", "Invoice Date", "Vendor", "Description", "Qty", "Unit Price", "Amount"])
    r = 2
    for inv in invoices:
        for desc, qty, price, _ in inv.lines:
            li.append([inv.number, inv.date, inv.vendor, desc, qty, price, f"=E{r}*F{r}"])
            li.cell(row=r, column=2).number_format = "yyyy-mm-dd"
            for c in (6, 7):
                li.cell(row=r, column=c).number_format = MONEY
            for c in range(1, 8):
                li.cell(row=r, column=c).font = BODY
            r += 1
    last = r - 1
    for col, w in zip("ABCDEFG", [12, 12, 26, 30, 6, 11, 11]):
        li.column_dimensions[col].width = w
    li.freeze_panes = "A2"
    li.auto_filter.ref = f"A1:G{last}"

    sm = wb.create_sheet("Invoices")
    header(sm, ["Invoice No", "Invoice Date", "Vendor", "Lines", "Sum of Lines",
                "Subtotal (PDF)", "Tax (PDF)", "Total (PDF)", "Check", "Notes"])
    for i, inv in enumerate(invoices, start=2):
        sm.append([
            inv.number, inv.date, inv.vendor,
            f"=COUNTIF('Line Items'!$A$2:$A${last},A{i})",
            f"=SUMIF('Line Items'!$A$2:$A${last},A{i},'Line Items'!$G$2:$G${last})",
            inv.subtotal, inv.tax, inv.total,
            f'=IF(AND(ABS(E{i}-F{i})<0.01,ABS(F{i}+G{i}-H{i})<0.01),"OK","Mismatch")',
            "; ".join(inv.problems),
        ])
        sm.cell(row=i, column=2).number_format = "yyyy-mm-dd"
        for c in (5, 6, 7, 8):
            sm.cell(row=i, column=c).number_format = MONEY
        for c in range(1, 11):
            sm.cell(row=i, column=c).font = BODY
    n = len(invoices) + 1
    t = n + 1
    sm.cell(row=t, column=1, value="Total").font = Font(name=FONT, bold=True)
    for c, col in [(5, "E"), (6, "F"), (7, "G"), (8, "H")]:
        cell = sm.cell(row=t, column=c, value=f"=SUM({col}2:{col}{n})")
        cell.number_format, cell.font = MONEY, Font(name=FONT, bold=True)
    sm.conditional_formatting.add(
        f"I2:I{n}", CellIsRule(operator="equal", formula=['"Mismatch"'],
                               fill=PatternFill("solid", start_color="F8CBAD")))
    sm.cell(row=t + 2, column=1, value=f"Amounts in {invoices[0].currency or 'invoice currency'}. "
            "Check = line amounts match the subtotal AND subtotal + tax match the total.").font = \
        Font(name=FONT, italic=True, color="666666")
    for col, w in zip("ABCDEFGHIJ", [12, 12, 26, 7, 13, 14, 11, 12, 10, 52]):
        sm.column_dimensions[col].width = w
    sm.freeze_panes = "A2"

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


def main() -> None:
    here = Path(__file__).resolve().parent
    src = Path(sys.argv[1]) if len(sys.argv) > 1 else here / "data" / "invoices"
    dst = Path(sys.argv[2]) if len(sys.argv) > 2 else here / "output" / "invoices.xlsx"
    invoices = sorted((read_invoice(p) for p in sorted(src.glob("*.pdf"))), key=lambda i: i.number)
    write_workbook(invoices, dst)
    bad = [i.number for i in invoices if i.problems]
    print(f"{len(invoices)} invoices, {sum(len(i.lines) for i in invoices)} lines. "
          f"Flagged: {', '.join(bad) or 'none'}. Saved {dst}")


if __name__ == "__main__":
    main()
