"""Render the before/after images used in the README and portfolio."""
import subprocess
import sys
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
IMG = ROOT / "images"
sys.path.insert(0, str(ROOT / "01-sales-csv-cleanup"))
sys.path.insert(0, str(ROOT / "02-invoice-pdf-to-excel"))
from clean_sales import clean  # noqa: E402
from extract_invoices import read_invoice  # noqa: E402

RED, GREEN, YELLOW, ORANGE = "#FBE3E3", "#E2F0D9", "#FFF2CC", "#F8CBAD"
HEAD = "#1F3864"


def draw_table(rows, headers, fills, title, subtitle, out, col_widths):
    n = len(rows)
    fig_h = 0.30 * (n + 1) + 0.9
    fig, ax = plt.subplots(figsize=(sum(col_widths) * 0.11, fig_h), dpi=160)
    ax.axis("off")
    tbl = ax.table(cellText=rows, colLabels=headers, loc="upper left",
                   colWidths=[w / sum(col_widths) for w in col_widths], cellLoc="left")
    tbl.auto_set_font_size(False)
    tbl.set_fontsize(9)
    tbl.scale(1, 1.5)
    for (r, c), cell in tbl.get_celld().items():
        cell.set_edgecolor("#D9D9D9")
        if r == 0:
            cell.set_facecolor(HEAD)
            cell.set_text_props(color="white", weight="bold")
        elif fills.get((r - 1, c)):
            cell.set_facecolor(fills[(r - 1, c)])
    fig.text(0.01, 0.985, title, fontsize=13, weight="bold", va="top")
    fig.text(0.01, 0.985 - 0.32 / fig_h, subtitle, fontsize=9, color="#555555", va="top")
    ax.set_position([0.01, 0.0, 0.98, 1 - 0.85 / fig_h])
    fig.savefig(out, bbox_inches="tight", pad_inches=0.15, facecolor="white")
    plt.close(fig)


def sales_images():
    raw_path = ROOT / "01-sales-csv-cleanup" / "data" / "raw_sales.csv"
    raw = pd.read_csv(raw_path, dtype=str, keep_default_na=False)
    clean_df, _ = clean(raw_path)
    # Show the same 10 orders before and after, including a duplicate and a missing qty.
    dup_ids = raw["Order ID"][raw.duplicated()].tolist()[:1]
    missing_ids = raw.loc[raw["Qty"] == "", "Order ID"].tolist()[:1]
    others = [o for o in raw["Order ID"].drop_duplicates().tolist()
              if o not in dup_ids + missing_ids][:7]
    pick = others[:3] + dup_ids + others[3:5] + missing_ids + others[5:]
    before = pd.concat([raw[raw["Order ID"] == o] for o in pick])
    cols = list(raw.columns)
    b_rows, b_fill = [], {}
    seen = set()
    for i, (_, r) in enumerate(before.iterrows()):
        b_rows.append([r[c] if r[c] != "" else "(empty)" for c in cols])
        key = tuple(r)
        if key in seen:
            for c in range(len(cols)):
                b_fill[(i, c)] = RED
        seen.add(key)
        for c, col in enumerate(cols):
            v = r[col]
            messy = (v != v.strip() or "  " in v
                     or (col in ("Customer", "Product") and (v.isupper() or v.islower()))
                     or (col == "Order Date" and not v[:4].isdigit())
                     or (col in ("Unit Price", "Total") and any(s in v for s in "$,U"))
                     or (col == "Country" and v not in ("USA", "UK", "Germany", "Canada"))
                     or (col == "Qty" and v == ""))
            if messy:
                b_fill[(i, c)] = RED
    draw_table(b_rows, cols, b_fill, "Before: raw sales export (CSV)",
               "Mixed date formats, amounts stored as text, inconsistent names, duplicate rows from a double export, a missing quantity",
               IMG / "sales_before.png", [9, 11, 18, 12, 18, 6, 10, 10])

    after = pd.concat([clean_df[clean_df["Order ID"] == o] for o in dict.fromkeys(pick)])
    a_cols = ["Order ID", "Order Date", "Customer", "Country", "Product", "Qty", "Unit Price", "Line Total", "Status"]
    a_rows, a_fill = [], {}
    for i, (_, r) in enumerate(after.iterrows()):
        line_total = r["Total"] if pd.isna(r["Qty"]) else r["Qty"] * r["Unit Price"]
        a_rows.append([r["Order ID"], r["Order Date"].strftime("%Y-%m-%d"), r["Customer"], r["Country"],
                       r["Product"], "" if pd.isna(r["Qty"]) else str(int(r["Qty"])),
                       f"${r['Unit Price']:,.2f}", f"${line_total:,.2f}", r["Status"]])
        if r["Status"] != "OK":
            for c in range(len(a_cols)):
                a_fill[(i, c)] = YELLOW
    draw_table(a_rows, a_cols, a_fill, "After: clean Excel workbook",
               "One date format, real numbers, one spelling per name, duplicate removed, missing value flagged (not invented)",
               IMG / "sales_after.png", [9, 10, 16, 8, 17, 4, 9, 9, 22])


def invoice_images():
    pdf = ROOT / "02-invoice-pdf-to-excel" / "data" / "invoices" / "INV-2041.pdf"
    subprocess.run(["pdftoppm", "-png", "-r", "110", "-f", "1", "-l", "1", "-singlefile",
                    str(pdf), str(IMG / "invoice_page")], check=True)
    from PIL import Image
    im = Image.open(IMG / "invoice_page.png")
    w, h = im.size
    im.crop((0, 0, w, int(h * 0.42))).save(IMG / "invoices_before.png")
    (IMG / "invoice_page.png").unlink()

    invs = sorted((read_invoice(p) for p in (pdf.parent).glob("*.pdf")), key=lambda i: i.number)
    rows, fill = [], {}
    for i, inv in enumerate(invs):
        line_sum = sum(l[3] for l in inv.lines)
        ok = not inv.problems
        rows.append([inv.number, inv.date.strftime("%Y-%m-%d"), inv.vendor, str(len(inv.lines)),
                     f"{line_sum:,.2f}", f"{inv.subtotal:,.2f}", f"{inv.tax:,.2f}", f"{inv.total:,.2f}",
                     "OK" if ok else "Mismatch"])
        if not ok:
            for c in range(9):
                fill[(i, c)] = ORANGE
    draw_table(rows, ["Invoice No", "Date", "Vendor", "Lines", "Sum of Lines (£)", "Subtotal (£)", "Tax (£)", "Total (£)", "Check"],
               fill, "After: every invoice in one workbook, every total checked",
               "6 PDFs in two layouts -> 27 line items. INV-2044: subtotal + tax = £997.80, invoice says £1,007.80",
               IMG / "invoices_after.png", [10, 10, 20, 5, 13, 11, 8, 10, 8])


if __name__ == "__main__":
    IMG.mkdir(exist_ok=True)
    sales_images()
    invoice_images()
    print("images written to", IMG)
