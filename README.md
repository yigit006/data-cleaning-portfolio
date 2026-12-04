# Data Cleaning & Excel Automation: Sample Work

Two short examples of what I deliver: messy exports turned into clean, checked Excel workbooks.
All data in this repository is synthetic: invented companies, products and figures.

## 1. Messy sales export → clean Excel workbook

![Before: raw sales CSV](images/sales_before.png)

![After: clean Excel workbook](images/sales_after.png)

**Input:** a 254-row CSV export with three date formats, amounts stored as text (`$1,234.50`, `USD 99.00`),
the same customer spelled four different ways, country names like `U.S.` / `us` / `United States`,
duplicate rows from a double export and some missing quantities.

**Output:** [`sales_clean.xlsx`](01-sales-csv-cleanup/output/sales_clean.xlsx) with three sheets:

| Sheet | What it contains |
| --- | --- |
| Clean Data | 240 rows, real Excel dates and numbers, one spelling per name, filters and frozen header. Rows that need a human decision are highlighted. |
| Summary | Revenue and order counts by month, country, customer and product. Built from formulas, so it updates if the data changes. |
| Cleaning Log | What was changed and how many times, the assumptions made, and every flagged row with the reason. |

Missing values are **flagged, never invented**. Ambiguous choices (for example whether `05/03/2026` is
5 March or 3 May) are written down for the client to confirm.

## 2. Invoice PDFs → one Excel table, every total checked

![Before: an invoice PDF](images/invoices_before.png)

![After: all invoices in one workbook](images/invoices_after.png)

**Input:** six invoice PDFs from two vendors with two different layouts.

**Output:** [`invoices.xlsx`](02-invoice-pdf-to-excel/output/invoices.xlsx) with every line item in one sheet and
one row per invoice in another. Each invoice is reconciled: line amounts must add up to the subtotal,
and subtotal + tax must equal the total. Invoice INV-2044 contains a deliberate vendor error
(subtotal + tax = 997.80, invoice says 1,007.80), and it is caught and marked **Mismatch**.

## How every job is checked before delivery

- Row counts and totals are compared between input and output, so nothing is silently lost.
- Automated tests run on each delivery script (`pytest`).
- Excel formulas are recalculated and checked for errors before the file is sent.
- You get a short note listing what was changed and any assumptions to confirm.

## Run it yourself

```bash
pip install -r requirements.txt
python 01-sales-csv-cleanup/clean_sales.py
python 02-invoice-pdf-to-excel/extract_invoices.py
pytest
```

The sample data can be regenerated with the scripts in `tools/`.

## Stack

Python · pandas · openpyxl · pdfplumber · pytest
