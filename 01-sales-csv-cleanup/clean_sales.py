"""Clean a messy sales export and deliver a formatted Excel workbook.

Usage:
    python clean_sales.py data/raw_sales.csv output/sales_clean.xlsx

What it fixes:
  * exact duplicate rows (e.g. a double export)
  * three different date formats -> real Excel dates
  * amounts stored as text ("$1,234.50", "USD 99.00") -> numbers
  * customer and product names that differ only in case, spacing,
    accents, punctuation or "&" vs "and"
  * country spellings ("U.S.", "us", "United States") -> one name

What it never does: invent missing values. Rows with a missing quantity are
kept and marked "Needs review" so the client decides.
"""
from __future__ import annotations

import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Slash dates are read as DD/MM/YYYY. This is an assumption to confirm with
# the client: 05/03/2026 could also mean 3 May in a US export.
DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%b %d, %Y"]

COUNTRY_MAP = {
    "usa": "USA", "us": "USA", "u.s.": "USA", "united states": "USA",
    "uk": "UK", "u.k.": "UK", "united kingdom": "UK",
    "germany": "Germany", "de": "Germany",
    "canada": "Canada", "ca": "Canada",
}


@dataclass
class CleaningLog:
    raw_rows: int = 0
    duplicates_removed: int = 0
    dates_converted: int = 0
    amounts_converted: int = 0
    names_standardized: int = 0
    countries_standardized: int = 0
    unknown_countries: list[str] = field(default_factory=list)
    flagged: list[tuple[str, str]] = field(default_factory=list)


def name_key(value: str) -> str:
    """Key that ignores case, accents, punctuation, extra spaces and '&'."""
    s = unicodedata.normalize("NFKD", str(value)).encode("ascii", "ignore").decode()
    s = s.lower().replace("&", " and ")
    s = re.sub(r"[^a-z0-9 ]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def canonical_names(series: pd.Series) -> pd.Series:
    """Map every variant to the most common tidy spelling of its group."""
    tidy = (series.astype(str).str.strip()
            .str.replace(r"\s+", " ", regex=True)
            .str.rstrip(".,;:"))
    keys = tidy.map(name_key)
    best = {}
    for key, group in tidy.groupby(keys):
        counts = group.value_counts()
        # Prefer a mixed-case spelling over ALL CAPS / all lower.
        mixed = [v for v in counts.index if not (v.isupper() or v.islower())]
        best[key] = mixed[0] if mixed else counts.index[0]
    return keys.map(best)


def parse_date(text: str) -> datetime | None:
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text.strip(), fmt)
        except ValueError:
            continue
    return None


def parse_amount(text: str) -> float | None:
    s = str(text).strip().upper().replace("USD", "").replace("$", "").replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def clean(raw_csv: Path) -> tuple[pd.DataFrame, CleaningLog]:
    log = CleaningLog()
    df = pd.read_csv(raw_csv, dtype=str, keep_default_na=False)
    log.raw_rows = len(df)

    before = len(df)
    df = df.drop_duplicates().reset_index(drop=True)
    log.duplicates_removed = before - len(df)

    dup_ids = df["Order ID"][df["Order ID"].duplicated()].unique()
    for oid in dup_ids:
        log.flagged.append((oid, "Same Order ID with different content - kept both"))

    dates = df["Order Date"].map(parse_date)
    log.dates_converted = int((df["Order Date"].str.strip() != dates.map(
        lambda d: d.strftime("%Y-%m-%d") if d else "")).sum())
    for oid, raw, d in zip(df["Order ID"], df["Order Date"], dates):
        if d is None:
            log.flagged.append((oid, f"Unreadable date: {raw!r}"))
    df["Order Date"] = dates

    for col in ["Unit Price", "Total"]:
        parsed = df[col].map(parse_amount)
        log.amounts_converted += int((df[col].str.strip() != parsed.map(
            lambda x: f"{x:.2f}" if x is not None else "")).sum())
        df[col] = parsed

    for col in ["Customer", "Product"]:
        new = canonical_names(df[col])
        log.names_standardized += int((df[col] != new).sum())
        df[col] = new

    mapped = df["Country"].str.strip().str.lower().map(COUNTRY_MAP)
    unknown = df.loc[mapped.isna(), "Country"].unique().tolist()
    log.unknown_countries = unknown
    new_country = mapped.fillna(df["Country"].str.strip())
    log.countries_standardized = int((df["Country"] != new_country).sum())
    df["Country"] = new_country

    df["Qty"] = pd.to_numeric(df["Qty"], errors="coerce")
    df["Status"] = "OK"
    missing_qty = df["Qty"].isna()
    df.loc[missing_qty, "Status"] = "Needs review: missing qty"
    for oid in df.loc[missing_qty, "Order ID"]:
        log.flagged.append((oid, "Missing quantity - Total kept from source, Qty left blank"))

    has_qty = ~missing_qty
    mismatch = has_qty & ((df["Qty"] * df["Unit Price"] - df["Total"]).abs() > 0.01)
    df.loc[mismatch, "Status"] = "Needs review: total mismatch"
    for oid in df.loc[mismatch, "Order ID"]:
        log.flagged.append((oid, "Qty x Unit Price does not match source Total"))

    df = df.sort_values(["Order Date", "Order ID"]).reset_index(drop=True)
    return df, log


# ---------------------------------------------------------------- Excel output

FONT = "Arial"
HEADER_FILL = PatternFill("solid", start_color="1F3864")
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF")
BODY_FONT = Font(name=FONT)
BOLD = Font(name=FONT, bold=True)
REVIEW_FILL = PatternFill("solid", start_color="FFF2CC")
THIN = Side(style="thin", color="D9D9D9")
MONEY = '$#,##0.00'


def style_header(ws, row: int, ncols: int) -> None:
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def write_workbook(df: pd.DataFrame, log: CleaningLog, out: Path) -> None:
    wb = Workbook()

    # Sheet 1: clean data
    ws = wb.active
    ws.title = "Clean Data"
    headers = ["Order ID", "Order Date", "Month", "Customer", "Country", "Product",
               "Qty", "Unit Price", "Source Total", "Line Total", "Status"]
    ws.append(headers)
    style_header(ws, 1, len(headers))
    for i, r in enumerate(df.itertuples(index=False), start=2):
        ws.append([
            r[0], r[1], f'=TEXT(B{i},"YYYY-MM")', r[2], r[3], r[4],
            None if pd.isna(r[5]) else int(r[5]), r[6], r[7],
            f'=IF(G{i}="",I{i},G{i}*H{i})', r[8],
        ])
        for c in range(1, len(headers) + 1):
            ws.cell(row=i, column=c).font = BODY_FONT
            ws.cell(row=i, column=c).border = Border(bottom=THIN)
        ws.cell(row=i, column=2).number_format = "yyyy-mm-dd"
        for c in (8, 9, 10):
            ws.cell(row=i, column=c).number_format = MONEY
        if r[8] != "OK":
            for c in range(1, len(headers) + 1):
                ws.cell(row=i, column=c).fill = REVIEW_FILL
    last = len(df) + 1
    for col, width in zip("ABCDEFGHIJK", [13, 15, 11, 24, 12, 22, 8, 14, 16, 14, 29]):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:K{last}"

    # Sheet 2: summary built from formulas, so it updates if data changes
    sm = wb.create_sheet("Summary")
    sm["A1"] = "Sales summary"
    sm["A1"].font = Font(name=FONT, bold=True, size=14)
    sm["A2"] = "All figures are formulas over the 'Clean Data' sheet."
    sm["A2"].font = Font(name=FONT, italic=True, color="666666")

    def block(start_row: int, title: str, key_col: str, keys: list[str]) -> int:
        sm.cell(row=start_row, column=1, value=title)
        sm.cell(row=start_row, column=2, value="Revenue")
        sm.cell(row=start_row, column=3, value="Orders")
        style_header(sm, start_row, 3)
        r = start_row + 1
        for k in keys:
            sm.cell(row=r, column=1, value=k).font = BODY_FONT
            sm.cell(row=r, column=2,
                    value=f"=SUMIFS('Clean Data'!$J$2:$J${last},'Clean Data'!${key_col}$2:${key_col}${last},A{r})")
            sm.cell(row=r, column=3,
                    value=f"=COUNTIFS('Clean Data'!${key_col}$2:${key_col}${last},A{r})")
            sm.cell(row=r, column=2).number_format = MONEY
            for c in (2, 3):
                sm.cell(row=r, column=c).font = BODY_FONT
            r += 1
        sm.cell(row=r, column=1, value="Total").font = BOLD
        sm.cell(row=r, column=2, value=f"=SUM(B{start_row + 1}:B{r - 1})").font = BOLD
        sm.cell(row=r, column=3, value=f"=SUM(C{start_row + 1}:C{r - 1})").font = BOLD
        sm.cell(row=r, column=2).number_format = MONEY
        return r + 2

    months = sorted(df["Order Date"].map(lambda d: d.strftime("%Y-%m")).unique())
    nxt = block(4, "Month", "C", months)
    nxt = block(nxt, "Country", "E", sorted(df["Country"].unique()))
    nxt = block(nxt, "Customer", "D", sorted(df["Customer"].unique()))
    nxt = block(nxt, "Product", "F", sorted(df["Product"].unique()))
    sm.cell(row=nxt, column=1, value="Check: grand total = sum of Line Total").font = BOLD
    sm.cell(row=nxt, column=2, value=f"=SUM('Clean Data'!J2:J{last})").number_format = MONEY
    sm.column_dimensions["A"].width = 36
    sm.column_dimensions["B"].width = 14
    sm.column_dimensions["C"].width = 9

    # Sheet 3: what was changed, so the client can trust the result
    lg = wb.create_sheet("Cleaning Log")
    lg["A1"] = "Cleaning log"
    lg["A1"].font = Font(name=FONT, bold=True, size=14)
    rows = [
        ("Rows in source file", log.raw_rows),
        ("Exact duplicate rows removed", log.duplicates_removed),
        ("Rows in clean file", len(df)),
        ("Dates converted to one format", log.dates_converted),
        ("Amounts converted from text to numbers", log.amounts_converted),
        ("Customer / product names standardized", log.names_standardized),
        ("Country names standardized", log.countries_standardized),
        ("Rows flagged for review (yellow)", int((df["Status"] != "OK").sum())),
    ]
    lg.append([])
    lg.append(["Step", "Count"])
    style_header(lg, 3, 2)
    for step, n in rows:
        lg.append([step, n])
    r = lg.max_row + 2
    lg.cell(row=r, column=1, value="Assumptions to confirm").font = BOLD
    lg.cell(row=r + 1, column=1, value="Dates written as 05/03/2026 were read as DD/MM/YYYY (5 March).")
    lg.cell(row=r + 2, column=1, value="Missing quantities were not filled in; the source Total is kept.")
    if log.unknown_countries:
        lg.cell(row=r + 3, column=1, value=f"Unrecognised countries left as-is: {', '.join(log.unknown_countries)}")
    r = lg.max_row + 2
    lg.cell(row=r, column=1, value="Order ID")
    lg.cell(row=r, column=2, value="Reason flagged")
    style_header(lg, r, 2)
    for oid, reason in log.flagged:
        lg.append([oid, reason])
    for row in lg.iter_rows(min_row=2):
        for cell in row:
            if cell.font != HEADER_FONT and not cell.font.bold:
                cell.font = BODY_FONT
    lg.column_dimensions["A"].width = 48
    lg.column_dimensions["B"].width = 58

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


def main() -> None:
    here = Path(__file__).resolve().parent
    src = Path(sys.argv[1]) if len(sys.argv) > 1 else here / "data" / "raw_sales.csv"
    dst = Path(sys.argv[2]) if len(sys.argv) > 2 else here / "output" / "sales_clean.xlsx"
    df, log = clean(src)
    write_workbook(df, log, dst)
    print(f"{log.raw_rows} rows in -> {len(df)} rows out "
          f"({log.duplicates_removed} duplicates removed, {len(log.flagged)} flagged). Saved {dst}")


if __name__ == "__main__":
    main()
