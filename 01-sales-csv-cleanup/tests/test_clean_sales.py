"""Checks run before every delivery: nothing lost, nothing invented."""
import sys
from pathlib import Path

import pandas as pd

HERE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(HERE))
from clean_sales import clean, parse_amount  # noqa: E402

RAW = HERE / "data" / "raw_sales.csv"


def test_only_exact_duplicates_are_removed():
    raw = pd.read_csv(RAW, dtype=str, keep_default_na=False)
    df, log = clean(RAW)
    assert len(df) == len(raw.drop_duplicates())
    assert log.duplicates_removed == len(raw) - len(df)


def test_revenue_is_preserved():
    raw = pd.read_csv(RAW, dtype=str, keep_default_na=False).drop_duplicates()
    df, _ = clean(RAW)
    raw_total = sum(parse_amount(x) for x in raw["Total"])
    assert abs(df["Total"].sum() - raw_total) < 0.01


def test_every_date_parsed():
    df, _ = clean(RAW)
    assert df["Order Date"].notna().all()


def test_names_collapse_to_one_spelling_each():
    df, _ = clean(RAW)
    assert df["Customer"].nunique() == 6
    assert df["Product"].nunique() == 5
    assert set(df["Country"]) == {"USA", "UK", "Germany", "Canada"}


def test_missing_values_are_flagged_not_invented():
    df, _ = clean(RAW)
    missing = df["Qty"].isna()
    assert missing.sum() > 0
    assert (df.loc[missing, "Status"] != "OK").all()
