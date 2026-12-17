"""Clean supermarket_sales_raw.csv (pandas version of the Excel cleaning steps).

Each step mirrors a Microsoft Excel technique, listed in docs/Analysis_Guide.md.
Writes data/supermarket_sales_cleaned.csv and returns a log of what was changed.
"""
import json
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / "build"
COLUMNS = ["Order ID", "Order Date", "Customer ID", "Customer Name", "Gender", "Product ID",
           "Product Name", "Category", "Sub-Category", "Quantity", "Unit Price", "Sales", "Cost",
           "Profit", "Region", "State", "Payment Mode"]
PAYMENT = {"upi": "UPI", "cash": "Cash", "debit card": "Debit Card", "credit card": "Credit Card",
           "cc": "Credit Card", "net banking": "Net Banking", "netbanking": "Net Banking"}
GENDER = {"m": "Male", "male": "Male", "f": "Female", "female": "Female"}


def mode_by(df: pd.DataFrame, key: str, col: str) -> pd.Series:
    """Most common non-blank value of `col` for each `key` (used to fill blanks)."""
    return df.dropna(subset=[col]).groupby(key)[col].agg(lambda s: s.mode().iat[0])


def clean(raw: pd.DataFrame) -> tuple:
    log = {"raw_rows": len(raw)}
    df = raw[COLUMNS].copy()

    # 1. exact duplicates (Excel: Data > Remove Duplicates, all columns)
    before = len(df)
    df = df.drop_duplicates().reset_index(drop=True)
    log["duplicates_removed"] = before - len(df)

    # count spelling / case / spacing problems before anything is changed
    orig = df.copy()
    low = lambda col: orig[col].str.strip().str.lower()
    mode_cat = mode_by(orig.assign(**{c: orig[c].str.strip() for c in ("Category", "Sub-Category")}),
                       "Product ID", "Category")
    canon = {"Region": orig["Region"].str.strip().str.title(),
             "Payment Mode": low("Payment Mode").map(PAYMENT),
             "Gender": low("Gender").map(GENDER),
             "Category": orig["Product ID"].map(mode_cat)}
    for col, key in [("Region", "region"), ("Payment Mode", "payment"), ("Gender", "gender"),
                     ("Category", "category")]:
        log[f"{key}_variants_fixed"] = int((orig[col].notna() & (orig[col] != canon[col])).sum())
    for col in df.select_dtypes(include="object"):
        df[col] = df[col].str.strip().replace("", np.nan)

    # 2. data types (Excel: VALUE, DATEVALUE, Text to Columns)
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce")
    iso = pd.to_datetime(df["Order Date"], format="%Y-%m-%d", errors="coerce")
    dmy = pd.to_datetime(df["Order Date"], format="%d-%b-%Y", errors="coerce")
    df["Order Date"] = iso.fillna(dmy)
    log["non_iso_dates_fixed"] = int(iso.isna().sum())
    log["unparsed_dates"] = int(df["Order Date"].isna().sum())
    for col in ["Unit Price", "Sales", "Cost", "Profit"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    # 3. impossible values (Excel: filter Quantity <= 0, delete rows)
    bad = df["Quantity"].isna() | (df["Quantity"] <= 0)
    log["invalid_quantity_removed"] = int(bad.sum())
    df = df[~bad].reset_index(drop=True)
    df["Quantity"] = df["Quantity"].astype(int)

    # 4. inconsistent text (Excel: TRIM, PROPER, Find & Replace, lookup tables)
    df["Region"] = df["Region"].str.title()
    df["Payment Mode"] = df["Payment Mode"].str.lower().map(PAYMENT)
    df["Gender"] = df["Gender"].str.lower().map(GENDER)
    # category and sub-category come from the product master (most common value per Product ID)
    cat, sub = mode_by(df, "Product ID", "Category"), mode_by(df, "Product ID", "Sub-Category")
    df["Category"], df["Sub-Category"] = df["Product ID"].map(cat), df["Product ID"].map(sub)

    # 5. missing values (Excel: filter blanks, INDEX/MATCH from a master list, IF/ISBLANK)
    log["blank_before"] = {c: int(df[c].isna().sum()) for c in COLUMNS if df[c].isna().any()}
    for col in ["Customer Name", "Gender", "State"]:
        df[col] = df[col].fillna(df["Customer ID"].map(mode_by(df, "Customer ID", col)))
        df[col] = df[col].fillna("Unknown")
    df["Payment Mode"] = df["Payment Mode"].fillna("Unknown")
    df["Unit Price"] = df["Unit Price"].fillna((df["Sales"] / df["Quantity"]).round(2))

    # 6. calculations (Excel: =Quantity*Unit Price, =Sales-Cost)
    expected_sales = (df["Quantity"] * df["Unit Price"]).round(2)
    wrong_sales = df["Sales"].notna() & ((df["Sales"] - expected_sales).abs() > 0.01)
    log["sales_recalculated_wrong"] = int(wrong_sales.sum())
    log["sales_recalculated_blank"] = int(df["Sales"].isna().sum())
    df["Sales"] = expected_sales
    ratio = (df["Cost"] / df["Sales"]).groupby(df["Product ID"]).transform("median")
    known_cost = df["Cost"].notna()
    log["profit_recalculated_wrong"] = int((known_cost & df["Profit"].notna() & (
        (df["Profit"] - (df["Sales"] - df["Cost"]).round(2)).abs() > 0.01)).sum())
    log["cost_estimated_blank"] = int(df["Cost"].isna().sum())
    df["Cost"] = df["Cost"].fillna((df["Sales"] * ratio).round(2))
    expected_profit = (df["Sales"] - df["Cost"]).round(2)
    log["profit_recalculated_blank"] = int(df["Profit"].isna().sum())
    df["Profit"] = expected_profit

    df = df.sort_values("Order ID").reset_index(drop=True)
    log["clean_rows"] = len(df)
    log["blank_after"] = int(df.isna().sum().sum())
    return df[COLUMNS], log


if __name__ == "__main__":
    raw = pd.read_csv(ROOT / "data" / "supermarket_sales_raw.csv", dtype=object)
    cleaned, log = clean(raw)
    cleaned.to_csv(ROOT / "data" / "supermarket_sales_cleaned.csv", index=False, date_format="%Y-%m-%d")
    BUILD.mkdir(exist_ok=True)
    (BUILD / "clean_log.json").write_text(json.dumps(log, indent=1))
    print(json.dumps(log, indent=1))
    if not (BUILD / "truth.pkl").exists():
        raise SystemExit
    truth = pd.read_pickle(BUILD / "truth.pkl")
    truth = truth[truth["Order ID"].isin(cleaned["Order ID"])].sort_values("Order ID").reset_index(drop=True)
    print("same order ids:", truth["Order ID"].equals(cleaned["Order ID"]))
    for c in ["Sales", "Profit", "Cost", "Quantity", "Region", "Category", "Payment Mode", "Gender", "State", "Customer Name"]:
        print(c, "matches truth:", round(float((truth[c] == cleaned[c]).mean()), 4))
