"""Supplier list reader for the 2027 Pricing tab.

Reads any Sage export (or hand-made sheet) that has an item code column and a supplier column,
e.g. Supplier Purchases by Item, GRV listing, Purchase Order listing or an item/supplier list.
Several suppliers per item are kept; each supplier's purchases are totalled.
"""
import io
import re

import pandas as pd

ITEM_HEADERS = ("item code", "stock code", "item no", "item number", "product code", "code", "item", "inventory item")
SUPPLIER_HEADERS = ("supplier name", "supplier", "creditor name", "creditor", "vendor name", "vendor",
                    "account name", "supplier description", "name")
SUPPLIER_CODE_HEADERS = ("supplier code", "supplier account", "supplier acc", "creditor code", "creditor account",
                         "vendor code", "account code", "account", "acc", "supplier id")
DATE_HEADERS = ("last purchase date", "last grv date", "grv date", "invoice date", "date")
COST_HEADERS = ("last grv cost", "last purchase cost", "unit cost", "cost price", "unit price", "price", "cost")
QTY_HEADERS = ("quantity", "qty")
AMOUNT_HEADERS = ("total cost", "line total", "total", "amount", "value")


def _norm(v):
    return re.sub(r"\s+", " ", str(v).strip().lower()) if v is not None and str(v) != "nan" else ""


def _find(header, names, taken):
    for n in names:                       # exact header names first, in priority order
        for i, h in enumerate(header):
            if i not in taken and h == n:
                return i
    for n in names:                       # then headers that start with the name
        for i, h in enumerate(header):
            if i not in taken and h.startswith(n):
                return i
    return None


def normalise_code(s: pd.Series) -> pd.Series:
    return s.astype(str).str.strip().str.upper().str.replace(r"\.0$", "", regex=True)


def _read_raw(data: bytes, name: str) -> pd.DataFrame:
    if name.lower().endswith(".csv"):
        return pd.read_csv(io.BytesIO(data), header=None, dtype=object, encoding_errors="replace")
    return pd.read_excel(io.BytesIO(data), header=None, dtype=object)


def parse_supplier_file(data: bytes, name: str) -> pd.DataFrame:
    """Return one row per item and supplier: Item Code, Supplier, Supplier Code, Last Purchase,
    Last Cost, Qty Bought, Value Bought. Raises ValueError with a readable message if columns are missing."""
    raw = _read_raw(data, name)
    hdr_row, cols = None, None
    for r in range(min(40, len(raw))):
        header = [_norm(v) for v in raw.iloc[r]]
        taken = set()
        item = _find(header, ITEM_HEADERS, taken)
        if item is None:
            continue
        taken.add(item)
        sup = _find(header, SUPPLIER_HEADERS, taken)
        if sup is None:
            continue
        taken.add(sup)
        cols = {"Item Code": item, "Supplier": sup}
        for key, names in (("Supplier Code", SUPPLIER_CODE_HEADERS), ("Last Purchase", DATE_HEADERS),
                           ("Last Cost", COST_HEADERS), ("Qty Bought", QTY_HEADERS),
                           ("Value Bought", AMOUNT_HEADERS)):
            i = _find(header, names, taken)
            if i is not None:
                cols[key] = i
                taken.add(i)
        hdr_row = r
        break
    if hdr_row is None:
        raise ValueError("Couldn't find an item code column and a supplier column in the first 40 rows. "
                         "The file needs headers such as 'Item Code' and 'Supplier' (or 'Supplier Name').")

    body = raw.iloc[hdr_row + 1:]
    df = pd.DataFrame({k: body.iloc[:, i].values for k, i in cols.items()})
    df["Item Code"] = normalise_code(df["Item Code"])
    df["Supplier"] = df["Supplier"].astype(str).str.strip()
    df = df[~df["Item Code"].isin(["", "NAN", "NONE"]) & ~df["Supplier"].isin(["", "nan", "None"])]
    df = df[~df["Item Code"].str.contains("TOTAL", na=False)]
    for c in ("Last Cost", "Qty Bought", "Value Bought"):
        if c in df.columns:
            df[c] = pd.to_numeric(df[c].astype(str).str.replace(r"[R\s ,]", "", regex=True), errors="coerce")
    if "Last Purchase" in df.columns:
        df["Last Purchase"] = pd.to_datetime(df["Last Purchase"], errors="coerce", dayfirst=True)
    if "Supplier Code" in df.columns:
        df["Supplier Code"] = df["Supplier Code"].astype(str).str.strip().replace({"nan": "", "None": ""})

    # one row per item + supplier
    agg = {}
    if "Supplier Code" in df.columns:
        agg["Supplier Code"] = ("Supplier Code", "first")
    if "Last Purchase" in df.columns:
        agg["Last Purchase"] = ("Last Purchase", "max")
    if "Qty Bought" in df.columns:
        agg["Qty Bought"] = ("Qty Bought", "sum")
    if "Value Bought" in df.columns:
        agg["Value Bought"] = ("Value Bought", "sum")
    if "Last Cost" in df.columns:
        if "Last Purchase" in df.columns:
            df = df.sort_values("Last Purchase", na_position="first")
        agg["Last Cost"] = ("Last Cost", "last")
    if agg:
        out = df.groupby(["Item Code", "Supplier"], as_index=False).agg(**agg)
    else:
        out = df[["Item Code", "Supplier"]].drop_duplicates()
    return out.reset_index(drop=True)


def safe_sheet_name(name: str, used: set) -> str:
    base = re.sub(r"[\[\]\*\?/\\:]", " ", str(name)).strip()[:31] or "Supplier"
    s, n = base, 2
    while s.lower() in used:
        suffix = f" ({n})"
        s, n = base[:31 - len(suffix)] + suffix, n + 1
    used.add(s.lower())
    return s
