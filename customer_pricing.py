"""Customer price review workbook for the 2027 Pricing tab.

One sheet per customer: first the items sold to them below the GP target (with the price needed and
the 1–4 year plans), then a section underneath with the items where we already achieve the target.
"""
import io

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

NAVY = "1F3864"
RED_FILL = PatternFill("solid", fgColor="FCE4E4")
GREEN_FILL = PatternFill("solid", fgColor="E2EFDA")
HEAD_FILL = PatternFill("solid", fgColor=NAVY)

BELOW_COLS = ["Item Code", "Item Description", "Group", "Category", "Qty Sold", "Sales", "Avg Price",
              "Avg Unit Cost", "GP %", "Target GP %", "Price for Target", "Increase Needed %",
              "Per Year · 2-Yr Plan", "Per Year · 3-Yr Plan", "Per Year · 4-Yr Plan", "Extra GP at Target",
              "2027 New Price", "Notes"]
OK_COLS = ["Item Code", "Item Description", "Group", "Category", "Qty Sold", "Sales", "Avg Price",
           "Avg Unit Cost", "GP %", "Target GP %", "Points Above Target"]
MONEY = {"Sales", "Avg Price", "Avg Unit Cost", "Price for Target", "Extra GP at Target", "2027 New Price",
         "Sales of Items Below Target", "Sales of Items On Target", "Total Sales"}
PCT = {"GP %", "Target GP %", "Increase Needed %", "Per Year · 2-Yr Plan", "Per Year · 3-Yr Plan",
       "Per Year · 4-Yr Plan", "Points Above Target", "GP % Overall"}
WIDTH = {"Item Description": 42, "Customer": 38, "Notes": 30, "Category": 22}


def safe_sheet_name(name: str, used: set) -> str:
    import re
    base = re.sub(r"[\[\]\*\?/\\:]", " ", str(name)).strip()[:31] or "Customer"
    s, n = base, 2
    while s.lower() in used:
        suffix = f" ({n})"
        s, n = base[:31 - len(suffix)] + suffix, n + 1
    used.add(s.lower())
    return s


def _cell_value(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if hasattr(v, "item"):
        return v.item()
    return v


def _write_table(ws, row, df, cols, fill):
    for j, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=j, value=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for _, rec in df.iterrows():
        row += 1
        for j, c in enumerate(cols, 1):
            v = _cell_value(rec.get(c))
            cell = ws.cell(row=row, column=j, value=v)
            if c in MONEY:
                cell.number_format = '"R" #,##0.00'
            elif c in PCT:
                cell.number_format = '0.0"%"'
            elif c == "Qty Sold":
                cell.number_format = "#,##0.##"
            if c in ("GP %", "Increase Needed %") and fill is not None:
                cell.fill = fill
    return row


def _prep(df):
    out = df.rename(columns={"Quantity": "Qty Sold"}).copy()
    out["Points Above Target"] = out["GP %"] - out["Target GP %"]
    out["2027 New Price"] = None
    out["Notes"] = None
    return out


def build_workbook(per_customer, scope: str) -> bytes:
    """per_customer: list of (customer name, items DataFrame from the 2027 tab, incl. Below Target)."""
    wb = Workbook()
    summ = wb.active
    summ.title = "Summary"
    used = {"summary"}
    summary_rows = []

    for name, it in per_customer:
        it = _prep(it)
        below = it[it["Below Target"]].sort_values("Extra GP at Target", ascending=False)
        ok = it[~it["Below Target"]].sort_values("Sales", ascending=False)
        sales = it["Sales"].sum()
        summary_rows.append({
            "Customer": name,
            "Items Sold": len(it),
            "Items Below Target": len(below),
            "Items On Target": len(ok),
            "Total Sales": sales,
            "GP % Overall": it["GP"].sum() / sales * 100 if sales else None,
            "Sales of Items Below Target": below["Sales"].sum(),
            "Sales of Items On Target": ok["Sales"].sum(),
            "Extra GP at Target": below["Extra GP at Target"].sum(),
        })

        ws = wb.create_sheet(safe_sheet_name(name, used))
        ws.cell(row=1, column=1, value=f"2027 Price Review — {name}").font = Font(bold=True, size=14, color=NAVY)
        ws.cell(row=2, column=1, value=f"{scope}. Prices are averages of what this customer paid in the period.")
        r = 4
        ws.cell(row=r, column=1,
                value=f"Items below the GP target — price increase needed ({len(below)})").font = Font(
            bold=True, size=12, color="C00000")
        r += 1
        if below.empty:
            ws.cell(row=r, column=1, value="None — every item sold to this customer meets the GP target.")
        else:
            r = _write_table(ws, r, below, BELOW_COLS, RED_FILL)
            r += 1
            ws.cell(row=r, column=1, value="Total").font = Font(bold=True)
            for c in ("Sales", "Extra GP at Target"):
                j = BELOW_COLS.index(c) + 1
                cell = ws.cell(row=r, column=j, value=float(below[c].sum()))
                cell.font = Font(bold=True)
                cell.number_format = '"R" #,##0.00'

        r += 3
        ws.cell(row=r, column=1,
                value=f"Already achieving the GP target for these products for this customer ({len(ok)})").font = Font(
            bold=True, size=12, color="548235")
        r += 1
        if ok.empty:
            ws.cell(row=r, column=1, value="None.")
        else:
            r = _write_table(ws, r, ok, OK_COLS, GREEN_FILL)
            r += 1
            ws.cell(row=r, column=1, value="Total").font = Font(bold=True)
            j = OK_COLS.index("Sales") + 1
            cell = ws.cell(row=r, column=j, value=float(ok["Sales"].sum()))
            cell.font = Font(bold=True)
            cell.number_format = '"R" #,##0.00'

        for j, c in enumerate(BELOW_COLS, 1):
            ws.column_dimensions[get_column_letter(j)].width = WIDTH.get(c, 14)
        ws.freeze_panes = "C1"

    s = pd.DataFrame(summary_rows)
    _write_table(summ, 1, s, list(s.columns), None)
    for j, c in enumerate(s.columns, 1):
        summ.column_dimensions[get_column_letter(j)].width = WIDTH.get(c, 16)
    summ.freeze_panes = "B2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
