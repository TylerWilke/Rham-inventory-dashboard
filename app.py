import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import io
import re
from pathlib import Path

import ma_view
import suppliers
import customer_pricing

st.set_page_config(page_title="Inventory Sales Analysis", layout="wide", page_icon="📦")

# ── Rham Equipment brand colors ───────────────────────────────────────────────
NAVY       = "#1c3d6b"   # primary brand navy
NAVY_LIGHT = "#2a5298"   # lighter navy for secondary bars
SLATE      = "#4a6fa5"   # muted blue for supporting elements
STEEL      = "#6b93c4"   # light steel blue for low-GP highlights

st.markdown("""
<style>
    /* Top header bar */
    [data-testid="stAppViewContainer"] > .main > div:first-child {
        padding-top: 0;
    }
    .rham-header {
        background-color: #1c3d6b;
        padding: 12px 24px;
        margin: -1rem -1rem 1rem -1rem;
        display: flex;
        align-items: center;
        gap: 12px;
    }
    .rham-header h1 {
        color: white !important;
        font-size: 1.4rem !important;
        margin: 0 !important;
        padding: 0 !important;
        font-weight: 700;
        letter-spacing: 1px;
    }
    .rham-header span {
        color: #a8c4e0;
        font-size: 0.9rem;
        font-weight: 400;
    }
    /* Metric cards */
    [data-testid="metric-container"] {
        background-color: #e8eef5;
        border-left: 4px solid #1c3d6b;
        padding: 12px 16px;
        border-radius: 4px;
    }
    /* Sidebar title */
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] h1 {
        color: #1c3d6b;
    }
    /* Tab active color handled by primaryColor in config.toml */
</style>
""", unsafe_allow_html=True)

# ── Category schemes ─────────────────────────────────────────────────────────
# Groups can be classified two ways; the sidebar "Category view" switch picks one.
# Each scheme has its own Group List file. Categories without a preset (Deposits)
# have no GP target and no target tab.
CATEGORY_SCHEMES = {
    "8 categories": {
        "group_list": "Group List.xlsx",
        "labels": {1: "Buy Outs", 2: "Value Add", 3: "Manufacturing", 4: "Capital Goods",
                   5: "Regular Repairs", 6: "Technicians Labour", 7: "Lubricants", 8: "Deposits"},
        "order": [4, 8, 2, 5, 3, 1, 6, 7],
        "presets": {
            1: {"label": "Buy Outs",           "threshold": 20, "emoji": "🛒", "tab": "🛒 Buy Outs"},
            2: {"label": "Value Add",          "threshold": 35, "emoji": "⚙️", "tab": "⚙️ Value Add"},
            3: {"label": "Manufacturing",      "threshold": 55, "emoji": "🏭", "tab": "🏭 Manufacturing"},
            4: {"label": "Capital Goods",      "threshold": 55, "emoji": "🏗️", "tab": "🏗️ Capital Goods"},
            5: {"label": "Regular Repairs",    "threshold": 35, "emoji": "🔧", "tab": "🔧 Repairs"},
            6: {"label": "Technicians Labour", "threshold": 20, "emoji": "👷", "tab": "👷 Labour"},
            7: {"label": "Lubricants",         "threshold": 12, "emoji": "🛢️", "tab": "🛢️ Lubricants"},
        },
        "deposit_cat": 8,       # deposits get their own category
        "sales_extra": {"CAP": 4, "REP/CAP": 5},
    },
    "4 categories": {
        "group_list": "Group List - 4 Categories.xlsx",
        "labels": {1: "Capital", 2: "Buy Outs", 3: "Value Add", 4: "Rham MNF", 5: "Technicians Labour"},
        "order": [1, 2, 3, 4, 5],
        "presets": {
            1: {"label": "Capital",            "threshold": 55, "emoji": "🏗️", "tab": "🏗️ Capital"},
            2: {"label": "Buy Outs",           "threshold": 20, "emoji": "🛒", "tab": "🛒 Buy Outs"},
            3: {"label": "Value Add",          "threshold": 35, "emoji": "⚙️", "tab": "⚙️ Value Add"},
            4: {"label": "Rham MNF",           "threshold": 55, "emoji": "🏭", "tab": "🏭 Rham MNF"},
            5: {"label": "Technicians Labour", "threshold": 20, "emoji": "👷", "tab": "👷 Labour"},
        },
        "deposit_cat": None,    # deposits stay in Capital, as the Group List says
        "sales_extra": {"CAP": 1, "REP/CAP": 1},
    },
    "Management accounts": {
        # Sylvie's management-account headings; classified by group code and item, not a Group List
        "group_list": "Group List.xlsx",
        "labels": {1: "Capital Equipment", 2: "Capital Refurbishment", 3: "Spares – Critical",
                   4: "Spares – Maintenance", 5: "Spares – General", 6: "Repairs", 7: "Labour"},
        "order": [1, 2, 3, 4, 5, 6, 7],
        "presets": {
            1: {"label": "Capital Equipment",    "threshold": 55, "emoji": "🏗️", "tab": "🏗️ Capital Equipment"},
            2: {"label": "Capital Refurbishment", "threshold": 55, "emoji": "🔁", "tab": "🔁 Capital Refurb"},
            3: {"label": "Spares – Critical",    "threshold": 35, "emoji": "🔩", "tab": "🔩 Spares – Critical"},
            4: {"label": "Spares – Maintenance", "threshold": 20, "emoji": "🛠️", "tab": "🛠️ Spares – Maintenance"},
            5: {"label": "Spares – General",     "threshold": 35, "emoji": "📦", "tab": "📦 Spares – General"},
            6: {"label": "Repairs",              "threshold": 35, "emoji": "🔧", "tab": "🔧 Repairs"},
            7: {"label": "Labour",               "threshold": 20, "emoji": "👷", "tab": "👷 Labour"},
        },
        "deposit_cat": None,    # deposits sit in Capital Equipment, as in the accounts
        "sales_extra": {"CAP": 1, "REP/CAP": 2},
        "classifier": True,
    },
}


def use_category_scheme(name):
    """Point the category settings used across the app at one scheme."""
    global CATEGORY_SCHEME, CATEGORY_LABELS, CATEGORY_ORDER, CATEGORY_PRESETS
    global GROUP_LIST_PATH, DEPOSIT_CAT, SALES_EXTRA_GROUP_CATS
    scheme = CATEGORY_SCHEMES[name]
    CATEGORY_SCHEME  = name
    CATEGORY_LABELS  = {**scheme["labels"], "N/A": "N/A"}
    CATEGORY_ORDER   = scheme["order"] + ["N/A"]   # display order for lists and tables
    CATEGORY_PRESETS = scheme["presets"]
    GROUP_LIST_PATH  = Path(__file__).parent / scheme["group_list"]
    DEPOSIT_CAT      = scheme["deposit_cat"]
    # Sales Analysis group codes that are not in the Group List
    SALES_EXTRA_GROUP_CATS = scheme["sales_extra"]


use_category_scheme("8 categories")
# Sylvie's spares (Critical / Maintenance / General) and labour (Contracts / Support) classes
MA_SPARES, MA_LABOUR = ma_view.load_mapping()
MA_LABOUR_GROUPS = ("TEC-LAB",)


def fmt_zar(value):
    return f"R {value:,.2f}".replace(",", " ")

def fmt_pct(value):
    return f"{value:.2f}%"

def fmt_num(value):
    return f"{value:,.2f}".replace(",", " ")

def load_group_list():
    if not GROUP_LIST_PATH.exists():
        return pd.DataFrame(columns=["Group", "Description", "Type", "Group_Category"])
    raw = pd.read_excel(GROUP_LIST_PATH, header=None)
    header = [str(v).strip().lower() for v in raw.iloc[0]]
    has_header = header[0] == "group"
    body = raw.iloc[1:] if has_header else raw
    # Type (called Classification in the 4-category list) is the column users edit;
    # Group_Category only fills gaps
    type_col = next((i for i, h in enumerate(header) if h in ("type", "classification")), 2) if has_header else 2
    cat_col = header.index("group_category") if has_header and "group_category" in header else None
    df = pd.DataFrame({
        "Group": body.iloc[:, 0].astype(str).str.strip(),
        "Description": body.iloc[:, 1],
        "Type": body.iloc[:, type_col],
        "Group_Category": body.iloc[:, cat_col] if cat_col is not None else None,
    })
    df = df[~df["Group"].isin(["", "nan", "None"])]

    valid = set(CATEGORY_LABELS) - {"N/A"}

    def _cat(v):
        n = pd.to_numeric(v, errors="coerce")
        return int(n) if pd.notna(n) and n == int(n) and int(n) in valid else None

    cats = [_cat(t) if _cat(t) is not None else _cat(g) for t, g in zip(df["Type"], df["Group_Category"])]
    df["Group_Category"] = [c if c is not None else "N/A" for c in cats]
    if CATEGORY_SCHEMES[CATEGORY_SCHEME].get("classifier"):
        # Management-account headings come from group codes (item rules refine spares later)
        df["Group_Category"] = df["Group"].map(ma_view.group_default)
    return df.reset_index(drop=True)


@st.cache_data(show_spinner="Parsing item list…")
def parse_item_list(file_bytes: bytes) -> pd.DataFrame:
    raw = pd.read_excel(io.BytesIO(file_bytes))
    raw.columns = [str(c).strip() for c in raw.columns]

    def clean_currency(val):
        if pd.isna(val):
            return None
        s = str(val).replace("R", "").replace("\xa0", "").replace(" ", "").replace(" ", "").replace(",", "")
        try:
            return float(s)
        except Exception:
            return None

    cost_col  = next((c for c in raw.columns if "unit cost" in c.lower()), None)
    price_col = next((c for c in raw.columns if "excl price" in c.lower() or "price 1" in c.lower()), None)
    group_col = next((c for c in raw.columns if c.lower() == "group"), None)
    code_col  = next((c for c in raw.columns if "item code" in c.lower()), None)
    desc_col  = next((c for c in raw.columns if "description" in c.lower()), None)

    df = pd.DataFrame()
    df["Item Code"]   = raw[code_col]  if code_col  else ""
    df["Description"] = raw[desc_col]  if desc_col  else ""
    df["Group"]       = raw[group_col].astype(str).str.strip() if group_col else ""
    df["Unit Cost"]   = raw[cost_col].apply(clean_currency)  if cost_col  else None
    df["Excl Price"]  = pd.to_numeric(raw[price_col], errors="coerce") if price_col else None
    df["GP %"]        = ((df["Excl Price"] - df["Unit Cost"]) / df["Excl Price"] * 100).where(
                          df["Excl Price"].notna() & (df["Excl Price"] > 0))
    return df.dropna(subset=["Item Code"]).reset_index(drop=True)


@st.cache_data(show_spinner="Parsing sales file…")
def parse_sales_file(file_bytes: bytes, filename: str) -> pd.DataFrame:
    ext = Path(filename).suffix.lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"
    raw = pd.read_excel(io.BytesIO(file_bytes), header=None, engine=engine)

    # Scan up to first 60 rows for a row that contains "Item Code" in any column
    header_row = None
    item_code_col = None
    for i in range(min(60, len(raw))):
        for j, val in enumerate(raw.iloc[i]):
            if str(val).strip() == "Item Code":
                header_row = i
                item_code_col = j
                break
        if header_row is not None:
            break
    if header_row is None:
        raise ValueError("Could not find 'Item Code' header row in the uploaded file.")

    # Build dynamic column map by scanning the header row for known keywords
    hrow = raw.iloc[header_row]
    col_map = {}
    for j, val in enumerate(hrow):
        s = str(val).strip() if pd.notna(val) else ""
        if s == "Item Code":
            col_map["Item Code"] = j
        elif "Description" in s:
            col_map.setdefault("Item Description", j)
        elif "Markup" in s:
            col_map["Markup %"] = j
        elif "Profit %" in s or "GP %" in s:
            col_map["Gross Profit %"] = j
        elif "Profit" in s:
            col_map.setdefault("Gross Profit", j)
        elif s in ("Group", "Group Code"):
            col_map["Group"] = j
        elif "Quantity" in s or s in ("Qty", "Units"):
            col_map["Quantity"] = j
        elif s in ("Amount", "Sales Amount", "Revenue"):
            col_map["Amount"] = j
        elif "Cost" in s and "%" not in s:
            col_map.setdefault("Cost", j)
        elif "Date" in s:
            col_map.setdefault("Date", j)

    # Fallback: detect Date column by scanning data rows for Timestamp values
    if "Date" not in col_map:
        mapped_cols = set(col_map.values())
        for probe_idx in range(header_row + 1, min(header_row + 30, len(raw))):
            probe = raw.iloc[probe_idx]
            for j, v in enumerate(probe):
                if isinstance(v, pd.Timestamp) and j not in mapped_cols:
                    col_map["Date"] = j
                    break
            if "Date" in col_map:
                break

    # Fallback: detect Group column — first column with short strings between
    # Item Description and Date that isn't already mapped
    if "Group" not in col_map:
        mapped_cols = set(col_map.values())
        desc_col = col_map.get("Item Description", item_code_col)
        date_col = col_map.get("Date", len(hrow))
        from collections import Counter
        cand_counter = Counter()
        for probe_idx in range(header_row + 1, min(header_row + 30, len(raw))):
            probe = raw.iloc[probe_idx]
            cell0 = str(probe.iloc[0]) if pd.notna(probe.iloc[0]) else ""
            if cell0.startswith("Customer:"):
                continue
            for j in range(desc_col + 1, date_col):
                v = probe.iloc[j]
                if isinstance(v, str) and 2 <= len(v.strip()) <= 25 and j not in mapped_cols:
                    cand_counter[j] += 1
                    break
        if cand_counter:
            col_map["Group"] = cand_counter.most_common(1)[0][0]

    required = ["Item Code", "Item Description", "Amount", "Gross Profit", "Gross Profit %"]
    missing = [c for c in required if c not in col_map]
    if missing:
        raise ValueError(f"Could not detect columns: {missing}. Header row: {list(hrow)}")

    # Extract year from filename as fallback (e.g. "2022.xls", "2026 - June.xls")
    yr_match = re.search(r"\b(20\d{2})\b", filename)
    fallback_year = int(yr_match.group(1)) if yr_match else None

    def _get(row, key, default=None):
        c = col_map.get(key)
        if c is None:
            return default
        v = row.iloc[c]
        return v if pd.notna(v) else default

    records = []
    current_customer = None
    customer_id = None

    for idx in range(header_row + 1, len(raw)):
        row = raw.iloc[idx]

        # Customer header rows always appear in col 0
        cell0 = str(row.iloc[0]) if pd.notna(row.iloc[0]) else ""
        if cell0.startswith("Customer:"):
            m = re.match(r"Customer:\s+(\S+)\s+\((.+)\)", cell0)
            if m:
                customer_id, current_customer = m.group(1).strip(), m.group(2).strip()
            else:
                current_customer = cell0.replace("Customer:", "").strip()
                customer_id = current_customer
            continue

        # Item Code is wherever the header said
        item_val = str(row.iloc[item_code_col]) if pd.notna(row.iloc[item_code_col]) else ""
        if not item_val or item_val in ("nan", "NaT", "None"):
            continue
        if pd.isna(row.iloc[col_map["Item Description"]]) and pd.isna(row.iloc[col_map["Amount"]]):
            continue

        try:
            records.append({
                "Customer ID": customer_id,
                "Customer": current_customer,
                "Item Code": item_val,
                "Item Description": str(_get(row, "Item Description", "")).strip(),
                "Date": pd.to_datetime(_get(row, "Date"), errors="coerce"),
                "Group": str(_get(row, "Group", "")).strip(),
                "Quantity": pd.to_numeric(_get(row, "Quantity"), errors="coerce"),
                "Amount": round(pd.to_numeric(_get(row, "Amount"), errors="coerce"), 2),
                "Cost": round(pd.to_numeric(_get(row, "Cost"), errors="coerce"), 2),
                "Gross Profit": round(pd.to_numeric(_get(row, "Gross Profit"), errors="coerce"), 2),
                "Gross Profit %": round(pd.to_numeric(_get(row, "Gross Profit %"), errors="coerce"), 2),
                "Markup %": round(pd.to_numeric(_get(row, "Markup %"), errors="coerce"), 2),
            })
        except Exception:
            continue

    df = pd.DataFrame(records)
    df = df.dropna(subset=["Amount"])
    df["Period From"], df["Period To"] = ma_view.report_period(raw)
    df["Year"] = df["Date"].dt.year
    if fallback_year:
        df["Year"] = df["Year"].fillna(fallback_year)
    return df


def merge_group_list(df: pd.DataFrame, group_list: pd.DataFrame) -> pd.DataFrame:
    gl = group_list[["Group", "Description", "Group_Category"]].copy()
    merged = df.merge(gl, on="Group", how="left")

    def _to_cat(x):
        if pd.isna(x) or str(x).strip() in ("", "nan", "None", "N/A"):
            return "N/A"
        try:
            v = int(float(x))
            return v if v in CATEGORY_LABELS and v != "N/A" else "N/A"
        except (ValueError, TypeError):
            return "N/A"

    merged["Group_Category"] = merged["Group_Category"].apply(_to_cat)
    # Deposits are found by group or item code, so they work in either category view
    merged["Is_Deposit"] = (merged["Group"].astype(str).str.strip().str.upper().eq("DEP")
                            | merged["Item Code"].astype(str).str.strip().str.upper().eq("DEP"))
    if DEPOSIT_CAT is not None:
        merged.loc[merged["Is_Deposit"], "Group_Category"] = DEPOSIT_CAT
    if CATEGORY_SCHEMES[CATEGORY_SCHEME].get("classifier"):
        merged = ma_view.classify(merged, MA_SPARES, MA_LABOUR, MA_LABOUR_GROUPS, merged["Is_Deposit"])
    return merged


NUM_COLS = ["Amount", "Cost", "Gross Profit", "Profit Lost", "Target GP",
            "Sales", "GP", "Sales (R)", "Actual GP (R)", "Target GP (R)", "Profit Lost (R)"]
PCT_COLS = ["Gross Profit %", "Markup %", "Avg GP %", "Min GP %", "Max GP %",
            "GP Variance (pp)", "Avg_GP_Pct", "GP_Pct"]

def _space_fmt(v):
    try:
        return f"{float(v):,.2f}".replace(",", " ")
    except Exception:
        return v

def apply_gp_style(df_display: pd.DataFrame, threshold: float):
    def row_style(row):
        color = "background-color: #c8d8ee" if row["Gross Profit %"] < threshold else ""
        return [color] * len(row)
    fmt = {c: _space_fmt for c in df_display.columns if c in NUM_COLS + PCT_COLS}
    return df_display.style.apply(row_style, axis=1).format(fmt)


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
    return buf.getvalue()


def to_excel_with_header(df: pd.DataFrame, report_name: str, filters: dict) -> bytes:
    """Export DataFrame to Excel with a filter-summary header block above the data."""
    from openpyxl.styles import Font, PatternFill, Alignment
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        # Build header rows: Setting | Value
        header_rows = [
            ("Company",   "Rham Equipment"),
            ("Report",    report_name),
            ("Generated", pd.Timestamp.now().strftime("%Y-%m-%d %H:%M")),
        ] + list(filters.items())
        header_df = pd.DataFrame(header_rows, columns=["Setting", "Value"])
        # Write header block then data with a blank separator row
        header_df.to_excel(writer, index=False, startrow=0, sheet_name="Report")
        start = len(header_df) + 2          # +1 for the header row + 1 blank row
        df.to_excel(writer, index=False, startrow=start, sheet_name="Report")
        ws = writer.sheets["Report"]
        # Style the header block
        navy_fill = PatternFill("solid", fgColor="1C3D6B")
        white_font = Font(color="FFFFFF", bold=True)
        for row in ws.iter_rows(min_row=1, max_row=1):
            for cell in row:
                cell.fill = navy_fill
                cell.font = white_font
        ws.column_dimensions["A"].width = 22
        ws.column_dimensions["B"].width = 50
    return buf.getvalue()


def build_filter_summary(report_name: str, years, customers, categories, threshold: int, excl_neg: bool) -> dict:
    """Return an ordered dict of active filter settings for report headers."""
    yr_str   = ", ".join(str(y) for y in sorted(years)) if years else "All"
    cust_str = f"{len(customers)} customers" if len(customers) > 3 else ", ".join(customers)
    cat_str  = ", ".join(CATEGORY_LABELS.get(c, str(c)) for c in sorted(str(c) for c in categories))
    return {
        "Report":              report_name,
        "Years":               yr_str,
        "Customers":           cust_str,
        "Categories":          cat_str,
        "GP Threshold":        f"{threshold}%",
        "Negatives Excluded":  "Yes" if excl_neg else "No",
    }


def render_category_tab(cat_id: int, base_df: pd.DataFrame, sidebar_filters: dict):
    """Render a self-contained GP analysis for one category with its preset threshold."""
    preset   = CATEGORY_PRESETS[cat_id]
    label    = preset["label"]
    default  = preset["threshold"]

    _col_slider, _col_btn = st.columns([9, 1])
    with _col_btn:
        st.write("")
        st.button(
            "↺ Reset", key=f"reset_thresh_{CATEGORY_SCHEME}_{cat_id}",
            help=f"Reset to {default}% default",
            on_click=lambda d=default, k=f"cat_thresh_{CATEGORY_SCHEME}_{cat_id}": st.session_state.update({k: d}),
        )
    with _col_slider:
        thresh = st.slider(
            f"GP % Threshold — {label}",
            min_value=0, max_value=100, value=default, step=1,
            key=f"cat_thresh_{CATEGORY_SCHEME}_{cat_id}",
            help=f"Default for {label} is {default}%. Drag to adjust.",
        )
    show_lost = st.toggle(
        "Show profit lost", value=False, key=f"show_lost_{CATEGORY_SCHEME}_{cat_id}",
        help="Off: just the items under target. On: adds Target GP, Profit Lost and the Action Plan.",
    )

    cat_df = base_df[base_df["Group_Category"] == cat_id].copy()

    st.markdown(
        f"<div style='background:#1c3d6b;color:white;padding:8px 16px;border-radius:6px;"
        f"margin-bottom:12px'>"
        f"<b>{label}</b> &nbsp;·&nbsp; GP Target: <b>{thresh}%</b> &nbsp;·&nbsp; "
        f"Years: <b>{sidebar_filters['years_label']}</b> &nbsp;·&nbsp; "
        f"Customers: <b>{sidebar_filters['cust_label']}</b></div>",
        unsafe_allow_html=True,
    )

    if cat_df.empty:
        st.info(f"No data for {label} with the current sidebar filters.")
        return

    total_sales = cat_df["Amount"].sum()
    total_gp    = cat_df["Gross Profit"].sum()
    overall_gp_pct = (total_gp / total_sales * 100) if total_sales else 0
    low         = cat_df[cat_df["Gross Profit %"] < thresh].copy()
    low["Target GP"]    = (thresh / 100 * low["Amount"]).round(2)
    low["Profit Lost"]  = (low["Target GP"] - low["Gross Profit"]).round(2)
    total_lost  = low["Profit Lost"].sum()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Sales",          fmt_zar(total_sales))
    c2.metric("Total Gross Profit",   fmt_zar(total_gp))
    c3.metric("Overall GP %",         fmt_pct(overall_gp_pct))
    if show_lost:
        c4.metric(f"Profit Lost (below {thresh}%)", fmt_zar(total_lost))
    else:
        c4.metric(f"Lines Below {thresh}%", f"{len(low):,}".replace(",", " "),
                  f"{(low['Amount'].sum() / total_sales * 100) if total_sales else 0:.1f}% of sales",
                  delta_color="off")

    if low.empty:
        st.success(f"All {label} items are above the {thresh}% GP target.")
        return

    st.markdown(f"#### Items Below {thresh}% — {len(low):,} transactions")
    low_display = low[["Customer", "Item Code", "Item Description", "Group",
                        "Amount", "Gross Profit", "Gross Profit %",
                        "Target GP", "Profit Lost"]].copy()
    if not show_lost:
        low_display = low_display.drop(columns=["Target GP", "Profit Lost"])
    low_display["Notes"] = ""
    st.dataframe(
        low_display.style.format({c: _space_fmt for c in low_display.columns if c in NUM_COLS + PCT_COLS}),
        use_container_width=True, height=320,
        column_config={"Item Description": st.column_config.TextColumn(width="small"),
                       "Notes": st.column_config.TextColumn("Notes / Comments", width="medium")},
    )

    if not show_lost:
        return

    st.markdown("#### 🎯 Action Plan — 80% of Profit Loss")
    pareto = low.groupby(["Item Code", "Item Description", "Group"]).agg(
        Profit_Lost=("Profit Lost", "sum"),
        Sales=("Amount", "sum"),
        Avg_GP_Pct=("Gross Profit %", "mean"),
        Transactions=("Item Code", "count"),
        Quantity=("Quantity", "sum"),
    ).reset_index().sort_values("Profit_Lost", ascending=False)
    if not pareto.empty:
        pareto["Cumulative %"]    = (pareto["Profit_Lost"].cumsum() / total_lost * 100).round(1)
        pareto["% of Total Loss"] = (pareto["Profit_Lost"] / total_lost * 100).round(1)
        cutoff = pareto[pareto["Cumulative %"] <= 80]
        if len(cutoff) < len(pareto):
            cutoff = pareto.iloc[:len(cutoff) + 1]
        cutoff = cutoff.reset_index(drop=True)
        cutoff.index += 1
        cutoff.index.name = "Priority"
        cutoff["Notes"] = ""
        action_display = cutoff.rename(columns={
            "Profit_Lost": "Profit Lost (R)", "Sales": "Sales (R)", "Avg_GP_Pct": "Avg GP %"
        })
        st.metric("Items to action", f"{len(cutoff)} of {len(pareto)}",
                  f"recovering {cutoff['Profit_Lost'].sum() / total_lost * 100:.1f}% of profit loss")
        st.dataframe(
            action_display[["Item Code", "Item Description", "Group",
                             "Transactions", "Quantity", "Sales (R)", "Avg GP %",
                             "Profit Lost (R)", "% of Total Loss", "Cumulative %", "Notes"]].style.format({
                "Sales (R)": _space_fmt, "Profit Lost (R)": _space_fmt,
                "Quantity": _space_fmt,
                "Avg GP %": lambda v: f"{v:.2f}%",
                "% of Total Loss": lambda v: f"{v:.1f}%",
                "Cumulative %": lambda v: f"{v:.1f}%",
            }),
            use_container_width=True,
            column_config={"Item Description": st.column_config.TextColumn(width="small"),
                           "Notes": st.column_config.TextColumn("Notes / Comments", width="medium")},
        )

        filters = build_filter_summary(
            f"Action Plan — {label}",
            sidebar_filters["years"], sidebar_filters["customers"],
            [cat_id], thresh, sidebar_filters["excl_neg"],
        )
        dl_data = action_display[["Item Code", "Item Description", "Group",
                                   "Transactions", "Quantity", "Sales (R)", "Avg GP %",
                                   "Profit Lost (R)", "% of Total Loss", "Cumulative %", "Notes"]].copy()
        st.download_button(
            f"⬇️ Download {label} Action Plan",
            data=to_excel_with_header(dl_data, f"Action Plan — {label}", filters),
            file_name=f"action_plan_cat{cat_id}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.title("📦 Inventory Analysis")
    st.markdown("---")
    category_scheme = st.radio(
        "Category view", list(CATEGORY_SCHEMES), horizontal=True, key="category_scheme",
        help="8 categories uses the original Group List; 4 categories uses the new 4-category Group List.",
    )
    use_category_scheme(category_scheme)
    st.markdown("---")
    if CATEGORY_SCHEMES[CATEGORY_SCHEME].get("classifier"):
        sylvie_files = st.file_uploader(
            "Sylvie's monthly category reports (optional)", type=["xlsx"], accept_multiple_files=True,
            key="sylvie_reports",
            help="Her SPARES and TEC Inventory Sales Analysis reports. Their Critical / Maintenance / General "
                 "and Contracts / Support splits are used straight away.",
        )
        ma_spares_rows, ma_labour_rows = ma_view.mapping_rows()
        if sylvie_files:
            new_sp, new_lab = ma_view.learn_from_reports((f.name, f.getvalue()) for f in sylvie_files)
            ma_spares_rows = ma_view.merge_rows(ma_spares_rows, new_sp, "Item Code")
            ma_labour_rows = ma_view.merge_rows(ma_labour_rows, new_lab, "Customer")
            st.caption(f"Learned {len(new_sp)} spares lines and {len(new_lab)} labour customers.")
            st.download_button(
                "⬇️ Download updated Sylvie Mapping",
                data=ma_view.mapping_bytes(ma_spares_rows, ma_labour_rows),
                file_name="Sylvie Mapping.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                help="Send this file to have the new classifications saved for everyone.",
            )
        MA_SPARES = {str(r["Item Code"]).strip(): r["Class"] for r in ma_spares_rows}
        MA_LABOUR = {str(r["Customer"]).strip(): r["Line"] for r in ma_labour_rows}
        st.markdown("---")

    uploaded_files = st.file_uploader(
        "Upload Inventory Sales Files (.xls / .xlsx)",
        type=["xls", "xlsx"],
        accept_multiple_files=True,
        help="Upload one file per year — 2022, 2023, 2024, 2025, 2026",
    )

    if st.button("🔄 Reset", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

    st.markdown("---")
    item_list_file = st.file_uploader(
        "Upload Item Price List (.xlsx)",
        type=["xlsx"],
        help="Upload your item master list to check which items are below their category GP target.",
    )

    st.markdown("---")
    st.markdown("**Filters**")

    if uploaded_files:
        try:
            all_dfs = []
            for f in uploaded_files:
                parsed = parse_sales_file(f.getvalue(), f.name)
                all_dfs.append((f.name, parsed))

            raw_df = pd.concat([d for _, d in all_dfs], ignore_index=True)
            group_list = load_group_list()
            full_df = merge_group_list(raw_df, group_list)

            # Show a summary line per uploaded file
            for fname, d in sorted(all_dfs, key=lambda x: x[0]):
                yr_vals = d["Year"].dropna()
                yr_label = int(yr_vals.iloc[0]) if len(yr_vals) > 0 else "?"
                st.caption(f"✅ {yr_label} — {len(d):,} rows")

            exclude_deposits = st.toggle(
                "Exclude deposits", value=False,
                help="Removes capital equipment deposits from every tab, chart and total.",
            )
            if exclude_deposits:
                full_df = full_df[~full_df["Is_Deposit"]]

            customers = sorted(full_df["Customer"].dropna().unique())
            years = sorted(full_df["Year"].dropna().unique().astype(int))
            all_categories = CATEGORY_ORDER
            default_categories = CATEGORY_ORDER

            sel_customers = st.multiselect("Customers", customers, default=customers)
            sel_categories = st.multiselect(
                "Group Category", all_categories, default=default_categories,
                format_func=lambda x: CATEGORY_LABELS.get(x, str(x)),
            )
            sel_years = st.multiselect("Years", years, default=years)
            gp_threshold = st.slider("Gross Profit % Threshold", 0, 100, 50, step=1)
            exclude_negative = st.checkbox("Exclude negative Gross Profit", value=True)

            st.markdown("---")
            st.markdown("**Group List**")
            st.download_button(
                "⬇️ Download Group List",
                data=to_excel_bytes(group_list[["Group", "Description", "Type", "Group_Category"]]),
                file_name=f"Group List Review - {CATEGORY_SCHEME}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                help="Download the Group List to review and correct Type classifications.",
            )

            df = full_df.copy()
            if sel_customers:
                df = df[df["Customer"].isin(sel_customers)]
            if sel_categories:
                df = df[df["Group_Category"].isin(sel_categories)]
            if sel_years:
                df = df[df["Year"].isin(sel_years)]
            # Save filtered df before negative exclusion for the Negative Amounts tab
            df_with_negatives = df.copy()
            if exclude_negative:
                df = df[df["Gross Profit"] >= 0]

        except Exception as e:
            st.error(f"Error parsing file: {e}")
            df = None
            full_df = None
            df_with_negatives = None
    else:
        df = None
        full_df = None
        df_with_negatives = None
        gp_threshold = 50
        exclude_negative = False
        exclude_deposits = False

    st.markdown("---")
    st.caption(
        f"Group Categories ({CATEGORY_SCHEME}):\n"
        + "".join(
            f"- **{CATEGORY_LABELS[c]}** ({CATEGORY_PRESETS[c]['threshold']}% target)\n"
            if c in CATEGORY_PRESETS else f"- **{CATEGORY_LABELS[c]}** (no target)\n"
            for c in CATEGORY_ORDER if c != "N/A"
        )
        + "- **N/A** Unclassified (opt-in)"
    )

# ── Main ──────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="rham-header">
    <h1>RHAM EQUIPMENT &nbsp;<span>|&nbsp; Inventory Sales — Gross Profit Dashboard</span></h1>
</div>
""", unsafe_allow_html=True)

if not uploaded_files:
    st.info("👈 Upload one or more **Inventory Sales files** in the sidebar to get started.")
    st.markdown("""
    **Upload one file per year** (e.g. `2022.xls`, `2023.xls`, …, `2026 - June.xls`).
    The app will combine all years into a single dashboard automatically.

    **Expected format:** Inventory Sales Analysis report with customer sections,
    containing columns: Item Code, Item Description, Date, Group, Quantity, Amount, Cost, Gross Profit, Gross Profit %, Markup %.

    **Group List** is loaded automatically from `Group List.xlsx` placed beside this app.
    """)
    st.stop()

if df is None or len(df) == 0:
    st.warning("No data matches the current filters.")
    st.stop()

# Tabs follow the active category view: one target tab per category, plus Deposits
_tab_labels = ["📊 Overview", "🔎 GP Breakdown", "💲 2027 Pricing"]
if CATEGORY_SCHEMES[CATEGORY_SCHEME].get("classifier"):
    _tab_labels.insert(2, "📒 Management Accounts")
for _c in CATEGORY_ORDER:
    if _c in CATEGORY_PRESETS:
        _tab_labels.append(CATEGORY_PRESETS[_c]["tab"])
    elif _c == DEPOSIT_CAT:
        _tab_labels.append("🏦 Deposits")
if DEPOSIT_CAT is None:
    _tab_labels.append("🏦 Deposits")
_tab_labels += ["❓ N/A Unclassified", "💸 Profit Lost", "⚠️ Low GP Analysis", "👤 GP by Customer",
                "🔀 Item GP by Customer", "📅 By Year", "📋 Raw Data", "➖ Negative Amounts",
                "🏷️ Item Price Check"]
_tabs = dict(zip(_tab_labels, st.tabs(_tab_labels)))
tab1, tab_gp, tab_dep, tab_na = (
    _tabs[k] for k in ("📊 Overview", "🔎 GP Breakdown", "🏦 Deposits", "❓ N/A Unclassified"))
tab3, tab2, tab4, tab5, tab6, tab7, tab8, tab_items = (_tabs[k] for k in (
    "💸 Profit Lost", "⚠️ Low GP Analysis", "👤 GP by Customer", "🔀 Item GP by Customer",
    "📅 By Year", "📋 Raw Data", "➖ Negative Amounts", "🏷️ Item Price Check"))
cat_tabs = {c: _tabs[CATEGORY_PRESETS[c]["tab"]] for c in CATEGORY_ORDER if c in CATEGORY_PRESETS}
tab_price = _tabs["💲 2027 Pricing"]
tab_ma = _tabs.get("📒 Management Accounts")

# ─── Tab 1: Overview ──────────────────────────────────────────────────────────
with tab1:
    total_sales = df["Amount"].sum()
    total_gp = df["Gross Profit"].sum()
    low_gp_count = (df["Gross Profit %"] < gp_threshold).sum()
    low_gp_pct = low_gp_count / len(df) * 100 if len(df) else 0
    overall_gp_pct = (total_gp / total_sales * 100) if total_sales else 0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Sales", fmt_zar(total_sales))
    c2.metric("Total Gross Profit", fmt_zar(total_gp))
    c3.metric("Overall Gross Profit %", fmt_pct(overall_gp_pct))
    c4.metric(f"Items Below {gp_threshold}% GP", f"{low_gp_count:,}".replace(",", " ") + f" ({low_gp_pct:.2f}%)")

    # ── GP Reconciliation — pre-filter breakdown by category ─────────────────
    st.markdown("---")
    st.markdown("### GP % Reconciliation — All Uploaded Data")
    st.caption(
        "Shows how the overall average GP % is built up from each category. "
        "Each category's **Contribution** = its GP divided by total sales across all categories — "
        "these contributions add up to the overall GP %."
    )

    # Use full_df (all uploaded data, no sidebar filters) for the reconciliation
    recon_df = full_df.copy()
    recon_total_sales = recon_df["Amount"].sum()
    recon_total_gp    = recon_df["Gross Profit"].sum()
    recon_overall_pct = (recon_total_gp / recon_total_sales * 100) if recon_total_sales else 0

    cat_recon = recon_df.groupby("Group_Category").agg(
        Sales=("Amount", "sum"),
        GP=("Gross Profit", "sum"),
    ).reset_index()
    cat_recon["Category GP %"]          = (cat_recon["GP"] / cat_recon["Sales"] * 100).round(2)
    cat_recon["Sales % of Total"]       = (cat_recon["Sales"] / recon_total_sales * 100).round(2)
    cat_recon["Contribution to GP %"]   = (cat_recon["GP"] / recon_total_sales * 100).round(2)
    cat_recon["Category"]               = cat_recon["Group_Category"].apply(
        lambda x: CATEGORY_LABELS.get(x, "N/A")
    )
    # Sort: categories 1-7 first, then N/A
    cat_recon["_sort"] = cat_recon["Group_Category"].apply(
        lambda x: CATEGORY_ORDER.index(x) if x in CATEGORY_ORDER else 99
    )
    cat_recon = cat_recon.sort_values("_sort").drop(columns="_sort")

    # Totals row
    totals = pd.DataFrame([{
        "Category":              "TOTAL",
        "Sales":                 recon_total_sales,
        "GP":                    recon_total_gp,
        "Category GP %":         round(recon_overall_pct, 2),
        "Sales % of Total":      100.0,
        "Contribution to GP %":  round(recon_overall_pct, 2),
    }])
    recon_display = pd.concat(
        [cat_recon[["Category", "Sales", "GP", "Category GP %",
                    "Sales % of Total", "Contribution to GP %"]],
         totals],
        ignore_index=True,
    )

    # Format numbers
    recon_styled = recon_display.copy()
    recon_styled["Sales"]               = recon_styled["Sales"].apply(fmt_zar)
    recon_styled["GP"]                  = recon_styled["GP"].apply(fmt_zar)
    recon_styled["Category GP %"]       = recon_styled["Category GP %"].apply(lambda v: f"{v:.2f}%")
    recon_styled["Sales % of Total"]    = recon_styled["Sales % of Total"].apply(lambda v: f"{v:.2f}%")
    recon_styled["Contribution to GP %"] = recon_styled["Contribution to GP %"].apply(lambda v: f"{v:.2f}%")

    st.dataframe(
        recon_styled.style.apply(
            lambda row: ["font-weight:bold; background-color:#e8eef5"] * len(row)
            if row["Category"] == "TOTAL" else [""] * len(row),
            axis=1,
        ),
        use_container_width=True,
        hide_index=True,
    )

    # Bar chart — contribution to overall GP%
    chart_data = cat_recon[cat_recon["Contribution to GP %"] != 0].copy()
    fig_recon = px.bar(
        chart_data, x="Category", y="Contribution to GP %",
        title=f"Each Category's Contribution to Overall GP % ({recon_overall_pct:.2f}%)",
        color_discrete_sequence=[NAVY],
        labels={"Contribution to GP %": "Contribution (pp)"},
        text=chart_data["Contribution to GP %"].apply(lambda v: f"{v:.2f}%"),
    )
    fig_recon.add_hline(
        y=recon_overall_pct, line_dash="dash", line_color=SLATE,
        annotation_text=f"Overall {recon_overall_pct:.2f}%",
    )
    fig_recon.update_traces(textposition="outside")
    fig_recon.update_layout(yaxis_title="Contribution to GP % (pp)")
    st.plotly_chart(fig_recon, use_container_width=True)

    st.markdown("---")

    col_left, col_right = st.columns(2)
    with col_left:
        grp_summary = df.groupby("Group_Category").agg(
            Sales=("Amount", "sum"),
            GP=("Gross Profit", "sum"),
        ).reset_index()
        grp_summary["Gross Profit %"] = (grp_summary["GP"] / grp_summary["Sales"] * 100).round(2)
        grp_summary["Category"] = grp_summary["Group_Category"].map(CATEGORY_LABELS).fillna("N/A")
        fig = px.bar(grp_summary, x="Category", y=["Sales", "GP"],
                     barmode="group", title="Sales & Gross Profit by Group Category",
                     color_discrete_map={"Sales": NAVY, "GP": NAVY_LIGHT},  # noqa
                     labels={"value": "Amount (R)", "variable": ""})
        fig.update_layout(yaxis_title="Amount (R)", legend_title="")
        st.plotly_chart(fig, use_container_width=True)

    with col_right:
        cust_summary = df.groupby("Customer").agg(Sales=("Amount", "sum")).nlargest(10, "Sales").reset_index()
        fig2 = px.bar(cust_summary, x="Sales", y="Customer", orientation="h",
                      title="Top 10 Customers by Sales", color_discrete_sequence=[NAVY])
        fig2.update_layout(yaxis={"categoryorder": "total ascending"}, xaxis_title="Sales (R)")
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown(f"#### All Data  —  blue rows = Gross Profit % below {gp_threshold}%")
    display_cols = ["Customer", "Item Code", "Item Description", "Date", "Group",
                    "Group_Category", "Quantity", "Amount", "Cost", "Gross Profit", "Gross Profit %", "Markup %"]
    disp = df[display_cols].copy()
    styled = apply_gp_style(disp, gp_threshold)
    st.dataframe(styled, use_container_width=True, height=400)

# ─── GP Breakdown: what makes up total Gross Profit ──────────────────────────
with tab_gp:
    bd_sales = df["Amount"].sum()
    bd_gp    = df["Gross Profit"].sum()
    bd_pct   = (bd_gp / bd_sales * 100) if bd_sales else 0

    # Lines with no (or negative) cost book the whole sale as profit — deposits,
    # admin fees, or items where the cost was never captured.
    no_cost      = df[df["Cost"].fillna(0) <= 0]
    no_cost_gp   = no_cost["Gross Profit"].sum()
    costed       = df[df["Cost"].fillna(0) > 0]
    costed_sales = costed["Amount"].sum()
    costed_pct   = (costed["Gross Profit"].sum() / costed_sales * 100) if costed_sales else 0

    item_gp = (df.groupby(["Item Code", "Item Description"], as_index=False)["Gross Profit"].sum()
                 .sort_values("Gross Profit", ascending=False))
    top10_share = (item_gp["Gross Profit"].head(10).sum() / bd_gp * 100) if bd_gp else 0

    st.subheader("What Makes Up Total Gross Profit")
    st.caption("Uses the sidebar filters. Start with the zero-cost lines — they count the full sale as profit.")

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Gross Profit", f"R {bd_gp / 1e6:,.1f}M", f"{bd_pct:.2f}% GP", delta_color="off")
    c2.metric("GP from Zero/Negative Cost Lines", f"R {no_cost_gp / 1e6:,.1f}M",
              f"{(no_cost_gp / bd_gp * 100) if bd_gp else 0:.2f}% of total GP", delta_color="off")
    c3.metric("GP % Excluding Zero-Cost Lines", fmt_pct(costed_pct),
              f"{costed_pct - bd_pct:+.2f} pp vs reported", delta_color="off")
    c4.metric("Top 10 Items' Share of GP", fmt_pct(top10_share))

    # ── Waterfall: how each category builds up the total ─────────────────────
    st.markdown("---")
    wf = df.groupby("Group_Category", as_index=False).agg(
        Sales=("Amount", "sum"), **{"Gross Profit": ("Gross Profit", "sum")})
    wf["Category"] = wf["Group_Category"].map(CATEGORY_LABELS).fillna("N/A")
    wf = wf.sort_values("Gross Profit", ascending=False)
    # Category name, achieved GP %, and its target (green = target met, red = missed)
    wf_pct = (wf["Gross Profit"] / wf["Sales"] * 100).where(wf["Sales"] != 0)
    wf_target = wf["Group_Category"].map(
        lambda c: CATEGORY_PRESETS[c]["threshold"] if c in CATEGORY_PRESETS else None)

    def _wf_label(name, achieved, target):
        if pd.isna(achieved):
            return name
        if target is None or pd.isna(target):
            return f"{name}<br><b>Achieved {achieved:.1f}%</b><br>Target —"
        colour = "#1e8e3e" if achieved >= target else "#d93025"
        return (f"{name}<br><b>Achieved <span style='color:{colour}'>{achieved:.1f}%</span></b>"
                f"<br>Target {target:.0f}%")

    wf_x = [_wf_label(c, p, t) for c, p, t in zip(wf["Category"], wf_pct, wf_target)]
    # Blended target: each category's target weighted by its sales (categories with targets only)
    has_t = wf_target.notna()
    t_sales = wf.loc[has_t, "Sales"].sum()
    blended = (wf.loc[has_t, "Sales"] * wf_target[has_t]).sum() / t_sales if t_sales else None
    total_x = (f"TOTAL GP<br><b>Achieved {bd_pct:.1f}%</b><br>Blended target {blended:.1f}%"
               if blended is not None else f"TOTAL GP<br><b>Achieved {bd_pct:.1f}%</b>")
    fig_wf = go.Figure(go.Waterfall(
        x=wf_x + [total_x],
        y=list(wf["Gross Profit"]) + [bd_gp],
        measure=["relative"] * len(wf) + ["total"],
        text=[fmt_zar(v) for v in wf["Gross Profit"]] + [fmt_zar(bd_gp)],
        textposition="outside",
        increasing={"marker": {"color": NAVY_LIGHT}},
        decreasing={"marker": {"color": STEEL}},
        totals={"marker": {"color": NAVY}},
    ))
    fig_wf.update_layout(title="Gross Profit Build-up by Category", yaxis_title="Gross Profit (R)",
                         showlegend=False, margin={"b": 110}, xaxis={"tickangle": 0})
    st.plotly_chart(fig_wf, use_container_width=True)

    # ── Drill-down: rank any dimension by GP contribution ────────────────────
    st.markdown("---")
    st.markdown("### GP Contributors")
    dim_options = {
        "Group": ["Group", "Description"],
        "Item": ["Item Code", "Item Description", "Group"],
        "Customer": ["Customer"],
        "Group Category": ["Group_Category"],
        "Year": ["Year"],
    }
    dc1, dc2, dc3 = st.columns([2, 1, 1])
    dim = dc1.radio("Break GP down by", list(dim_options), horizontal=True, key="gp_bd_dim")
    cat_choices = ["All"] + [c for c in CATEGORY_ORDER if c in set(df["Group_Category"])]
    if dim == "Group Category":
        contrib_cat = "All"
    else:
        contrib_cat = dc2.selectbox(
            "Category", cat_choices, key=f"gp_bd_cat_{CATEGORY_SCHEME}",
            format_func=lambda c: "All categories" if c == "All" else CATEGORY_LABELS.get(c, str(c)),
        )
    top_n = dc3.slider("Show top", 5, 50, 20, step=5, key="gp_bd_topn")

    # Pareto within one category: shares are of that category's GP
    contrib_src = df if contrib_cat == "All" else df[df["Group_Category"] == contrib_cat]
    contrib_gp = contrib_src["Gross Profit"].sum()
    scope_label = "total GP" if contrib_cat == "All" else f"{CATEGORY_LABELS.get(contrib_cat, contrib_cat)} GP"

    keys = dim_options[dim]
    contrib = contrib_src.groupby(keys, dropna=False).agg(
        Lines=("Amount", "size"),
        Quantity=("Quantity", "sum"),
        Sales=("Amount", "sum"),
        Cost=("Cost", "sum"),
        GP=("Gross Profit", "sum"),
    ).reset_index().sort_values("GP", ascending=False)
    contrib["GP %"]          = (contrib["GP"] / contrib["Sales"] * 100).where(contrib["Sales"] != 0)
    contrib["Share of GP %"] = contrib["GP"] / contrib_gp * 100 if contrib_gp else 0
    contrib["Cumulative %"]  = contrib["Share of GP %"].cumsum()
    if dim == "Group Category":
        contrib["Group_Category"] = contrib["Group_Category"].map(CATEGORY_LABELS).fillna("N/A")
    contrib["Label"] = contrib[keys[0]].astype(str)

    top = contrib.head(top_n)
    fig_p = go.Figure()
    fig_p.add_bar(x=top["Label"], y=top["GP"], name="Gross Profit", marker_color=NAVY)
    fig_p.add_scatter(x=top["Label"], y=top["Cumulative %"], name="Cumulative % of GP",
                      yaxis="y2", mode="lines+markers", line={"color": STEEL})
    fig_p.update_layout(
        title=f"Top {len(top)} by Gross Profit — {top['Share of GP %'].sum():.1f}% of {scope_label}",
        yaxis={"title": "Gross Profit (R)"},
        yaxis2={"title": "Cumulative %", "overlaying": "y", "side": "right", "range": [0, 105]},
        legend={"orientation": "h", "y": -0.25},
    )
    st.plotly_chart(fig_p, use_container_width=True)

    contrib_disp = contrib.drop(columns="Label").head(top_n).copy()
    for col in ("Sales", "Cost", "GP"):
        contrib_disp[col] = contrib_disp[col].apply(fmt_zar)
    for col in ("GP %", "Share of GP %", "Cumulative %"):
        contrib_disp[col] = contrib_disp[col].apply(lambda v: fmt_pct(v) if pd.notna(v) else "")
    st.dataframe(contrib_disp, use_container_width=True, hide_index=True)
    st.download_button(
        f"⬇️ Download full GP by {dim}",
        data=to_excel_bytes(contrib.drop(columns="Label")),
        file_name=f"GP by {dim}"
                  + ("" if contrib_cat == "All" else f" - {CATEGORY_LABELS.get(contrib_cat, contrib_cat)}")
                  + ".xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    # ── Treemap: category → group, sized by GP ───────────────────────────────
    st.markdown("---")
    tm = df.groupby(["Group_Category", "Group"], as_index=False).agg(
        Sales=("Amount", "sum"), GP=("Gross Profit", "sum"))
    tm = tm[tm["GP"] > 0]
    tm["Category"] = tm["Group_Category"].map(CATEGORY_LABELS).fillna("N/A")
    tm["GP %"] = (tm["GP"] / tm["Sales"] * 100).round(1)
    fig_tm = px.treemap(tm, path=["Category", "Group"], values="GP", color="GP %",
                        color_continuous_scale="Blues", hover_data={"Sales": ":,.0f", "GP": ":,.0f"},
                        title="Where the Gross Profit Sits — box size = GP, colour = GP %")
    st.plotly_chart(fig_tm, use_container_width=True)
    st.caption("Groups with zero or negative total GP are left out of the treemap.")

    # ── Zero / negative cost lines ───────────────────────────────────────────
    st.markdown("---")
    st.markdown(f"### Zero or Negative Cost Lines  ({len(no_cost):,} lines)".replace(",", " "))
    if no_cost.empty:
        st.success("Every line has a cost recorded.")
    else:
        st.caption(
            "These lines have no cost against them, so the whole sale counts as gross profit. "
            "Check whether the cost was missed (e.g. machines, repairs) or whether the line "
            "isn't really a sale (e.g. deposits, admin)."
        )
        nc = no_cost.groupby(["Group", "Item Code", "Item Description"], as_index=False).agg(
            Lines=("Amount", "size"),
            Sales=("Amount", "sum"),
            Cost=("Cost", "sum"),
            GP=("Gross Profit", "sum"),
        ).sort_values("GP", ascending=False)
        nc["Share of Total GP %"] = nc["GP"] / bd_gp * 100 if bd_gp else 0
        nc_disp = nc.copy()
        for col in ("Sales", "Cost", "GP"):
            nc_disp[col] = nc_disp[col].apply(fmt_zar)
        nc_disp["Share of Total GP %"] = nc_disp["Share of Total GP %"].apply(fmt_pct)
        st.dataframe(nc_disp, use_container_width=True, hide_index=True, height=350)

        with st.expander("View every zero/negative cost line"):
            st.dataframe(
                no_cost[["Customer", "Item Code", "Item Description", "Date", "Group",
                         "Quantity", "Amount", "Cost", "Gross Profit", "Gross Profit %"]]
                .sort_values("Gross Profit", ascending=False),
                use_container_width=True, hide_index=True,
            )
        st.download_button(
            "⬇️ Download zero/negative cost lines",
            data=to_excel_bytes(no_cost),
            file_name="Zero Cost Lines.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    # ── Biggest single lines ─────────────────────────────────────────────────
    st.markdown("---")
    st.markdown("### 20 Biggest Single Lines by Gross Profit")
    big = df.nlargest(20, "Gross Profit")[["Customer", "Item Code", "Item Description", "Date", "Group",
                                           "Quantity", "Amount", "Cost", "Gross Profit", "Gross Profit %"]]
    big = big.assign(**{"Share of Total GP %": big["Gross Profit"] / bd_gp * 100 if bd_gp else 0})
    st.dataframe(big, use_container_width=True, hide_index=True)

# ─── Management Accounts: Sylvie's statement layout with GP per line ─────────
if tab_ma is not None:
    with tab_ma:
        st.subheader("Management Accounts View")
        st.caption("Sales and GP per heading and line, laid out like Sylvie's monthly management accounts. "
                   "Credit notes and deposit reversals are included, as they are in the accounts, so the "
                   "\"Exclude negative Gross Profit\" filter doesn't apply here. GP per line is extra — the "
                   "accounts only show GP for the business as a whole.")
        if exclude_deposits:
            st.warning("**Exclude deposits** is on, so deposits are missing from Capital Equipment and the "
                       "figures won't match the accounts.")
        ma_df = df_with_negatives

        stmt = ma_df.groupby(["Group_Category", "MA Line"]).agg(
            Sales=("Amount", "sum"), Cost=("Cost", "sum"), GP=("Gross Profit", "sum")).reset_index()
        order = ma_view.statement_order()
        rows = []
        for cid in [c for c in CATEGORY_ORDER if c in CATEGORY_PRESETS]:
            part = stmt[stmt["Group_Category"] == cid]
            if part.empty:
                continue
            tgt = CATEGORY_PRESETS[cid]["threshold"]
            s, g = part["Sales"].sum(), part["GP"].sum()
            rows.append({"Heading": CATEGORY_LABELS[cid], "Line": "", "Sales": s, "Cost": part["Cost"].sum(),
                         "GP": g, "GP %": g / s * 100 if abs(s) >= 1 else None, "Target": tgt, "_head": True})
            known = [ln for c2, _, ln in order if c2 == cid]
            lines = known + sorted(set(part["MA Line"]) - set(known))
            for ln in lines:
                p = part[part["MA Line"] == ln]
                if p.empty:
                    continue
                ls, lg = p["Sales"].sum(), p["GP"].sum()
                rows.append({"Heading": "", "Line": ln, "Sales": ls, "Cost": p["Cost"].sum(), "GP": lg,
                             "GP %": lg / ls * 100 if abs(ls) >= 1 else None, "Target": tgt, "_head": False})
        st_tot_s, st_tot_g = ma_df["Amount"].sum(), ma_df["Gross Profit"].sum()
        rows.append({"Heading": "TOTAL", "Line": "", "Sales": st_tot_s, "Cost": ma_df["Cost"].sum(),
                     "GP": st_tot_g, "GP %": st_tot_g / st_tot_s * 100 if st_tot_s else None,
                     "Target": None, "_head": True})
        stmt_df = pd.DataFrame(rows)

        heads = stmt_df[stmt_df["_head"] & (stmt_df["Heading"] != "TOTAL")]
        below = heads[heads["GP %"] < heads["Target"]]
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Sales", f"R {st_tot_s / 1e6:,.1f}M")
        c2.metric("Gross Profit", f"R {st_tot_g / 1e6:,.1f}M")
        c3.metric("GP %", fmt_pct(st_tot_g / st_tot_s * 100) if st_tot_s else "—")
        c4.metric("Headings Below Target", f"{len(below)} of {len(heads)}")

        fig_ma = go.Figure()
        fig_ma.add_bar(x=heads["Heading"], y=heads["GP %"], name="Achieved GP %",
                       marker_color=["#1e8e3e" if a >= t else "#d93025" for a, t in zip(heads["GP %"], heads["Target"])],
                       text=[f"{v:.1f}%" for v in heads["GP %"]], textposition="outside")
        fig_ma.add_scatter(x=heads["Heading"], y=heads["Target"], mode="markers", name="Target",
                           marker={"symbol": "line-ew-open", "size": 40, "line": {"width": 3, "color": NAVY}})
        fig_ma.update_layout(title="GP % by Management Accounts Heading — green met target, red missed",
                             yaxis={"title": "GP %", "range": [min(0, heads["GP %"].min() * 1.15),
                                                          max(heads["GP %"].max(), heads["Target"].max()) * 1.15]},
                             legend={"orientation": "h", "y": -0.2})
        st.plotly_chart(fig_ma, use_container_width=True)

        disp = stmt_df.drop(columns="_head").copy()
        for col in ("Sales", "Cost", "GP"):
            disp[col] = disp[col].apply(fmt_zar)
        disp["GP %"] = disp["GP %"].apply(lambda v: fmt_pct(v) if pd.notna(v) else "—")
        disp["Target"] = disp["Target"].apply(lambda v: f"{v:.0f}%" if pd.notna(v) else "")

        def _stmt_style(row):
            src = stmt_df.loc[row.name]
            base = "font-weight:bold; background-color:#e8eef5" if src["_head"] else ""
            out = [base] * len(row)
            if pd.notna(src["GP %"]) and pd.notna(src["Target"]):
                colour = "#1e8e3e" if src["GP %"] >= src["Target"] else "#d93025"
                out[list(row.index).index("GP %")] = base + f"; color:{colour}"
            return out

        st.dataframe(disp.style.apply(_stmt_style, axis=1), use_container_width=True, hide_index=True,
                     height=min(38 * (len(disp) + 1), 700))
        st.download_button(
            "⬇️ Download management accounts statement",
            data=to_excel_bytes(stmt_df.drop(columns="_head")),
            file_name="Management Accounts View.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        if "Spares Class Source" in ma_df.columns:
            sp_lines = ma_df[ma_df["Spares Class Source"] != ""]
            if len(sp_lines):
                share = sp_lines.loc[sp_lines["Spares Class Source"] == "Sylvie", "Amount"].sum() / sp_lines["Amount"].sum()
                st.caption(f"Spares split: {share:.0%} of spares sales use Sylvie's own Critical / Maintenance / "
                           "General classes; the rest use keyword rules. Upload her SPARES report in the sidebar "
                           "to classify more items.")

        # ── Reconciliation against the management accounts workbook ──────────
        st.markdown("---")
        st.markdown("### Reconcile with the Management Accounts")
        ma_file = st.file_uploader("Upload Sylvie's Management Accounts workbook (.xlsx)", type=["xlsx"],
                                   key="ma_workbook")
        if ma_file is None:
            st.info("Upload the monthly Management Accounts workbook to compare her sales per line with the dashboard.")
        else:
            try:
                ma_lines = ma_view.parse_ma_workbook(ma_file.getvalue())
            except Exception as e:
                ma_lines = None
                st.error(f"Could not read the management accounts: {e}")
            if ma_lines is not None and not ma_lines.empty:
                months = sorted(ma_lines["Month"].unique())
                if "Period From" in ma_df.columns and ma_df["Period From"].notna().any():
                    p_from, p_to = ma_df["Period From"].min(), ma_df["Period To"].max()
                else:
                    p_from, p_to = ma_df["Date"].min(), ma_df["Date"].max()
                default_m = [m for m in months if pd.notna(p_from) and pd.notna(p_to)
                             and pd.Timestamp(p_from.year, p_from.month, 1) <= m <= pd.Timestamp(p_to.year, p_to.month, 1)]
                sel_m = st.multiselect("Months to compare", months, default=default_m or months[-1:],
                                       format_func=lambda m: pd.Timestamp(m).strftime("%b %Y"), key="ma_months")
                acc = ma_lines[ma_lines["Month"].isin(sel_m)].groupby(["Section", "Line"])["Sales"].sum()
                dash = ma_df.assign(Section=ma_df["Group_Category"].map(ma_view.SECTION_FOR_CAT)) \
                    .groupby(["Section", "MA Line"])["Amount"].sum()
                keys = [(sec, ln) for _, sec, ln in order]
                keys += [k for k in acc.index if k not in keys]
                keys += [k for k in dash.index if k not in keys]
                rec = pd.DataFrame([{"Section": s, "Line": ln, "Accounts": acc.get((s, ln), 0.0),
                                     "Dashboard": dash.get((s, ln), 0.0)} for s, ln in keys])
                rec = rec[(rec["Accounts"].abs() > 0.5) | (rec["Dashboard"].abs() > 0.5)]
                rec["Difference"] = rec["Dashboard"] - rec["Accounts"]

                a_tot, d_tot = rec["Accounts"].sum(), rec["Dashboard"].sum()
                c1, c2, c3 = st.columns(3)
                c1.metric("Accounts Sales", f"R {a_tot / 1e6:,.2f}M")
                c2.metric("Dashboard Sales", f"R {d_tot / 1e6:,.2f}M")
                c3.metric("Difference", f"R {(d_tot - a_tot) / 1e6:,.2f}M",
                          f"{(d_tot - a_tot) / a_tot * 100:+.2f}%" if a_tot else "", delta_color="off")

                sec_tot = rec.groupby("Section", sort=False)[["Accounts", "Dashboard", "Difference"]].sum().reset_index()
                sec_tot["Line"] = "Section total"
                rec_disp = pd.concat([rec, sec_tot], ignore_index=True)
                rec_disp["_order"] = rec_disp["Section"].map({s: i for i, s in enumerate(dict.fromkeys(rec["Section"]))})
                rec_disp["_sub"] = rec_disp["Line"].eq("Section total")
                rec_disp = rec_disp.sort_values(["_order", "_sub"], kind="stable").drop(columns=["_order"]).reset_index(drop=True)
                flags = rec_disp["Difference"].abs() > 50_000
                subs = rec_disp["_sub"]
                show = rec_disp.drop(columns="_sub").copy()
                for col in ("Accounts", "Dashboard", "Difference"):
                    show[col] = show[col].apply(fmt_zar)
                st.dataframe(
                    show.style.apply(lambda r: [("font-weight:bold; background-color:#e8eef5" if subs[r.name] else "")
                                                + ("; color:#d93025" if flags[r.name] and c == "Difference" else "")
                                                for c in r.index], axis=1),
                    use_container_width=True, hide_index=True, height=min(38 * (len(show) + 1), 700))
                st.caption(
                    "Differences over R50 000 are in red. Usual reasons: **(1)** the dashboard file covers different "
                    "months from those chosen — a single multi-month export can't be split by month, so upload one "
                    "export per month to compare months; **(2)** Sylvie's manual allocations, e.g. a deposit reversal "
                    "moved from Capital Equipment to Refurbishment; **(3)** Other Sales (canteen, management fees) "
                    "aren't in inventory sales; **(4)** spares she classes differently — upload her SPARES report "
                    "in the sidebar.")
                st.download_button(
                    "⬇️ Download reconciliation",
                    data=to_excel_bytes(rec_disp.drop(columns="_sub")),
                    file_name="Management Accounts Reconciliation.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

# ─── 2027 Pricing: biggest sellers per category and the price needed to hit target ──
with tab_price:
    st.subheader("2027 Pricing Review")
    st.caption("Ranks items by how much you sell, not by profit lost, so high-volume items where a small "
               "price change adds up are easy to spot. Prices are averages per unit from the selected period. "
               "Deposits are left out.")

    pr_src = df[~df["Is_Deposit"]] if "Is_Deposit" in df.columns else df
    pc1, pc2, pc3 = st.columns([2, 2, 1])
    pr_cats = ["All"] + [c for c in CATEGORY_ORDER if c in CATEGORY_PRESETS and c in set(pr_src["Group_Category"])]
    pr_cat = pc1.selectbox(
        "Category", pr_cats, key=f"pr_cat_{CATEGORY_SCHEME}",
        format_func=lambda c: "All categories" if c == "All" else CATEGORY_LABELS.get(c, str(c)),
    )
    rank_by = pc2.radio("Rank items by", ["Sales (R)", "Quantity sold", "Extra GP at target"],
                        horizontal=True, key="pr_rank")
    pr_top = pc3.number_input("Show top", 10, 500, 50, step=10, key="pr_top")
    pf1, pf2 = st.columns([1, 2])
    only_below = pf1.toggle("Only items below target", value=False, key="pr_only_below")
    uplift = pf2.slider("What if we raise prices by…", 0, 30, 5, step=1, format="%d%%", key="pr_uplift")

    if pr_cat != "All":
        pr_src = pr_src[pr_src["Group_Category"] == pr_cat]
    pr_src = pr_src[pr_src["Group_Category"].isin(list(CATEGORY_PRESETS))]

    # Customers we sell to, biggest first — pick one or more to review their prices
    pr_cust_opts = pr_src.groupby("Customer")["Amount"].sum().sort_values(ascending=False).index.tolist()
    pr_custs = st.multiselect(
        "Customers", pr_cust_opts, key="pr_cust", placeholder="All customers",
        help="Pick the customers to review. Prices, GP and increases are then worked out on what these "
             "customers paid. Leave empty for all customers.")
    if pr_custs:
        pr_src = pr_src[pr_src["Customer"].isin(pr_custs)]

    phase_cols = [f"Per Year · {n}-Yr Plan" for n in (1, 2, 3, 4)]

    def price_items(src):
        """One row per item with average price, cost, GP and the price needed for the target GP %."""
        it = src.groupby(["Item Code", "Item Description", "Group", "Group_Category"], as_index=False).agg(
            Lines=("Amount", "size"),
            Quantity=("Quantity", "sum"),
            Sales=("Amount", "sum"),
            Cost=("Cost", "sum"),
            GP=("Gross Profit", "sum"),
        )
        it = it[(it["Quantity"] > 0) & (it["Sales"] > 0)].copy()
        it["Category"]       = it["Group_Category"].map(CATEGORY_LABELS)
        it["GP %"]           = it["GP"] / it["Sales"] * 100
        it["Target GP %"]    = it["Group_Category"].map(lambda c: CATEGORY_PRESETS[c]["threshold"])
        it["Avg Price"]      = it["Sales"] / it["Quantity"]
        it["Avg Unit Cost"]  = it["Cost"] / it["Quantity"]
        # Price that would give exactly the target GP % on the current unit cost
        has_cost = it["Avg Unit Cost"] > 0
        it["Price for Target"] = (it["Avg Unit Cost"] / (1 - it["Target GP %"] / 100)).where(has_cost)
        it["Increase Needed %"] = ((it["Price for Target"] / it["Avg Price"] - 1) * 100).clip(lower=0)
        # Same end price reached in equal yearly steps (compounded) over 1–4 years
        for n, col in zip((1, 2, 3, 4), phase_cols):
            it[col] = ((1 + it["Increase Needed %"] / 100) ** (1 / n) - 1) * 100
        it["Extra GP at Target"] = ((it["Price for Target"] - it["Avg Price"]).clip(lower=0)
                                    * it["Quantity"]).fillna(0)
        it[f"Extra GP at +{uplift}%"] = it["Sales"] * uplift / 100
        it["Below Target"] = it["GP %"] < it["Target GP %"]
        return it

    if pr_src.empty:
        st.info("No items with a GP target in the current selection.")
    else:
        items = price_items(pr_src)
        if pr_custs:
            st.caption(f"Prices below are what **{', '.join(pr_custs[:3])}"
                       f"{f' and {len(pr_custs) - 3} more' if len(pr_custs) > 3 else ''}** paid. "
                       "The customer workbook further down works each customer out on their own.")
        if only_below:
            items = items[items["Below Target"]]

        sort_col = {"Sales (R)": "Sales", "Quantity sold": "Quantity",
                    "Extra GP at target": "Extra GP at Target"}[rank_by]
        items = items.sort_values(sort_col, ascending=False)
        items["Share of Sales %"] = items["Sales"] / items["Sales"].sum() * 100
        items["Cumulative Sales %"] = items["Share of Sales %"].cumsum()

        tot_sales, tot_gp = items["Sales"].sum(), items["GP"].sum()
        new_gp = tot_gp + tot_sales * uplift / 100
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Items", f"{len(items):,}".replace(",", " "),
                  f"{int(items['Below Target'].sum()):,} below target".replace(",", " "), delta_color="off")
        c2.metric("Sales", f"R {tot_sales / 1e6:,.1f}M", f"GP {tot_gp / tot_sales * 100:.1f}%" if tot_sales else "",
                  delta_color="off")
        c3.metric("Extra GP if All Below-Target Items Hit Target",
                  f"R {items['Extra GP at Target'].sum() / 1e6:,.2f}M")
        c4.metric(f"Extra GP at +{uplift}% on Everything", f"R {tot_sales * uplift / 100 / 1e6:,.2f}M",
                  f"GP {new_gp / (tot_sales * (1 + uplift / 100)) * 100:.1f}% after" if tot_sales else "",
                  delta_color="off")

        top_items = items.head(int(pr_top))
        fig_pr = go.Figure()
        fig_pr.add_bar(x=top_items["Item Code"].head(25), y=top_items[sort_col].head(25),
                       marker_color=[STEEL if b else NAVY for b in top_items["Below Target"].head(25)],
                       name=rank_by)
        fig_pr.update_layout(
            title=f"Top 25 by {rank_by} — light bars are below target",
            yaxis_title=rank_by, showlegend=False,
        )
        st.plotly_chart(fig_pr, use_container_width=True)

        show_cols = ["Item Code", "Item Description", "Group", "Category", "Lines", "Quantity", "Sales",
                     "Share of Sales %", "Cumulative Sales %", "GP %", "Target GP %", "Avg Price",
                     "Avg Unit Cost", "Price for Target", "Increase Needed %", *phase_cols[1:],
                     "Extra GP at Target", f"Extra GP at +{uplift}%"]
        if pr_cat != "All":
            show_cols.remove("Category")
        disp = top_items[show_cols].copy()
        for col in ("Sales", "Avg Price", "Avg Unit Cost", "Price for Target", "Extra GP at Target",
                    f"Extra GP at +{uplift}%"):
            disp[col] = disp[col].apply(lambda v: fmt_zar(v) if pd.notna(v) else "—")
        for col in ("Share of Sales %", "Cumulative Sales %", "GP %", "Increase Needed %", *phase_cols[1:]):
            disp[col] = disp[col].apply(lambda v: fmt_pct(v) if pd.notna(v) else "—")
        disp["Target GP %"] = disp["Target GP %"].apply(lambda v: f"{v:.0f}%")
        disp["Quantity"] = disp["Quantity"].apply(fmt_num)
        st.dataframe(
            disp.style.apply(
                lambda r: ["color:#d93025" if r.name in top_items.index[top_items["Below Target"]] and
                           c == "GP %" else "" for c in r.index], axis=1),
            use_container_width=True, hide_index=True, height=450,
            column_config={"Item Description": st.column_config.TextColumn(width="medium")},
        )
        st.caption("**Price for Target** = average unit cost ÷ (1 − target GP %). **Extra GP at Target** = the "
                   "increase per unit × quantity sold, at this period's volumes. Items with no cost show —. "
                   "**Per Year · 2/3/4-Yr Plan** = the same increase every year that reaches the target price after "
                   "2, 3 or 4 years (compounded; the 1-year plan is Increase Needed %). Assumes unit cost stays the "
                   "same — if costs rise, the yearly increase needs to be higher.")

        sheet = items[show_cols].copy()
        sheet["2027 New Price"] = None
        sheet["Notes"] = None
        scope = "All categories" if pr_cat == "All" else CATEGORY_LABELS.get(pr_cat, pr_cat)
        st.download_button(
            f"⬇️ Download 2027 pricing worksheet — {scope}",
            data=to_excel_bytes(sheet),
            file_name=f"2027 Pricing - {scope} ({CATEGORY_SCHEME}).xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        # ── Customer price review: one sheet per customer for price-increase letters ──
        st.divider()
        st.markdown("#### 👤 Customer Price Review")
        if not pr_custs:
            st.info("Pick one or more customers in **Customers** above to get a price review workbook: one "
                    "sheet per customer, with the items below target first and, underneath, the items where "
                    "we already achieve the GP target for that customer.")
        else:
            cust_rows, cust_parts = [], []
            for cname in pr_custs:
                cit = price_items(pr_src[pr_src["Customer"] == cname])
                if cit.empty:
                    continue
                cust_parts.append((cname, cit))
                c_sales = cit["Sales"].sum()
                cust_rows.append({
                    "Customer": cname,
                    "Items Sold": len(cit),
                    "Below Target": int(cit["Below Target"].sum()),
                    "On Target": int((~cit["Below Target"]).sum()),
                    "Sales": c_sales,
                    "GP %": cit["GP"].sum() / c_sales * 100 if c_sales else None,
                    "Extra GP at Target": cit["Extra GP at Target"].sum(),
                })
            if not cust_rows:
                st.info("None of the selected customers bought items with a GP target in this selection.")
            else:
                cdisp = pd.DataFrame(cust_rows)
                for col in ("Sales", "Extra GP at Target"):
                    cdisp[col] = cdisp[col].apply(fmt_zar)
                cdisp["GP %"] = cdisp["GP %"].apply(lambda v: fmt_pct(v) if pd.notna(v) else "—")
                st.dataframe(cdisp, use_container_width=True, hide_index=True,
                             height=min(420, 38 + 35 * len(cdisp)))
                st.download_button(
                    f"⬇️ Download customer price review — {len(cust_parts)} customer"
                    f"{'s' if len(cust_parts) != 1 else ''} (one sheet each)",
                    data=customer_pricing.build_workbook(cust_parts, scope),
                    file_name=(f"2027 Customer Price Review - "
                               f"{cust_parts[0][0] if len(cust_parts) == 1 else f'{len(cust_parts)} customers'}"
                               f" - {scope} ({CATEGORY_SCHEME}).xlsx").replace("/", "-"),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="pr_cust_dl",
                )
                st.caption("Each customer's sheet lists the items below target first (price for target, increase "
                           "needed and the 2-, 3- and 4-year plans), then a section underneath: **already achieving "
                           "the GP target for these products for this customer**.")
        # ── Suppliers of the below-target items (for supplier letters) ──
        st.divider()
        st.markdown("#### 🏭 Who We Buy These Items From")
        show_sup = st.toggle("Show suppliers for the items below target", value=False, key="pr_show_sup",
                             help="Uses the items below target in the current selection (category and filters above).")
        if show_sup:
            sup_file = st.file_uploader(
                "Supplier list from Sage (.xlsx / .xls / .csv)", type=["xlsx", "xls", "csv"], key="pr_sup_file",
                help="Any export with an Item Code column and a Supplier column, e.g. Supplier Purchases by Item, "
                     "a GRV listing or an item/supplier list. Optional columns: supplier code, date, unit cost, "
                     "quantity, total.")
            if sup_file is None:
                st.info("Upload a supplier list from Sage to see who supplies each item. It needs an **Item Code** "
                        "column and a **Supplier** column. Date, unit cost, quantity and value columns are used "
                        "if they're there. If an item has several suppliers, each one is shown.")
            else:
                try:
                    sup = suppliers.parse_supplier_file(sup_file.getvalue(), sup_file.name)
                except Exception as exc:
                    sup = None
                    st.error(f"Couldn't read the supplier list: {exc}")
                if sup is not None:
                    below = items[items["Below Target"]].copy()
                    below["Cost Needed at Current Price"] = (below["Avg Price"]
                                                             * (1 - below["Target GP %"] / 100)).where(
                                                                 below["Avg Unit Cost"] > 0)
                    below["Cost Reduction Needed %"] = ((1 - below["Cost Needed at Current Price"]
                                                         / below["Avg Unit Cost"]) * 100).clip(lower=0)
                    below["_key"] = suppliers.normalise_code(below["Item Code"])
                    linked = below.merge(sup.rename(columns={"Item Code": "_key"}), on="_key", how="left")
                    found = linked[linked["Supplier"].notna()]
                    missing_sup = below[~below["_key"].isin(set(sup["Item Code"]))]

                    s1, s2, s3 = st.columns(3)
                    s1.metric("Items Below Target", f"{len(below):,}".replace(",", " "))
                    s2.metric("With a Supplier", f"{below['_key'].isin(set(sup['Item Code'])).sum():,}".replace(",", " "))
                    s3.metric("Suppliers to Contact", f"{found['Supplier'].nunique():,}".replace(",", " "))

                    if found.empty:
                        st.warning("None of the below-target items are in the supplier list. Check that the item "
                                   "codes in the list are Sage item codes.")
                    else:
                        by_sup = found.groupby("Supplier", as_index=False).agg(
                            **({"Supplier Code": ("Supplier Code", "first")} if "Supplier Code" in found else {}),
                            Items=("Item Code", "nunique"),
                            Sales=("Sales", "sum"),
                            Cost=("Cost", "sum"),
                            GP=("GP", "sum"),
                            **{"Extra GP at Target": ("Extra GP at Target", "sum")},
                        )
                        by_sup["GP %"] = by_sup["GP"] / by_sup["Sales"] * 100
                        by_sup = by_sup.sort_values("Extra GP at Target", ascending=False)
                        disp_s = by_sup.drop(columns=["GP"]).copy()
                        disp_s = disp_s.rename(columns={"Items": "Items Below Target",
                                                        "Sales": "Our Sales of These Items",
                                                        "Cost": "Our Cost of These Items"})
                        for col in ("Our Sales of These Items", "Our Cost of These Items", "Extra GP at Target"):
                            disp_s[col] = disp_s[col].apply(fmt_zar)
                        disp_s["GP %"] = disp_s["GP %"].apply(fmt_pct)
                        st.markdown("**Suppliers, ranked by how much GP their below-target items cost us**")
                        st.dataframe(disp_s, use_container_width=True, hide_index=True,
                                     height=min(420, 38 + 35 * len(disp_s)))

                        pick = st.selectbox("Items for supplier", by_sup["Supplier"].tolist(), key="pr_sup_pick")
                        detail_cols = ["Item Code", "Item Description", "Quantity", "Avg Unit Cost",
                                       "Cost Needed at Current Price", "Cost Reduction Needed %", "Avg Price",
                                       "GP %", "Target GP %", "Price for Target", "Increase Needed %",
                                       "Extra GP at Target"]
                        extra = [c for c in ("Last Purchase", "Last Cost", "Qty Bought", "Value Bought")
                                 if c in found.columns]
                        detail = found[found["Supplier"] == pick].sort_values("Extra GP at Target", ascending=False)
                        disp_d = detail[detail_cols + extra].rename(columns={"Quantity": "Qty Sold"}).copy()
                        for col in ("Avg Unit Cost", "Cost Needed at Current Price", "Avg Price", "Price for Target",
                                    "Extra GP at Target", "Last Cost", "Value Bought"):
                            if col in disp_d:
                                disp_d[col] = disp_d[col].apply(lambda v: fmt_zar(v) if pd.notna(v) else "—")
                        for col in ("Cost Reduction Needed %", "GP %", "Increase Needed %"):
                            disp_d[col] = disp_d[col].apply(lambda v: fmt_pct(v) if pd.notna(v) else "—")
                        disp_d["Target GP %"] = disp_d["Target GP %"].apply(lambda v: f"{v:.0f}%")
                        disp_d["Qty Sold"] = disp_d["Qty Sold"].apply(fmt_num)
                        if "Qty Bought" in disp_d:
                            disp_d["Qty Bought"] = disp_d["Qty Bought"].apply(lambda v: fmt_num(v) if pd.notna(v) else "—")
                        if "Last Purchase" in disp_d:
                            disp_d["Last Purchase"] = pd.to_datetime(disp_d["Last Purchase"]).dt.strftime("%d %b %Y").fillna("—")
                        st.dataframe(disp_d, use_container_width=True, hide_index=True,
                                     column_config={"Item Description": st.column_config.TextColumn(width="medium")})
                        st.caption("**Cost Needed at Current Price** = the unit cost that would give the target GP % "
                                   "at today's selling price, i.e. what to ask the supplier for. **Cost Reduction "
                                   "Needed %** = how far the cost would have to come down. The alternative is the "
                                   "price increase on the right.")

                        # Workbook: summary + one sheet per supplier, ready for letters
                        letter_cols = ["Item Code", "Item Description", "Quantity", "Avg Unit Cost",
                                       "Cost Needed at Current Price", "Cost Reduction Needed %", "Avg Price",
                                       "GP %", "Target GP %", "Price for Target", "Increase Needed %",
                                       "Extra GP at Target"] + extra
                        buf = io.BytesIO()
                        used = set()
                        with pd.ExcelWriter(buf, engine="openpyxl") as xw:
                            by_sup.drop(columns=["GP"]).to_excel(xw, sheet_name=suppliers.safe_sheet_name("Summary", used),
                                                                 index=False)
                            for name in by_sup["Supplier"]:
                                part = found[found["Supplier"] == name].sort_values("Extra GP at Target",
                                                                                    ascending=False)
                                part[letter_cols].rename(columns={"Quantity": "Qty Sold"}).to_excel(
                                    xw, sheet_name=suppliers.safe_sheet_name(name, used), index=False)
                            if not missing_sup.empty:
                                missing_sup[["Item Code", "Item Description", "Group", "Quantity", "Sales",
                                             "Extra GP at Target"]].to_excel(
                                    xw, sheet_name=suppliers.safe_sheet_name("No Supplier Found", used), index=False)
                        st.download_button(
                            f"⬇️ Download supplier workbook — {scope} (one sheet per supplier)",
                            data=buf.getvalue(),
                            file_name=f"2027 Supplier Review - {scope} ({CATEGORY_SCHEME}).xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key="pr_sup_dl",
                        )

                    if not missing_sup.empty:
                        with st.expander(f"{len(missing_sup):,} below-target items not in the supplier list".replace(",", " ")):
                            st.dataframe(missing_sup[["Item Code", "Item Description", "Group", "Quantity", "Sales"]]
                                         .assign(Sales=lambda d: d["Sales"].apply(fmt_zar),
                                                 Quantity=lambda d: d["Quantity"].apply(fmt_num)),
                                         use_container_width=True, hide_index=True)

# ─── N/A Unclassified: lines with no Group Category ──────────────────────────
with tab_na:
    # Ignores the Group Category filter so N/A lines show even when deselected
    na_base = full_df.copy()
    if sel_customers:
        na_base = na_base[na_base["Customer"].isin(sel_customers)]
    if sel_years:
        na_base = na_base[na_base["Year"].isin(sel_years)]
    if exclude_negative:
        na_base = na_base[na_base["Gross Profit"] >= 0]
    na = na_base[na_base["Group_Category"] == "N/A"].copy()

    st.subheader("N/A — Lines Without a Group Category")
    st.caption("Uses the Customer, Year and negative-GP filters, but always shows N/A lines — "
               "even if N/A is deselected under Group Category.")

    if na.empty:
        st.success("Every line has a Group Category.")
    else:
        listed_groups = set(group_list["Group"])

        def _na_reason(g):
            if not g or g in ("nan", "None"):
                return "No group code on the line"
            if g in listed_groups:
                return "In Group List but not classified"
            return "Group code missing from Group List"

        na["Reason"] = na["Group"].apply(_na_reason)
        na_sales = na["Amount"].sum()
        na_gp    = na["Gross Profit"].sum()
        base_gp  = na_base["Gross Profit"].sum()

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("N/A Sales", f"R {na_sales / 1e6:,.1f}M")
        c2.metric("N/A Gross Profit", f"R {na_gp / 1e6:,.1f}M",
                  f"{(na_gp / base_gp * 100) if base_gp else 0:.2f}% of total GP", delta_color="off")
        c3.metric("N/A GP %", fmt_pct(na_gp / na_sales * 100) if na_sales else "—")
        c4.metric("Group Codes to Classify", f"{na['Group'].nunique():,}")

        # ── Why lines are N/A ────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("### Why These Lines Are N/A")
        reasons = na.groupby("Reason", as_index=False).agg(
            Groups=("Group", "nunique"),
            Lines=("Amount", "size"),
            Sales=("Amount", "sum"),
            GP=("Gross Profit", "sum"),
        ).sort_values("GP", ascending=False)
        reasons_disp = reasons.copy()
        for col in ("Sales", "GP"):
            reasons_disp[col] = reasons_disp[col].apply(fmt_zar)
        st.dataframe(reasons_disp, use_container_width=True, hide_index=True)
        st.caption(
            "**Missing from Group List** — add the code to the Group List with a Type (category number).  \n"
            "**Not classified** — the code is in the Group List but its Type is blank or NIL.  \n"
            "**No group code** — the item has no group in Sage; fix the item master."
        )

        # ── By group code ────────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("### N/A Gross Profit by Group Code")
        by_grp = na.groupby(["Group", "Reason"], as_index=False, dropna=False).agg(
            Lines=("Amount", "size"),
            Sales=("Amount", "sum"),
            Cost=("Cost", "sum"),
            GP=("Gross Profit", "sum"),
        ).sort_values("GP", ascending=False)
        desc = group_list.drop_duplicates("Group").set_index("Group")["Description"]
        by_grp.insert(1, "Description", by_grp["Group"].map(desc))
        by_grp["GP %"]            = (by_grp["GP"] / by_grp["Sales"] * 100).where(by_grp["Sales"] != 0)
        by_grp["Share of N/A GP %"] = by_grp["GP"] / na_gp * 100 if na_gp else 0

        top_grp = by_grp.head(15).copy()
        top_grp["Label"] = top_grp["Group"].replace("", "(blank)")
        fig_na = px.bar(top_grp, x="GP", y="Label", orientation="h", color="Reason",
                        title="Top 15 N/A Group Codes by Gross Profit",
                        color_discrete_sequence=[NAVY, STEEL, SLATE],
                        labels={"GP": "Gross Profit (R)", "Label": ""})
        fig_na.update_layout(yaxis={"categoryorder": "total ascending"}, legend_title="")
        st.plotly_chart(fig_na, use_container_width=True)

        grp_disp = by_grp.copy()
        grp_disp["Group"] = grp_disp["Group"].replace("", "(blank)")
        for col in ("Sales", "Cost", "GP"):
            grp_disp[col] = grp_disp[col].apply(fmt_zar)
        for col in ("GP %", "Share of N/A GP %"):
            grp_disp[col] = grp_disp[col].apply(lambda v: fmt_pct(v) if pd.notna(v) else "")
        st.dataframe(grp_disp, use_container_width=True, hide_index=True, height=350)

        # Same layout as the Group List so Type can be filled in and sent back
        to_classify = by_grp[["Group", "Description"]].assign(Type="", Group_Category="")
        to_classify = to_classify.join(by_grp[["Lines", "Sales", "GP"]])
        to_classify = to_classify[to_classify["Group"] != ""]
        st.download_button(
            "⬇️ Download N/A groups to classify",
            data=to_excel_bytes(to_classify),
            file_name="N-A Groups to Classify.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            help="Fill in the Type column (category number), then add these rows to the Group List.",
        )

        # ── Top items ────────────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("### Top 20 N/A Items by Gross Profit")
        na_items = na.groupby(["Item Code", "Item Description", "Group"], as_index=False).agg(
            Lines=("Amount", "size"),
            Sales=("Amount", "sum"),
            Cost=("Cost", "sum"),
            GP=("Gross Profit", "sum"),
        ).sort_values("GP", ascending=False).head(20)
        na_items["Share of N/A GP %"] = na_items["GP"] / na_gp * 100 if na_gp else 0
        items_disp = na_items.copy()
        for col in ("Sales", "Cost", "GP"):
            items_disp[col] = items_disp[col].apply(fmt_zar)
        items_disp["Share of N/A GP %"] = items_disp["Share of N/A GP %"].apply(fmt_pct)
        st.dataframe(items_disp, use_container_width=True, hide_index=True)

        with st.expander(f"View all {len(na):,} N/A lines".replace(",", " ")):
            st.dataframe(
                na[["Customer", "Item Code", "Item Description", "Date", "Group", "Reason",
                    "Quantity", "Amount", "Cost", "Gross Profit", "Gross Profit %"]]
                .sort_values("Gross Profit", ascending=False),
                use_container_width=True, hide_index=True,
            )
        st.download_button(
            "⬇️ Download all N/A lines",
            data=to_excel_bytes(na),
            file_name="N-A Lines.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# ─── Deposits: category 8, kept apart from product sales ─────────────────────
with tab_dep:
    st.subheader("Deposits — Capital Equipment")
    if exclude_deposits:
        st.info("Deposits are excluded from the whole dashboard. Switch off **Exclude deposits** "
                "in the sidebar to see them here.")

    # Ignores the Group Category and negative-GP filters: deposits are invoiced and later
    # reversed with credit notes, so both sides are needed to see the net amount.
    dep_base = full_df.copy()
    if sel_customers:
        dep_base = dep_base[dep_base["Customer"].isin(sel_customers)]
    if sel_years:
        dep_base = dep_base[dep_base["Year"].isin(sel_years)]
    dep = dep_base[dep_base["Is_Deposit"]]

    # Headline comparison counts lines the same way the rest of the dashboard does
    head_base = dep_base[dep_base["Gross Profit"] >= 0] if exclude_negative else dep_base
    non_dep   = head_base[~head_base["Is_Deposit"]]

    if dep.empty:
        if not exclude_deposits:
            st.info("No deposit lines in the current selection.")
    else:
        st.caption("Deposits carry no cost, so every deposit is 100% gross profit. Each deposit is "
                   "invoiced, then reversed with a credit note when the machine is invoiced — Sage "
                   "shows those credit notes at 0% GP, which is why averaged GP % looks lower.")
        invoiced = dep.loc[dep["Amount"] > 0, "Amount"].sum()
        reversed_ = dep.loc[dep["Amount"] < 0, "Amount"].sum()
        net_dep  = invoiced + reversed_

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Deposits Invoiced", f"R {invoiced / 1e6:,.1f}M",
                  f"{(dep['Amount'] > 0).sum():,} lines", delta_color="off")
        c2.metric("Reversed (Credit Notes)", f"R {reversed_ / 1e6:,.1f}M",
                  f"{(dep['Amount'] < 0).sum():,} lines", delta_color="off")
        c3.metric("Net Deposits", f"R {net_dep / 1e6:,.1f}M")
        c4.metric("Deposit Cost", fmt_zar(dep["Cost"].sum()))

        all_sales, all_gp = head_base["Amount"].sum(), head_base["Gross Profit"].sum()
        nd_sales, nd_gp   = non_dep["Amount"].sum(), non_dep["Gross Profit"].sum()
        all_pct = (all_gp / all_sales * 100) if all_sales else 0
        nd_pct  = (nd_gp / nd_sales * 100) if nd_sales else 0
        counted = head_base.loc[head_base["Is_Deposit"], "Gross Profit"].sum()

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Deposit GP Counted in Totals", f"R {counted / 1e6:,.1f}M")
        c2.metric("Share of Total GP", fmt_pct(counted / all_gp * 100) if all_gp else "—")
        c3.metric("GP % Including Deposits", fmt_pct(all_pct))
        c4.metric("GP % Excluding Deposits", fmt_pct(nd_pct), f"{nd_pct - all_pct:+.2f} pp", delta_color="off")
        if exclude_negative and reversed_ < 0:
            st.warning(f"**Exclude negative Gross Profit** is on, so the {fmt_zar(-reversed_)} of credit notes "
                       f"are dropped and the dashboard counts deposits at {fmt_zar(invoiced)} instead of the "
                       f"net {fmt_zar(net_dep)}.")

        st.markdown("---")
        col_left, col_right = st.columns(2)
        with col_left:
            dep_cust = dep.groupby("Customer", as_index=False).agg(
                Lines=("Amount", "size"), Deposits=("Amount", "sum")
            ).sort_values("Deposits", ascending=False)
            fig_dc = px.bar(dep_cust.head(15), x="Deposits", y="Customer", orientation="h",
                            title="Net Deposits by Customer", color_discrete_sequence=[NAVY])
            fig_dc.update_layout(yaxis={"categoryorder": "total ascending"}, xaxis_title="Deposits (R)")
            st.plotly_chart(fig_dc, use_container_width=True)
        with col_right:
            dep_month = (dep.dropna(subset=["Date"])
                            .assign(Month=lambda d: d["Date"].dt.to_period("M").dt.to_timestamp())
                            .groupby("Month", as_index=False)["Amount"].sum())
            fig_dm = px.bar(dep_month, x="Month", y="Amount", title="Net Deposits by Month",
                            color_discrete_sequence=[NAVY_LIGHT], labels={"Amount": "Deposits (R)"})
            st.plotly_chart(fig_dm, use_container_width=True)

        st.markdown("#### Deposit Lines")
        dep_cols = [c for c in ["Customer", "Item Code", "Item Description", "Date", "Group",
                                "Invoice", "Quantity", "Amount", "Cost", "Gross Profit"] if c in dep.columns]
        st.dataframe(dep[dep_cols].sort_values("Amount", ascending=False),
                     use_container_width=True, hide_index=True)
        st.download_button(
            "⬇️ Download deposit lines",
            data=to_excel_bytes(dep[dep_cols]),
            file_name="Deposits.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# ─── Tab 2: Low Gross Profit Analysis ────────────────────────────────────────
with tab2:
    low = df[df["Gross Profit %"] < gp_threshold].copy()

    st.subheader(f"Items Below {gp_threshold}% Gross Profit  ({len(low):,} items)")

    if low.empty:
        st.success("No items below the Gross Profit threshold.")
    else:
        c1, c2, c3 = st.columns(3)
        c1.metric("Sales (Low GP Items)", fmt_zar(low["Amount"].sum()))
        c2.metric("Gross Profit (Low GP Items)", fmt_zar(low["Gross Profit"].sum()))
        c3.metric("Avg Gross Profit %", fmt_pct(low["Gross Profit %"].mean()))

        st.markdown("#### By Group Category")
        cat_summary = low.groupby("Group_Category").agg(
            Items=("Item Code", "count"),
            Sales=("Amount", "sum"),
            GP=("Gross Profit", "sum"),
        ).reset_index()
        cat_summary["Avg Gross Profit %"] = (cat_summary["GP"] / cat_summary["Sales"] * 100).round(2)
        cat_summary["Category"] = cat_summary["Group_Category"].map(CATEGORY_LABELS).fillna("N/A")
        st.dataframe(cat_summary[["Category", "Items", "Sales", "GP", "Avg Gross Profit %"]],
                     use_container_width=True)

        col1, col2 = st.columns(2)
        with col1:
            fig = px.bar(cat_summary, x="Category", y="Items",
                         title="Low Gross Profit Item Count by Category",
                         color_discrete_sequence=[STEEL])
            st.plotly_chart(fig, use_container_width=True)

        with col2:
            top_low = low.nsmallest(15, "Gross Profit %")[["Item Code", "Item Description", "Amount", "Gross Profit %"]]
            fig2 = px.bar(top_low, x="Gross Profit %", y="Item Description", orientation="h",
                          title="Top 15 Lowest Gross Profit Items",
                          color="Gross Profit %", color_continuous_scale="Blues")
            fig2.update_layout(yaxis={"categoryorder": "total ascending"})
            st.plotly_chart(fig2, use_container_width=True)

        with st.expander("View all low gross profit items"):
            st.write(f"**{len(low):,} items**")
            st.dataframe(
                low[["Customer", "Item Code", "Item Description", "Group",
                     "Amount", "Cost", "Gross Profit", "Gross Profit %", "Markup %"]]
                .sort_values("Customer"),
                use_container_width=True,
                column_config={"Item Description": st.column_config.TextColumn(width="small")},
            )

# ─── Tab 3: Profit Lost ───────────────────────────────────────────────────────
with tab3:
    st.subheader(f"Profit Lost — Items Below {gp_threshold}% Gross Profit Target")
    st.caption(
        "Profit Lost = the additional gross profit that *would have been earned* "
        "if each below-threshold item had been sold at exactly the GP target."
    )

    low_pl = df[df["Gross Profit %"] < gp_threshold].copy()
    low_pl["Target GP"] = (gp_threshold / 100 * low_pl["Amount"]).round(2)
    low_pl["Profit Lost"] = (low_pl["Target GP"] - low_pl["Gross Profit"]).round(2)

    total_lost   = low_pl["Profit Lost"].sum()
    total_actual = low_pl["Gross Profit"].sum()
    total_sales  = low_pl["Amount"].sum()
    total_target = low_pl["Target GP"].sum()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Sales (below-threshold items)", fmt_zar(total_sales))
    c2.metric("Actual Gross Profit Earned",          fmt_zar(total_actual))
    c3.metric(f"Target Gross Profit @ {gp_threshold}%", fmt_zar(total_target))
    c4.metric("Total Profit Lost",                   fmt_zar(total_lost))

    # ── Reconciliation (only shown when negatives are excluded) ──────────────
    if exclude_negative:
        st.markdown("---")
        st.markdown("#### Reconciliation — Impact of Removing Negative Gross Profit Items")
        st.caption("Shows what changed when negative GP items were excluded from the analysis.")

        # Below-threshold items BEFORE negative exclusion
        low_pl_before = df_with_negatives[df_with_negatives["Gross Profit %"] < gp_threshold].copy()
        low_pl_before["Target GP"]   = (gp_threshold / 100 * low_pl_before["Amount"]).round(2)
        low_pl_before["Profit Lost"] = (low_pl_before["Target GP"] - low_pl_before["Gross Profit"]).round(2)

        # The negative GP items that were removed
        neg_removed = low_pl_before[low_pl_before["Gross Profit"] < 0]

        pl_before   = low_pl_before["Profit Lost"].sum()
        pl_removed  = neg_removed["Profit Lost"].sum()
        pl_after    = total_lost  # already calculated from df (negatives excluded)

        recon = pd.DataFrame({
            "":       ["Sales (R)", "Cost (R)", "Gross Profit (R)", "Profit Lost (R)"],
            "Before (incl. negatives)": [
                low_pl_before["Amount"].sum(),
                low_pl_before["Cost"].sum(),
                low_pl_before["Gross Profit"].sum(),
                pl_before,
            ],
            "Negatives Removed": [
                neg_removed["Amount"].sum(),
                neg_removed["Cost"].sum(),
                neg_removed["Gross Profit"].sum(),
                pl_removed,
            ],
            "After (excl. negatives)": [
                low_pl["Amount"].sum(),
                low_pl["Cost"].sum(),
                low_pl["Gross Profit"].sum(),
                pl_after,
            ],
        })

        st.dataframe(
            recon.style.format({
                "Before (incl. negatives)": _space_fmt,
                "Negatives Removed":        _space_fmt,
                "After (excl. negatives)":  _space_fmt,
            }),
            use_container_width=True,
            hide_index=True,
        )

        import streamlit.components.v1 as components
        components.html("""
        <button onclick="
            const tabs = window.parent.document.querySelectorAll('button[role=tab]');
            for (let t of tabs) {
                if (t.innerText.includes('Negative')) { t.click(); window.parent.scrollTo(0,0); break; }
            }
        " style="
            background-color: #1c3d6b;
            color: white;
            border: none;
            padding: 10px 24px;
            font-size: 15px;
            font-weight: 600;
            border-radius: 6px;
            cursor: pointer;
            margin-top: 4px;
            letter-spacing: 0.5px;
        ">➖ View Negative Amounts</button>
        """, height=60)

    st.markdown("---")

    col1, col2 = st.columns(2)

    with col1:
        lost_by_cat = low_pl.groupby("Group_Category").agg(
            Profit_Lost=("Profit Lost", "sum"),
            Items=("Item Code", "count"),
        ).reset_index()
        lost_by_cat["Category"] = lost_by_cat["Group_Category"].map(CATEGORY_LABELS).fillna("N/A")
        fig = px.bar(lost_by_cat, x="Category", y="Profit_Lost",
                     title="Profit Lost by Group Category",
                     labels={"Profit_Lost": "Profit Lost (R)"},
                     color_discrete_sequence=[NAVY])
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        lost_by_cust = low_pl.groupby("Customer").agg(
            Profit_Lost=("Profit Lost", "sum"),
        ).nlargest(10, "Profit_Lost").reset_index()
        fig2 = px.bar(lost_by_cust, x="Profit_Lost", y="Customer", orientation="h",
                      title="Top 10 Customers — Most Profit Lost",
                      labels={"Profit_Lost": "Profit Lost (R)"},
                      color_discrete_sequence=[STEEL])
        fig2.update_layout(yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown("#### Item-Level Profit Lost Detail")
    item_lost = low_pl.groupby(["Item Code", "Item Description", "Group"]).agg(
        Sales=("Amount", "sum"),
        Actual_GP=("Gross Profit", "sum"),
        Target_GP=("Target GP", "sum"),
        Profit_Lost=("Profit Lost", "sum"),
        Avg_GP_Pct=("Gross Profit %", "mean"),
        Transactions=("Item Code", "count"),
    ).reset_index().sort_values("Profit_Lost", ascending=False)
    item_lost["Avg_GP_Pct"] = item_lost["Avg_GP_Pct"].round(2)
    item_lost.columns = ["Item Code", "Item Description", "Group",
                         "Sales (R)", "Actual GP (R)", "Target GP (R)",
                         "Profit Lost (R)", "Avg GP %", "Transactions"]
    num_fmt = {c: _space_fmt for c in item_lost.columns if c in NUM_COLS + PCT_COLS}
    st.dataframe(item_lost.style.format(num_fmt), use_container_width=True, height=450,
                 column_config={"Item Description": st.column_config.TextColumn(width="small")})

    item_lost["Notes"] = ""
    pl_filters = build_filter_summary(
        "Profit Lost Detail", sel_years, sel_customers, sel_categories, gp_threshold, exclude_negative
    )
    dl1, dl2, _ = st.columns([1, 1, 4])
    with dl1:
        st.download_button("⬇️ Download Excel",
                           data=to_excel_with_header(item_lost, "Profit Lost Detail", pl_filters),
                           file_name="profit_lost.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with dl2:
        st.download_button("⬇️ Download CSV", data=item_lost.to_csv(index=False).encode(),
                           file_name="profit_lost.csv", mime="text/csv")

    st.markdown("---")
    st.markdown("### 🎯 Action Plan — Items Making Up 80% of Profit Loss")
    st.caption("Fix these items first. Address their pricing and you recover 80% of the total profit loss.")

    # Build pareto directly from raw low_pl data
    pareto = low_pl.groupby(["Item Code", "Item Description", "Group"]).agg(
        Profit_Lost=("Profit Lost", "sum"),
        Sales=("Amount", "sum"),
        Avg_GP_Pct=("Gross Profit %", "mean"),
        Transactions=("Item Code", "count"),
    ).reset_index().sort_values("Profit_Lost", ascending=False)

    total_lost = pareto["Profit_Lost"].sum()
    pareto["Cumulative %"] = (pareto["Profit_Lost"].cumsum() / total_lost * 100).round(1)
    pareto["% of Total Loss"] = (pareto["Profit_Lost"] / total_lost * 100).round(1)

    # Keep only items up to and including the one that crosses 80%
    cutoff = pareto[pareto["Cumulative %"] <= 80]
    if len(cutoff) < len(pareto):
        cutoff = pareto.iloc[:len(cutoff) + 1]

    cutoff = cutoff.reset_index(drop=True)
    cutoff.index += 1
    cutoff.index.name = "Priority"

    st.metric("Items to action", f"{len(cutoff)} of {len(pareto)}",
              f"recovering {cutoff['Profit_Lost'].sum() / total_lost * 100:.1f}% of total profit loss")

    action_display = cutoff[["Item Code", "Item Description", "Group",
                              "Transactions", "Sales", "Avg_GP_Pct",
                              "Profit_Lost", "% of Total Loss", "Cumulative %"]].copy()
    action_display.columns = ["Item Code", "Item Description", "Group",
                               "Transactions", "Sales (R)", "Avg GP %",
                               "Profit Lost (R)", "% of Total Loss", "Cumulative %"]

    st.dataframe(
        action_display.style.format({
            "Sales (R)": _space_fmt,
            "Profit Lost (R)": _space_fmt,
            "Avg GP %": lambda v: f"{v:.2f}%",
            "% of Total Loss": lambda v: f"{v:.1f}%",
            "Cumulative %": lambda v: f"{v:.1f}%",
        }),
        use_container_width=True,
        column_config={"Item Description": st.column_config.TextColumn(width="small")},
    )

    action_display["Notes"] = ""
    ap_filters = build_filter_summary(
        "Action Plan", sel_years, sel_customers, sel_categories, gp_threshold, exclude_negative
    )
    st.download_button(
        "⬇️ Download Action Plan",
        data=to_excel_with_header(action_display, "Action Plan", ap_filters),
        file_name="action_plan.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ─── Tab 4: GP by Customer ────────────────────────────────────────────────────
with tab4:
    st.subheader("Gross Profit by Customer")
    all_customers = sorted(df["Customer"].dropna().unique())
    sel_cust = st.selectbox("Select Customer", all_customers)

    cust_df = df[df["Customer"] == sel_cust]
    cust_low = cust_df[cust_df["Gross Profit %"] < gp_threshold]

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Sales", fmt_zar(cust_df["Amount"].sum()))
    c2.metric("Gross Profit", fmt_zar(cust_df["Gross Profit"].sum()))
    c3.metric("Avg Gross Profit %", fmt_pct(cust_df["Gross Profit %"].mean()))
    c4.metric("Low GP Items", f"{len(cust_low):,}")

    col1, col2 = st.columns(2)
    with col1:
        grp = cust_df.groupby("Group").agg(Sales=("Amount", "sum"), GP=("Gross Profit", "sum")).reset_index()
        grp["Gross Profit %"] = (grp["GP"] / grp["Sales"] * 100).round(2)
        fig = px.bar(grp.nlargest(10, "Sales"), x="Sales", y="Group", orientation="h",
                     title="Top 10 Groups by Sales", color_discrete_sequence=[NAVY])
        fig.update_layout(yaxis={"categoryorder": "total ascending"}, xaxis_title="Sales (R)")
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        if not cust_low.empty:
            fig2 = px.scatter(cust_low, x="Amount", y="Gross Profit %",
                              hover_data=["Item Code", "Item Description"],
                              title=f"Low Gross Profit Items — {sel_cust}",
                              color_discrete_sequence=[STEEL])
            fig2.add_hline(y=gp_threshold, line_dash="dash", line_color="gray",
                           annotation_text=f"{gp_threshold}% threshold")
            fig2.update_layout(xaxis_title="Sales (R)", yaxis_title="Gross Profit %")
            st.plotly_chart(fig2, use_container_width=True)
        else:
            st.success("No low gross profit items for this customer.")

    st.markdown(f"#### Items Below {gp_threshold}% Gross Profit")
    st.dataframe(cust_low[["Item Code", "Item Description", "Group", "Group_Category",
                            "Quantity", "Amount", "Cost", "Gross Profit", "Gross Profit %"]],
                 use_container_width=True)

# ─── Tab 5: Item GP by Customer ──────────────────────────────────────────────
with tab5:
    st.subheader("Item Gross Profit % Across Customers")
    st.caption(
        "Shows the same inventory item sold to different customers at different GP%. "
        "Large variance between customers on the same item may indicate contract pricing opportunities."
    )

    # Build pivot: Item → Customer → avg GP%
    item_cust = df.groupby(["Item Code", "Item Description", "Customer"]).agg(
        Sales=("Amount", "sum"),
        GP=("Gross Profit", "sum"),
        GP_Pct=("Gross Profit %", "mean"),
        Qty=("Quantity", "sum"),
    ).reset_index()
    item_cust["GP_Pct"] = item_cust["GP_Pct"].round(2)

    # Filter to items sold to more than one customer (most interesting)
    col_a, col_b = st.columns([2, 2])
    with col_a:
        min_customers = st.slider("Min. number of customers per item", 1, 10, 2, key="min_cust_item")
    with col_b:
        search_item = st.text_input("Search item code or description", key="item_search")

    multi_cust_items = (
        item_cust.groupby("Item Code")["Customer"].nunique()
        .reset_index()
        .rename(columns={"Customer": "Num Customers"})
    )
    multi_cust_items = multi_cust_items[multi_cust_items["Num Customers"] >= min_customers]
    item_cust_filtered = item_cust[item_cust["Item Code"].isin(multi_cust_items["Item Code"])]

    if search_item:
        mask = (
            item_cust_filtered["Item Code"].str.contains(search_item, case=False, na=False) |
            item_cust_filtered["Item Description"].str.contains(search_item, case=False, na=False)
        )
        item_cust_filtered = item_cust_filtered[mask]

    st.markdown(f"**{item_cust_filtered['Item Code'].nunique():,} items** sold to {min_customers}+ customers")

    # Summary variance table
    variance = item_cust_filtered.groupby(["Item Code", "Item Description"]).agg(
        Customers=("Customer", "nunique"),
        Min_GP_Pct=("GP_Pct", "min"),
        Max_GP_Pct=("GP_Pct", "max"),
        Avg_GP_Pct=("GP_Pct", "mean"),
        Total_Sales=("Sales", "sum"),
    ).reset_index()
    variance["GP Variance"] = (variance["Max_GP_Pct"] - variance["Min_GP_Pct"]).round(2)
    variance = variance.sort_values("GP Variance", ascending=False)
    variance[["Min_GP_Pct", "Max_GP_Pct", "Avg_GP_Pct"]] = variance[
        ["Min_GP_Pct", "Max_GP_Pct", "Avg_GP_Pct"]].round(2)
    variance.columns = ["Item Code", "Item Description", "# Customers",
                        "Min GP %", "Max GP %", "Avg GP %", "Total Sales (R)", "GP Variance (pp)"]

    st.markdown("#### GP% Variance by Item (sorted by highest variance)")
    st.dataframe(variance, use_container_width=True, height=300,
                 column_config={"Item Description": st.column_config.TextColumn(width="small")})

    st.markdown("#### Customer-Level Detail for Selected Item")
    item_choices = sorted(item_cust_filtered["Item Code"].unique())
    if item_choices:
        sel_item = st.selectbox("Select Item Code", item_choices, key="sel_item_code")
        item_detail = item_cust_filtered[item_cust_filtered["Item Code"] == sel_item].sort_values("GP_Pct")
        item_name = item_detail["Item Description"].iloc[0] if len(item_detail) else sel_item

        st.markdown(f"**{sel_item} — {item_name}**")
        col1, col2 = st.columns(2)
        with col1:
            fig = px.bar(item_detail, x="Customer", y="GP_Pct",
                         title=f"GP% per Customer — {sel_item}",
                         labels={"GP_Pct": "Gross Profit %", "Customer": ""},
                         color="GP_Pct", color_continuous_scale=["#6b93c4", "#1c3d6b"])
            fig.add_hline(y=gp_threshold, line_dash="dash", line_color=SLATE,
                          annotation_text=f"Target {gp_threshold}%")
            fig.update_layout(xaxis_tickangle=-35)
            st.plotly_chart(fig, use_container_width=True)

        with col2:
            fig2 = px.bar(item_detail, x="Customer", y="Sales",
                          title=f"Sales (R) per Customer — {sel_item}",
                          labels={"Sales": "Sales (R)", "Customer": ""},
                          color_discrete_sequence=[NAVY_LIGHT])
            fig2.update_layout(xaxis_tickangle=-35)
            st.plotly_chart(fig2, use_container_width=True)

        st.dataframe(
            item_detail[["Customer", "Qty", "Sales", "GP", "GP_Pct"]].rename(
                columns={"Qty": "Quantity", "GP": "Gross Profit (R)", "GP_Pct": "Gross Profit %"}),
            use_container_width=True,
        )
    else:
        st.info("No items match the current filters.")

# ─── Tab 6: By Year ───────────────────────────────────────────────────────────
with tab6:
    st.subheader("Year-over-Year Gross Profit Analysis")

    yearly = df.groupby("Year").agg(
        Sales=("Amount", "sum"),
        GP=("Gross Profit", "sum"),
        Items=("Item Code", "count"),
        Low_GP=("Gross Profit %", lambda x: (x < gp_threshold).sum()),
    ).reset_index()
    yearly["Gross Profit %"] = (yearly["GP"] / yearly["Sales"] * 100).round(2)
    yearly["Low GP %"] = (yearly["Low_GP"] / yearly["Items"] * 100).round(2)

    c1, c2, c3 = st.columns(3)
    if len(yearly) >= 2:
        latest = yearly.iloc[-1]
        prev = yearly.iloc[-2]
        sales_chg = (latest["Sales"] - prev["Sales"]) / prev["Sales"] * 100
        gp_chg = (latest["GP"] - prev["GP"]) / prev["GP"] * 100
        c1.metric("Latest Year Sales", fmt_zar(latest["Sales"]), f"{sales_chg:+.2f}% vs prior")
        c2.metric("Latest Year Gross Profit", fmt_zar(latest["GP"]), f"{gp_chg:+.2f}% vs prior")
        c3.metric("Latest Gross Profit %", fmt_pct(latest["Gross Profit %"]))

    col1, col2 = st.columns(2)
    with col1:
        fig = go.Figure()
        fig.add_trace(go.Bar(x=yearly["Year"], y=yearly["Sales"], name="Sales", marker_color=NAVY))
        fig.add_trace(go.Bar(x=yearly["Year"], y=yearly["GP"], name="Gross Profit", marker_color=NAVY_LIGHT))
        fig.update_layout(barmode="group", title="Sales & Gross Profit by Year",
                          xaxis_title="Year", yaxis_title="Amount (R)")
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        fig2 = go.Figure()
        fig2.add_trace(go.Scatter(x=yearly["Year"], y=yearly["Gross Profit %"],
                                  mode="lines+markers", name="Gross Profit %", line=dict(color=NAVY)))
        fig2.add_trace(go.Scatter(x=yearly["Year"], y=yearly["Low GP %"],
                                  mode="lines+markers", name="Low GP Items %", line=dict(color=STEEL, dash="dash")))
        fig2.add_hline(y=gp_threshold, line_dash="dot", line_color="gray",
                       annotation_text=f"{gp_threshold}% threshold")
        fig2.update_layout(title="Gross Profit % Trends", xaxis_title="Year", yaxis_title="%")
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown("#### Year Summary Table")
    st.dataframe(yearly.rename(columns={"GP": "Gross Profit", "Low_GP": "Low GP Items"}),
                 use_container_width=True)

    st.markdown(f"#### Items Below {gp_threshold}% Gross Profit per Year")
    low_by_year = df[df["Gross Profit %"] < gp_threshold].groupby("Year").agg(
        Count=("Item Code", "count"),
        Sales=("Amount", "sum"),
        Avg_GP=("Gross Profit %", "mean"),
    ).reset_index()
    fig3 = px.bar(low_by_year, x="Year", y="Count",
                  title="Low Gross Profit Item Count by Year",
                  color_discrete_sequence=[STEEL])
    st.plotly_chart(fig3, use_container_width=True)

# ─── Tab 7: Raw Data ──────────────────────────────────────────────────────────
with tab7:
    st.subheader("Raw Filtered Data")
    st.write(f"**{len(df):,} rows** matching current filters")

    export_cols = ["Customer", "Item Code", "Item Description", "Date", "Year",
                   "Group", "Description", "Group_Category",
                   "Quantity", "Amount", "Cost", "Gross Profit", "Gross Profit %", "Markup %"]
    export_df = df[[c for c in export_cols if c in df.columns]]

    st.dataframe(export_df, use_container_width=True, height=500)

    export_df = export_df.copy()
    export_df["Notes"] = ""
    raw_filters = build_filter_summary(
        "Raw Data", sel_years, sel_customers, sel_categories, gp_threshold, exclude_negative
    )
    dl1, dl2, _ = st.columns([1, 1, 4])
    with dl1:
        st.download_button(
            "⬇️ Download Excel",
            data=to_excel_with_header(export_df, "Raw Data", raw_filters),
            file_name="inventory_gp_analysis_filtered.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with dl2:
        st.download_button(
            "⬇️ Download CSV",
            data=export_df.to_csv(index=False).encode("utf-8"),
            file_name="inventory_gp_analysis_filtered.csv",
            mime="text/csv",
        )

    st.markdown("---")
    with st.expander("🔍 Group Audit — see how every Group Code is classified", expanded=False):
        st.markdown(
            "Cross-reference of every Group Code found in your uploaded data against the Group List. "
            "Use this to spot misclassifications — then download the Group List from the sidebar, fix the **Type** column, "
            "and send the updated file to have it reloaded."
        )
        # Build audit table from full_df (unfiltered) so all groups appear
        audit = (
            full_df.groupby(["Group", "Description", "Group_Category"], dropna=False)
            .agg(Row_Count=("Amount", "count"), Total_Amount=("Amount", "sum"))
            .reset_index()
        )
        audit = audit.sort_values("Group")
        audit["Group_Category_Label"] = audit["Group_Category"].apply(
            lambda x: CATEGORY_LABELS.get(x, str(x))
        )
        audit["Total_Amount"] = audit["Total_Amount"].apply(fmt_zar)
        audit_display = audit.rename(columns={
            "Group": "Group Code",
            "Description": "Group Description",
            "Group_Category_Label": "Category Applied",
            "Row_Count": "Rows",
            "Total_Amount": "Total Sales",
        })[["Group Code", "Group Description", "Category Applied", "Rows", "Total Sales"]]
        st.dataframe(audit_display, use_container_width=True, height=400)
        st.download_button(
            "⬇️ Download Group Audit",
            data=to_excel_bytes(audit_display),
            file_name="group_audit.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# ─── Tab 8: Negative Amounts ──────────────────────────────────────────────────
with tab8:
    st.subheader("Negative Amounts")

    neg_df = df_with_negatives[df_with_negatives["Gross Profit"] < 0].copy()

    if neg_df.empty:
        st.info("No negative amounts found in the uploaded data.")
    else:
        c1, c2, c3 = st.columns(3)
        c1.metric("Total Negative Transactions", f"{len(neg_df):,}".replace(",", " "))
        c2.metric("Total Negative Amount", fmt_zar(neg_df["Amount"].sum()))
        c3.metric("Customers Affected", f"{neg_df['Customer'].nunique():,}")

        st.markdown("---")

        neg_display = neg_df[["Customer", "Item Code", "Item Description", "Date",
                               "Group", "Quantity", "Amount", "Cost",
                               "Gross Profit", "Gross Profit %"]].sort_values("Amount")

        st.dataframe(neg_display, use_container_width=True, height=500,
                     column_config={"Item Description": st.column_config.TextColumn(width="small")})

        nd1, nd2, _ = st.columns([1, 1, 4])
        with nd1:
            st.download_button("⬇️ Download Excel", data=to_excel_bytes(neg_display),
                               file_name="negative_amounts.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        with nd2:
            st.download_button("⬇️ Download CSV", data=neg_display.to_csv(index=False).encode(),
                               file_name="negative_amounts.csv", mime="text/csv")

# ─── Category Analysis Tabs (1-7) ─────────────────────────────────────────────
# Each tab uses the sidebar year/customer filters but its own preset GP threshold.
_sidebar_filters = {
    "years":       sel_years,
    "customers":   sel_customers,
    "excl_neg":    exclude_negative,
    "years_label": ", ".join(str(y) for y in sorted(sel_years)) if sel_years else "All",
    "cust_label":  f"{len(sel_customers)} customers" if len(sel_customers) > 3
                   else (", ".join(sel_customers) if sel_customers else "All"),
}
# Base df for category tabs: apply customer/year filters but NOT the category filter
# (each tab handles its own category) and NOT the GP threshold filter
_base_cat_df = full_df.copy()
if sel_customers:
    _base_cat_df = _base_cat_df[_base_cat_df["Customer"].isin(sel_customers)]
if sel_years:
    _base_cat_df = _base_cat_df[_base_cat_df["Year"].isin(sel_years)]
if exclude_negative:
    _base_cat_df = _base_cat_df[_base_cat_df["Gross Profit"] >= 0]

for _cat_id, _tab in cat_tabs.items():
    with _tab:
        render_category_tab(_cat_id, _base_cat_df, _sidebar_filters)

# ─── Tab: Item Price Check ────────────────────────────────────────────────────
with tab_items:
    st.subheader("🏷️ Item Price Check — Items Below Category GP Target")

    if item_list_file is None:
        st.info("👈 Upload an **Item Price List (.xlsx)** in the sidebar to use this tab.")
    else:
        item_df = parse_item_list(item_list_file.getvalue())
        gl = load_group_list()[["Group", "Group_Category"]].copy()
        item_df = item_df.merge(gl, on="Group", how="left")
        item_df["Group_Category"] = item_df["Group_Category"].fillna("N/A")
        if CATEGORY_SCHEMES[CATEGORY_SCHEME].get("classifier"):
            item_df = ma_view.classify(item_df.assign(**{"Item Description": item_df["Description"],
                                                         "Customer": ""}),
                                       MA_SPARES, MA_LABOUR, MA_LABOUR_GROUPS)

        # Attach the preset threshold for each item's category
        item_df["Target GP %"] = item_df["Group_Category"].apply(
            lambda c: CATEGORY_PRESETS[c]["threshold"] if c in CATEGORY_PRESETS else None
        )
        item_df["Category Label"] = item_df["Group_Category"].apply(
            lambda c: CATEGORY_LABELS.get(c, "N/A")
        )
        item_df["Below Target"] = (
            item_df["GP %"].notna()
            & item_df["Target GP %"].notna()
            & (item_df["GP %"] < item_df["Target GP %"])
        )

        classified = item_df[item_df["Group_Category"].isin(list(CATEGORY_PRESETS))]
        total_items   = len(classified)
        below_items   = classified["Below Target"].sum()
        below_pct     = below_items / total_items * 100 if total_items else 0

        c1, c2, c3 = st.columns(3)
        c1.metric("Total Items (with a target)", f"{total_items:,}".replace(",", " "))
        c2.metric("Items Below GP Target", f"{int(below_items):,}".replace(",", " "))
        c3.metric("% Below Target", f"{below_pct:.1f}%")

        st.markdown("---")

        for cat_id in CATEGORY_PRESETS:
            preset = CATEGORY_PRESETS[cat_id]
            cat_items = item_df[item_df["Group_Category"] == cat_id].copy()
            if cat_items.empty:
                continue
            below = cat_items[cat_items["Below Target"]]
            n_total = len(cat_items)
            n_below = len(below)

            with st.expander(
                f"{preset['emoji']} {preset['label']} — {n_below} of {n_total} items below {preset['threshold']}% GP",
                expanded=(n_below > 0),
            ):
                if below.empty:
                    st.success(f"All {n_total} items meet the {preset['threshold']}% GP target.")
                else:
                    display = below[["Item Code", "Description", "Group", "Unit Cost",
                                     "Excl Price", "GP %", "Target GP %"]].copy()
                    display["Gap"] = display["Target GP %"] - display["GP %"]
                    display = display.sort_values("GP %")
                    st.dataframe(
                        display.style.format({
                            "Unit Cost":   "R {:,.2f}",
                            "Excl Price":  "R {:,.2f}",
                            "GP %":        "{:.2f}%",
                            "Target GP %": "{:.0f}%",
                            "Gap":         "{:.2f}%",
                        }),
                        use_container_width=True, height=400,
                    )
                    dl1, dl2, _ = st.columns([1, 1, 4])
                    with dl1:
                        st.download_button(
                            "⬇️ Download Excel",
                            data=to_excel_bytes(display),
                            file_name=f"below_target_cat{cat_id}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"item_dl_xl_{cat_id}",
                        )
                    with dl2:
                        st.download_button(
                            "⬇️ Download CSV",
                            data=display.to_csv(index=False).encode(),
                            file_name=f"below_target_cat{cat_id}.csv",
                            mime="text/csv",
                            key=f"item_dl_csv_{cat_id}",
                        )

        st.markdown("---")
        st.subheader("All Items — Full List")
        full_display = item_df[["Item Code", "Description", "Group", "Category Label",
                                 "Unit Cost", "Excl Price", "GP %", "Target GP %", "Below Target"]].copy()
        full_display = full_display.sort_values(["Category Label", "GP %"])
        st.dataframe(full_display, use_container_width=True, height=500)
        st.download_button(
            "⬇️ Download Full Item List with GP Check",
            data=to_excel_bytes(full_display),
            file_name="item_gp_check.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
