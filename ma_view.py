"""Management accounts view: classify sales the way Sylvie's monthly management accounts do.

Headings follow the "2026 YTD" sheet of the management accounts workbook. Spares are split
Critical / Maintenance / General per item (from Sylvie's monthly SPARES report, with keyword
rules for items she has not classified yet) and Labour is split Contracts / Support per customer.
"""
import io
import re
import datetime
from pathlib import Path

import pandas as pd

MAPPING_PATH = Path(__file__).parent / "Sylvie Mapping.xlsx"

# Category ids used by the "Management accounts" view
CAPITAL, REFURB, CRITICAL, MAINTENANCE, GENERAL, REPAIRS, LABOUR = 1, 2, 3, 4, 5, 6, 7
SPARES_IDS = {"Critical": CRITICAL, "Maintenance": MAINTENANCE, "General": GENERAL}

# Section and line names exactly as they appear in the management accounts
SECTION_FOR_CAT = {
    CAPITAL: "Capital Equipment", REFURB: "Capital Equipment-Refurbishment",
    CRITICAL: "Spare Parts", MAINTENANCE: "Spare Parts", GENERAL: "Spare Parts",
    REPAIRS: "Repairs", LABOUR: "Labour",
}
SPARES_LINE = {
    CRITICAL: "Critical - Wheel Motors/Pumps/Engines (Hydrostatic)",
    MAINTENANCE: "Maintenance",
    GENERAL: "General",
}
CAPITAL_LINES = ["Conveyor Drives", "Coal Haulers", "Dozers", "Dump Trucks", "Facedrills", "LHD", "Mule",
                 "Other", "Power Packs", "Roofbolter", "Transporters", "Utility Vehicles"]
REFURB_LINES = ["LHD", "Mule", "Roofbolter", "Transporters", "Maintenance Vehicles", "Dump Truck", "Other",
                "LDV (Huber UG)", "Utility Vehicles"]

# Machine type from item code / description, checked in this order
MACHINE_RULES = [
    ("Facedrills",           r"DRILL - FACE|FACE ?DRILL|^FD\d"),
    ("Roofbolter",           r"ROOF ?BOLTER|BOLTER|^TB\d|^DB\d"),
    ("LHD",                  r"LOAD HAUL|\bLHD\b|^\d+HD"),
    # Sylvie reports the UV cassette transporters as Utility Vehicles and the ambulance mule as a transporter
    ("Utility Vehicles",     r"UTILITY VEHICLE|^UV\d"),
    ("Transporters",         r"TRANSPORTER|MULE - AMBULANCE|^T\d+D"),
    ("Mule",                 r"\bMULE\b"),
    ("Dump Trucks",          r"MINING DUMP|DUMP TRUCK|^DT\d"),
    ("Dozers",               r"DOZER"),
    ("Power Packs",          r"POWER PACK"),
    ("Conveyor Drives",      r"CONVEYOR"),
    ("Coal Haulers",         r"COAL HAULER"),
    ("LDV (Huber UG)",       r"\bLDV\b|HUBER"),
    ("Maintenance Vehicles", r"MAINTENANCE VEHICLE"),
]

# Keyword fallback for spares Sylvie has not classified yet (learned from her October report)
CRITICAL_RULE = (r"MOTOR ?- ?TRACTION|PUMP - (?:MAIN|AUX|LOAD|SELF|ELECTRIC)|VALVE - \d+ BANK|^CYL - |TURBO|"
                 r"STARTER|ALTERNATOR|CONTROLLER|DRILL FRAME|^ENGINE|RECOIL IDLER|SPRING COMPLETE|STICK - JOY 2 AXIS")
MAINTENANCE_RULE = r"SERVICE|ELEMENT|FILTER|^OIL - |LUBE|BIN - FLOW|^BELT - |BATTERY|BREATHER|^SUMP"
CONTRACT_ITEM_RULE = r"^LAB/CONTRACT"

# MISC lines appear on Sylvie's CAP report but she reports them under Spares - General
CAPITAL_GROUPS = {"MACH", "DEP", "CAP"}
REFURB_GROUPS = {"CAP/REP", "REP/CAP"}


def group_default(group):
    """Heading a Group List code falls under before item-level rules (spares default to General)."""
    g = str(group).strip().upper()
    if g in CAPITAL_GROUPS:
        return CAPITAL
    if g in REFURB_GROUPS:
        return REFURB
    if g == "REP":
        return REPAIRS
    if g == "TEC-LAB":
        return LABOUR
    return GENERAL


def report_period(raw):
    """(From, To) dates from a Sage report header ("From Date :" / "From:" rows)."""
    found = {}
    for i in range(min(12, len(raw))):
        label = str(raw.iat[i, 0]).strip().lower().rstrip(":").strip()
        if label in ("from date", "from", "to date", "to") and raw.shape[1] > 1:
            found["from" if label.startswith("from") else "to"] = pd.to_datetime(
                raw.iat[i, 1], errors="coerce", dayfirst=True)
    return found.get("from", pd.NaT), found.get("to", pd.NaT)


# ── Mapping file (Sylvie's own classifications) ───────────────────────────────
def load_mapping(path=MAPPING_PATH):
    """Return ({item code: 'Critical'|'Maintenance'|'General'}, {customer: 'Contracts'|'Support'})."""
    if not Path(path).exists():
        return {}, {}
    spares = pd.read_excel(path, sheet_name="Spares Classes")
    labour = pd.read_excel(path, sheet_name="Labour Customers")
    return (dict(zip(spares["Item Code"].astype(str).str.strip(), spares["Class"])),
            dict(zip(labour["Customer"].astype(str).str.strip(), labour["Line"])))


def mapping_bytes(spares_rows, labour_rows):
    """Excel bytes for an updated Sylvie Mapping file."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        pd.DataFrame(spares_rows).to_excel(xw, sheet_name="Spares Classes", index=False)
        pd.DataFrame(labour_rows).to_excel(xw, sheet_name="Labour Customers", index=False)
    return buf.getvalue()


def _report_period(raw):
    for i in range(min(8, len(raw))):
        if str(raw.iat[i, 0]).strip().startswith("To Date"):
            return str(raw.iat[i, 1]).strip()
    return ""


def learn_from_reports(files):
    """Read Sylvie's monthly SPARES / TEC reports.

    files: iterable of (filename, bytes). Returns (spares_rows, labour_rows) as lists of dicts.
    SPARES lines carry a value in the CRIT / MAIN / GEN column; TEC customer subtotals carry a value
    in the CALL OUT (Support) or CONTRACT column.
    """
    spares_rows, labour_rows = [], []
    for name, data in files:
        raw = pd.read_excel(io.BytesIO(data), header=None)
        period = _report_period(raw)
        markers = {}
        for i in range(min(8, len(raw))):
            for j, v in enumerate(raw.iloc[i]):
                s = str(v).strip().upper()
                if s in ("CRIT", "MAIN", "GEN") or s.startswith("CALL OUT") or s.startswith("CONRACT") \
                        or s.startswith("CONTRACT"):
                    markers[j] = s
        amount_col = next((j for i in range(min(8, len(raw))) for j, v in enumerate(raw.iloc[i])
                           if str(v).strip() == "Amount"), None)
        upper = name.upper()
        if "SPARES" in upper:
            cls_cols = {j: {"CRIT": "Critical", "MAIN": "Maintenance", "GEN": "General"}[s]
                        for j, s in markers.items() if s in ("CRIT", "MAIN", "GEN")}
            for _, r in raw.iterrows():
                code = r.iloc[1]
                if pd.isna(code) or pd.isna(r.iloc[2]):
                    continue
                # R0 lines (free issues, zero-value credits) don't show how Sylvie classes an item
                if amount_col is not None and pd.to_numeric(r.iloc[amount_col], errors="coerce") == 0:
                    continue
                hit = [c for j, c in cls_cols.items() if j < len(r) and pd.notna(r.iloc[j])]
                if hit:
                    spares_rows.append({"Item Code": str(code).strip(), "Item Description": str(r.iloc[2]).strip(),
                                        "Group": str(r.iloc[5]).strip(), "Class": hit[0], "Source": period})
        elif "TEC" in upper:
            line_cols = {j: ("Support" if s.startswith("CALL") else "Contracts") for j, s in markers.items()}
            customer = None
            for _, r in raw.iterrows():
                cell0 = str(r.iloc[0]) if pd.notna(r.iloc[0]) else ""
                m = re.match(r"Customer:\s+(\S+)", cell0)
                if m:
                    customer = m.group(1).strip()
                    continue
                hit = [ln for j, ln in line_cols.items() if j < len(r) and pd.notna(r.iloc[j])]
                if customer and hit and not cell0:
                    labour_rows.append({"Customer": customer, "Line": hit[0], "Source": period})
                    customer = None
    return spares_rows, labour_rows


def merge_rows(base, new, key):
    """Combine mapping rows; the newest report wins for a repeated key."""
    out = {str(r[key]).strip(): r for r in base}
    for r in new:
        out[str(r[key]).strip()] = r
    return list(out.values())


def mapping_rows(path=MAPPING_PATH):
    if not Path(path).exists():
        return [], []
    return (pd.read_excel(path, sheet_name="Spares Classes").to_dict("records"),
            pd.read_excel(path, sheet_name="Labour Customers").to_dict("records"))


# ── Classification ────────────────────────────────────────────────────────────
def _machine(code, desc, allowed):
    text_code, text_desc = str(code).upper().strip(), str(desc).upper()
    for line, pat in MACHINE_RULES:
        if re.search(pat, text_code) or re.search(pat, text_desc):
            if line == "Dump Trucks" and "Dump Truck" in allowed:
                return "Dump Truck"
            return line if line in allowed else "Other"
    return None


def classify(df, spares_classes, labour_customers, labour_groups=("TEC-LAB",), is_deposit=None):
    """Add Group_Category (management accounts heading id) and "MA Line" (sub-line) to df."""
    df = df.copy()
    group = df["Group"].astype(str).str.strip().str.upper()
    code = df["Item Code"].astype(str).str.strip()
    desc = df["Item Description"].astype(str).str.upper()
    cust_col = "Customer ID" if "Customer ID" in df.columns else "Customer"
    cust = df[cust_col].astype(str).str.strip()
    dep = is_deposit if is_deposit is not None else code.str.upper().eq("DEP") | group.eq("DEP")

    cat = pd.Series(GENERAL, index=df.index)
    cat[group.isin(CAPITAL_GROUPS) | dep] = CAPITAL
    cat[group.isin(REFURB_GROUPS)] = REFURB
    cat[group.eq("REP")] = REPAIRS
    cat[group.isin([g.upper() for g in labour_groups])] = LABOUR

    spares = ~cat.isin([CAPITAL, REFURB, REPAIRS, LABOUR])
    known = code.map(spares_classes)
    rule = pd.Series("General", index=df.index)
    rule[desc.str.contains(MAINTENANCE_RULE, regex=True)] = "Maintenance"
    rule[desc.str.contains(CRITICAL_RULE, regex=True)] = "Critical"
    spares_class = known.where(known.notna(), rule)
    cat[spares] = spares_class[spares].map(SPARES_IDS)

    line = pd.Series("", index=df.index, dtype=object)
    line[cat.isin(list(SPARES_LINE))] = cat[cat.isin(list(SPARES_LINE))].map(SPARES_LINE)
    line[cat == REPAIRS] = "All repairs"
    is_contract = code.str.upper().str.contains(CONTRACT_ITEM_RULE, regex=True) | cust.map(labour_customers).eq("Contracts")
    line[cat == LABOUR] = "Support"
    line[(cat == LABOUR) & is_contract] = "Contracts"

    # A deal is one customer on one day. Deposit accounts (e.g. SEFDEP) belong to the customer's
    # main account (SEF001), so both reduce to the same base code.
    day = pd.to_datetime(df["Date"], errors="coerce").dt.normalize() if "Date" in df.columns \
        else pd.Series(pd.NaT, index=df.index)
    base = cust.str.upper().str.replace(r"(?:DEP|\d+)$", "", regex=True)
    deal_key = list(zip(base, day))

    # A deposit on the same deal as a refurbishment is allocated to Refurbishment - Other
    refurb_deals = {k for k, c in zip(deal_key, cat) if c == REFURB}
    dep_to_refurb = pd.Series([bool(d) and c == CAPITAL and k in refurb_deals
                               for d, c, k in zip(dep, cat, deal_key)], index=df.index)
    cat[dep_to_refurb] = REFURB

    # Machine type for capital / refurb; deal costs (commission, transport, deposits) follow the
    # machine on the same deal, as Sylvie allocates them
    for cid, allowed in ((CAPITAL, CAPITAL_LINES), (REFURB, REFURB_LINES)):
        mask = (cat == cid) & ~dep_to_refurb
        if not mask.any():
            continue
        types = [_machine(c, d, allowed) for c, d in zip(code[mask], desc[mask])]
        keys = [k for k, m in zip(deal_key, mask) if m]
        deal_type = {}
        for k, t in zip(keys, types):
            if t is not None:
                deal_type.setdefault(k, t)
        line[mask] = [t if t is not None else deal_type.get(k, "Other") for k, t in zip(keys, types)]
    line[dep_to_refurb] = "Other"

    df["Group_Category"] = cat.astype(int)
    df["MA Line"] = line
    df["Spares Class Source"] = ""
    df.loc[spares & known.notna(), "Spares Class Source"] = "Sylvie"
    df.loc[spares & known.isna(), "Spares Class Source"] = "Keyword rule"
    return df


# ── Management accounts workbook ──────────────────────────────────────────────
def parse_ma_workbook(data):
    """Sales per (section, line, month) from Sylvie's management accounts workbook.

    Returns a DataFrame with columns Section, Line, Month (Timestamp), Sales.
    """
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    ws = next((w for w in wb.worksheets
               if any(str(c.value).strip().startswith("Total Number of Spares") for row in w.iter_rows(max_row=80)
                      for c in row if c.value)), None)
    if ws is None:
        raise ValueError("Could not find the sales breakdown (\"Total Number of Spares Parts\") in this workbook.")
    month_cols, header_row = {}, None
    for r in range(1, 30):
        cols = {c.column: c.value for c in ws[r] if isinstance(c.value, datetime.datetime)}
        if len(cols) >= 6:
            month_cols, header_row = cols, r
            break
    if not month_cols:
        raise ValueError("Could not find the month header row in the management accounts.")
    sections = set(SECTION_FOR_CAT.values()) | {"Other Sales"}
    rows, section = [], None
    for r in range(header_row + 1, ws.max_row + 1):
        b = ws.cell(r, 2).value
        c = ws.cell(r, 3).value
        if b is not None and str(b).strip() in sections:
            section = str(b).strip()
            continue
        if b is not None and str(b).strip() in ("Sales", "Cost of Sales"):
            break
        if section and c is not None and not str(c).startswith("Total"):
            for col, month in month_cols.items():
                v = ws.cell(r, col).value
                rows.append({"Section": section, "Line": str(c).strip(),
                             "Month": pd.Timestamp(month.year, month.month, 1),
                             "Sales": float(v) if isinstance(v, (int, float)) else 0.0})
    return pd.DataFrame(rows)


def statement_order():
    """(section, line) pairs in management-accounts order, with the heading id for each."""
    out = [(CAPITAL, "Capital Equipment", ln) for ln in CAPITAL_LINES]
    out += [(REFURB, "Capital Equipment-Refurbishment", ln) for ln in REFURB_LINES]
    out += [(cid, "Spare Parts", SPARES_LINE[cid]) for cid in (CRITICAL, MAINTENANCE, GENERAL)]
    out += [(REPAIRS, "Repairs", "All repairs"), (LABOUR, "Labour", "Contracts"), (LABOUR, "Labour", "Support")]
    return out
