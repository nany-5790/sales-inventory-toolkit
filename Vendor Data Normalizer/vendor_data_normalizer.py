"""
vendor_data_normalizer.py
─────────────────────────────────────────────────────────────────────────────
Accepts any messy vendor Excel/CSV file, auto-detects column types using the
Claude API, cleans and normalizes the data, and delivers a professional Excel
workbook with three sheets:
  1. Clean Data   — normalized rows, color-coded by QA status
  2. Dashboard    — dynamic summary formulas (totals, breakdowns)
  3. Issues Log   — flagged rows with suggested actions

Usage:
  python vendor_data_normalizer.py --input <file> [--output <file>]

  If --input is omitted the script generates a demo dataset automatically.

Requirements:
  pip install pandas openpyxl anthropic
  export ANTHROPIC_API_KEY="sk-..."
"""

import os
import re
import sys
import json
import argparse
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import anthropic

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

COLORS = {
    "header_bg":   "1F4E79",
    "header_text": "FFFFFF",
    "ok":          "E2EFDA",
    "warning":     "FFF2CC",
    "error":       "FCE4D6",
    "border":      "BFBFBF",
}

DATE_FORMATS = [
    "%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y",
    "%m/%d/%Y", "%b %d %Y", "%B %d %Y", "%d/%m/%y",
    "%m-%d-%Y", "%Y%m%d",
]


# ─────────────────────────────────────────────────────────────────────────────
# STEP 0 — DEMO DATASET
# ─────────────────────────────────────────────────────────────────────────────

def generate_demo_file(path: str = "demo_vendor_input.xlsx") -> str:
    """Create a realistic messy vendor dataset for demo purposes."""
    from openpyxl import Workbook as WB

    wb = WB()
    ws = wb.active
    ws.title = "Raw Data"

    headers = [
        "  ID  ", "Nombre Cliente", "nombre_cliente", "FECHA", "fecha venta",
        "Producto", "PRODUCTO ", "cantidad", "Precio Unit.", "precio_unitario",
        "TOTAL", "Region", "  Vendedor", "Email", "Telefono", "Status",
    ]
    ws.append(headers)

    rows = [
        [1,  "JUAN PEREZ",    "Juan Perez",    "2024-01-15", "15/01/2024", "Laptop",  "laptop",  "2",   "$1,200.00","1200",   "",      "Norte", "Ana Garcia",  "ana.garcia@company.com",     "555-1234",   "activo"],
        [2,  "maria lopez",   "",              "Jan 5 2024", "",           "Mouse",   "Mouse",   5,     "25",       "25.00",  125,     "SUR",   "Carlos Ruiz", "CARLOS.RUIZ@COMPANY.COM",    "(555) 5678", "ACTIVO"],
        [3,  "",              "Pedro Sanchez", "2024/02/10", "2024-02-10", "Keyboard","",        "3",   "45.5",     "",       136.5,   "norte", "ana garcia",  "ana.garcia@company",         "5559012",    "Activo"],
        [1,  "JUAN PEREZ",    "Juan Perez",    "2024-01-15", "15/01/2024", "Laptop",  "laptop",  "2",   "$1,200.00","1200",   "",      "Norte", "Ana Garcia",  "ana.garcia@company.com",     "555-1234",   "activo"],
        [4,  "Sofia Chen",    "sofia chen",    "2024-02-28", "",           "Monitor", "monitor", "1",   "350,00",   "350",    350,     "East",  "Luis Mora",   "luis.mora@company.com",      None,         "inactive"],
        [5,  "Roberto Silva", None,            "2024-03-01", "01-03-2024", "Laptop",  "LAPTOP",  "N/A", "1200",     "1,200",  None,    "West",  "Ana Garcia",  "ana@garcia@company.com",     "555-3456",   "activo"],
        [6,  "CARLOS MENDEZ", "Carlos Mendez", "2024/03/15", "15/3/2024",  "Mouse",   "mouse",   "10",  "$25",      "25",     250,     "NORTE", "carlos ruiz", "carlos.ruiz@company.com",    "555-5678",   "Activo"],
        [7,  "Laura Rios",    "laura rios",    "2024-03-20", "",           "Keyboard","Keyboard","5",   "45.50",    "45,5",   227.5,   "South", "Luis Mora",   "luis.mora@company.com",      "555-7890",   "ACTIVO"],
        [8,  "Ana Martinez",  "Ana Martinez",  "2024-04-01", "1/4/2024",   "Monitor", "MONITOR", "2",   "350",      "$350.00",700,     "East",  "Ana Garcia",  "ana.garcia@company.com",     "555-9012",   "activo"],
        [9,  "Miguel Torres", "",              "April 15 2024","2024-04-15","Laptop", "laptop",  "1",   "1200.00",  "$ 1,200",1200,    "West",  "carlos ruiz", "carlos.ruiz@company.com",    None,         "Activo"],
        [10, "SOFIA CHEN",    "Sofia Chen",    "2024-04-28", "28/04/2024", "Mouse",   "mouse",   "3",   "25",       "25.00",  75,      "East",  "Luis Mora",   "luis.mora@company.com",      "555-1234",   "inactive"],
        ["", "Roberto Silva", "roberto silva", "2024-05-05", "05/05/2024", "Keyboard","",        "7",   "$45.50",   "45.50",  None,    "West",  "Ana Garcia",  "ana.garcia@company.com",     "555-5678",   "activo"],
        [12, None,            "Carlos Mendez", "2024/05/20", "20-05-2024", "Monitor", "MONITOR", "1",   "350",      "350,00", 350,     "Norte", "carlos ruiz", None,                         "555-7890",   "ACTIVO"],
        [13, "laura rios",    "Laura Rios",    "2024-06-01", "",           "Laptop",  "Laptop",  "2",   "$1,200",   "1200.00",2400,    "South", "Luis Mora",   "luis.mora@company.com",      "555-9012",   "activo"],
        [14, "Ana Martinez",  "ANA MARTINEZ",  "2024-06-15", "15/6/2024",  "Mouse",   "mouse",   "8",   "25.00",    "$25",    200,     "East",  "Ana Garcia",  "ana.garcia@company.com",     None,         "Activo"],
    ]
    for row in rows:
        ws.append(row)

    wb.save(path)
    print(f"[demo] Generated demo file: {path}")
    return path


# ─────────────────────────────────────────────────────────────────────────────
# STEP 1 — AUDIT
# ─────────────────────────────────────────────────────────────────────────────

def audit(df: pd.DataFrame) -> None:
    """Print a fast diagnostic summary before touching the data."""
    print("\n" + "=" * 60)
    print("STEP 1 — AUDIT")
    print("=" * 60)
    print(f"  Shape          : {df.shape[0]} rows × {df.shape[1]} columns")
    print(f"  Exact dupes    : {df.duplicated().sum()}")
    print(f"  Columns ({df.shape[1]}):")
    for col in df.columns:
        nulls = df[col].isnull().sum()
        print(f"    {str(col):<30} nulls: {nulls}")


# ─────────────────────────────────────────────────────────────────────────────
# STEP 2 — COLUMN TYPE DETECTION (Claude API)
# ─────────────────────────────────────────────────────────────────────────────

def detect_column_types(headers: list[str], sample_rows: list[list]) -> dict:
    """
    Ask Claude to classify column headers into semantic types:
      price | date | id | quantity | email | phone | text | category | duplicate

    Returns a dict like:
      {"price": ["Precio Unit.", "precio_unitario"],
       "date":  ["FECHA", "fecha venta"],
       "id":    ["  ID  "],
       ...}
    """
    print("\n" + "=" * 60)
    print("STEP 2 — COLUMN TYPE DETECTION (Claude API)")
    print("=" * 60)

    sample_str = "\n".join([str(r) for r in sample_rows[:5]])

    prompt = f"""You are a data engineer. Classify each column header into one of these types:
  price      — monetary values (may contain $, commas, decimals)
  date       — any date or timestamp format
  id         — unique identifier / row key
  quantity   — counts or amounts (numeric, non-monetary)
  email      — email addresses
  phone      — phone numbers
  category   — low-cardinality categorical (status, region, product, etc.)
  text       — free-text names, descriptions
  duplicate  — a column that is clearly a duplicate of another column in the list

Headers: {headers}

Sample data rows:
{sample_str}

Rules:
- Every header must appear in exactly one group.
- If two headers represent the same concept (e.g. "FECHA" and "fecha venta"), put ONE in its real type and the other in "duplicate".
- Prefer keeping the cleaner / more complete column over the messier one.

Respond ONLY with valid JSON. No explanation. Example format:
{{
  "price":     ["col_a", "col_b"],
  "date":      ["col_c"],
  "id":        ["col_d"],
  "quantity":  ["col_e"],
  "email":     ["col_f"],
  "phone":     ["col_g"],
  "category":  ["col_h", "col_i"],
  "text":      ["col_j"],
  "duplicate": ["col_k", "col_l"]
}}"""

    client = anthropic.Anthropic()
    response = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=1000,
        messages=[{"role": "user", "content": prompt}],
    )
    raw = response.content[0].text.strip()

    # Strip markdown fences if present
    raw = re.sub(r"^```json\s*|^```\s*|```$", "", raw, flags=re.MULTILINE).strip()

    col_map = json.loads(raw)

    print("  Detected types:")
    for dtype, cols in col_map.items():
        if cols:
            print(f"    {dtype:<12}: {cols}")

    return col_map


# ─────────────────────────────────────────────────────────────────────────────
# STEP 3 — CLEANING FUNCTIONS
# ─────────────────────────────────────────────────────────────────────────────

def clean_price(val) -> float:
    """Handle: $1,200.00 | 350,00 (EU) | $ 1,200 | 1200 | '25' | None"""
    if pd.isna(val):
        return pd.NA
    s = str(val).replace("$", "").replace(" ", "").strip()
    if re.match(r"^\d+,\d{2}$", s):        # European decimal: 350,00
        s = s.replace(",", ".")
    else:
        s = s.replace(",", "")             # thousands separator
    try:
        return float(s)
    except ValueError:
        return pd.NA


def parse_date(val):
    """Try multiple date formats; return pd.NA if none match."""
    if pd.isna(val) or str(val).strip() in ("", "NaT", "None", "nan"):
        return pd.NA
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(str(val).strip(), fmt)
        except ValueError:
            pass
    try:
        return pd.to_datetime(str(val), infer_datetime_format=True)
    except Exception:
        return pd.NA


def valid_email(val) -> str:
    """Flag invalid emails with 'INVALID:' prefix — never delete them."""
    if pd.isna(val) or str(val).strip() in ("", "None", "nan"):
        return pd.NA
    val = str(val).strip()
    if re.match(r"^[\w.+-]+@[\w-]+\.[a-zA-Z]{2,}$", val):
        return val
    return f"INVALID: {val}"


def normalize_text(series: pd.Series) -> pd.Series:
    """Strip whitespace, Title Case, replace null-like strings with pd.NA."""
    return (
        series.astype(str)
        .str.strip()
        .str.title()
        .replace({"None": pd.NA, "Nan": pd.NA, "": pd.NA})
    )


def normalize_phone(val) -> str:
    """Keep digits only."""
    if pd.isna(val):
        return ""
    digits = re.sub(r"\D", "", str(val))
    return digits if digits else ""


def build_qa_flags(row: pd.Series, cols: dict) -> str:
    """Return 'OK' or pipe-separated list of issues for this row."""
    flags = []
    text_col = next(iter(cols.get("text", [])), None)
    date_col  = next(iter(cols.get("date",  [])), None)
    price_col = next(iter(cols.get("price", [])), None)
    email_col = next(iter(cols.get("email", [])), None)

    if text_col and pd.isna(row.get(text_col)):
        flags.append("missing_name")
    if date_col and pd.isna(row.get(date_col)):
        flags.append("invalid_date")
    if price_col and pd.isna(row.get(price_col)):
        flags.append("invalid_price")
    if email_col and str(row.get(email_col, "")).startswith("INVALID"):
        flags.append("invalid_email")
    if not flags:
        for col in cols.get("quantity", []):
            if pd.isna(row.get(col)):
                flags.append("missing_quantity")
                break

    return " | ".join(flags) if flags else "OK"


# ─────────────────────────────────────────────────────────────────────────────
# STEP 4 — PIPELINE
# ─────────────────────────────────────────────────────────────────────────────

def run_pipeline(df_raw: pd.DataFrame, col_map: dict) -> pd.DataFrame:
    """Apply the full cleaning pipeline and return a clean DataFrame."""
    print("\n" + "=" * 60)
    print("STEP 3 — CLEANING PIPELINE")
    print("=" * 60)

    # 4a. Drop duplicate columns identified by Claude
    drop_cols = col_map.get("duplicate", [])
    # Strip whitespace from header names to match df columns
    raw_cols_stripped = {c.strip(): c for c in df_raw.columns}
    cols_to_drop = [raw_cols_stripped.get(c.strip(), c) for c in drop_cols if raw_cols_stripped.get(c.strip(), c) in df_raw.columns]
    df = df_raw.drop(columns=cols_to_drop, errors="ignore").copy()
    print(f"  Dropped {len(cols_to_drop)} duplicate columns: {drop_cols}")

    # Rebuild col_map with actual (stripped) column names in df
    actual_cols = {c.strip(): c for c in df.columns}
    resolved = {}
    for dtype, cols in col_map.items():
        if dtype == "duplicate":
            continue
        resolved[dtype] = [actual_cols.get(c.strip(), c) for c in cols if actual_cols.get(c.strip(), c) in df.columns]

    # 4b. Drop exact duplicates
    before = len(df)
    df = df.drop_duplicates()
    print(f"  Removed {before - len(df)} exact duplicate rows")

    # 4c. Clean by type
    for col in resolved.get("price", []):
        df[col] = df[col].apply(clean_price)
        print(f"  Cleaned price column  : {col}")

    for col in resolved.get("date", []):
        df[col] = df[col].apply(parse_date)
        print(f"  Parsed date column    : {col}")

    for col in resolved.get("email", []):
        df[col] = df[col].apply(valid_email)
        print(f"  Validated email column: {col}")

    for col in resolved.get("phone", []):
        df[col] = df[col].apply(normalize_phone)
        print(f"  Normalized phone      : {col}")

    for col in resolved.get("text", []) + resolved.get("category", []):
        if col in df.columns:
            df[col] = normalize_text(df[col])

    for col in resolved.get("quantity", []):
        df[col] = pd.to_numeric(df[col], errors="coerce")

    for col in resolved.get("id", []):
        df[col] = pd.to_numeric(df[col], errors="coerce")
        # Fill missing IDs with placeholder flag
        missing_mask = df[col].isna()
        if missing_mask.any():
            df.loc[missing_mask, col] = range(9000, 9000 + missing_mask.sum())
            print(f"  Filled {missing_mask.sum()} missing IDs with placeholders (9000+)")

    # 4d. Recalculate total if price + quantity columns exist
    price_cols = resolved.get("price", [])
    qty_cols   = resolved.get("quantity", [])
    if price_cols and qty_cols:
        df["total_calculated"] = df[price_cols[0]] * df[qty_cols[0]]
        resolved["total"] = ["total_calculated"]

    # 4e. QA flags
    df["qa_flags"] = df.apply(lambda row: build_qa_flags(row, resolved), axis=1)

    ok_count  = (df["qa_flags"] == "OK").sum()
    bad_count = len(df) - ok_count
    print(f"\n  QA summary: {ok_count} clean rows / {bad_count} flagged rows")

    return df, resolved


# ─────────────────────────────────────────────────────────────────────────────
# STEP 5 — EXCEL OUTPUT
# ─────────────────────────────────────────────────────────────────────────────

def _styles():
    thin = Side(border_style="thin", color=COLORS["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    return {
        "h_font":   Font(bold=True, color=COLORS["header_text"], size=11, name="Arial"),
        "d_font":   Font(size=10, name="Arial"),
        "h_fill":   PatternFill("solid", start_color=COLORS["header_bg"]),
        "ok_fill":  PatternFill("solid", start_color=COLORS["ok"]),
        "w_fill":   PatternFill("solid", start_color=COLORS["warning"]),
        "e_fill":   PatternFill("solid", start_color=COLORS["error"]),
        "border":   border,
        "center":   Alignment(horizontal="center", vertical="center"),
    }


def _write_clean_sheet(wb: Workbook, df: pd.DataFrame, resolved: dict) -> str:
    ws = wb.active
    ws.title = "Clean Data"
    s = _styles()

    # Column order: id first, then text, date, quantity, price, total, category, email, phone, qa
    order = ["id", "text", "date", "quantity", "price", "total", "category", "email", "phone"]
    cols = []
    for dtype in order:
        cols.extend(resolved.get(dtype, []))
    cols.append("qa_flags")

    # Friendly display headers (strip underscores, title-case)
    display = [c.replace("_", " ").title() for c in cols]

    for c_idx, h in enumerate(display, 1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.font      = s["h_font"]
        cell.fill      = s["h_fill"]
        cell.alignment = s["center"]
        cell.border    = s["border"]

    price_col_letters = {col: get_column_letter(cols.index(col) + 1) for col in resolved.get("price", []) if col in cols}
    qty_col_letters   = {col: get_column_letter(cols.index(col) + 1) for col in resolved.get("quantity", []) if col in cols}

    for r_idx, (_, row) in enumerate(df[cols[:-1]].iterrows(), 2):  # exclude qa_flags for now
        qa = str(df.loc[row.name, "qa_flags"]) if "qa_flags" in df.columns else "OK"
        row_fill = s["ok_fill"] if qa == "OK" else s["w_fill"]

        for c_idx, col in enumerate(cols[:-1], 1):
            val = row[col]
            if pd.isna(val):
                val = ""
            if col in resolved.get("date", []) and val != "":
                try:
                    val = val.strftime("%Y-%m-%d")
                except Exception:
                    pass
            # Total column → Excel formula
            if col == "total_calculated":
                p_letters = list(price_col_letters.values())
                q_letters = list(qty_col_letters.values())
                if p_letters and q_letters:
                    val = f"={p_letters[0]}{r_idx}*{q_letters[0]}{r_idx}"

            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font   = s["d_font"]
            cell.border = s["border"]
            if col in resolved.get("price", []) or col == "total_calculated":
                cell.number_format = "$#,##0.00"
            if col in resolved.get("quantity", []):
                cell.number_format = "#,##0"

        # qa_flags column (last)
        qa_cell = ws.cell(row=r_idx, column=len(cols), value=qa)
        qa_cell.font   = s["d_font"]
        qa_cell.border = s["border"]
        qa_cell.fill   = row_fill

    # Column widths
    for c_idx, col in enumerate(cols, 1):
        if col in resolved.get("email", []):
            w = 28
        elif col == "qa_flags":
            w = 32
        elif col in resolved.get("date", []):
            w = 13
        elif col in resolved.get("text", []):
            w = 22
        else:
            w = 14
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}1"

    return "Clean Data"


def _write_dashboard_sheet(wb: Workbook, df: pd.DataFrame, resolved: dict) -> None:
    ws = wb.create_sheet("Dashboard")
    s = _styles()

    ws["A1"] = "VENDOR DATA — Executive Summary"
    ws["A1"].font = Font(bold=True, size=14, color=COLORS["header_bg"], name="Arial")

    # Find qa column letter in Clean Data sheet (always last)
    total_cols = len(resolved.get("id", [])) + len(resolved.get("text", [])) + \
                 len(resolved.get("date", [])) + len(resolved.get("quantity", [])) + \
                 len(resolved.get("price", [])) + len(resolved.get("total", [])) + \
                 len(resolved.get("category", [])) + len(resolved.get("email", [])) + \
                 len(resolved.get("phone", [])) + 1  # +1 for qa_flags
    qa_letter = get_column_letter(total_cols)

    total_letter = None
    if resolved.get("total"):
        order = ["id", "text", "date", "quantity", "price", "total", "category", "email", "phone"]
        idx = 1
        for dtype in order:
            for col in resolved.get(dtype, []):
                if col == "total_calculated":
                    total_letter = get_column_letter(idx)
                idx += 1

    metrics = [
        ("Total records",      f"=COUNTA('Clean Data'!A2:A10000)"),
        ("Clean rows (OK)",    f"=COUNTIF('Clean Data'!{qa_letter}2:{qa_letter}10000,\"OK\")"),
        ("Flagged rows",       f"=COUNTIF('Clean Data'!{qa_letter}2:{qa_letter}10000,\"<>OK\")"),
    ]
    if total_letter:
        metrics.append(
            ("Total sales ($)",
             f"=SUMIF('Clean Data'!{qa_letter}2:{qa_letter}10000,\"OK\",'Clean Data'!{total_letter}2:{total_letter}10000)")
        )

    for i, (label, formula) in enumerate(metrics, 3):
        lbl = ws.cell(row=i, column=1, value=label)
        lbl.font = Font(bold=True, name="Arial", size=10)
        val = ws.cell(row=i, column=2, value=formula)
        val.font = Font(name="Arial", size=10)
        if "$" in label:
            val.number_format = "$#,##0.00"

    # Category breakdown
    cat_cols = resolved.get("category", [])
    if cat_cols and total_letter:
        cat_col = cat_cols[-1]  # use the last category column (usually region/status)
        unique_vals = df[cat_col].dropna().unique()
        ws.cell(row=9, column=1, value=f"By {cat_col}").font = Font(bold=True, name="Arial", size=10)
        ws.cell(row=9, column=2, value="Sales ($)").font    = Font(bold=True, name="Arial", size=10)

        # Get actual column letter of cat_col in Clean Data
        order = ["id", "text", "date", "quantity", "price", "total", "category", "email", "phone"]
        idx = 1
        cat_letter = "A"
        for dtype in order:
            for col in resolved.get(dtype, []):
                if col == cat_col:
                    cat_letter = get_column_letter(idx)
                idx += 1

        for j, val_str in enumerate(sorted(str(v) for v in unique_vals)[:10], 10):
            ws.cell(row=j, column=1, value=val_str).font = Font(name="Arial", size=10)
            formula = (f"=SUMIF('Clean Data'!{cat_letter}2:{cat_letter}10000,"
                       f"\"{val_str}\",'Clean Data'!{total_letter}2:{total_letter}10000)")
            c = ws.cell(row=j, column=2, value=formula)
            c.number_format = "$#,##0.00"
            c.font = Font(name="Arial", size=10)

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 18


def _write_issues_sheet(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Issues Log")
    s = _styles()

    headers = ["#", "Row ID", "Name", "Problem", "Suggested Action"]
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.font   = s["h_font"]
        cell.fill   = s["h_fill"]
        cell.border = s["border"]

    issues = df[df["qa_flags"] != "OK"].reset_index(drop=True)

    # Try to find a name/text column and an id column
    name_col = next((c for c in df.columns if c.strip().lower() in ("customer", "client", "name", "cliente", "nombre cliente")), None) or df.columns[1]
    id_col   = df.columns[0]

    for i, (_, row) in enumerate(issues.iterrows(), 2):
        flags = str(row["qa_flags"])
        if "invalid_email"    in flags: action = "Fix email format"
        elif "invalid_date"   in flags: action = "Re-enter date"
        elif "invalid_price"  in flags: action = "Confirm price with vendor"
        elif "missing_name"   in flags: action = "Identify customer"
        elif "missing_quantity" in flags: action = "Confirm quantity"
        else:                           action = "Review manually"

        ws.append([i - 1, row.get(id_col, ""), row.get(name_col, ""), flags, action])
        ws.cell(row=i, column=4).fill = s["w_fill"]

    for col_letter, w in zip(["A", "B", "C", "D", "E"], [5, 10, 22, 38, 28]):
        ws.column_dimensions[col_letter].width = w


def write_output(df: pd.DataFrame, resolved: dict, output_path: str) -> None:
    print("\n" + "=" * 60)
    print("STEP 4 — WRITING OUTPUT")
    print("=" * 60)

    wb = Workbook()
    _write_clean_sheet(wb, df, resolved)
    _write_dashboard_sheet(wb, df, resolved)
    _write_issues_sheet(wb, df)
    wb.save(output_path)
    print(f"  Saved: {output_path}")


# ─────────────────────────────────────────────────────────────────────────────
# STEP 6 — SUMMARY
# ─────────────────────────────────────────────────────────────────────────────

def print_summary(df: pd.DataFrame, output_path: str) -> None:
    total   = len(df)
    ok      = (df["qa_flags"] == "OK").sum()
    flagged = total - ok
    issues  = df[df["qa_flags"] != "OK"]["qa_flags"].str.split(" | ").explode().value_counts()

    print("\n" + "=" * 60)
    print("DONE — SUMMARY")
    print("=" * 60)
    print(f"  Total rows processed : {total}")
    print(f"  Clean rows (OK)      : {ok}")
    print(f"  Flagged rows         : {flagged}")
    if not issues.empty:
        print("  Most common issues   :")
        for issue, count in issues.items():
            print(f"    {issue:<25} {count}x")
    print(f"  Output file          : {output_path}")
    print("=" * 60 + "\n")


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Vendor Data Normalizer")
    parser.add_argument("--input",  "-i", help="Input Excel or CSV file")
    parser.add_argument("--output", "-o", help="Output Excel file (default: <input>_clean.xlsx)")
    args = parser.parse_args()

    # Resolve input
    if args.input:
        input_path = args.input
    else:
        print("[info] No input file provided — generating demo dataset.")
        input_path = generate_demo_file()

    # Resolve output
    if args.output:
        output_path = args.output
    else:
        base = os.path.splitext(input_path)[0]
        output_path = f"{base}_clean.xlsx"

    # Load
    print(f"\n[info] Loading: {input_path}")
    if input_path.endswith(".csv"):
        df_raw = pd.read_csv(input_path)
    else:
        df_raw = pd.read_excel(input_path, header=0)

    # Pipeline
    audit(df_raw)

    headers    = list(df_raw.columns)
    sample     = df_raw.head(5).values.tolist()
    col_map    = detect_column_types(headers, sample)

    df_clean, resolved = run_pipeline(df_raw, col_map)

    write_output(df_clean, resolved, output_path)
    print_summary(df_clean, output_path)


if __name__ == "__main__":
    main()
