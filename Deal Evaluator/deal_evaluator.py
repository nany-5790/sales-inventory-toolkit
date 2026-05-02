"""
deal_evaluator.py
─────────────────────────────────────────────────────────────────────────────
Evaluates a new deal against historical data and returns an instant verdict.

Given a proposed deal (product, quantity, unit price) it:
  1. Loads historical deals from a clean Excel file (output of vendor_data_normalizer.py)
  2. Filters comparable deals by product
  3. Calculates price position vs historical range
  4. Estimates margin based on a configurable cost basis
  5. Returns a verdict: GREAT / GOOD / AVERAGE / BELOW / REJECT
  6. Appends the evaluated deal to the Excel history with color-coded verdict

Usage:
  # Evaluate a single deal interactively
  python deal_evaluator.py --product "Laptop" --qty 10 --price 1050

  # Run in batch mode from a CSV of proposed deals
  python deal_evaluator.py --batch proposed_deals.csv

  # If no arguments given, runs a demo evaluation
  python deal_evaluator.py

Requirements:
  pip install pandas openpyxl anthropic
  export ANTHROPIC_API_KEY="sk-..."
"""

import os
import re
import json
import argparse
from datetime import datetime
from typing import Optional

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
import anthropic

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

# Default cost basis per product (% of sale price treated as cost).
# In a real deployment this comes from the company's cost database.
DEFAULT_COST_BASIS: dict[str, float] = {
    "Laptop":   0.72,   # 72% cost → 28% gross margin
    "Monitor":  0.68,
    "Mouse":    0.55,
    "Keyboard": 0.60,
}
FALLBACK_COST_BASIS = 0.70   # used when product not in the table above

# Verdict thresholds (how far from historical median, as a ratio)
THRESHOLDS = {
    "GREAT":   1.10,   # price ≥ 110% of median
    "GOOD":    1.02,   # price ≥ 102% of median
    "AVERAGE": 0.93,   # price ≥  93% of median
    "BELOW":   0.85,   # price ≥  85% of median
    # Below 85% of median → REJECT
}

# Alert if proposed price deviates more than this from historical range
PRICE_ALERT_THRESHOLD = 0.15   # 15%

COLORS = {
    "header_bg":   "1F4E79",
    "header_text": "FFFFFF",
    "great":       "C6EFCE",   # green
    "good":        "E2EFDA",   # light green
    "average":     "FFF2CC",   # yellow
    "below":       "FCE4D6",   # orange
    "reject":      "F4CCCC",   # red
    "border":      "BFBFBF",
}

DEMO_HISTORY_FILE = "demo_vendor_input_clean.xlsx"


# ─────────────────────────────────────────────────────────────────────────────
# STEP 0 — DEMO SETUP
# ─────────────────────────────────────────────────────────────────────────────

def generate_demo_history(path: str = DEMO_HISTORY_FILE) -> str:
    """
    Create a realistic clean history file if none exists.
    Mirrors the output format of vendor_data_normalizer.py.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Clean Data"

    headers = ["ID", "Customer", "Salesperson", "Date", "Quantity",
               "Precio Unit.", "Total Calculated", "Producto", "Region",
               "Status", "Email", "Telefono", "Qa Flags"]
    ws.append(headers)

    history_rows = [
        [1,  "Juan Perez",    "Ana Garcia",  "2024-01-15", 2,  1200.00, 2400.00,  "Laptop",   "Norte", "Active", "juan@c.com",    "5551234", "OK"],
        [2,  "Maria Lopez",   "Carlos Ruiz", "2024-01-20", 5,  25.00,   125.00,   "Mouse",    "South", "Active", "maria@c.com",   "5552345", "OK"],
        [3,  "Pedro Sanchez", "Ana Garcia",  "2024-02-10", 3,  45.50,   136.50,   "Keyboard", "Norte", "Active", "pedro@c.com",   "5553456", "OK"],
        [4,  "Sofia Chen",    "Luis Mora",   "2024-02-28", 1,  350.00,  350.00,   "Monitor",  "East",  "Active", "sofia@c.com",   "5554567", "OK"],
        [5,  "Roberto Silva", "Ana Garcia",  "2024-03-01", 2,  1150.00, 2300.00,  "Laptop",   "West",  "Active", "rob@c.com",     "5555678", "OK"],
        [6,  "Carlos Mendez", "Carlos Ruiz", "2024-03-15", 10, 24.00,   240.00,   "Mouse",    "Norte", "Active", "carlos@c.com",  "5556789", "OK"],
        [7,  "Laura Rios",    "Luis Mora",   "2024-03-20", 5,  44.00,   220.00,   "Keyboard", "South", "Active", "laura@c.com",   "5557890", "OK"],
        [8,  "Ana Martinez",  "Ana Garcia",  "2024-04-01", 2,  345.00,  690.00,   "Monitor",  "East",  "Active", "ana@c.com",     "5558901", "OK"],
        [9,  "Miguel Torres", "Carlos Ruiz", "2024-04-15", 1,  1250.00, 1250.00,  "Laptop",   "West",  "Active", "miguel@c.com",  "5559012", "OK"],
        [10, "Sofia Chen",    "Luis Mora",   "2024-04-28", 3,  26.00,   78.00,    "Mouse",    "East",  "Active", "sofia@c.com",   "5551234", "OK"],
        [11, "Roberto Silva", "Ana Garcia",  "2024-05-05", 7,  46.00,   322.00,   "Keyboard", "West",  "Active", "rob@c.com",     "5552345", "OK"],
        [12, "Carlos Mendez", "Carlos Ruiz", "2024-05-20", 1,  360.00,  360.00,   "Monitor",  "Norte", "Active", "carlos@c.com",  "5553456", "OK"],
        [13, "Laura Rios",    "Luis Mora",   "2024-06-01", 2,  1180.00, 2360.00,  "Laptop",   "South", "Active", "laura@c.com",   "5554567", "OK"],
        [14, "Ana Martinez",  "Ana Garcia",  "2024-06-15", 8,  25.50,   204.00,   "Mouse",    "East",  "Active", "ana@c.com",     "5555678", "OK"],
        [15, "Juan Perez",    "Carlos Ruiz", "2024-07-01", 4,  43.00,   172.00,   "Keyboard", "Norte", "Active", "juan@c.com",    "5556789", "OK"],
        [16, "Maria Lopez",   "Luis Mora",   "2024-07-10", 3,  355.00,  1065.00,  "Monitor",  "South", "Active", "maria@c.com",   "5557890", "OK"],
        [17, "Pedro Sanchez", "Ana Garcia",  "2024-07-20", 1,  1100.00, 1100.00,  "Laptop",   "Norte", "Active", "pedro@c.com",   "5558901", "OK"],
        [18, "Sofia Chen",    "Carlos Ruiz", "2024-08-05", 15, 23.50,   352.50,   "Mouse",    "East",  "Active", "sofia@c.com",   "5559012", "OK"],
        [19, "Roberto Silva", "Luis Mora",   "2024-08-15", 6,  47.00,   282.00,   "Keyboard", "West",  "Active", "rob@c.com",     "5551234", "OK"],
        [20, "Carlos Mendez", "Ana Garcia",  "2024-08-25", 2,  340.00,  680.00,   "Monitor",  "Norte", "Active", "carlos@c.com",  "5552345", "OK"],
    ]
    for r in history_rows:
        ws.append(r)

    wb.save(path)
    print(f"[demo] Generated history file: {path}")
    return path


# ─────────────────────────────────────────────────────────────────────────────
# STEP 1 — LOAD HISTORY
# ─────────────────────────────────────────────────────────────────────────────

def load_history(filepath: str) -> pd.DataFrame:
    """
    Load the clean history Excel.
    Auto-detects the product and price columns by name.
    """
    df = pd.read_excel(filepath, sheet_name="Clean Data")

    # Normalize column names for reliable lookup
    df.columns = [str(c).strip() for c in df.columns]

    # Detect price column (first column containing "price" or "precio")
    price_col = next(
        (c for c in df.columns if re.search(r"price|precio", c, re.I)), None
    )
    # Detect product column
    product_col = next(
        (c for c in df.columns if re.search(r"product|producto", c, re.I)), None
    )
    # Detect quantity column
    qty_col = next(
        (c for c in df.columns if re.search(r"quantity|cantidad|qty", c, re.I)), None
    )

    if not price_col:
        raise ValueError("Could not find a price column in the history file.")
    if not product_col:
        raise ValueError("Could not find a product column in the history file.")

    df["_price_col"]   = price_col
    df["_product_col"] = product_col
    df["_qty_col"]     = qty_col

    # Ensure numeric
    df[price_col] = pd.to_numeric(df[price_col], errors="coerce")
    if qty_col:
        df[qty_col] = pd.to_numeric(df[qty_col], errors="coerce")

    print(f"[info] History loaded: {len(df)} deals | "
          f"product col: '{product_col}' | price col: '{price_col}'")
    return df


# ─────────────────────────────────────────────────────────────────────────────
# STEP 2 — HISTORICAL STATS
# ─────────────────────────────────────────────────────────────────────────────

def get_product_stats(df: pd.DataFrame, product: str) -> dict:
    """
    Return price statistics for a given product from historical data.
    Falls back to all-product stats if the product is not found.
    """
    price_col   = df["_price_col"].iloc[0]
    product_col = df["_product_col"].iloc[0]

    subset = df[df[product_col].str.lower() == product.lower()].copy()

    if subset.empty:
        print(f"  [warn] No history found for '{product}'. Using global stats.")
        subset = df.copy()

    prices = subset[price_col].dropna()

    stats = {
        "product":    product,
        "n_deals":    len(prices),
        "min":        prices.min(),
        "max":        prices.max(),
        "mean":       prices.mean(),
        "median":     prices.median(),
        "p25":        prices.quantile(0.25),
        "p75":        prices.quantile(0.75),
        "std":        prices.std(),
    }
    return stats


# ─────────────────────────────────────────────────────────────────────────────
# STEP 3 — EVALUATE DEAL
# ─────────────────────────────────────────────────────────────────────────────

def evaluate_deal(
    product: str,
    quantity: float,
    proposed_price: float,
    stats: dict,
    cost_basis: Optional[float] = None,
) -> dict:
    """
    Core evaluation logic. Returns a structured result dict.
    """
    if cost_basis is None:
        cost_basis = DEFAULT_COST_BASIS.get(product, FALLBACK_COST_BASIS)

    median        = stats["median"]
    hist_min      = stats["min"]
    hist_max      = stats["max"]
    price_ratio   = proposed_price / median if median else 1.0
    total_value   = proposed_price * quantity
    cost_per_unit = proposed_price * cost_basis
    margin_pct    = (proposed_price - cost_per_unit) / proposed_price * 100

    # Verdict
    if price_ratio >= THRESHOLDS["GREAT"]:
        verdict = "GREAT"
    elif price_ratio >= THRESHOLDS["GOOD"]:
        verdict = "GOOD"
    elif price_ratio >= THRESHOLDS["AVERAGE"]:
        verdict = "AVERAGE"
    elif price_ratio >= THRESHOLDS["BELOW"]:
        verdict = "BELOW"
    else:
        verdict = "REJECT"

    # Alerts
    alerts = []
    lower_bound = hist_min * (1 - PRICE_ALERT_THRESHOLD)
    upper_bound = hist_max * (1 + PRICE_ALERT_THRESHOLD)
    if proposed_price < lower_bound:
        alerts.append(f"Price ${proposed_price:.2f} is >15% below historical min (${hist_min:.2f})")
    if proposed_price > upper_bound:
        alerts.append(f"Price ${proposed_price:.2f} is >15% above historical max (${hist_max:.2f})")
    if quantity > 50:
        alerts.append(f"Large order: {quantity} units — confirm availability")

    return {
        "product":        product,
        "quantity":       quantity,
        "proposed_price": proposed_price,
        "total_value":    total_value,
        "cost_per_unit":  cost_per_unit,
        "margin_pct":     margin_pct,
        "price_ratio":    price_ratio,
        "hist_median":    median,
        "hist_min":       hist_min,
        "hist_max":       hist_max,
        "n_comparable":   stats["n_deals"],
        "verdict":        verdict,
        "alerts":         alerts,
        "evaluated_at":   datetime.now().strftime("%Y-%m-%d %H:%M"),
    }


# ─────────────────────────────────────────────────────────────────────────────
# STEP 4 — AI COMMENTARY (Claude API)
# ─────────────────────────────────────────────────────────────────────────────

def get_ai_commentary(result: dict) -> str:
    """
    Ask Claude for a short, plain-English business recommendation.
    Falls back gracefully if API key is not set.
    """
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        return "(Set ANTHROPIC_API_KEY to enable AI commentary)"

    prompt = f"""You are a sharp sales operations analyst. A new deal just came in.
Evaluate it in 2-3 sentences max. Be direct. No fluff.

Deal details:
- Product      : {result['product']}
- Quantity     : {result['quantity']} units
- Proposed price: ${result['proposed_price']:.2f}
- Total value  : ${result['total_value']:.2f}
- Gross margin : {result['margin_pct']:.1f}%
- vs. median   : {result['price_ratio']*100:.1f}% of historical median (${result['hist_median']:.2f})
- Historical range: ${result['hist_min']:.2f} – ${result['hist_max']:.2f}
- Based on {result['n_comparable']} comparable deals
- System verdict: {result['verdict']}
- Alerts: {result['alerts'] if result['alerts'] else 'None'}

Give a 2-sentence business recommendation for the sales team. Start directly with the insight."""

    try:
        client = anthropic.Anthropic()
        response = client.messages.create(
            model="claude-sonnet-4-20250514",
            max_tokens=200,
            messages=[{"role": "user", "content": prompt}],
        )
        return response.content[0].text.strip()
    except Exception as e:
        return f"(AI commentary unavailable: {e})"


# ─────────────────────────────────────────────────────────────────────────────
# STEP 5 — PRINT REPORT
# ─────────────────────────────────────────────────────────────────────────────

VERDICT_ICONS = {
    "GREAT":   "🟢 GREAT",
    "GOOD":    "✅ GOOD",
    "AVERAGE": "🟡 AVERAGE",
    "BELOW":   "🟠 BELOW",
    "REJECT":  "🔴 REJECT",
}

def print_report(result: dict, commentary: str) -> None:
    v = result["verdict"]
    print("\n" + "=" * 60)
    print(f"  DEAL EVALUATION — {VERDICT_ICONS.get(v, v)}")
    print("=" * 60)
    print(f"  Product        : {result['product']}")
    print(f"  Quantity       : {result['quantity']:,.0f} units")
    print(f"  Proposed price : ${result['proposed_price']:,.2f}")
    print(f"  Total value    : ${result['total_value']:,.2f}")
    print(f"  Gross margin   : {result['margin_pct']:.1f}%")
    print("-" * 60)
    print(f"  Historical median : ${result['hist_median']:,.2f}  "
          f"({result['price_ratio']*100:.1f}% of median)")
    print(f"  Historical range  : ${result['hist_min']:,.2f} – ${result['hist_max']:,.2f}")
    print(f"  Comparable deals  : {result['n_comparable']}")
    if result["alerts"]:
        print("-" * 60)
        print("  ⚠️  ALERTS:")
        for alert in result["alerts"]:
            print(f"    • {alert}")
    print("-" * 60)
    print(f"  AI Commentary:\n  {commentary}")
    print("=" * 60 + "\n")


# ─────────────────────────────────────────────────────────────────────────────
# STEP 6 — APPEND TO EXCEL LOG
# ─────────────────────────────────────────────────────────────────────────────

def _verdict_fill(verdict: str) -> PatternFill:
    key = verdict.lower()
    color = COLORS.get(key, COLORS["average"])
    return PatternFill("solid", start_color=color)

def append_to_log(result: dict, commentary: str, log_path: str = "deal_log.xlsx") -> None:
    """
    Append the evaluated deal to a persistent Excel log.
    Creates the file if it doesn't exist.
    """
    thin = Side(border_style="thin", color=COLORS["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    h_font = Font(bold=True, color=COLORS["header_text"], size=11, name="Arial")
    h_fill = PatternFill("solid", start_color=COLORS["header_bg"])
    d_font = Font(size=10, name="Arial")

    columns = [
        "Evaluated At", "Product", "Quantity", "Proposed Price ($)",
        "Total Value ($)", "Margin (%)", "vs. Median (%)",
        "Hist. Median ($)", "Hist. Min ($)", "Hist. Max ($)",
        "Verdict", "Alerts", "AI Commentary",
    ]

    if not os.path.exists(log_path):
        wb = Workbook()
        ws = wb.active
        ws.title = "Deal Log"
        for c_idx, h in enumerate(columns, 1):
            cell = ws.cell(row=1, column=c_idx, value=h)
            cell.font = h_font; cell.fill = h_fill; cell.border = border
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}1"
        col_widths = [17,12,10,20,16,12,15,18,14,14,10,40,60]
        for ci, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = w
    else:
        wb = load_workbook(log_path)
        ws = wb["Deal Log"]

    next_row = ws.max_row + 1
    row_data = [
        result["evaluated_at"],
        result["product"],
        result["quantity"],
        result["proposed_price"],
        result["total_value"],
        round(result["margin_pct"], 1),
        round(result["price_ratio"] * 100, 1),
        round(result["hist_median"], 2),
        round(result["hist_min"], 2),
        round(result["hist_max"], 2),
        result["verdict"],
        " | ".join(result["alerts"]) if result["alerts"] else "",
        commentary,
    ]
    fill = _verdict_fill(result["verdict"])
    for c_idx, val in enumerate(row_data, 1):
        cell = ws.cell(row=next_row, column=c_idx, value=val)
        cell.font = d_font; cell.border = border
        if c_idx in (4, 5, 8, 9, 10):   # price / value columns
            cell.number_format = "$#,##0.00"
        if c_idx == 6:                   # margin
            cell.number_format = '0.0"%"'
        if c_idx == 11:                  # verdict cell gets color
            cell.fill = fill

    wb.save(log_path)
    print(f"[log] Deal appended to: {log_path}")


# ─────────────────────────────────────────────────────────────────────────────
# BATCH MODE
# ─────────────────────────────────────────────────────────────────────────────

def run_batch(batch_csv: str, history_df: pd.DataFrame, log_path: str) -> None:
    """
    Process a CSV of proposed deals.
    Expected columns: product, quantity, price
    """
    proposals = pd.read_csv(batch_csv)
    required = {"product", "quantity", "price"}
    if not required.issubset(set(proposals.columns.str.lower())):
        raise ValueError(f"Batch CSV must have columns: {required}")

    proposals.columns = proposals.columns.str.lower()
    print(f"\n[batch] Processing {len(proposals)} deals from {batch_csv}\n")

    for _, row in proposals.iterrows():
        stats      = get_product_stats(history_df, row["product"])
        result     = evaluate_deal(row["product"], row["quantity"], row["price"], stats)
        commentary = get_ai_commentary(result)
        print_report(result, commentary)
        append_to_log(result, commentary, log_path)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Deal Evaluator")
    parser.add_argument("--history", "-H",  default=DEMO_HISTORY_FILE,
                        help="Path to clean history Excel (default: demo_vendor_input_clean.xlsx)")
    parser.add_argument("--product", "-p",  help="Product name")
    parser.add_argument("--qty",     "-q",  type=float, help="Quantity")
    parser.add_argument("--price",   "-r",  type=float, help="Proposed unit price")
    parser.add_argument("--batch",   "-b",  help="CSV file with columns: product, quantity, price")
    parser.add_argument("--log",     "-l",  default="deal_log.xlsx",
                        help="Output log Excel (default: deal_log.xlsx)")
    args = parser.parse_args()

    # Ensure history file exists
    if not os.path.exists(args.history):
        print(f"[info] History file not found. Generating demo: {args.history}")
        generate_demo_history(args.history)

    history_df = load_history(args.history)

    # ── Batch mode ────────────────────────────────────────────────────────────
    if args.batch:
        run_batch(args.batch, history_df, args.log)
        return

    # ── Single deal mode ──────────────────────────────────────────────────────
    if args.product and args.qty and args.price:
        product, qty, price = args.product, args.qty, args.price
    else:
        # Demo: run three example deals to show different verdicts
        print("\n[demo] No deal provided — running 3 example evaluations.\n")
        demo_deals = [
            ("Laptop",   5,  1300.00),   # above median → GREAT
            ("Monitor",  2,   320.00),   # slightly below → BELOW
            ("Mouse",   20,     9.50),   # well below → REJECT
        ]
        for product, qty, price in demo_deals:
            stats      = get_product_stats(history_df, product)
            result     = evaluate_deal(product, qty, price, stats)
            commentary = get_ai_commentary(result)
            print_report(result, commentary)
            append_to_log(result, commentary, args.log)
        return

    stats      = get_product_stats(history_df, product)
    result     = evaluate_deal(product, qty, price, stats)
    commentary = get_ai_commentary(result)
    print_report(result, commentary)
    append_to_log(result, commentary, args.log)


if __name__ == "__main__":
    main()
