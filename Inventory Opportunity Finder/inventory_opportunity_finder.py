"""
inventory_opportunity_finder.py
─────────────────────────────────────────────────────────────────────────────
Analyzes current inventory vs. sales velocity vs. price to surface three
types of actionable opportunities:

  🔴 OVERSTOCK    — too much stock, money sitting idle
  🟡 STOCKOUT RISK — running low, reorder soon
  🟢 REPRICE UP   — high demand + low price = margin left on the table

Outputs:
  1. Terminal report — plain-English summary for non-technical teams
  2. inventory_opportunities.xlsx — color-coded Excel with 3 sheets:
       • Opportunities   — all items ranked by opportunity score
       • Dashboard       — KPI summary + breakdown by category
       • Raw Analysis    — full dataset with all calculated fields

Usage:
  python inventory_opportunity_finder.py --input inventory.xlsx
  python inventory_opportunity_finder.py                          # runs demo
  python inventory_opportunity_finder.py --input inv.xlsx --top 10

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
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
import anthropic

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

# Days of stock thresholds
OVERSTOCK_DAYS      = 90    # > 90 days on hand → overstock
STOCKOUT_RISK_DAYS  = 14    # < 14 days on hand → stockout risk

# Reprice opportunity: demand score above this AND price below median
REPRICE_DEMAND_THRESHOLD = 0.70   # top 30% demand velocity

# Opportunity score weights (0–1, must sum to 1.0)
SCORE_WEIGHTS = {
    "days_on_hand":   0.40,
    "demand_velocity":0.35,
    "price_position": 0.25,
}

COLORS = {
    "header_bg":     "1F4E79",
    "header_text":   "FFFFFF",
    "overstock":     "F4CCCC",   # red
    "stockout":      "FFF2CC",   # yellow
    "reprice":       "C6EFCE",   # green
    "neutral":       "F2F2F2",   # grey
    "border":        "BFBFBF",
    "dashboard_bg":  "EBF3FB",
}

OUTPUT_FILE = "inventory_opportunities.xlsx"


# ─────────────────────────────────────────────────────────────────────────────
# STEP 0 — DEMO DATASET
# ─────────────────────────────────────────────────────────────────────────────

def generate_demo_inventory(path: str = "demo_inventory.xlsx") -> str:
    """Realistic inventory dataset with mixed opportunity types."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Inventory"

    headers = [
        "SKU", "Product Name", "Category", "Units In Stock",
        "Avg Daily Sales", "Unit Cost ($)", "Sale Price ($)",
        "Last Restock Date", "Supplier Lead Time (days)", "Region",
    ]
    ws.append(headers)

    rows = [
        # SKU, Product, Category, Stock, AvgDailySales, Cost, Price, LastRestock, LeadTime, Region
        ["SKU-001", "Laptop Pro 15",      "Computers",    450, 2.1,  820.00, 1200.00, "2024-06-01", 21, "North"],
        ["SKU-002", "Laptop Air 13",      "Computers",     18, 3.4,  650.00, 950.00,  "2024-07-15", 21, "North"],
        ["SKU-003", "Wireless Mouse",     "Peripherals",  980, 1.8,  12.00,  25.00,   "2024-05-10", 7,  "South"],
        ["SKU-004", "Mechanical Keyboard","Peripherals",   35, 4.2,  28.00,  45.00,   "2024-07-20", 10, "South"],
        ["SKU-005", "27in Monitor 4K",    "Displays",      12, 2.9,  230.00, 350.00,  "2024-07-01", 14, "East"],
        ["SKU-006", "24in Monitor HD",    "Displays",     340, 0.6,  140.00, 200.00,  "2024-04-15", 14, "East"],
        ["SKU-007", "USB-C Hub 7-port",   "Accessories",  760, 1.2,  18.00,  35.00,   "2024-05-20", 5,  "West"],
        ["SKU-008", "Laptop Stand",       "Accessories",   22, 5.1,  14.00,  30.00,   "2024-07-10", 5,  "West"],
        ["SKU-009", "Webcam 1080p",       "Peripherals",  520, 0.9,  32.00,  55.00,   "2024-04-01", 10, "North"],
        ["SKU-010", "Headset Pro",        "Audio",         28, 3.8,  42.00,  80.00,   "2024-07-05", 12, "South"],
        ["SKU-011", "Desk Mic",           "Audio",        410, 0.4,  28.00,  60.00,   "2024-03-15", 12, "East"],
        ["SKU-012", "Laptop Pro 13",      "Computers",      9, 2.7,  700.00, 1050.00, "2024-07-18", 21, "West"],
        ["SKU-013", "Gaming Mouse",       "Peripherals",  210, 3.1,  20.00,  38.00,   "2024-06-10", 7,  "North"],
        ["SKU-014", "Ergonomic Chair",    "Furniture",     85, 0.3,  180.00, 350.00,  "2024-03-01", 30, "South"],
        ["SKU-015", "Monitor Arm",        "Accessories",   14, 2.4,  25.00,  55.00,   "2024-07-12", 7,  "East"],
        ["SKU-016", "Keyboard Wireless",  "Peripherals",  620, 0.7,  22.00,  40.00,   "2024-04-20", 10, "West"],
        ["SKU-017", "External SSD 1TB",   "Storage",       19, 4.6,  55.00,  90.00,   "2024-07-08", 14, "North"],
        ["SKU-018", "External HDD 2TB",   "Storage",      380, 0.5,  40.00,  65.00,   "2024-04-05", 14, "South"],
        ["SKU-019", "Tablet 10in",        "Computers",     11, 1.9,  180.00, 280.00,  "2024-07-20", 21, "East"],
        ["SKU-020", "Smart Speaker",      "Audio",        290, 0.8,  35.00,  70.00,   "2024-05-01", 10, "West"],
    ]
    for r in rows:
        ws.append(r)

    wb.save(path)
    print(f"[demo] Generated inventory file: {path}")
    return path


# ─────────────────────────────────────────────────────────────────────────────
# STEP 1 — LOAD & DETECT COLUMNS
# ─────────────────────────────────────────────────────────────────────────────

COLUMN_PATTERNS = {
    "sku":        r"sku|item.?id|item.?code|product.?id",
    "name":       r"product.?name|name|description|item.?name",
    "category":   r"category|type|group|department",
    "stock":      r"stock|units.*stock|on.?hand|qty.*hand|inventory",
    "daily_sales":r"daily.?sales|avg.*sales|sales.*day|velocity|movement",
    "cost":       r"cost|unit.?cost|cogs",
    "price":      r"sale.?price|price|selling|retail",
    "restock":    r"restock|last.*order|last.*receipt|received",
    "lead_time":  r"lead.?time|days.*order|supplier.*days",
    "region":     r"region|location|warehouse|zone",
}

def detect_columns(df: pd.DataFrame) -> dict:
    """Auto-detect column roles by matching header names to patterns."""
    cols = {}
    for role, pattern in COLUMN_PATTERNS.items():
        match = next(
            (c for c in df.columns if re.search(pattern, str(c), re.I)), None
        )
        cols[role] = match
    return cols


# ─────────────────────────────────────────────────────────────────────────────
# STEP 2 — CALCULATE METRICS
# ─────────────────────────────────────────────────────────────────────────────

def calculate_metrics(df: pd.DataFrame, cols: dict) -> pd.DataFrame:
    """
    Add derived columns:
      - days_on_hand       : stock / avg_daily_sales
      - gross_margin_pct   : (price - cost) / price
      - inventory_value    : stock * cost
      - demand_score       : normalized 0-1 rank of daily sales velocity
      - price_vs_median    : price / median price in same category
      - opportunity_type   : OVERSTOCK | STOCKOUT_RISK | REPRICE_UP | OK
      - opportunity_score  : 0-100 urgency score
    """
    out = df.copy()

    stock = out[cols["stock"]]
    sales = pd.to_numeric(out[cols["daily_sales"]], errors="coerce").fillna(0.01)
    price = pd.to_numeric(out[cols["price"]], errors="coerce")
    cost  = pd.to_numeric(out[cols["cost"]], errors="coerce")

    # Core metrics
    out["days_on_hand"]     = (stock / sales).round(1)
    out["gross_margin_pct"] = ((price - cost) / price * 100).round(1)
    out["inventory_value"]  = (stock * cost).round(2)

    # Demand score (0-1, rank-based)
    out["demand_score"] = (
        sales.rank(pct=True).round(3)
    )

    # Price vs category median
    if cols.get("category"):
        cat_median = out.groupby(cols["category"])[cols["price"]].transform("median")
        out["price_vs_cat_median"] = (price / cat_median).round(3)
    else:
        out["price_vs_cat_median"] = (price / price.median()).round(3)

    # Lead time from supplier (for stockout risk refinement)
    lead_time = pd.to_numeric(out.get(cols.get("lead_time", ""), pd.Series([14]*len(out))), errors="coerce").fillna(14)

    # ── Opportunity classification ─────────────────────────────────────────
    def classify(row):
        doh   = row["days_on_hand"]
        dem   = row["demand_score"]
        pvcm  = row["price_vs_cat_median"]
        lt    = lead_time[row.name] if cols.get("lead_time") else 14

        # Stockout risk: days on hand < lead time + buffer
        if doh < (lt + STOCKOUT_RISK_DAYS):
            return "STOCKOUT_RISK"
        # Overstock: too many days of supply
        if doh > OVERSTOCK_DAYS:
            return "OVERSTOCK"
        # Reprice opportunity: high demand but priced below category median
        if dem >= REPRICE_DEMAND_THRESHOLD and pvcm < 0.95:
            return "REPRICE_UP"
        return "OK"

    out["opportunity_type"] = out.apply(classify, axis=1)

    # ── Opportunity score (0-100) ──────────────────────────────────────────
    # Higher = more urgent action needed
    def score(row):
        doh  = row["days_on_hand"]
        dem  = row["demand_score"]
        pvcm = row["price_vs_cat_median"]
        otype = row["opportunity_type"]

        if otype == "STOCKOUT_RISK":
            # Urgency: lower days = higher score
            s = max(0, 100 - (doh / STOCKOUT_RISK_DAYS) * 50)
            s += dem * 30   # more urgent if high demand
        elif otype == "OVERSTOCK":
            # Urgency: more days over threshold = higher score
            s = min(100, ((doh - OVERSTOCK_DAYS) / OVERSTOCK_DAYS) * 70)
            s += (1 - dem) * 30   # more urgent if slow-moving
        elif otype == "REPRICE_UP":
            # Opportunity: high demand + big gap below median
            s = dem * 60 + (1 - pvcm) * 40
        else:
            s = 0

        return round(min(100, max(0, s)), 1)

    out["opportunity_score"] = out.apply(score, axis=1)

    return out


# ─────────────────────────────────────────────────────────────────────────────
# STEP 3 — AI EXECUTIVE SUMMARY (Claude API)
# ─────────────────────────────────────────────────────────────────────────────

def get_ai_summary(df: pd.DataFrame, cols: dict) -> str:
    """
    Ask Claude to write a 3-sentence executive summary of the inventory situation.
    Designed for non-technical leadership — no jargon, just actions.
    """
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        return "(Set ANTHROPIC_API_KEY to enable AI summary)"

    overstock     = df[df["opportunity_type"] == "OVERSTOCK"]
    stockout      = df[df["opportunity_type"] == "STOCKOUT_RISK"]
    reprice       = df[df["opportunity_type"] == "REPRICE_UP"]

    top_overstock = overstock.nlargest(3, "inventory_value")[[cols["name"],"days_on_hand","inventory_value"]].to_dict("records")
    top_stockout  = stockout.nsmallest(3, "days_on_hand")[[cols["name"],"days_on_hand"]].to_dict("records")
    top_reprice   = reprice.nlargest(3, "opportunity_score")[[cols["name"],"demand_score","price_vs_cat_median"]].to_dict("records")

    prompt = f"""You are a supply chain analyst writing a briefing for a sales VP.
Write exactly 3 sentences. No bullet points. Plain English. Be specific with product names.

Data:
- Total SKUs analyzed: {len(df)}
- Overstock items ({len(overstock)}): {top_overstock}
- Stockout risk items ({len(stockout)}): {top_stockout}
- Reprice opportunities ({len(reprice)}): {top_reprice}
- Total inventory value at risk (overstock): ${overstock['inventory_value'].sum():,.0f}

Write the 3-sentence briefing now. Start with the most urgent issue."""

    try:
        client = anthropic.Anthropic()
        response = client.messages.create(
            model="claude-sonnet-4-20250514",
            max_tokens=250,
            messages=[{"role": "user", "content": prompt}],
        )
        return response.content[0].text.strip()
    except Exception as e:
        return f"(AI summary unavailable: {e})"


# ─────────────────────────────────────────────────────────────────────────────
# STEP 4 — TERMINAL REPORT
# ─────────────────────────────────────────────────────────────────────────────

ICONS = {
    "OVERSTOCK":     "🔴 OVERSTOCK",
    "STOCKOUT_RISK": "🟡 STOCKOUT RISK",
    "REPRICE_UP":    "🟢 REPRICE UP",
    "OK":            "✅ OK",
}

def print_terminal_report(df: pd.DataFrame, cols: dict, top_n: int, summary: str) -> None:
    total    = len(df)
    overstock  = (df["opportunity_type"] == "OVERSTOCK").sum()
    stockout   = (df["opportunity_type"] == "STOCKOUT_RISK").sum()
    reprice    = (df["opportunity_type"] == "REPRICE_UP").sum()
    ok         = (df["opportunity_type"] == "OK").sum()
    total_val  = df["inventory_value"].sum()
    risk_val   = df[df["opportunity_type"] == "OVERSTOCK"]["inventory_value"].sum()

    print("\n" + "=" * 65)
    print("  INVENTORY OPPORTUNITY FINDER — EXECUTIVE SUMMARY")
    print("=" * 65)
    print(f"  Total SKUs analyzed    : {total}")
    print(f"  Total inventory value  : ${total_val:,.0f}")
    print(f"  Capital at risk (overstock): ${risk_val:,.0f}")
    print(f"\n  🔴 Overstock items     : {overstock}")
    print(f"  🟡 Stockout risk       : {stockout}")
    print(f"  🟢 Reprice opportunity : {reprice}")
    print(f"  ✅ OK                  : {ok}")
    print("-" * 65)
    print(f"  AI BRIEFING:\n  {summary}")
    print("-" * 65)

    # Top opportunities by score
    opportunities = df[df["opportunity_type"] != "OK"].nlargest(top_n, "opportunity_score")
    print(f"\n  TOP {min(top_n, len(opportunities))} OPPORTUNITIES (ranked by urgency score)\n")

    for _, row in opportunities.iterrows():
        otype = row["opportunity_type"]
        name  = str(row[cols["name"]])[:30]
        score = row["opportunity_score"]
        doh   = row["days_on_hand"]
        margin= row["gross_margin_pct"]
        inv_v = row["inventory_value"]

        print(f"  {ICONS[otype]:<22}  Score: {score:>5.1f}")
        print(f"    {name}")
        print(f"    Days on hand: {doh:.0f}  |  Margin: {margin:.1f}%  |  Inv. Value: ${inv_v:,.0f}")

        if otype == "OVERSTOCK":
            excess_units = int(row[cols["stock"]] - (OVERSTOCK_DAYS * row["demand_score"] * 10))
            print(f"    → Action: Run promotion or return to supplier. ~{excess_units} excess units.")
        elif otype == "STOCKOUT_RISK":
            print(f"    → Action: Reorder NOW. ~{doh:.0f} days of stock remaining.")
        elif otype == "REPRICE_UP":
            suggested = round(row[cols["price"]] * 1.08, 2)
            print(f"    → Action: Test price increase to ${suggested:,.2f} (+8%)")
        print()

    print("=" * 65 + "\n")


# ─────────────────────────────────────────────────────────────────────────────
# STEP 5 — EXCEL OUTPUT
# ─────────────────────────────────────────────────────────────────────────────

def _styles():
    thin   = Side(border_style="thin", color=COLORS["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    return {
        "h_font":  Font(bold=True, color=COLORS["header_text"], size=11, name="Arial"),
        "d_font":  Font(size=10, name="Arial"),
        "b_font":  Font(bold=True, size=10, name="Arial"),
        "h_fill":  PatternFill("solid", start_color=COLORS["header_bg"]),
        "o_fill":  PatternFill("solid", start_color=COLORS["overstock"]),
        "s_fill":  PatternFill("solid", start_color=COLORS["stockout"]),
        "r_fill":  PatternFill("solid", start_color=COLORS["reprice"]),
        "n_fill":  PatternFill("solid", start_color=COLORS["neutral"]),
        "d_fill":  PatternFill("solid", start_color=COLORS["dashboard_bg"]),
        "border":  border,
        "center":  Alignment(horizontal="center", vertical="center"),
        "wrap":    Alignment(wrap_text=True, vertical="top"),
    }

TYPE_FILL_KEY = {
    "OVERSTOCK":    "o_fill",
    "STOCKOUT_RISK":"s_fill",
    "REPRICE_UP":   "r_fill",
    "OK":           "n_fill",
}

def _write_opportunities_sheet(wb: Workbook, df: pd.DataFrame, cols: dict) -> None:
    ws = wb.active
    ws.title = "Opportunities"
    s = _styles()

    display_cols = [
        (cols["sku"],            "SKU"),
        (cols["name"],           "Product"),
        (cols["category"],       "Category"),
        ("opportunity_type",     "Opportunity"),
        ("opportunity_score",    "Score"),
        ("days_on_hand",         "Days On Hand"),
        (cols["stock"],          "Units In Stock"),
        (cols["daily_sales"],    "Avg Daily Sales"),
        (cols["price"],          "Sale Price ($)"),
        (cols["cost"],           "Unit Cost ($)"),
        ("gross_margin_pct",     "Margin (%)"),
        ("inventory_value",      "Inventory Value ($)"),
        ("price_vs_cat_median",  "Price vs. Category Median"),
        ("demand_score",         "Demand Score"),
        (cols.get("region",""),  "Region"),
    ]
    display_cols = [(c, h) for c, h in display_cols if c and c in df.columns]

    # Header row
    for ci, (_, h) in enumerate(display_cols, 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font = s["h_font"]; cell.fill = s["h_fill"]
        cell.alignment = s["center"]; cell.border = s["border"]

    # Sort by: opportunity type priority, then score desc
    type_order = {"STOCKOUT_RISK": 0, "OVERSTOCK": 1, "REPRICE_UP": 2, "OK": 3}
    df_sorted = df.copy()
    df_sorted["_sort"] = df_sorted["opportunity_type"].map(type_order)
    df_sorted = df_sorted.sort_values(["_sort", "opportunity_score"], ascending=[True, False])

    for ri, (_, row) in enumerate(df_sorted.iterrows(), 2):
        otype    = str(row["opportunity_type"])
        row_fill = s[TYPE_FILL_KEY.get(otype, "n_fill")]

        for ci, (col, _) in enumerate(display_cols, 1):
            val = row.get(col, "")
            if pd.isna(val): val = ""
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = s["d_font"]; cell.border = s["border"]
            # Color only the opportunity type column
            if col == "opportunity_type":
                cell.fill = row_fill
                cell.font = Font(bold=True, size=10, name="Arial")
            if col in (cols.get("price",""), cols.get("cost","")):
                cell.number_format = "$#,##0.00"
            if col == "inventory_value":
                cell.number_format = "$#,##0.00"
            if col == "gross_margin_pct":
                cell.number_format = '0.0"%"'

    # Column widths
    widths = {"SKU": 10, "Product": 24, "Category": 14, "Opportunity": 16,
              "Score": 8, "Days On Hand": 13, "Units In Stock": 15,
              "Avg Daily Sales": 16, "Sale Price ($)": 14, "Unit Cost ($)": 13,
              "Margin (%)": 11, "Inventory Value ($)": 20,
              "Price vs. Category Median": 22, "Demand Score": 14, "Region": 10}
    for ci, (_, h) in enumerate(display_cols, 1):
        ws.column_dimensions[get_column_letter(ci)].width = widths.get(h, 14)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(display_cols))}1"


def _write_dashboard_sheet(wb: Workbook, df: pd.DataFrame, cols: dict, summary: str) -> None:
    ws = wb.create_sheet("Dashboard")
    s = _styles()

    # Title
    ws["A1"] = "INVENTORY OPPORTUNITIES — DASHBOARD"
    ws["A1"].font = Font(bold=True, size=14, color=COLORS["header_bg"], name="Arial")
    ws.merge_cells("A1:F1")

    # AI Summary box
    ws["A3"] = "AI Executive Briefing"
    ws["A3"].font = Font(bold=True, size=11, name="Arial", color=COLORS["header_bg"])
    ws["A4"] = summary
    ws["A4"].alignment = Alignment(wrap_text=True, vertical="top")
    ws["A4"].font = Font(size=10, name="Arial", italic=True)
    ws.merge_cells("A4:F4")
    ws.row_dimensions[4].height = 55

    # KPI section
    kpis = [
        ("Total SKUs",            len(df)),
        ("Total Inventory Value", f"${df['inventory_value'].sum():,.0f}"),
        ("Capital at Risk (Overstock)", f"${df[df['opportunity_type']=='OVERSTOCK']['inventory_value'].sum():,.0f}"),
        ("Stockout Risk Items",   (df["opportunity_type"] == "STOCKOUT_RISK").sum()),
        ("Reprice Opportunities", (df["opportunity_type"] == "REPRICE_UP").sum()),
    ]
    ws["A6"] = "KEY METRICS"
    ws["A6"].font = Font(bold=True, size=11, name="Arial", color=COLORS["header_bg"])

    for i, (label, value) in enumerate(kpis, 7):
        lc = ws.cell(row=i, column=1, value=label)
        lc.font = Font(bold=True, name="Arial", size=10)
        vc = ws.cell(row=i, column=2, value=value)
        vc.font = Font(name="Arial", size=10)
        lc.fill = vc.fill = s["d_fill"]

    # Category breakdown
    if cols.get("category"):
        ws["D6"] = "BREAKDOWN BY CATEGORY"
        ws["D6"].font = Font(bold=True, size=11, name="Arial", color=COLORS["header_bg"])
        ws["D7"] = "Category"
        ws["E7"] = "Items"
        ws["F7"] = "Inv. Value ($)"
        for cell in [ws["D7"], ws["E7"], ws["F7"]]:
            cell.font = s["h_font"]; cell.fill = s["h_fill"]

        cat_summary = (
            df.groupby(cols["category"])
            .agg(items=(cols["sku"], "count"), inv_value=("inventory_value", "sum"))
            .reset_index()
            .sort_values("inv_value", ascending=False)
        )
        for i, (_, row) in enumerate(cat_summary.iterrows(), 8):
            ws.cell(row=i, column=4, value=row[cols["category"]]).font = Font(name="Arial", size=10)
            ws.cell(row=i, column=5, value=row["items"]).font = Font(name="Arial", size=10)
            c = ws.cell(row=i, column=6, value=round(row["inv_value"], 2))
            c.font = Font(name="Arial", size=10)
            c.number_format = "$#,##0.00"

    # Opportunity type summary
    ws["A14"] = "OPPORTUNITIES BREAKDOWN"
    ws["A14"].font = Font(bold=True, size=11, name="Arial", color=COLORS["header_bg"])

    opp_counts = df["opportunity_type"].value_counts()
    fill_map = {"OVERSTOCK": s["o_fill"], "STOCKOUT_RISK": s["s_fill"],
                "REPRICE_UP": s["r_fill"], "OK": s["n_fill"]}
    for i, (otype, count) in enumerate(opp_counts.items(), 15):
        lc = ws.cell(row=i, column=1, value=otype)
        lc.font = Font(bold=True, name="Arial", size=10)
        lc.fill = fill_map.get(otype, s["n_fill"])
        vc = ws.cell(row=i, column=2, value=count)
        vc.font = Font(name="Arial", size=10)

    for col, w in [("A", 30), ("B", 18), ("C", 5), ("D", 20), ("E", 10), ("F", 18)]:
        ws.column_dimensions[col].width = w


def _write_raw_sheet(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Raw Analysis")
    s = _styles()

    cols_out = [c for c in df.columns if not c.startswith("_")]
    display  = [c.replace("_", " ").title() for c in cols_out]

    for ci, h in enumerate(display, 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font = s["h_font"]; cell.fill = s["h_fill"]
        cell.alignment = s["center"]; cell.border = s["border"]

    for ri, (_, row) in enumerate(df.iterrows(), 2):
        for ci, col in enumerate(cols_out, 1):
            val = row[col]
            if pd.isna(val): val = ""
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = s["d_font"]; cell.border = s["border"]

    for ci in range(1, len(cols_out) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 16

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols_out))}1"


def write_excel_output(df: pd.DataFrame, cols: dict, summary: str, path: str) -> None:
    print(f"\n[info] Writing Excel output...")
    wb = Workbook()
    _write_opportunities_sheet(wb, df, cols)
    _write_dashboard_sheet(wb, df, cols, summary)
    _write_raw_sheet(wb, df)
    wb.save(path)
    print(f"[info] Saved: {path}")


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Inventory Opportunity Finder")
    parser.add_argument("--input",  "-i", help="Input inventory Excel or CSV")
    parser.add_argument("--output", "-o", default=OUTPUT_FILE, help="Output Excel path")
    parser.add_argument("--top",    "-t", type=int, default=8, help="Top N opportunities to show (default: 8)")
    args = parser.parse_args()

    # Input
    if args.input:
        input_path = args.input
    else:
        print("[info] No input file — generating demo inventory.")
        input_path = generate_demo_inventory()

    # Load
    print(f"\n[info] Loading: {input_path}")
    df_raw = pd.read_excel(input_path) if input_path.endswith((".xlsx", ".xls")) \
             else pd.read_csv(input_path)
    df_raw.columns = [str(c).strip() for c in df_raw.columns]
    print(f"[info] Loaded {len(df_raw)} SKUs × {len(df_raw.columns)} columns")

    # Detect columns
    cols = detect_columns(df_raw)
    missing = [r for r in ["sku", "name", "stock", "daily_sales", "price", "cost"] if not cols.get(r)]
    if missing:
        raise ValueError(f"Could not detect required columns: {missing}. "
                         f"Detected: {cols}")
    print(f"[info] Column mapping: {cols}")

    # Calculate metrics
    df_analyzed = calculate_metrics(df_raw, cols)

    # AI summary
    print("[info] Generating AI executive summary...")
    summary = get_ai_summary(df_analyzed, cols)

    # Terminal report
    print_terminal_report(df_analyzed, cols, args.top, summary)

    # Excel output
    write_excel_output(df_analyzed, cols, summary, args.output)
    print(f"\n[done] {args.output} ready.\n")


if __name__ == "__main__":
    main()
