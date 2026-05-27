"""
inventory_opportunity_finder_zoho.py
─────────────────────────────────────────────────────────────────────────────
Versión Zoho del analizador de oportunidades de inventario.

En lugar de leer un Excel local, obtiene datos directamente desde
Zoho Inventory usando OAuth 2.0 con refresh token:
  - Items endpoint   → stock, precios, costo
  - Sales Orders     → últimos N días para calcular velocidad de venta diaria

Oportunidades detectadas:
  🔴 OVERSTOCK      — exceso de stock, capital inmovilizado
  🟡 STOCKOUT RISK  — stock bajo, reordenar pronto
  🟢 REPRICE UP     — alta demanda + precio bajo = margen perdido

Salida:
  1. Reporte en terminal
  2. inventory_opportunities_zoho.xlsx — Excel con 3 hojas
  3. (opcional) Writeback a Zoho Inventory — actualiza descripción de items no-OK

Usage:
  python inventory_opportunity_finder_zoho.py
  python inventory_opportunity_finder_zoho.py --days 60 --top 10
  python inventory_opportunity_finder_zoho.py --output reporte.xlsx
  python inventory_opportunity_finder_zoho.py --writeback

Variables de entorno requeridas:
  ZOHO_CLIENT_ID
  ZOHO_CLIENT_SECRET
  ZOHO_REFRESH_TOKEN
  ZOHO_ORG_ID          (ID de organización en Zoho Inventory)

Variables opcionales:
  ZOHO_ACCOUNTS_URL    (default: https://accounts.zoho.com)
  ZOHO_API_BASE_URL    (default: https://www.zohoapis.com)

Requirements:
  pip install pandas openpyxl anthropic requests python-dotenv
"""

import os
import re
import sys
import time
import fcntl
import argparse
from pathlib import Path
from datetime import datetime, timedelta

from dotenv import load_dotenv

# Carga el .env desde la raíz del proyecto (un nivel arriba de este script)
load_dotenv(Path(__file__).resolve().parent.parent / ".env")

import pandas as pd
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
import anthropic

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

OVERSTOCK_DAYS           = 90
STOCKOUT_RISK_DAYS       = 14
REPRICE_DEMAND_THRESHOLD = 0.70

SCORE_WEIGHTS = {
    "days_on_hand":    0.40,
    "demand_velocity": 0.35,
    "price_position":  0.25,
}

COLORS = {
    "header_bg":    "1F4E79",
    "header_text":  "FFFFFF",
    "overstock":    "F4CCCC",
    "stockout":     "FFF2CC",
    "reprice":      "C6EFCE",
    "neutral":      "F2F2F2",
    "border":       "BFBFBF",
    "dashboard_bg": "EBF3FB",
}

OUTPUT_FILE = "inventory_opportunities_zoho.xlsx"


# ─────────────────────────────────────────────────────────────────────────────
# WRITE LOCK
# ─────────────────────────────────────────────────────────────────────────────

class WriteLock:
    """
    Previene que dos instancias del script ejecuten un writeback en paralelo.
    Usa fcntl.flock (advisory lock) — se libera automáticamente si el proceso muere.
    """

    def __init__(self, path: str):
        self._path = path
        self._fh   = None

    def __enter__(self):
        self._fh = open(self._path, "w")
        try:
            fcntl.flock(self._fh, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            self._fh.close()
            raise SystemExit(
                f"\n[lock] Otra instancia ya está ejecutando un writeback "
                f"({self._path}).\nEspera que termine e intenta de nuevo."
            )
        return self

    def __exit__(self, *_):
        if self._fh:
            fcntl.flock(self._fh, fcntl.LOCK_UN)
            self._fh.close()
            try:
                os.unlink(self._path)
            except OSError:
                pass


# ─────────────────────────────────────────────────────────────────────────────
# ZOHO AUTH
# ─────────────────────────────────────────────────────────────────────────────

class ZohoAuth:
    """Gestiona el token OAuth 2.0 usando refresh token."""

    def __init__(self):
        self.client_id     = os.environ["ZOHO_CLIENT_ID"]
        self.client_secret = os.environ["ZOHO_CLIENT_SECRET"]
        self.refresh_token = os.environ["ZOHO_REFRESH_TOKEN"]
        self.org_id        = os.environ["ZOHO_ORG_ID"]
        self.accounts_url  = os.environ.get("ZOHO_ACCOUNTS_URL", "https://accounts.zoho.com")
        self.api_base      = os.environ.get("ZOHO_API_BASE_URL", "https://www.zohoapis.com")
        self._access_token = None
        self._expires_at   = 0

    def access_token(self) -> str:
        if time.time() < self._expires_at - 60:
            return self._access_token
        return self._refresh()

    def _refresh(self) -> str:
        resp = requests.post(
            f"{self.accounts_url}/oauth/v2/token",
            params={
                "grant_type":    "refresh_token",
                "client_id":     self.client_id,
                "client_secret": self.client_secret,
                "refresh_token": self.refresh_token,
            },
            timeout=30,
        )
        resp.raise_for_status()
        data = resp.json()
        if "access_token" not in data:
            raise RuntimeError(f"Token refresh failed: {data}")
        self._access_token = data["access_token"]
        self._expires_at   = time.time() + data.get("expires_in", 3600)
        print("[zoho] Access token refreshed.")
        return self._access_token

    def inv_headers(self) -> dict:
        return {"Authorization": f"Zoho-oauthtoken {self.access_token()}"}

    def inv_params(self, extra: dict = None) -> dict:
        base = {"organization_id": self.org_id}
        if extra:
            base.update(extra)
        return base


# ─────────────────────────────────────────────────────────────────────────────
# STEP 1 — FETCH ITEMS FROM ZOHO INVENTORY
# ─────────────────────────────────────────────────────────────────────────────

def fetch_inventory_items(auth: ZohoAuth) -> pd.DataFrame:
    """
    Descarga todos los items de Zoho Inventory con paginación.
    Campos obtenidos: item_id, name, category, stock, cost, price, reorder_level.
    """
    print("\n" + "=" * 60)
    print("STEP 1a — FETCHING ITEMS FROM ZOHO INVENTORY")
    print("=" * 60)

    url       = f"{auth.api_base}/inventory/v1/items"
    all_items = []
    page      = 1

    while True:
        params = auth.inv_params({"page": page, "per_page": 200})
        resp   = requests.get(url, headers=auth.inv_headers(), params=params, timeout=30)
        resp.raise_for_status()
        body  = resp.json()
        items = body.get("items", [])
        if not items:
            break

        for item in items:
            all_items.append({
                "SKU":                item.get("sku") or item.get("item_id", ""),
                "Product Name":       item.get("name", ""),
                "Category":           item.get("category_name", "Uncategorized"),
                "Units In Stock":     item.get("actual_available_stock", 0),
                "Unit Cost ($)":      item.get("purchase_rate", 0),
                "Sale Price ($)":     item.get("rate", 0),
                "Reorder Level":      item.get("reorder_level", 0),
                "Last Restock Date":  item.get("last_modified_time", "")[:10] if item.get("last_modified_time") else "",
                "Supplier Lead Time (days)": item.get("lead_time_for_purchase", 14),
                "_item_id":           item.get("item_id", ""),
                # Timestamp completo para optimistic locking en writeback
                "_modified_time":     item.get("last_modified_time", ""),
            })

        print(f"  Page {page}: {len(items)} items (total: {len(all_items)})")

        page_context = body.get("page_context", {})
        if not page_context.get("has_more_page", False):
            break
        page += 1

    if not all_items:
        raise ValueError("No items found in Zoho Inventory.")

    df = pd.DataFrame(all_items)
    print(f"  Total items: {len(df)}")
    return df


# ─────────────────────────────────────────────────────────────────────────────
# STEP 2 — CALCULATE SALES VELOCITY FROM SALES ORDERS
# ─────────────────────────────────────────────────────────────────────────────

def fetch_sales_velocity(auth: ZohoAuth, days: int) -> dict:
    """
    Obtiene las órdenes de venta de los últimos `days` días y calcula
    la cantidad vendida por item (para derivar avg_daily_sales).

    Retorna: dict {item_id: avg_daily_sales}
    """
    print("\n" + "=" * 60)
    print(f"STEP 1b — FETCHING SALES VELOCITY (last {days} days)")
    print("=" * 60)

    date_from = (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d")
    url       = f"{auth.api_base}/inventory/v1/salesorders"
    item_qty: dict[str, float] = {}
    page      = 1

    while True:
        params = auth.inv_params({
            "date_from": date_from,
            "status":    "confirmed",
            "page":      page,
            "per_page":  200,
        })
        resp = requests.get(url, headers=auth.inv_headers(), params=params, timeout=30)
        resp.raise_for_status()
        body   = resp.json()
        orders = body.get("salesorders", [])
        if not orders:
            break

        # Para cada orden, obtener el detalle con line_items
        for order in orders:
            order_id = order.get("salesorder_id", "")
            detail_resp = requests.get(
                f"{auth.api_base}/inventory/v1/salesorders/{order_id}",
                headers=auth.inv_headers(),
                params={"organization_id": auth.org_id},
                timeout=30,
            )
            if detail_resp.status_code != 200:
                continue
            detail = detail_resp.json().get("salesorder", {})
            for line in detail.get("line_items", []):
                iid = line.get("item_id", "")
                qty = float(line.get("quantity", 0) or 0)
                item_qty[iid] = item_qty.get(iid, 0.0) + qty

        print(f"  Page {page}: {len(orders)} orders processed")

        page_context = body.get("page_context", {})
        if not page_context.get("has_more_page", False):
            break
        page += 1

    # Convertir a avg_daily_sales
    velocity = {iid: round(qty / days, 3) for iid, qty in item_qty.items()}
    print(f"  Velocity data: {len(velocity)} items with sales history")
    return velocity


# ─────────────────────────────────────────────────────────────────────────────
# STEP 3 — BUILD ANALYSIS DATAFRAME
# ─────────────────────────────────────────────────────────────────────────────

def build_dataframe(items_df: pd.DataFrame, velocity: dict) -> pd.DataFrame:
    """Combina items con velocidad de ventas. Items sin historial → 0.01 (evita div/0)."""
    items_df["Avg Daily Sales"] = items_df["_item_id"].map(velocity).fillna(0.01)
    # _item_id se preserva con prefijo _ para uso en writeback; las hojas Excel lo omiten.

    for col in ("Units In Stock", "Unit Cost ($)", "Sale Price ($)",
                "Reorder Level", "Supplier Lead Time (days)"):
        items_df[col] = pd.to_numeric(items_df[col], errors="coerce").fillna(0)

    return items_df


# ─────────────────────────────────────────────────────────────────────────────
# STEP 4 — CALCULATE METRICS
# ─────────────────────────────────────────────────────────────────────────────

COLUMN_MAP = {
    "sku":        "SKU",
    "name":       "Product Name",
    "category":   "Category",
    "stock":      "Units In Stock",
    "daily_sales":"Avg Daily Sales",
    "cost":       "Unit Cost ($)",
    "price":      "Sale Price ($)",
    "restock":    "Last Restock Date",
    "lead_time":  "Supplier Lead Time (days)",
}


def calculate_metrics(df: pd.DataFrame) -> pd.DataFrame:
    out   = df.copy()
    stock = out["Units In Stock"]
    sales = out["Avg Daily Sales"].clip(lower=0.01)
    price = pd.to_numeric(out["Sale Price ($)"], errors="coerce")
    cost  = pd.to_numeric(out["Unit Cost ($)"], errors="coerce")

    out["days_on_hand"]     = (stock / sales).round(1)
    out["gross_margin_pct"] = ((price - cost) / price * 100).round(1)
    out["inventory_value"]  = (stock * cost).round(2)
    out["demand_score"]     = sales.rank(pct=True).round(3)

    cat_median = out.groupby("Category")["Sale Price ($)"].transform("median")
    out["price_vs_cat_median"] = (price / cat_median).round(3)

    lead_time = pd.to_numeric(out["Supplier Lead Time (days)"], errors="coerce").fillna(14)

    def classify(row):
        doh  = row["days_on_hand"]
        dem  = row["demand_score"]
        pvcm = row["price_vs_cat_median"]
        lt   = lead_time[row.name]
        if doh < (lt + STOCKOUT_RISK_DAYS):
            return "STOCKOUT_RISK"
        if doh > OVERSTOCK_DAYS:
            return "OVERSTOCK"
        if dem >= REPRICE_DEMAND_THRESHOLD and pvcm < 0.95:
            return "REPRICE_UP"
        return "OK"

    out["opportunity_type"] = out.apply(classify, axis=1)

    def score(row):
        doh   = row["days_on_hand"]
        dem   = row["demand_score"]
        pvcm  = row["price_vs_cat_median"]
        otype = row["opportunity_type"]

        if otype == "STOCKOUT_RISK":
            s = max(0, 100 - (doh / STOCKOUT_RISK_DAYS) * 50)
            s += dem * 30
        elif otype == "OVERSTOCK":
            s = min(100, ((doh - OVERSTOCK_DAYS) / OVERSTOCK_DAYS) * 70)
            s += (1 - dem) * 30
        elif otype == "REPRICE_UP":
            s = dem * 60 + (1 - pvcm) * 40
        else:
            s = 0
        return round(min(100, max(0, s)), 1)

    out["opportunity_score"] = out.apply(score, axis=1)
    return out


# ─────────────────────────────────────────────────────────────────────────────
# STEP 5 — AI EXECUTIVE SUMMARY (Claude API)
# ─────────────────────────────────────────────────────────────────────────────

def get_ai_summary(df: pd.DataFrame) -> str:
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        return "(Set ANTHROPIC_API_KEY to enable AI summary)"

    overstock = df[df["opportunity_type"] == "OVERSTOCK"]
    stockout  = df[df["opportunity_type"] == "STOCKOUT_RISK"]
    reprice   = df[df["opportunity_type"] == "REPRICE_UP"]

    top_overstock = overstock.nlargest(3, "inventory_value")[
        ["Product Name", "days_on_hand", "inventory_value"]].to_dict("records")
    top_stockout  = stockout.nsmallest(3, "days_on_hand")[
        ["Product Name", "days_on_hand"]].to_dict("records")
    top_reprice   = reprice.nlargest(3, "opportunity_score")[
        ["Product Name", "demand_score", "price_vs_cat_median"]].to_dict("records")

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
# STEP 6 — TERMINAL REPORT
# ─────────────────────────────────────────────────────────────────────────────

ICONS = {
    "OVERSTOCK":     "🔴 OVERSTOCK",
    "STOCKOUT_RISK": "🟡 STOCKOUT RISK",
    "REPRICE_UP":    "🟢 REPRICE UP",
    "OK":            "✅ OK",
}


def print_terminal_report(df: pd.DataFrame, top_n: int, summary: str) -> None:
    total     = len(df)
    overstock = (df["opportunity_type"] == "OVERSTOCK").sum()
    stockout  = (df["opportunity_type"] == "STOCKOUT_RISK").sum()
    reprice   = (df["opportunity_type"] == "REPRICE_UP").sum()
    ok        = (df["opportunity_type"] == "OK").sum()
    total_val = df["inventory_value"].sum()
    risk_val  = df[df["opportunity_type"] == "OVERSTOCK"]["inventory_value"].sum()

    print("\n" + "=" * 65)
    print("  INVENTORY OPPORTUNITY FINDER — ZOHO EDITION")
    print("=" * 65)
    print(f"  Total SKUs analizados      : {total}")
    print(f"  Valor total de inventario  : ${total_val:,.0f}")
    print(f"  Capital en riesgo (overstock): ${risk_val:,.0f}")
    print(f"\n  🔴 Overstock               : {overstock}")
    print(f"  🟡 Riesgo de stockout      : {stockout}")
    print(f"  🟢 Oportunidad de repricing: {reprice}")
    print(f"  ✅ OK                       : {ok}")
    print("-" * 65)
    print(f"  BRIEFING AI:\n  {summary}")
    print("-" * 65)

    opportunities = df[df["opportunity_type"] != "OK"].nlargest(top_n, "opportunity_score")
    print(f"\n  TOP {min(top_n, len(opportunities))} OPORTUNIDADES (por score de urgencia)\n")

    for _, row in opportunities.iterrows():
        otype  = row["opportunity_type"]
        name   = str(row["Product Name"])[:30]
        score  = row["opportunity_score"]
        doh    = row["days_on_hand"]
        margin = row["gross_margin_pct"]
        inv_v  = row["inventory_value"]

        print(f"  {ICONS[otype]:<22}  Score: {score:>5.1f}")
        print(f"    {name}")
        print(f"    Days on hand: {doh:.0f}  |  Margin: {margin:.1f}%  |  Inv. Value: ${inv_v:,.0f}")

        if otype == "OVERSTOCK":
            excess = int(row["Units In Stock"] - (OVERSTOCK_DAYS * row["demand_score"] * 10))
            print(f"    → Acción: Promoción o devolución al proveedor. ~{excess} unidades excedentes.")
        elif otype == "STOCKOUT_RISK":
            print(f"    → Acción: REORDENAR YA. ~{doh:.0f} días de stock restantes.")
        elif otype == "REPRICE_UP":
            suggested = round(row["Sale Price ($)"] * 1.08, 2)
            print(f"    → Acción: Probar aumento de precio a ${suggested:,.2f} (+8%)")
        print()

    print("=" * 65 + "\n")


# ─────────────────────────────────────────────────────────────────────────────
# STEP 7 — EXCEL OUTPUT
# ─────────────────────────────────────────────────────────────────────────────

def _styles():
    thin   = Side(border_style="thin", color=COLORS["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    return {
        "h_font": Font(bold=True, color=COLORS["header_text"], size=11, name="Arial"),
        "d_font": Font(size=10, name="Arial"),
        "b_font": Font(bold=True, size=10, name="Arial"),
        "h_fill": PatternFill("solid", start_color=COLORS["header_bg"]),
        "o_fill": PatternFill("solid", start_color=COLORS["overstock"]),
        "s_fill": PatternFill("solid", start_color=COLORS["stockout"]),
        "r_fill": PatternFill("solid", start_color=COLORS["reprice"]),
        "n_fill": PatternFill("solid", start_color=COLORS["neutral"]),
        "d_fill": PatternFill("solid", start_color=COLORS["dashboard_bg"]),
        "border": border,
        "center": Alignment(horizontal="center", vertical="center"),
    }


TYPE_FILL_KEY = {
    "OVERSTOCK":     "o_fill",
    "STOCKOUT_RISK": "s_fill",
    "REPRICE_UP":    "r_fill",
    "OK":            "n_fill",
}


def _write_opportunities_sheet(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.active
    ws.title = "Opportunities"
    s  = _styles()

    display_cols = [
        ("SKU",                   "SKU"),
        ("Product Name",          "Product"),
        ("Category",              "Category"),
        ("opportunity_type",      "Opportunity"),
        ("opportunity_score",     "Score"),
        ("days_on_hand",          "Days On Hand"),
        ("Units In Stock",        "Units In Stock"),
        ("Avg Daily Sales",       "Avg Daily Sales"),
        ("Sale Price ($)",        "Sale Price ($)"),
        ("Unit Cost ($)",         "Unit Cost ($)"),
        ("gross_margin_pct",      "Margin (%)"),
        ("inventory_value",       "Inventory Value ($)"),
        ("price_vs_cat_median",   "Price vs. Cat. Median"),
        ("demand_score",          "Demand Score"),
    ]
    display_cols = [(c, h) for c, h in display_cols if c in df.columns]

    for ci, (_, h) in enumerate(display_cols, 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font = s["h_font"]; cell.fill = s["h_fill"]
        cell.alignment = s["center"]; cell.border = s["border"]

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
            if col == "opportunity_type":
                cell.fill = row_fill
                cell.font = Font(bold=True, size=10, name="Arial")
            if col in ("Sale Price ($)", "Unit Cost ($)", "inventory_value"):
                cell.number_format = "$#,##0.00"
            if col == "gross_margin_pct":
                cell.number_format = '0.0"%"'

    widths = {"SKU": 12, "Product": 26, "Category": 14, "Opportunity": 16,
              "Score": 8, "Days On Hand": 13, "Units In Stock": 15,
              "Avg Daily Sales": 16, "Sale Price ($)": 14, "Unit Cost ($)": 13,
              "Margin (%)": 11, "Inventory Value ($)": 20,
              "Price vs. Cat. Median": 22, "Demand Score": 14}
    for ci, (_, h) in enumerate(display_cols, 1):
        ws.column_dimensions[get_column_letter(ci)].width = widths.get(h, 14)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(display_cols))}1"


def _write_dashboard_sheet(wb: Workbook, df: pd.DataFrame, summary: str) -> None:
    ws = wb.create_sheet("Dashboard")
    s  = _styles()

    ws["A1"] = "ZOHO INVENTORY — OPORTUNIDADES — DASHBOARD"
    ws["A1"].font = Font(bold=True, size=14, color=COLORS["header_bg"], name="Arial")
    ws.merge_cells("A1:F1")

    ws["A3"] = "AI Executive Briefing"
    ws["A3"].font = Font(bold=True, size=11, name="Arial", color=COLORS["header_bg"])
    ws["A4"] = summary
    ws["A4"].alignment = Alignment(wrap_text=True, vertical="top")
    ws["A4"].font = Font(size=10, name="Arial", italic=True)
    ws.merge_cells("A4:F4")
    ws.row_dimensions[4].height = 55

    kpis = [
        ("Total SKUs",                   len(df)),
        ("Valor Total Inventario",        f"${df['inventory_value'].sum():,.0f}"),
        ("Capital en Riesgo (Overstock)", f"${df[df['opportunity_type']=='OVERSTOCK']['inventory_value'].sum():,.0f}"),
        ("Items con Riesgo de Stockout",  (df["opportunity_type"] == "STOCKOUT_RISK").sum()),
        ("Oportunidades de Repricing",    (df["opportunity_type"] == "REPRICE_UP").sum()),
    ]
    ws["A6"] = "MÉTRICAS CLAVE"
    ws["A6"].font = Font(bold=True, size=11, name="Arial", color=COLORS["header_bg"])

    for i, (label, value) in enumerate(kpis, 7):
        lc = ws.cell(row=i, column=1, value=label)
        lc.font = Font(bold=True, name="Arial", size=10)
        vc = ws.cell(row=i, column=2, value=value)
        vc.font = Font(name="Arial", size=10)
        lc.fill = vc.fill = s["d_fill"]

    ws["D6"] = "POR CATEGORÍA"
    ws["D6"].font = Font(bold=True, size=11, name="Arial", color=COLORS["header_bg"])
    for col_letter, h in [("D", "Categoría"), ("E", "Items"), ("F", "Valor Inv. ($)")]:
        cell = ws[f"{col_letter}7"]
        cell.value = h; cell.font = s["h_font"]; cell.fill = s["h_fill"]

    cat_summary = (
        df.groupby("Category")
        .agg(items=("SKU", "count"), inv_value=("inventory_value", "sum"))
        .reset_index()
        .sort_values("inv_value", ascending=False)
    )
    for i, (_, row) in enumerate(cat_summary.iterrows(), 8):
        ws.cell(row=i, column=4, value=row["Category"]).font = Font(name="Arial", size=10)
        ws.cell(row=i, column=5, value=row["items"]).font    = Font(name="Arial", size=10)
        c = ws.cell(row=i, column=6, value=round(row["inv_value"], 2))
        c.font = Font(name="Arial", size=10); c.number_format = "$#,##0.00"

    ws["A14"] = "BREAKDOWN POR TIPO"
    ws["A14"].font = Font(bold=True, size=11, name="Arial", color=COLORS["header_bg"])

    opp_counts = df["opportunity_type"].value_counts()
    fill_map   = {
        "OVERSTOCK":     s["o_fill"], "STOCKOUT_RISK": s["s_fill"],
        "REPRICE_UP":    s["r_fill"], "OK":            s["n_fill"],
    }
    for i, (otype, count) in enumerate(opp_counts.items(), 15):
        lc = ws.cell(row=i, column=1, value=otype)
        lc.font = Font(bold=True, name="Arial", size=10); lc.fill = fill_map.get(otype, s["n_fill"])
        vc = ws.cell(row=i, column=2, value=count)
        vc.font = Font(name="Arial", size=10)

    for col, w in [("A", 32), ("B", 18), ("C", 5), ("D", 22), ("E", 10), ("F", 18)]:
        ws.column_dimensions[col].width = w


def _write_raw_sheet(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Raw Analysis")
    s  = _styles()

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


def write_excel_output(df: pd.DataFrame, summary: str, path: str) -> None:
    print(f"\n[info] Escribiendo Excel...")
    wb = Workbook()
    _write_opportunities_sheet(wb, df)
    _write_dashboard_sheet(wb, df, summary)
    _write_raw_sheet(wb, df)
    wb.save(path)
    print(f"[info] Guardado: {path}")


# ─────────────────────────────────────────────────────────────────────────────
# STEP 8 — WRITEBACK TO ZOHO INVENTORY (opcional)
# ─────────────────────────────────────────────────────────────────────────────

_ACTION_MESSAGES = {
    "OVERSTOCK":     "Promoción o devolución al proveedor.",
    "STOCKOUT_RISK": "REORDENAR YA — stock insuficiente para el lead time.",
    "REPRICE_UP":    "Probar aumento de precio (+8%).",
}


def writeback_to_zoho_inventory(auth: ZohoAuth, df: pd.DataFrame) -> None:
    """
    Para cada item con oportunidad detectada (no-OK), actualiza su campo
    `description` en Zoho Inventory con el tipo, score y acción recomendada.

    Endpoint: PUT /inventory/v1/items/{item_id}?organization_id=...
    Body:     {"description": "..."}
    """
    print("\n" + "=" * 60)
    print("STEP 8 — WRITEBACK TO ZOHO INVENTORY")
    print("=" * 60)

    if "_item_id" not in df.columns:
        print("  [error] _item_id no encontrado. Asegúrate de no haberlo eliminado del DataFrame.")
        return

    df_action = df[df["opportunity_type"] != "OK"].copy()
    if df_action.empty:
        print("  Sin oportunidades detectadas — writeback omitido.")
        return

    today         = datetime.now().strftime("%Y-%m-%d")
    total_ok      = 0
    total_err     = 0
    total_skipped = 0

    print(f"  Items a actualizar: {len(df_action)}\n")

    for _, row in df_action.iterrows():
        item_id    = str(row["_item_id"])
        otype      = str(row["opportunity_type"])
        score      = row["opportunity_score"]
        name       = str(row.get("Product Name", item_id))
        action     = _ACTION_MESSAGES.get(otype, "Revisar.")
        stored_mt  = str(row.get("_modified_time") or "")

        # Optimistic lock: verificar que nadie modificó el item desde el fetch
        if stored_mt:
            chk = requests.get(
                f"{auth.api_base}/inventory/v1/items/{item_id}",
                headers=auth.inv_headers(),
                params={"organization_id": auth.org_id},
                timeout=30,
            )
            if chk.status_code == 200:
                current_mt = chk.json().get("item", {}).get("last_modified_time", "")
                if current_mt and current_mt != stored_mt:
                    print(f"  ⚠️  {name[:35]:<35}  Conflicto: modificado externamente — saltando.")
                    total_skipped += 1
                    continue

        description = f"[ANÁLISIS {today} | {otype} | Score {score:.1f}] {action}"

        resp = requests.put(
            f"{auth.api_base}/inventory/v1/items/{item_id}",
            headers=auth.inv_headers(),
            params={"organization_id": auth.org_id},
            json={"description": description},
            timeout=30,
        )

        if resp.status_code in (200, 201):
            print(f"  ✅ {name[:35]:<35}  {otype}")
            total_ok += 1
        else:
            print(f"  ❌ {name[:35]:<35}  HTTP {resp.status_code}: {resp.text[:120]}")
            total_err += 1

    print("-" * 60)
    print(f"  Writeback complete — ✅ {total_ok} actualizados  "
          f"⚠️  {total_skipped} conflictos  ❌ {total_err} errores")


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Inventory Opportunity Finder — Zoho Inventory")
    parser.add_argument("--output",    "-o", default=OUTPUT_FILE, help="Archivo Excel de salida")
    parser.add_argument("--top",       "-t", type=int, default=8,
                        help="Top N oportunidades a mostrar (default: 8)")
    parser.add_argument("--days",      "-d", type=int, default=90,
                        help="Días de historial de ventas para calcular velocidad (default: 90)")
    parser.add_argument("--writeback", "-w", action="store_true",
                        help="Actualizar descripción de items con oportunidades en Zoho Inventory")
    args = parser.parse_args()

    for var in ("ZOHO_CLIENT_ID", "ZOHO_CLIENT_SECRET", "ZOHO_REFRESH_TOKEN", "ZOHO_ORG_ID"):
        if not os.environ.get(var):
            print(f"[error] Variable de entorno requerida no configurada: {var}")
            sys.exit(1)

    auth = ZohoAuth()

    # Obtener items
    items_df = fetch_inventory_items(auth)

    # Obtener velocidad de ventas
    velocity = fetch_sales_velocity(auth, days=args.days)

    # Combinar y calcular métricas
    df_combined = build_dataframe(items_df, velocity)
    df_analyzed = calculate_metrics(df_combined)

    # AI summary
    print("[info] Generando resumen ejecutivo con IA...")
    summary = get_ai_summary(df_analyzed)

    # Terminal report
    print_terminal_report(df_analyzed, args.top, summary)

    # Excel output
    write_excel_output(df_analyzed, summary, args.output)
    print(f"\n[done] {args.output} listo.\n")

    if args.writeback:
        lock_path = str(Path(__file__).parent / ".inventory_finder_zoho.lock")
        with WriteLock(lock_path):
            writeback_to_zoho_inventory(auth, df_analyzed)
    else:
        n_action = (df_analyzed["opportunity_type"] != "OK").sum()
        print(f"[info] Writeback omitido. "
              f"Usa --writeback para etiquetar {n_action} items con oportunidades en Zoho Inventory.\n")


if __name__ == "__main__":
    main()
