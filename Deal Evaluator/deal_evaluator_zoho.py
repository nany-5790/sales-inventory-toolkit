"""
deal_evaluator_zoho.py
─────────────────────────────────────────────────────────────────────────────
Versión Zoho del evaluador de deals.

En lugar de leer un Excel local de historial, obtiene los deals cerrados
(Closed Won) directamente desde Zoho CRM usando OAuth 2.0 con refresh token.

Flujo:
  1. Autentica contra Zoho CRM con refresh token
  2. Descarga deals en stage "Closed Won" como historial de precios
  3. Para cada deal, obtiene los productos asociados (line items)
  4. Evalúa el deal propuesto contra el historial histórico
  5. Genera comentario con Claude API
  6. Registra el resultado en Excel local (deal_log_zoho.xlsx)
  7. Opcionalmente crea una nota en el deal de Zoho CRM

Usage:
  # Evaluar un deal individual
  python deal_evaluator_zoho.py --product "Laptop" --qty 10 --price 1050

  # Modo batch desde CSV (columnas: product, quantity, price)
  python deal_evaluator_zoho.py --batch propuestas.csv

  # Sin argumentos: corre demo con los primeros 3 productos del historial
  python deal_evaluator_zoho.py

Variables de entorno requeridas:
  ZOHO_CLIENT_ID
  ZOHO_CLIENT_SECRET
  ZOHO_REFRESH_TOKEN

Variables opcionales:
  ZOHO_ACCOUNTS_URL        (default: https://accounts.zoho.com)
  ZOHO_API_BASE_URL        (default: https://www.zohoapis.com)
  ZOHO_DEAL_STAGE          (default: "Closed Won")
  ZOHO_PRICE_FIELD         (campo del deal con precio unitario, default: "Unit_Price")
  ZOHO_PRODUCT_FIELD       (campo del deal con nombre de producto, default: "Product_Name")
  ZOHO_QTY_FIELD           (campo del deal con cantidad, default: "Quantity")

Requirements:
  pip install pandas openpyxl anthropic requests python-dotenv
"""

import os
import re
import sys
import json
import time
import fcntl
import argparse
from pathlib import Path
from datetime import datetime
from typing import Optional

from dotenv import load_dotenv

# Carga el .env desde la raíz del proyecto (un nivel arriba de este script)
load_dotenv(Path(__file__).resolve().parent.parent / ".env")

import pandas as pd
import requests
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
import anthropic

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

DEFAULT_COST_BASIS: dict[str, float] = {
    "Laptop":   0.72,
    "Monitor":  0.68,
    "Mouse":    0.55,
    "Keyboard": 0.60,
}
FALLBACK_COST_BASIS = 0.70

THRESHOLDS = {
    "GREAT":   1.10,
    "GOOD":    1.02,
    "AVERAGE": 0.93,
    "BELOW":   0.85,
}

PRICE_ALERT_THRESHOLD = 0.15

COLORS = {
    "header_bg":   "1F4E79",
    "header_text": "FFFFFF",
    "great":       "C6EFCE",
    "good":        "E2EFDA",
    "average":     "FFF2CC",
    "below":       "FCE4D6",
    "reject":      "F4CCCC",
    "border":      "BFBFBF",
}

DEFAULT_LOG_FILE = "deal_log_zoho.xlsx"


# ─────────────────────────────────────────────────────────────────────────────
# WRITE LOCK
# ─────────────────────────────────────────────────────────────────────────────

class WriteLock:
    """
    Previene que dos instancias del script registren notas en paralelo sobre el mismo deal.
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
                f"\n[lock] Otra instancia ya está registrando una nota en Zoho "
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

    def headers(self) -> dict:
        return {"Authorization": f"Zoho-oauthtoken {self.access_token()}"}


# ─────────────────────────────────────────────────────────────────────────────
# STEP 1 — FETCH DEAL HISTORY FROM ZOHO CRM
# ─────────────────────────────────────────────────────────────────────────────

def fetch_deal_history(auth: ZohoAuth) -> pd.DataFrame:
    """
    Descarga todos los deals en stage "Closed Won" (configurable) y sus
    line items de productos para construir el historial de precios.

    Para cada deal se obtiene:
      - Nombre de producto (del line item o del campo configurable)
      - Precio unitario
      - Cantidad
      - Fecha de cierre

    Zoho CRM endpoint: GET /crm/v2/Deals
    Line items:        GET /crm/v2/Deals/{id}/Products
    """
    print("\n" + "=" * 60)
    print("STEP 1 — FETCHING DEAL HISTORY FROM ZOHO CRM")
    print("=" * 60)

    stage          = os.environ.get("ZOHO_DEAL_STAGE", "Closed Won")
    price_field    = os.environ.get("ZOHO_PRICE_FIELD", "Unit_Price")
    product_field  = os.environ.get("ZOHO_PRODUCT_FIELD", "Product_Name")
    qty_field      = os.environ.get("ZOHO_QTY_FIELD", "Quantity")

    # Campos base del deal que siempre pedimos
    base_fields = [
        "Deal_Name", "Stage", "Amount", "Closing_Date",
        "Account_Name", price_field, product_field, qty_field,
    ]
    # Deduplicar por si alguno ya está en los defaults
    fields = list(dict.fromkeys(base_fields))

    url          = f"{auth.api_base}/crm/v2/Deals"
    all_records  = []
    page         = 1

    while True:
        params = {
            "fields":   ",".join(fields),
            "criteria": f"(Stage:equals:{stage})",
            "page":     page,
            "per_page": 200,
        }
        resp = requests.get(url, headers=auth.headers(), params=params, timeout=30)

        if resp.status_code == 204:
            break  # No content
        resp.raise_for_status()
        body    = resp.json()
        records = body.get("data", [])
        if not records:
            break

        all_records.extend(records)
        print(f"  Page {page}: {len(records)} deals (total: {len(all_records)})")

        info = body.get("info", {})
        if not info.get("more_records", False):
            break
        page += 1

    if not all_records:
        print(f"  [warn] No deals found with stage '{stage}'. History will be empty.")
        return pd.DataFrame(columns=["product", "unit_price", "quantity", "closing_date"])

    # ── Intentar obtener line items por deal ──────────────────────────────────
    # Si el módulo tiene productos asociados, obtenemos precios por producto.
    # Si no, usamos los campos del deal directamente.
    history_rows = []
    print(f"  Fetching product line items for {len(all_records)} deals...")

    for deal in all_records:
        deal_id  = deal.get("id", "")
        deal_date = deal.get("Closing_Date", "")

        # Intentar obtener productos del subrecurso
        prod_resp = requests.get(
            f"{auth.api_base}/crm/v2/Deals/{deal_id}/Products",
            headers=auth.headers(),
            timeout=30,
        )

        if prod_resp.status_code == 200:
            prod_data = prod_resp.json().get("data", [])
            for item in prod_data:
                product_name = (
                    item.get("product", {}).get("name")
                    or item.get("Product_Name")
                    or item.get("name", "Unknown")
                )
                unit_price = float(item.get("unit_price") or item.get("Price") or 0)
                quantity   = float(item.get("quantity") or item.get("Quantity") or 1)
                if unit_price > 0:
                    history_rows.append({
                        "product":      str(product_name).strip(),
                        "unit_price":   unit_price,
                        "quantity":     quantity,
                        "closing_date": deal_date,
                    })
        else:
            # Fallback: usar campos del deal
            product_val = deal.get(product_field) or deal.get("Deal_Name", "Unknown")
            if isinstance(product_val, dict):
                product_val = product_val.get("name", "Unknown")

            price_val = deal.get(price_field) or deal.get("Amount")
            qty_val   = deal.get(qty_field, 1)

            if price_val:
                history_rows.append({
                    "product":      str(product_val).strip(),
                    "unit_price":   float(price_val or 0),
                    "quantity":     float(qty_val or 1),
                    "closing_date": deal_date,
                })

    df = pd.DataFrame(history_rows) if history_rows else pd.DataFrame(
        columns=["product", "unit_price", "quantity", "closing_date"]
    )
    print(f"  History built: {len(df)} product-deal records for analysis")
    return df


# ─────────────────────────────────────────────────────────────────────────────
# STEP 2 — HISTORICAL STATS
# ─────────────────────────────────────────────────────────────────────────────

def get_product_stats(df: pd.DataFrame, product: str) -> dict:
    """Estadísticas de precio histórico para un producto dado."""
    subset = df[df["product"].str.lower() == product.lower()].copy()

    if subset.empty:
        print(f"  [warn] No hay historial para '{product}'. Usando stats globales.")
        subset = df.copy()

    prices = pd.to_numeric(subset["unit_price"], errors="coerce").dropna()

    if prices.empty:
        # No hay datos: devolver stats vacías con valores neutros
        return {
            "product":  product,
            "n_deals":  0,
            "min":      0, "max":    0, "mean":   0,
            "median":   0, "p25":    0, "p75":    0, "std":    0,
        }

    return {
        "product":  product,
        "n_deals":  len(prices),
        "min":      prices.min(),
        "max":      prices.max(),
        "mean":     prices.mean(),
        "median":   prices.median(),
        "p25":      prices.quantile(0.25),
        "p75":      prices.quantile(0.75),
        "std":      prices.std(),
    }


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
    if cost_basis is None:
        cost_basis = DEFAULT_COST_BASIS.get(product, FALLBACK_COST_BASIS)

    median        = stats["median"]
    hist_min      = stats["min"]
    hist_max      = stats["max"]

    # Sin historial: dar veredicto neutro
    if median == 0:
        price_ratio = 1.0
    else:
        price_ratio = proposed_price / median

    total_value   = proposed_price * quantity
    cost_per_unit = proposed_price * cost_basis
    margin_pct    = (proposed_price - cost_per_unit) / proposed_price * 100 if proposed_price > 0 else 0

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

    alerts = []
    if hist_min > 0:
        lower_bound = hist_min * (1 - PRICE_ALERT_THRESHOLD)
        upper_bound = hist_max * (1 + PRICE_ALERT_THRESHOLD)
        if proposed_price < lower_bound:
            alerts.append(f"Precio ${proposed_price:.2f} >15% por debajo del mínimo histórico (${hist_min:.2f})")
        if proposed_price > upper_bound:
            alerts.append(f"Precio ${proposed_price:.2f} >15% por encima del máximo histórico (${hist_max:.2f})")
    if stats["n_deals"] == 0:
        alerts.append("Sin historial de precios — veredicto basado en margen estimado")
    if quantity > 50:
        alerts.append(f"Pedido grande: {quantity} unidades — confirmar disponibilidad")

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
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        return "(Set ANTHROPIC_API_KEY to enable AI commentary)"

    hist_note = (
        f"vs. mediana histórica de ${result['hist_median']:.2f} ({result['price_ratio']*100:.1f}%)"
        if result["hist_median"] > 0
        else "sin historial de precios disponible"
    )

    prompt = f"""You are a sharp sales operations analyst. A new deal just came in.
Evaluate it in 2-3 sentences max. Be direct. No fluff.

Deal details:
- Product       : {result['product']}
- Quantity      : {result['quantity']} units
- Proposed price: ${result['proposed_price']:.2f}
- Total value   : ${result['total_value']:.2f}
- Gross margin  : {result['margin_pct']:.1f}%
- Price position: {hist_note}
- Historical range: ${result['hist_min']:.2f} – ${result['hist_max']:.2f}
- Based on {result['n_comparable']} comparable Zoho CRM deals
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
    print(f"  Producto        : {result['product']}")
    print(f"  Cantidad        : {result['quantity']:,.0f} unidades")
    print(f"  Precio propuesto: ${result['proposed_price']:,.2f}")
    print(f"  Valor total     : ${result['total_value']:,.2f}")
    print(f"  Margen bruto    : {result['margin_pct']:.1f}%")
    print("-" * 60)

    if result["hist_median"] > 0:
        print(f"  Mediana histórica  : ${result['hist_median']:,.2f}  "
              f"({result['price_ratio']*100:.1f}% de mediana)")
        print(f"  Rango histórico    : ${result['hist_min']:,.2f} – ${result['hist_max']:,.2f}")
        print(f"  Deals comparables  : {result['n_comparable']}")
    else:
        print(f"  Historial          : Sin datos para '{result['product']}' en Zoho CRM")

    if result["alerts"]:
        print("-" * 60)
        print("  ⚠️  ALERTAS:")
        for alert in result["alerts"]:
            print(f"    • {alert}")
    print("-" * 60)
    print(f"  Comentario AI:\n  {commentary}")
    print("=" * 60 + "\n")


# ─────────────────────────────────────────────────────────────────────────────
# STEP 6 — APPEND TO EXCEL LOG
# ─────────────────────────────────────────────────────────────────────────────

def _verdict_fill(verdict: str) -> PatternFill:
    color = COLORS.get(verdict.lower(), COLORS["average"])
    return PatternFill("solid", start_color=color)


def append_to_log(result: dict, commentary: str, log_path: str = DEFAULT_LOG_FILE) -> None:
    thin   = Side(border_style="thin", color=COLORS["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    h_font = Font(bold=True, color=COLORS["header_text"], size=11, name="Arial")
    h_fill = PatternFill("solid", start_color=COLORS["header_bg"])
    d_font = Font(size=10, name="Arial")

    columns = [
        "Evaluated At", "Product", "Quantity", "Proposed Price ($)",
        "Total Value ($)", "Margin (%)", "vs. Median (%)",
        "Hist. Median ($)", "Hist. Min ($)", "Hist. Max ($)",
        "Comparable Deals", "Verdict", "Alerts", "AI Commentary",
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
        for ci, w in enumerate([17,12,10,20,16,12,15,18,14,14,14,10,40,60], 1):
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
        round(result["price_ratio"] * 100, 1) if result["hist_median"] > 0 else "N/A",
        round(result["hist_median"], 2),
        round(result["hist_min"], 2),
        round(result["hist_max"], 2),
        result["n_comparable"],
        result["verdict"],
        " | ".join(result["alerts"]) if result["alerts"] else "",
        commentary,
    ]
    fill = _verdict_fill(result["verdict"])
    for c_idx, val in enumerate(row_data, 1):
        cell = ws.cell(row=next_row, column=c_idx, value=val)
        cell.font = d_font; cell.border = border
        if c_idx in (4, 5, 8, 9, 10):
            cell.number_format = "$#,##0.00"
        if c_idx == 6:
            cell.number_format = '0.0"%"'
        if c_idx == 12:
            cell.fill = fill

    wb.save(log_path)
    print(f"[log] Deal guardado en: {log_path}")


# ─────────────────────────────────────────────────────────────────────────────
# STEP 7 — LOG NOTE BACK TO ZOHO CRM (opcional)
# ─────────────────────────────────────────────────────────────────────────────

def log_note_to_zoho(auth: ZohoAuth, result: dict, commentary: str, deal_name: str = None) -> None:
    """
    Crea una nota en Zoho CRM asociada al deal con el veredicto.
    Si deal_name es None, solo imprime un aviso.
    """
    if not deal_name:
        return

    # Buscar el deal por nombre
    search_url = f"{auth.api_base}/crm/v2/Deals/search"
    resp = requests.get(
        search_url,
        headers=auth.headers(),
        params={"criteria": f"(Deal_Name:equals:{deal_name})", "fields": "id,Deal_Name"},
        timeout=30,
    )
    if resp.status_code != 200:
        print(f"[zoho] No se pudo buscar el deal '{deal_name}': {resp.status_code}")
        return

    deals = resp.json().get("data", [])
    if not deals:
        print(f"[zoho] Deal '{deal_name}' no encontrado en Zoho CRM")
        return

    deal_id    = deals[0]["id"]
    note_body  = (
        f"[Deal Evaluator — {result['evaluated_at']}]\n"
        f"Producto: {result['product']} | Cantidad: {result['quantity']} "
        f"| Precio: ${result['proposed_price']:.2f}\n"
        f"Veredicto: {result['verdict']} ({result['price_ratio']*100:.1f}% de mediana histórica)\n"
        f"Margen estimado: {result['margin_pct']:.1f}%\n"
        f"AI: {commentary}"
    )

    note_url = f"{auth.api_base}/crm/v2/Notes"
    payload  = {
        "data": [{
            "Note_Title":   f"Deal Evaluator — {result['verdict']}",
            "Note_Content": note_body,
            "Parent_Id":    deal_id,
            "$se_module":   "Deals",
        }]
    }
    note_resp = requests.post(note_url, headers=auth.headers(), json=payload, timeout=30)
    if note_resp.status_code in (200, 201):
        print(f"[zoho] Nota creada en deal '{deal_name}' (id: {deal_id})")
    else:
        print(f"[zoho] No se pudo crear la nota: {note_resp.status_code} {note_resp.text[:200]}")


# ─────────────────────────────────────────────────────────────────────────────
# BATCH MODE
# ─────────────────────────────────────────────────────────────────────────────

def run_batch(batch_csv: str, history_df: pd.DataFrame, log_path: str) -> None:
    proposals = pd.read_csv(batch_csv)
    required  = {"product", "quantity", "price"}
    if not required.issubset(set(proposals.columns.str.lower())):
        raise ValueError(f"El CSV debe tener columnas: {required}")

    proposals.columns = proposals.columns.str.lower()
    print(f"\n[batch] Procesando {len(proposals)} deals desde {batch_csv}\n")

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
    parser = argparse.ArgumentParser(description="Deal Evaluator — Zoho CRM edition")
    parser.add_argument("--product",  "-p", help="Nombre del producto")
    parser.add_argument("--qty",      "-q", type=float, help="Cantidad de unidades")
    parser.add_argument("--price",    "-r", type=float, help="Precio unitario propuesto")
    parser.add_argument("--batch",    "-b", help="CSV con columnas: product, quantity, price")
    parser.add_argument("--log",      "-l", default=DEFAULT_LOG_FILE,
                        help=f"Excel de log de salida (default: {DEFAULT_LOG_FILE})")
    parser.add_argument("--deal-name", "-n",
                        help="Nombre exacto del deal en Zoho CRM para registrar nota de veredicto")
    args = parser.parse_args()

    for var in ("ZOHO_CLIENT_ID", "ZOHO_CLIENT_SECRET", "ZOHO_REFRESH_TOKEN"):
        if not os.environ.get(var):
            print(f"[error] Variable de entorno requerida no configurada: {var}")
            sys.exit(1)

    # Autenticar y obtener historial
    auth       = ZohoAuth()
    history_df = fetch_deal_history(auth)

    # ── Modo batch ────────────────────────────────────────────────────────────
    if args.batch:
        run_batch(args.batch, history_df, args.log)
        return

    # ── Modo deal individual ──────────────────────────────────────────────────
    if args.product and args.qty and args.price:
        stats      = get_product_stats(history_df, args.product)
        result     = evaluate_deal(args.product, args.qty, args.price, stats)
        commentary = get_ai_commentary(result)
        print_report(result, commentary)
        append_to_log(result, commentary, args.log)
        if args.deal_name:
            lock_path = str(Path(__file__).parent / ".deal_evaluator_zoho.lock")
            with WriteLock(lock_path):
                log_note_to_zoho(auth, result, commentary, args.deal_name)
        return

    # ── Demo: evaluar los primeros 3 productos únicos del historial ───────────
    if history_df.empty:
        print("\n[demo] No hay historial en Zoho CRM. Corriendo demo con datos de ejemplo.")
        demo_deals = [
            ("Laptop",   5,  1300.00),
            ("Monitor",  2,   320.00),
            ("Mouse",   20,     9.50),
        ]
    else:
        products   = history_df["product"].dropna().unique()[:3]
        demo_deals = []
        for p in products:
            p_stats = get_product_stats(history_df, p)
            if p_stats["median"] > 0:
                demo_deals.append((p, 5, round(p_stats["median"] * 1.05, 2)))

    print(f"\n[demo] Evaluando {len(demo_deals)} deals de ejemplo...\n")

    for product, qty, price in demo_deals:
        stats      = get_product_stats(history_df, product)
        result     = evaluate_deal(product, qty, price, stats)
        commentary = get_ai_commentary(result)
        print_report(result, commentary)
        append_to_log(result, commentary, args.log)


if __name__ == "__main__":
    main()
