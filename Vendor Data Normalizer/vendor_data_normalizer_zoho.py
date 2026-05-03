"""
vendor_data_normalizer_zoho.py
─────────────────────────────────────────────────────────────────────────────
Versión Zoho del normalizador de datos de vendedores.

En lugar de leer un Excel/CSV local, obtiene registros directamente desde
Zoho CRM (módulo Accounts por defecto, configurable) usando OAuth 2.0 con
refresh token.

Flujo:
  1. Autentica contra Zoho CRM con refresh token
  2. Descarga todos los registros del módulo indicado (paginado)
  3. Detecta tipos de columna con Claude API
  4. Aplica pipeline de limpieza y normalización
  5. Genera Excel con 3 hojas: Clean Data / Dashboard / Issues Log

Usage:
  python vendor_data_normalizer_zoho.py
  python vendor_data_normalizer_zoho.py --module Contacts
  python vendor_data_normalizer_zoho.py --module Accounts --output resultado.xlsx
  python vendor_data_normalizer_zoho.py --fields "Account_Name,Phone,Email,Billing_State,Industry"

Variables de entorno requeridas:
  ZOHO_CLIENT_ID
  ZOHO_CLIENT_SECRET
  ZOHO_REFRESH_TOKEN

Variables opcionales:
  ZOHO_ACCOUNTS_URL   (default: https://accounts.zoho.com)
  ZOHO_API_BASE_URL   (default: https://www.zohoapis.com)

Requirements:
  pip install pandas openpyxl anthropic requests python-dotenv
"""

import anthropic
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl import Workbook
import requests
import pandas as pd
import os
import re
import sys
import json
import time
import argparse
from pathlib import Path
from datetime import datetime

from dotenv import load_dotenv

# Carga el .env desde la raíz del proyecto (un nivel arriba de este script)
load_dotenv(Path(__file__).resolve().parent.parent / ".env")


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

# Campos por defecto para cada módulo CRM
DEFAULT_FIELDS = {
    "Accounts": [
        "Account_Name", "Phone", "Email", "Billing_Street",
        "Billing_City", "Billing_State", "Billing_Country",
        "Industry", "Account_Type", "Annual_Revenue", "Owner",
        "Created_Time", "Modified_Time",
    ],
    "Contacts": [
        "Full_Name", "First_Name", "Last_Name", "Phone", "Mobile",
        "Email", "Mailing_State", "Mailing_Country", "Department",
        "Title", "Account_Name", "Lead_Source", "Created_Time",
    ],
    "Leads": [
        "Full_Name", "Phone", "Mobile", "Email", "State",
        "Country", "Industry", "Annual_Revenue", "Company",
        "Lead_Status", "Lead_Source", "Created_Time",
    ],
}


# ─────────────────────────────────────────────────────────────────────────────
# ZOHO AUTH
# ─────────────────────────────────────────────────────────────────────────────

class ZohoAuth:
    """Gestiona el token de acceso OAuth 2.0 usando refresh token."""

    def __init__(self):
        self.client_id = os.environ["ZOHO_CLIENT_ID"]
        self.client_secret = os.environ["ZOHO_CLIENT_SECRET"]
        self.refresh_token = os.environ["ZOHO_REFRESH_TOKEN"]
        self.accounts_url = os.environ.get(
            "ZOHO_ACCOUNTS_URL", "https://accounts.zoho.com")
        self.api_base = os.environ.get(
            "ZOHO_API_BASE_URL", "https://www.zohoapis.com")
        self._access_token = None
        self._expires_at = 0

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
        self._expires_at = time.time() + data.get("expires_in", 3600)
        print("[zoho] Access token refreshed.")
        return self._access_token

    def headers(self) -> dict:
        return {"Authorization": f"Zoho-oauthtoken {self.access_token()}"}


# ─────────────────────────────────────────────────────────────────────────────
# STEP 1 — FETCH FROM ZOHO CRM
# ─────────────────────────────────────────────────────────────────────────────

def fetch_crm_records(auth: ZohoAuth, module: str, fields: list[str]) -> pd.DataFrame:
    """
    Descarga todos los registros del módulo CRM indicado, paginando
    de a 200 registros hasta agotar los resultados.
    """
    print("\n" + "=" * 60)
    print(f"STEP 1 — FETCHING FROM ZOHO CRM ({module})")
    print("=" * 60)

    url = f"{auth.api_base}/crm/v2/{module}"
    all_records = []
    page = 1

    while True:
        params = {
            "fields":   ",".join(fields),
            "page":     page,
            "per_page": 200,
        }
        resp = requests.get(url, headers=auth.headers(),
                            params=params, timeout=30)
        resp.raise_for_status()
        body = resp.json()

        records = body.get("data", [])
        if not records:
            break

        all_records.extend(records)
        print(
            f"  Page {page}: fetched {len(records)} records (total: {len(all_records)})")

        info = body.get("info", {})
        if not info.get("more_records", False):
            break
        page += 1

    if not all_records:
        raise ValueError(f"No records found in module '{module}'.")

    # Normalizar: aplanar campos anidados (ej. Owner.name)
    flat_records = []
    for rec in all_records:
        flat = {}
        for k, v in rec.items():
            if isinstance(v, dict):
                flat[k] = v.get("name") or v.get("id") or str(v)
            else:
                flat[k] = v
        flat_records.append(flat)

    df = pd.DataFrame(flat_records)
    # Eliminar columna id interna de Zoho si no se solicitó explícitamente
    if "id" in df.columns and "id" not in [f.lower() for f in fields]:
        df = df.drop(columns=["id"], errors="ignore")

    print(f"  Total records: {len(df)} × {len(df.columns)} columns")
    return df


# ─────────────────────────────────────────────────────────────────────────────
# STEP 2 — AUDIT
# ─────────────────────────────────────────────────────────────────────────────

def audit(df: pd.DataFrame) -> None:
    print("\n" + "=" * 60)
    print("STEP 2 — AUDIT")
    print("=" * 60)
    print(f"  Shape          : {df.shape[0]} rows × {df.shape[1]} columns")
    print(f"  Exact dupes    : {df.duplicated().sum()}")
    print(f"  Columns ({df.shape[1]}):")
    for col in df.columns:
        nulls = df[col].isnull().sum()
        print(f"    {str(col):<35} nulls: {nulls}")


# ─────────────────────────────────────────────────────────────────────────────
# STEP 3 — COLUMN TYPE DETECTION (Claude API)
# ─────────────────────────────────────────────────────────────────────────────

def detect_column_types(headers: list[str], sample_rows: list[list]) -> dict:
    """Pide a Claude que clasifique las columnas en tipos semánticos."""
    print("\n" + "=" * 60)
    print("STEP 3 — COLUMN TYPE DETECTION (Claude API)")
    print("=" * 60)

    sample_str = "\n".join([str(r) for r in sample_rows[:5]])

    prompt = f"""You are a data engineer. Classify each column header into one of these types:
  price      — monetary values (may contain $, commas, decimals)
  date       — any date or timestamp format
  id         — unique identifier / row key
  quantity   — counts or amounts (numeric, non-monetary)
  email      — email addresses
  phone      — phone numbers
  category   — low-cardinality categorical (status, region, product, industry, etc.)
  text       — free-text names, descriptions, owner names
  duplicate  — a column that is clearly a duplicate of another column in the list

Headers: {headers}

Sample data rows:
{sample_str}

Rules:
- Every header must appear in exactly one group.
- If two headers represent the same concept, put ONE in its real type and the other in "duplicate".
- Prefer keeping the cleaner / more complete column.

Respond ONLY with valid JSON. No explanation. Example format:
{{
  "price":     ["col_a"],
  "date":      ["col_b"],
  "id":        ["col_c"],
  "quantity":  [],
  "email":     ["col_d"],
  "phone":     ["col_e"],
  "category":  ["col_f", "col_g"],
  "text":      ["col_h"],
  "duplicate": ["col_i"]
}}"""

    client = anthropic.Anthropic()
    response = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=1000,
        messages=[{"role": "user", "content": prompt}],
    )
    raw = response.content[0].text.strip()
    raw = re.sub(r"^```json\s*|^```\s*|```$", "",
                 raw, flags=re.MULTILINE).strip()
    col_map = json.loads(raw)

    print("  Detected types:")
    for dtype, cols in col_map.items():
        if cols:
            print(f"    {dtype:<12}: {cols}")
    return col_map


# ─────────────────────────────────────────────────────────────────────────────
# STEP 4 — CLEANING FUNCTIONS
# ─────────────────────────────────────────────────────────────────────────────

def clean_price(val) -> float:
    if pd.isna(val):
        return pd.NA
    s = str(val).replace("$", "").replace(" ", "").strip()
    if re.match(r"^\d+,\d{2}$", s):
        s = s.replace(",", ".")
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return pd.NA


def parse_date(val):
    if pd.isna(val) or str(val).strip() in ("", "NaT", "None", "nan"):
        return pd.NA
    s = str(val).strip()
    # Zoho CRM devuelve timestamps ISO: "2024-01-15T10:30:00+05:30"
    if "T" in s:
        try:
            return pd.to_datetime(s, utc=True).tz_localize(None)
        except Exception:
            pass
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    try:
        return pd.to_datetime(s, infer_datetime_format=True)
    except Exception:
        return pd.NA


def valid_email(val) -> str:
    if pd.isna(val) or str(val).strip() in ("", "None", "nan"):
        return pd.NA
    val = str(val).strip().lower()
    if re.match(r"^[\w.+-]+@[\w-]+\.[a-zA-Z]{2,}$", val):
        return val
    return f"INVALID: {val}"


def normalize_text(series: pd.Series) -> pd.Series:
    return (
        series.astype(str)
        .str.strip()
        .str.title()
        .replace({"None": pd.NA, "Nan": pd.NA, "": pd.NA})
    )


def normalize_phone(val) -> str:
    if pd.isna(val):
        return ""
    digits = re.sub(r"\D", "", str(val).split(".")[0])
    if len(digits) == 11 and digits.startswith("1"):
        digits = digits[1:]
    return digits if digits else ""


def build_qa_flags(row: pd.Series, cols: dict) -> str:
    flags = []

    # ── Texto: revisar TODAS las columnas, no solo la primera ─────────────────
    for col in cols.get("text", []):
        val = row.get(col)
        if pd.isna(val) or str(val).strip() in ("", "None", "Nan"):
            slug = col.lower().replace(" ", "_")
            flags.append(f"missing_{slug}")

    # ── Fecha ─────────────────────────────────────────────────────────────────
    for col in cols.get("date", []):
        if pd.isna(row.get(col)):
            flags.append("invalid_date")
            break

    # ── Precio ────────────────────────────────────────────────────────────────
    for col in cols.get("price", []):
        if pd.isna(row.get(col)):
            flags.append("invalid_price")
            break

    # ── Email ─────────────────────────────────────────────────────────────────
    for col in cols.get("email", []):
        email_val = row.get(col)
        if pd.isna(email_val) or str(email_val).strip() == "":
            flags.append("missing_email")
        elif str(email_val).startswith("INVALID"):
            flags.append("invalid_email")

    # ── Teléfono: marcar vacíos ────────────────────────────────────────────────
    for col in cols.get("phone", []):
        val = row.get(col)
        if pd.isna(val) or str(val).strip() == "":
            slug = col.lower().replace(" ", "_")
            flags.append(f"missing_{slug}")

    # ── Categoría: marcar campos de ubicación/estado vacíos ───────────────────
    location_keywords = ("state", "country", "region", "city", "estado", "pais", "ciudad")
    for col in cols.get("category", []):
        if any(kw in col.lower() for kw in location_keywords):
            val = row.get(col)
            if pd.isna(val) or str(val).strip() in ("", "None", "Nan"):
                slug = col.lower().replace(" ", "_")
                flags.append(f"missing_{slug}")

    # ── Cantidad ──────────────────────────────────────────────────────────────
    for col in cols.get("quantity", []):
        if pd.isna(row.get(col)):
            flags.append("missing_quantity")
            break

    return " | ".join(flags) if flags else "OK"


# ─────────────────────────────────────────────────────────────────────────────
# STEP 5 — PIPELINE
# ─────────────────────────────────────────────────────────────────────────────

def run_pipeline(df_raw: pd.DataFrame, col_map: dict):
    print("\n" + "=" * 60)
    print("STEP 4 — CLEANING PIPELINE")
    print("=" * 60)

    drop_cols = col_map.get("duplicate", [])
    raw_cols_stripped = {c.strip(): c for c in df_raw.columns}
    cols_to_drop = [
        raw_cols_stripped.get(c.strip(), c)
        for c in drop_cols
        if raw_cols_stripped.get(c.strip(), c) in df_raw.columns
    ]
    df = df_raw.drop(columns=cols_to_drop, errors="ignore").copy()
    print(f"  Dropped {len(cols_to_drop)} duplicate columns: {drop_cols}")

    actual_cols = {c.strip(): c for c in df.columns}
    resolved = {}
    for dtype, cols in col_map.items():
        if dtype == "duplicate":
            continue
        resolved[dtype] = [
            actual_cols.get(c.strip(), c)
            for c in cols
            if actual_cols.get(c.strip(), c) in df.columns
        ]

    before = len(df)
    df = df.drop_duplicates()
    print(f"  Removed {before - len(df)} exact duplicate rows")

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
        missing_mask = df[col].isna()
        if missing_mask.any():
            df.loc[missing_mask, col] = range(9000, 9000 + missing_mask.sum())
            print(
                f"  Filled {missing_mask.sum()} missing IDs with placeholders")

    price_cols = resolved.get("price", [])
    qty_cols = resolved.get("quantity", [])
    if price_cols and qty_cols:
        df["total_calculated"] = df[price_cols[0]] * df[qty_cols[0]]
        resolved["total"] = ["total_calculated"]

    df["qa_flags"] = df.apply(
        lambda row: build_qa_flags(row, resolved), axis=1)

    ok_count = (df["qa_flags"] == "OK").sum()
    bad_count = len(df) - ok_count
    print(f"\n  QA summary: {ok_count} clean rows / {bad_count} flagged rows")

    return df, resolved


# ─────────────────────────────────────────────────────────────────────────────
# STEP 6 — EXCEL OUTPUT
# ─────────────────────────────────────────────────────────────────────────────

def _styles():
    thin = Side(border_style="thin", color=COLORS["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    return {
        "h_font":  Font(bold=True, color=COLORS["header_text"], size=11, name="Arial"),
        "d_font":  Font(size=10, name="Arial"),
        "h_fill":  PatternFill("solid", start_color=COLORS["header_bg"]),
        "ok_fill": PatternFill("solid", start_color=COLORS["ok"]),
        "w_fill":  PatternFill("solid", start_color=COLORS["warning"]),
        "border":  border,
        "center":  Alignment(horizontal="center", vertical="center"),
    }


def _write_clean_sheet(wb: Workbook, df: pd.DataFrame, resolved: dict) -> None:
    ws = wb.active
    ws.title = "Clean Data"
    s = _styles()

    order = ["id", "text", "date", "quantity",
             "price", "total", "category", "email", "phone"]
    cols = []
    for dtype in order:
        cols.extend(resolved.get(dtype, []))
    cols.append("qa_flags")

    display = [c.replace("_", " ").title() for c in cols]

    for c_idx, h in enumerate(display, 1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.font = s["h_font"]
        cell.fill = s["h_fill"]
        cell.alignment = s["center"]
        cell.border = s["border"]

    for r_idx, (_, row) in enumerate(df[cols[:-1]].iterrows(), 2):
        qa = str(df.loc[row.name, "qa_flags"]
                 ) if "qa_flags" in df.columns else "OK"
        for c_idx, col in enumerate(cols[:-1], 1):
            val = row[col]
            if pd.isna(val):
                val = ""
            if col in resolved.get("date", []) and val != "":
                try:
                    val = val.strftime("%Y-%m-%d")
                except Exception:
                    pass
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = s["d_font"]
            cell.border = s["border"]
            if col in resolved.get("price", []) or col == "total_calculated":
                cell.number_format = "$#,##0.00"

        qa_cell = ws.cell(row=r_idx, column=len(cols), value=qa)
        qa_cell.font = s["d_font"]
        qa_cell.border = s["border"]
        qa_cell.fill = s["ok_fill"] if qa == "OK" else s["w_fill"]

    for c_idx, col in enumerate(cols, 1):
        if col in resolved.get("email", []):
            w = 30
        elif col == "qa_flags":
            w = 32
        elif col in resolved.get("date", []):
            w = 20
        elif col in resolved.get("text", []):
            w = 24
        else:
            w = 16
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}1"


def _write_dashboard_sheet(wb: Workbook, df: pd.DataFrame, resolved: dict, module: str) -> None:
    ws = wb.create_sheet("Dashboard")
    s = _styles()

    ws["A1"] = f"ZOHO CRM {module.upper()} — Executive Summary"
    ws["A1"].font = Font(bold=True, size=14,
                         color=COLORS["header_bg"], name="Arial")

    total_cols = sum(len(resolved.get(t, [])) for t in
                     ["id", "text", "date", "quantity", "price", "total",
                      "category", "email", "phone"]) + 1
    qa_letter = get_column_letter(total_cols)

    metrics = [
        ("Total records",   f"=COUNTA('Clean Data'!A2:A100000)"),
        ("Clean rows (OK)",
         f"=COUNTIF('Clean Data'!{qa_letter}2:{qa_letter}100000,\"OK\")"),
        ("Flagged rows",
         f"=COUNTIF('Clean Data'!{qa_letter}2:{qa_letter}100000,\"<>OK\")"),
        ("Missing emails",
         f"=COUNTIF('Clean Data'!{qa_letter}2:{qa_letter}100000,\"*invalid_email*\")"),
    ]

    for i, (label, formula) in enumerate(metrics, 3):
        ws.cell(row=i, column=1, value=label).font = Font(
            bold=True, name="Arial", size=10)
        ws.cell(row=i, column=2, value=formula).font = Font(
            name="Arial", size=10)

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 18


def _write_issues_sheet(wb: Workbook, df: pd.DataFrame) -> None:
    ws = wb.create_sheet("Issues Log")
    s = _styles()

    headers = ["#", "Row ID", "Name", "Problem", "Suggested Action"]
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.font = s["h_font"]
        cell.fill = s["h_fill"]
        cell.border = s["border"]

    issues = df[df["qa_flags"] != "OK"].reset_index(drop=True)
    name_col = next(
        (c for c in df.columns if c.strip().lower() in
         ("account_name", "full_name", "name", "contact", "company")),
        df.columns[0]
    )
    id_col = df.columns[0]

    for i, (_, row) in enumerate(issues.iterrows(), 2):
        flags = str(row["qa_flags"])
        # Determinar acción sugerida según el tipo de problema más grave
        if "invalid_email" in flags:
            action = "Fix email format"
        elif "missing_email" in flags:
            action = "Add contact email"
        elif "invalid_date" in flags:
            action = "Re-enter date"
        elif "invalid_price" in flags:
            action = "Confirm value with account"
        elif "missing_quantity" in flags:
            action = "Confirm quantity"
        elif any(f.startswith("missing_") and "phone" in f or
                 f.startswith("missing_") and "mobile" in f
                 for f in flags.split(" | ")):
            action = "Add phone number"
        elif any(f.startswith("missing_") and any(k in f for k in
                 ("state", "country", "region", "city", "estado", "pais"))
                 for f in flags.split(" | ")):
            action = "Complete location data"
        elif any(f.startswith("missing_") for f in flags.split(" | ")):
            action = "Complete missing fields in CRM"
        else:
            action = "Review manually"

        ws.append([i - 1, row.get(id_col, ""),
                  row.get(name_col, ""), flags, action])
        ws.cell(row=i, column=4).fill = s["w_fill"]

    for col_letter, w in zip(["A", "B", "C", "D", "E"], [5, 10, 28, 38, 28]):
        ws.column_dimensions[col_letter].width = w


def write_output(df: pd.DataFrame, resolved: dict, output_path: str, module: str) -> None:
    print("\n" + "=" * 60)
    print("STEP 5 — WRITING OUTPUT")
    print("=" * 60)
    wb = Workbook()
    _write_clean_sheet(wb, df, resolved)
    _write_dashboard_sheet(wb, df, resolved, module)
    _write_issues_sheet(wb, df)
    wb.save(output_path)
    print(f"  Saved: {output_path}")


# ─────────────────────────────────────────────────────────────────────────────
# SUMMARY
# ─────────────────────────────────────────────────────────────────────────────

def print_summary(df: pd.DataFrame, output_path: str) -> None:
    total = len(df)
    ok = (df["qa_flags"] == "OK").sum()
    flagged = total - ok
    issues = df[df["qa_flags"] != "OK"]["qa_flags"].str.split(
        " | ").explode().value_counts()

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
    parser = argparse.ArgumentParser(
        description="Vendor Data Normalizer — Zoho CRM edition")
    parser.add_argument("--module",  "-m", default="Accounts",
                        help="Módulo Zoho CRM: Accounts | Contacts | Leads (default: Accounts)")
    parser.add_argument("--fields",  "-f",
                        help="Campos separados por coma (sobreescribe los defaults del módulo)")
    parser.add_argument("--output",  "-o",
                        help="Archivo Excel de salida (default: zoho_<module>_clean.xlsx)")
    args = parser.parse_args()

    # Validar variables de entorno
    for var in ("ZOHO_CLIENT_ID", "ZOHO_CLIENT_SECRET", "ZOHO_REFRESH_TOKEN"):
        if not os.environ.get(var):
            print(
                f"[error] Variable de entorno requerida no configurada: {var}")
            sys.exit(1)

    module = args.module
    fields = (
        [f.strip() for f in args.fields.split(",")]
        if args.fields
        else DEFAULT_FIELDS.get(module, DEFAULT_FIELDS["Accounts"])
    )
    output_path = args.output or f"zoho_{module.lower()}_clean.xlsx"

    # Autenticar
    auth = ZohoAuth()

    # Fetch
    df_raw = fetch_crm_records(auth, module, fields)

    # Pipeline
    audit(df_raw)
    headers = list(df_raw.columns)
    sample = df_raw.head(5).values.tolist()
    col_map = detect_column_types(headers, sample)

    df_clean, resolved = run_pipeline(df_raw, col_map)

    write_output(df_clean, resolved, output_path, module)
    print_summary(df_clean, output_path)


if __name__ == "__main__":
    main()
