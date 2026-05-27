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
import fcntl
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

    # Modified_Time siempre se necesita para el optimistic locking del writeback
    if "Modified_Time" not in fields:
        fields = fields + ["Modified_Time"]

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
        # Forzar id a string ANTES de cualquier procesamiento para evitar que
        # pandas lo convierta a float64 y pierda dígitos por notación científica.
        # Zoho IDs son enteros de 19 dígitos — float64 solo tiene 15-16 de precisión.
        if "id" in rec:
            rec["id"] = str(rec["id"])
        flat = {}
        for k, v in rec.items():
            if isinstance(v, dict):
                flat[k] = v.get("name") or v.get("id") or str(v)
            else:
                flat[k] = v
        flat_records.append(flat)

    df = pd.DataFrame(flat_records)
    # Preservar el id interno de Zoho como _zoho_id para el writeback,
    # sin exponerlo como columna de datos al usuario.
    if "id" in df.columns:
        df["_zoho_id"] = df["id"]
        if "id" not in [f.lower() for f in fields]:
            df = df.drop(columns=["id"], errors="ignore")
    # _modified_time se usa en el writeback para detectar conflictos concurrentes
    if "Modified_Time" in df.columns:
        df["_modified_time"] = df["Modified_Time"]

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

    # _zoho_id nunca entra en resolved — es solo para writeback
    actual_cols = {c.strip(): c for c in df.columns if c != "_zoho_id"}
    resolved = {}
    for dtype, cols in col_map.items():
        if dtype == "duplicate":
            continue
        resolved[dtype] = [
            actual_cols.get(c.strip(), c)
            for c in cols
            if actual_cols.get(c.strip(), c) in df.columns
            and actual_cols.get(c.strip(), c) != "_zoho_id"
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
        if col not in df.columns:
            continue
        if col in _NO_TITLE_CASE:
            # Abreviaciones y códigos: solo strip + uppercase (MD, CA, US...)
            df[col] = (
                df[col].astype(str).str.strip().str.upper()
                .replace({"NONE": pd.NA, "NAN": pd.NA, "": pd.NA})
            )
        else:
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
# STEP 5b — WRITEBACK TO ZOHO CRM
# ─────────────────────────────────────────────────────────────────────────────

# Campos que Zoho no permite actualizar vía API (read-only o lookups complejos)
_NON_WRITABLE = {
    "_zoho_id", "id", "qa_flags", "total_calculated",
    "Created_Time", "Modified_Time", "Last_Activity_Time",
    "Last_Enriched_Time__s", "Unsubscribed_Time",
    "Full_Name",      # calculado por Zoho (First_Name + Last_Name), no writable
    "Owner",          # lookup — necesita formato {"id": "..."}, se omite
    "Record_Image",
}

# Campos lookup que Zoho acepta como {"name": "<valor>"} en lugar de string plano.
# Si el valor es un string, se envuelve automáticamente en el formato correcto.
_LOOKUP_NAME_FIELDS = {
    "Account_Name",   # Contacts → Accounts
    "Contact_Name",   # Deals → Contacts
    "Campaign_Source", # Leads/Contacts → Campaigns
}

# Columnas cuyo valor NO debe aplicar Title Case (abreviaciones, códigos, etc.)
_NO_TITLE_CASE = {
    "Mailing_State", "Billing_State", "Other_State",
    "Mailing_Country", "Billing_Country", "Other_Country",
    "State", "Country", "Region",
}


def _serialize_value(val, col: str, resolved: dict):
    """
    Convierte un valor limpio al formato que acepta la API de Zoho CRM.
    - Fechas → string ISO "YYYY-MM-DD"
    - Nulos / vacíos → None  (Zoho acepta null para limpiar el campo)
    - Números → float/int sin comillas
    - Lookups conocidos → {"name": "<valor>"}
    - Resto → string
    """
    if pd.isna(val) or val == "" or val is None:
        return None

    # Fechas
    if col in resolved.get("date", []):
        try:
            if hasattr(val, "strftime"):
                return val.strftime("%Y-%m-%d")
            return str(val)[:10]
        except Exception:
            return None

    # Precios / cantidades → número
    if col in resolved.get("price", []) + resolved.get("quantity", []):
        try:
            return float(val)
        except (ValueError, TypeError):
            return None

    # Campos lookup que Zoho requiere en formato {"name": "..."}
    if col in _LOOKUP_NAME_FIELDS:
        str_val = str(val).strip()
        if str_val:
            return {"name": str_val}
        return None

    return str(val)


def writeback_to_zoho(
    auth: ZohoAuth,
    df_clean: pd.DataFrame,
    resolved: dict,
    module: str,
    batch_size: int = 100,
) -> None:
    """
    Actualiza en Zoho CRM todos los registros con qa_flags == 'OK'.
    Solo escribe los campos que fueron limpiados; omite los read-only.

    Endpoint: PUT /crm/v2/{module}
    Body:     {"data": [{id, field: value, ...}, ...]}   — máx 100 por llamada
    """
    print("\n" + "=" * 60)
    print(f"STEP 5b — WRITEBACK TO ZOHO CRM ({module})")
    print("=" * 60)

    if "_zoho_id" not in df_clean.columns:
        print("  [error] No se encontró _zoho_id. "
              "Asegúrate de que el fetch incluyó el campo id.")
        return

    # Escribir TODOS los registros (no solo OK) — cada registro solo incluye
    # los campos que tienen valor. Así un contacto con email faltante igual
    # actualiza su Account_Name, Phone, etc. en Zoho.
    write_df = df_clean.copy()
    if write_df.empty:
        print("  No hay registros para actualizar.")
        return

    n_ok      = (write_df["qa_flags"] == "OK").sum()
    n_flagged = len(write_df) - n_ok
    print(f"  Registros a actualizar    : {len(write_df)}  "
          f"({n_ok} OK + {n_flagged} parciales con campos disponibles)")
    print(f"  Batch size                : {batch_size}")

    # Columnas que efectivamente se pueden escribir
    writable_cols = [
        c for c in write_df.columns
        if c not in _NON_WRITABLE
        and not c.startswith("_")
    ]

    print(f"\n  [debug] Columnas en DataFrame    : {list(write_df.columns)}")
    print(f"  [debug] Columnas writable        : {writable_cols}")
    print(f"  [debug] _zoho_id muestra         : {write_df['_zoho_id'].iloc[0] if '_zoho_id' in write_df.columns else 'MISSING'}")

    total_ok = 0
    total_err = 0
    batches = [write_df.iloc[i:i + batch_size]
               for i in range(0, len(write_df), batch_size)]

    for batch_num, batch in enumerate(batches, 1):
        # Pre-flight: verificar Modified_Time para detectar modificaciones concurrentes
        current_times: dict[str, str] = {}
        if "_modified_time" in write_df.columns:
            ids_param = ",".join(str(r["_zoho_id"]) for _, r in batch.iterrows())
            chk = requests.get(
                f"{auth.api_base}/crm/v2/{module}",
                headers=auth.headers(),
                params={"ids": ids_param, "fields": "id,Modified_Time"},
                timeout=30,
            )
            if chk.status_code == 200:
                for rec in chk.json().get("data", []):
                    current_times[str(rec["id"])] = rec.get("Modified_Time", "")

        payload_records = []
        skipped_conflict = 0

        for _, row in batch.iterrows():
            rec_id  = str(row["_zoho_id"])
            stored  = str(row.get("_modified_time") or "")
            current = current_times.get(rec_id, "")
            if current_times and stored and current and current != stored:
                print(f"  ⚠️  Conflicto id={rec_id}: modificado externamente — saltando.")
                skipped_conflict += 1
                total_err += 1
                continue
            record = {"id": rec_id}
            for col in writable_cols:
                serialized = _serialize_value(row.get(col), col, resolved)
                if serialized is not None:
                    record[col] = serialized
            payload_records.append(record)

        if skipped_conflict:
            print(f"  [concurrency] {skipped_conflict} registros saltados por conflicto en batch {batch_num}.")
        if not payload_records:
            print(f"  Batch {batch_num}: sin registros para actualizar.")
            continue

        # Mostrar todos los payloads para diagnóstico
        print(f"\n  [debug] Payloads batch {batch_num}:")
        for pr in payload_records:
            fields_str = ", ".join(
                f"{k}={repr(v)}" for k, v in pr.items() if k != "id"
            )
            print(f"    id={pr['id']}  →  {fields_str if fields_str else '(sin campos)'}")

        resp = requests.put(
            f"{auth.api_base}/crm/v2/{module}",
            headers={**auth.headers(), "Content-Type": "application/json"},
            # trigger=[] → salta workflows y aprobaciones; sin esto Zoho puede
            # poner el registro en "pending review" y no reflejarlo en la UI.
            json={"data": payload_records, "trigger": []},
            timeout=60,
        )

        if resp.status_code not in (200, 201, 202, 207):  # 207 = Multi-Status (batch parcial)
            print(f"\n  [debug] Zoho response HTTP {resp.status_code}:")
            print(f"    {resp.text[:400]}")
            total_err += len(payload_records)
            continue

        results = resp.json().get("data", [])

        # Mostrar resultado individual de cada registro
        print(f"\n  [debug] Zoho response HTTP {resp.status_code} — batch {batch_num}:")
        for i, r in enumerate(results):
            rec_id  = r.get("details", {}).get("id", "?")
            status  = r.get("status", "?")
            code    = r.get("code", "?")
            message = r.get("message", "?")
            icon    = "✅" if status == "success" else "❌"
            print(f"    {icon} [{i+1}] id={rec_id}  status={status}  code={code}  msg={message}")

        batch_ok  = sum(1 for r in results if r.get("status") == "success")
        batch_err = sum(1 for r in results if r.get("status") != "success")
        total_ok  += batch_ok
        total_err += batch_err

        print(f"\n  Batch {batch_num}/{len(batches)}: "
              f"{batch_ok} updated, {batch_err} errors")

    print("-" * 60)
    print(f"  Writeback complete — ✅ {total_ok} updated  ❌ {total_err} errors")

    # Mostrar registros que se actualizaron parcialmente (siguen teniendo flags)
    partial_df = write_df[write_df["qa_flags"] != "OK"]
    if not partial_df.empty:
        print(f"\n  ⚠  {len(partial_df)} registro(s) actualizados parcialmente "
              f"— faltan datos en Zoho:")
        name_col = next(
            (c for c in ("Full_Name", "Name", "Account_Name", "Last_Name")
             if c in partial_df.columns),
            None,
        )
        for _, row in partial_df.iterrows():
            label = str(row[name_col]) if name_col else str(row["_zoho_id"])
            print(f"    • {label:<30}  flags: {row['qa_flags']}")
    print("=" * 60)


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
    data_cols = []
    for dtype in order:
        data_cols.extend(resolved.get(dtype, []))
    data_cols.append("qa_flags")

    # Zoho_Id siempre como primera columna — necesario para --from-excel
    has_zoho_id = "_zoho_id" in df.columns
    all_cols    = (["_zoho_id"] if has_zoho_id else []) + data_cols
    display_hdr = (["Zoho_Id"] if has_zoho_id else []) + \
                  [c.replace("_", " ").title() for c in data_cols]

    for c_idx, h in enumerate(display_hdr, 1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.font      = s["h_font"]
        cell.fill      = s["h_fill"]
        cell.alignment = s["center"]
        cell.border    = s["border"]

    for r_idx, (idx, row) in enumerate(df.iterrows(), 2):
        qa = str(df.loc[idx, "qa_flags"]) if "qa_flags" in df.columns else "OK"

        for c_idx, col in enumerate(all_cols, 1):
            if col == "qa_flags":
                cell = ws.cell(row=r_idx, column=c_idx, value=qa)
                cell.font   = s["d_font"]
                cell.border = s["border"]
                cell.fill   = s["ok_fill"] if qa == "OK" else s["w_fill"]
                continue

            val = row.get(col, "")
            if pd.isna(val):
                val = ""
            if col in resolved.get("date", []) and val != "":
                try:
                    val = val.strftime("%Y-%m-%d")
                except Exception:
                    pass

            # Zoho IDs tienen 19 dígitos — Excel los redondea a notación científica
            # si se guardan como número. Forzar a string con prefijo de apóstrofe.
            if col == "_zoho_id" and val != "":
                val = str(val)

            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font   = s["d_font"]
            cell.border = s["border"]
            if col == "_zoho_id" and val != "":
                # Marcar la celda como texto para que Excel no la reformatee
                cell.number_format = "@"
            elif col in resolved.get("price", []) or col == "total_calculated":
                cell.number_format = "$#,##0.00"

    for c_idx, col in enumerate(all_cols, 1):
        if col == "_zoho_id":
            w = 22
        elif col in resolved.get("email", []):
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

    ws.freeze_panes = "B2" if has_zoho_id else "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(all_cols))}1"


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


def _infer_resolved_from_columns(cols: list[str]) -> dict:
    """
    Infiere tipos de columna a partir de nombres de campo de Zoho CRM.
    Usado en --from-excel para reconstruir `resolved` sin llamar a Claude.
    """
    resolved = {t: [] for t in
                ["text", "email", "phone", "date", "price", "quantity", "category", "id"]}

    email_kw    = ("email",)
    phone_kw    = ("phone", "mobile", "fax")
    date_kw     = ("_time", "_date", "date_")
    price_kw    = ("revenue", "amount", "salary", "price", "budget")
    qty_kw      = ("quantity", "qty", "_count", "number_of")
    id_kw       = ("_id",)
    category_kw = ("state", "country", "status", "source", "type", "industry",
                   "department", "region", "stage", "rating", "lead_source",
                   "account_name")

    for col in cols:
        c = col.lower()
        if c in ("_zoho_id", "zoho_id", "qa_flags", "qa flags"):
            continue
        elif any(kw in c for kw in email_kw):
            resolved["email"].append(col)
        elif any(kw in c for kw in phone_kw):
            resolved["phone"].append(col)
        elif any(kw in c for kw in date_kw):
            resolved["date"].append(col)
        elif any(kw in c for kw in price_kw):
            resolved["price"].append(col)
        elif any(kw in c for kw in qty_kw):
            resolved["quantity"].append(col)
        elif any(kw in c for kw in id_kw):
            resolved["id"].append(col)
        elif any(kw in c for kw in category_kw):
            resolved["category"].append(col)
        else:
            resolved["text"].append(col)

    return resolved


def load_from_excel(path: str) -> tuple[pd.DataFrame, dict]:
    """
    Lee el Excel editado por el usuario (hoja 'Clean Data'),
    reconstruye los tipos de columna, y re-evalúa los QA flags
    con los datos que el usuario completó manualmente.

    Requiere que el Excel tenga la columna 'Zoho_Id' (generada
    automáticamente desde la versión actual del script).
    """
    print("\n" + "=" * 60)
    print(f"LOADING FROM EXCEL: {path}")
    print("=" * 60)

    df = pd.read_excel(path, sheet_name="Clean Data", dtype=str)
    df.columns = [str(c).strip() for c in df.columns]

    # ── Convertir headers de formato display → nombres de campo de Zoho API ──
    # El Excel guarda "Full Name", "Account Name", "Qa Flags", etc.
    # Zoho API espera "Full_Name", "Account_Name", "qa_flags", etc.
    rename_map = {}
    for col in df.columns:
        zoho_name = col.replace(" ", "_")
        # qa_flags puede venir como "Qa_Flags" o "Qa Flags" → normalizar a minúscula
        if zoho_name.lower() in ("qa_flags", "qa flags"):
            zoho_name = "_qa_flags_excel"   # columna temporal; se descarta abajo
        rename_map[col] = zoho_name
    df = df.rename(columns=rename_map)

    # ── Deduplicar columnas tras el rename (keep first occurrence) ────────────
    # Si el Excel fue generado con una versión antigua que escribía _zoho_id como
    # columna de datos, pueden quedar dos columnas con el mismo nombre tras el
    # strip+rename (ej. "Zoho_Id" y " Zoho Id" → ambas "Zoho_Id").
    seen: dict = {}
    dedup_cols = []
    for col in df.columns:
        if col not in seen:
            seen[col] = True
            dedup_cols.append(col)
    df = df[dedup_cols]

    # ── Recuperar _zoho_id ────────────────────────────────────────────────────
    zoho_id_col = next((c for c in df.columns
                        if c.lower() in ("zoho_id", "_zoho_id")), None)
    if zoho_id_col is None:
        raise ValueError(
            "El Excel no tiene columna 'Zoho_Id'.\n"
            "Genera el Excel primero con la versión actual del script "
            "para que incluya esa columna."
        )

    df["_zoho_id"] = df[zoho_id_col].astype(str).str.strip()
    # Eliminar la columna de ID de display y la de qa_flags del Excel
    df = df.drop(columns=[zoho_id_col, "_qa_flags_excel"], errors="ignore")

    # Reemplazar celdas vacías por pd.NA
    df = df.replace({"": pd.NA, "nan": pd.NA, "NaN": pd.NA, "None": pd.NA})

    print(f"  Registros cargados : {len(df)}")
    print(f"  Columnas           : {[c for c in df.columns if not c.startswith('_')]}")

    # Reconstruir resolved sin llamar a Claude
    resolved = _infer_resolved_from_columns(df.columns.tolist())
    print(f"  Tipos detectados   :")
    for dtype, cols in resolved.items():
        if cols:
            print(f"    {dtype:<12}: {cols}")

    # Re-evaluar QA flags con los datos actuales (el usuario pudo haber completado campos)
    df["qa_flags"] = df.apply(lambda row: build_qa_flags(row, resolved), axis=1)

    ok      = (df["qa_flags"] == "OK").sum()
    flagged = len(df) - ok
    print(f"\n  QA re-evaluado     : {ok} OK / {flagged} flagged")

    return df, resolved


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
    parser.add_argument("--module",     "-m", default="Accounts",
                        help="Módulo Zoho CRM: Accounts | Contacts | Leads (default: Accounts)")
    parser.add_argument("--fields",     "-f",
                        help="Campos separados por coma (sobreescribe los defaults del módulo)")
    parser.add_argument("--output",     "-o",
                        help="Archivo Excel de salida (default: zoho_<module>_clean.xlsx)")
    parser.add_argument("--writeback",  "-w", action="store_true",
                        help="Actualizar registros OK en Zoho CRM con los datos limpios")
    parser.add_argument("--from-excel", "-e",
                        help="Ruta al Excel editado manualmente para hacer writeback "
                             "sin re-fetchear desde Zoho")
    args = parser.parse_args()

    # Validar variables de entorno
    for var in ("ZOHO_CLIENT_ID", "ZOHO_CLIENT_SECRET", "ZOHO_REFRESH_TOKEN"):
        if not os.environ.get(var):
            print(f"[error] Variable de entorno requerida no configurada: {var}")
            sys.exit(1)

    module = args.module
    auth   = ZohoAuth()

    lock_path = str(Path(__file__).parent / f".vendor_normalizer_{module.lower()}.lock")

    # ── Modo --from-excel: lee el Excel editado y hace writeback directo ──────
    if args.from_excel:
        df_edited, resolved = load_from_excel(args.from_excel)
        with WriteLock(lock_path):
            writeback_to_zoho(auth, df_edited, resolved, module)
        return

    # ── Modo normal: fetch → pipeline → Excel → (opcional) writeback ──────────
    fields = (
        [f.strip() for f in args.fields.split(",")]
        if args.fields
        else DEFAULT_FIELDS.get(module, DEFAULT_FIELDS["Accounts"])
    )
    output_path = args.output or f"zoho_{module.lower()}_clean.xlsx"

    df_raw = fetch_crm_records(auth, module, fields)

    audit(df_raw)
    headers = list(df_raw.columns)
    sample  = df_raw.head(5).values.tolist()
    col_map = detect_column_types(headers, sample)

    df_clean, resolved = run_pipeline(df_raw, col_map)

    write_output(df_clean, resolved, output_path, module)
    print_summary(df_clean, output_path)

    if args.writeback:
        with WriteLock(lock_path):
            writeback_to_zoho(auth, df_clean, resolved, module)
    else:
        ok_count = (df_clean["qa_flags"] == "OK").sum()
        print(f"[info] Writeback omitido. "
              f"Usa --writeback para actualizar {ok_count} registros OK en Zoho CRM.\n"
              f"[info] Para completar datos manualmente: edita el Excel y corre:\n"
              f"       python vendor_data_normalizer_zoho.py --from-excel {output_path} "
              f"--module {module}")


if __name__ == "__main__":
    main()
