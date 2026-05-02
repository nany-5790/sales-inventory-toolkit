# Sales & Inventory Toolkit

Three practical Python tools for cleaning vendor data, evaluating deals, and surfacing inventory opportunities. Built for fast-paced sales and operations teams.

Each script runs in under 60 seconds, accepts any real-world Excel or CSV input, and outputs a professional, color-coded Excel file ready for non-technical teams.

Include Claude's skills ready to use
---

## Tools

| Script | What it does | Input | Output |
|---|---|---|---|
| `vendor_data_normalizer.py` | Cleans any messy vendor Excel/CSV | `.xlsx` or `.csv` | `*_clean.xlsx` (3 sheets) |
| `deal_evaluator.py` | Scores a deal against historical data | History Excel + deal args | `deal_log.xlsx` |
| `inventory_opportunity_finder.py` | Flags overstock, stockout risk, reprice opportunities | Inventory `.xlsx` or `.csv` | `inventory_opportunities.xlsx` |

---

## Quickstart

```bash
# 1. Clone
git clone https://github.com/youruser/sales-inventory-toolkit.git
cd sales-inventory-toolkit

# 2. Install dependencies
pip install pandas openpyxl anthropic python-dotenv

# 3. Add your API key (enables AI commentary — tools work without it too)
export ANTHROPIC_API_KEY="sk-..."

# 4. Run any tool — no input file needed, each generates a demo dataset
python vendor_data_normalizer.py
python deal_evaluator.py
python inventory_opportunity_finder.py
```

> **No API key?** All three tools work fully without one. AI commentary and summaries are skipped gracefully with a one-line notice.

---

## Tool 1 — Vendor Data Normalizer

Accepts messy vendor files with duplicate columns, inconsistent formats, mixed date styles, bad emails, and dirty prices. Cleans everything and delivers a structured Excel with QA flags.

**What it fixes automatically:**
- Duplicate columns (`FECHA` and `fecha venta` → keeps one)
- Text casing (`JUAN PEREZ`, `juan perez` → `Juan Perez`)
- Price formats (`$1,200.00`, `350,00`, `$ 1,200` → `1200.0`)
- Date formats (`Jan 5 2024`, `15/01/2024`, `2024-01-15` → `2024-01-15`)
- Invalid emails (flagged as `INVALID: ...`, never deleted)
- Exact duplicate rows

**Column type detection** uses the Claude API to automatically classify headers — no hardcoding required. Works with any vendor's naming convention.

```bash
# Run on your own file
python vendor_data_normalizer.py --input your_vendor_file.xlsx

# Specify output path
python vendor_data_normalizer.py --input raw.xlsx --output clean.xlsx

# Run demo (generates a realistic messy dataset automatically)
python vendor_data_normalizer.py
```

**Output — 3 sheets:**

| Sheet | Contents |
|---|---|
| `Clean Data` | Normalized rows. Green = OK, Yellow = flagged |
| `Dashboard` | Dynamic Excel formulas: totals, counts, breakdown by category |
| `Issues Log` | Flagged rows with suggested action per issue type |

---

## Tool 2 — Deal Evaluator

Evaluates a proposed deal against historical pricing data and returns an instant verdict with margin analysis, price position, and AI commentary.

**Verdicts:**

| Verdict | Condition |
|---|---|
| 🟢 GREAT | Price ≥ 110% of historical median |
| ✅ GOOD | Price ≥ 102% of historical median |
| 🟡 AVERAGE | Price ≥ 93% of historical median |
| 🟠 BELOW | Price ≥ 85% of historical median |
| 🔴 REJECT | Price < 85% of historical median |

**Auto-alerts** fire when:
- Price deviates > 15% outside the historical range
- Order quantity > 50 units (confirm availability)

```bash
# Evaluate a single deal
python deal_evaluator.py --product "Laptop" --qty 10 --price 1050

# Process a batch of proposed deals from CSV
python deal_evaluator.py --batch proposed_deals.csv

# Use a custom history file
python deal_evaluator.py --history my_history.xlsx --product "Monitor" --qty 5 --price 320

# Run demo (evaluates 3 example deals with different verdicts)
python deal_evaluator.py
```

**Batch CSV format:**
```csv
product,quantity,price
Laptop,10,1050
Monitor,5,320
Mouse,20,9.50
```

**Output — `deal_log.xlsx`:**
Each evaluated deal is appended as a new row with verdict, margin, price vs. median, alerts, and AI commentary. Color-coded by verdict. Persists across runs.

**Thresholds are configurable** at the top of the file:
```python
THRESHOLDS = {
    "GREAT":   1.10,
    "GOOD":    1.02,
    "AVERAGE": 0.93,
    "BELOW":   0.85,
}
```

---

## Tool 3 — Inventory Opportunity Finder

Analyzes stock levels, sales velocity, and pricing to surface three types of actionable opportunities across your inventory.

**Opportunity types:**

| Type | Condition | Suggested Action |
|---|---|---|
| 🔴 OVERSTOCK | Days on hand > 90 | Promote, discount, or return to supplier |
| 🟡 STOCKOUT RISK | Days on hand < lead time + 14 days | Reorder immediately |
| 🟢 REPRICE UP | Top 30% demand + priced below category median | Test a price increase |

**Opportunity score (0–100)** ranks items by urgency so the team knows what to act on first.

```bash
# Run on your inventory file
python inventory_opportunity_finder.py --input inventory.xlsx

# Show top 10 opportunities (default: 8)
python inventory_opportunity_finder.py --input inventory.xlsx --top 10

# Run demo
python inventory_opportunity_finder.py
```

**Output — 3 sheets:**

| Sheet | Contents |
|---|---|
| `Opportunities` | All SKUs sorted by urgency. Color-coded by opportunity type |
| `Dashboard` | KPI summary, AI executive briefing, breakdown by category |
| `Raw Analysis` | Full dataset with all calculated fields |

**Column auto-detection** — the script detects stock, price, cost, and velocity columns by name pattern. Works with any column naming convention.

**Thresholds are configurable:**
```python
OVERSTOCK_DAYS     = 90    # days on hand above this → overstock
STOCKOUT_RISK_DAYS = 14    # buffer days added to supplier lead time
REPRICE_DEMAND_THRESHOLD = 0.70   # top 30% demand velocity qualifies
```

---

## Requirements

```
Python 3.10+
pandas
openpyxl
anthropic   # optional — for AI commentary and executive summaries
```

```bash
pip install pandas openpyxl anthropic
```

---

## Project Structure

```
sales-inventory-toolkit/
├── vendor_data_normalizer.py       # Tool 1 — clean any vendor file
├── deal_evaluator.py               # Tool 2 — score a deal vs history
├── inventory_opportunity_finder.py # Tool 3 — find inventory opportunities
└── README.md
```

Each tool is self-contained in a single file. No config files, no databases, no setup beyond pip install.

---

## Environment Variable

```bash
export ANTHROPIC_API_KEY="sk-..."
```

Used by:
- `vendor_data_normalizer.py` — auto-detects column types from headers
- `deal_evaluator.py` — generates plain-English deal commentary
- `inventory_opportunity_finder.py` — generates executive briefing for leadership

All three tools run fully without the key. The AI features degrade gracefully.
