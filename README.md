# 📦 Supplier Intelligence Portal

> **Parse XML from a supplier API → merge with Excel → automated Excel report with charts → JavaScript browser dashboard**

A production-grade data pipeline that ingests two XML supplier feeds (product catalog + purchase orders), merges them with internal Excel inventory and supplier records, generates a professionally formatted Excel report with embedded charts, and serves a real-time browser dashboard — all driven from a single Python command.

---

## ✨ Features

| Layer | What it does |
|---|---|
| **XML Parsing** | Handles namespaces, missing fields, type coercion, deduplication |
| **Excel Merge** | Joins supplier XML with internal inventory + approved vendor data on SKU |
| **KPI Engine** | Computes days-of-supply, stock coverage, reorder alerts, price variance |
| **Excel Report** | 8-sheet workbook — cover, summary, product master, alerts, charts, scorecards |
| **JS Dashboard** | Single-file browser app with live charts, filterable tables, supplier scorecards |

---

## 🗂 Project Structure

```
supplier_portal/
│
├── pipeline.py              # ← Main orchestrator (run this)
│
├── mock_supplier_api.py     # Generates realistic supplier XML feeds
├── xml_parser.py            # Parses catalog + orders XML → DataFrames
├── generate_excel_data.py   # Creates internal Excel (inventory + suppliers)
├── merger.py                # Merges all sources on SKU / supplier key
├── excel_report.py          # Builds Excel workbook with charts
│
├── data/                    # Generated source files (auto-created)
│   ├── supplier_catalog.xml
│   ├── supplier_orders.xml
│   └── internal_data.xlsx
│
├── output/                  # Pipeline outputs
│   ├── supplier_report.xlsx    # ← Excel report
│   ├── dashboard.html          # ← Browser dashboard (open in any browser)
│   └── dashboard_data.json     # ← Dashboard data feed
│
├── scripts/
│   └── recalc.py            # LibreOffice formula recalculation utility
│
├── requirements.txt
└── README.md
```

---

## 🚀 Quick Start

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Run the full pipeline
```bash
python pipeline.py
```

This will:
- Generate XML supplier feeds and Excel internal data
- Parse and merge all 3 sources on `product_code` / `sku`
- Build the Excel report (`output/supplier_report.xlsx`)
- Export the browser dashboard (`output/dashboard.html`)

### 3. Open the dashboard
```bash
# Just open in any browser — no server needed
open output/dashboard.html          # macOS
start output/dashboard.html         # Windows
xdg-open output/dashboard.html      # Linux
```

### 4. Skip regenerating source files (faster re-runs)
```bash
python pipeline.py --no-regen
```

---

## 📊 Excel Report — 8 Sheets

| Sheet | Contents |
|---|---|
| **Cover** | KPI scorecards + run metadata + sheet guide |
| **Executive_Summary** | Category breakdown table + bar chart + coverage distribution |
| **Product_Master** | Full merged data, colour-coded by stock coverage |
| **Inventory_Alerts** | Reorder alert items sorted by urgency, COUNTIF summary formulas |
| **Order_Analysis** | Orders by status + spend by supplier + pie chart + bar chart |
| **Supplier_Scorecard** | Ratings table with conditional formatting + clustered bar chart |
| **XML_Catalog** | Raw parsed catalog data |
| **XML_Orders** | Raw parsed purchase orders |

### Colour coding
| Colour | Meaning |
|---|---|
| 🟥 Red | Critical stock (≤ 7 days supply) |
| 🟧 Orange | Low stock (≤ 30 days supply) |
| 🟩 Green | Adequate stock (≤ 90 days supply) |
| 🟦 Blue | Excess stock (> 90 days supply) |

---

## 🌐 JavaScript Dashboard

The `output/dashboard.html` file is a **fully self-contained single-page app** — no server, no build step, just open it in a browser.

### Components
- **6 KPI Cards** — total products, orders, spend, inventory value, alerts
- **Bar charts** — avg unit price per category, stock value per category
- **Horizontal bar** — stock value by category
- **Donut chart** — stock coverage distribution with animated legend
- **Grouped bar** — order status distribution
- **Multi-series bar** — supplier quality / delivery / overall ratings
- **Tabbed tables** — Top Products | All Products with live search + category filter
- **Supplier scorecard grid** — animated rating bars per vendor

### Tech stack
- Vanilla JavaScript (no framework)
- Chart.js 4.4 (via CDN)
- Google Fonts — Space Mono + DM Sans
- Pure CSS animations and transitions

---

## 🔧 Architecture

```
XML Catalog API ──┐
XML Orders API  ──┤──► xml_parser.py ──► catalog_df, orders_df, lines_df
                  │
Internal Excel  ──┘──► generate_excel_data.py ──► inventory_df, suppliers_df
                                │
                                ▼
                          merger.py
                    (JOIN on SKU + supplier)
                                │
                    ┌───────────┴───────────┐
                    ▼                       ▼
             unified_products        enriched_orders
             (78 rows)               (60 rows)
                    │                       │
          excel_report.py ◄────────────────┘
                    │
          supplier_report.xlsx (8 sheets, charts, formulas)
                    │
          pipeline.py exports JSON ──► dashboard.html
```

---

## 📐 KPIs Computed

| KPI | Formula |
|---|---|
| `combined_stock` | `supplier_stock + internal_stock` |
| `days_of_supply` | `combined_stock / avg_monthly_usage × 30` |
| `stock_coverage_cat` | Critical ≤7d / Low ≤30d / Adequate ≤90d / Excess >90d |
| `reorder_alert` | `combined_stock < reorder_point` |
| `total_inventory_value` | `unit_price × combined_stock` |
| `price_variance_pct` | `(catalog_price − avg_order_price) / catalog_price × 100` |

---

## 🌊 Data Quality Handling

The XML parser handles:
- **Namespaces** — stripped automatically (`{urn:supplier:catalog:v2}Product` → `Product`)
- **Empty elements** — mapped to `None` / `NaN`
- **Type coercion** — strings → float / int / bool / date with multiple format patterns
- **Duplicate SKUs** — deduplicated, keeping first occurrence
- **Missing nodes** — graceful fallback at every level

---

## ⚙️ Configuration

All parameters are at the top of their respective modules:

| File | Key variables |
|---|---|
| `mock_supplier_api.py` | `n` (catalog size), `n_orders` |
| `pipeline.py` | `--output-dir`, `--no-regen` |
| `xml_parser.py` | Add new field extractions in `parse_catalog()` |
| `merger.py` | KPI thresholds for `stock_coverage_cat` |

---

## 📦 Dependencies

```
pandas>=2.0
openpyxl>=3.1
faker>=20.0
lxml>=4.9
```

Install with:
```bash
pip install -r requirements.txt
```

---

## 📄 License

MIT — free to use, modify, and distribute.

---

*Built with Python 3.12 · openpyxl · pandas · Chart.js*
