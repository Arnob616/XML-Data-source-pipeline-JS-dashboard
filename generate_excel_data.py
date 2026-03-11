"""
generate_excel_data.py
----------------------
Creates the internal Excel workbook that gets merged with the XML supplier feed.
Contains two sheets:
  - Internal_Inventory : our warehouse stock levels + cost centres
  - Approved_Suppliers : approved vendor list with ratings & contracts
"""

import random
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(42)

COST_CENTRES  = ["CC-001 Engineering", "CC-002 Manufacturing", "CC-003 Maintenance",
                 "CC-004 Quality", "CC-005 R&D", "CC-006 Facilities"]
BUYERS        = ["Alice Johnson", "Bob Chen", "Maria Garcia", "James Okafor",
                 "Priya Sharma", "Tom Mueller"]
APPROVED_SUPS = ["Precision Parts Co", "Global Supply GmbH", "FastTrack Logistics",
                 "TechnoMech Ltd", "AllParts Direct", "SwiftSource Inc"]

def _sku(i): return f"SUP-{10000+i:05d}"

def generate_excel(path="data/internal_data.xlsx"):
    Path("data").mkdir(exist_ok=True)

    # ── Sheet 1: Internal Inventory ──────────────────────────────────────────
    inv_rows = []
    for i in range(80):
        internal_stock = random.randint(0, 2000)
        reorder        = random.randint(20, 300)
        inv_rows.append({
            "sku":                _sku(i),
            "internal_stock":     internal_stock,
            "reorder_point":      reorder,
            "reorder_needed":     internal_stock < reorder,
            "cost_centre":        random.choice(COST_CENTRES),
            "assigned_buyer":     random.choice(BUYERS),
            "last_purchase_date": pd.Timestamp("2025-01-01") + pd.Timedelta(days=random.randint(0,420)),
            "avg_monthly_usage":  random.randint(5, 800),
            "preferred_supplier": random.choice(APPROVED_SUPS),
            "notes":              random.choice(["Critical item","","Long lead time","","Dual source required",""]),
        })
    inv_df = pd.DataFrame(inv_rows)

    # ── Sheet 2: Approved Suppliers ──────────────────────────────────────────
    sup_rows = []
    for sup in APPROVED_SUPS:
        sup_rows.append({
            "supplier_name":     sup,
            "country":           random.choice(["USA","Germany","UK","China","Japan","India"]),
            "quality_rating":    round(random.uniform(3.0, 5.0), 1),
            "delivery_rating":   round(random.uniform(3.0, 5.0), 1),
            "overall_rating":    round(random.uniform(3.0, 5.0), 1),
            "contract_start":    pd.Timestamp("2023-01-01") + pd.Timedelta(days=random.randint(0,365)),
            "contract_end":      pd.Timestamp("2026-01-01") + pd.Timedelta(days=random.randint(0,730)),
            "payment_terms":     random.choice(["Net30","Net60","Net90"]),
            "annual_spend_usd":  round(random.uniform(50000, 2000000), 2),
            "approved_categories": random.choice(["Electronics,Mechanical","All","Safety,Electrical","Consumables"]),
        })
    sup_df = pd.DataFrame(sup_rows)

    # Write to Excel
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        inv_df.to_excel(writer, sheet_name="Internal_Inventory", index=False)
        sup_df.to_excel(writer, sheet_name="Approved_Suppliers",  index=False)

    # Style with openpyxl
    wb = load_workbook(path)
    _style_sheet(wb["Internal_Inventory"], "1F4E79")
    _style_sheet(wb["Approved_Suppliers"],  "1A5276")
    wb.save(path)
    print(f"  ✓ Excel data   → {path}")
    return path

def _style_sheet(ws, header_hex: str):
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_font  = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    hdr_fill  = PatternFill("solid", start_color=header_hex)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    alt_fill  = PatternFill("solid", start_color="EBF3FB")
    data_font = Font(name="Arial", size=9)

    ws.row_dimensions[1].height = 28
    for cell in ws[1]:
        cell.font = hdr_font; cell.fill = hdr_fill
        cell.alignment = hdr_align; cell.border = border

    for i, col in enumerate(ws.columns, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(14, min(28, len(str(col[0].value or ""))+4))

    for ri, row in enumerate(ws.iter_rows(min_row=2), 2):
        ws.row_dimensions[ri].height = 15
        for cell in row:
            cell.font = data_font; cell.border = border
            if ri % 2 == 0: cell.fill = alt_fill

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

if __name__ == "__main__":
    generate_excel()
