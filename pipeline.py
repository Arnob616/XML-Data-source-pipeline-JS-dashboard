"""
pipeline.py — Main orchestrator
XML Supplier API → parse → merge with Excel → Excel report + JS dashboard

Usage:
  python pipeline.py            # full run
  python pipeline.py --no-regen # skip regenerating source files
"""
import argparse, json, time
from datetime import datetime
from pathlib import Path

import pandas as pd

def _step(n, total, msg):
    print(f"\n[{n}/{total}] {msg} …", flush=True)

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--no-regen", action="store_true", help="Skip source file regeneration")
    ap.add_argument("--output-dir", default="output")
    args = ap.parse_args()

    OUT = Path(args.output_dir); OUT.mkdir(exist_ok=True)
    Path("data").mkdir(exist_ok=True)

    TOTAL = 6
    t0 = time.perf_counter()
    print("\n" + "═"*60)
    print(f"  SUPPLIER PORTAL PIPELINE  — {datetime.now():%d %b %Y %H:%M}")
    print("═"*60)

    # ── 1. Generate source files ───────────────────────────────────────────────
    _step(1, TOTAL, "Generating source files")
    if not args.no_regen or not Path("data/supplier_catalog.xml").exists():
        from mock_supplier_api import generate_catalog_xml, generate_orders_xml
        generate_catalog_xml(80, "data/supplier_catalog.xml")
        generate_orders_xml(60, "data/supplier_orders.xml")
        from generate_excel_data import generate_excel
        generate_excel("data/internal_data.xlsx")
    else:
        print("  Skipped (--no-regen)")

    # ── 2. Parse XML ──────────────────────────────────────────────────────────
    _step(2, TOTAL, "Parsing XML supplier feeds")
    from xml_parser import parse_catalog, parse_orders
    catalog_df         = parse_catalog("data/supplier_catalog.xml")
    orders_df, lines_df= parse_orders("data/supplier_orders.xml")

    # ── 3. Load Excel data ───────────────────────────────────────────────────
    _step(3, TOTAL, "Loading internal Excel data")
    inventory_df  = pd.read_excel("data/internal_data.xlsx", sheet_name="Internal_Inventory", dtype=str)
    suppliers_df  = pd.read_excel("data/internal_data.xlsx", sheet_name="Approved_Suppliers")
    # Coerce numeric cols in inventory
    for col in ["internal_stock","reorder_point","avg_monthly_usage"]:
        if col in inventory_df.columns:
            inventory_df[col] = pd.to_numeric(inventory_df[col], errors="coerce").fillna(0)
    print(f"  ✓ Inventory: {len(inventory_df)} rows | Suppliers: {len(suppliers_df)} rows")

    # ── 4. Merge ──────────────────────────────────────────────────────────────
    _step(4, TOTAL, "Merging all sources on SKU / supplier")
    from merger import merge_all
    unified_products, enriched_orders = merge_all(
        catalog_df, orders_df, lines_df, inventory_df, suppliers_df)

    # ── 5. Excel report ───────────────────────────────────────────────────────
    _step(5, TOTAL, "Building Excel report with charts")
    from excel_report import build as build_excel
    xlsx_path = str(OUT / "supplier_report.xlsx")
    build_excel(unified_products, enriched_orders, lines_df,
                catalog_df, orders_df, suppliers_df, xlsx_path)

    # ── 6. Export dashboard JSON ──────────────────────────────────────────────
    _step(6, TOTAL, "Exporting dashboard data JSON")
    dashboard_data = {
        "generated": datetime.now().isoformat(),
        "summary": {
            "total_products":   len(catalog_df),
            "total_orders":     len(orders_df),
            "total_spend":      round(float(enriched_orders["grand_total"].sum()), 2),
            "reorder_alerts":   int(unified_products["reorder_alert"].sum()),
            "critical_items":   int((unified_products["stock_coverage_cat"]=="Critical").sum()),
            "total_inv_value":  round(float(unified_products["total_inventory_value"].sum()), 2),
        },
        "categories": unified_products.groupby("category").agg(
            products=("sku","count"),
            avg_price=("unit_price_usd","mean"),
            total_stock=("combined_stock","sum"),
            stock_value=("total_inventory_value","sum"),
        ).round(2).reset_index().to_dict("records"),
        "coverage_dist": unified_products["stock_coverage_cat"].value_counts().to_dict(),
        "order_by_status": orders_df["status"].value_counts().to_dict(),
        "top_products": unified_products.sort_values("total_inventory_value", ascending=False)
            .head(10)[["sku","name","category","unit_price_usd","combined_stock","total_inventory_value",
                        "days_of_supply","stock_coverage_cat"]].fillna("").to_dict("records"),
        "alerts": unified_products[unified_products["reorder_alert"]==True]
            .sort_values("days_of_supply").head(20)
            [["sku","name","category","combined_stock","days_of_supply","stock_coverage_cat"]].fillna("").to_dict("records"),
        "suppliers": suppliers_df[["supplier_name","country","quality_rating",
                                    "delivery_rating","overall_rating","annual_spend_usd"]].fillna("").to_dict("records"),
    }

    json_path = str(OUT / "dashboard_data.json")
    with open(json_path,"w") as f:
        json.dump(dashboard_data, f, indent=2, default=str)
    print(f"  ✓ Dashboard JSON → {json_path}")

    dur = round(time.perf_counter()-t0, 2)
    print(f"\n{'═'*60}")
    print(f"  COMPLETE  in {dur}s")
    print(f"  Excel  → {xlsx_path}")
    print(f"  JSON   → {json_path}")
    print(f"  Open   → output/dashboard.html")
    print("═"*60+"\n")

if __name__=="__main__":
    main()
