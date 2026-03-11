"""
merger.py
---------
Merges all three data sources on SKU / supplier keys.

Merge strategy
──────────────
  1. XML Catalog  (spine — one row per product)
     LEFT JOIN Internal_Inventory  on sku
     LEFT JOIN Order Lines aggregated per sku
     → unified_products

  2. XML Orders  (spine)
     LEFT JOIN Approved_Suppliers on supplier name
     → enriched_orders

  3. Derived KPIs on unified_products:
     - combined_stock      = supplier_stock + internal_stock
     - days_of_supply      = combined_stock / avg_monthly_usage * 30
     - total_order_qty     (from aggregated order lines)
     - total_ordered_value
     - reorder_alert       = combined_stock < reorder_point
     - stock_coverage_cat  = "Critical" / "Low" / "Adequate" / "Excess"
"""

import pandas as pd
import numpy as np


def merge_all(catalog_df, orders_df, lines_df, inventory_df, suppliers_df):
    print("  Merging data sources …")

    # ── Normalise SKU case ─────────────────────────────────────────────────────
    for df in [catalog_df, inventory_df, lines_df]:
        if "sku" in df.columns:
            df["sku"] = df["sku"].astype(str).str.strip().str.upper()

    # ── Aggregate order lines per SKU ─────────────────────────────────────────
    lines_agg = lines_df.groupby("sku", as_index=False).agg(
        total_order_qty     = ("quantity",   "sum"),
        total_ordered_value = ("line_total", "sum"),
        order_count         = ("order_id",   "nunique"),
        avg_order_unit_price= ("unit_price", "mean"),
    ).round(2)
    lines_agg["sku"] = lines_agg["sku"].str.strip().str.upper()

    # ── Build unified_products ─────────────────────────────────────────────────
    up = catalog_df.merge(inventory_df, on="sku", how="left", suffixes=("_xml","_internal"))
    up = up.merge(lines_agg,            on="sku", how="left")

    # Resolve duplicate reorder_point columns if both sources have it
    if "reorder_point_xml" in up.columns and "reorder_point_internal" in up.columns:
        up["reorder_point"] = up["reorder_point_internal"].fillna(up["reorder_point_xml"])
        up = up.drop(columns=["reorder_point_xml","reorder_point_internal"], errors="ignore")
    elif "reorder_point_xml" in up.columns:
        up = up.rename(columns={"reorder_point_xml":"reorder_point"})

    # Fill numerics
    up["internal_stock"]     = up["internal_stock"].fillna(0).astype(int)
    up["stock_on_hand"]      = up["stock_on_hand"].fillna(0).astype(int)
    up["avg_monthly_usage"]  = up["avg_monthly_usage"].fillna(1)
    up["total_order_qty"]    = up["total_order_qty"].fillna(0)
    up["total_ordered_value"]= up["total_ordered_value"].fillna(0)

    # Derived KPIs
    up["combined_stock"]     = up["stock_on_hand"] + up["internal_stock"]
    up["days_of_supply"]     = (up["combined_stock"] / up["avg_monthly_usage"].replace(0,1) * 30).round(1)
    up["reorder_alert"]      = up["combined_stock"] < up["reorder_point"].fillna(50)
    up["total_inventory_value"] = (up["unit_price_usd"] * up["combined_stock"]).round(2)

    def _coverage(row):
        dos = row["days_of_supply"]
        if dos <= 7:   return "Critical"
        if dos <= 30:  return "Low"
        if dos <= 90:  return "Adequate"
        return "Excess"
    up["stock_coverage_cat"] = up.apply(_coverage, axis=1)

    up["price_variance_pct"] = ((up["unit_price_usd"] - up["avg_order_unit_price"]) /
                                 up["unit_price_usd"].replace(0,np.nan) * 100).round(2)

    # ── Build enriched_orders ─────────────────────────────────────────────────
    # Normalise supplier names for join
    orders_df["supplier_key"]  = orders_df["supplier"].str.strip().str.lower()
    suppliers_df["supplier_key"] = suppliers_df["supplier_name"].str.strip().str.lower()
    eo = orders_df.merge(suppliers_df, on="supplier_key", how="left").drop(columns=["supplier_key"])

    print(f"  ✓ unified_products:  {len(up)} rows")
    print(f"  ✓ enriched_orders:   {len(eo)} rows")
    return up, eo
