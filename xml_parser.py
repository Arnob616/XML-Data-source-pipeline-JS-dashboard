"""
xml_parser.py
-------------
Parses the supplier XML feeds into clean pandas DataFrames.

Handles:
  - XML namespaces (strips them for simple field access)
  - Missing / empty elements  → None / NaN
  - Type coercion  (str → float/int/bool/date)
  - Deduplication on SKU
  - Attribute extraction (sku, status, id on elements)
"""

import re
import xml.etree.ElementTree as ET
from datetime import datetime
import pandas as pd


def _strip_ns(tag: str) -> str:
    """Remove XML namespace prefix from tag."""
    return re.sub(r"\{[^}]*\}", "", tag)

def _text(el, path: str, default=None):
    """Safely get .text from a sub-element path."""
    found = el.find(path)
    if found is None or found.text is None or found.text.strip() == "":
        return default
    return found.text.strip()

def _float(val):
    if val is None: return None
    try:
        return float(str(val).replace("%","").replace(",","").strip())
    except (ValueError, TypeError):
        return None

def _int(val):
    if val is None: return None
    try:
        return int(str(val).strip())
    except (ValueError, TypeError):
        return None

def _bool(val):
    if val is None: return None
    return str(val).strip().lower() in ("true","1","yes")

def _date(val):
    if not val: return None
    for fmt in ("%Y-%m-%d", "%Y-%m-%dT%H:%M:%S", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(val.strip(), fmt).date()
        except (ValueError, AttributeError):
            continue
    return None


# ── Catalog parser ─────────────────────────────────────────────────────────────

def parse_catalog(xml_path: str) -> pd.DataFrame:
    tree = ET.parse(xml_path)
    root = tree.getroot()

    # Find Products container (namespace-agnostic)
    products_el = None
    for el in root.iter():
        if _strip_ns(el.tag) == "Products":
            products_el = el
            break

    rows = []
    seen_skus = set()

    for p in (products_el or root).iter():
        if _strip_ns(p.tag) != "Product":
            continue

        sku = p.get("sku","").strip()
        if not sku or sku in seen_skus:   # dedup
            continue
        seen_skus.add(sku)

        # Pricing
        pricing    = p.find(".//{*}Pricing") or p.find("Pricing")
        unit_price = _text(pricing, "{*}UnitPrice") or _text(pricing, "UnitPrice") if pricing else None
        min_qty    = _text(pricing, "{*}MinOrderQty") or _text(pricing, "MinOrderQty") if pricing else None
        bulk_disc  = _text(pricing, "{*}BulkDiscount") or _text(pricing, "BulkDiscount") if pricing else None

        # Inventory
        inv       = p.find(".//{*}Inventory") or p.find("Inventory")
        stock     = _text(inv, "{*}StockOnHand") or _text(inv, "StockOnHand") if inv else None
        warehouse = _text(inv, "{*}Warehouse")  or _text(inv, "Warehouse")    if inv else None
        lead_days = _text(inv, "{*}LeadTimeDays") or _text(inv, "LeadTimeDays") if inv else None
        reorder   = _text(inv, "{*}ReorderPoint") or _text(inv, "ReorderPoint") if inv else None

        # Specs
        specs      = p.find(".//{*}Specifications") or p.find("Specifications")
        weight     = _text(specs, "{*}Weight")   or _text(specs, "Weight")    if specs else None
        dims       = _text(specs, "{*}Dimensions") or _text(specs, "Dimensions") if specs else None
        standard   = _text(specs, "{*}CertifiedStandard") or _text(specs, "CertifiedStandard") if specs else None
        rohs       = _text(specs, "{*}RoHSCompliant") or _text(specs, "RoHSCompliant") if specs else None

        name = _text(p, "{*}Name") or _text(p, "Name") or ""
        rows.append({
            "sku":           sku,
            "name":          name if name else None,
            "category":      _text(p, "{*}Category")    or _text(p, "Category"),
            "subcategory":   _text(p, "{*}SubCategory") or _text(p, "SubCategory"),
            "description":   _text(p, "{*}Description") or _text(p, "Description"),
            "unit_price_usd":_float(unit_price),
            "min_order_qty": _int(min_qty),
            "bulk_discount_pct": _float(bulk_disc),
            "stock_on_hand": _int(stock),
            "warehouse":     warehouse,
            "lead_time_days":_int(lead_days),
            "reorder_point": _int(reorder),
            "weight_kg":     _float(weight),
            "dimensions":    dims,
            "certified_standard": standard,
            "rohs_compliant":_bool(rohs),
        })

    df = pd.DataFrame(rows)
    df["stock_on_hand"] = df["stock_on_hand"].fillna(0).astype(int)
    df["below_reorder"] = df["stock_on_hand"] < df["reorder_point"].fillna(999)
    df["stock_value_usd"] = (df["unit_price_usd"] * df["stock_on_hand"]).round(2)
    print(f"  ✓ Parsed catalog: {len(df)} unique products")
    return df.reset_index(drop=True)


# ── Orders parser ──────────────────────────────────────────────────────────────

def parse_orders(xml_path: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Returns (orders_df, order_lines_df)."""
    tree = ET.parse(xml_path)
    root = tree.getroot()

    orders, lines = [], []

    for order in root.iter():
        if _strip_ns(order.tag) != "Order":
            continue

        order_id = order.get("id","")
        status   = order.get("status","")

        totals = order.find(".//{*}Totals") or order.find("Totals")
        orders.append({
            "order_id":      order_id,
            "supplier":      _text(order, "{*}Supplier")     or _text(order, "Supplier"),
            "order_date":    _date(_text(order, "{*}OrderDate")   or _text(order, "OrderDate")),
            "delivery_date": _date(_text(order, "{*}DeliveryDate") or _text(order, "DeliveryDate")),
            "status":        status,
            "currency":      _text(order, "{*}Currency")     or _text(order, "Currency"),
            "payment_terms": _text(order, "{*}PaymentTerms") or _text(order, "PaymentTerms"),
            "subtotal":      _float(_text(totals,"{*}SubTotal") or _text(totals,"SubTotal")) if totals else None,
            "tax":           _float(_text(totals,"{*}TaxAmount") or _text(totals,"TaxAmount")) if totals else None,
            "grand_total":   _float(_text(totals,"{*}GrandTotal") or _text(totals,"GrandTotal")) if totals else None,
        })

        items_el = order.find(".//{*}LineItems") or order.find("LineItems")
        if items_el is not None:
            for item in items_el.iter():
                if _strip_ns(item.tag) != "LineItem":
                    continue
                lines.append({
                    "order_id":  order_id,
                    "line_no":   _int(item.get("line","1")),
                    "sku":       _text(item,"{*}SKU")       or _text(item,"SKU"),
                    "quantity":  _int(_text(item,"{*}Quantity")  or _text(item,"Quantity")),
                    "unit_price":_float(_text(item,"{*}UnitPrice") or _text(item,"UnitPrice")),
                    "line_total":_float(_text(item,"{*}LineTotal") or _text(item,"LineTotal")),
                })

    orders_df = pd.DataFrame(orders)
    lines_df  = pd.DataFrame(lines)
    print(f"  ✓ Parsed orders: {len(orders_df)} orders, {len(lines_df)} line items")
    return orders_df, lines_df
