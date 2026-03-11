"""
mock_supplier_api.py
--------------------
Generates realistic supplier XML feeds (product catalog + purchase orders).
Simulates a real supplier REST-XML API response with:
  - Namespaces, attributes, nested elements
  - Intentional data quality issues (missing fields, mixed formats, duplicates)
  - Two feeds: /catalog  and  /orders
"""

import random
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path
from faker import Faker

fake = Faker()
random.seed(77)

CATEGORIES   = ["Electronics", "Mechanical", "Hydraulics", "Electrical", "Safety", "Consumables"]
SUBCATEGORIES = {
    "Electronics":  ["Sensors", "Controllers", "Displays", "Connectors"],
    "Mechanical":   ["Bearings", "Gears", "Shafts", "Seals"],
    "Hydraulics":   ["Pumps", "Valves", "Cylinders", "Hoses"],
    "Electrical":   ["Cables", "Switches", "Relays", "Transformers"],
    "Safety":       ["PPE", "Guards", "Alarms", "Signs"],
    "Consumables":  ["Lubricants", "Filters", "Adhesives", "Cleaners"],
}
CURRENCIES   = ["USD", "EUR", "GBP"]
WAREHOUSES   = ["WH-North", "WH-South", "WH-East", "WH-West", "WH-Central"]
STATUSES     = ["confirmed", "processing", "shipped", "delivered", "cancelled"]
SUPPLIERS    = ["Precision Parts Co", "Global Supply GmbH", "FastTrack Logistics", "TechnoMech Ltd"]

def _rand_date(days_back=180, fmt="%Y-%m-%d"):
    d = datetime.now() - timedelta(days=random.randint(0, days_back))
    return d.strftime(fmt)

def _sku(i): return f"SUP-{10000+i:05d}"

# ── Catalog XML ────────────────────────────────────────────────────────────────
def generate_catalog_xml(n=80, path="data/supplier_catalog.xml"):
    root = ET.Element("SupplierCatalog",
        attrib={"xmlns":"urn:supplier:catalog:v2",
                "generated":datetime.now().isoformat(),
                "supplier":"GlobalSupplyGmbH",
                "version":"2.1"})

    meta = ET.SubElement(root, "Metadata")
    ET.SubElement(meta, "TotalProducts").text = str(n)
    ET.SubElement(meta, "Currency").text = "USD"
    ET.SubElement(meta, "LastUpdated").text = datetime.now().strftime("%Y-%m-%dT%H:%M:%S")

    products = ET.SubElement(root, "Products")

    for i in range(n):
        cat   = random.choice(CATEGORIES)
        subcat= random.choice(SUBCATEGORIES[cat])
        price = round(random.uniform(1.50, 4800.0), 2)
        stock = random.randint(0, 5000)
        lead  = random.randint(1, 45)

        p = ET.SubElement(products, "Product", sku=_sku(i))
        ET.SubElement(p, "Name").text      = f"{fake.word().title()} {subcat[:-1] if subcat.endswith('s') else subcat}"
        ET.SubElement(p, "Category").text  = cat
        ET.SubElement(p, "SubCategory").text = subcat
        ET.SubElement(p, "Description").text = fake.sentence(nb_words=10)

        pricing = ET.SubElement(p, "Pricing")
        ET.SubElement(pricing, "UnitPrice", currency="USD").text = str(price)
        ET.SubElement(pricing, "MinOrderQty").text = str(random.choice([1,5,10,25,50]))
        ET.SubElement(pricing, "BulkDiscount", threshold="100").text = str(round(random.uniform(2,15),1)) + "%"

        inventory = ET.SubElement(p, "Inventory")
        ET.SubElement(inventory, "StockOnHand").text = str(stock) if random.random() > 0.06 else ""
        ET.SubElement(inventory, "Warehouse").text   = random.choice(WAREHOUSES)
        ET.SubElement(inventory, "LeadTimeDays").text= str(lead)
        ET.SubElement(inventory, "ReorderPoint").text= str(random.randint(10,200))

        specs = ET.SubElement(p, "Specifications")
        ET.SubElement(specs, "Weight", unit="kg").text  = str(round(random.uniform(0.01,25.0),3))
        ET.SubElement(specs, "Dimensions").text         = f"{random.randint(1,500)}x{random.randint(1,500)}x{random.randint(1,200)}mm"
        ET.SubElement(specs, "CertifiedStandard").text  = random.choice(["ISO9001","DIN","ASTM","IEC","EN","None"])
        ET.SubElement(specs, "RoHSCompliant").text      = random.choice(["true","false","true","true"])

        # Inject noise: duplicate sku occasionally
        if random.random() < 0.04 and i > 0:
            p.set("sku", _sku(random.randint(0, max(0,i-1))))

        # Noise: missing name on a few
        if random.random() < 0.03:
            p.find("Name").text = ""

    tree = ET.ElementTree(root)
    ET.indent(tree, space="  ")
    tree.write(path, encoding="utf-8", xml_declaration=True)
    print(f"  ✓ Catalog XML → {path}  ({n} products)")
    return path

# ── Orders XML ────────────────────────────────────────────────────────────────
def generate_orders_xml(n_orders=60, path="data/supplier_orders.xml"):
    root = ET.Element("PurchaseOrders",
        attrib={"xmlns":"urn:supplier:orders:v1",
                "generated":datetime.now().isoformat()})

    for i in range(n_orders):
        order = ET.SubElement(root, "Order",
            id=f"PO-{2024000+i}",
            status=random.choice(STATUSES))

        ET.SubElement(order, "Supplier").text     = random.choice(SUPPLIERS)
        ET.SubElement(order, "OrderDate").text     = _rand_date(90)
        ET.SubElement(order, "DeliveryDate").text  = _rand_date(30) if random.random() > 0.2 else ""
        ET.SubElement(order, "Currency").text      = random.choice(CURRENCIES)
        ET.SubElement(order, "PaymentTerms").text  = random.choice(["Net30","Net60","Net90","EOM"])

        items = ET.SubElement(order, "LineItems")
        n_items = random.randint(1,6)
        for j in range(n_items):
            item = ET.SubElement(items, "LineItem", line=str(j+1))
            ET.SubElement(item, "SKU").text      = _sku(random.randint(0,79))
            qty = random.randint(1, 500)
            price = round(random.uniform(1.5, 4800.0), 2)
            ET.SubElement(item, "Quantity").text  = str(qty)
            ET.SubElement(item, "UnitPrice").text = str(price)
            ET.SubElement(item, "LineTotal").text = str(round(qty*price, 2))

        totals = ET.SubElement(order, "Totals")
        ET.SubElement(totals, "SubTotal").text = str(round(random.uniform(100,50000),2))
        ET.SubElement(totals, "TaxAmount").text= str(round(random.uniform(0,5000),2))
        ET.SubElement(totals, "GrandTotal").text=str(round(random.uniform(150,55000),2))

    tree = ET.ElementTree(root)
    ET.indent(tree, space="  ")
    tree.write(path, encoding="utf-8", xml_declaration=True)
    print(f"  ✓ Orders XML  → {path}  ({n_orders} orders)")
    return path

if __name__ == "__main__":
    Path("data").mkdir(exist_ok=True)
    generate_catalog_xml()
    generate_orders_xml()
