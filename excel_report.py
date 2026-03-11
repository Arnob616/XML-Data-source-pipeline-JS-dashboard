"""
excel_report.py
---------------
Builds the automated Excel report with:
  - Cover sheet with KPI scorecards
  - Executive Summary with conditional formatting
  - Product Master (unified data, all sources)
  - Inventory Alerts (reorder items highlighted)
  - Order Analysis with bar + line charts
  - Supplier Scorecard
  - Raw XML data sheets
"""

from __future__ import annotations
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, GradientFill
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from openpyxl.styles.differential import DifferentialStyle
import pandas as pd

# ── Palette ────────────────────────────────────────────────────────────────────
P = dict(
    navy="1B3A6B",    teal="0E7C7B",    orange="C75000",
    amber="D48B00",   red="B03A2E",     green="1A6B3C",
    lgrey="F4F6F8",   mgrey="D5D8DC",   dgrey="555555",
    white="FFFFFF",   lgreen="D5F5E3",  lred="FADBD8",
    lorange="FDEBD0", lblue="D6EAF8",   teal_lt="D0EFEF",
    row_alt="F0F6FF",
)

def _f(hex_): return PatternFill("solid", start_color=hex_, end_color=hex_)
def _font(b=False, sz=10, c="000000", name="Arial"): return Font(bold=b,size=sz,color=c,name=name)
def _al(h="left",v="center",w=False): return Alignment(horizontal=h,vertical=v,wrap_text=w)
_S = Side(style="thin", color="CCCCCC")
_B = Border(left=_S,right=_S,top=_S,bottom=_S)
_MB = Border(left=Side(style="medium",color="888888"),right=Side(style="medium",color="888888"),
             top=Side(style="medium",color="888888"),bottom=Side(style="medium",color="888888"))

def _hdr(ws, row, vals, fill, fc="FFFFFF", sc=1, sz=10, h=24):
    ws.row_dimensions[row].height = h
    for i,v in enumerate(vals, sc):
        c = ws.cell(row=row, column=i, value=v)
        c.fill=_f(fill); c.font=_font(True,sz,fc); c.alignment=_al("center"); c.border=_B

def _col_widths(ws, widths: dict):
    for col,w in widths.items(): ws.column_dimensions[col].width=w

def _data_block(ws, df, start_r, sc=1, alt=P["row_alt"]):
    for ri, row in enumerate(df.itertuples(index=False), start_r):
        ws.row_dimensions[ri].height = 15
        bg = alt if ri%2==0 else P["white"]
        for ci, val in enumerate(row, sc):
            if isinstance(val, float) and val!=val: val=""
            if isinstance(val, bool): val="Yes" if val else "No"
            c = ws.cell(row=ri,column=ci,value=val)
            c.fill=_f(bg); c.font=_font(sz=9); c.alignment=_al("left"); c.border=_B


# ══════════════════════════════════════════════════════════════════════════════
# Sheet 1 — Cover
# ══════════════════════════════════════════════════════════════════════════════
def _cover(wb, up, eo):
    ws = wb.active; ws.title="Cover"
    ws.sheet_view.showGridLines=False
    _col_widths(ws,{"A":3,"B":28,"C":20,"D":20,"E":18,"F":3})

    # Title
    ws.merge_cells("B2:E2")
    ws["B2"].value="📦  Supplier Intelligence Report"
    ws["B2"].font=_font(True,26,P["navy"]); ws["B2"].alignment=_al("left","center")
    ws.row_dimensions[2].height=52

    ws.merge_cells("B3:E3")
    ws["B3"].value=f"Generated: {datetime.now():%d %B %Y %H:%M}  |  XML API + Excel Internal Data"
    ws["B3"].font=_font(sz=11,c=P["dgrey"]); ws["B3"].alignment=_al("left","center")
    ws.row_dimensions[3].height=24

    # Divider
    ws.merge_cells("B4:E4"); ws["B4"].fill=_f(P["navy"]); ws.row_dimensions[4].height=3

    # KPI Cards (row 6–9, cols B-E, one card each)
    total_products  = len(up)
    critical_items  = int((up["stock_coverage_cat"]=="Critical").sum())
    reorder_alerts  = int(up["reorder_alert"].sum())
    total_inv_value = up["total_inventory_value"].sum()
    total_orders    = len(eo)
    total_spend     = eo["grand_total"].sum()
    avg_rating      = up["overall_rating"].mean() if "overall_rating" in up.columns else 0

    kpis = [
        (P["navy"],    "TOTAL PRODUCTS",      f"{total_products:,}",           "From XML Catalog"),
        (P["red"],     "CRITICAL STOCK",       f"{critical_items}",             "≤7 days supply"),
        (P["amber"],   "REORDER ALERTS",       f"{reorder_alerts}",             "Below reorder point"),
        (P["teal"],    "INVENTORY VALUE",      f"${total_inv_value:,.0f}",      "Combined stock"),
        (P["orange"],  "TOTAL ORDERS",         f"{total_orders}",               "Active PO records"),
        (P["green"],   "TOTAL SPEND",          f"${total_spend:,.0f}",          "All order totals"),
    ]

    kpi_positions = [("B",6),("C",6),("D",6),("E",6),("B",10),("C",10),("D",10),("E",10)]
    for idx, (col,row) in enumerate(kpi_positions[:len(kpis)]):
        color,label,value,sub = kpis[idx]
        ws.merge_cells(f"{col}{row}:{col}{row+3}")
        cell = ws.cell(row=row, column=ord(col)-64)
        from openpyxl.utils import column_index_from_string
        ci = column_index_from_string(col)

        for r in range(row, row+4):
            for c_ in range(ci, ci+1):
                ws.cell(r,c_).fill=_f(color)
                ws.cell(r,c_).border=_MB

        cell.value=f"{label}\n{value}\n{sub}"
        cell.font=_font(True,11,P["white"]); cell.alignment=_al("center","center",True)
        ws.row_dimensions[row].height=18; ws.row_dimensions[row+1].height=18
        ws.row_dimensions[row+2].height=18; ws.row_dimensions[row+3].height=18

    # Sheet guide
    ws.row_dimensions[15].height=6
    ws["B16"].value="Report Contents"; ws["B16"].font=_font(True,12,P["navy"])
    ws.row_dimensions[16].height=22
    guide=[
        ("Executive_Summary","Top-line supplier KPIs with conditional colour coding"),
        ("Product_Master","Full merged product data from XML + Excel"),
        ("Inventory_Alerts","Items needing immediate reorder action"),
        ("Order_Analysis","Purchase order trends with charts"),
        ("Supplier_Scorecard","Vendor ratings and spend analysis"),
        ("XML_Catalog","Raw parsed XML product catalog"),
        ("XML_Orders","Raw parsed XML purchase orders"),
    ]
    for i,(s,d) in enumerate(guide,17):
        ws.row_dimensions[i].height=18
        ws.cell(i,2,s).font=_font(True,9,P["teal"])
        ws.cell(i,3,d).font=_font(sz=9)


# ══════════════════════════════════════════════════════════════════════════════
# Sheet 2 — Executive Summary
# ══════════════════════════════════════════════════════════════════════════════
def _exec_summary(wb, up, eo):
    ws = wb.create_sheet("Executive_Summary")
    ws.sheet_view.showGridLines=False
    _col_widths(ws,{"A":3,"B":28,"C":16,"D":16,"E":16,"F":16,"G":16})

    ws.merge_cells("B1:G1")
    ws["B1"].value="Executive Summary"; ws["B1"].font=_font(True,16,P["navy"])
    ws["B1"].alignment=_al("left","center"); ws.row_dimensions[1].height=34

    # Category breakdown
    ws.merge_cells("B3:G3")
    ws["B3"].value="Category Performance"; ws["B3"].font=_font(True,11,P["navy"])
    ws.row_dimensions[3].height=20

    _hdr(ws,4,["Category","Products","Avg Price","Total Stock Value","Reorder Alerts","Critical Items"],
         P["navy"],sc=2)

    cat_grp = up.groupby("category",as_index=False).agg(
        products=("sku","count"),
        avg_price=("unit_price_usd","mean"),
        total_stock_value=("total_inventory_value","sum"),
        reorder_alerts=("reorder_alert","sum"),
        critical=("stock_coverage_cat",lambda x:(x=="Critical").sum()),
    ).round(2)

    _data_block(ws, cat_grp, 5, sc=2)

    cat_end = 5 + len(cat_grp) - 1

    # Coverage distribution below
    rr = cat_end + 3
    ws.merge_cells(f"B{rr}:G{rr}")
    ws.cell(rr,2,"Stock Coverage Distribution").font=_font(True,11,P["navy"])
    ws.row_dimensions[rr].height=20

    cov = up["stock_coverage_cat"].value_counts().reset_index()
    cov.columns=["Coverage","Count"]
    cov["Pct"] = (cov["Count"]/len(up)*100).round(1).astype(str)+"%"
    _hdr(ws,rr+1,["Coverage Category","Count","Percentage"],P["teal"],sc=2)
    _data_block(ws, cov, rr+2, sc=2)

    cov_end = rr+2+len(cov)-1

    # Bar chart — category avg price
    chart_data_row = cat_end+2
    for i,row in enumerate(cat_grp.itertuples(), 1):
        ws.cell(chart_data_row+i, 10, row.category)
        ws.cell(chart_data_row+i, 11, row.avg_price)
        ws.cell(chart_data_row+i, 12, row.total_stock_value)
    ws.cell(chart_data_row,11,"Avg Price"); ws.cell(chart_data_row,12,"Stock Value")

    bc = BarChart(); bc.type="col"; bc.grouping="clustered"
    bc.title="Avg Unit Price by Category"; bc.y_axis.title="USD"
    bc.width=20; bc.height=13
    data_ref = Reference(ws,min_col=11,max_col=11,min_row=chart_data_row,max_row=chart_data_row+len(cat_grp))
    cats_ref = Reference(ws,min_col=10,min_row=chart_data_row+1,max_row=chart_data_row+len(cat_grp))
    bc.add_data(data_ref,titles_from_data=True)
    bc.set_categories(cats_ref)
    bc.series[0].graphicalProperties.solidFill=P["teal"]
    ws.add_chart(bc, f"B{cov_end+3}")

    # Conditional formatting on avg_price column
    avg_col = get_column_letter(4)  # col D = avg_price
    ws.conditional_formatting.add(
        f"{avg_col}5:{avg_col}{cat_end}",
        ColorScaleRule(start_type="min",start_color="DDEEFF",
                       mid_type="percentile",mid_value=50,mid_color="AACCFF",
                       end_type="max",end_color=P["navy"])
    )
    ws.freeze_panes="B2"


# ══════════════════════════════════════════════════════════════════════════════
# Sheet 3 — Product Master
# ══════════════════════════════════════════════════════════════════════════════
def _product_master(wb, up):
    ws = wb.create_sheet("Product_Master")
    ws.sheet_view.showGridLines=False

    cols = ["sku","name","category","subcategory","unit_price_usd","stock_on_hand",
            "internal_stock","combined_stock","days_of_supply","stock_coverage_cat",
            "reorder_alert","total_inventory_value","total_order_qty","cost_centre",
            "assigned_buyer","lead_time_days","certified_standard","rohs_compliant"]
    display = [c for c in cols if c in up.columns]
    df = up[display].copy()

    _hdr(ws,1,[c.replace("_"," ").title() for c in display],P["navy"],sc=2,sz=9)
    for i,col in enumerate(display,2):
        ws.column_dimensions[get_column_letter(i)].width = max(12,min(26,len(col)+3))
    ws.column_dimensions["A"].width=3

    # Colour-coded rows by coverage
    cov_colors={"Critical":P["lred"],"Low":P["lorange"],"Adequate":P["lgreen"],"Excess":P["lblue"]}
    for ri,row in enumerate(df.itertuples(index=False),2):
        ws.row_dimensions[ri].height=14
        cov = getattr(row,"stock_coverage_cat","")
        bg = cov_colors.get(cov, P["row_alt"] if ri%2==0 else P["white"])
        for ci,val in enumerate(row,2):
            if isinstance(val,float) and val!=val: val=""
            if isinstance(val,bool): val="✓" if val else ""
            c = ws.cell(ri,ci,val)
            c.fill=_f(bg); c.font=_font(sz=8); c.alignment=_al(); c.border=_B

    ws.freeze_panes="C2"; ws.auto_filter.ref=ws.dimensions

    # Legend
    legend_row = len(df)+4
    ws.cell(legend_row,2,"Coverage Legend").font=_font(True,9,P["navy"])
    for i,(k,v) in enumerate(cov_colors.items(),legend_row+1):
        ws.cell(i,2,k).fill=_f(v); ws.cell(i,2).font=_font(sz=9); ws.cell(i,2).border=_B


# ══════════════════════════════════════════════════════════════════════════════
# Sheet 4 — Inventory Alerts
# ══════════════════════════════════════════════════════════════════════════════
def _inventory_alerts(wb, up):
    ws = wb.create_sheet("Inventory_Alerts")
    ws.sheet_view.showGridLines=False
    _col_widths(ws,{"A":3,"B":14,"C":28,"D":16,"E":14,"F":14,"G":14,"H":16,"I":16,"J":20})

    ws.merge_cells("B1:J1")
    ws["B1"].value="⚠  Inventory Alerts — Items Requiring Action"
    ws["B1"].font=_font(True,15,P["red"]); ws["B1"].alignment=_al("left","center")
    ws.row_dimensions[1].height=32

    alerts = up[up["reorder_alert"]==True].sort_values("days_of_supply").copy()
    alerts["action"] = alerts["days_of_supply"].apply(
        lambda d: "🔴 ORDER NOW" if d<=7 else ("🟡 ORDER SOON" if d<=30 else "🟢 MONITOR"))

    cols=["sku","name","category","combined_stock","days_of_supply",
          "reorder_point","lead_time_days","total_order_qty","action"]
    display=[c for c in cols if c in alerts.columns]
    df=alerts[display].head(50)

    _hdr(ws,2,[c.replace("_"," ").title() for c in display],P["red"],sc=2)

    for ri,row in enumerate(df.itertuples(index=False),3):
        ws.row_dimensions[ri].height=15
        dos = getattr(row,"days_of_supply",99)
        if isinstance(dos,str) or (isinstance(dos,float) and dos!=dos): dos=99
        bg = P["lred"] if dos<=7 else (P["lorange"] if dos<=30 else P["lgreen"])
        for ci,val in enumerate(row,2):
            if isinstance(val,float) and val!=val: val=""
            if isinstance(val,bool): val="Yes" if val else "No"
            c=ws.cell(ri,ci,val)
            c.fill=_f(bg); c.font=_font(sz=9); c.alignment=_al(); c.border=_B

    ws.freeze_panes="B3"

    # Summary counts
    sr = len(df)+5
    ws.cell(sr,2,"Alert Summary").font=_font(True,11,P["navy"])
    ws.cell(sr+1,2,"Order Now (≤7 days)").font=_font(sz=9)
    ws.cell(sr+1,3,f'=COUNTIF(J3:J{sr-2},"*ORDER NOW*")').font=_font(sz=9)
    ws.cell(sr+2,2,"Order Soon (≤30 days)").font=_font(sz=9)
    ws.cell(sr+2,3,f'=COUNTIF(J3:J{sr-2},"*ORDER SOON*")').font=_font(sz=9)
    ws.cell(sr+3,2,"Total Alerts").font=_font(True,sz=9)
    ws.cell(sr+3,3,f'=COUNTA(B3:B{sr-2})').font=_font(True,sz=9)


# ══════════════════════════════════════════════════════════════════════════════
# Sheet 5 — Order Analysis with Charts
# ══════════════════════════════════════════════════════════════════════════════
def _order_analysis(wb, eo, lines_df):
    ws = wb.create_sheet("Order_Analysis")
    ws.sheet_view.showGridLines=False
    _col_widths(ws,{"A":3,"B":16,"C":20,"D":14,"E":14,"F":14,"G":14,"H":14})

    ws.merge_cells("B1:H1")
    ws["B1"].value="Purchase Order Analysis"
    ws["B1"].font=_font(True,16,P["navy"]); ws["B1"].alignment=_al("left","center")
    ws.row_dimensions[1].height=34

    # Orders by status
    ws.merge_cells("B3:H3")
    ws["B3"].value="Orders by Status"; ws["B3"].font=_font(True,11,P["navy"])
    status_grp = eo.groupby("status",as_index=False).agg(
        count=("order_id","count"), total=("grand_total","sum")).round(2)
    _hdr(ws,4,["Status","Order Count","Total Value (USD)"],P["teal"],sc=2)
    _data_block(ws,status_grp,5,sc=2)
    st_end=5+len(status_grp)-1

    # Orders by supplier
    rr=st_end+3
    ws.merge_cells(f"B{rr}:H{rr}")
    ws.cell(rr,2,"Spend by Supplier").font=_font(True,11,P["navy"])
    sup_grp = eo.groupby("supplier",as_index=False).agg(
        orders=("order_id","count"), spend=("grand_total","sum")).round(2)
    sup_grp=sup_grp.sort_values("spend",ascending=False)
    _hdr(ws,rr+1,["Supplier","Order Count","Total Spend (USD)"],P["orange"],sc=2)
    _data_block(ws,sup_grp,rr+2,sc=2)
    sup_end=rr+2+len(sup_grp)-1

    # Chart data area (col 10+)
    # Status pie chart data
    for i,row in enumerate(status_grp.itertuples(),1):
        ws.cell(1+i,10,row.status); ws.cell(1+i,11,row.count)
    ws.cell(1,11,"Count")

    pc=PieChart()
    pc.title="Orders by Status"; pc.width=16; pc.height=12
    data_r=Reference(ws,min_col=11,max_col=11,min_row=1,max_row=1+len(status_grp))
    cats_r=Reference(ws,min_col=10,min_row=2,max_row=1+len(status_grp))
    pc.add_data(data_r,titles_from_data=True); pc.set_categories(cats_r)
    ws.add_chart(pc,f"B{sup_end+3}")

    # Supplier spend bar chart
    for i,row in enumerate(sup_grp.itertuples(),1):
        ws.cell(20+i,10,row.supplier); ws.cell(20+i,11,row.spend)
    ws.cell(20,11,"Spend")

    bc=BarChart(); bc.type="bar"; bc.title="Supplier Spend"; bc.x_axis.title="USD"
    bc.width=20; bc.height=13
    dr=Reference(ws,min_col=11,max_col=11,min_row=20,max_row=20+len(sup_grp))
    cr=Reference(ws,min_col=10,min_row=21,max_row=20+len(sup_grp))
    bc.add_data(dr,titles_from_data=True); bc.set_categories(cr)
    bc.series[0].graphicalProperties.solidFill=P["orange"]
    ws.add_chart(bc,f"E{sup_end+3}")

    ws.freeze_panes="B2"


# ══════════════════════════════════════════════════════════════════════════════
# Sheet 6 — Supplier Scorecard
# ══════════════════════════════════════════════════════════════════════════════
def _supplier_scorecard(wb, suppliers_df, eo):
    ws = wb.create_sheet("Supplier_Scorecard")
    ws.sheet_view.showGridLines=False
    _col_widths(ws,{"A":3,"B":26,"C":12,"D":16,"E":16,"F":16,"G":18,"H":18,"I":18})

    ws.merge_cells("B1:I1")
    ws["B1"].value="Supplier Scorecard"
    ws["B1"].font=_font(True,16,P["navy"]); ws["B1"].alignment=_al("left","center")
    ws.row_dimensions[1].height=34

    # Merge spend from orders
    spend = eo.groupby("supplier",as_index=False)["grand_total"].sum().rename(
        columns={"grand_total":"po_spend"})
    sc = suppliers_df.merge(spend, left_on="supplier_name", right_on="supplier", how="left")
    sc["po_spend"] = sc["po_spend"].fillna(0)

    cols=["supplier_name","country","quality_rating","delivery_rating","overall_rating",
          "payment_terms","annual_spend_usd","po_spend"]
    disp=[c for c in cols if c in sc.columns]
    _hdr(ws,2,[c.replace("_"," ").title() for c in disp],P["navy"],sc=2)

    for ri,row in enumerate(sc[disp].itertuples(index=False),3):
        ws.row_dimensions[ri].height=18
        bg = P["row_alt"] if ri%2==0 else P["white"]
        for ci,val in enumerate(row,2):
            if isinstance(val,float) and val!=val: val=""
            c=ws.cell(ri,ci,val); c.fill=_f(bg)
            c.font=_font(sz=9); c.alignment=_al(); c.border=_B

    # Conditional: colour quality rating column (col D = index 4)
    qcol=get_column_letter(4)
    ws.conditional_formatting.add(f"{qcol}3:{qcol}{3+len(sc)-1}",
        CellIsRule(operator="greaterThanOrEqual",formula=["4.5"],
                   fill=_f(P["lgreen"]),font=_font(c=P["green"])))
    ws.conditional_formatting.add(f"{qcol}3:{qcol}{3+len(sc)-1}",
        CellIsRule(operator="lessThan",formula=["3.5"],
                   fill=_f(P["lred"]),font=_font(c=P["red"])))

    ws.freeze_panes="B3"

    # Radar-style summary bar chart
    chart_data_r=len(sc)+5
    for i,row in enumerate(sc[["supplier_name","quality_rating","delivery_rating","overall_rating"]].itertuples(index=False),1):
        ws.cell(chart_data_r+i,10,row.supplier_name)
        ws.cell(chart_data_r+i,11,row.quality_rating)
        ws.cell(chart_data_r+i,12,row.delivery_rating)
        ws.cell(chart_data_r+i,13,row.overall_rating)
    ws.cell(chart_data_r,11,"Quality"); ws.cell(chart_data_r,12,"Delivery"); ws.cell(chart_data_r,13,"Overall")

    bc=BarChart(); bc.type="col"; bc.grouping="clustered"
    bc.title="Supplier Ratings Comparison"; bc.y_axis.title="Rating (0-5)"
    bc.y_axis.scaling.min=0; bc.y_axis.scaling.max=5
    bc.width=24; bc.height=14
    dr=Reference(ws,min_col=11,max_col=13,min_row=chart_data_r,max_row=chart_data_r+len(sc))
    cr=Reference(ws,min_col=10,min_row=chart_data_r+1,max_row=chart_data_r+len(sc))
    bc.add_data(dr,titles_from_data=True); bc.set_categories(cr)
    bc.series[0].graphicalProperties.solidFill=P["teal"]
    bc.series[1].graphicalProperties.solidFill=P["amber"]
    bc.series[2].graphicalProperties.solidFill=P["navy"]
    ws.add_chart(bc,f"B{len(sc)+8}")


# ══════════════════════════════════════════════════════════════════════════════
# Sheet 7 & 8 — Raw XML sheets
# ══════════════════════════════════════════════════════════════════════════════
def _raw_sheet(wb, name, df, color):
    ws=wb.create_sheet(name); ws.sheet_view.showGridLines=False
    _hdr(ws,1,[c.replace("_"," ").title() for c in df.columns],color,sc=2,sz=9)
    ws.column_dimensions["A"].width=3
    for i,col in enumerate(df.columns,2):
        ws.column_dimensions[get_column_letter(i)].width=max(12,min(26,len(col)+3))
    _data_block(ws,df,2,sc=2)
    ws.freeze_panes="B2"; ws.auto_filter.ref=ws.dimensions


# ══════════════════════════════════════════════════════════════════════════════
# Main export
# ══════════════════════════════════════════════════════════════════════════════
def build(unified_products, enriched_orders, lines_df,
          catalog_df, orders_df, suppliers_df, output_path):

    wb=Workbook()
    _cover(wb, unified_products, enriched_orders)
    _exec_summary(wb, unified_products, enriched_orders)
    _product_master(wb, unified_products)
    _inventory_alerts(wb, unified_products)
    _order_analysis(wb, enriched_orders, lines_df)
    _supplier_scorecard(wb, suppliers_df, enriched_orders)
    _raw_sheet(wb,"XML_Catalog", catalog_df.head(80), P["teal"])
    _raw_sheet(wb,"XML_Orders",  orders_df.head(60),  P["orange"])

    wb.save(output_path)
    print(f"  ✓ Excel report → {output_path}")
    return output_path
