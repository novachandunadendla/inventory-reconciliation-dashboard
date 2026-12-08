"""
Inventory Reconciliation Dashboard — build script
By Nova Chandu Nadendla

What it does:
  Generates SIMULATED inventory data (60 SKUs, TikTok Shop-style
  e-commerce assortment) and builds an Excel workbook with:
    - Inventory_Data: simulated WMS vs physical counts
    - Reconciliation: variance, type and status per SKU
    - KPI_Dashboard: live Excel formulas for accuracy, exception rate, etc.
    - Discrepancy_Log: only the SKUs that need action

Data is SIMULATED and anonymised. It is NOT real YQN Logistics or
Kohli Polymers company data. It is modelled on the kind of
reconciliation work Chandu does at YQN (250-300 SKUs/day,
discrepancies and overages) and at Kohli (Excel inventory records,
physical vs digital reconciliation).

Run:
  python3 build_dashboard.py
  -> creates inventory_reconciliation_dashboard.xlsx in this folder

Python level: basic. Uses only random + openpyxl.
"""
import random
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

random.seed(42)  # deterministic, so results are reproducible

# --- Simulated catalogue (generic product names, no real brands) ---
CATALOGUE = [
    ("Electronics Accessories", "Phone Case"), ("Electronics Accessories", "USB Cable"),
    ("Electronics Accessories", "Wireless Earbuds"), ("Electronics Accessories", "Power Bank"),
    ("Electronics Accessories", "Screen Protector"), ("Home Goods", "Storage Box"),
    ("Home Goods", "LED Lamp"), ("Home Goods", "Kitchen Organiser"),
    ("Home Goods", "Cushion Cover"), ("Home Goods", "Wall Hook Set"),
    ("Apparel", "T-Shirt"), ("Apparel", "Hoodie"), ("Apparel", "Socks Pack"),
    ("Apparel", "Cap"), ("Apparel", "Scarf"), ("Toys", "Building Blocks"),
    ("Toys", "Plush Toy"), ("Toys", "Puzzle Set"), ("Toys", "Toy Car"),
    ("Toys", "Doll"), ("Beauty", "Lip Balm"), ("Beauty", "Face Cream"),
    ("Beauty", "Shampoo"), ("Beauty", "Hand Soap"), ("Beauty", "Makeup Brush Set"),
]
ROOT_CAUSES = [
    "Counting error at receiving", "Picking error", "Damaged item not booked out",
    "Return not processed in WMS", "Wrong storage location", "Supplier short shipment",
    "Duplicate scan", "Item moved without WMS update",
]
LOCATIONS = ["A01", "A02", "A03", "B01", "B02", "B03", "C01", "C02", "C03", "D01", "D02", "D03"]

# --- Generate 60 simulated SKUs ---
rows = []
for i in range(60):
    category, product = CATALOGUE[i % len(CATALOGUE)]
    sku = f"SKU-{1001 + i}"
    wms_qty = random.randint(20, 400)
    # About 65% match exactly; the rest have a small variance.
    if random.random() < 0.65:
        physical_qty = wms_qty
        cause, days = "", 0
    else:
        delta = random.choice([-8, -5, -3, -2, -1, 1, 2, 3, 5, 7])
        physical_qty = max(0, wms_qty + delta)
        cause = random.choice(ROOT_CAUSES)
        days = random.randint(1, 5)
    variance = physical_qty - wms_qty
    if variance == 0:
        vtype, status = "Match", "OK — no action"
    elif variance < 0:
        vtype, status = "Shortage", "Open — investigate"
    else:
        vtype, status = "Overage", "Open — investigate"
    rows.append({
        "sku": sku, "product": f"{product} {i // len(CATALOGUE) + 1}",
        "category": category, "location": random.choice(LOCATIONS),
        "wms": wms_qty, "physical": physical_qty, "variance": variance,
        "type": vtype, "status": status, "cause": cause, "days": days,
    })

# --- Build workbook ---
wb = Workbook()
NAVY = "0F2A44"
TEAL = "0E7A6D"
LIGHT = "E6EDF2"
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
TITLE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=14)
SUB_FONT = Font(name="Calibri", color="3D556B", size=10)
THIN = Side(style="thin", color="D3DDE5")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def style_header(ws, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[1].height = 30

def add_title_block(ws, title, subtitle, ncols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    ws.cell(row=2, column=1, value=subtitle).font = SUB_FONT
    ws.cell(row=2, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 30

# Sheet 1: Inventory_Data (raw simulated counts)
ws = wb.active
ws.title = "Inventory_Data"
ws.sheet_properties.pageSetUpPr.fitToPage = True
headers = ["SKU", "Product", "Category", "Storage Location", "WMS Qty", "Physical Qty"]
ws.append(headers)
style_header(ws, len(headers))
for r in rows:
    ws.append([r["sku"], r["product"], r["category"], r["location"], r["wms"], r["physical"]])
for row in ws.iter_rows(min_row=2, max_row=61, max_col=6):
    for cell in row:
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center" if cell.column >= 4 else "left")
ws.column_dimensions["A"].width = 11
ws.column_dimensions["B"].width = 24
ws.column_dimensions["C"].width = 24
ws.column_dimensions["D"].width = 16
ws.column_dimensions["E"].width = 11
ws.column_dimensions["F"].width = 14
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:F{len(rows) + 1}"

# Sheet 2: Reconciliation (variance + status, with formulas)
ws2 = wb.create_sheet("Reconciliation")
headers2 = ["SKU", "Product", "WMS Qty", "Physical Qty", "Variance (Physical - WMS)",
            "Variance Type", "Status", "Root Cause (simulated)", "Days to Resolve"]
ws2.append(headers2)
style_header(ws2, len(headers2))
for i, r in enumerate(rows, start=2):
    ws2.append([r["sku"], r["product"], r["wms"], r["physical"],
                f"=D{i}-C{i}",
                f'=IF(E{i}=0,"Match",IF(E{i}<0,"Shortage","Overage"))',
                f'=IF(E{i}=0,"OK — no action","Open — investigate")',
                r["cause"], r["days"]])
    for cell in ws2[i]:
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws2.conditional_formatting.add(f"E2:E{len(rows) + 1}",
                               CellIsRule(operator="lessThan", formula=["0"],
                                          fill=PatternFill("solid", fgColor="FCE4E4"),
                                          font=Font(color="9B1C1C", bold=True)))
ws2.conditional_formatting.add(f"E2:E{len(rows) + 1}",
                               CellIsRule(operator="greaterThan", formula=["0"],
                                          fill=PatternFill("solid", fgColor="FDF3E0"),
                                          font=Font(color="8A5A00", bold=True)))
widths = [11, 24, 11, 14, 22, 15, 20, 32, 15]
for i, w in enumerate(widths, start=1):
    ws2.column_dimensions[get_column_letter(i)].width = w
ws2.freeze_panes = "A2"
ws2.auto_filter.ref = f"A1:I{len(rows) + 1}"

# Sheet 3: KPI_Dashboard (live formulas, referencing Reconciliation)
ws3 = wb.create_sheet("KPI_Dashboard")
add_title_block(ws3,
    "Inventory Reconciliation — KPI Dashboard",
    "SIMULATED DATA — for demonstration only. Modelled on inbound/outbound reconciliation work at YQN Logistics (Dormagen) and Kohli Polymers. Not real company data.",
    2)
n = len(rows)
kpis = [
    ("Total SKUs counted", f"=COUNTA(Reconciliation!A2:A{n + 1})", "SKUs in this simulated count"),
    ("SKUs matched (no variance)", f'=COUNTIF(Reconciliation!F2:F{n + 1},"Match")', "Physical = WMS"),
    ("SKUs with a discrepancy", f'=COUNTIF(Reconciliation!F2:F{n + 1},"Shortage")+COUNTIF(Reconciliation!F2:F{n + 1},"Overage")', "Shortage + Overage"),
    ("Inventory accuracy rate", f'=B6/B5', "Matched / Total — format as %"),
    ("Discrepancy (exception) rate", f'=B7/B5', "Discrepancies / Total — format as %"),
    ("Shortage SKUs", f'=COUNTIF(Reconciliation!F2:F{n + 1},"Shortage")', ""),
    ("Overage SKUs", f'=COUNTIF(Reconciliation!F2:F{n + 1},"Overage")', ""),
    ("Total shortage units", f'=SUMIF(Reconciliation!F2:F{n + 1},"Shortage",Reconciliation!E2:E{n + 1})', "Negative variance, in units"),
    ("Total overage units", f'=SUMIF(Reconciliation!F2:F{n + 1},"Overage",Reconciliation!E2:E{n + 1})', "Positive variance, in units"),
    ("Total WMS units", f"=SUM(Reconciliation!C2:C{n + 1})", ""),
    ("Total physical units", f"=SUM(Reconciliation!D2:D{n + 1})", ""),
    ("Average days to resolve (open cases)", f'=AVERAGEIF(Reconciliation!G2:G{n + 1},"Open — investigate",Reconciliation!I2:I{n + 1})', "Days, simulated"),
]
# Rows 4 onwards: KPI name in A, value in B, note in C. Formulas above use B5..B16,
# so write the header at row 4 and data from row 5.
ws3.cell(row=4, column=1, value="KPI").font = HEADER_FONT
ws3.cell(row=4, column=1).fill = HEADER_FILL
ws3.cell(row=4, column=2, value="Value").font = HEADER_FONT
ws3.cell(row=4, column=2).fill = HEADER_FILL
ws3.cell(row=4, column=3, value="Note").font = HEADER_FONT
ws3.cell(row=4, column=3).fill = HEADER_FILL
for i, (name, formula, note) in enumerate(kpis, start=5):
    ws3.cell(row=i, column=1, value=name).font = Font(bold=True)
    ws3.cell(row=i, column=2, value=formula)
    ws3.cell(row=i, column=3, value=note).font = SUB_FONT
    for c in range(1, 4):
        ws3.cell(row=i, column=c).border = BORDER
# Fix the two formula references: B6 is matched, B5 is total, etc.
# Row mapping: row 5=Total, 6=Matched, 7=Discrepancies, 8=Accuracy, 9=Exception rate
ws3["B8"] = "=B6/B5"
ws3["B9"] = "=B7/B5"
ws3["B8"].number_format = "0.0%"
ws3["B9"].number_format = "0.0%"
ws3["B16"].number_format = "0.0"
ws3.column_dimensions["A"].width = 42
ws3.column_dimensions["B"].width = 18
ws3.column_dimensions["C"].width = 48
r = 18
ws3.cell(row=r, column=1, value="How to read this (for a recruiter / interviewer):").font = Font(bold=True, color=NAVY)
ws3.cell(row=r + 1, column=1, value="1. Count in TikTok WMS, count physically, compare — that is the Reconciliation sheet.").font = SUB_FONT
ws3.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=3)
ws3.cell(row=r + 2, column=1, value="2. Every variance gets a type (Shortage / Overage), a status, and a root cause — see the Discrepancy_Log sheet.").font = SUB_FONT
ws3.merge_cells(start_row=r + 2, start_column=1, end_row=r + 2, end_column=3)
ws3.cell(row=r + 3, column=1, value="3. The KPIs above are live Excel formulas — change a count and the accuracy rate updates.").font = SUB_FONT
ws3.merge_cells(start_row=r + 3, start_column=1, end_row=r + 3, end_column=3)

# Sheet 4: Discrepancy_Log (only open cases)
ws4 = wb.create_sheet("Discrepancy_Log")
ws4.append(["SKU", "Product", "Location", "Variance", "Type", "Root Cause (simulated)", "Days to Resolve", "Action"])
style_header(ws4, 8)
for r in rows:
    if r["variance"] != 0:
        action = ("Recount + check receiving documents" if r["variance"] < 0
                  else "Check putaway / returns — find the extra units in WMS")
        ws4.append([r["sku"], r["product"], r["location"], r["variance"],
                    r["type"], r["cause"], r["days"], action])
        for cell in ws4[ws4.max_row]:
            cell.border = BORDER
            cell.alignment = Alignment(wrap_text=True, vertical="center")
for i, w in enumerate([11, 24, 11, 11, 11, 32, 15, 42], start=1):
    ws4.column_dimensions[get_column_letter(i)].width = w
ws4.freeze_panes = "A2"
ws4.auto_filter.ref = f"A1:H{ws4.max_row}"

wb.save("inventory_reconciliation_dashboard.xlsx")
print(f"Built inventory_reconciliation_dashboard.xlsx with {len(rows)} simulated SKUs")
matched = sum(1 for r in rows if r["variance"] == 0)
print(f"Matched: {matched}/{len(rows)} ({matched / len(rows):.1%} accuracy)")
print(f"Shortages: {sum(1 for r in rows if r['variance'] < 0)}, "
      f"Overages: {sum(1 for r in rows if r['variance'] > 0)}")
