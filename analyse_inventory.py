"""
Inventory Reconciliation — analysis script
By Nova Chandu Nadendla

Reads the workbook built by build_dashboard.py and prints the same
KPIs in the terminal, plus a root-cause breakdown. Useful in an
interview: run it live and talk through the numbers.

Run:
  python3 build_dashboard.py
  python3 analyse_inventory.py

Data is SIMULATED — not real YQN / Kohli company data.
"""
from collections import Counter
from openpyxl import load_workbook

wb = load_workbook("inventory_reconciliation_dashboard.xlsx", data_only=False)
ws = wb["Reconciliation"]

rows = []
for row in ws.iter_rows(min_row=2, values_only=True):
    if row[0] is None:
        continue
    # Columns: SKU, Product, WMS, Physical, Variance(formula), Type(formula),
    # Status(formula), Root Cause, Days
    # Formulas are not evaluated by openpyxl, so recompute variance/type here.
    wms, physical = row[2], row[3]
    variance = physical - wms
    vtype = "Match" if variance == 0 else ("Shortage" if variance < 0 else "Overage")
    rows.append({"sku": row[0], "variance": variance, "type": vtype,
                 "cause": row[7] or "", "days": row[8] or 0})

total = len(rows)
matched = sum(1 for r in rows if r["type"] == "Match")
shortages = [r for r in rows if r["type"] == "Shortage"]
overages = [r for r in rows if r["type"] == "Overage"]
open_cases = shortages + overages

print("=== Inventory Reconciliation — simulated count ===")
print(f"Total SKUs:               {total}")
print(f"Matched:                  {matched} ({matched / total:.1%} accuracy)")
print(f"Discrepancies:            {len(open_cases)} ({len(open_cases) / total:.1%} exception rate)")
print(f"  Shortages:              {len(shortages)} SKUs, "
      f"{abs(sum(r['variance'] for r in shortages))} units short")
print(f"  Overages:               {len(overages)} SKUs, "
      f"{sum(r['variance'] for r in overages)} units over")
if open_cases:
    print(f"Average days to resolve:  {sum(r['days'] for r in open_cases) / len(open_cases):.1f} days")
print()
print("Root causes (simulated, open cases only):")
for cause, count in Counter(r["cause"] for r in open_cases).most_common():
    print(f"  {count:2d}x  {cause}")
print()
print("What I would do next (from my YQN / Kohli work):")
print("  1. Recount the shortage SKUs first — a short shipment stops dispatch.")
print("  2. Trace overages to putaway / returns not booked in the WMS.")
print("  3. Fix the top root cause, then re-count that location the next day.")
