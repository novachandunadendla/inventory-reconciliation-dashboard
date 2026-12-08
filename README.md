# Inventory Reconciliation Dashboard

**By Nova Chandu Nadendla** — MSc Technical Logistics, Universität Duisburg-Essen
Team Lead – Inbound & Outbound Operations, YQN Logistics, Dormagen

> **All data in this project is SIMULATED and anonymised.** It is not real
> YQN Logistics or Kohli Polymers company data. It is modelled on the kind
> of reconciliation work described below, so the method can be shown and
> discussed in an interview without sharing any real company figures.

## The problem

In a warehouse, three numbers should agree — and often don't:

1. what was received (inbound),
2. what the warehouse management system (WMS) says is in stock,
3. what is actually on the shelf (physical count).

At YQN Logistics I reconcile physical counts against WMS records every
day, handling discrepancies and overages for around 250–300 SKUs a day.
At Kohli Polymers I built Excel inventory records and reconciled physical
inventory against digital records with production and operations teams.
A shortage can stop a dispatch; an overage usually means a putaway or a
return was never booked in the WMS. Both need a root cause, not just a
correction.

## What Chandu did (real work this is based on)

- Daily inbound/outbound reconciliation in TikTok WMS at YQN, Dormagen
  (team of 10, PDA scanning, exception orders, discrepancy and overage
  handling, storage location allocation).
- Excel-based inventory records and physical-vs-digital reconciliation
  at Kohli Polymers, Jüchen, including RFID-based tracking and
  standardised inventory documentation.

This project turns that routine into a repeatable, auditable tool.

## What this project does

- Generates 60 simulated SKUs (TikTok Shop-style assortment:
  electronics accessories, home goods, apparel, toys, beauty).
- Compares WMS quantity vs physical quantity per SKU.
- Flags every variance as **Match / Shortage / Overage**, with a status,
  a simulated root cause, and days to resolve.
- Calculates live KPIs in Excel: inventory accuracy rate, discrepancy
  (exception) rate, shortage/overage units, and average days to resolve.

### Simulated result (seed 42, reproducible)

- 60 SKUs counted, 44 matched — **73.3% accuracy**
- 16 discrepancies (26.7% exception rate): 10 shortages (34 units),
  6 overages (24 units)
- Average days to resolve open cases: 3.4 days
- Top root causes: damaged item not booked out (4x), wrong storage
  location (4x)

## Tools used

- Microsoft Excel (proficient) — workbook, formulas, conditional
  formatting, filters
- Python (basic) — `random` + `openpyxl` to generate the data and build
  the workbook reproducibly

## Files

| File | What it is |
|---|---|
| `inventory_reconciliation_dashboard.xlsx` | The workbook. Open it in Excel / LibreOffice. |
| `build_dashboard.py` | Generates the simulated data and builds the workbook. |
| `analyse_inventory.py` | Reads the workbook and prints the KPIs + root-cause breakdown in the terminal. |
| `README.md` | This file. |

### Workbook sheets

- **Inventory_Data** — simulated WMS vs physical counts per SKU.
- **Reconciliation** — variance (live formula), type, status, root cause.
  Shortages are highlighted red, overages amber.
- **KPI_Dashboard** — live Excel formulas. Change a count and the
  accuracy rate updates.
- **Discrepancy_Log** — only the SKUs that need action, with a suggested
  next step per case.

## How to run it (2-minute demo)

```bash
cd inventory-reconciliation-dashboard
python3 build_dashboard.py      # rebuilds the .xlsx from simulated data
python3 analyse_inventory.py    # prints KPIs and root causes in the terminal
```

Then open `inventory_reconciliation_dashboard.xlsx`:
1. Show **KPI_Dashboard** — accuracy 73.3%, exception rate 26.7%.
2. Open **Discrepancy_Log** — pick one shortage, talk through the
   recount and the receiving documents you would check first.
3. Change one physical quantity in **Reconciliation** and watch the
   KPI Dashboard update — that is the live-formula point.

## What I would do next (in a real warehouse)

1. Recount shortage SKUs first — a short shipment stops dispatch.
2. Trace overages to putaway / returns not booked in the WMS.
3. Fix the top root cause, then re-count that location the next day.

## Skills demonstrated

Inventory Management, Inventory Reconciliation, Exception Handling,
Root-Cause Analysis, Microsoft Excel, Python, WMS data, PDA / scanning
workflows (in the underlying process).
