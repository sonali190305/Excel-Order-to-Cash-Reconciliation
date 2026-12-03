# Order-to-Cash (O2C) Reconciliation & SLA Tracker (Excel)

## Business Problem
Reconciled messy weekly warehouse dispatch logs with finance payment settlement records to find dispatched orders with no payment record, pending settlements, orphan payments, and 3-day delivery SLA breaches across four regions.

*Note: This is a practice project built on a sample dataset of 20 orders.*

## Key Excel Skills Used
- **Data Cleaning:** `TRIM`, `UPPER`, `PROPER`, Paste Values, and duplicate removal by primary key
- **Reconciliation & Logic:** `XLOOKUP` (cross-sheet matching and reverse audit), nested `IF` for SLA breach flags
- **Reporting & Visualization:** `SUMIFS`, `COUNTIF`, PivotTables, Slicers, Conditional Formatting, and Clustered Column Charts

## Key Findings
- **20 unique orders audited:** ₹84,700 total order value vs ₹36,200 pending balance (about 43%)
- **7 SLA breaches (35%):** orders delivered in more than 3 days
- **Reconciliation exceptions:**
  - 3 dispatched orders with no payment record (ORD-105, ORD-113, ORD-119)
  - 3 pending settlements (ORD-104, ORD-109, ORD-115)
  - 2 orphan payments with no dispatch record (ORD-999, ORD-121), total ₹6,900

## Insights
- 3 of the 7 SLA-breached orders are also unpaid. They hold ₹21,100, about 58% of the total pending balance.
- North has the highest pending balance (₹18,900). South has no pending balance but 2 SLA breaches.
- Suggested action: follow up on late and unpaid orders first, and check the 2 orphan payments with the finance team.

## Dashboard Preview
![Dashboard Preview](dashboard_preview.png)

## Files
- `O2C_Reconciliation_SLA_Tracker.xlsx` – Excel workbook (raw data, clean data, summary and dashboard)
- `dashboard_preview.png` – Dashboard screenshot
