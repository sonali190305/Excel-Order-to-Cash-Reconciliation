# Order-to-Cash (O2C) Reconciliation & SLA Tracker (Excel)

## Business Problem
Reconciled messy weekly warehouse dispatch logs with finance payment settlement records to identify unbilled dispatches, pending settlements, orphan payments, and 3-day delivery SLA breaches across four regions.

## Key Excel Skills Used
- **Data Cleaning:** `TRIM`, `UPPER`, `PROPER`, Paste Values, and primary-key deduplication
- **Reconciliation & Logic:** `XLOOKUP` (cross-sheet matching & reverse audit), nested `IF` statements for SLA breach flags
- **Reporting & Visualization:** `SUMIFS`, `COUNTIF`, interactive PivotTables, Slicers, Conditional Formatting, and Clustered Column Charts

## Key Findings
- **20 Unique Orders Audited:** ₹84,700 total order value vs. ₹36,200 pending balance
- **7 SLA Breaches (>3 days):** Flagged across regions for logistics follow-up
- **Reconciliation Exceptions:** Caught 3 unbilled dispatches (`Not Found`), 3 pending settlements, and 2 orphan payments (`ORD-999`, `ORD-121`)

![Dashboard Preview](dashboard_preview.png)
