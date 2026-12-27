# Task 03: Management KPI Dashboard

All data is synthetic practice data.

## Files
- input/: raw sales CSV and data dictionary
- output/Task03_KPI_Dashboard.xlsx: dashboard, data, reconciliation, notes
- output/dashboard-validation_filled.xlsx: completed reconciliation template
- output/validation_results.csv: test cases
- output/Task03_walkthrough.mp4: video
- evidence/: dashboard screenshots by filter state
- build.py: rebuilds the workbook and screenshots

## Tools
Python (pandas, openpyxl, Pillow), LibreOffice (recalculation and screenshots), ffmpeg (video).

## Steps
1. Trim and title-case region and category.
2. Remove 25 exact duplicates, then 10 invalid-date and 7 missing-price rows (483 rows left).
3. Build KPI cards, three charts and Region/Month dropdowns with SUMIFS and COUNTIFS.
4. Reconcile formula results with a separate pandas calculation.

## How to use
Open the workbook, pick Region and Month in the yellow cells. Reset by setting both to All.
2026-06 is listed on purpose to show the no-data state.

## Assumptions
- Returned orders count as 0 sales and 0 cost.
- No currency is given, so values are in currency units (CU).
- One row is one order.
- The trend chart follows the region filter only; the region chart follows the month filter only.

## Limitations
- Reconciliation is NOT against Task 02 output, which was not available when building. Compare before submitting.
- Filters tested by recalculating in LibreOffice, not by clicking in Microsoft Excel.
- Excluded rows may understate totals.
