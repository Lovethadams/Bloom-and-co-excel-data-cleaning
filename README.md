# Bloom & Co. — Sales Data Cleaning & Reporting Project

A real-world data cleaning exercise: taking a messy monthly sales export from a small
online wellness retail shop and turning it into a clean, analysis-ready dataset with a
summary report — all done manually in Excel to demonstrate core data-cleaning skills.

## The Problem

Bloom & Co. is a small online wellness retail shop. Their monthly order export (pulled
from a basic storefront tool) comes out messy every time:

- Mixed date formats (`6/9/2026`, `20-06-2026`, `2026-06-04`, `Jun 9, 2026`)
- Duplicate order entries
- Inconsistent text casing (`YOGA MAT`, `yoga mat`, `Yoga Mat`)
- Typos and inconsistent category names (`Fitnes`, `Beuaty`, `Homeware`, `Wellnes`)
- Stray currency symbols and mislabeled currency in the price column (`$29.00`,
  `15.00 USD`, `NGN 45.00`)
- Leading/trailing whitespace in text fields
- Missing customer names and quantities
- Fully blank rows (export artifacts)

The owner needs a clean, trustworthy sales report built from this data every month.
This project shows the full path from raw export to that report.

### Before — Raw Export (sample)
<img width="1621" height="1116" alt="raw-export-sample" src="https://github.com/user-attachments/assets/7db53677-7422-4325-b668-7f1417dc6175" />


## Tools Used

- Microsoft Excel — formulas, Find & Replace, PivotTables, PivotCharts

## Data Cleaning Process

1. **Removed blank rows** — identified rows that were fully empty across every column
   and deleted them, while leaving rows with only a single missing field intact.
2. **Trimmed whitespace** — used `TRIM()` to remove stray leading/trailing spaces from
   Customer Name, Product, Category, and Channel fields.
3. **Standardized text casing** — used `PROPER()` combined with `TRIM()` to convert
   inconsistent casing (e.g. `YOGA MAT` / `yoga mat`) into consistent Title Case.
4. **Fixed category typos** — used Find & Replace to correct misspelled/inconsistent
   category labels down to 4 standard categories: Home, Fitness, Wellness, Beauty.
5. **Standardized dates** — built a formula to detect and correctly parse 4 different
   date formats (MM/DD/YYYY, DD-MM-YYYY, YYYY-MM-DD, and written-out dates like
   "Jun 9, 2026") into a single consistent date format.
6. **Cleaned the price column** — stripped currency symbols and text (`$`, `USD`,
   `NGN`) and converted all price values from text into true numeric values.
7. **Handled missing values** — flagged blank customer names as "Unknown Customer"
   rather than leaving them blank, and defaulted missing quantities to 1 for review.
8. **Removed duplicate orders** — used Excel's Remove Duplicates tool, keyed on Order
   ID, to eliminate exact duplicate entries.
9. **Added a calculated Total column** — `Quantity × Unit Price` for every order, to
   support revenue analysis.

### After — Cleaned Data (sample)
<img width="1605" height="1116" alt="cleaned-data-sample" src="https://github.com/user-attachments/assets/e0ac2a1b-2dcc-434e-87e6-0299977d545a" />


## Result

- **Raw data:** 173 rows, multiple data quality issues
- **Cleaned data:** 161 unique, standardized rows ready for analysis
- **Total revenue analyzed:** $18,167 (April–June 2026)

## Summary Report

Built directly from the cleaned dataset using PivotTables and PivotCharts:

- **Revenue by Category** — bar chart breakdown across Home, Fitness, Wellness, Beauty
- **Monthly Revenue Trend** — line chart showing revenue by month (Apr → May → Jun)
- **Top 5 Customers by Revenue**

<img width="1385" height="679" alt="summary-report-sample" src="https://github.com/user-attachments/assets/b42469bb-3cee-47d2-8e24-a1e9a7e792bd" />



### A key insight from the cleaning process

"Unknown Customer" (orders where the original export had no customer name recorded)
ranked **#1** in revenue at $900 — higher than any single named customer. Rather than
hide or delete this gap, it was intentionally flagged and carried through to the final
report, since a good data cleaning process should surface data quality issues, not
quietly erase them.

## Files in This Repo

| File | Description |
|---|---|
| `bloom_and_co_data_cleaning.xlsx` | Full workbook — Raw Export, Cleaned Data, and Summary Report tabs |
| `raw-export-sample.png` | Screenshot of the raw messy data |
| `cleaned-data-sample.png` | Screenshot of the cleaned dataset |
| `summary-report-sample.png` | Screenshot of the final summary report and charts |

## Skills Demonstrated

Data quality auditing, text and date normalization, deduplication, formula-based
cleaning (`TRIM`, `PROPER`, date parsing), Find & Replace, PivotTables, PivotCharts,
and structured before/after documentation.
