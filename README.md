# Part 1 — Business Data Cleaning, Validation & Excel Reporting

## Problem Summary
A retail company exported order-level sales data from multiple internal systems. The raw export
contained inconsistent text formatting, mixed date formats, duplicate records, missing values,
invalid discounts, calculation mismatches, and order-status inconsistencies. The goal was to
produce a clean, validated, analysis-ready dataset plus summary reports for business review.

## Dataset Description
- **File:** `data/raw_orders.xlsx` — 932 rows × 21 columns of order-level transactions.
- **Key fields:** order/ship dates, customer & geography (segment, region, state, city),
  product (category, sub_category, product_name), commercials (quantity, unit_price, discount,
  sales, cost, profit), and status (payment_status, order_status).

## Tools Used
- Microsoft Excel — `TRIM`, `SUBSTITUTE`, Find & Replace, Flash Fill, `PROPER`, `IF`, `ROUND`,
  `MONTH`, `YEAR`, `COUNTIF`, `COUNTIFS`, `SUMIFS`, conditional formatting, charts.
- Calculated columns and summary tables are built as **live formulas** so the workbook recalculates
  if the data changes.

## Cleaning Steps Performed
1. Preserved the raw file untouched; all work done in `cleaned_orders.xlsx`.
2. Standardised 10 text fields (trim spaces, collapse double spaces, remove stray characters,
   fix case) — e.g. 16 `segment` variants reduced to 4.
3. Parsed all dates to ISO `YYYY-MM-DD`; flagged ship-before-order rows.
4. Removed 20 exact duplicate rows; flagged conflicting `order_id` duplicates for review.
5. Applied business rules for missing region/ship_mode/discount and invalid discounts.
6. Added calculated columns and a `data_quality_flag` (Clean / Warning / Invalid).

## Business Rules Applied
Missing `region`/`ship_mode` → `Unknown` (flagged); missing `discount` → 0; negative discount →
invalid (set 0, flagged); allowed discount range 0–0.80; Cancelled orders and Failed payments
excluded from completed-sales summaries; Refunded orders summarised separately; ship-date-before-
order-date flagged invalid. Full detail in `outputs/cleaning_log.md`.

## Summary of Data Quality Issues Found
| Issue | Count |
|-------|------:|
| Exact duplicate rows removed | 20 |
| Duplicate order_id rows flagged | 24 |
| Missing region / ship_mode / discount | 26 / 22 / 26 |
| Negative (invalid) discounts | 15 |
| Ship date before order date | 21 |
| Sales/profit calculation mismatches | 104 |
| Failed-payment-but-Completed orders | 2 |
| **Final:** Clean / Warning / Invalid | **730 / 144 / 38** |

## Summary of Final Pivot Reports (`outputs/pivot_summary.xlsx`)
- **By_Region** — completed sales & profit by region (sorted, filterable, bar chart).
- **By_Category_Sub** — sales & profit by category and sub-category (filterable).
- **By_ShipMode** — order count by ship mode.
- **By_Segment** — profit margin by customer segment.
- **Refund_Cancel_Failed** — refunded/cancelled/failed orders by region.
- **Monthly_Trend** — monthly completed-sales trend (sorted chronologically, line chart).

## Key Business Insights
- South and West regions generate the highest completed sales; all regions run a healthy
  ~27–30% profit margin.
- Home Office is the strongest segment by margin (~30%); Small Business has the highest revenue.
- Completed sales total ≈ ₹5.96M across the cleaned dataset (Cancelled orders and Failed payments excluded per the business rules).
- A material share of rows (~11%) failed the original sales/profit arithmetic, underlining the
  need for the recalculated columns.

## Assumptions and Limitations
Slash dates read as US M/D/Y, dash dates as D-M-Y (validated against the data); discount cap of
0.80 assumed; missing discounts treated as 0; conflicting order_id duplicates flagged not resolved;
original sales/profit preserved alongside recalculated values for audit. See `cleaning_log.md`.

## Screenshots
- `screenshots/raw_data_preview.png` — raw dataset before cleaning.
- `screenshots/cleaned_data_preview.png` — cleaned dataset with calculated columns.
- `screenshots/pivot_summary_1.png` — completed sales & profit by region.
- `screenshots/pivot_summary_2.png` — monthly sales trend.

## Repository Structure
```
part1_data_cleaning/
├── data/
│   ├── raw_orders.xlsx
│   └── cleaned_orders.xlsx
├── outputs/
│   ├── data_quality_report.xlsx
│   ├── pivot_summary.xlsx
│   └── cleaning_log.md
├── screenshots/
│   ├── raw_data_preview.png
│   ├── cleaned_data_preview.png
│   ├── pivot_summary_1.png
│   └── pivot_summary_2.png
└── README.md
```
