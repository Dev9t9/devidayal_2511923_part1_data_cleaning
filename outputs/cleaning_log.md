# Cleaning Log — Part 1: Business Data Cleaning & Validation

**Source file:** `data/raw_orders.xlsx` (932 rows, 21 columns)
**Output file:** `data/cleaned_orders.xlsx` (912 rows, 35 columns)
**Tools:** Microsoft Excel (TRIM, SUBSTITUTE, IF, ROUND, COUNTIF, SUMIFS, COUNTIFS, conditional formatting), with formula-driven calculated columns.

---

## 1. Issues Found

| # | Issue | Where | Scale |
|---|-------|-------|-------|
| 1 | Case inconsistency, leading/trailing spaces, double internal spaces | `customer_name, segment, region, state, city, category, sub_category, ship_mode, payment_status, order_status` | e.g. `segment` had 16 spellings of 4 real values; `sub_category` 23 of 13 |
| 2 | Mixed date formats | `order_date, ship_date` | 4 formats each: `DD Mon YYYY`, `MM/DD/YYYY`, `DD-MM-YYYY`, `YYYY-MM-DD` |
| 3 | Ship date earlier than order date | `ship_date` vs `order_date` | 21 rows |
| 4 | Exact duplicate rows | whole row | 20 rows |
| 5 | Duplicate `order_id` with differing details | `order_id` | 24 rows |
| 6 | Missing values | `region` (26), `ship_mode` (22), `discount` (18 blank + 8 non-numeric) | 74 cells |
| 7 | Negative / invalid discounts | `discount` | 15 rows (kept set) |
| 8 | Sales / profit calculation mismatches | `sales, profit` | 104 rows vs recalculated values |
| 9 | Order-status inconsistency | `payment_status` vs `order_status` | 2 rows: Failed payment but order Completed |

## 2. Cleaning Actions Performed

**Text fields** — applied `=TRIM()` to remove leading/trailing and collapse multiple internal spaces, `=SUBSTITUTE()` to strip non-breaking spaces `CHAR(160)` and tab `CHAR(9)` characters, and proper-case standardisation so variants like `EAST`, `east `, `  East ` all become `East`. Equivalent to a combined formula:
`=PROPER(TRIM(SUBSTITUTE(SUBSTITUTE(A2,CHAR(160)," "),CHAR(9)," ")))`

**Dates** — all values parsed and re-emitted in ISO `YYYY-MM-DD`. Slash dates read as US `M/D/Y` and dash dates as `D-M-Y`; this was confirmed unambiguous because no slash date has a first part > 12 and no dash date has a second part > 12.

**Duplicates** — exact duplicates removed (first kept). Conflicting `order_id` duplicates were **not** deleted; they are retained and flagged for review.

**Calculated columns added** — `cleaned_discount`, `calculated_sales`, `calculated_profit`, `profit_margin`, `shipping_delay_days`, `order_month`, `order_year`, plus validation flags and `data_quality_flag`.

## 3. Business Rules Applied

| Rule | Decision |
|------|----------|
| Missing `region` | Filled as `Unknown`, flagged in `imputed_fields` and quality report |
| Missing `ship_mode` | Filled as `Unknown`, flagged |
| Missing `discount` | Set to `0` (all other sales fields valid), flagged `Missing -> set 0` |
| Negative `discount` | Invalid → set to `0` for calculation, flagged `Negative -> invalid` |
| Discount above allowed range | Allowed range assumed **0.00–0.80**; values above capped at 0.80 and flagged (none present) |
| Cancelled orders | Excluded from completed-sales summaries |
| Failed payments | Excluded from completed-sales summaries |
| Refunded orders | Summarised separately (see `pivot_summary.xlsx → Refund_Cancel_Failed`) |
| Ship date before order date | Flagged `Ship before order` (invalid shipping record) |

`data_quality_flag` precedence: **Invalid** (ship-before-order, missing date, negative/out-of-range discount, status inconsistency) > **Warning** (calc mismatch, duplicate order_id, imputed field, missing-discount) > **Clean**.

## 4. Assumptions Made

- Slash dates are US `M/D/Y`; dash dates are `D-M-Y` (validated against the data, not assumed blindly).
- Allowed discount range is 0.00–0.80; no business cap was supplied, so a conservative retail cap was chosen.
- For rows with a calculation mismatch, the **recalculated** `calculated_sales` / `calculated_profit` are treated as the corrected figures; original `sales`/`profit` are preserved alongside for audit.
- A "completed sale" means `order_status = Completed` **and** `payment_status ≠ Failed`; the 2 rows with a Completed status but a Failed payment are excluded from completed-sales summaries per the business rules.
- Proper-case is the canonical text form for all standardised fields.

## 5. Records Removed / Flagged

- **Removed:** 20 exact duplicate rows.
- **Flagged (kept):** 144 Warning + 38 Invalid = 182 rows carry a non-Clean `data_quality_flag`; 24 rows flagged as duplicate `order_id` for manual review.

## 6. Limitations

- Conflicting `order_id` duplicates are flagged but not resolved — reconciliation needs the source-system context.
- Date interpretation relies on the slash=US / dash=DMY convention; a genuinely mislabelled source could still slip through.
- Missing discounts set to 0 may understate intended discounts where the value was simply not exported.
- Original `sales`/`profit` mismatches are flagged, not overwritten, so downstream users must choose which figure to trust.
