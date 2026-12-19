# SWYNEX Technologies — Task 02: Retail Profitability Analysis

Profitability analysis workbook built on cleaned retail transaction data from Task 01 (483 orders, Jan 1 – May 30, 2026). All KPIs, summaries, return reconciliations, and validation checks are calculated using live Excel formulas.

## Workbook Structure (`Task02_Clean_Data.xlsx`)

| Sheet | Purpose |
| :--- | :--- |
| `Clean_Data` | 483 cleaned transaction records (`444` valid, `39` returned) with helper columns for `month`, `line_total` (net sales), `cost`, and `gross_profit`. |
| `Template` | Granular breakdown across 79 active `month × region × category` combinations (`2026-05 \| West \| Office` has no orders). |
| `Summary` | Aggregated tables by month, category, and region, plus a full Return Reconciliation and cross-sheet variance check against `Template` (`0.00` diff). |
| `Analyst` | Executive KPI summary, valid-order descriptive statistics, key numerical findings, actionable recommendations, and `T01–T03` validation tests. |

## Methodology & Workflow

1. **Data Standardization (`Clean_Data`):**
   - Verified zero duplicates on `order_id`, zero missing values across core columns (`A:L`), zero negative quantities/prices/costs, and zero cases where `unit_cost > unit_price`.
   - Converted text-formatted `unit_price` entries into true numeric values and removed the empty leftover column (`mirgin_pct`).
   - Added month extraction via `=TEXT(B2, "yyyy-mm")` stored as text to ensure reliable `SUMIFS`/`COUNTIFS` matching.
2. **Metric Calculations (Dynamic Formulas):**
   - **Net Sales (`line_total`):** `quantity × unit_price` when `returned = 0`, else `0`.
   - **Cost:** `quantity × unit_cost` when `returned = 0`, else `0`.
   - **Gross Profit:** `net_sales − cost`.
   - **Margin %:** `=IF(net_sales=0, "N/A", gross_profit/net_sales)` (weighted total ratio on `Total` rows, not simple `AVERAGE`).
   - **Return Rate:** `COUNTIFS(..., returned=1) / COUNTIFS(...)` (weighted total ratio on `Total` rows).
3. **Automation:** Summary tables and data type cleanup were built programmatically using a VBA helper script (`.xlsm` backup retained locally) before exporting the submission workbook as `.xlsx` with live formulas intact.

## Key Results (Overall Totals)

- **Gross Orders (all 483):** Revenue `$754,970.00` | Cost `$489,739.93` | Gross Profit `$265,230.07`
- **Returned Orders (39):** Revenue `-$55,790.00` (`7.39%` of gross) | Cost `-$35,222.81` | Lost GP `-$20,567.19` (`7.75%` of gross GP)
- **Net Valid Orders (444):** Net Sales **`$699,180.00`** | Cost **`$454,517.12`** | Gross Profit **`$244,662.88`** | Margin **`34.99%`** | Return Rate **`8.07%`**
- **Reconciliation vs. `Template`:** `$0.00` variance on both revenue and gross profit.

## Key Findings

1. **Margin Compression in March:** Net sales peaked in March (`$150,400.00`, `+8.52%` MoM), but cost jumped `+15.42%` (`$87,132.75` → `$100,568.79`), pulling gross profit down `-3.16%` and margin down `-4.00 pp` (from `37.13%` in Feb to `33.13%` in Mar).
2. **Return Concentration:** Feb (`11.70%`) and Apr (`10.00%`) accounted for `21/39` returns (`71.59%` of return value), before dropping sharply to `3.96%` in May. By category, `Electronics` (`10.08%`) and `Accessories` (`9.73%`) drove `61.54%` of return counts and `72.88%` of lost gross profit (`$14,989.12`).
3. **Top vs. Lagging Segments:** `Home` led category profitability (`$190,450.00` net sales, `$68,606.18` GP, `36.02%` margin). Regionally, `West` led net sales (`$195,320.00`) and `North` led margin (`36.17%`), while `South` trailed across every metric (`$142,400.00` net sales, `33.57%` margin, `9.73%` return rate — `39.11%` of total returned revenue).
4. **High-Value Order Skew:** Valid order `net_sales` has a mean of `$1,574.73` vs. median `$960.00` (std `$1,671.55`, range `$80.00–$7,200.00`). All 37 orders above the IQR upper fence (`$4,325.00`) are legitimate bulk purchases at the `$900.00` price tier (`qty 5–8`).

## Validation Summary (`T01–T03`)

- **T01 (Normal input):** `ORD-0015` (`East`, `Office`, `qty=6`, `unit_price=80.00`, `unit_cost=55.84`, `returned=0`) → Net Sales `$480.00`, Cost `$335.04`, GP `$144.96`, Margin `30.20%`. Max diff across all 444 valid rows vs. `qty × unit_price` = `$0.00`. (**PASS**)
- **T02 (Missing/empty input):** `0` nulls in `A2:L484`, `0` duplicate `order_id`s, leftover empty column `mirgin_pct` removed. Missing combination `2026-05 | West | Office` (0 orders) causes no formula errors in `Template`. (**PASS**)
- **T03 (Constraint violation / edge case):** All 39 returned rows output `0.00` across net sales, cost, and GP. Zero-denominator case `2026-02 | East | Accessories` (`ORD-0029`, `ORD-0232`; both returned) returns `"N/A"` instead of `#DIV/0!` and `100.00%` return rate. Cross-sheet reconciliation difference = `$0.00`. (**PASS**)

## Assumptions & Limitations

- **Return Policy:** Returned orders are excluded completely from `net_sales`, `cost`, and `gross_profit` (no partial returns or restocking fees are modeled).
- **Period Coverage:** Transactions span `2026-01-01` through `2026-05-30` (5 months); seasonality and year-over-year comparisons cannot be assessed.
- **Data Granularity:** No SKU/product names, customer IDs, shipping/discount columns, or return-reason codes are included, limiting root-cause attribution for high returns in `Electronics`, `Accessories`, and `South`.
