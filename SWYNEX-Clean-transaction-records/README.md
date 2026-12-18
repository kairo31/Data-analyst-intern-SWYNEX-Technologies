# Task 01 — Clean Transaction Records

Simulated retail profitability project for the **Data Analyst Internship** at Swynex Technologies (Curriculum V2 / Task 01). All inputs used in this repository are **synthetic practice data**—no real customer records, credentials, or personal information are included.

## Repository Structure
- `Data/retail-sales-raw.csv` — Original raw input dataset (525 rows, 8 columns, unchanged).
- `Data/data-dictionary.xlsx` — Schema and field reference.
- `Data/validation-template.csv` — Validation test template.
- `Data/retail-sales-clean.csv` — Cleaned and validated output dataset (483 rows).
- `Task 1/task01_clean_transactions.ipynb` — Reproducible Google Colab / Python notebook.
- `Task 1/README.md` — Project documentation (this file).

*(Note: Add `quality-log.csv` and `validation-results.csv` to the repo once exported from the notebook.)*

## Tools & Setup
- **Environment:** Google Colab (Python 3)
- **Libraries:** `pandas`

## Workflow (Original-to-Output)
1. **Load & Backup:** Read `Data/retail-sales-raw.csv` into a separate working copy so the raw input remains untouched.
2. **Exact Duplicate Removal:** Identified and separated exact duplicate rows (`keep='first'`), logging **25 duplicates** for the quality log.
3. **Category Standardization:** Trimmed leading/trailing whitespace and applied title case to `category` (`['Office', 'Electronics', 'Home', 'Accessories']`).
4. **Strict Date & Price Validation:** Parsed `date` strictly using ISO format (`YYYY-MM-DD`, `errors='coerce'`) and validated `unit_price` as numeric.
5. **Quarantine:** Isolated **17 rows** with invalid dates and/or missing `unit_price`:
   - `Invalid date`: 9 rows
   - `Missing unit_price`: 7 rows
   - `Invalid date; Missing unit_price`: 1 row (`ORD-0086`)
6. **Revenue Calculation:** Calculated `revenue = quantity * unit_price` for valid non-returned orders (`returned == 0`, 444 rows). Returned orders (`returned == 1`, 39 rows) are assigned `revenue = 0.0`.
7. **Row Reconciliation:**
   - Accepted (Clean): **483**
   - Exact Duplicates: **25**
   - Quarantined: **17**
   - **Total:** `483 + 25 + 17 = 525` (matches raw input)

## Assumptions
- Only exact duplicates across all columns are removed; distinct transactions with matching amounts are preserved.
- Returned transactions (`returned == 1`) remain in `retail-sales-clean.csv` for audit completeness but contribute `0.0` to `revenue`.
- Dates must strictly follow `YYYY-MM-DD` per `data-dictionary.xlsx`.

## Limitations
- Rows with invalid dates or missing `unit_price` are quarantined rather than imputed because no external pricing or calendar reference is provided.
- Synthetic test rows (`SYN-001` to `SYN-003`) are isolated strictly for validation testing and excluded from the final clean dataset.

## Validation Cases
- **T01 (Normal input):** PASS — Valid row accepted, category trimmed to `Office`, `revenue = 200.0`.
- **T02 (Missing or empty input):** PASS — Missing `unit_price` quarantined with reason `Missing unit_price`.
- **T03 (Constraint violation):** PASS — Exact duplicate removed and invalid date quarantined with reason `Invalid date`.

## How to Reproduce
1. Open `Task 1/task01_clean_transactions.ipynb` in Google Colab.
2. Upload `Data/retail-sales-raw.csv` to the Colab session storage.
3. Run all cells sequentially to regenerate `retail-sales-clean.csv`, `quality-log.csv`, and `validation-results.csv`.
