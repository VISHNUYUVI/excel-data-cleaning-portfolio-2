# E-Commerce Sales Data Cleaning & Audit Portfolio (100% Excel)

A client-ready **100% Pure Excel Data Cleaning & Quality Audit** portfolio project demonstrating how raw, messy CRM/ERP order exports are transformed into clean, standardized, analysis-ready Excel workbooks using **live Excel formulas, lookup tables, conditional formatting, and charts** — with zero external scripts.

![Executive Dashboard Preview](images/dashboard_preview.png)

---

## Business Problem

Businesses frequently export order and customer records from ERP, POS, or e-commerce systems that contain duplicate transactions, mixed date formats, text-formatted currency values, inconsistent region/status labels, stray subtotal rows, and invalid contact details. Before management can trust revenue reports or run email/CRM campaigns, the dataset must be cleaned and audited without losing track of what was changed or removed.

---

## Project Files

| File | Description |
| :--- | :--- |
| [`data/raw_sales_orders_messy.xlsx`](data/raw_sales_orders_messy.xlsx) | Raw messy export (`164` rows) containing 10 common real-world data quality issues |
| [`output/sales_orders_cleaned_portfolio.xlsx`](output/sales_orders_cleaned_portfolio.xlsx) | Final 7-tab Pure Excel client deliverable powered entirely by dynamic Excel formulas |

---

## Inside the Deliverable Workbook (`sales_orders_cleaned_portfolio.xlsx`)

1. **`Executive_Summary`** — KPI scorecard and Data Quality Audit powered by live Excel formulas (`ROWS`, `COUNTA`, `COUNTIF`, `SUM`, `SUMIF`, `AVERAGE`), plus **Revenue by Region** and **Orders by Status** charts.
2. **`Cleaned_Data`** — `148` verified unique order records where **every column is dynamically cleaned using live Excel formulas** (`TRIM`, `PROPER`, `LOWER`, `UPPER`, `SUBSTITUTE`, `FIND`, `LEFT`/`MID`/`RIGHT`, `DATE`, `DATEVALUE`, `VLOOKUP`, `ABS`, `IFERROR`, `IF`) linked to `Working_Raw_Unique` and `Lookup_Tables`. Includes formatted `yyyy-mm-dd` dates, `(XXX) XXX-XXXX` phone numbers, `$#,##0.00` currency formatting, conditional formatting, auto-filters, and a live `Data_Quality_Note` audit column.
3. **`Working_Raw_Unique`** — The `148` unique raw transactions remaining after removing blank spacer rows (`Go To Special > Blanks`), export artifacts, and duplicate `Order_ID`s (`Data > Remove Duplicates`).
4. **`Raw_Data`** — Untouched copy of all `164` raw rows preserved as an audit trail.
5. **`Quarantined_Rows`** — Every removed row (`16` rows total: `10` duplicate Order IDs, `4` blank spacer rows, `2` non-order export artifacts) logged with its original row number and removal reason.
6. **`Lookup_Tables`** — Dedicated mapping tables for Regions, Categories, Order Statuses, SKU Catalog prices, and Text-to-Number quantities used by `VLOOKUP` formulas in `Cleaned_Data`.
7. **`Cleaning_Steps_Log`** — Step-by-step documentation of every issue found, the exact Excel formula/method used, and the business impact.

---

## Before vs. After Audit Summary

| Metric | Raw Export | Cleaned Deliverable |
| :--- | :---: | :---: |
| Total Rows (excl. header) | 164 | 148 unique orders |
| Blank Spacer Rows | 4 | 0 (quarantined) |
| Export Artifact Rows (`SUBTOTAL`, page breaks) | 2 | 0 (quarantined) |
| Duplicate `Order_ID` Rows | 10 | 0 (quarantined) |
| Standardized Dates (`YYYY-MM-DD`) | Mixed (5 formats + `"TBD"`) | 146 valid dates (2 flagged) |
| Valid Customer Emails | Mixed case, `@@`, missing TLD | 108 valid (`73.0%`), 40 flagged |
| Standardized US Phone Numbers | 6+ formats + `"000-000-0000"` | 129 valid `(XXX) XXX-XXXX`, 19 flagged |
| 100% Clean Verified Rows (Zero Flags) | — | 71 rows |
| Rows Flagged for Client Follow-Up | — | 77 rows |
| Gross Clean Revenue | Unsummable (text/negatives) | **\$36,650.50** (346 units) |
| Net Completed Revenue | — | **\$23,470.61** (98 completed orders) |

---

## 10 Excel Data Cleaning Techniques Used

1. **Blank & Junk Row Removal** — Used `Go To Special > Blanks` and filtering on `Order_ID` (`ORD-*`) to remove blank spacer rows, `"SUBTOTAL"`, and `"--- PAGE BREAK ---"` artifacts while logging them in `Quarantined_Rows`.
2. **Case-Insensitive Deduplication** — Normalized `Order_ID` with `=TRIM(UPPER(...))` and removed `10` duplicate transactions using `Data > Remove Duplicates`.
3. **Name Normalization & Splitting** — Handled extra spaces, mixed casing, and `"Last, First"` records dynamically using `TRIM`, `PROPER`, `FIND`, `LEFT`, and `MID` to produce `First_Name`, `Last_Name`, and `Full_Name`.
4. **Locale-Safe Date Standardization** — Parsed 5 different date formats (`YYYY-MM-DD`, `MM/DD/YYYY`, `DD-Mon-YYYY`, `YYYY.MM.DD`, `Mon DD, YYYY`) using `DATE`, `DATEVALUE`, `LEFT`/`MID`/`RIGHT`, and `IFERROR` into true Excel dates (`YYYY-MM-DD`), flagging `"TBD"` and blank dates.
5. **Email Cleanup & Validation** — Lowercased and trimmed emails, repaired double-`@` typos with `SUBSTITUTE(..., "@@", "@")`, and validated `@` + domain structure with `FIND`.
6. **Phone Number Formatting** — Stripped punctuation and `+1` prefixes via nested `SUBSTITUTE`, validated 10-digit numeric length, rejected dummy `000-000-0000`, and formatted to `(XXX) XXX-XXXX`.
7. **Lookup-Based Label Standardization** — Built a dedicated `Lookup_Tables` sheet and used `VLOOKUP` to consolidate `Region`, `Category`, and `Order_Status` aliases cleanly.
8. **Currency & Negative Price Repair** — Stripped `$`, `USD`, and commas using `SUBSTITUTE` + `VALUE`, converted negative typos with `ABS`, and imputed `"TBD"` prices via `VLOOKUP` against the SKU catalog.
9. **Quantity Repair & Dynamic Totals** — Converted text quantities (`"two"` → `2`) via `VLOOKUP`, fixed negative quantities with `ABS`, and computed `Total_Revenue` dynamically (`=K2*L2`).
10. **Automated Quality Flagging** — Used a live `Data_Quality_Note` formula and Conditional Formatting so clients immediately see which rows are ready (`Clean - Verified`) and which contacts need follow-up.

---

## Services Highlighted in This Project

- Excel Data Cleaning, Deduplication & Formatting
- Messy CSV / ERP / CRM Export Cleanup
- Formula-Driven Excel Workbooks & Lookup Architecture
- Executive Excel Dashboards with Dynamic KPIs & Charts
