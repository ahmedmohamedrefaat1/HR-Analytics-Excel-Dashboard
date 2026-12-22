# Analytical Methodology — HR Analytics Excel Dashboard

## 1. End-to-End Workflow

1. **Ingestion & Schema Typing (Power Query):**
   - Loads employee records, promotes column headers, enforces explicit data types (`Int64.Type`, `type number`, `type date`, `type text`), and drops the sequential `No` column from the analytical table (`Employees`).
2. **In-Memory Modeling (Power Pivot):**
   - Stores the 14 typed source columns in Excel's VertiPaq engine (`ThisWorkbookDataModel`) and extends the table with 7 DAX calculated columns and 7 explicit DAX measures.
   - Because 13 `(First Name, Last Name)` pairs occur more than once across distinct employees, headcount is calculated at the row grain (`COUNTROWS(Employees)`) rather than distinct-counting employee names.
3. **Aggregation & Cross-Filtering (`Pivots` Sheet):**
   - Twelve OLAP PivotTables query `ThisWorkbookDataModel`: seven single-cell KPI PivotTables (`A5:G6`) and five dimensional breakdown PivotTables (Department Salary, Experience Level, Commitment Level, Compensation Alignment, Job Performance).
   - Three slicers (`Department`, `Country`, `Experience Level`) are wired to **all 12 PivotTables**, ensuring KPI cards and charts stay 100% synchronized under any filter selection.
   - Cells `Pivots!A7:G7` use `GETPIVOTDATA` formulas to expose clean scalar references for the Dashboard KPI cards.
4. **Presentation (`Dashboard` Sheet):**
   - Displays 5 headline KPI cards, 4 interactive PivotCharts, and 3 slicers in a unified dark-teal executive layout.
5. **Independent Verification (Python):**
   - `scripts/verify_and_analyze.py` and `tests/test_workbook_integrity.py` parse the workbook's raw `Data` worksheet directly from OOXML, recompute every verifiable KPI and distribution independently, and assert exact mathematical equality with the cached Power Pivot outputs.

---

## 2. Verified Business Logic & Thresholds

| Derived Attribute | Exact Verified Rule | Verified Counts (`n = 689`) |
| --- | --- | --- |
| **Experience Level** | `Years <= 5` -> `Junior`; `6 <= Years <= 7` -> `Mid-level`; `Years >= 8` -> `Senior` | 153 / 403 / 133 |
| **Job Performance** | `Job Rate >= 4.5` -> `Excellent`; `3.0` -> `Good`; `2.0` -> `Medium`; `1.0` -> `Poor` | 339 / 208 / 72 / 70 |
| **High Performer %** | `COUNT(Job Rate >= 4.5) / Total Employees` = `339 / 689` | `49.20%` |
| **Total Leaves** | `Sick Leaves + Unpaid Leaves` | Min `0`, Max `12`, Mean `2.37` |
| **Commitment Level** | `Total Leaves <= 2` -> `Excellent`; `3–5` -> `Good`; `6–8` -> `Low`; `>= 9` -> `Poor` | 415 / 147 / 104 / 23 |
| **Compensation Alignment** | Model-defined cross-classification of `Job Performance` and `Salary Category` | `Aligned` 515 (74.7%), `Underpaid` 122 (17.7%), `Overpaid` 52 (7.5%) |

---

## 3. Analytical Caveats

- **Descriptive, Not Predictive:** All findings describe historical snapshots of the 689-row sample dataset.
- **No External Pay Benchmarks:** `Underpaid` and `Overpaid` are internal heuristic flags, not legal or market compensation-equity conclusions.
- **Small-Sample Department Variance:** Smaller departments such as `Research Center` (`n=5`), `Manufacturing Admin` (`n=5`), `Research/Development` (`n=5`), and `Human Resources` (`n=7`) exhibit higher sensitivity to individual salaries than `Manufacturing` (`n=140`).
