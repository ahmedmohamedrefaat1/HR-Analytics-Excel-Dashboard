# Technical Interview Preparation — HR Analytics Excel Dashboard

Grounded strictly in the actual architecture, data, DAX model, and audit findings of this project.

---

## 1. Architecture & Design Questions

### Q1: Why did you separate the workbook into `Data`, `Pivots`, and `Dashboard` sheets instead of building charts directly on the raw data?
**Model Answer:** Separating storage (`Data` / `EmpTable`), calculation (`Pivots` with 12 OLAP PivotTables + `GETPIVOTDATA` cells `A7:G7`), and presentation (`Dashboard`) follows clean BI layering. It keeps the executive view uncluttered, isolates formula dependencies so layout edits don't break aggregations, and makes troubleshooting straightforward.

### Q2: Why use Power Pivot and DAX instead of standard Excel formulas (`SUMIFS`, `COUNTIFS`, `AVERAGEIFS`)?
**Model Answer:** Power Pivot's VertiPaq engine stores columns in compressed memory and lets me define reusable explicit DAX measures (`Total Employees`, `Average Monthly Salary`, `High Performer`, `Underpaid Employees`, etc.) once in the Data Model. All 12 PivotTables and 3 slicers evaluate those measures dynamically in any filter context without fragile cell-range formulas or recalculation lag as data grows.

### Q3: How are the 5 headline KPI cards on the Dashboard synchronized with the slicers?
**Model Answer:** Each KPI measure is hosted in its own single-cell OLAP PivotTable on `Pivots` (`A5:G6`). All three slicers (`Department`, `Country`, `Experience Level`) are connected to all 12 PivotTables (`slicerCache1..3`). Row 7 (`Pivots!A7:G7`) uses `GETPIVOTDATA` formulas to pull those live values cleanly, and the Dashboard KPI card shapes link to `Pivots!A7`, `B7`, `C7`, `G7`, and `F7`.

---

## 2. Data Quality & Modeling Questions

### Q4: You dropped the `No` column in Power Query. Could that cause any issue when counting employees?
**Model Answer:** Great catch—and we explicitly audited for this! There are **13 duplicate `(First Name, Last Name)` pairs** among the 689 employees (for example, `Muhamad Khayr` appears 3 times as distinct employees in different departments/countries). Because `No` was removed from the modeled table, `Total Employees` MUST use `COUNTROWS(Employees)` rather than `DISTINCTCOUNT` on employee name; otherwise headcount would be undercounted.

### Q5: How did you validate data quality before trusting the dashboard numbers?
**Model Answer:** I verified all 689 rows programmatically:
- 0 missing/null values across all 15 columns
- 0 leading/trailing whitespace issues in source strings
- Sequential `No` from `1` to `689` with 689 unique IDs
- 100% arithmetic consistency (`Annual Salary == Monthly Salary * 12` for all 689 rows)
- Cross-checked all KPIs and distributions independently in Python (`tests/test_workbook_integrity.py`) against the cached Power Pivot results.

### Q6: How are `Experience Level`, `Job Performance`, and `Commitment Level` defined?
**Model Answer:**
- **Experience Level:** `Years <= 5` -> Junior (`153`), `6–7` -> Mid-level (`403`), `>= 8` -> Senior (`133`).
- **Job Performance:** `Job Rate >= 4.5` -> Excellent (`339` / `49.2%`), `3.0` -> Good (`208`), `2.0` -> Medium (`72`), `1.0` -> Poor (`70`).
- **Commitment Level:** Based on `Total Leaves = Sick Leaves + Unpaid Leaves`: `0–2` -> Excellent (`415`), `3–5` -> Good (`147`), `6–8` -> Low (`104`), `>= 9` -> Poor (`23`).

---

## 3. Business & Analytical Interpretation Questions

### Q7: Your dashboard flags 122 employees (17.7%) as "Underpaid." Would you recommend immediately raising their salaries?
**Model Answer:** No—and I explicitly caveat this in the documentation. `Underpaid` and `Overpaid` are **internal analytical flags** derived from comparing job performance ratings against internal salary bands, not external market compensation benchmarks. Before taking pay action, HR would need role/grade leveling, market salary survey data, geographic cost-of-living adjustments (since the dataset spans Egypt, UAE, Saudi Arabia, Syria, and Lebanon), and currency normalization.

### Q8: Human Resources has the highest average monthly salary (2,555.9) while Research Center has the lowest (1,887.0). What caveat should an analyst highlight?
**Model Answer:** Sample size! Human Resources has only `n = 7` employees and Research Center has `n = 5`, compared to Manufacturing (`n = 140`) or Quality Control (`n = 89`). Small department means are heavily influenced by individual outliers, so medians and headcount (`n`) should always be presented alongside department averages.

---

## 4. Technical Challenges, Limitations & Improvements

### Q9: What real defects did your technical audit uncover and how did you address them?
**Model Answer:**
1. **Privacy & Portability:** `docProps/core.xml` exposed a creator email and `xl/workbook.xml` stored a local Windows path (`C:\Users\...`), while Power Query referenced a local `Downloads\Employees.xlsx` file. I sanitized `core.xml` and `workbook.xml` and documented the self-contained `Excel.CurrentWorkbook(){[Name="EmpTable"]}[Content]` M script.
2. **Visual Accessibility:** The Compensation Alignment pie chart originally used three shades of red/pink (with bright red `#FF0000` for "Aligned"). I replaced it with a semantic accessible palette (`#1F9D8B` Aligned, `#F4A261` Overpaid, `#E76F51` Underpaid) and enabled percentage labels.
3. **Layout & Formatting:** Standardized all 5 KPI cards to identical height/alignment, added thousand separators (`2,068`), and unified chart title typography.
4. **Honest Boundaries:** Trailing spaces inside 3 DAX `Commitment Level` labels (`"Good "`, `"Low "`, `"Poor "`) and the binary `DataMashup` permissions require Desktop Microsoft Excel to re-save cleanly; rather than risking corruption of Excel's binary VertiPaq container, I documented the exact Desktop Excel fix.

### Q10: How would you scale this solution for a real enterprise with 50,000+ employees?
**Model Answer:** Move raw HR data from Excel into a governed SQL data warehouse (star schema with `dim_employee`, `dim_department`, `dim_location`, `dim_date`, and `fact_compensation_performance`), ingest via incremental ETL/ELT, and publish the semantic model in Power BI Service with Row-Level Security (RLS) by department/country and automated scheduled refreshes.

---

## 5. Key Facts to Keep Top of Mind Before Presenting
- **Dataset Size:** 689 employees, 15 raw columns (14 modeled), 20 departments, 5 countries, 5 centers.
- **Core KPIs:** Avg Salary `2,068.20` (median `2,077`), Avg Job Rate `3.59`, Total Overtime `9,441` hrs (`13.7` avg), High Performers `49.2%` (`339`), Underpaid `122` (`17.7%`).
- **Model Scale:** 7 DAX calculated columns, 7 DAX measures, 12 OLAP PivotTables, 3 slicers (12/12 connected).
