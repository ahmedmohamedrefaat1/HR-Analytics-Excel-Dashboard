# Data Dictionary — HR Analytics Excel Dashboard

## 1. Source Dataset (`Data` Sheet / `EmpTable` / `data/employees_dataset.csv`)

The source table contains **689 employee records** and **15 columns** with **0 missing values**.

| # | Column Name | Type | Range / Distinct Values | Description |
| --- | --- | --- | --- | --- |
| 1 | `No` | Integer | `1` – `689` (689 unique) | Sequential row identifier (excluded in Power Query `Employees` query) |
| 2 | `First Name` | Text | Non-null text | Employee first name |
| 3 | `Last Name` | Text | Non-null text | Employee last name (note: 13 `(First Name, Last Name)` pairs repeat across distinct employees) |
| 4 | `Gender` | Categorical | `Male` (449), `Female` (240) | Employee gender |
| 5 | `Start Date` | Date | `2016-01-08` – `2020-12-29` | Employee hire date (`M/D/YYYY` in Excel, `YYYY-MM-DD` in CSV) |
| 6 | `Years` | Integer | `5` – `10` | Years of tenure recorded in dataset (`5`: 153, `6`: 247, `7`: 156, `8`: 80, `9`: 52, `10`: 1) |
| 7 | `Department` | Categorical | 20 distinct departments | Functional department (largest: `Manufacturing` = 140) |
| 8 | `Country` | Categorical | 5 countries | Work country (`Egypt`, `UAE`, `Saudi Arabia`, `Syria`, `Lebanon`) |
| 9 | `Center` | Categorical | 5 centers | Regional office/center (`Main`, `North`, `West`, `South`, `East`) |
| 10 | `Monthly Salary` | Integer | `703` – `3,450` (Avg `2,068.20`) | Employee monthly salary (currency unspecified in source data) |
| 11 | `Annual Salary` | Integer | `8,436` – `41,400` | Annual salary (verified `Annual Salary = Monthly Salary * 12` for all 689 rows) |
| 12 | `Job Rate` | Decimal | `{1.0, 2.0, 3.0, 4.5, 5.0}` | Performance appraisal score (Avg `3.59`) |
| 13 | `Sick Leaves` | Integer | `0` – `6` (Avg `1.61`) | Number of sick leave days |
| 14 | `Unpaid Leaves` | Integer | `0` – `6` (Avg `0.76`) | Number of unpaid leave days |
| 15 | `Overtime Hours` | Integer | `0` – `198` (Sum `9,441`, Avg `13.70`) | Logged overtime hours |

---

## 2. Power Pivot Calculated Columns (7 Columns)

Created inside `ThisWorkbookDataModel` (`Employees` table) to enable slicer filtering and categorical segmentation:

| # | Calculated Column | Verified Category Distribution (`n = 689`) | Verified Rule / Notes |
| --- | --- | --- | --- |
| 1 | `Salary Category` | Low / Medium / High tiers | Categorizes `Monthly Salary` into pay bands for alignment modeling |
| 2 | `Experience Level` | `Junior` (153), `Mid-level` (403), `Senior` (133) | Verified: `Years <= 5` -> Junior; `6–7` -> Mid-level; `>= 8` -> Senior |
| 3 | `Overtime Level` | Tiered overtime buckets | Categorizes `Overtime Hours` workload intensity |
| 4 | `Job Performance` | `Excellent` (339), `Good` (208), `Medium` (72), `Poor` (70) | Verified: `>= 4.5` Excellent; `3.0` Good; `2.0` Medium; `1.0` Poor |
| 5 | `Total Leaves` | `0` – `12` | Verified: `Sick Leaves + Unpaid Leaves` |
| 6 | `Commitment Level` | `Excellent` (415), `Good` (147), `Low` (104), `Poor` (23) | Verified on `Total Leaves`: `0–2` Excellent; `3–5` Good; `6–8` Low; `>= 9` Poor *(note: cached model labels for Good/Low/Poor contain a trailing space)* |
| 7 | `Compensation Alignment` | `Aligned` (515), `Underpaid` (122), `Overpaid` (52) | Project-defined matrix comparing `Job Performance` and `Salary Category` (analytical label, not external market pay equity) |

---

## 3. Explicit DAX Measures (7 Measures)

| # | Measure Name | Full-Dataset Value | Format | Dashboard Placement |
| --- | --- | ---: | --- | --- |
| 1 | `Total Employees` | `689` | `#,##0` | KPI Card 1 (`Pivots!A7`) |
| 2 | `Average Monthly Salary` | `2,068.20` | `#,##0` | KPI Card 2 (`Pivots!B7`) |
| 3 | `Average Job Rate` | `3.59` | `0.0` | KPI Card 3 (`Pivots!C7`) |
| 4 | `Total Overtime Hours` | `9,441` | `#,##0` | `Pivots!D7` |
| 5 | `Underpaid Employees` | `122` | `#,##0` | `Pivots!E7` |
| 6 | `Average Overtime per Employee` | `13.70` | `0.0` | KPI Card 5 (`Pivots!F7`) |
| 7 | `High Performer` | `49.20%` | `0.0%` | KPI Card 4 (`Pivots!G7`) |
