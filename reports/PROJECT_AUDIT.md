# Project Technical Audit Report

**Project:** HR Analytics — Interactive Excel Dashboard  
**Workbook Audited:** `HR_Analytics_Dashboard.xlsx`  
**Owner:** Ahmed Mohamed Refaat  

---

## 1. Discovered Project Inventory (Initial State)

| File | Type | Initial Findings |
| --- | --- | --- |
| `HR_Analytics_Dashboard.xlsx` | Excel Workbook (601,936 bytes) | 3 sheets (`Data`, `Pivots`, `Dashboard`), Power Pivot Data Model (`xl/model/item.data`), Power Query (`customXml/item25.xml`), 12 OLAP PivotTables, 13 PivotCaches, 3 Slicers, 9 Charts |
| `README.md` | Documentation (106 lines) | Good overview, but referenced a missing `.gitignore`, lacked data dictionary, methodology, verification steps, and contributor attribution |
| `images/dashboard.png` | Screenshot (102,065 bytes) | Authentic Desktop Excel capture revealing visual & UX defects |

---

## 2. Domain-Specific Technical Audit Findings (With Evidence)

### A. Data Quality & Business Logic
- **Row Count & Completeness:** 689 employee records, 15 columns, **0 nulls**, **0 whitespace issues** in source sheet.
- **ID Integrity:** Sequential `No` from `1` to `689` (689 unique values).
- **Arithmetic Consistency:** `Annual Salary = Monthly Salary * 12` holds for **689 / 689 (100%)** rows.
- **Duplicate Names Nuance:** 13 `(First Name, Last Name)` pairs repeat across distinct employees; dropping `No` in Power Query requires row-level counting (`COUNTROWS`) rather than distinct name counts.
- **DAX Trailing Whitespace (Low Severity):** `Pivots!Q17:Q19` shows `"Good "`, `"Low "`, `"Poor "` with trailing spaces originating in the binary Power Pivot model (`xl/model/item.data`).

### B. Business Intelligence & Model Wiring
- **Slicer Connectivity (Pass):** All 3 slicers (`Slicer_Department`, `Slicer_Country`, `Slicer_Experience_Level`) are wired to all **12 OLAP PivotTables** (`PivotTable2..8`, `10`, `12..15`).
- **Orphan PivotCache (Minor):** `xl/pivotCache/pivotCacheDefinition13.xml` is an unused model cache.
- **Power Query Portability (High):** `customXml/item25.xml` (`Formulas/Section1.m`) hardcodes local Windows paths (`C:\Users\...\Downloads\Employees.xlsx` and `Employees (1).xlsx`), breaking `Refresh All` on any other machine.
- **KPI Card `textlink` Behavior (Medium):** Dashboard KPI shapes use `textlink="Pivots!A7"` etc. while displaying multi-line title + value; in Desktop Excel, triggering a slicer refresh can overwrite static shape labels unless title and value are separated or formatted via formula.

### C. Visual & UX Quality
- **Compensation Alignment Pie Chart (`chart8.xml`):** Used three shades of red/pink (`#FF0000` for Aligned, `#FFCCCC` for Overpaid, `#FB5B5B` for Underpaid) with percentages disabled (`showPercent="0"`).
- **KPI Cards (`drawing2.xml`):** Uneven vertical positions (`y` varied 1,067,985–1,086,880 EMU), inconsistent heights (815,643–828,000 EMU), inconsistent label casing (`AVG Monthly salary`, `High performance`), and missing thousand separator on `2068`.
- **Chart Titles (`chart6.xml`):** Italic mixed-case `"AVG monthly salary by department"` clashed with upright titles on the other 3 charts.
- **Slicer Header Contrast:** Dark caption text on dark teal background reduces readability (governed by custom Excel Slicer Style 7).

### D. Security & Metadata Hygiene
- **`docProps/core.xml`:** Exposed a personal email address in `<dc:creator>`.
- **`xl/workbook.xml`:** Exposed a local Windows directory path via `<x15ac:absPath>`.

### E. Repository & Testing Readiness
- Missing `.gitignore` (despite being listed in the original `README.md`).
- No standalone CSV export for non-Excel reviewers.
- No automated validation or regression tests.
