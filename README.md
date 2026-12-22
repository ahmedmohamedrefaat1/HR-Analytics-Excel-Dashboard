# HR Analytics — Interactive Excel Dashboard

**End-to-end workforce, compensation, job performance, commitment, and overtime analytics built with Microsoft Excel, Power Query (M), Power Pivot, DAX, and automated Python verification.**

![HR Analytics Excel Dashboard](screenshots/dashboard.png)

---

## Table of Contents

1. [Project Overview](#project-overview)
2. [Problem Statement & Objectives](#problem-statement--objectives)
3. [Key Features](#key-features)
4. [Technology Stack](#technology-stack)
5. [System Architecture](#system-architecture)
6. [Dataset Overview](#dataset-overview)
7. [Analytical Results & Verified KPIs](#analytical-results--verified-kpis)
8. [Visual Analytics](#visual-analytics)
9. [Project Structure](#project-structure)
10. [Setup & Usage](#setup--usage)
11. [Automated Verification & Testing](#automated-verification--testing)
12. [Known Limitations & Future Improvements](#known-limitations--future-improvements)
13. [Documentation Index](#documentation-index)
14. [Author](#author)

---

## Project Overview

This project transforms a **689-employee HR dataset** spanning **20 departments**, **5 countries**, and **5 regional centers** into an interactive, executive-ready Excel Business Intelligence (BI) dashboard.

It demonstrates a complete desktop BI pipeline inside a single workbook (`HR_Analytics_Dashboard.xlsx`):
- **Data ingestion and typing** via Power Query (M)
- **In-memory relational modeling** via the Excel Power Pivot Data Model (VertiPaq)
- **Analytical segmentation & KPI calculation** via 7 DAX calculated columns and 7 explicit DAX measures
- **Interactive cross-filtering** via 12 OLAP PivotTables synchronized to 3 slicers (`Department`, `Country`, and `Experience Level`)
- **Automated quality & regression testing** via a zero-dependency Python verification suite (`scripts/verify_and_analyze.py` and `tests/test_workbook_integrity.py`)

---

## Problem Statement & Objectives

HR leaders and people-analytics teams frequently work with raw employee rosters stored in flat spreadsheets that make it difficult to answer cross-functional questions quickly:
- How does average monthly compensation vary across departments and experience levels?
- What share of the workforce delivers high performance (`Job Rate >= 4.5`), and how many high performers fall into lower salary bands?
- How is overtime distributed across the organization, and how does leave-based commitment vary by segment?

### Objectives
1. Standardize and type raw HR records into an analysis-ready Power Pivot Data Model.
2. Derive interpretable HR classifications (experience tier, performance tier, commitment level, and compensation alignment).
3. Surface executive KPIs and visual distributions in a single-screen interactive Excel dashboard with full slicer synchronization.
4. Ensure reproducibility and auditability through an exported reference CSV, documented M/DAX logic, and automated tests.

---

## Key Features

- **5 Synchronized Headline KPI Cards:** Total Employees (`689`), Avg Monthly Salary (`2,068`), Avg Job Rate (`3.6`), High Performers (`49.2%`), and Avg Overtime (`13.7 hrs`), wired via `GETPIVOTDATA` to the Power Pivot model.
- **4 Core Dashboard Visuals:** Average Monthly Salary by Department, Commitment Level, Compensation Alignment (accessible semantic palette with count + percentage labels), and Job Performance.
- **Full Slicer Cross-Filtering:** All 3 slicers (`Department`, `Country`, `Experience Level`) are verified to control all **12 OLAP PivotTables** (7 KPI tables + 5 analytical tables).
- **Accessible & Consistent Design:** Uniform KPI card alignment, thousand-separator number formatting, upright bold chart titles, and semantic color encoding (`#1F9D8B` Aligned, `#F4A261` Overpaid, `#E76F51` Underpaid).
- **Zero-Dependency Verification Pipeline:** Python standard-library scripts extract the CSV dataset, recompute all KPIs independently, validate OOXML integrity, check metadata hygiene, and run regression tests.

---

## Technology Stack

| Layer | Tools & Standards |
| --- | --- |
| **BI & Visualization** | Microsoft Excel (Desktop), PivotTables, PivotCharts, Slicers, `GETPIVOTDATA` |
| **ETL / Data Prep** | Power Query (M Language) |
| **Data Modeling & Metrics** | Power Pivot (VertiPaq In-Memory Data Model), DAX (7 Calculated Columns, 7 Measures) |
| **Verification & Testing** | Python 3.12 (Standard Library: `zipfile`, `xml.etree.ElementTree`, `csv`, `unittest`) |
| **Visual Documentation** | Scalable Vector Graphics (SVG) generated directly from verified workbook data |

---

## System Architecture

![HR Analytics Architecture](assets/architecture_diagram.svg)

The workbook is organized into three cleanly separated worksheets:
1. **`Data`** — Structured Excel Table (`EmpTable`, `A1:O690`) containing all 689 raw employee records and 15 columns.
2. **`Pivots`** — Analytical layer containing 12 OLAP PivotTables connected to `ThisWorkbookDataModel`, `GETPIVOTDATA` KPI bridge cells (`A7:G7`), and 5 PivotCharts.
3. **`Dashboard`** — Executive presentation layer combining 5 KPI cards, 4 interactive PivotCharts, and 3 cross-filtering slicers.

---

## Dataset Overview

- **Records:** 689 employees (unique sequential `No` from `1` to `689`)
- **Completeness:** 0 missing values, 0 leading/trailing whitespace anomalies, 0 `Annual Salary != Monthly Salary * 12` discrepancies
- **Hire Date Range:** `2016-01-08` to `2020-12-29` (`Years` tenure field ranges from `5` to `10`)
- **Demographics & Footprint:**
  - **Gender:** Male `449` (65.2%), Female `240` (34.8%)
  - **Countries (5):** Egypt (`379`), United Arab Emirates (`156`), Saudi Arabia (`90`), Syria (`53`), Lebanon (`11`)
  - **Centers (5):** Main (`251`), North (`207`), West (`119`), South (`65`), East (`47`)
  - **Departments (20):** Largest is Manufacturing (`140`), followed by Quality Control (`89`) and Account Management (`84`)

A clean UTF-8 export of the dataset is provided at [data/employees_dataset.csv](data/employees_dataset.csv). Full field definitions are documented in [docs/DATA_DICTIONARY.md](docs/DATA_DICTIONARY.md).

> **Attribution & Scope Note:** This project uses a public HR sample dataset. Salary currency is not specified in the source workbook, and `Underpaid` / `Overpaid` represent project-defined analytical classifications rather than verified market-pay or pay-equity audits.

---

## Analytical Results & Verified KPIs

All metrics below are verified independently against both the raw 689-row `Data` sheet and the cached Power Pivot results on the `Pivots` sheet:

| Metric | Verified Value | Scope / Notes |
| --- | ---: | --- |
| **Total Employees** | **689** | 100% complete records across 20 departments |
| **Average Monthly Salary** | **2,068.20** | Displayed as `2,068`; Median `2,077`, Range `703 – 3,450` |
| **Average Job Rate** | **3.59** | Displayed as `3.6` on a `1.0 – 5.0` scale |
| **Total Overtime Hours** | **9,441** | Range `0 – 198` hours per employee |
| **Average Overtime per Employee** | **13.70 hrs** | Displayed as `13.7` |
| **High Performers (`Job Rate >= 4.5`)** | **49.2%** | `339` of `689` employees (`4.5`: 124, `5.0`: 215) |
| **Underpaid Employees (Model Label)** | **122** | `17.7%` of workforce (`Aligned`: 515 / `74.7%`, `Overpaid`: 52 / `7.5%`) |

### Key Workforce Findings
- **Strong Performance Core:** Nearly half the workforce (**339 employees, 49.2%**) holds an `Excellent` job rating (`4.5` or `5.0`), while **70 employees (10.2%)** fall in the `Poor` (`1.0`) tier.
- **Mid-Level Concentration:** **403 employees (58.5%)** are Mid-level (`6–7` years), compared to **153 Junior (22.2%)** and **133 Senior (19.3%)**.
- **High Attendance Commitment:** **415 employees (60.2%)** have `0–2` total leaves (`Excellent` commitment), whereas **23 employees (3.3%)** have `9+` total leaves (`Poor`).
- **Department Pay Spread:** Average monthly salary spans from **2,555.9** in **Human Resources** (`n=7`) and **2,508.2** in **Environmental Compliance** (`n=13`) down to **1,887.0** in **Research Center** (`n=5`) and **1,921.0** in **Manufacturing Admin** (`n=5`).

---

## Visual Analytics

### Sorted Average Monthly Salary Across All 20 Departments
![Average Monthly Salary by Department](assets/department_salary_chart.svg)

### Workforce Segmentation (Compensation Alignment, Job Performance, Commitment)
![Workforce Distributions](assets/workforce_distributions.svg)

---

## Project Structure

```text
HR-Analytics-Excel-Dashboard/
├── HR_Analytics_Dashboard.xlsx          # Interactive Excel workbook (Data, Pivots, Dashboard + Power Pivot)
├── README.md                            # Main project documentation
├── .gitignore                           # Git ignore rules (Excel locks, Python cache, OS files)
├── data/
│   └── employees_dataset.csv            # Clean UTF-8 CSV export of the 689 employee records
├── scripts/
│   └── verify_and_analyze.py            # Zero-dependency verification, analytics & SVG generator
├── tests/
│   └── test_workbook_integrity.py       # Automated unittest suite (7 test groups)
├── screenshots/
│   └── dashboard.png                    # Desktop Microsoft Excel dashboard screenshot
├── assets/
│   ├── architecture_diagram.svg         # End-to-end BI architecture diagram
│   ├── department_salary_chart.svg      # Sorted 20-department salary comparison chart
│   └── workforce_distributions.svg      # 3-panel workforce segmentation visual
├── docs/
│   ├── DATA_DICTIONARY.md               # Source fields & DAX derived columns/measures reference
│   ├── METHODOLOGY.md                   # Analytical rules, thresholds & validation methodology
│   ├── POWER_QUERY_AND_DAX.md           # Documented Power Query M script & portable refresh guide
│   ├── GITHUB_PUBLICATION.md            # Repository metadata, topics & release checklist
│   ├── LINKEDIN_PACKAGE.md              # Ready-to-publish LinkedIn project entry & announcement
│   └── INTERVIEW_PREP.md                # Technical interview Q&A grounded in this implementation
└── reports/
    ├── analytics_summary.json           # Machine-readable verified KPI & breakdown export
    ├── PROJECT_AUDIT.md                 # Comprehensive technical audit report
    ├── IMPLEMENTATION_REPORT.md         # Record of all applied fixes and improvements
    ├── TESTING_REPORT.md                # Automated & visual verification test results
    ├── SECURITY_REVIEW.md               # Privacy, metadata & external-path security audit
    ├── PERFORMANCE_REPORT.md            # Workbook footprint, memory & runtime measurements
    └── FINAL_DELIVERY_REPORT.md         # Final quality gates evaluation & handoff summary
```

---

## Setup & Usage

### Option 1: Explore the Interactive Dashboard in Microsoft Excel
1. Clone or download this repository.
2. Open [HR_Analytics_Dashboard.xlsx](HR_Analytics_Dashboard.xlsx) in **Desktop Microsoft Excel** (Windows Excel with Power Pivot support recommended for full interactive filtering).
3. Start on the **`Dashboard`** tab and click any combination of the **`Department`**, **`Country`**, and **`Experience Level`** slicers to cross-filter all KPIs and charts.
4. Inspect the **`Pivots`** tab for full underlying tables and **`Data`** tab for the 689-row source table (`EmpTable`).

> **Note on Power Query Refresh:** The workbook ships with cached data and a complete embedded Power Pivot Data Model. Its original Power Query M definition references a local source file; if you want to refresh the query from the embedded `Data` sheet table (`EmpTable`) instead of an external file, paste the self-contained M script provided in [docs/POWER_QUERY_AND_DAX.md](docs/POWER_QUERY_AND_DAX.md) into Excel's Power Query Advanced Editor.

### Option 2: Run the Automated Python Verification & Analytics Pipeline
Requires **Python 3.8+** (no third-party packages required):

```bash
# 1. Re-verify workbook data, export CSV/JSON, and regenerate SVG charts
python scripts/verify_and_analyze.py

# 2. Run the full automated test suite
python -m unittest discover -s tests -v
```

---

## Automated Verification & Testing

The repository includes an automated `unittest` suite ([tests/test_workbook_integrity.py](tests/test_workbook_integrity.py)) verifying:
- OOXML ZIP CRC integrity and XML well-formedness across workbook parts
- Metadata and privacy sanitization (`docProps/core.xml` and `xl/workbook.xml`)
- 100% data completeness, sequential ID uniqueness, and `Annual Salary = Monthly Salary * 12` arithmetic
- Exact mathematical agreement between raw `Data` rows and cached `Pivots` KPIs
- Slicer wiring (all 3 slicers connected to all 12 OLAP PivotTables)
- Applied visual fixes (semantic pie chart colors, percentage labels, uniform KPI card alignment)
- Parity between `HR_Analytics_Dashboard.xlsx` and `data/employees_dataset.csv`

See [reports/TESTING_REPORT.md](reports/TESTING_REPORT.md) for full execution logs.

---

## Known Limitations & Future Improvements

### Current Limitations
- **Desktop Excel Requirement for Live Slicers:** GitHub previews and non-Excel spreadsheet viewers (e.g., LibreOffice) cannot execute Excel's OLAP/Power Pivot slicers or suppress PivotChart Grand Total rows automatically.
- **Binary Power Pivot Model Constraints:** Two items embedded inside Excel's binary VertiPaq/DataMashup containers—trailing spaces in three DAX `Commitment Level` labels (`"Good "`, `"Low "`, `"Poor "`) and the legacy local file path inside Power Query's `DataMashup`—require Desktop Microsoft Excel to re-save cleanly. Both are explicitly documented with copy-paste fixes in [docs/POWER_QUERY_AND_DAX.md](docs/POWER_QUERY_AND_DAX.md).
- **Currency & Market Benchmarks:** Source data does not specify salary currency or external market salary bands.

### Future Improvements
- Apply the self-contained `Excel.CurrentWorkbook()` Power Query script inside Desktop Excel and trim trailing whitespace in the `Commitment Level` DAX column.
- Add a secondary Executive Insights page covering Country/Center comparisons, Gender pay distribution, and Overtime risk concentration.
- Migrate the Power Pivot Data Model directly into **Power BI Desktop** for web-published interactive sharing.

---

## Documentation Index

- **Data Dictionary:** [docs/DATA_DICTIONARY.md](docs/DATA_DICTIONARY.md)
- **Methodology & Segmentation Rules:** [docs/METHODOLOGY.md](docs/METHODOLOGY.md)
- **Power Query M & DAX Guide:** [docs/POWER_QUERY_AND_DAX.md](docs/POWER_QUERY_AND_DAX.md)
- **Technical Audit:** [reports/PROJECT_AUDIT.md](reports/PROJECT_AUDIT.md)
- **Implementation Record:** [reports/IMPLEMENTATION_REPORT.md](reports/IMPLEMENTATION_REPORT.md)
- **Testing Report:** [reports/TESTING_REPORT.md](reports/TESTING_REPORT.md)
- **Security Review:** [reports/SECURITY_REVIEW.md](reports/SECURITY_REVIEW.md)
- **Performance Report:** [reports/PERFORMANCE_REPORT.md](reports/PERFORMANCE_REPORT.md)
- **Final Delivery Report:** [reports/FINAL_DELIVERY_REPORT.md](reports/FINAL_DELIVERY_REPORT.md)

---

## Author

**Ahmed Mohamed Refaat**
- GitHub: [https://github.com/ahmedmohamedrefaat1](https://github.com/ahmedmohamedrefaat1)
- LinkedIn: [https://www.linkedin.com/in/ahmedmohamedrefaat1/](https://www.linkedin.com/in/ahmedmohamedrefaat1/)
