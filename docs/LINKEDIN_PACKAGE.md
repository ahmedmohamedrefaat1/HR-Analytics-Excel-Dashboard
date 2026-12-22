# LinkedIn Publication Package

**Target Profile:** [https://www.linkedin.com/in/ahmedmohamedrefaat1/](https://www.linkedin.com/in/ahmedmohamedrefaat1/)

---

## 1. LinkedIn Featured / Projects Section Entry

### Project Title
**HR Analytics — Interactive Excel Dashboard (Power Query, Power Pivot & DAX)**

### Project Description (Copy-Ready)
Built an end-to-end interactive HR Analytics Dashboard in Microsoft Excel analyzing 689 employee records across 20 departments, 5 countries, and 5 regional centers.

Key implementation highlights:
• Engineered a structured data workflow using Power Query (M) for schema typing and Power Pivot (VertiPaq Data Model) with 7 DAX calculated columns and 7 explicit DAX measures.
• Connected 12 OLAP PivotTables and 5 GETPIVOTDATA-driven KPI cards to 3 interactive slicers (Department, Country, Experience Level) for synchronized cross-filtering.
• Analyzed compensation distribution (Avg Monthly Salary: 2,068), performance tiers (49.2% High Performers), attendance commitment (60.2% Excellent), overtime workload (9,441 total hours; 13.7 avg/employee), and internal compensation alignment (74.7% Aligned, 17.7% Underpaid, 7.5% Overpaid).
• Added a zero-dependency Python verification and unittest suite to validate OOXML integrity, data quality (0 nulls, 100% salary arithmetic consistency), slicer wiring, and KPI accuracy.

### Skills to Tag
`Microsoft Excel` • `Power Query` • `Power Pivot` • `DAX` • `HR Analytics` • `Business Intelligence (BI)` • `Data Modeling` • `Data Visualization` • `Pivot Tables` • `Python`

### Project Link
`https://github.com/ahmedmohamedrefaat1/HR-Analytics-Excel-Dashboard`

### Recommended Media Attachments (in order)
1. `screenshots/dashboard.png` — Main interactive Excel dashboard view
2. `assets/architecture_diagram.svg` — End-to-end BI architecture diagram
3. `assets/department_salary_chart.svg` — Sorted 20-department salary comparison
4. `assets/workforce_distributions.svg` — Workforce segmentation overview

---

## 2. LinkedIn Announcement Post (Copy-Ready)

I just published my **HR Analytics Interactive Excel Dashboard** project on GitHub—turning a raw 689-employee HR dataset into a structured, slicer-driven Business Intelligence workbook backed by Power Query, Power Pivot, and DAX.

**The Problem**
Flat HR spreadsheets make it hard for managers and people-analytics teams to compare compensation across departments, spot performance-vs-pay gaps, or track overtime and leave patterns across regions simultaneously.

**What I Built**
• **Data Preparation (Power Query):** Typed all 15 source fields, standardized dates, and structured the analytical table across 20 departments, 5 countries, and 5 centers.
• **Data Modeling (Power Pivot & DAX):** Built an in-workbook Data Model with 7 calculated columns (Experience Level, Job Performance, Total Leaves, Commitment Level, Salary Category, Overtime Level, Compensation Alignment) and 7 explicit DAX measures.
• **Interactive Dashboard:** Connected 12 OLAP PivotTables and 5 GETPIVOTDATA-linked KPI cards to 3 cross-filtering slicers (Department, Country, Experience Level).
• **Automated QA & Verification:** Added a Python verification script and automated `unittest` suite that independently validates data quality, KPI math, slicer wiring, and workbook metadata hygiene.

**Verified Snapshot Insights (n = 689)**
• **49.2% (339 employees)** are rated Excellent in job performance (`Job Rate >= 4.5`)
• **58.5% (403 employees)** sit in the Mid-level experience band (`6–7` years)
• **60.2% (415 employees)** fall into the Excellent attendance commitment tier (`0–2` total leaves)
• **9,441 total overtime hours** logged across the workforce (**13.7 hours/employee** average)
• **74.7% (515)** are classified as Compensation-Aligned, **17.7% (122)** as Underpaid, and **7.5% (52)** as Overpaid under the workbook's analytical rules

**Key Takeaway**
Treating an Excel dashboard like a software deliverable—separating Data, Analytical Pivots, and Presentation layers, enforcing accessible color encoding, sanitizing workbook metadata, and writing automated data-validation tests—makes BI work far more reliable and reviewable.

Explore the workbook, exported CSV dataset, documentation, and verification suite here:
https://github.com/ahmedmohamedrefaat1/HR-Analytics-Excel-Dashboard

#DataAnalytics #HRAnalytics #MicrosoftExcel #PowerQuery #PowerPivot #DAX #BusinessIntelligence #DataVisualization #PeopleAnalytics
