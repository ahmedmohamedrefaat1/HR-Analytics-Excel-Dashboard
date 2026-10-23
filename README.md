# HR Analytics | Interactive Excel Dashboard

**Workforce, employee performance, compensation, and overtime analysis using Microsoft Excel, Power Query, Power Pivot, and DAX.**

![HR Analytics Dashboard](images/dashboard.png)

## Project Overview

This project transforms a public employee dataset into an Excel-based HR analytics dashboard. It combines data preparation, data modeling, calculated columns and DAX measures, PivotTables, and interactive filters to help explore employee characteristics, compensation classifications, performance, and workforce patterns.

The analysis contains **689 employee records**, with a focus on making the main HR indicators easy to compare across departments, countries, and experience levels.

## Tools & Techniques

- **Microsoft Excel** — dashboard design and presentation
- **Power Query** — data preparation, column typing, and transformation
- **Power Pivot** — in-workbook Data Model
- **DAX** — 7 calculated columns and 7 measures
- **PivotTables & PivotCharts** — grouped analysis and visual summaries
- **Excel Slicers** — filtering by department, country, and experience level

## Dataset Overview

The original worksheet contains **689 employee records and 15 source columns**, covering:

| Area | Fields |
| --- | --- |
| Employee attributes | First Name, Last Name, Gender, Start Date, Years |
| Organization | Department, Country, Center |
| Compensation | Monthly Salary, Annual Salary |
| Performance | Job Rate |
| Attendance & workload | Sick Leaves, Unpaid Leaves, Overtime Hours |
| Source identifier | No |

In Power Query, the sequential `No` column was excluded from the modeled data, leaving 14 source fields. The Data Model was extended with seven calculated columns to support segmentation and analysis, including **Salary Category, Experience Level, Overtime Level, Job Performance, Total Leaves, Commitment Level,** and **Compensation Alignment**.

> **Data source:** A public HR dataset was used for this project. The original dataset URL has not yet been provided for attribution. Salary currency is not specified in the available workbook.

## Analytical Workflow

1. **Prepare the data in Power Query:** import the employee table, promote headers, assign data types, and exclude the sequential identifier from the analytical query.
2. **Build the Data Model with Power Pivot:** work with the employee dataset and create seven DAX calculated columns for additional HR categories.
3. **Create measures:** define seven DAX measures for employee counts, salary averages, performance, overtime, and compensation classifications.
4. **Analyze with PivotTables and PivotCharts:** summarize department-level salaries, experience distribution, commitment, compensation alignment, and job performance.
5. **Design the dashboard:** combine five headline KPI cards, four main charts, and three interactive slicers in a consistent Excel layout.

### Power Query

![Power Query transformation steps](images/power-query.png)

### Power Pivot

![Power Pivot analytical columns](images/power-pivot.png)

### PivotTable analysis

![PivotTables and visualizations](images/pivot-analysis.png)

## Dashboard KPIs

The full-dataset snapshot shown in the workbook reports:

| KPI | Result |
| --- | ---: |
| Total Employees | **689** |
| Average Monthly Salary | **2,068** |
| Average Job Rate | **3.6** |
| Total Overtime Hours | **9,441** |
| Average Overtime per Employee | **13.7** hours |
| High Performers | **49.2%** |
| Employees Classified as Underpaid | **122** |

The dashboard presents five of these as headline KPI cards, while the PivotTables include the full set of seven measures.

## Dashboard Visualizations

- **Average Monthly Salary by Department:** compare compensation levels among departments.
- **Commitment Level:** show counts across Excellent, Good, Low, and Poor categories.
- **Compensation Alignment:** display employee counts in Aligned, Overpaid, and Underpaid groups.
- **Job Performance:** compare performance groups from Poor through Excellent.

**Slicers:** `Department`, `Country`, and `Experience Level` are used to filter dashboard analyses. In the final updated workbook, they are configured to update both dashboard charts and KPI cards.

## Key Findings

- **339 employees (49.2%)** are classified as Excellent in job performance.
- **403 employees (58.5%)** belong to the Mid-level experience category, the largest group.
- **515 employees (74.7%)** fall into the Aligned compensation category; **122 (17.7%)** are classified as Underpaid and **52 (7.5%)** as Overpaid.
- **415 employees (60.2%)** fall into the Excellent commitment category.
- The dataset records **9,441 total overtime hours**, averaging **13.7 hours per employee**.

These findings describe the classifications used in the workbook. In particular, *Underpaid* and *Overpaid* are project-defined analytical labels, **not verified market-pay or pay-equity assessments**.

## Repository Structure

```text
HR-Analytics-Excel-Dashboard/
├── HR_Analytics_Dashboard.xlsx
├── README.md
├── .gitignore
└── images/
    ├── dashboard.png
    ├── power-query.png
    ├── power-pivot.png
    └── pivot-analysis.png
```

## How to Explore

1. Download `HR_Analytics_Dashboard.xlsx`.
2. Open it in **desktop Microsoft Excel**. A version that supports the Power Pivot Data Model is recommended.
3. Navigate between `Data`, `Pivots`, and `Dashboard`.
4. Use the dashboard slicers to explore the connected visualizations by department, country, or experience level.

**Compatibility note:** GitHub's file preview cannot reproduce the interactive Excel dashboard or its Data Model. The workbook includes saved results; refreshing Power Query connections may require access to the original data source.

## Project Scope

This is a descriptive Excel-based HR analytics portfolio project. It showcases data preparation, DAX-based analytical modeling, dashboard development, and visual exploration rather than predictive modeling or a production HR application.
