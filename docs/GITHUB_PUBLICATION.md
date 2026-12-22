# GitHub Publication Package

**Target Account:** [https://github.com/ahmedmohamedrefaat1](https://github.com/ahmedmohamedrefaat1)

---

## 1. Repository Metadata

- **Recommended Repository Name:** `HR-Analytics-Excel-Dashboard`
- **Target URL:** `https://github.com/ahmedmohamedrefaat1/HR-Analytics-Excel-Dashboard`
- **Short Description (<= 160 chars):**
  `Interactive HR Analytics Dashboard in Excel using Power Query, Power Pivot, DAX (7 columns, 7 measures), 12 PivotTables, and automated Python QA verification.`
- **Recommended Topics (Tags):**
  `excel`, `hr-analytics`, `data-analytics`, `business-intelligence`, `power-query`, `power-pivot`, `dax`, `dashboard`, `pivot-tables`, `people-analytics`, `data-visualization`, `portfolio-project`
- **Recommended License:** `MIT License` (permissive, portfolio-friendly; note that the sample HR dataset is a public dataset with unverified upstream license, so add a note in `LICENSE` / `README.md` scoping MIT to code, documentation, and dashboard structure).

---

## 2. Recommended Clean Commit Plan

If publishing to a fresh or existing repository, structure commits cleanly:

```bash
git status
git add .gitignore HR_Analytics_Dashboard.xlsx data/ scripts/ tests/
git commit -m "fix(workbook): sanitize metadata, align KPI cards, and add accessible chart palette"

git add assets/ screenshots/
git commit -m "docs(visuals): add architecture diagram and verified SVG analytical charts"

git add README.md docs/ reports/
git commit -m "docs: add complete documentation, technical reports, and publication packages"
```

---

## 3. Pre-Publication Checklist

- [x] `README.md` verified with working relative links and embedded visuals (`screenshots/dashboard.png`, `assets/*.svg`)
- [x] `.gitignore` present and excludes Excel lock files (`~$*.xlsx`) and Python cache files
- [x] Metadata PII sanitized (`docProps/core.xml` email removed; `xl/workbook.xml` local path removed)
- [x] Reference dataset exported to `data/employees_dataset.csv`
- [x] Automated verification & unit tests pass (`python -m unittest discover -s tests -v` -> 7/7 OK)
- [x] No remote push executed without explicit owner authorization
- [ ] *(Optional — Desktop Excel)* Paste the self-contained Power Query M script from `docs/POWER_QUERY_AND_DAX.md` and trim trailing spaces in `Commitment Level` inside Desktop Excel, then re-save and capture a refreshed screenshot of `Dashboard`.
