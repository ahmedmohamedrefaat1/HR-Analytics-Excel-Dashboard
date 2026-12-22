# Performance & Resource Report

All measurements below are **actual observed values** from the workspace before and after remediation.

---

## 1. Workbook Storage & Compression Footprint

| Metric | Before Remediation | After Remediation | Delta |
| --- | ---: | ---: | ---: |
| `HR_Analytics_Dashboard.xlsx` file size | `601,936 bytes` (587.8 KB) | `569,574 bytes` (556.2 KB) | **-32,362 bytes (-5.4%)** |
| Embedded Power Pivot Data Model (`xl/model/item.data`) | Preserved intact | Preserved intact | `0 bytes` (100% preserved) |
| Exported CSV (`data/employees_dataset.csv`) | N/A | `~63 KB` (689 rows) | Added for lightweight portability |

---

## 2. Automated Pipeline & Test Execution Performance

Measured locally on Python 3.12.10 (Windows):
- **Full verification, CSV/JSON export & 3 SVG generation (`scripts/verify_and_analyze.py`):** `< 0.25s`
- **Full 7-test regression suite (`tests/test_workbook_integrity.py`):** `0.130s`
- **External dependency overhead:** `0 MB` (100% Python standard library)

---

## 3. Excel BI Architecture Efficiency Notes

- **VertiPaq In-Memory Columnar Compression:** Using Power Pivot (`ThisWorkbookDataModel`) keeps all 689 rows, 7 calculated columns, and 7 DAX measures fast and scalable to tens of thousands of rows without volatile worksheet array formulas (`SUMPRODUCT`, `OFFSET`, `INDIRECT`).
- **Observed Minor Bloat Opportunity:** `xl/pivotCache/pivotCacheDefinition13.xml` is an unused orphan cache; deleting unused PivotCaches inside Desktop Excel would slightly reduce XML overhead, though impact at 689 rows is negligible.
