# Security & Privacy Review

**Scope:** `HR_Analytics_Dashboard.xlsx`, `data/employees_dataset.csv`, `scripts/verify_and_analyze.py`, and repository artifacts.

---

## 1. Findings & Remediation Status

| Severity | Finding | Location | Status | Action Taken |
| :---: | --- | --- | :---: | --- |
| **Medium** | Exposed personal email address in workbook creator metadata | `HR_Analytics_Dashboard.xlsx` -> `docProps/core.xml` | **FIXED** | Sanitized `<dc:creator>` and `<cp:lastModifiedBy>` to `Ahmed Mohamed Refaat`; verified via `test_02_metadata_and_privacy_sanitized` |
| **Medium** | Exposed local Windows username/directory path | `HR_Analytics_Dashboard.xlsx` -> `xl/workbook.xml` (`x15ac:absPath`) | **FIXED** | Removed `<x15ac:absPath>` node completely; verified via automated test |
| **Low** | Local Windows file path inside Power Query `Section1.m` | `HR_Analytics_Dashboard.xlsx` -> `customXml/item25.xml` (binary `DataMashup`) | **DOCUMENTED** | Documented exact self-contained `Excel.CurrentWorkbook()` replacement in `docs/POWER_QUERY_AND_DAX.md` (requires Desktop Excel to re-save signed DataMashup block) |
| **Info** | No VBA macros / ActiveX controls / external web connections | Entire workbook | **PASS** | Confirmed `.xlsx` (macro-free) with zero VBA projects (`vbaProject.bin` absent) and zero external HTTP/API endpoints |
| **Info** | No secrets, API keys, or credentials in repository | All files | **PASS** | Verified zero credentials, tokens, or `.env` files |
| **Info** | Sample employee names in dataset | `Data` sheet & `data/employees_dataset.csv` | **ACCEPTED** | Public sample HR training dataset; no SSNs, emails, phone numbers, addresses, or banking details present |

---

## 2. Security Posture Summary

- **Macro-Free Deliverable:** `.xlsx` format with no executable macros.
- **Zero External Network Dependencies:** Python verification script uses only the Python standard library and reads local files exclusively.
- **Metadata Hygiene:** Automated test (`test_02_metadata_and_privacy_sanitized`) prevents regression of email or `C:\Users` path leaks in workbook XML.
