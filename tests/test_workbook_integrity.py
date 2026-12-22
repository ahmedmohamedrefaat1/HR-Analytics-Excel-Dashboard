"""Automated verification & regression test suite for HR_Analytics_Dashboard.xlsx."""

import csv
import re
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
WORKBOOK_PATH = ROOT_DIR / "HR_Analytics_Dashboard.xlsx"
DATA_CSV_PATH = ROOT_DIR / "data" / "employees_dataset.csv"
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS = {"m": NS_MAIN}


class TestHRAnalyticsWorkbook(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.zf = zipfile.ZipFile(WORKBOOK_PATH, "r")
        ss_root = ET.fromstring(cls.zf.read("xl/sharedStrings.xml"))
        cls.shared_strings = [
            "".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t"))
            for si in ss_root.findall("m:si", NS)
        ]
        s1 = ET.fromstring(cls.zf.read("xl/worksheets/sheet1.xml"))
        raw_rows = []
        for row_el in s1.findall(".//m:sheetData/m:row", NS):
            row_map = {}
            for cell in row_el.findall("m:c", NS):
                col = "".join(ch for ch in cell.attrib["r"] if ch.isalpha())
                v_el = cell.find("m:v", NS)
                val = v_el.text if v_el is not None else None
                if cell.attrib.get("t") == "s" and val is not None:
                    val = cls.shared_strings[int(val)]
                row_map[col] = val
            raw_rows.append(row_map)
        cls.headers = raw_rows[0]
        cls.rows = raw_rows[1:]

    @classmethod
    def tearDownClass(cls) -> None:
        cls.zf.close()

    def test_01_ooxml_archive_and_xml_well_formed(self):
        self.assertIsNone(self.zf.testzip(), "Workbook ZIP archive failed CRC integrity check")
        names = set(self.zf.namelist())
        for required in [
            "xl/workbook.xml",
            "xl/model/item.data",
            "xl/worksheets/sheet1.xml",
            "xl/worksheets/sheet2.xml",
            "xl/worksheets/sheet3.xml",
            "xl/slicers/slicer1.xml",
        ]:
            self.assertIn(required, names, f"Missing required workbook part: {required}")
        for name in names:
            if name.endswith(".xml") and not name.startswith("customXml/"):
                ET.fromstring(self.zf.read(name))

    def test_02_metadata_and_privacy_sanitized(self):
        core_xml = self.zf.read("docProps/core.xml").decode("utf-8")
        self.assertNotIn("gmail.com", core_xml.lower())
        self.assertIn("Ahmed Mohamed Refaat", core_xml)

        wb_xml = self.zf.read("xl/workbook.xml").decode("utf-8")
        self.assertNotIn("C:\\Users", wb_xml)
        self.assertNotIn("NOUR SOFT", wb_xml)

    def test_03_data_quality_completeness_and_integrity(self):
        self.assertEqual(len(self.rows), 689)
        cols = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O"]
        nos = set()
        for idx, r in enumerate(self.rows, start=2):
            for c in cols:
                val = r.get(c)
                self.assertIsNotNone(val, f"Null value at row {idx} col {c}")
                self.assertNotEqual(str(val).strip(), "", f"Blank value at row {idx} col {c}")
            nos.add(int(float(r["A"])))
            monthly = float(r["J"])
            annual = float(r["K"])
            self.assertAlmostEqual(monthly * 12, annual, places=2, msg=f"Salary mismatch at row {idx}")
            self.assertIn(r["D"], {"Male", "Female"})
            self.assertGreater(monthly, 0)
            self.assertGreaterEqual(float(r["O"]), 0)
        self.assertEqual(len(nos), 689)
        self.assertEqual(min(nos), 1)
        self.assertEqual(max(nos), 689)

    def test_04_kpis_match_pivots_sheet(self):
        s2 = ET.fromstring(self.zf.read("xl/worksheets/sheet2.xml"))
        cells = {
            c.attrib["r"]: float(c.find("m:v", NS).text)
            for c in s2.findall(".//m:sheetData/m:row/m:c", NS)
            if c.find("m:v", NS) is not None and c.attrib.get("t") != "s"
        }
        avg_sal = sum(float(r["J"]) for r in self.rows) / len(self.rows)
        avg_jr = sum(float(r["L"]) for r in self.rows) / len(self.rows)
        tot_ot = sum(float(r["O"]) for r in self.rows)
        avg_ot = tot_ot / len(self.rows)
        high_perf = sum(1 for r in self.rows if float(r["L"]) >= 4.5) / len(self.rows)

        self.assertEqual(int(cells["A6"]), 689)
        self.assertAlmostEqual(cells["B6"], avg_sal, places=4)
        self.assertAlmostEqual(cells["C6"], avg_jr, places=4)
        self.assertEqual(int(cells["D6"]), int(tot_ot))
        self.assertEqual(int(cells["E6"]), 122)
        self.assertAlmostEqual(cells["F6"], avg_ot, places=4)
        self.assertAlmostEqual(cells["G6"], high_perf, places=4)

    def test_05_all_slicers_connected_to_all_12_pivots(self):
        for i in (1, 2, 3):
            sroot = ET.fromstring(self.zf.read(f"xl/slicerCaches/slicerCache{i}.xml"))
            pts = [e.attrib["name"] for e in sroot.iter() if e.tag.endswith("}pivotTable")]
            self.assertEqual(len(pts), 12, f"slicerCache{i} expected 12 PivotTables, got {len(pts)}")

    def test_06_visual_fixes_applied(self):
        c8 = self.zf.read("xl/charts/chart8.xml").decode("utf-8")
        self.assertNotIn('val="FF0000"', c8, "Legacy all-red pie color still present in chart8")
        self.assertIn('val="1F9D8B"', c8, "Aligned semantic teal color missing in chart8")
        self.assertIn('val="F4A261"', c8, "Overpaid semantic amber color missing in chart8")
        self.assertIn('val="E76F51"', c8, "Underpaid semantic coral color missing in chart8")
        self.assertIn('<c:showPercent val="1"/>', c8)

        d2 = self.zf.read("xl/drawings/drawing2.xml").decode("utf-8")
        ys = re.findall(r'y="1075000"/><a:ext cx="1770000" cy="825000"', d2)
        self.assertEqual(len(ys), 5, "All 5 KPI cards should share uniform alignment and size")

    def test_07_exported_csv_matches_workbook(self):
        self.assertTrue(DATA_CSV_PATH.exists(), "Exported CSV dataset not found")
        with open(DATA_CSV_PATH, encoding="utf-8") as f:
            csv_rows = list(csv.DictReader(f))
        self.assertEqual(len(csv_rows), 689)
        self.assertEqual(int(csv_rows[0]["Monthly Salary"]), 1560)


if __name__ == "__main__":
    unittest.main(verbosity=2)
