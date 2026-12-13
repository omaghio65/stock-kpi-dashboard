"""Checks the KPIs against values worked out by hand from input/stock_export.csv.

Run:  python -m unittest discover tests
"""
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import stock_report as sr  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

SAMPLE = ROOT / "input" / "stock_export.csv"

# Worked out by hand, row by row (qty x unit cost), before writing the code's answer down.
# Main Store : 24x2.10 + 6x3.49 + 3x18.90 + 0x4.25 + 15x5.60 + 9x1.80 + 4x24.00   = 324.24 (61 units)
# Warehouse  : 120x2.10 + 35x3.49 + 10x18.90 + 12x4.25 + 2x24.00 + 3x1095.00
#              + 0x3.10 (was -2) + 40x5.60                                        = 4171.15 (222 units)
# Pop-up     : 25x1.80 + 5x5.60 + 0x2.40 + 8x4.25                                 = 107.00 (38 units)
EXPECTED = {
    "stock_value": 4602.39, "units": 321, "skus": 10, "lines": 19,
    "low": 5, "out": 3, "no_rp": 1,
    "by_location": {
        "Main Store":   {"units": 61,  "value": 324.24,  "Low stock": 2, "Out of stock": 1},
        "Warehouse":    {"units": 222, "value": 4171.15, "Low stock": 2, "Out of stock": 1},
        "Pop-up Stand": {"units": 38,  "value": 107.00,  "Low stock": 1, "Out of stock": 1},
    },
}


class ParseNumber(unittest.TestCase):
    def test_formats(self):
        cases = {"4,99": 4.99, "€ 5,60": 5.60, "1.095,00": 1095.0, "5.60": 5.60,
                 " 15 ": 15.0, "-2": -2.0, "1,095.00": 1095.0, "": None, "n/a": None}
        for raw, want in cases.items():
            with self.subTest(raw=raw):
                self.assertEqual(sr.parse_number(raw), want)


class Cleaning(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.rows, cls.issues, cls.raw = sr.read_export(SAMPLE)

    def test_row_counts(self):
        self.assertEqual(self.raw, 23)        # data rows in the file, incl. junk
        self.assertEqual(len(self.rows), 19)  # minus empty, TOTAL, duplicate, unreadable qty

    def test_locations_normalised(self):
        self.assertEqual({r["location"] for r in self.rows}, {"Main Store", "Warehouse", "Pop-up Stand"})

    def test_sku_cleaned(self):
        self.assertIn("SKU-1002", {r["sku"] for r in self.rows})
        self.assertTrue(all(r["sku"] == r["sku"].strip().upper() for r in self.rows))

    def test_every_removal_is_logged(self):
        removed = [i for i in self.issues if i["action"].startswith("Removed")]
        self.assertEqual(len(removed), self.raw - len(self.rows))

    def test_negative_stock_clamped(self):
        frame = [r for r in self.rows if r["sku"] == "SKU-1009"]
        self.assertEqual([r["qty"] for r in frame], [0.0])


class Kpis(unittest.TestCase):
    def test_against_hand_calculation(self):
        rows, _, _ = sr.read_export(SAMPLE)
        k = sr.compute_kpis(rows)
        for key in ("stock_value", "units", "skus", "lines", "low", "out", "no_rp"):
            with self.subTest(kpi=key):
                self.assertAlmostEqual(k[key], EXPECTED[key], places=2)
        for loc, want in EXPECTED["by_location"].items():
            for key, val in want.items():
                with self.subTest(location=loc, kpi=key):
                    self.assertAlmostEqual(k["by_location"][loc][key], val, places=2)


class NextWeekRefresh(unittest.TestCase):
    """A different export: comma-delimited, German headers, a location not in the alias list."""

    def test_other_export_shape(self):
        csv_text = ("Artikelnr,Artikel,Kategorie,Filiale,Bestand,EK,Mindestbestand\n"
                    "SKU-2001,Tea towel,Home,Main Store,4,\"3,20\",5\n"
                    "SKU-2002,Tote bag,Gifts,Outlet Mall,10,\"6,50\",3\n")
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "stock_export.csv"
            src.write_text(csv_text, encoding="utf-8")
            rows, issues, _ = sr.read_export(src)
        k = sr.compute_kpis(rows)
        self.assertAlmostEqual(k["stock_value"], 4 * 3.20 + 10 * 6.50)
        self.assertEqual(k["low"], 1)
        self.assertIn("Outlet Mall", k["by_location"])  # unknown location kept, not dropped
        self.assertTrue(any("Unknown location" in i["action"] for i in issues))


class Workbook(unittest.TestCase):
    def test_dashboard_formulas_and_first_view(self):
        rows, issues, raw = sr.read_export(SAMPLE)
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "t.xlsx"
            sr.build_workbook(rows, issues, raw, SAMPLE.name, out)
            formulas = load_workbook(out)["Dashboard"]
            values = load_workbook(out, data_only=True)["Dashboard"]
        self.assertEqual(formulas["B6"].value, "=SUM(Clean_Data!$H$2:$H$20)")
        self.assertTrue(str(formulas["C10"].value).startswith("=SUMIFS("))
        self.assertEqual([values[c].value for c in ("B6", "C6", "D6", "E6", "F6", "G6")],
                         [4602.39, 321, 10, 5, 3, 1])
        self.assertEqual(values["B10"].value, "Warehouse")
        self.assertEqual(values["D10"].value, 4171.15)


if __name__ == "__main__":
    unittest.main()
