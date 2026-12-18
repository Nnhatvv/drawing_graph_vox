"""Regression tests for the in-app guide and synthetic example package."""
import csv
import io
import shutil
import unittest
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook
from tab_help import DOCS, GUIDES, QUICK_GUIDES, create_example_zip


class HelpTests(unittest.TestCase):
    def test_guides_exist_and_are_detailed(self):
        self.assertEqual(len(GUIDES), 7)
        for label, filename in GUIDES:
            with self.subTest(label=label):
                text = (DOCS / filename).read_text(encoding="utf-8")
                self.assertGreater(len(text.split()), 200)
                self.assertTrue(text.startswith("## "))
        self.assertEqual(set(QUICK_GUIDES), {"plot", "spec", "dsc"})

    def test_examples_are_readable_and_match_the_guide(self):
        path = Path(create_example_zip())
        self.addCleanup(shutil.rmtree, path.parent)
        with ZipFile(path) as archive:
            self.assertIsNone(archive.testzip())
            self.assertEqual(set(archive.namelist()), {
                "thermal.xlsx", "spec_charging.xlsx", "spec_discharging.xlsx",
                "analyst_coldroom.xlsx", "energy_vox_cool.csv", "graph_cost.xlsx",
                "dsc.xlsx", "README.txt",
            })
            for name in ("thermal.xlsx", "spec_charging.xlsx", "spec_discharging.xlsx",
                         "analyst_coldroom.xlsx", "dsc.xlsx"):
                wb = load_workbook(io.BytesIO(archive.read(name)), data_only=True)
                try:
                    self.assertGreater(wb.active.max_row, 2)
                    self.assertTrue(all(wb.active.cell(1, col).value
                                        for col in range(1, wb.active.max_column+1)))
                finally:
                    wb.close()
            wb = load_workbook(io.BytesIO(archive.read("graph_cost.xlsx")), data_only=True)
            try:
                for row in (62, 86):
                    self.assertTrue(all(isinstance(wb.active.cell(row, col).value, (int, float))
                                        for col in range(7, 17)))
            finally:
                wb.close()
            rows = list(csv.DictReader(io.StringIO(archive.read("energy_vox_cool.csv").decode())))
            midnight = [float(row["Total Import CT"]) for row in rows if row["Datetime"].endswith("00:00:00")]
            self.assertEqual([b-a for a,b in zip(midnight, midnight[1:])], [82,73])

    def test_example_download_paths_are_isolated(self):
        a, b = (Path(create_example_zip()) for _ in range(2))
        self.addCleanup(shutil.rmtree, a.parent)
        self.addCleanup(shutil.rmtree, b.parent)
        self.assertNotEqual(a.parent, b.parent)
        self.assertEqual(a.name, b.name)


if __name__ == "__main__":
    unittest.main()
