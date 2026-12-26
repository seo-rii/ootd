import io
import unittest
from unittest.mock import patch
import xml.etree.ElementTree as ET
import zipfile
from scripts import workbook_bench as bench


class BenchTests(unittest.TestCase):
    def test_small_and_sparse_fixtures(self):
        for shape in ("dense", "sparse"):
            target = io.BytesIO()
            bench.fixture(target, 20, shape)
            with zipfile.ZipFile(target) as package:
                sheet = ET.fromstring(package.read("xl/worksheets/sheet1.xml"))
                cells = sheet.findall(".//{*}c")
                self.assertEqual(len(cells), 21)
                self.assertEqual(cells[0].get("r"), "A1")
                self.assertEqual(cells[-1].get("r"), "K2" if shape == "dense" else "K1000")
                self.assertIsNotNone(cells[-1].find("{*}f"))

    def test_large_workloads_split_under_the_xml_event_budget(self):
        target = io.BytesIO()
        with patch.object(bench, "ROWS_PER_SHEET", 3):
            self.assertEqual(bench.fixture(target, 80, "dense"), 3)
        with zipfile.ZipFile(target) as package:
            self.assertEqual(len(ET.fromstring(package.read("xl/workbook.xml")).findall(".//{*}sheet")), 3)
            sheets = [ET.fromstring(package.read(f"xl/worksheets/sheet{i}.xml")) for i in (1, 2, 3)]
            self.assertEqual([len(s.findall(".//{*}c")) for s in sheets], [31, 30, 20])
            self.assertEqual(sheets[0].find(".//{*}f").text, 'COUNTIF(A1:A3,">0")')
            self.assertEqual(len(ET.fromstring(package.read("xl/_rels/workbook.xml.rels"))), 3)

    def test_median_and_regressions(self):
        current = bench.summarize([{"open_ms": n} for n in [1, 12, 120]])
        self.assertEqual(current, {"open_ms": 12})
        self.assertEqual(bench.regressions({"open_ms": 10}, current, 10), ["open_ms"])
        self.assertEqual(bench.regressions({"open_ms": 10}, {"open_ms": 11}, 10), [])
        with self.assertRaises(ValueError):
            bench.regressions({"save_ms": 10}, current, 10)

    def test_incompatible_baselines(self):
        with self.assertRaises(ValueError):
            bench.compare({"cases": {"dense-10": {}}}, {"cases": {"dense-20": {}}}, 10)

    def test_bad_shape_and_size(self):
        for cells in [0, 11, 1_000_010]:
            with self.assertRaises(ValueError):
                bench.fixture(io.BytesIO(), cells, "dense")
