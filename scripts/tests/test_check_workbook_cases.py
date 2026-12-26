import io
from pathlib import Path
import subprocess
import tempfile
import unittest
from unittest.mock import patch
import zipfile

from scripts import check_workbook_cases as cases


class WorkbookCaseTests(unittest.TestCase):
    def test_seed_reproduces_all_cases_and_error_kinds(self):
        batch = list(cases.generate(51, 8))
        self.assertEqual(batch, list(cases.generate(51, 8)))
        self.assertNotEqual(batch, list(cases.generate(52, 8)))
        self.assertEqual(len(batch), 8)
        self.assertEqual({kind for kind, _, _ in batch},
                         {"valid", "duplicate", "invalid", "error"})
        for _, _, data in batch:
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                self.assertIsNone(archive.testzip())

    def test_only_expected_parse_error_is_accepted(self):
        with tempfile.TemporaryDirectory(dir=".") as directory:
            path = Path(directory) / "input.xlsx"
            path.write_bytes(b"unchanged")
            with patch.object(cases, "inspect_workbook") as inspect:
                inspect.side_effect = RuntimeError(
                    'Error: OmError { code: Parse, message: "duplicate worksheet cell coordinate: A1" }')
                cases.check(path, "duplicate", 10, "binary", 5)
                with self.assertRaises(RuntimeError):
                    cases.check(path, "invalid", 10, "binary", 5)
                inspect.side_effect = RuntimeError("process returned -9")
                with self.assertRaises(RuntimeError):
                    cases.check(path, "duplicate", 10, "binary", 5)
                inspect.side_effect = subprocess.TimeoutExpired("binary", 5)
                with self.assertRaises(subprocess.TimeoutExpired):
                    cases.check(path, "invalid", 10, "binary", 5)

    def test_missing_evidence_and_modified_inputs_fail(self):
        with tempfile.TemporaryDirectory(dir=".") as directory:
            path = Path(directory) / "input.xlsx"
            path.write_bytes(b"original")
            report = {"sheets": [{"cells": 11, "formulas": 1}],
                      "externalAccessAttempted": False,
                      "calculation": {"complete": True, "errors": 1, "evaluated": 0},
                      "roundtrip": {"reopened": True, "sheetLayoutMatches": True}}
            with patch.object(cases, "inspect_workbook", return_value=report) as inspect:
                cases.check(path, "error", 10, "binary", 5)
                for kind in ("valid", "invalid", "duplicate"):
                    with self.assertRaises(ValueError):
                        cases.check(path, kind, 10, "binary", 5)
                report["roundtrip"] = None
                with self.assertRaises(ValueError):
                    cases.check(path, "error", 10, "binary", 5)
                report["roundtrip"] = {"reopened": True, "sheetLayoutMatches": True}
                inspect.side_effect = lambda *a, **kw: path.write_bytes(b"changed") and report
                with self.assertRaisesRegex(ValueError, "input changed"):
                    cases.check(path, "error", 10, "binary", 5)
