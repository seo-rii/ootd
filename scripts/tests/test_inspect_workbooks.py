from pathlib import Path
import subprocess
import unittest
from unittest.mock import patch

from scripts.inspect_workbooks import inspect_workbook


class InspectWorkbookTests(unittest.TestCase):
    @patch("subprocess.run")
    def test_file_arguments_do_not_enter_a_shell(self, run):
        run.return_value = subprocess.CompletedProcess([], 0, '{"schema":1,"sheets":[]}')
        path = Path("-book; with spaces.xlsx")
        info = inspect_workbook(path, binary="probe", timeout=2, calculate=True, roundtrip=True)
        self.assertEqual(info["schema"], 1)
        self.assertEqual(run.call_args.args[0], ["probe", "--calculate", "--roundtrip", "--", str(path)])
        self.assertEqual(run.call_args.kwargs["timeout"], 2)

    @patch("subprocess.run")
    def test_failure_timeout_and_invalid_output_are_not_success(self, run):
        run.return_value = subprocess.CompletedProcess([], 1, "", "unsupported")
        with self.assertRaisesRegex(RuntimeError, "unsupported"):
            inspect_workbook("bad.xlsx")
        run.return_value = subprocess.CompletedProcess([], 0, '{"schema":2}')
        with self.assertRaises(ValueError):
            inspect_workbook("other.xlsx")
        run.side_effect = subprocess.TimeoutExpired("probe", 1)
        with self.assertRaises(subprocess.TimeoutExpired):
            inspect_workbook("hang.xlsx", timeout=1)

    def test_timeout_must_be_positive_and_finite(self):
        for timeout in [0, -1, float("nan"), float("inf")]:
            with self.assertRaises(ValueError):
                inspect_workbook("example.xlsx", timeout=timeout)
