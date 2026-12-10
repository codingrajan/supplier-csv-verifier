import contextlib
import io
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

import supplier_csv

FIXTURES = Path(__file__).resolve().parent / "fixtures"


class SupplierCsvTest(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.workbook = Path(directory.name) / "sample.xlsx"

    def run_cli(self, command):
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            code = supplier_csv.main([
                command,
                str(FIXTURES / "sample.csv"),
                "--config", str(FIXTURES / "sample.json"),
                "--output" if command == "convert" else "--workbook", str(self.workbook),
            ])
        return code, json.loads(output.getvalue())

    def test_sample_round_trip(self):
        code, report = self.run_cli("convert")
        self.assertEqual((code, report["status"], report["checked"]), (0, "PASS", 9))
        self.assertEqual(self.run_cli("verify")[0], 0)
        fixture = json.loads((FIXTURES / "expected.json").read_text(encoding="utf-8"))
        workbook = load_workbook(self.workbook)
        self.addCleanup(workbook.close)
        sheet = workbook[fixture["sheet_name"]]
        self.assertEqual([cell.value for cell in sheet[1]], fixture["headers"])
        for row, expected_row in zip(list(sheet.rows)[1:], fixture["data_rows"], strict=True):
            for cell, expected in zip(row, expected_row, strict=True):
                with self.subTest(cell=cell.coordinate):
                    self.assertEqual(cell.value, expected["value"])
                    if expected["type"] != "blank":
                        self.assertEqual(cell.data_type, {"text": "s", "number": "n"}[expected["type"]])
        self.assertEqual(len(sheet["A2"].value), 6)

    def assert_first_mismatch(self, result, actual, actual_type):
        code, report = result
        self.assertEqual(code, 1)
        self.assertEqual(report["status"], "FAIL")
        self.assertEqual((report["row"], report["column"], report["header"], report["cell"]),
                         (2, "A", "Part Number", "A2"))
        self.assertEqual((report["expected"], report["actual"], report["actual_type"]),
                         ("000123", actual, actual_type))

    def test_numeric_edit_fails_at_a2(self):
        self.assertEqual(self.run_cli("convert")[0], 0)
        workbook = load_workbook(self.workbook)
        self.addCleanup(workbook.close)
        workbook["Supplier Data"]["A2"] = 123
        workbook.save(self.workbook)
        self.assert_first_mismatch(self.run_cli("verify"), 123, "n")

    def test_conversion_reader_coercion_cannot_fool_verifier(self):
        original_reader = supplier_csv.read_csv_for_conversion

        def strip_leading_zeros(*args):
            headers, rows = original_reader(*args)
            rows[0][0] = rows[0][0].lstrip("0")
            return headers, rows

        with patch.object(supplier_csv, "read_csv_for_conversion", strip_leading_zeros):
            self.assert_first_mismatch(self.run_cli("convert"), "123", "s")
        self.assertFalse(self.workbook.exists())


if __name__ == "__main__":
    unittest.main()
