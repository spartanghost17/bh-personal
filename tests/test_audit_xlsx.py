from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import load_workbook

from digdb.audit_xlsx import write_audit_workbook


class LargeAuditTests(unittest.TestCase):
    def test_audit_keeps_every_row_across_numbered_tabs(self):
        with TemporaryDirectory() as tmp, patch("digdb.audit_xlsx.EXCEL_DATA_ROWS", 2):
            path = Path(tmp) / "audit.xlsx"
            comparisons = [
                {"source_excel_row": 7, "old_value": 0},
                {"source_excel_row": 9, "old_value": "=source text"},
                {"source_excel_row": 10, "old_value": 2.5},
            ]
            write_audit_workbook(path, {"Field Comparison": comparisons, "Validation Failures": []})
            workbook = load_workbook(path, read_only=True, data_only=True)
            try:
                self.assertEqual(workbook.sheetnames, ["Field Comparison", "Field Comparison 2", "Validation Failures"])
                self.assertEqual(list(workbook["Field Comparison"].values), [
                    ("source_excel_row", "old_value"), (7, 0), (9, "=source text"),
                ])
                self.assertEqual(list(workbook["Field Comparison 2"].values), [
                    ("source_excel_row", "old_value"), (10, 2.5),
                ])
            finally:
                workbook.close()
