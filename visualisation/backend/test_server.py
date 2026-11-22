import tempfile
import unittest
import csv
import io
from pathlib import Path

from openpyxl import Workbook

from backend.server import MigrationRepository, outcome_category, parse_json_cell, row_dicts, source_identity


class RepositoryTests(unittest.TestCase):
    def test_row_dicts_decodes_structured_cells(self) -> None:
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["name", "counts"])
        sheet.append(["contract", '{"passed": 2}'])
        self.assertEqual(row_dicts(sheet), [{"name": "contract", "counts": {"passed": 2}}])

    def test_python_dict_audit_cells_are_decoded_for_the_ui(self) -> None:
        self.assertEqual(
            parse_json_cell("{'pof': 'PT', 'diameter': 16, 'length': None}"),
            {"pof": "PT", "diameter": 16, "length": None},
        )

    def test_source_identity_normalises_year_type_and_filename(self) -> None:
        identity = source_identity(r"C:\project\data\2023\Non LaserScan\example.xlsm")
        self.assertEqual(identity["source_year"], "2023")
        self.assertEqual(identity["source_type"], "Non-LaserScan")
        self.assertEqual(identity["source_file"], "example.xlsm")

    def test_outcome_category_is_human_readable(self) -> None:
        self.assertEqual(outcome_category("PASSED"), "Succeeded")
        self.assertEqual(outcome_category("PASSED_WITH_REVIEW"), "Needs approval")
        self.assertEqual(outcome_category("FAILED_VALIDATION"), "Failed")

    def test_summary_reads_contract_register(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "register.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Contract Register"
            sheet.append(["contract_id", "status", "source_rows", "output_rows", "completed_utc", "failure_code"])
            sheet.append(["A", "PASSED", 2, 2, "2026-11-20T12:00:00+00:00", None])
            sheet.append(["B", "FAILED_VALIDATION", 3, 3, "2026-11-20T12:01:00+00:00", "MISSING_VALUE"])
            workbook.save(path)

            summary = MigrationRepository(path).summary()
            self.assertEqual(summary["totalJobs"], 2)
            self.assertEqual(summary["completedJobs"], 2)
            self.assertEqual(summary["outputRows"], 5)
            self.assertEqual(summary["statusCounts"]["FAILED_VALIDATION"], 1)

    def test_job_findings_csv_includes_missing_alias_and_full_name(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            audit_path = root / "audit.xlsx"
            audit = Workbook()
            mapping = audit.active
            mapping.title = "Column Mapping"
            mapping.append(["target_col", "target_name", "source_name"])
            mapping.append([28, "ID/OD location", "INT/EXT"])
            mapping.append([91, "POI (I)", None])
            evidence = audit.create_sheet("Performance Evidence")
            evidence.append(["target_excel_row", "field", "inputs", "reason"])
            evidence.append([6, "poi_i", "{'R': 'Metal Loss', 'S': 'Near weld', 'AB': None, 'AO': 'Metal Loss', 'AP': 'Near weld', 'AY': 'External'}", "ID/OD identification input missing"])
            failures = audit.create_sheet("Validation Failures")
            failures.append(["issue_code", "target_row", "target_col", "expected", "actual", "reason"])
            failures.append(["PERFORMANCE_OUTPUT_INCOMPLETE", 6, 91, "calculated", None, "incomplete"])
            comparison = audit.create_sheet("Field Comparison")
            comparison.append(["source_sheet", "source_excel_row", "source_column", "source_header", "target_row", "target_col", "target_header", "old_value", "expected_value", "persisted_value"])
            comparison.append(["Excavation Correlation", 5, 79, "Main RCA Error", 6, 84, "Main RCA Error", "UNK", "UNK", "UNK"])
            comparison.append(["Excavation Correlation", 5, None, None, 6, 83, "Main RCA Category", None, None, None])
            reviews = audit.create_sheet("Review Items")
            reviews.append(["issue_code", "source_sheet", "source_row", "source_column", "target_row", "target_col", "source_value", "reason"])
            reviews.append(["MANUAL_RCA_REQUIRED", "Excavation Correlation", 5, None, 6, 83, None, "RCA pair required"])
            audit.save(audit_path)

            register_path = root / "register.xlsx"
            register = Workbook()
            sheet = register.active
            sheet.title = "Contract Register"
            sheet.append(["contract_id", "status", "source_workbook", "audit_workbook"])
            sheet.append(["TEST_01A", "FAILED_VALIDATION", str(root / "data" / "2023" / "Non LaserScan" / "example.xlsm"), str(audit_path)])
            register.save(register_path)

            repository = MigrationRepository(register_path)
            filename, body = repository.job_findings_csv("0")
            rows = list(csv.DictReader(io.StringIO(body.decode("utf-8-sig"))))
            self.assertEqual(filename, "TEST_01A_migration_findings.csv")
            self.assertEqual(rows[0]["Missing input aliases"], "AB")
            self.assertEqual(rows[0]["Missing input names"], "ID/OD location")
            rca = next(issue for issue in repository.job_detail("0")["issues"] if issue["issue_code"] == "MANUAL_RCA_REQUIRED")
            self.assertEqual(rca["source_column"], 79)
            self.assertEqual(rca["source_value"], "UNK")
            self.assertEqual(rca["required_inputs"]["CF"], "UNK")


if __name__ == "__main__":
    unittest.main()
