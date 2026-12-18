from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import re
import unittest
from unittest.mock import patch

from openpyxl import Workbook

from digdb.laserscan import STATUS_HEADER, _contract_from_cell, _extract, _spec_type, _technology
from digdb.laserscan_pdf import _body_fields, companion_candidates, parse_cover


def key(value):
    return re.sub(r"[^a-z0-9+]+", " ", str(value or "").lower()).strip()


class LaserScanCoverTests(unittest.TestCase):
    def test_pps_prefix_is_recognized_only_in_unambiguous_mlv_run_labels(self):
        normalise = lambda value: str(value) if re.fullmatch(r"\d{6}_[A-Z0-9]+", str(value)) else None
        for suffix in ("_MLV105_11_NPS", "_MLV105_11_NPS8"):
            run = "453373_30B" + suffix + "  "
            self.assertEqual(_contract_from_cell(run, normalise, run_label=True), "453373_30B")
            self.assertIsNone(_contract_from_cell(run, normalise))
        for run in ("X453373_30B_MLV105_11_NPS", "453373_30B_ABC", "453373_30B_MLV105_451617_30C"):
            self.assertIsNone(_contract_from_cell(run, normalise, run_label=True))

    def test_body_stations_keep_reported_order_and_reject_another_contract(self):
        another_job = """Baker Hughes Job Number 453373-12B
Launch Site A
Receive Site B
Table 1.1: Pipeline Details"""
        matching_job = """Baker Hughes Job Number 453373-12A
Launch Site Oil Sands Plant
Receive Site North Launch Trap (Reversed Run)
Table 1.1: Pipeline Details"""
        fields, pages = _body_fields([(4, another_job), (6, matching_job)], "453373_12A")
        self.assertEqual(fields[7][1], "Oil Sands Plant / North Launch Trap (Reversed Run)")
        self.assertEqual(pages, {7: 6})

    def test_resolution_suffix_within_a_report_does_not_replace_revision(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp)
            book = path / "Report_Rev_0_MFL_AXIAL_HR_GEO_HR.xlsm"
            different = path / "Report_Rev_1_MFL_AXIAL_HR_GEO.pdf"
            matching = path / "Report_Rev_0_MFL_AXIAL_HR_GEO.pdf"
            different.touch()
            self.assertEqual(companion_candidates(book), ())
            matching.touch()
            self.assertEqual(companion_candidates(book), (matching,))

    def test_cover_supplies_tech_and_nominal_diameter_without_using_report_dates(self):
        pdf = parse_cover(Path("unity.pdf"), """TC Energy
Field Verification Analysis
Final Report
NPS12 - Worsley Lateral
Contract/ Job Number: 453373-12A
In-Line Inspection Type: New Magna Scan™ SHR+
Run date: January 29, 2024
Field Report Date: 2005 - 2022""")
        self.assertEqual(pdf.contract, "453373_12A")
        self.assertEqual(pdf.fields[10][1], 12)
        self.assertEqual(_technology(pdf.fields[8][1], key), "MFL4")
        self.assertEqual(_spec_type(pdf.fields[8][1], key), "MFL - SHR+")
        self.assertNotIn(11, pdf.fields)
        self.assertNotIn(13, pdf.fields)

    def test_companion_pdf_is_applied_only_to_its_own_contract(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            path = root / "2024" / "LaserScan" / "listing.xlsx"
            path.parent.mkdir(parents=True)
            book = Workbook()
            sheet = book.active
            sheet.title = "Source Data Individual Box"
            sheet.append(["Run Number", "Field Feature ID", STATUS_HEADER, "Field Length (mm)", "Field Width (mm)"])
            sheet.append(["453373_12A", "A", "Matched", 10, 5])
            sheet.append(["453373_12B", "B", "Matched", 18, 6])
            book.save(path)
            book.close()
            specs = [
                dict(target_col=col, laser_source=header)
                for col, header in [(9, "Contract/Job Number"), (15, "Field Feature ID"),
                                    (36, "Field Length (mm)"), (37, "Field Width (mm)")]
            ]
            common = {
                "match_key": key,
                "normalise_contract_id": lambda value: value,
                "SourceRecord": lambda *args: SimpleNamespace(),
            }
            cover = parse_cover(path.with_suffix(".pdf"), """TC Energy
Field Verification Analysis
Final Report
NPS12 - Worsley Lateral
Contract/ Job Number: 453373-12A""")
            with patch("digdb.laserscan.read_companion_cover", return_value=cover):
                stage = _extract(path, {"specs": specs}, common, root)
            self.assertEqual(stage["companion_pdf"]["matched_contracts"], ["453373_12A"])
            self.assertEqual(stage["companion_pdf"]["conflicting_contracts"], ["453373_12B"])
            self.assertIsNone(stage["target_sheets"][1]["records"][0].laser_pdf)
