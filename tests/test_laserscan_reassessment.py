from pathlib import Path
from types import SimpleNamespace
import unittest

from openpyxl import Workbook

from digdb.laserscan import SourceCell, _bindings, _ili_run_metadata, _match_status, _plan
from digdb.laserscan_pdf import PdfCover
from tests.test_laserscan_pdf import key


class LaserScanReassessmentTests(unittest.TestCase):
    def test_pipeline_metadata_stays_with_the_contract_that_identifies_it(self):
        specs = [dict(target_col=col, target_name=label, laser_source=label, category="direct", laser_rule=None)
                 for col, label in ((5, "Client"), (6, "Pipeline"), (9, "PPS"), (12, "Report Date"))]
        metadata = {5: SourceCell("Information", 1, 2, "Client", "Report client"),
                    6: SourceCell("Information", 2, 2, "Pipeline", "Report pipeline"),
                    9: SourceCell("Information", 3, 2, "PPS", "451970_30F"),
                    12: SourceCell("LPIT Summary", 4, 2, "Report Date", "2023-01-01")}
        pdf_path = Path("companion.pdf")
        records = [SimpleNamespace(source_workbook=Path("listing.xlsm"), source_sheet="Source Data Individual box",
                                   source_excel_row=i, record_id=f"row-{i}", contract_id=pps,
                                   bindings={9: 1, 12: 2}, headers=("PPS", "Report Date"),
                                   values=(pps, "2023-02-02"), laser_extra={}, laser_metadata=metadata,
                                   laser_pdf=pdf, laser_pdf_conflict=None, laser_path_contract="451970_30F",
                                   laser_listed_contract="451970_30F")
                   for i, (pps, pdf) in enumerate((
                       ("451790_30F", PdfCover(pdf_path, "Cover parsed", "451790_30F", {5: ("Client", "PDF client")})),
                       ("451970_30F", None)), 4)]
        common = {"match_key": key, "_numeric": float, "NUMERIC_TARGET_COLUMNS": set(), "TARGET_START_ROW": 6,
                  "CALCULATED_COLUMNS": set(), "PERFORMANCE_OUTPUT_COLS": {}, "normalise_contract_id": str,
                  "parse_explicit_date": str, "plan_performance_writes": lambda *args: ([], [], 0.9)}
        result = _plan(records, {"specs": specs, "dropdown_values": {8: set(), 52: set()}}, common, None)
        writes = result["writes"]
        self.assertEqual([writes[6, col]["value"] for col in (5, 6, 9, 12)],
                         ["PDF client", None, "451790_30F", "2023-02-02"])
        self.assertEqual([writes[7, col]["value"] for col in (5, 6, 9, 12)],
                         ["Report client", "Report pipeline", "451970_30F", "2023-02-02"])
        conflict = next(item for item in result["reviews"] if item["issue_code"] == "LASERSCAN_EXCEL_CONTRACT_CONFLICT")
        self.assertEqual((conflict["target_row"], conflict["source_value"]), (6, "451970_30F"))

    def test_lpit_summary_keeps_labelled_textual_report_date_and_tool(self):
        book = Workbook()
        tab = book.active
        tab.append(["Report Name", "Report Date", "Run #", "Received Date", "Tool"])
        tab.append([None, None, None, None, "Name"])
        tab.append(["Run report", "July 11, 2023", 1, "2023-04-18", "BH_NPS24_VECTRA-HD-GEMINI"])
        source = _ili_run_metadata(tab, key)
        self.assertEqual((source[12].value, source[12].row, source[12].column), ("July 11, 2023", 3, 2))
        self.assertEqual(source[11].value, "2023-04-18")
        self.assertEqual(source[8].value, "BH_NPS24_VECTRA-HD-GEMINI")
        for col, value in enumerate(("Different run", "July 12, 2023", 2, "2023-04-20", "Another tool"), 1):
            tab.cell(4, col, value)
        self.assertEqual(_ili_run_metadata(tab, key), {})

    def test_feature_of_interest_report_abbreviation(self):
        self.assertEqual(_match_status("  Feature of Intr. ", key), "feature of interest")
        self.assertEqual(_match_status("Matched ", key), "matched")
        self.assertEqual(_match_status("No NDT Box", key), "no ndt box")

    def test_conflicting_digcom_unit_requires_matching_companion_measurement(self):
        specs = [
            {"target_col": 59, "target_name": "ILI Peak Length", "laser_source": "ILI Length",
             "category": "direct", "laser_rule": None},
            {"target_col": 74, "target_name": "Peak Length Reassessed", "laser_source": None,
             "category": "derived", "laser_rule": None},
        ]
        headers = ("Sized Length (cm)",)
        bindings, _ = _bindings(headers, specs, True, key)
        reference = Path("Verification_Summary.xlsx")
        matched = (19, [None] * 16 + [34.005292])
        records = [
            SimpleNamespace(source_workbook=Path("source.xlsx"), source_sheet="DigCom Output",
                            source_excel_row=i, record_id=f"row-{i}", contract_id="", bindings=bindings,
                            headers=headers, values=(length,), laser_extra={}, laser_metadata={},
                            laser_pdf=None, laser_pdf_conflict=None, laser_path_contract="",
                            laser_unit_reference=(reference, companion))
            for i, (length, companion) in enumerate(((34.005292, matched), (45, matched), (1.4, None)), 3)
        ]
        common = {
            "match_key": key, "_numeric": float, "NUMERIC_TARGET_COLUMNS": {59, 74},
            "TARGET_START_ROW": 6, "CALCULATED_COLUMNS": set(), "PERFORMANCE_OUTPUT_COLS": {},
            "convert_target_schema_measurement": lambda value, col, unit: (value, None) if unit == "mm"
            else (value * 10, ("cm", "mm", 10)),
            "MigrationFailure": ValueError,
            "plan_performance_writes": lambda *args: ([], [], 0.9),
        }
        authorities = {"specs": specs, "dropdown_values": {8: set(), 52: set()}}
        plan = _plan(records, authorities, common, None)
        for col in (59, 74):
            self.assertEqual([plan["writes"][row, col]["value"] for row in range(6, 9)],
                             [34.005292, None, None])
        for item in plan["audit"][:2]:
            self.assertEqual((item["source_header"], item["source_unit"], item["old_value"]),
                             ("Sized Length (cm)", "mm", 34.005292))
            self.assertIn("Raw_Data!Q19", item["reason"])
        self.assertEqual([item["target_row"] for item in plan["reviews"]
                          if item["issue_code"] == "SOURCE_UNIT_REVIEW_REQUIRED"], [7, 8])

    def test_blank_location_carries_forward_and_explicit_location_is_preserved(self):
        specs = [
            {"target_col": 51, "target_name": "INT/EXT (I)", "laser_source": "ILI Wall Surface",
             "category": "direct", "laser_rule": None},
            {"target_col": 70, "target_name": "INT/EXT", "laser_source": None,
             "category": "derived", "laser_rule": None},
        ]
        headers = ("ILI Wall Surface", "Reassessed ILI Wall Surface")
        bindings, _ = _bindings(headers, specs, False, key)
        records = [
            SimpleNamespace(source_workbook=Path("source.xlsx"), source_sheet="Source Data Individual box",
                            source_excel_row=i, record_id=f"row-{i}", contract_id="", bindings=bindings,
                            headers=headers, values=("Ext", reassessed), laser_extra={}, laser_metadata={},
                            laser_pdf=None, laser_pdf_conflict=None, laser_path_contract="")
            for i, reassessed in enumerate((None, "Int", "unapproved"), 7)
        ]
        locations = {"External", "Internal"}
        common = {
            "match_key": key, "_numeric": float, "NUMERIC_TARGET_COLUMNS": set(),
            "TARGET_START_ROW": 6, "CALCULATED_COLUMNS": set(), "PERFORMANCE_OUTPUT_COLS": {},
            "canonical_id_od_location": lambda value: {"Ext": "External", "Int": "Internal"}.get(value),
            "plan_performance_writes": lambda *args: ([], [], 0.9),
        }
        authorities = {"specs": specs, "dropdown_values": {8: set(), 52: set(), 51: locations, 70: locations}}
        plan = _plan(records, authorities, common, None)
        self.assertEqual([plan["writes"][row, 70]["value"] for row in range(6, 9)],
                         ["External", "Internal", None])
        carried = next(row for row in plan["audit"] if row["treatment"] == "ILI_REASSESSED_CARRIED_FORWARD")
        self.assertEqual((carried["source_excel_row"], carried["source_column"], carried["old_value"]), (7, 1, "Ext"))
