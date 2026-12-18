import tempfile
import unittest
from unittest.mock import patch
import csv
import io
import json
import os
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from backend.server import EmmaFindingsWriter, MigrationRepository, bounded_migration_folder_name, build_emma_review, build_latest_emma_review, compact_filename, effective_failure_code, emat_repository, latest_complete_register, latest_emat_register, nonlaser_repository, outcome_category, parse_json_cell, performance_related_columns, resolve_emma_registers, row_dicts, source_identity
from backend.audit_reader import open_audit
from backend.server import laser_audit_row


class RepositoryTests(unittest.TestCase):
    def test_manual_review_tab_scopes_non_laserscan_review_and_validation_jobs(self) -> None:
        jobs = [
            dict(contract_id=contract, source_year=year, source_type=kind, status=status)
            for contract, year, kind, status in (
                ("archive", 2021, "Non-LaserScan", "FAILED_VALIDATION"),
                ("review", 2023, "Non-LaserScan", "PASSED_WITH_REVIEW"),
                ("validation", 2025, "Non-LaserScan", "FAILED_VALIDATION"),
                ("conversion", 2024, "Non-LaserScan", "FAILED_TECHNICAL"),
                ("clean", 2024, "Non-LaserScan", "PASSED"),
                ("laser", 2024, "LaserScan", "FAILED_VALIDATION"),
            )
        ]
        with tempfile.TemporaryDirectory() as folder:
            output = Path(folder) / "handoff.xlsx"
            EmmaFindingsWriter(jobs, include_manual_review=True).save(output)
            workbook = load_workbook(output, read_only=True)
            try:
                self.assertEqual(len(row_dicts(workbook["File Summary"])), len(jobs))
                rows = row_dicts(workbook["Manual Review 2023-2025"])
                self.assertEqual([row["Contract"] for row in rows], ["review", "validation"])
            finally:
                workbook.close()

    def test_archive_package_keeps_held_source_reason_when_paths_are_long(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            source_dir = root / "data" / "2021" / "Non-LaserScan"
            source_dir.mkdir(parents=True)
            original = source_dir / ("Long archive copy with a detailed original workbook name " * 2 + ".xlsm")
            Workbook().save(original)
            register = root / "archive.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Contract Register"
            sheet.append(["source_workbook", "status", "failure_code", "error"])
            sheet.append([str(original), "FAILED_VALIDATION", "SOURCE_CONTRACT_FILENAME_CONFLICT",
                          "Filename PPS differs from the source rows."])
            workbook.save(register)
            archive = root / ("older_data_" * 6) / "emma-review"
            result = MigrationRepository(register).build_emma_review_tree(archive)
            copied = list(result.rglob("*.xlsm"))
            self.assertEqual(len(copied), 1)
            self.assertLessEqual(len(str(copied[0])), 250)
            self.assertEqual(copied[0].read_bytes(), original.read_bytes())
            report = load_workbook(result / "DIGDB_migration_handoff.xlsx", read_only=True, data_only=True)
            try:
                header, row = list(report["Findings"].values)
                self.assertEqual(dict(zip(header, row))["Reason"], "Filename PPS differs from the source rows.")
            finally:
                report.close()

    def test_laser_trace_and_findings_read_numbered_audit_tabs(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            audit = root / "audit.xlsx"
            book = Workbook(write_only=True)
            headers = ["target_row", "target_col", "source_excel_row", "source_column", "old_value"]
            for start, name in ((2, "Field Comparison"), (50, "Field Comparison 2")):
                sheet = book.create_sheet(name)
                sheet.append(headers)
                for col in range(start, start + (48 if start == 2 else 46)):
                    sheet.append([6, col, 4, col, f"source {col}"])
            sheet = book.create_sheet("Validation Failures 2")
            sheet.append(["issue_code", "target_row", "target_col", "reason"])
            sheet.append(["PERFORMANCE_OUTPUT_INCOMPLETE", 6, 94, "poi"])
            sheet = book.create_sheet("Performance Evidence")
            sheet.append(["target_excel_row", "field", "value", "reason", "inputs"])
            for field in ("pod_i", "poi_i", "pos_i", "pod", "poi", "pos"):
                sheet.append([6, field, None, "ID/OD identification input missing", "{'BR': None}"])
            book.save(audit)
            with patch("backend.server.AUDIT_ROWS_PER_TAB", 48):
                audit_book = open_audit(audit)
                try:
                    fields = laser_audit_row(audit_book, "Field Comparison", 6, 94, "target_row")
                finally:
                    audit_book.close()
                self.assertEqual([f["target_col"] for f in fields], list(range(2, 96)))
                register = root / "register.xlsx"
                book = Workbook()
                sheet = book.active
                sheet.title = "Contract Register"
                sheet.append(["audit_workbook", "status", "migration_route", "output_rows"])
                sheet.append([str(audit), "FAILED_VALIDATION", "LASERSCAN_TEMPLATE_COPY", 1])
                book.save(register)
                repo = MigrationRepository(register)
                detail = repo.job_detail("0", findings_evidence_only=True)
                self.assertTrue(detail["rowTraceAvailable"])
                self.assertEqual(detail["mappings"], [])
                self.assertEqual(detail["issues"][0]["target_col"], 94)
                trace = repo.audit_trace("0", 6)
                self.assertEqual(trace["mappings"][-1]["oldValue"], "source 95")
                self.assertEqual(trace["performanceEvidence"][4]["inputs"], {"BR": None})
                self.assertEqual(repo.export_rows_for_job(repo.job("0"))[0]["Reason"],
                                 "ID/OD identification input missing")

    def test_grid_shows_saved_formula_result_used_by_migration(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "source.xlsx"
            workbook = Workbook()
            workbook.active.title = "Excavation Correlation"
            workbook.active["A1"] = "=10*2"
            workbook.save(source)
            staged = root / "cached.xlsx"
            with ZipFile(source) as original, ZipFile(staged, "w") as updated:
                for item in original.infolist():
                    content = original.read(item.filename)
                    if item.filename == "xl/worksheets/sheet1.xml":
                        worksheet = ElementTree.fromstring(content)
                        cached_value = worksheet.find(".//{*}c[@r='A1']/{*}v")
                        self.assertIsNotNone(cached_value)
                        cached_value.text = "20"
                        content = ElementTree.tostring(worksheet)
                    updated.writestr(item, content)
            staged.replace(source)
            register = root / "register.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Contract Register"
            sheet.append(["source_workbook", "output_workbook", "status"])
            sheet.append([str(source), str(source), "PASSED"])
            workbook.save(register)
            grid = MigrationRepository(register).grid("0", "source", "Excavation Correlation", 1, 1, 1, 1)
            self.assertEqual(grid["rows"][0]["A"], 20)

    def test_latest_complete_register_skips_newer_partial_run(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            source = root / "data/2025/Non-LaserScan/sample.xlsm"
            source.parent.mkdir(parents=True)
            Workbook().save(source)
            old = root / "discovery_output/optimized_migration/migration_master_register.xlsx"
            partial = root / "discovery_output/optimized_migration_new/migration_master_register.xlsx"
            for path, status in ((old, "PASSED"), (partial, "RUNNING")):
                path.parent.mkdir(parents=True)
                workbook = Workbook()
                sheet = workbook.active
                sheet.title = "Contract Register"
                sheet.append(["source_workbook", "status"])
                sheet.append([str(source), status])
                workbook.save(path)
            self.assertEqual(latest_complete_register(root), old)

    def test_nonlaser_discovers_standard_register_without_a_completion_log(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            output = root / "discovery_output"
            standard = output / "non-laserscan/migration_master_register.xlsx"
            legacy = output / "optimized_migration/migration_master_register.xlsx"
            with (patch("backend.server.PROJECT_ROOT", root), patch("backend.server.EXPLICIT_EMAT", False),
                  patch("backend.server.EXPLICIT_OUTPUT_ROOT", str(legacy.parent))):
                self.assertEqual(nonlaser_repository().register_path, standard)
                self.assertFalse(nonlaser_repository().health()["ok"])
                for register in (legacy, standard):
                    register.parent.mkdir(parents=True)
                    book = Workbook()
                    book.active.title = "Contract Register"
                    book.active.append(["contract_id", "status"])
                    book.active.append([register.parent.name, "PASSED"])
                    book.save(register)
                self.assertEqual(nonlaser_repository().register_path, standard)
                self.assertEqual(nonlaser_repository().jobs()[0]["contract_id"], "non-laserscan")
                standard.with_name("migration_errors.txt").write_text("DIGDB run started today", encoding="utf-8")
                self.assertTrue(nonlaser_repository().summary()["checkpointOnly"])

    def test_emat_picks_the_latest_completed_run_within_its_dataset(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            output = root / "discovery_output"
            runs = [
                ("laserscan_migration", "Run finished today", 1),
                ("laserscan_context_migration", "Run finished today", 2),
                ("laserscan_new_migration", "Run finished yesterday\nDIGDB run started today", 3),
                ("laserscan_migration_pilot", "Run finished today", 4),
                ("optimized_migration", "Run finished today", 5),
            ]
            for name, log, modified in runs:
                run = output / name
                run.mkdir(parents=True)
                register = run / "migration_master_register.xlsx"
                register.touch()
                os.utime(register, (modified, modified))
                (run / "migration_errors.txt").write_text(log, encoding="utf-8")
            expected = output / "laserscan_context_migration/migration_master_register.xlsx"
            self.assertEqual(latest_emat_register(root), expected)

    def test_emat_discovers_saved_checkpoint_and_archive_without_restarting(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            output = root / "discovery_output"
            canonical = output / "laserscan/migration_master_register.xlsx"
            archive = output / "laserscan_2021_2022/migration_master_register.xlsx"
            planning = output / "laserscan_planning/migration_master_register.xlsx"
            with patch("backend.server.PROJECT_ROOT", root), patch.dict(os.environ, {"DIGDB_EMAT_OUTPUT_ROOT": ""}):
                planning.parent.mkdir(parents=True)
                planning.touch()
                self.assertFalse(emat_repository().health()["ok"])

                canonical.parent.mkdir()
                workbook = Workbook()
                workbook.active.title = "Contract Register"
                workbook.active.append(["source_workbook", "status"])
                workbook.active.append([str(root / "data/2022/LaserScan/report.xlsx"), "FAILED_VALIDATION"])
                workbook.save(canonical)
                log = canonical.with_name("migration_errors.txt")
                log.write_text("DIGDB run started today", encoding="utf-8")
                self.assertTrue(emat_repository().summary()["checkpointOnly"])
                self.assertEqual(emat_repository().jobs()[0]["source_year"], "2022")

                archive.parent.mkdir()
                workbook.save(archive)
                archive.with_name("migration_errors.txt").write_text("Run finished yesterday", encoding="utf-8")
                self.assertEqual(emat_repository().register_path, canonical)
                log.write_text("DIGDB run started today\nRun finished today", encoding="utf-8")
                self.assertEqual(emat_repository().register_path, canonical)
                self.assertFalse(emat_repository().summary()["checkpointOnly"])

    def test_combined_emma_package_uses_register_type_and_retains_skipped_source_note(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            origin = root / "data/2023/Non-LaserScan/mixed.xlsm"
            origin.parent.mkdir(parents=True)
            Workbook().save(origin)
            repositories = []
            for folder_name, contract in (("non-laserscan", "TEST_01A"), ("laserscan", "TEST_01B")):
                register = root / "discovery_output" / folder_name / "migration_master_register.xlsx"
                register.parent.mkdir(parents=True)
                book = Workbook()
                book.active.title = "Contract Register"
                book.active.append(["source_workbook", "contract_id", "status", "source_worksheets"])
                book.active.append([str(origin), contract, "PASSED", ""])
                if folder_name == "laserscan":
                    book.active.append([str(origin), "", "SKIPPED_NOT_CORRELATION_SOURCE", "Review mixed data"])
                book.save(register)
                register.with_name("migration_errors.txt").write_text("Run finished today", encoding="utf-8")
                repositories.append(MigrationRepository(register))
            self.assertEqual(latest_complete_register(root), repositories[0].register_path)
            self.assertEqual(latest_emat_register(root), repositories[1].register_path)
            selected_laser = root / "custom-laserscan/migration_master_register.xlsx"
            selected_laser.parent.mkdir()
            repositories[1].register_path.rename(selected_laser)
            with self.assertRaisesRegex(FileNotFoundError, "LaserScan migration register missing"):
                build_latest_emma_review(root, register=repositories[0].register_path,
                                         laser_register=repositories[1].register_path)
            self.assertFalse((root / "discovery_output/emma-review").exists())
            review = build_latest_emma_review(root, register=repositories[0].register_path,
                                              laser_register=selected_laser)
            for kind, contract in (("non-laserscan", "TEST_01A"), ("laserscan", "TEST_01B")):
                case = review / kind / "no-findings" / "2023" / "mixed" / contract
                self.assertTrue((case / "mixed.xlsm").is_file())
                self.assertTrue((case / f"{contract}_migration_findings.xlsx").is_file())
            handoff = load_workbook(review / "DIGDB_migration_handoff.xlsx", read_only=True, data_only=True)
            try:
                rows = row_dicts(handoff["File Summary"])
                self.assertEqual([row["Type"] for row in rows], ["Non-LaserScan", "LaserScan", "LaserScan"])
                self.assertEqual(rows[-1]["Source note"], "Review mixed data")
            finally:
                handoff.close()

    def test_emma_uses_standard_output_folders_unless_overridden(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            output = root / "discovery_output"
            registers = {
                "Non-LaserScan": output / "non-laserscan/migration_master_register.xlsx",
                "LaserScan": output / "laserscan/migration_master_register.xlsx",
            }
            legacy = output / "optimized_migration/migration_master_register.xlsx"
            for path in (*registers.values(), legacy):
                path.parent.mkdir(parents=True)
                path.touch()
            registers["Non-LaserScan"].with_name("migration_errors.txt").write_text(
                "Run finished yesterday\nDIGDB run started today", encoding="utf-8",
            )
            self.assertEqual(resolve_emma_registers(root), registers)

            external_register = root / "LaserScan register.xlsx"
            registers["LaserScan"].rename(external_register)
            with self.assertRaises(FileNotFoundError) as missing:
                resolve_emma_registers(root)
            self.assertIn(str(registers["LaserScan"]), str(missing.exception))
            self.assertEqual(resolve_emma_registers(root, laser_output=external_register)["LaserScan"], external_register)
            self.assertEqual(resolve_emma_registers(root, laser_output=output / "empty-laser", require_both=False),
                             {"Non-LaserScan": registers["Non-LaserScan"]})

    def test_emma_handoff_uses_the_available_registers(self) -> None:
        for include_nonlaser, include_laser in ((True, False), (False, True), (True, True)):
            with self.subTest(nonlaser=include_nonlaser, laser=include_laser), tempfile.TemporaryDirectory() as folder:
                root = Path(folder)
                origin = root / "data/2023/Non-LaserScan/mixed.xlsm"
                origin.parent.mkdir(parents=True)
                Workbook().save(origin)
                expected = []
                for present, kind, contract in (
                    (include_nonlaser, "Non-LaserScan", "TEST_01A"),
                    (include_laser, "LaserScan", "TEST_01B"),
                ):
                    if not present:
                        continue
                    register = root / "discovery_output" / kind.lower() / "migration_master_register.xlsx"
                    register.parent.mkdir(parents=True)
                    book = Workbook()
                    book.active.title = "Contract Register"
                    book.active.append(["source_workbook", "contract_id", "status"])
                    book.active.append([str(origin), contract, "PASSED_WITH_REVIEW"])
                    book.save(register)
                    expected.append((kind, contract))
                    if kind == "LaserScan":
                        staged = MigrationRepository(register).staged_laserscan_path
                        staged.parent.mkdir()
                        review = Workbook()
                        review.active.title = "Source and rules"
                        review.active["B2"] = str(root / "unavailable-mixed.xlsb")
                        review.save(staged)
                        kmi = register.parent / "2023" / "2023 KMI LaserScan review candidates.xlsx"
                        kmi.parent.mkdir()
                        review.active["B2"] = str(origin)
                        review.active["B3"] = str(root / "data/2023/Non-LaserScan/companion.xlsm")
                        Workbook().save(review.active["B3"].value)
                        review.save(kmi)

                registers = resolve_emma_registers(root, require_both=False)
                self.assertEqual(list(registers), [kind for kind, _ in expected])
                destination = build_emma_review(root, registers)
                self.assertEqual({path.name for path in destination.iterdir() if path.is_dir()},
                                 {kind.lower() for kind, _ in expected})
                for kind, contract in expected:
                    findings = destination / kind.lower() / "review-items/2023/mixed" / contract
                    self.assertTrue((findings / f"{contract}_migration_findings.xlsx").is_file())
                if include_laser:
                    self.assertEqual(len(list(destination.rglob("2021 LaserScan review candidates.xlsx"))), 1)
                    staged_kmi = next(destination.rglob("2023 KMI LaserScan review candidates.xlsx"))
                    self.assertEqual(staged_kmi.parent.parent.parent.name, "2023")
                    self.assertTrue((staged_kmi.parent / "mixed.xlsm").is_file())
                    self.assertTrue((staged_kmi.parent / "companion.xlsm").is_file())
                handoff = load_workbook(destination / "DIGDB_migration_handoff.xlsx", read_only=True, data_only=True)
                try:
                    self.assertEqual([row["Type"] for row in row_dicts(handoff["File Summary"])],
                                     [kind for kind, _ in expected])
                    self.assertEqual("Manual Review 2023-2025" in handoff.sheetnames, include_nonlaser)
                finally:
                    handoff.close()

    def test_emma_handoff_requires_a_saved_register(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            previous = root / "discovery_output/emma-review/README.txt"
            previous.parent.mkdir(parents=True)
            previous.write_text("Existing handoff", encoding="utf-8")
            with self.assertRaisesRegex(FileNotFoundError, "No saved migration registers"):
                resolve_emma_registers(root, require_both=False)
            self.assertEqual(previous.read_text(encoding="utf-8"), "Existing handoff")

    def test_performance_only_target_cause_is_not_called_consistency_failure(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            audit = Path(folder) / "calculation_audit.xlsx"
            logs = audit.parent / "logs"
            logs.mkdir()
            result = logs / "target_result.json"
            job = {"failure_code": "TARGET_SCHEMA_CONSISTENCY_FAILURE",
                   "migration_route": "TARGET_SCHEMA_CALCULATION_ONLY", "audit_workbook": str(audit)}
            result.write_text(json.dumps({"consistency_issues": []}), encoding="utf-8")
            self.assertEqual(effective_failure_code(job), "PERFORMANCE_OUTPUT_INCOMPLETE")
            result.write_text(json.dumps({"consistency_issues": [{"reason": "Missing ILI"}]}), encoding="utf-8")
            self.assertEqual(effective_failure_code(job), "TARGET_SCHEMA_CONSISTENCY_FAILURE")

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
        for directory in ("data", "data-input"):
            identity = source_identity(rf"C:\project\{directory}\2023\Non LaserScan\example.xlsm")
            self.assertEqual(identity["source_year"], "2023")
            self.assertEqual(identity["source_type"], "Non-LaserScan")
            self.assertEqual(identity["source_file"], "example.xlsm")

    def test_register_can_open_a_source_moved_to_data_input(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            relative = Path("2024/Non-LaserScan/example.xlsx")
            original = root / "data-input" / relative
            original.parent.mkdir(parents=True)
            Workbook().save(original)
            register = root / "migration_master_register.xlsx"
            book = Workbook()
            book.active.title = "Contract Register"
            book.active.append(["source_workbook", "contract_id", "status"])
            book.active.append([str(root / "data" / relative), "TEST_01A", "FAILED_VALIDATION"])
            book.save(register)
            with patch("backend.server.PROJECT_ROOT", root):
                repository = MigrationRepository(register)
                self.assertTrue(repository.job("0")["source_exists"])
                self.assertEqual(repository.job_detail("0")["sourceSheets"], ["Sheet"])

    def test_compact_filename_is_readable_bounded_and_collision_resistant(self) -> None:
        first = compact_filename("453821_CRC_corr_mfl Stage 1 Updated with HydroForm (8 contracts)", "job")
        second = compact_filename("453821_CRC_corr_mfl Stage 1 Updated with HydroForm (9 contracts)", "job")
        self.assertLessEqual(len(first), 36)
        self.assertTrue(first.startswith("453821_CRC"))
        self.assertNotEqual(first, second)

    def test_long_original_folder_keeps_a_distinct_readable_prefix(self) -> None:
        first = bounded_migration_folder_name("Very long original source workbook name A", 24)
        second = bounded_migration_folder_name("Very long original source workbook name B", 24)
        self.assertLessEqual(len(first), 24)
        self.assertTrue(first.startswith("Very long"))
        self.assertNotEqual(first, second)

    def test_outcome_category_is_human_readable(self) -> None:
        self.assertEqual(outcome_category("PASSED"), "No findings")
        self.assertEqual(outcome_category("PASSED_WITH_REVIEW"), "Review items")
        self.assertEqual(outcome_category("FAILED_VALIDATION"), "Validation gaps")
        self.assertEqual(outcome_category("FAILED_TECHNICAL"), "Conversion error")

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

    def test_year_summary_counts_saved_outputs_and_shows_staged_review_separately(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            register = root / "migration_master_register.xlsx"
            review = root / "2021" / "2021 LaserScan review candidates.xlsx"
            review.parent.mkdir()
            output = root / "converted.xlsm"
            Workbook().save(output)
            book = Workbook()
            sheet = book.active
            sheet.title = "Contract Register"
            sheet.append(["source_workbook", "output_workbook", "status", "source_rows", "output_rows"])
            sheet.append([str(root / "data/2022/LaserScan/source.xlsx"), str(output), "FAILED_VALIDATION", 2, 2])
            sheet.append([str(root / "data/2023/LaserScan/held.xlsx"), None, "FAILED_VALIDATION", 0, 0])
            book.save(register)

            book = Workbook()
            book.active.title = "Laser-tagged candidates"
            book.active.append(["Correlation row"])
            book.active.append([16])
            source = book.create_sheet("Source and rules")
            source["B2"] = str(root / "data/2021/Non-LaserScan/mixed.xlsb")
            book.save(review)
            repository = MigrationRepository(register)

            summary = repository.summary(include_staged_review=True)
            self.assertEqual(summary["yearCounts"], {"2022": 1, "2023": 1})
            self.assertEqual(summary["yearSummaries"]["2022"]["outputRows"], 2)
            self.assertEqual(summary["yearSummaries"]["2022"]["convertedOutputs"], 1)
            self.assertEqual(summary["yearSummaries"]["2023"]["convertedOutputs"], 0)
            self.assertEqual(summary["stagedReview"], {"year": "2021", "rows": 1, "sourceFile": "mixed.xlsb"})
            self.assertIsNone(repository.summary()["stagedReview"])

    def test_summary_counts_each_original_once_when_it_produces_saved_outputs(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            register = root / "migration_master_register.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "Contract Register"
            sheet.append(["source_workbook", "output_workbook", "status"])
            for index, (source, status) in enumerate((
                ("data/2021/Non-LaserScan/A/correlation.xlsm", "PASSED"),
                ("data-input/2021/Non-LaserScan/A/correlation.xlsm", "PASSED_WITH_REVIEW"),
                ("data/2021/Non-LaserScan/B/correlation.xlsm", "FAILED_VALIDATION"),
                ("data/2023/Non-LaserScan/A/correlation.xlsm", "PASSED"),
                ("data/2023/Non-LaserScan/held.xlsm", "FAILED_VALIDATION"),
                ("data/2023/Non-LaserScan/skipped.xlsm", "SKIPPED_NOT_CORRELATION_SOURCE"),
                ("data/2023/Non-LaserScan/interrupted.xlsm", "FAILED_TECHNICAL"),
            )):
                output = root / f"output-{index}.xlsm"
                if index not in (4, 5):
                    Workbook().save(output)
                sheet.append([str(root / source), str(output), status])
            book.save(register)

            summary = MigrationRepository(register).summary()
            self.assertEqual(summary["convertedOutputs"], 4)
            self.assertEqual(summary["convertedSources"], 3)
            self.assertEqual(summary["yearSummaries"]["2021"]["convertedSources"], 2)
            self.assertEqual(summary["yearSummaries"]["2023"]["convertedSources"], 1)

    def test_job_findings_csv_includes_missing_alias_and_full_name(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            audit_path = root / "audit.xlsx"
            audit = Workbook()
            mapping = audit.active
            mapping.title = "Column Mapping"
            mapping.append(["target_col", "target_name", "source_name"])
            mapping.append([19, "Feature Associations", None])
            mapping.append([2, "Period (Month & Yr)", "Period (Yr & Qtr)"])
            mapping.append([11, "ILI Received Date", "ILI Receive Date"])
            mapping.append([28, "ID/OD location", "INT/EXT"])
            mapping.append([91, "POI (I)", None])
            evidence = audit.create_sheet("Performance Evidence")
            evidence.append(["target_excel_row", "field", "inputs", "reason"])
            evidence.append([6, "poi_i", "{'R': 'Metal Loss', 'S': None, 'AB': None, 'AO': 'Metal Loss', 'AP': 'Near weld', 'AY': 'External'}",
                             "ID/OD identification input missing; POS selected in-spec result BP missing at certainty 80%"])
            failures = audit.create_sheet("Validation Failures")
            failures.append(["issue_code", "target_row", "target_col", "expected", "actual", "reason"])
            failures.append(["PERFORMANCE_OUTPUT_INCOMPLETE", 6, 91, "calculated", None, "incomplete"])
            comparison = audit.create_sheet("Field Comparison")
            comparison.append(["source_sheet", "source_excel_row", "source_column", "source_header", "target_row", "target_col", "target_header", "old_value", "expected_value", "persisted_value"])
            comparison.append(["Excavation Correlation", 5, None, None, 6, 19, "Feature Associations", None, None, None])
            comparison.append(["Excavation Correlation", 5, 20, "INT/EXT", 6, 28, "ID/OD location", None, None, None])
            comparison.append(["Excavation Correlation", 5, 79, "Main RCA Error", 6, 84, "Main RCA Error", "UNK", "UNK", "UNK"])
            comparison.append(["Excavation Correlation", 5, None, None, 6, 83, "Main RCA Category", None, None, None])
            comparison.append(["Excavation Correlation", 5, 1, "Period (Yr & Qtr)", 6, 2, "Period (Month & Yr)", 2023, datetime(2023, 5, 1), datetime(2023, 5, 1)])
            comparison.append(["Excavation Correlation", 5, 10, "ILI Receive Date", 6, 11, "ILI Received Date", datetime(2023, 5, 1), datetime(2023, 5, 1), datetime(2023, 5, 1)])
            reviews = audit.create_sheet("Review Items")
            reviews.append(["issue_code", "source_sheet", "source_row", "source_column", "target_row", "target_col", "source_value", "reason"])
            reviews.append(["MANUAL_RCA_REQUIRED", "Excavation Correlation", 5, None, 6, 83, None, "RCA pair required"])
            reviews.append(["TEMPLATE_CONSISTENCY_FAILURE", None, None, None, 6, 91, None, "POD/POI/POS must be -1, 0 or 1"])
            reviews.append(["TEMPLATE_CONSISTENCY_FAILURE", None, None, None, 6, 84, None, "RCA category and error required when an initial POD/POI/POS is 0"])
            reviews.append(["TEMPLATE_CONSISTENCY_FAILURE", None, None, None, 6, 74, None, "Reassessed ILI measurement required"])
            reviews.append(["PERIOD_INFERRED_FROM_ILI_RECEIVE_DATE", "Excavation Correlation", 5, 1, 6, 2, 2023, "Period 2023 used ILI Receive Date 2023-05-01 for month/year"])
            audit.save(audit_path)

            register_path = root / "register.xlsx"
            source_path = root / "data" / "2023" / "Non LaserScan" / "example.xlsm"
            source_path.parent.mkdir(parents=True)
            source_book = Workbook()
            source_book.active.title = "Excavation Correlation"
            source_book.save(source_path)
            migrated_path = root / "migrated.xlsm"
            migrated_book = Workbook()
            migrated_book.active.title = "Excavation Correlation"
            migrated_book.save(migrated_path)
            register = Workbook()
            sheet = register.active
            sheet.title = "Contract Register"
            sheet.append(["contract_id", "status", "source_workbook", "audit_workbook", "output_workbook"])
            sheet.append(["TEST_01A", "FAILED_VALIDATION", str(source_path), str(audit_path), str(migrated_path)])
            sheet.append(["TEST_01B", "FAILED_VALIDATION", str(source_path), str(audit_path), str(migrated_path)])
            register.save(register_path)

            repository = MigrationRepository(register_path)
            filename, body = repository.job_findings_csv("0")
            rows = list(csv.DictReader(io.StringIO(body.decode("utf-8-sig"))))
            self.assertEqual(filename, "TEST_01A_migration_findings.csv")
            self.assertEqual(rows[0]["Missing input aliases"], "AB")
            self.assertEqual(rows[0]["Reason"], "ID/OD identification input missing")
            self.assertEqual([item["Reason"] for item in rows if item["Finding code"] == "TEMPLATE_CONSISTENCY_FAILURE"],
                             ["Reassessed ILI measurement required"])
            self.assertEqual(rows[0]["Missing input names"], "ID/OD location")
            self.assertEqual(rows[0]["Original cell(s)"], "Excavation Correlation!T5")
            self.assertEqual(rows[0]["Original row"], "5")
            self.assertEqual(rows[0]["Original column alias"], "T")
            self.assertEqual(rows[0]["Original column name"], "INT/EXT")
            self.assertEqual(performance_related_columns({
                "field": "poi_i", "reason": "Feature input missing or unapproved: AO ILI Defect Type",
            }), [41])
            date_review = next(row for row in rows if row["Finding code"] == "PERIOD_INFERRED_FROM_ILI_RECEIVE_DATE")
            self.assertEqual(date_review["Original cell(s)"], "Excavation Correlation!A5; Excavation Correlation!J5")
            self.assertEqual(date_review["Original value(s)"], "A = 2023; J = 2023-05-01T00:00:00")
            self.assertEqual(date_review["Expected value"], "2023-05-01T00:00:00")
            self.assertEqual(date_review["Actual value"], "2023-05-01T00:00:00")
            self.assertIn("J (original) ILI Receive Date", date_review["Required inputs and values"])
            self.assertIn("at Excavation Correlation!J5", date_review["Reason"])
            rca = next(issue for issue in repository.job_detail("0")["issues"] if issue["issue_code"] == "MANUAL_RCA_REQUIRED")
            self.assertEqual(rca["source_column"], 79)
            self.assertEqual(rca["source_value"], "UNK")
            self.assertEqual(rca["required_inputs"]["CF"], "UNK")

            xlsx_name, xlsx_body = repository.job_findings_xlsx("0")
            self.assertEqual(xlsx_name, "TEST_01A_migration_findings.xlsx")
            handoff = load_workbook(io.BytesIO(xlsx_body), data_only=True)
            self.assertEqual(handoff.sheetnames, ["How to review", "File Summary", "Findings", "Date Fallbacks"])
            self.assertEqual(handoff["Date Fallbacks"].max_row, 2)
            findings = handoff["Findings"]
            headers = {cell.value: cell.column for cell in findings[1]}
            self.assertEqual(len(findings.tables), 0)
            self.assertEqual(findings.auto_filter.ref, findings.dimensions)
            self.assertEqual(findings.cell(2, headers["Original cell(s)"]).value, "Excavation Correlation!T5")
            self.assertEqual(findings.cell(2, headers["Finding code"]).fill.fgColor.rgb, "00FFC7CE")

            emma_root = repository.build_emma_review_tree(root / "emma-review")
            source_folder = emma_root / "non-laserscan" / "validation-gaps" / "2023" / "example"
            contract_folder = source_folder / "TEST_01A"
            self.assertTrue((contract_folder / "example.xlsm").is_file())
            self.assertTrue((contract_folder / "TEST_01A_migration_findings.xlsx").is_file())
            self.assertTrue((contract_folder / "TEST_01A_corr_mfl.xlsm").is_file())
            self.assertTrue((source_folder / "TEST_01B" / "example.xlsm").is_file())
            self.assertTrue((source_folder / "TEST_01B" / "TEST_01B_migration_findings.xlsx").is_file())
            self.assertEqual(list(source_folder.glob("*.xlsm")), [])
            self.assertEqual(list(emma_root.rglob("*.csv")), [])
            self.assertTrue((emma_root / "DIGDB_migration_handoff.xlsx").is_file())

            register = load_workbook(register_path)
            register["Contract Register"]["B3"] = "PASSED"
            register.save(register_path)
            repository = MigrationRepository(register_path)
            repository.build_emma_review_tree(emma_root)
            self.assertFalse((source_folder / "TEST_01B").exists())
            self.assertTrue((emma_root / "non-laserscan" / "no-findings" / "2023" / "example" / "TEST_01B" / "TEST_01B_migration_findings.xlsx").is_file())

    def test_emma_package_keeps_original_and_derived_when_names_collide(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "data" / "2025" / "Non LaserScan" / "TEST_01A_corr_mfl.xlsm"
            source.parent.mkdir(parents=True)
            Workbook().save(source)
            migrated = root / "template_review.xlsm"
            Workbook().save(migrated)
            register = root / "register.xlsx"
            book = Workbook()
            sheet = book.active
            sheet.title = "Contract Register"
            sheet.append(["contract_id", "status", "source_workbook", "output_workbook"])
            sheet.append(["TEST_01A", "PASSED_WITH_REVIEW", str(source), str(migrated)])
            book.save(register)
            package = MigrationRepository(register).build_emma_review_tree(root / "emma-review")
            folder = package / "non-laserscan" / "review-items" / "2025" / "TEST_01A_corr_mfl" / "TEST_01A"
            self.assertTrue((folder / "original__TEST_01A_corr_mfl.xlsm").is_file())
            self.assertTrue((folder / "TEST_01A_corr_mfl.xlsm").is_file())
            self.assertTrue((folder / "TEST_01A_migration_findings.xlsx").is_file())


if __name__ == "__main__":
    unittest.main()
