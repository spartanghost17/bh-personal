"""Exercise the delivered notebook directly, without Excel or hidden kernel state.

Run: .venv/Scripts/python.exe -m unittest discover -s tests -v
"""
import ast
import contextlib
import copy
import importlib
import io
import json
import sys
import tempfile
import unittest
from dataclasses import replace
from datetime import datetime, time
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from digdb.target_schema import RECOMPUTED_COLUMNS, build_target_column_map, unchanged_ili_carryforwards
from digdb.tolerances import format_tolerance_bounds
from digdb.source_paths import source_root
from digdb.progress_tracker import _effective_failure_code, _file_business_state, _finding_summaries, _source_key, _top_target_findings, build_progress_tracker

ROOT = Path(__file__).resolve().parents[1]
DATA_ROOT = source_root(ROOT)
NOTEBOOK = ROOT / 'src/notebook/digdb_discovery_cleansing_and_migration_sizing_v5_85-full-migration.ipynb'


class MigrationRegressionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.notebook = json.loads(NOTEBOOK.read_text(encoding='utf-8'))
        cls.ns = {'__name__': 'migration_regression'}
        with contextlib.redirect_stdout(io.StringIO()):
            for i, cell in enumerate(cls.notebook['cells']):
                source = ''.join(cell['source'])
                if cell['cell_type'] == 'code' and cell.get('id') != 'migration-16':
                    exec(compile(source, f'notebook_cell_{i}', 'exec'), cls.ns)
        cls.authorities = cls.ns['load_authorities']()
        cls.stage = cls.ns['extract_source'](cls.ns['PILOT_SOURCE'], cls.authorities)

    def test_clean_notebook_has_no_shadowing_or_missing_module_import(self):
        names = []
        for cell in self.notebook['cells']:
            source = ''.join(cell['source'])
            if cell['cell_type'] == 'code':
                names.extend(n.name for n in ast.parse(source).body if isinstance(n, ast.FunctionDef))
                self.assertNotIn('from digdb.migration', source)
                self.assertEqual(cell['outputs'], [])
            else:
                self.assertNotIn('\\n', source)
        self.assertEqual(len(names), len(set(names)))

    def test_technical_failure_log_keeps_error_and_traceback(self):
        with tempfile.TemporaryDirectory() as tmp, patch.dict(self.ns, {'OUTPUT_ROOT': Path(tmp)}):
            result = {'status': 'FAILED_TECHNICAL', 'failure_code': 'PERMISSIONERROR',
                      'source_workbook': 'source.xlsm', 'contract_id': '452946_12C',
                      'error': "Permission denied: 'output.xlsm'"}
            self.ns['append_technical_failure'](result, 'PermissionError: output.xlsm')
            log = (Path(tmp) / 'migration_errors.txt').read_text(encoding='utf-8')
            self.assertIn('452946_12C', log)
            self.assertIn('source.xlsm', log)
            self.assertIn('PermissionError: output.xlsm', log)
            self.ns['append_technical_failure']({'status': 'FAILED_VALIDATION', 'error': 'missing width'})
            self.assertEqual((Path(tmp) / 'migration_errors.txt').read_text(encoding='utf-8'), log)

    def test_mapping_review_loader_never_starts_batch(self):
        with tempfile.TemporaryDirectory() as tmp:
            notebook = Path(tmp) / 'small.ipynb'
            notebook.write_text(json.dumps({'cells': [
                {'cell_type': 'code', 'id': 'migration-01', 'source': ['marker = 7']},
                {'cell_type': 'code', 'id': 'migration-16', 'source': ['raise AssertionError("batch started")']},
                {'cell_type': 'code', 'id': 'migration-version-display', 'source': ['print("version")']},
            ]}), encoding='utf-8')
            with patch.object(sys, 'path', [str(ROOT / 'scripts'), *sys.path]):
                review = importlib.import_module('review_unmapped_values')
            with patch.object(review, 'NOTEBOOK', notebook):
                self.assertEqual(review.notebook_namespace()['marker'], 7)

    def test_transient_json_read_lock_is_retried(self):
        from digdb.io_retry import read_json_with_retry
        with patch.object(Path, 'read_text', side_effect=[PermissionError('temporary lock'), '{"ok": true}']) as read:
            with patch('digdb.io_retry.time.sleep'):
                self.assertEqual(read_json_with_retry(Path('handoff.json')), {'ok': True})
        self.assertEqual(read.call_count, 2)

    def test_emma_package_cleanup_error_does_not_hide_completed_package(self):
        from visualisation.backend.server import MigrationRepository
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            staging, destination = root / 'staging', root / 'emma-review'
            staging.mkdir()
            destination.mkdir()
            (staging / 'new.txt').write_text('new', encoding='utf-8')
            (destination / 'old.txt').write_text('old', encoding='utf-8')
            with patch('visualisation.backend.server.shutil.rmtree', side_effect=OSError(145, 'directory not empty')):
                with patch('visualisation.backend.server.time.sleep'):
                    with contextlib.redirect_stdout(io.StringIO()):
                        MigrationRepository._deploy_emma_review_tree(staging, destination)
            self.assertEqual((destination / 'new.txt').read_text(encoding='utf-8'), 'new')

    def test_emma_notebooks_run_with_one_or_both_saved_registers(self):
        notebooks = (ROOT / 'generate_emma_review_package.ipynb',
                     ROOT / 'src/notebook/quick_refresh_new_correlation_and_emma_review.ipynb')
        inspection_types = ('Non-LaserScan', 'LaserScan')
        for available in ((inspection_types[0],), (inspection_types[1],), inspection_types):
            with tempfile.TemporaryDirectory() as folder:
                root = Path(folder)
                project_marker = root / 'visualisation/backend/server.py'
                project_marker.parent.mkdir(parents=True)
                project_marker.touch()
                for kind in inspection_types:
                    output = root / 'discovery_output' / kind.lower()
                    output.mkdir(parents=True)
                    if kind not in available:
                        continue
                    source = root / 'data-input/2023' / kind / 'source.xlsx'
                    source.parent.mkdir(parents=True)
                    Workbook().save(source)
                    book = Workbook()
                    book.active.title = 'Contract Register'
                    book.active.append(['source_workbook', 'contract_id', 'status'])
                    book.active.append([str(source), 'CASE_01', 'PASSED'])
                    book.save(output / 'migration_master_register.xlsx')
                for path in notebooks:
                    with self.subTest(available=available, notebook=path.name):
                        cells = json.loads(path.read_text(encoding='utf-8'))['cells']
                        namespace = {}
                        with (contextlib.chdir(root), contextlib.redirect_stdout(io.StringIO()),
                              patch.object(sys, 'path', sys.path.copy()),
                              patch('digdb.progress_tracker.build_progress_tracker') as tracker,
                              patch('subprocess.run') as verify):
                            for cell in cells:
                                if cell['cell_type'] == 'code':
                                    exec(compile(''.join(cell['source']), str(path), 'exec'), namespace)
                        self.assertEqual(tuple(namespace['registers']), available)
                        handoff = root / 'discovery_output/emma-review'
                        findings = list(handoff.rglob('*_migration_findings.xlsx'))
                        self.assertEqual(len(findings), len(available))
                        self.assertEqual({path.relative_to(handoff).parts[0] for path in findings},
                                         {kind.lower() for kind in available})
                        if path == notebooks[1]:
                            self.assertFalse(namespace['REFRESH_TEMPLATES'])
                            self.assertEqual(tracker.call_count, int('Non-LaserScan' in available))
                            self.assertEqual(verify.call_count, tracker.call_count)

    def test_all_target_columns_have_explicit_treatment(self):
        specs = self.authorities['specs']
        self.assertEqual({s['target_col'] for s in specs}, set(range(2, 96)))
        self.assertTrue(all(s['category'] in {'direct', 'derived', 'macro-populated', 'intentionally blank'} for s in specs))

    def test_existing_target_layout_is_rebuilt_in_current_template_with_lineage(self):
        source = DATA_ROOT / '2024/Non LaserScan/New Correlation/451252_20A_corr_mfl.xlsm'
        stage = self.ns['extract_source'](source, self.authorities)
        target = stage['target_sheets'][0]
        records = target['records']
        plan = self.ns['plan_target_schema'](records, self.authorities)
        self.assertEqual(len(records), 11)
        self.assertEqual(plan['target_rows'], list(range(6, 17)))
        self.assertNotIn((6, 65), plan['writes'])  # Tolerance comes from template VBA.
        self.assertNotIn((6, 90), plan['writes'])  # Performance is recalculated.
        self.assertEqual(plan['writes'][(6, 48)]['value'], '06:15')
        category = next(item for item in plan['audit'] if item['target_row'] == 6 and item['target_col'] == 83)
        self.assertEqual(category['source_column'], records[0].bindings[83])
        self.assertEqual(category['old_value'], 'People ')
        self.assertEqual(category['expected_value'], 'People')
        source_code = ''.join(self.notebook['cells'][15]['source'])
        self.assertIn('plan_target_schema(records, authorities)', source_code)
        self.assertIn('run_excel_job(output, records, plan', source_code)

    def test_existing_target_layout_splits_multiple_contracts(self):
        source = DATA_ROOT / '2025/Non-LaserScan/Kinder Morgan/2025 KMI Performance_corr_mfl.xlsm'
        stage = self.ns['extract_source'](source, self.authorities)
        groups = stage['target_sheets']
        self.assertGreater(len(groups), 1)
        self.assertEqual(sum(len(group['records']) for group in groups),
                         sum(scan['accepted_rows'] for scan in stage['scans']
                             if scan.get('schema') == 'TARGET_CALCULATION_ONLY'))
        self.assertTrue(all({record.contract_id for record in group['records']} ==
                            {group['contract_id']} for group in groups))

    def test_reviewed_performance_uses_only_valid_flags_from_opted_in_sources(self):
        source = DATA_ROOT / '2024/Non LaserScan/New Correlation/451252_20A_corr_mfl.xlsm'
        record = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]['records'][0]
        values = list(record.values)
        for col, value in {90: -1, 91: 0, 92: 1, 93: 'unreviewed', 94: True, 95: None}.items():
            values[record.bindings[col]-1] = value
        record = replace(record, values=tuple(values))
        default = self.ns['plan_target_schema']([record], self.authorities)
        self.assertEqual(default['reviewed_performance'], {})
        with patch.dict(self.ns, {'REVIEWED_SOURCE_PERFORMANCE': {(source.name, record.contract_id)}}):
            plan = self.ns['plan_target_schema']([record], self.authorities)
        reviewed = plan['reviewed_performance']
        self.assertEqual({key: entry['value'] for key, entry in reviewed.items()}, {(6, 90): -1, (6, 91): 0, (6, 92): 1})
        matrix = {6: [None]*95}
        writes, evidence, _ = self.ns['performance_from_matrix'](matrix, 1, reviewed)
        self.assertEqual({w['target_col']: w['value'] for w in writes}, {90: -1, 91: 0, 92: 1})
        self.assertIn('Excavation Correlation!', evidence[2]['reason'])

    def test_configured_source_recalculates_its_known_pre_review_copy(self):
        source = DATA_ROOT / '2025/Non-LaserScan/New correlation/450455_30I_corr_mfl.xlsm'
        record = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]['records'][0]
        values = list(record.values)
        values[record.bindings[92]-1] = 1
        record = replace(record, values=tuple(values))
        known_digest = self.ns['PRE_REVIEW_PERFORMANCE_DIGESTS'][source.name]
        with patch.dict(self.ns, {'file_digest': lambda path: known_digest}):
            previous = self.ns['plan_target_schema']([record], self.authorities)
        self.assertEqual(previous['reviewed_performance'], {})
        self.assertTrue(any(note['issue_code'] == 'PRE_REVIEW_PERFORMANCE_RECALCULATED'
                            for note in previous['operational_notes']))
        with patch.dict(self.ns, {'file_digest': lambda path: 'changed workbook digest'}):
            revised = self.ns['plan_target_schema']([record], self.authorities)
        self.assertEqual(revised['reviewed_performance'][(6, 92)]['value'], 1)

    def test_target_schema_general_format_clock_fraction_feeds_orientation_button(self):
        source = DATA_ROOT / '2024/Non LaserScan/New Correlation/451252_20A_corr_mfl.xlsm'
        record = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]['records'][0]
        values = list(record.values)
        values[record.bindings[48]-1] = 80 / 1440
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6, 48)]['value'], '01:20')
        item = next(item for item in plan['audit'] if item['target_row'] == 6 and item['target_col'] == 48)
        self.assertEqual(item['treatment'], 'EXCEL_TIME_FRACTION_TO_HHMM')
        values[record.bindings[48]-1] = 'NULL'
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertIsNone(plan['writes'][(6, 48)]['value'])
        placeholder = next(item for item in plan['audit'] if item['target_col'] == 48)
        self.assertEqual((placeholder['old_value'], placeholder['treatment']), ('NULL', 'SOURCE_MEASUREMENT_PLACEHOLDER'))

    def test_target_schema_optional_report_note_is_audited_without_business_review(self):
        source = DATA_ROOT / '2024/Non LaserScan/New Correlation/451252_20A_corr_mfl.xlsm'
        record = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]['records'][0]
        values = list(record.values)
        values[record.bindings[12]-1] = 'To be issued'
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertIsNone(plan['writes'][(6, 12)]['value'])
        self.assertTrue(any(note['issue_code'] == 'OPTIONAL_DATE_SOURCE_NOTE'
                            and note['source_value'] == 'To be issued' for note in plan['operational_notes']))
        self.assertFalse(any(item.get('target_col') == 12 for item in plan['reviews']))

    def test_existing_target_measurements_follow_each_source_column_unit(self):
        source = DATA_ROOT / '2024/Non LaserScan/New Correlation/451252_20A_corr_mfl.xlsm'
        record = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]['records'][0]
        values, labels = list(record.values), list(record.unit_labels)
        cases = ((23, 2, '(ft)', 609.6), (29, .2, '(in)', 5.08), (40, 100, '(ft)', 30.48),
                 (45, 5, 'ft/s', 1.524), (47, 10, 'ft', 3.048),
                 (59, .2, '(in)', 5.08))
        for target_col, source_value, unit_label, _ in cases:
            native = record.bindings[target_col]
            values[native-1], labels[native-1] = source_value, unit_label
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values),
                                                      unit_labels=tuple(labels))], self.authorities)
        for target_col, source_value, unit_label, expected in cases:
            self.assertAlmostEqual(plan['writes'][(6, target_col)]['value'], expected)
            item = next(a for a in plan['audit'] if a['target_row'] == 6 and a['target_col'] == target_col)
            self.assertEqual(item['old_value'], source_value)
            self.assertEqual(item['source_unit'], unit_label)
            self.assertEqual(item['treatment'], 'SOURCE_COLUMN_UNIT_CONVERSION')
        self.assertEqual(self.ns['convert_target_schema_measurement'](.3, 23, '(m)')[0], 300)
        with self.assertRaises(self.ns['MigrationFailure']):
            self.ns['convert_target_schema_measurement'](3, 23, 'unspecified feet or metres')

    def test_existing_target_real_feet_column_converts_before_template_write(self):
        source = DATA_ROOT / '2025/Non-LaserScan/New correlation/450455_30I_corr_mfl.xlsm'
        record = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]['records'][0]
        native = record.bindings[40]
        self.assertEqual(record.unit_labels[native-1], '(ft)')
        raw = record.values[native-1]
        self.assertIsInstance(raw, (int, float))
        self.assertNotEqual(raw, 0)
        plan = self.ns['plan_target_schema']([record], self.authorities)
        self.assertAlmostEqual(plan['writes'][(6, 40)]['value'], raw * .3048)
        item = next(a for a in plan['audit'] if a['target_row'] == 6 and a['target_col'] == 40)
        self.assertEqual(item['source_column'], native)
        self.assertEqual(item['old_value'], raw)
        self.assertEqual(item['treatment'], 'SOURCE_COLUMN_UNIT_CONVERSION')

    def test_mislabeled_new_schema_mils_and_inches_are_converted_with_review(self):
        source = DATA_ROOT / '2025/Non-LaserScan/New correlation/451622_20D_corr_mfl.xlsm'
        record = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]['records'][0]
        self.assertIn('mils/inches', self.ns['source_unit_contradiction'](record))
        plan = self.ns['plan_target_schema']([record], self.authorities)
        self.assertAlmostEqual(plan['writes'][(6, 26)]['value'], .309 * 25.4)
        self.assertAlmostEqual(plan['writes'][(6, 29)]['value'], 154 * .0254)
        self.assertAlmostEqual(plan['writes'][(6, 50)]['value'], .312 * 25.4)
        self.assertEqual(plan['inferred_unit_rows'], [6])
        self.assertIn('SOURCE_UNIT_ASSUMPTION_REVIEW_REQUIRED',
                      {item['issue_code'] for item in plan['reviews']})
        self.assertEqual(next(item['treatment'] for item in plan['audit'] if item['target_col'] == 29),
                         'INFERRED_MILS_TO_MM')
        values = list(record.values)
        values[record.bindings[29]-1] = .154
        self.assertIsNone(self.ns['source_unit_contradiction'](replace(record, values=tuple(values))))

    def test_depth_button_result_takes_priority_when_raw_mm_is_available(self):
        source = DATA_ROOT / '2024/Non LaserScan/New Correlation/453187_06A_corr_mfl.xlsm'
        record = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]['records'][0]
        values = list(record.values)
        values[record.bindings[30]-1] = 99
        values[record.bindings[31]-1] = 99
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6, 30)]['value'], 99)
        saved = [None] * 95
        saved[29] = saved[30] = 42.8
        self.ns['reconcile_depth_button_outputs'](plan, {6: saved})
        for col in (30, 31):
            self.assertEqual(plan['writes'][(6, col)]['value'], 42.8)
            audit = next(x for x in plan['audit'] if x['target_row'] == 6 and x['target_col'] == col)
            self.assertEqual(audit['old_value'], 99)
            self.assertEqual(audit['treatment'], 'TEMPLATE_DEPTH_BUTTON')

    def test_existing_target_dates_are_calendar_dates_before_excel_write(self):
        source = DATA_ROOT / '2024/Non LaserScan/Kinder Morgan/KMI 2024 Annual Performance_corr_mfl.xlsm'
        stage = self.ns['extract_source'](source, self.authorities)
        records = next(group['records'] for group in stage['target_sheets']
                       if group['contract_id'] == '451177_06B')
        plan = self.ns['plan_target_schema'](records, self.authorities)
        self.assertEqual(records[0].values[records[0].bindings[13]-1], 45345)
        self.assertEqual(plan['writes'][(6, 13)]['value'], datetime(2024, 2, 23))
        self.assertFalse(any(item['issue_code'] == 'DATE_FORMAT_REVIEW_REQUIRED'
                             for item in plan['reviews']))

    def test_existing_target_uses_approved_selectable_and_rca_pair(self):
        source = DATA_ROOT / '2024/Non LaserScan/New Correlation/453187_06A_corr_mfl.xlsm'
        target = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]
        record = target['records'][0]
        plan = self.ns['plan_target_schema']([record], self.authorities)
        self.assertEqual(record.values[record.bindings[18]-1], 'Metal loss')
        self.assertEqual(plan['writes'][(6, 18)]['value'], 'Metal Loss')
        self.assertEqual(plan['writes'][(6, 41)]['value'], 'Metal Loss')

        source = DATA_ROOT / '2024/Non LaserScan/Kinder Morgan/KMI 2024 Annual Performance_corr_mfl.xlsm'
        groups = self.ns['extract_source'](source, self.authorities)['target_sheets']
        records = next(group['records'] for group in groups if group['contract_id'] == '451614_12D')
        plan = self.ns['plan_target_schema'](records, self.authorities)
        derived = [(6 + offset, record) for offset, record in enumerate(records)
                   if record.values[record.bindings[84]-1] == 'TOL'
                   and record.values[record.bindings[83]-1] in (None, '')]
        self.assertTrue(derived)
        self.assertTrue(all(plan['writes'][(row, 83)]['value'] == 'Measurements' for row, _ in derived))

    def test_emma_453821_08b_location_alias_is_normalized_before_poi(self):
        source = DATA_ROOT / '2025/Non-LaserScan/New correlation/453821_CRC_corr_mfl (Stage 1) _Updated with HydroForm.xlsm'
        groups = self.ns['extract_source'](source, self.authorities)['target_sheets']
        records = next(group['records'] for group in groups if group['contract_id'] == '453821_08B')
        plan = self.ns['plan_target_schema'](records, self.authorities)
        self.assertEqual(records[0].bindings[28], 27)
        self.assertEqual(records[0].values[26], 'EXT')
        self.assertEqual(plan['writes'][(6, 28)]['value'], 'External')
        self.assertEqual(plan['writes'][(9, 28)]['value'], 'Internal')
        audit = next(item for item in plan['audit'] if item['target_row'] == 6 and item['target_col'] == 28)
        self.assertEqual((audit['old_value'], audit['expected_value'], audit['treatment']),
                         ('EXT', 'External', 'TARGET_LOCATION_NORMALISATION'))
        # AI is populated by the Excel control, so use its saved category to
        # exercise the PDF POI rule after the input plan is complete.
        values = [plan['writes'].get((6, col), {}).get('value') for col in range(1, 96)]
        values[34] = 'GC'
        initial, _ = self.ns['evaluate_performance'](values, False, .8)
        reassessed, _ = self.ns['evaluate_performance'](values, True, .8)
        self.assertEqual(initial[1], 1)
        self.assertEqual(reassessed[1], 1)
        values[27] = 'EXT'  # The rule remains safe if an older file bypasses the planner.
        self.assertEqual(self.ns['evaluate_performance'](values, False, .8)[0][1], 1)

    def test_unrecognized_target_location_is_blank_and_traceable(self):
        source = DATA_ROOT / '2025/Non-LaserScan/New correlation/453821_CRC_corr_mfl (Stage 1) _Updated with HydroForm.xlsm'
        groups = self.ns['extract_source'](source, self.authorities)['target_sheets']
        record = next(group['records'][0] for group in groups if group['contract_id'] == '453821_08B')
        values = list(record.values)
        values[record.bindings[28]-1] = 'OUTSIDE-ish'
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertIsNone(plan['writes'][(6, 28)]['value'])
        self.assertTrue(any(item['issue_code'] == 'TARGET_DROPDOWN_REVIEW_REQUIRED'
                            and item['source_column'] == 27 and item['target_col'] == 28
                            for item in plan['reviews']))

    def test_existing_target_approved_feature_codes_use_subclassification_dropdown(self):
        source = DATA_ROOT / '2025/Non-LaserScan/New correlation/453821_CRC_corr_mfl (Stage 1) _Updated with HydroForm.xlsm'
        groups = self.ns['extract_source'](source, self.authorities)['target_sheets']
        record = next(group['records'][0] for group in groups if group['contract_id'] == '453821_08B')
        values = list(record.values)
        values[record.bindings[18]-1] = 'EXT ML'
        values[record.bindings[41]-1] = 'EXT ML'
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6, 18)]['value'], 'Metal Loss')
        self.assertEqual(plan['writes'][(6, 41)]['value'], 'Metal Loss')
        values[record.bindings[18]-1] = 'Unmapped feature'
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertIsNone(plan['writes'][(6, 18)]['value'])
        self.assertTrue(any(item['issue_code'] == 'TARGET_DROPDOWN_REVIEW_REQUIRED'
                            and item['target_col'] == 18 for item in plan['reviews']))

    def test_feature_mapping_applies_nde_and_ili_contexts_without_overwriting_conflicts(self):
        source = DATA_ROOT / '2025/Non-LaserScan/New correlation/453821_CRC_corr_mfl (Stage 1) _Updated with HydroForm.xlsm'
        groups = self.ns['extract_source'](source, self.authorities)['target_sheets']
        record = next(group['records'][0] for group in groups if group['contract_id'] == '453821_08B')
        values = list(record.values)
        for col, value in ((18, 'Dent with Gouge'), (19, None), (41, 'EXT ML w/ DENT'),
                           (42, None), (51, None)):
            values[record.bindings[col]-1] = value
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6, 18)]['value'], 'Dent')
        self.assertEqual(plan['writes'][(6, 19)]['value'], 'Gouging')
        self.assertEqual(plan['writes'][(6, 41)]['value'], 'Metal Loss')
        self.assertEqual(plan['writes'][(6, 42)]['value'], 'Dent')
        self.assertEqual(plan['writes'][(6, 51)]['value'], 'External')
        self.assertFalse(any(x['issue_code'] == 'FEATURE_MAPPING_SOURCE_CONFLICT' and x['target_col'] == 19
                             for x in plan['reviews']))
        values[record.bindings[42]-1] = 'Arc Strike'
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6, 42)]['value'], 'Arc Strike')
        self.assertTrue(any(x['issue_code'] == 'FEATURE_MAPPING_SOURCE_CONFLICT' and x['target_col'] == 42
                            and x['source_value'] == 'Arc Strike' for x in plan['reviews']))
        values[record.bindings[41]-1] = 'INT ML'
        values[record.bindings[51]-1] = 'EXT'
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertTrue(any(x['issue_code'] == 'FEATURE_MAPPING_SOURCE_CONFLICT' and x['target_col'] == 51
                            and x['source_value'] == 'EXT' for x in plan['reviews']))

    def test_existing_target_rca_category_conflict_uses_approved_pair_and_records_source(self):
        source = DATA_ROOT / '2025/Non-LaserScan/New correlation/453821_CRC_corr_mfl (Stage 1) _Updated with HydroForm.xlsm'
        groups = self.ns['extract_source'](source, self.authorities)['target_sheets']
        record = next(group['records'][0] for group in groups if group['contract_id'] == '453821_08B')
        values = list(record.values)
        values[record.bindings[83]-1] = 'People'
        values[record.bindings[84]-1] = 'TOL'
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6, 84)]['value'], 'TOL')
        self.assertEqual(plan['writes'][(6, 83)]['value'], 'Measurements')
        self.assertTrue(any(item['issue_code'] == 'RCA_CATEGORY_CORRECTED_FROM_ERROR'
                            and item['source_value'] == 'People' for item in plan['reviews']))

    def test_existing_target_blank_period_uses_ili_receive_date(self):
        source = DATA_ROOT / '2024/Non LaserScan/New Correlation/451252_20A_corr_mfl.xlsm'
        record = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]['records'][0]
        values = list(record.values)
        values[record.bindings[2]-1] = None
        values[record.bindings[11]-1] = datetime(2024, 4, 19)
        plan = self.ns['plan_target_schema']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6, 2)]['value'], datetime(2024, 4, 1))
        self.assertTrue(any(item['issue_code'] == 'PERIOD_INFERRED_FROM_ILI_RECEIVE_DATE'
                            for item in plan['reviews']))

    def test_kmi_counts_include_both_sheets(self):
        self.assertEqual(sum(map(len, self.stage['contracts'].values())), 86)
        self.assertEqual(len(self.stage['contracts']['452053_30G']), 6)
        self.assertEqual(len(self.stage['contracts']['452055_26B']), 17)
        self.assertEqual({r.source_sheet for r in self.stage['contracts']['452055_26B']},
                         {'Excavation Correlation (ML)', 'Excavation Correlation (DENT)'})

    def test_contextual_mapping_uses_ili_reassessed_dimensions(self):
        record = self.stage['contracts']['452055_26B'][0]
        self.assertEqual(record.bindings[74], 67)
        self.assertEqual(record.bindings[75], 68)
        self.assertEqual(record.bindings[50], 42)
        self.assertEqual(record.bindings[69], 60)
        self.assertEqual(record.bindings[36], 32)

    def test_blank_reassessed_ili_measurements_copy_reported_ili_not_nde(self):
        base = self.stage['contracts']['452055_26B'][0]
        values = list(base.values)
        for col, value in ((54, 45), (59, 120), (60, 40), (71, None), (72, None),
                           (74, None), (75, None), (36, 900), (37, 800)):
            values[base.bindings[col]-1] = value
        record = replace(base, values=tuple(values))
        plan = self.ns['plan_contract']([record], self.authorities)
        for reassessed, reported in ((73,54),(74,59),(75,60)):
            self.assertEqual(plan['writes'][(6,reassessed)]['value'], plan['writes'][(6,reported)]['value'])
            audit = next(item for item in plan['audit'] if item['target_row']==6 and item['target_col']==reassessed)
            self.assertEqual(audit['treatment'], 'ILI_REASSESSED_CARRIED_FORWARD')
            if reassessed in (74, 75):
                self.assertIn('in × 25.4', audit['reason'])
        self.assertFalse(any(item['issue_code']=='REASSESSED_ILI_DIMENSION_MISSING' for item in plan['reviews']))

    def test_existing_schema_ili_carryforward_requires_blank_reassessment(self):
        values = {54: 42.5, 59: 120, 60: 40, 73: None, 74: '', 75: 15}
        self.assertEqual(unchanged_ili_carryforwards(values), {73:(54,42.5),74:(59,120)})
        self.assertEqual(unchanged_ili_carryforwards({54:'invalid',59:None,60:0,73:None,74:None,75:None}), {75:(60,0)})

    def test_both_non_laserscan_planners_carry_forward_only_blank_ili_sides(self):
        legacy = self.stage['contracts']['452055_26B'][0]
        source = DATA_ROOT / '2024/Non LaserScan/New Correlation/451252_20A_corr_mfl.xlsm'
        target = self.ns['extract_source'](source, self.authorities)['target_sheets'][0]['records'][0]
        for planner, record in (('plan_contract', legacy), ('plan_target_schema', target)):
            original, reassessed = record.bindings[51], record.bindings[70]
            for source_value, expected in ((None, 'External'), ('INT', 'Internal'), ('OUTSIDE-ish', None)):
                with self.subTest(planner=planner, reassessed=source_value):
                    values = list(record.values)
                    values[original-1], values[reassessed-1] = 'EXT', source_value
                    plan = self.ns[planner]([replace(record, values=tuple(values))], self.authorities)
                    self.assertEqual(plan['writes'][(6, 51)]['value'], 'External')
                    self.assertEqual(plan['writes'][(6, 70)]['value'], expected)
                    audit = next(item for item in plan['audit'] if item['target_row'] == 6 and item['target_col'] == 70)
                    self.assertEqual(audit['old_value'], source_value)
                    if source_value is None:
                        alias = self.ns['get_column_letter'](original)
                        self.assertEqual(audit['treatment'], 'ILI_REASSESSED_CARRIED_FORWARD')
                        self.assertEqual(audit['source_inputs'], {alias: 'EXT'})
                    else:
                        self.assertNotEqual(audit['treatment'], 'ILI_REASSESSED_CARRIED_FORWARD')

    def test_existing_schema_preserves_supplied_nde_depth_percentages(self):
        self.assertFalse({30, 31} & RECOMPUTED_COLUMNS)
        self.assertTrue({35, 58, 90, 91, 92, 93, 94, 95} <= RECOMPUTED_COLUMNS)
        # This source's raw NDE depth and wall thickness cannot be divided
        # directly; its recorded percentage must be kept as supplied.
        source = DATA_ROOT / '2025/Non-LaserScan/New correlation/451622_20D_corr_mfl.xlsm'
        book = load_workbook(source, read_only=True, data_only=True)
        try:
            sheet = book['Excavation Correlation']
            self.assertEqual((sheet['AB6'].value, sheet['Y6'].value, sheet['AC6'].value),
                             (154, 0.309, 49.8))
            self.assertGreater(sheet['AB6'].value / sheet['Y6'].value * 100, 100)
        finally:
            book.close()

    def test_target_validation_cause_distinguishes_performance_from_consistency(self):
        choose = self.ns['target_validation_cause']
        performance = {'issue_code': 'PERFORMANCE_OUTPUT_INCOMPLETE'}
        consistency = {'issue_code': 'TARGET_SCHEMA_CONSISTENCY_FAILURE'}
        self.assertEqual(choose([performance]), 'PERFORMANCE_OUTPUT_INCOMPLETE')
        self.assertEqual(choose([performance, consistency]), 'TARGET_SCHEMA_CONSISTENCY_FAILURE')

    def test_depth_buttons_warn_when_legacy_source_has_only_percentages(self):
        record = self.stage['contracts']['452055_26B'][0]
        plan = self.ns['plan_contract']([record], self.authorities)
        self.assertIsNone(plan['writes'][(6, 29)]['value'])
        self.assertTrue(any(item['issue_code'] == 'NDE_DEPTH_BUTTON_REQUIRES_MM'
                            and item['target_col'] == 29 for item in plan['operational_notes']))
        self.assertFalse(any(item['issue_code'] == 'NDE_DEPTH_BUTTON_REQUIRES_MM'
                             for item in plan['reviews']))

    def test_template_check_accepts_blank_optional_measurements(self):
        matrix = {6: [None] * 95}
        def set_cell(col, value):
            matrix[6][col-1] = value
        for col, value in ((30, 22.4), (41, 'Metal Loss'), (54, 23.1),
                           (73, 23.1), (74, 40), (75, 12)):
            set_cell(col, value)
        for col in range(90, 96):
            set_cell(col, 1)
        self.assertEqual(self.ns['template_check_issues'](matrix, [6]), [])
        for col in (30, 54, 73, 74, 75):
            set_cell(col, None)
        self.assertEqual(self.ns['template_check_issues'](matrix, [6]), [])
        set_cell(74, -1)
        issues = self.ns['template_check_issues'](matrix, [6])
        self.assertEqual([(item['target_row'], item['target_col']) for item in issues], [(6, 74)])
        set_cell(74, 40)
        set_cell(90, 0)
        self.assertEqual({item['target_col'] for item in self.ns['template_check_issues'](matrix, [6])}, {83, 84})

    def test_template_check_button_runs_checkconsistency(self):
        with ZipFile(self.ns['TEMPLATE_PATH']) as book:
            sheet_xml = book.read('xl/worksheets/sheet4.xml')
            button_xml = book.read('xl/drawings/vmlDrawing2.vml')
        self.assertIn(b'macro="[0]!Sheet1.CheckConsistency"', sheet_xml)
        self.assertIn(b'<x:FmlaMacro>[0]!Sheet1.CheckConsistency</x:FmlaMacro>', button_xml)

    def test_template_check_allows_blank_or_zero_ili_depth_for_reviewed_feature_types(self):
        values = [None] * 95
        for col, value in {30: 22, 54: 0, 74: 40, 75: 12, **dict.fromkeys(range(90, 96), 1)}.items():
            values[col-1] = value
        check = self.ns['template_check_issues']
        for feature in ('nothing_reported', 'Girth Weld Anomaly', 'Metal Loss'):
            for initial, final in ((0, None), (None, 0), (-1, -1)):
                with self.subTest(feature=feature, initial=initial, final=final):
                    values[40], values[53], values[72] = feature, initial, final
                    expected = {54, 73} if initial == -1 else set()
                    if feature == 'Metal Loss' and initial == 0:
                        expected = {54}
                    if feature == 'Metal Loss' and final == 0:
                        expected = {73}
                    self.assertEqual({issue['target_col'] for issue in check({6: values}, [6])}, expected)

    def test_legacy_peak_pof_requires_same_record_and_missing_calculation_inputs(self):
        base = self.stage['contracts']['452055_26B'][0]
        self.assertEqual(base.bindings[35],31)
        values = list(base.values)
        values[30],values[31],values[32] = 'PT',None,None
        record = replace(base,values=tuple(values))
        plan = self.ns['plan_contract']([record],self.authorities)
        self.assertNotIn((6,35),plan['writes'])
        self.assertNotIn('peak_pof_fallbacks',plan)
        values[31],values[32] = 1,2
        self.assertNotIn((6,35), self.ns['plan_contract']([replace(base,values=tuple(values))],self.authorities)['writes'])
        values[30],values[31] = 'Missing Info',None
        self.assertNotIn((6,35), self.ns['plan_contract']([replace(base,values=tuple(values))],self.authorities)['writes'])

    def test_legacy_peak_pof_is_reported_for_confirmation_when_inputs_are_blank(self):
        records,plan,matrix,events = self.validation_fixture()
        values = list(records[0].values)
        values[30],values[31],values[32] = 'GC',None,None
        records[0] = replace(records[0], values=tuple(values))
        plan = self.ns['plan_contract'](records,self.authorities)
        matrix[6][34] = 'Missing Info'
        matrix[6][35] = matrix[6][36] = None
        result = self.ns['validate_output'](matrix,records,plan,events,self.authorities)
        self.assertEqual(result['failures'],[])
        audit = next(a for a in plan['audit'] if a['target_row']==6 and a['target_col']==35)
        self.assertEqual(audit['source_column'],31)
        self.assertEqual(audit['old_value'],'GC')
        self.assertEqual(audit['category'],'macro-populated')
        self.assertEqual(audit['persisted_value'], 'Missing Info')
        review = next(item for item in plan['reviews']
                      if item['target_row'] == 6 and item['issue_code'] == 'NDE_PEAK_POF_SOURCE_REVIEW_REQUIRED')
        self.assertEqual((review['source_column'], review['source_value'], review['target_col']), (31, 'GC', 35))

    def test_differing_source_headers_do_not_shift_context(self):
        record = self.stage['contracts']['452055_26B'][0]
        headers = list(record.headers)
        headers.insert(12, 'Additional source identity')
        bindings = self.ns['source_bindings'](headers, self.authorities['specs'])
        self.assertEqual(bindings[74], 68)
        self.assertEqual(bindings[75], 69)
        self.assertEqual(bindings[50], 43)

    def test_row_specific_values_and_contracts_are_preserved(self):
        base = self.stage['contracts']['452055_26B'][0]
        records = []
        for i in range(3):
            values = list(base.values)
            for col, value in [(42, .25+i*.1), (60, .3+i*.1), (62, 20+i), (63, 40+i), (67, 2+i), (68, 3+i)]:
                values[col-1] = value
            records.append(replace(base, values=tuple(values), source_excel_row=100+i))
        plan = self.ns['plan_contract'](records, self.authorities)
        for i in range(3):
            self.assertAlmostEqual(plan['writes'][(6+i, 50)]['value'], (.25+i*.1)*25.4)
            self.assertAlmostEqual(plan['writes'][(6+i, 69)]['value'], (.3+i*.1)*25.4)
            self.assertEqual(plan['writes'][(6+i, 73)]['value'], 40+i)
            self.assertAlmostEqual(plan['writes'][(6+i, 74)]['value'], (2+i)*25.4)
            self.assertEqual(plan['writes'][(6+i, 9)]['value'], base.contract_id)

    def test_imperial_dimension_lineage_names_the_conversion_and_context(self):
        record = self.stage['contracts']['452055_26B'][0]
        plan = self.ns['plan_contract']([record], self.authorities)
        for target, source in ((36, 32), (37, 33), (59, 50), (60, 51), (74, 67), (75, 68)):
            audit = next(item for item in plan['audit'] if item['target_row'] == 6 and item['target_col'] == target)
            self.assertEqual(audit['source_column'], source)
            self.assertIn('DEFECT', audit['source_header'].upper())
            if audit['old_value'] not in (None, ''):
                self.assertEqual(audit['treatment'], 'IMPERIAL_IN_TO_MM')
                self.assertIn('× 25.4', audit['reason'])
                self.assertAlmostEqual(audit['expected_value'], float(audit['old_value']) * 25.4)

    def test_invalid_measurement_is_left_blank_and_cannot_reach_vba(self):
        base=self.stage['contracts']['452055_26B'][0]
        values=list(base.values);values[41]='-'
        record=replace(base,values=tuple(values))
        plan=self.ns['plan_contract']([record],self.authorities)
        review=next(r for r in plan['reviews'] if r['issue_code']=='NON_NUMERIC_SOURCE_MEASUREMENT')
        self.assertEqual(review['source_column'],42)
        self.assertIsNone(plan['writes'][(6,review['target_col'])]['value'])
        self.assertIn('migrated with target blank',review['reason'])

    def test_unapproved_feature_is_blank_and_never_accepted_as_other(self):
        base=self.stage['contracts']['452055_26B'][0]
        values=list(base.values);values[15]='  unapproved feature  '
        plan=self.ns['plan_contract']([replace(base,values=tuple(values))],self.authorities)
        review=next(r for r in plan['reviews'] if r['issue_code']=='TARGET_DROPDOWN_REVIEW_REQUIRED')
        self.assertEqual(review['target_col'],18)
        self.assertEqual(review['source_value'], '  unapproved feature  ')
        self.assertIsNone(plan['writes'][(6,18)]['value'])

    def test_legacy_feature_mapping_uses_context_and_preserves_unit_conversion(self):
        base = self.stage['contracts']['452055_26B'][0]
        values = list(base.values)
        values[base.bindings[18]-1] = 'External Corrosion'
        values[base.bindings[41]-1] = 'INT ML w/ DENT'
        plan = self.ns['plan_contract']([replace(base, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6, 18)]['value'], 'Metal Loss')
        self.assertEqual(plan['writes'][(6, 41)]['value'], 'Metal Loss')
        self.assertEqual(plan['writes'][(6, 42)]['value'], 'Dent')
        for target in (36, 37, 59, 60):
            audit = next(a for a in plan['audit'] if a['target_row'] == 6 and a['target_col'] == target)
            if audit['old_value'] not in (None, ''):
                self.assertAlmostEqual(plan['writes'][(6, target)]['value'], float(audit['old_value']) * 25.4)

    def test_archived_corrosion_labels_use_approved_feature_mapping(self):
        for value, location in (('EXT CORROSION', 'External'), ('INT CORROSION', 'Internal')):
            with self.subTest(value=value):
                rule = self.ns['feature_components'](value, 'nde', self.authorities)
                self.assertEqual((rule['primary'], rule['location']), ('Metal Loss', location))

    def test_hidden_rows_and_blank_gaps_are_not_dropped(self):
        base = self.stage['contracts']['452055_26B'][0]
        with tempfile.TemporaryDirectory(dir=ROOT) as folder:
            path = Path(folder)/'hidden.xlsx'
            book = Workbook()
            sheet = book.active
            sheet.title = 'Excavation Correlation'
            for col, value in enumerate(base.headers, 1):
                sheet.cell(4, col, value)
            for row in (5, 300):
                for col, value in enumerate(base.values, 1):
                    if value is not None:
                        sheet.cell(row, col, value)
            sheet.row_dimensions[5].hidden = True
            sheet.auto_filter.ref = 'A4:DD300'
            book.save(path)
            book.close()
            stage = self.ns['extract_source'](path, self.authorities)
            self.assertEqual([r.source_excel_row for r in stage['contracts'][base.contract_id]], [5, 300])
            with patch.dict(self.ns, {'INCLUDE_FILTERED_HIDDEN_ROWS': False}):
                stage = self.ns['extract_source'](path, self.authorities)
            self.assertEqual([r.source_excel_row for r in stage['contracts'][base.contract_id]], [300])
            self.assertTrue(any(r['source_row'] == 5 and r['reason'] == 'HIDDEN_OR_FILTERED_ROW_EXCLUDED'
                                for r in stage['rejected']))

    def test_missing_pps_features_are_grouped_across_legacy_tabs(self):
        base = self.stage['contracts']['452055_26B'][0]
        values = list(base.values)
        values[base.bindings[9] - 1] = None
        values[base.bindings[26] - 1] = 0.25
        unit_col = self.ns['one_column'](base.headers, 'Metric or Imperial')
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'Archive.xlsx'
            book = Workbook()
            book.remove(book.active)
            for name, units in (('No Contract Number', None), ('No Contract No.', 'Imperial')):
                sheet = book.create_sheet(name)
                sheet.append(base.headers)
                values[unit_col - 1] = units
                sheet.append(values)
                sheet.cell(3, len(base.headers), 'Summary note')
                if units is None:
                    sheet.cell(4, base.bindings[36], 1.25)
            book.save(path)
            book.close()
            with patch.dict(self.ns, {'infer_source_year': lambda _: 2021}):
                stage = self.ns['extract_source'](path, self.authorities)
        self.assertEqual(list(stage['contracts']), [''])
        records = stage['contracts']['']
        self.assertEqual([(r.source_sheet, r.source_excel_row) for r in records],
                         [('No Contract Number', 2), ('No Contract Number', 4), ('No Contract No.', 2)])
        self.assertEqual([r['reason'] for r in stage['rejected']], ['NO_RECORD_EVIDENCE'] * 2)
        plan = self.ns['plan_contract'](records, self.authorities)
        self.assertIsNone(plan['writes'][6, 9]['value'])
        self.assertIsNone(plan['writes'][7, 9]['value'])
        self.assertIsNone(plan['writes'][8, 9]['value'])
        self.assertIsNone(plan['writes'][6, 26]['value'])
        self.assertIsNone(plan['writes'][7, 36]['value'])
        self.assertAlmostEqual(plan['writes'][8, 26]['value'], 6.35)
        self.assertTrue(any(item['issue_code'] == 'SOURCE_UNIT_REVIEW_REQUIRED'
                            and item['target_col'] == 26 and item['source_value'] == 0.25
                            for item in plan['reviews']))

    def test_unlabelled_legacy_units_can_follow_a_matching_adjacent_dig(self):
        base = self.stage['contracts']['452055_26B'][0]
        unit_col = self.ns['one_column'](base.headers, 'Metric or Imperial')
        values = list(base.values)
        for col, value in {5: 'Client', 6: 'Line A', 7: 'Launch to Receive', 10: 10,
                           13: datetime(2021, 2, 25), 26: 0.563, 38: 1830, 50: 0.562}.items():
            values[base.bindings[col]-1] = value
        values[base.bindings[9]-1] = None
        values[unit_col-1] = None
        blank = replace(base, values=tuple(values), source_excel_row=6, contract_id='')
        values[unit_col-1] = 'Imperial'
        imperial = replace(blank, values=tuple(values), source_excel_row=5)
        plan = self.ns['plan_contract']([blank, imperial], self.authorities)
        self.assertAlmostEqual(plan['writes'][6, 26]['value'], 14.3002)
        note = next(item for item in plan['reviews'] if item['issue_code'] == 'SOURCE_UNIT_INFERRED_FROM_SAME_DIG')
        unit_address = self.ns['get_column_letter'](unit_col) + '5'
        self.assertIn(f'{blank.source_sheet}!{unit_address}', note['reason'])
        self.assertIsNone(plan['writes'][6, 9]['value'])

        values[unit_col-1] = 'Metric'
        metric = replace(blank, values=tuple(values), source_excel_row=7)
        ambiguous = self.ns['plan_contract']([blank, imperial, metric], self.authorities)
        self.assertIsNone(ambiguous['writes'][6, 26]['value'])

    def test_hidden_row_control_changes_checkpoint_fingerprint(self):
        included = self.ns['fingerprint'](self.ns['PILOT_SOURCE'])
        with patch.dict(self.ns, {'INCLUDE_FILTERED_HIDDEN_ROWS': False}):
            excluded = self.ns['fingerprint'](self.ns['PILOT_SOURCE'])
        self.assertNotEqual(included, excluded)

    def test_new_schema_skips_legacy_resolution(self):
        stage = self.ns['extract_source'](self.ns['TEMPLATE_PATH'], self.authorities)
        self.assertEqual(stage['contracts'], {})
        self.assertEqual(stage['skipped'], ['Excavation Correlation'])
        self.assertEqual(len(stage['target_sheets']), 1)
        target = stage['target_sheets'][0]
        self.assertEqual(target['bindings'][90], 90)
        self.assertEqual(target['bindings'][95], 95)

    def test_historical_target_headers_bind_initial_and_reassessed_by_occurrence(self):
        specs = [
            {'target_col': 50, 'target_name': 'Nominal Wall Thickness (I)'},
            {'target_col': 51, 'target_name': 'INT/EXT (I)'},
            {'target_col': 69, 'target_name': 'Nominal Wall Thickness'},
            {'target_col': 70, 'target_name': 'INT/EXT'},
            {'target_col': 90, 'target_name': 'POD (I)'},
            {'target_col': 91, 'target_name': 'POI (I)'},
            {'target_col': 92, 'target_name': 'POS (I)'},
            {'target_col': 93, 'target_name': 'POD'},
            {'target_col': 94, 'target_name': 'POI'},
            {'target_col': 95, 'target_name': 'POS'},
        ]
        headers = ['Nominal Wall Thickness', 'INT/EXT', 'Nominal Wall Thickness', 'INT/EXT',
                   'POD', 'POI', 'POS', 'POD', 'POI', 'POS']
        bindings = build_target_column_map(headers, specs)
        self.assertEqual(bindings, {50: 1, 51: 2, 69: 3, 70: 4,
                                    90: 5, 91: 6, 92: 7, 93: 8, 94: 9, 95: 10})

    def test_findspec_display_matches_template_one_decimal_precision(self):
        worker_source = (ROOT / 'src/digdb/target_schema.py').read_text(encoding='utf-8')
        self.assertEqual(format_tolerance_bounds(-11.7, 11.7), '±-11.7')
        self.assertEqual(format_tolerance_bounds(-11.7, 16.2), '-11.7 / +16.2')
        self.assertIn('format_tolerance_bounds(lower, upper)', worker_source)
        self.assertIn('technology if kind == "Deformation" else specification', worker_source)
        notebook_source = NOTEBOOK.read_text(encoding='utf-8')
        self.assertIn('format_tolerance_bounds(lower, upper)', notebook_source)
        self.assertIn("tech if category == 'Deformation' else spec", notebook_source)
        self.assertTrue(self.ns['valid_macro']('±-11.7', 65))
        self.assertTrue(self.ns['valid_macro']('-11.7 / +16.2', 67))

    def test_header_ambiguity_fails_instead_of_choosing_first(self):
        record = self.stage['contracts']['452055_26B'][0]
        headers = list(record.headers)
        headers[0] = headers[1]
        with self.assertRaises(self.ns['MigrationFailure']):
            self.ns['source_bindings'](headers, self.authorities['specs'])

    def test_exact_nothing_found_after_taxonomy(self):
        for value in ['NOTHING FOUND', 'nothing found', 'Nothing Found', 'nOtHiNg FoUnD']:
            for field in ('nde_feature_type', 'ili_defect_type'):
                result = self.ns['transform_value'](field, value, field, {}, {'nothing found': 'NOTHING FOUND'})
                self.assertEqual(result[0], 'Nothing Found')

    def test_rca_aliases_resolve_exact_pairs(self):
        for raw in ['FN - A.Spec', 'FN A.SPEC', 'FP (ID/OD)', 'REBOUND/REROUND',
                    'FP - ILI>=10 (Fitting mis-classified as ML)', 'MOR - A.SPEC']:
            pair = self.ns['rca_pair'](raw, self.authorities['rca'])
            self.assertIn(pair, self.authorities['rca'].values())
        with self.assertRaises(self.ns['MigrationFailure']):
            self.ns['rca_pair']('unapproved novel error', self.authorities['rca'])

    def test_rca_thresholds_do_not_collapse_during_normalization(self):
        self.assertNotEqual(self.ns['rca_key']('FP - ILI<10'),self.ns['rca_key']('FP - ILI>=10'))
        self.assertEqual(self.ns['rca_pair']('FP - ILI<10',self.authorities['rca'])[0],'FP - ILI<10')
        with self.assertRaises(self.ns['MigrationFailure']):
            self.ns['rca_pair']('FP - ILI>=10',self.authorities['rca'])

    def test_com_time_and_date_serialization(self):
        serialise = self.ns['serialise_com_value']
        self.assertEqual(serialise(time(7, 45)), '07:45')
        from openpyxl.utils.datetime import from_excel
        for value in [datetime(2021, 8, 19), datetime(2023, 10, 18), datetime(2023, 12, 1)]:
            self.assertEqual(from_excel(serialise(value)), value)
        self.assertNotIsInstance(serialise(time(7, 45)), time)

    def test_misformatted_decimal_orientation_is_recovered(self):
        from openpyxl.utils.datetime import from_excel
        result=self.ns['transform_value']('ili_orientation',from_excel(4.4),'ILI Cluster Orientation',{}, {})
        self.assertEqual(result[0],'04:24')
        self.assertIsNone(self.ns['transform_value']('ili_orientation', 'NULL', 'ILI Cluster Orientation', {}, {})[0])
        self.assertEqual(self.ns['transform_value']('period',2023,'Period',{}, {})[:2],
                         (datetime(2023,1,1),'YEAR_ONLY_PERIOD_JANUARY'))

    def test_historical_period_column_is_bound_before_fallback(self):
        source = DATA_ROOT / '2024/Non LaserScan/Kinder Morgan/KMI 2024 Annual Performance_corr_mfl.xlsm'
        groups = self.ns['extract_source'](source, self.authorities)['target_sheets']
        record = next(record for group in groups for record in group['records'] if record.source_excel_row == 533)
        self.assertEqual(record.bindings[2], 1)
        plan = self.ns['plan_target_schema']([record], self.authorities)
        self.assertEqual(plan['writes'][(6, 2)]['value'], datetime(2024, 1, 1))
        self.assertEqual(plan['writes'][(6, 8)]['value'], 'MFL4')
        self.assertFalse(any(item['issue_code'] == 'PERIOD_INFERRED_FROM_ILI_RECEIVE_DATE' for item in plan['reviews']))
        record = next(record for group in groups for record in group['records'] if record.source_excel_row == 430)
        plan = self.ns['plan_target_schema']([record], self.authorities)
        self.assertEqual(plan['writes'][(6, 2)]['value'], datetime(2024, 4, 1))
        self.assertTrue(any(item['issue_code'] == 'PERIOD_ANNOTATION_IGNORED' for item in plan['reviews']))

    def test_combined_rca_uses_primary_category_and_secondary_code(self):
        record = self.stage['contracts']['452055_26B'][0]
        values = list(record.values)
        values[record.bindings[84]-1] = 'MECH - LOC'
        plan = self.ns['plan_contract']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual([plan['writes'][(6, col)]['value'] for col in (83, 84, 85)],
                         ['Enviroment', 'MECH', 'LOC'])
        secondary = next(item for item in plan['audit'] if item['target_col'] == 85)
        self.assertEqual((secondary['source_column'], secondary['old_value']),
                         (record.bindings[84], 'MECH - LOC'))
        self.assertFalse(any(item['issue_code'] == 'RCA_DECOMPOSED_FROM_SOURCE' for item in plan['reviews']))
        values[record.bindings[84]-1] = 'UNK NDE (Growth)'
        plan = self.ns['plan_contract']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual([plan['writes'][(6, col)]['value'] for col in (84, 85)], ['UNK NDE', 'GROWTH'])
        self.assertFalse(any(item['issue_code'] == 'RCA_DECOMPOSED_FROM_SOURCE' for item in plan['reviews']))
        values[record.bindings[84]-1] = 'FN - B. SPEC - LOC'
        plan = self.ns['plan_contract']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual([plan['writes'][(6, col)]['value'] for col in (84, 85)], ['FN - B. SPEC', 'LOC'])
        self.assertTrue(any(item['issue_code'] == 'RCA_DECOMPOSED_FROM_SOURCE' for item in plan['reviews']))
        values[record.bindings[84]-1] = 'FP - ILI>=10 (ML falsely reported in dent)'
        plan = self.ns['plan_contract']([replace(record, values=tuple(values))], self.authorities)
        self.assertIsNone(plan['writes'][(6, 84)]['value'])
        self.assertTrue(any(item['issue_code'] == 'RCA_MAPPING_REVIEW_REQUIRED' for item in plan['reviews']))

    def test_approved_quarters_map_to_start_months(self):
        for quarter,month in [(1,1),(2,4),(3,7),(4,10)]:
            for value in (f'2023 Q{quarter}',f'Q{quarter} 2023',f'2023-Q{quarter}',
                          f'2023 Quarter {quarter}',f'q{quarter} 2023',
                          f'Qtr.{quarter}_2023',f'2023_Quater_{quarter}'):
                self.assertEqual(self.ns['parse_period'](value),datetime(2023,month,1))
        base=self.stage['contracts']['452055_26B'][:1]
        plan=self.ns['plan_contract'](base,self.authorities)
        self.assertEqual(plan['writes'][(6,2)]['value'],datetime(2023,10,1))
        self.assertFalse(any(r['issue_code']=='PERIOD_AUTHORITY_CONFLICT' for r in plan['reviews']))

    def test_quarter_with_nondate_annotation_is_mapped_and_reviewable(self):
        value = 'Q4_2024 (Ruled out JM - Dec19)'
        self.assertEqual(self.ns['parse_period'](value), datetime(2024, 10, 1))
        self.assertEqual(self.ns['transform_value']('period', value, 'Period', {}, {})[1],
                         'PERIOD_ANNOTATION_IGNORED')
        record = self.stage['contracts']['452055_26B'][0]
        values = list(record.values)
        values[record.bindings[2]-1] = value
        plan = self.ns['plan_contract']([replace(record, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6, 2)]['value'], datetime(2024, 10, 1))
        self.assertTrue(any(item['issue_code'] == 'PERIOD_ANNOTATION_IGNORED'
                            and item['source_value'] == value for item in plan['reviews']))
        with self.assertRaises(self.ns['MigrationFailure']):
            self.ns['parse_period']('Q4_2024 (Q1_2025)')

    def test_mfl4_auto_pod_band_follows_section_heading_when_row_label_conflicts(self):
        specs = [item for item in self.ns['load_pod_specs']()
                 if item['section'] == 'MFL4 AUTO Specs 6-30 in']
        self.assertTrue(specs)
        self.assertTrue(all(item['band'] == (6, 30) and item['band_label_conflict']
                            and item['band_override_applied'] for item in specs))
        shr_plus = [item for item in self.ns['load_pod_specs']()
                    if item['section'] == 'MFL SHR+ MANUAL Specs 6-56 in']
        self.assertGreater(len({item['band'] for item in shr_plus}), 1)
        self.assertFalse(any(item['band_label_conflict'] for item in shr_plus))
        vectra_hd = [item for item in self.ns['load_pod_specs']()
                     if item['section'] == 'VECTRA HD MANUAL Specs 6-48 in']
        self.assertTrue(all(item['band'] == (6, 56) and not item['band_override_applied']
                            for item in vectra_hd))
        values = [None] * 95
        for col, value in {8: 'MFL4', 10: 6.625, 17: 'Seamless', 18: 'Metal Loss',
                           31: 20, 35: 'PT', 52: 'MFL - HR', 53: 'Auto'}.items():
            values[col-1] = value
        self.assertEqual(self.ns['minimum_depth'](values, 20, 'ML'), 13)
        self.assertIsNone(self.ns['spec_band_review'](values))
        values[9] = 20
        self.assertIsNone(self.ns['spec_band_review'](values))
        values[9] = 36
        self.assertIsNone(self.ns['spec_band_review'](values))
        self.assertIsNone(self.ns['minimum_depth'](values, 20, 'ML'))

    def test_year_only_uses_reviewable_january_and_blank_uses_ili_receive_month(self):
        fallback=datetime(2024,3,29)
        self.assertEqual(self.ns['parse_period'](2023,fallback),datetime(2023,1,1))
        self.assertEqual(self.ns['parse_period'](None,'2021-11-29'),datetime(2021,11,1))
        transformed=self.ns['transform_value']('period',2023,'Period',{}, {}, period_fallback=fallback)
        self.assertEqual(transformed[0],datetime(2023,1,1))
        self.assertEqual(transformed[1],'YEAR_ONLY_PERIOD_JANUARY')

        base = self.stage['contracts']['452055_26B'][0]
        values = list(base.values)
        values[base.bindings[2]-1] = 2023
        values[base.bindings[11]-1] = datetime(2024, 2, 10)
        values[base.bindings[12]-1] = datetime(2024, 7, 10)
        plan = self.ns['plan_contract']([replace(base, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6,2)]['value'], datetime(2023,1,1))
        review = next(r for r in plan['reviews'] if r['issue_code']=='PERIOD_YEAR_ONLY_ASSUMED_JANUARY')
        self.assertIn('January', review['reason'])
        values[base.bindings[2]-1] = None
        plan = self.ns['plan_contract']([replace(base, values=tuple(values))], self.authorities)
        self.assertEqual(plan['writes'][(6,2)]['value'], datetime(2024,2,1))
        self.assertTrue(any(r['issue_code']=='PERIOD_INFERRED_FROM_ILI_RECEIVE_DATE' for r in plan['reviews']))

    def test_ambiguous_periods_are_flagged_and_dates_preserved(self):
        for value in ('2023 Q1 / 2024 Q2','2023 Q5','not a date','01/02/2023',None):
            with self.assertRaises(self.ns['MigrationFailure']):self.ns['parse_period'](value)
        self.assertEqual(self.ns['parse_period']('10-2023'),datetime(2023,10,1))
        self.assertEqual(self.ns['parse_period']('2025 March'),datetime(2025,3,1))
        self.assertEqual(self.ns['parse_period']('2025-Apr'),datetime(2025,4,1))
        self.assertEqual(self.ns['parse_period']('2023-10-18'),datetime(2023,10,18))
        self.assertEqual(self.ns['parse_period'](datetime(2023,10,18)),datetime(2023,10,18))

    def test_report_dates_never_depend_on_excel_locale_or_year_cutoff(self):
        self.assertEqual(self.ns['transform_value']('nde_report_date',None,'NDE Report Date',{}, {})[0], None)
        self.assertEqual(self.ns['transform_value']('ili_report_date',None,'ILI Report Date',{}, {})[0], None)
        optional = self.ns['transform_value']('ili_report_date', 'No info in oracle', 'ILI Report Date', {}, {})
        self.assertEqual(optional[:2], (None, 'OPTIONAL_DATE_SOURCE_NOTE'))
        base = self.stage['contracts']['452055_26B'][0]
        headers = list(base.headers)
        headers[base.bindings[13]-1] = ''
        self.assertNotIn(13, self.ns['source_bindings'](headers, self.authorities['specs']))
        headers = list(base.headers)
        headers[base.bindings[12]-1] = ''
        self.assertNotIn(12, self.ns['source_bindings'](headers, self.authorities['specs']))
        self.assertFalse(next(spec for spec in self.authorities['specs'] if spec['target_col'] == 12)['required'])
        values = list(base.values)
        values[base.bindings[12]-1] = None
        plan = self.ns['plan_contract']([replace(base, values=tuple(values))], self.authorities)
        self.assertIsNone(plan['writes'][(6, 12)]['value'])
        self.assertFalse(any(item.get('target_col') == 12 for item in plan['reviews']))
        for value in ('6/30/22','01/02/2023','01.02.2023','7 to 9 March 2016','not a date'):
            with self.assertRaises(self.ns['MigrationFailure']):
                self.ns['transform_value']('nde_report_date',value,'NDE Report Date',{}, {})
        for value in ('6/30/2022','30/6/2022','2022-06-30','2022/06/30','30-Jun-2022'):
            self.assertEqual(self.ns['transform_value']('nde_report_date',value,'NDE Report Date',{}, {})[0],datetime(2022,6,30))
        for value, expected in (('03 March 2018', datetime(2018, 3, 3)),
                                ('11.11.2020', datetime(2020, 11, 11)),
                                ('May-14-2012', datetime(2012, 5, 14)),
                                ('March/22/2023', datetime(2023, 3, 22)),
                                ('Jan/19/2024', datetime(2024, 1, 19)),
                                ("'August 5, 2020 9:23 AM", datetime(2020, 8, 5, 9, 23))):
            self.assertEqual(self.ns['parse_explicit_date'](value), expected)

    def test_numeric_validation_preserves_sign_and_decimal(self):
        self.assertFalse(self.ns['same_value'](-1, 1))
        self.assertFalse(self.ns['same_value'](1.2, 12))
        self.assertFalse(self.ns['same_value'](True, 1))
        self.assertTrue(self.ns['same_value'](6.35, .25*25.4))

    def feature_row(self, **overrides):
        row = [None]*95
        for c, value in {5:'Kinder Morgan',8:'MFL3',10:26,17:'Seamless',18:'Metal Loss',28:'External',
                         30:40,31:40,35:'GC',36:20,37:20,41:'Metal Loss',51:'External',
                         52:'MFL - HR',53:'Manual',66:1,68:1,70:'External',81:1,82:1}.items():
            row[c-1] = value
        for c, value in overrides.items():
            row[int(c)-1] = value
        return row

    def test_pdf_detection_threshold_and_poi_rules(self):
        row = self.feature_row()
        result, evidence = self.ns['evaluate_performance'](row, False, .8)
        self.assertEqual(result, (1,1,1))
        self.assertEqual(evidence['d_min'], 9)
        row[29] = 8
        self.assertEqual(self.ns['evaluate_performance'](row, False, .8)[0], (-1,-1,-1))
        row[29], row[34] = 40, 'PH'
        self.assertEqual(self.ns['evaluate_performance'](row, False, .8)[0], (-1,-1,-1))

    def test_missing_sizing_is_not_guessed(self):
        row = self.feature_row()
        row[67] = None
        self.assertEqual(self.ns['evaluate_performance'](row, False, .8)[0], (1,1,None))
        row[34] = None
        self.assertIn(None, self.ns['evaluate_performance'](row, False, .8)[0])

    def test_performance_evidence_reports_only_that_cells_blocker(self):
        row = self.feature_row()
        row[27] = None
        row[81] = None
        _, evidence, _ = self.ns['performance_from_matrix']({6: row}, 1)
        by_field = {item['field']: item for item in evidence}
        self.assertEqual(by_field['pod']['value'], 1)
        self.assertEqual(by_field['pod']['reason'], '')
        self.assertEqual(by_field['poi']['reason'], 'ID/OD identification input missing')
        self.assertIn('POS selected in-spec result CD missing at certainty 80%', by_field['pos']['reason'])
        self.assertIn('BU ILI depth is unavailable', by_field['pos']['reason'])
        self.assertIn('BU', by_field['pos']['inputs'])

    def test_geometry_threshold_gap_does_not_ask_for_metal_loss_resolution(self):
        row = self.feature_row()
        row[7], row[9], row[17], row[40], row[51] = 'MFL4', 8.8, 'Dent', 'Dent', None
        result, evidence = self.ns['evaluate_performance'](row, False, .8)
        self.assertEqual(result, (None, None, None))
        self.assertIn("Geometry Specs threshold for H 'MFL4', J 8.8 in", evidence['reasons']['pod'])
        self.assertNotIn('AZ', evidence['reasons']['pod'])
        self.assertIn('POS depends on unresolved POD', evidence['reasons']['pos'])

    def test_geometry_uses_nominal_lookup_size_for_documented_outside_diameters(self):
        for feature in ('Dent', 'Ovality'):
            for outside, nominal in ((6.625, 6), (8.625, 8), (10.75, 10), (12.75, 12)):
                with self.subTest(feature=feature, outside=outside):
                    row = self.feature_row()
                    row[7], row[9], row[17], row[40], row[51] = 'MFL4', outside, feature, feature, None
                    result, evidence = self.ns['evaluate_performance'](row, False, .8)
                    self.assertEqual(evidence['spec_inputs']['diameter'], outside)
                    self.assertEqual(evidence['spec_inputs']['lookup_diameter'], nominal)
                    row[9] = nominal
                    expected, nominal_evidence = self.ns['evaluate_performance'](row, False, .8)
                    self.assertEqual(result, expected)
                    self.assertEqual(evidence['d_min'], nominal_evidence['d_min'])
                    self.assertIsNotNone(evidence['d_min'])

    def test_smless_is_a_selectable_seamless_pipe_type(self):
        transform = self.ns['transform_value']
        result = transform('pipe_type', 'SMLess', 'Pipe Type', self.authorities['review'],
                           self.authorities['taxonomy'])
        self.assertEqual(result[:2], ('Seamless', 'APPROVED_NORMALISATION'))
        self.assertIn(result[0], self.authorities['dropdown_values'][17])

    def test_missing_peak_pof_explains_upstream_dimensions_and_wall(self):
        row = self.feature_row()
        row[34] = 'Missing Info'
        row[35] = None
        row[36] = 7
        row[25] = None
        _, evidence = self.ns['evaluate_performance'](row, False, .8)
        self.assertIn('AI NDE Peak POF category', evidence['reason'])
        self.assertIn('AJ NDE Peak Length', evidence['reason'])
        self.assertIn('Z Actual Wall Thickness', evidence['reason'])
        self.assertNotIn('AK NDE Peak Width', evidence['reason'])

    def test_missing_feature_or_unknown_idod_does_not_invent_poi(self):
        row = self.feature_row()
        row[17] = None
        self.assertEqual(self.ns['evaluate_performance'](row, False, .8)[0], (None, None, None))
        row = self.feature_row()
        row[27] = 'unrecognised location'
        self.assertEqual(self.ns['evaluate_performance'](row, False, .8)[0][1], None)

    def test_missing_feature_type_only_blocks_results_that_depend_on_it(self):
        evaluate = self.ns['evaluate_performance']
        row = self.feature_row()
        row[17], row[40] = 'Pipe Body Crack', None
        self.assertEqual(evaluate(row, False, .8)[0], (-1, -1, -1))
        row[17] = 'Mill Anomaly'
        result, evidence = evaluate(row, False, .8)
        self.assertEqual(result, (-1, None, -1))
        self.assertIn('AO ILI Defect Type', evidence['reasons']['poi'])
        row[17] = 'Nothing Found'
        self.assertEqual(evaluate(row, False, .8)[0], (None, None, None))
        row[17], row[40] = None, 'nothing_reported'
        self.assertEqual(evaluate(row, False, .8)[0], (None, -1, -1))
        row[83] = 'FN - B. SPEC'
        self.assertEqual(evaluate(row, True, .8)[0], (-1, -1, -1))

    def test_known_below_spec_depth_does_not_require_both_peak_dimensions(self):
        row = self.feature_row()
        row[29], row[35], row[51] = 4, None, 'MFL - SHR+'
        with patch.dict(self.ns, {'minimum_depth': lambda values, depth, group: 5}):
            evaluate = self.ns['evaluate_performance']
            self.assertEqual(evaluate(row, False, .8)[0], (-1, -1, -1))
            row[40] = None
            self.assertEqual(evaluate(row, False, .8)[0], (-1, -1, -1))
            row[29] = 6
            self.assertEqual(evaluate(row, False, .8)[0], (None, None, None))

    def test_missing_reassessed_side_shows_available_reported_side(self):
        row = self.feature_row()
        row[69] = None
        result, evidence = self.ns['evaluate_performance'](row, True, .8)
        self.assertEqual(result, (1, None, 1))
        self.assertIn('Reported ILI side AY is External', evidence['reasons']['poi'])

    def test_genuine_poi_location_mismatch_is_explained(self):
        row = self.feature_row()
        row[27] = 'Internal'
        initial, evidence = self.ns['evaluate_performance'](row, False, .8)
        self.assertEqual(initial[1], 0)
        self.assertIn('AB/AY ID/OD differ', evidence['poi_reason'])
        row[27] = 'External'
        row[69] = 'Internal'
        reassessed, evidence = self.ns['evaluate_performance'](row, True, .8)
        self.assertEqual(reassessed[1], 0)
        self.assertIn('AB/BR ID/OD differ', evidence['poi_reason'])

    def test_backend_certainty_is_always_80_percent(self):
        row = self.feature_row()
        self.assertEqual(self.ns['certainty_for_matrix']({6:row}), .8)
        second = list(row)
        second[4], second[51] = 'Other client', 'MFL - SHR'
        self.assertEqual(self.ns['certainty_for_matrix']({6:second}), .8)
        self.assertEqual(self.ns['certainty_for_matrix']({6:row,7:second}), .8)

    def test_spec_type_mapping_includes_blank_backend_default(self):
        transform = self.ns['transform_value']
        for raw, expected in [(None, 'MFL - SHR'), ('', 'MFL - SHR'), ('MFL', 'MFL - SHR'),
                              ('MLF', 'MFL - SHR'), ('HR', 'MFL - HR'), ('SHR', 'MFL - SHR+')]:
            self.assertEqual(transform('spec_type', raw, 'Spec Type', self.authorities['review'],
                                       self.authorities['taxonomy'])[0], expected)

    def test_rca_uses_additive_cleansing_authority(self):
        for raw, expected in [('NDE', 'UNK NDE'), ('FP - ILI >=10%', 'FP - ILI>=10 (UNK)'),
                              ('FP (50<=POI<=90)', 'FP (50<=DENT POI<=90)'),
                              ('FP - ILI<10 (UNK NDE)', 'FP - ILI<10')]:
            self.assertEqual(self.ns['rca_pair'](raw, self.authorities['rca'], self.authorities['review'])[0], expected)

    def test_other_and_false_positive_rules(self):
        row = self.feature_row()
        row[18] = 'Dent'
        self.assertEqual(self.ns['evaluate_performance'](row, False, .8)[0][0], -1)
        row[17], row[18] = 'Nothing Found', None
        self.assertEqual(self.ns['evaluate_performance'](row, False, .8)[0], (-1,0,-1))

    def test_reassessed_overrides_never_change_initial(self):
        row = self.feature_row()
        row[83] = 'MOR - B. SPEC'
        self.assertEqual(self.ns['evaluate_performance'](row, False, .8)[0], (1,1,1))
        self.assertEqual(self.ns['evaluate_performance'](row, True, .8)[0], (-1,-1,-1))

    def test_incomplete_is_never_classified_as_com_failure(self):
        self.assertEqual(self.ns['classify_exception'](RuntimeError('Incomplete POD/POI/POS output')),
                         ('FAILED_VALIDATION','PERFORMANCE_OUTPUT_INCOMPLETE'))

    def test_manual_rca_review_carries_source_and_rule_inputs(self):
        records, plan, matrix, events = self.validation_fixture()
        matrix[6][89] = 0
        matrix[6][82] = matrix[6][83] = None
        self.ns['validate_output'](matrix, records, plan, events, self.authorities)
        review = next(item for item in plan['reviews']
                      if item['issue_code'] == 'MANUAL_RCA_REQUIRED' and item['target_row'] == 6)
        self.assertEqual(review['source_column'], records[0].bindings[84])
        self.assertEqual(review['required_inputs']['CL POD (I)'], 0)
        self.assertIn('exact approved', review['reason'])

    def test_rca_validation_retains_source_category_where_template_has_no_category(self):
        records, plan, matrix, events = self.validation_fixture()
        for col, value in ((83, 'Method'), (84, 'UNK')):
            plan['writes'][(6, col)]['value'] = value
            matrix[6][col-1] = value
        result = self.ns['validate_output'](matrix, records, plan, events, self.authorities)
        self.assertFalse(any(item['issue_code'] == 'RCA_PAIR_MISMATCH' and item['target_row'] == 6
                             for item in result['failures']))
        matrix[6][82] = 'Unknown'
        result = self.ns['validate_output'](matrix, records, plan, events, self.authorities)
        self.assertTrue(any(item['issue_code'] == 'RCA_PAIR_MISMATCH' and item['target_row'] == 6
                            for item in result['failures']))

    def validation_fixture(self):
        records = self.stage['contracts']['452055_26B'][:2]
        plan = self.ns['plan_contract'](records, self.authorities)
        matrix = {r:[None]*95 for r in (5, 6, 7)}
        for (r,c), item in plan['writes'].items():
            matrix[r][c-1] = item['value']
        matrix[5][91] = matrix[5][94] = .8
        for r in (6,7):
            for c in (25,49):matrix[r][c-1] = 90
            for c in (35,58):matrix[r][c-1] = 'GC'
            for c in (63,64,80):matrix[r][c-1] = 1
            for c in (65,67):matrix[r][c-1] = '-11.6600 / +11.6600'
            for c in (66,68,81,82):matrix[r][c-1] = 1
        writes, _, _ = self.ns['performance_from_matrix']({6:matrix[6],7:matrix[7]},2)
        for item in writes:matrix[item['target_row']][item['target_col']-1] = item['value']
        events = [dict(stage='control_end',name=name,status='RAN') for name in self.ns['CONTROL_OUTPUTS']]
        return records,plan,matrix,events

    def test_persisted_validation_catches_nonfirst_row_macro_failure(self):
        records,plan,matrix,events = self.validation_fixture()
        result = self.ns['validate_output'](matrix,records,plan,events,self.authorities)
        self.assertEqual(result['failures'], [])
        performance=[r for r in plan['audit'] if r['target_col'] in self.ns['PERFORMANCE_OUTPUT_COLS'].values()]
        self.assertTrue(all(r['treatment']=='PDF_PERFORMANCE_RULE' and r['persistence_status']=='MATCH' for r in performance))
        matrix[7][24] = None
        result = self.ns['validate_output'](matrix,records,plan,events,self.authorities)
        self.assertTrue(any(f['issue_code']=='CALCULATION_OUTPUT_INCOMPLETE' and f['target_row']==7 for f in result['failures']))

    def test_findspec_outputs_are_not_required_without_valid_pof(self):
        records,plan,matrix,events = self.validation_fixture()
        matrix[6][34] = 'Missing Info'
        for col in (65, 66, 67, 68):
            matrix[6][col-1] = None
        result = self.ns['validate_output'](matrix,records,plan,events,self.authorities)
        self.assertFalse(any(f['issue_code']=='CALCULATION_OUTPUT_INCOMPLETE'
                             and f['target_row']==6 and f['target_col'] in (65,66,67,68)
                             for f in result['failures']))

    def test_persisted_validation_catches_blanks_leakage_and_repetition(self):
        records,plan,matrix,events = self.validation_fixture()
        matrix[7][8] = '999999_99Z'
        matrix[6][72] = None
        matrix[7][72] = matrix[6][72]
        result = self.ns['validate_output'](matrix,records,plan,events,self.authorities)
        codes = {f['issue_code'] for f in result['failures']}
        self.assertIn('CROSS_CONTRACT_VALUE', codes)
        self.assertIn('SOURCE_TARGET_VALUE_MISMATCH', codes)
        self.assertTrue(any(f['populated_values_lost'] for f in result['field_counts']))

    def test_missing_rca_after_performance_failure_requires_review(self):
        records,plan,matrix,events=self.validation_fixture()
        matrix[6][67]=0
        writes,_,_=self.ns['performance_from_matrix']({6:matrix[6],7:matrix[7]},2)
        for item in writes:matrix[item['target_row']][item['target_col']-1]=item['value']
        result=self.ns['validate_output'](matrix,records,plan,events,self.authorities)
        self.assertEqual(result['failures'],[])
        self.assertTrue(any(r['issue_code']=='MANUAL_RCA_REQUIRED' and r['target_row']==6 for r in plan['reviews']))

    def test_missing_formula_cache_fails_with_source_cell(self):
        base = self.stage['contracts']['452055_26B'][0]
        with tempfile.TemporaryDirectory(dir=ROOT) as folder:
            path = Path(folder)/'formula.xlsx'
            book = Workbook();sheet = book.active;sheet.title='Excavation Correlation'
            for col,value in enumerate(base.headers,1):sheet.cell(4,col,value)
            for col,value in enumerate(base.values,1):
                if value is not None:sheet.cell(5,col,value)
            sheet.cell(5,63,'=20+1')
            book.save(path);book.close()
            with self.assertRaises(self.ns['MigrationFailure']) as error:
                self.ns['extract_source'](path,self.authorities)
            self.assertEqual(error.exception.code,'FORMULA_CACHE_MISSING')
            self.assertIn('BK5',str(error.exception))

    def test_worker_deadline_terminates_a_blocked_job(self):
        base = self.stage['contracts']['452055_26B'][:1]
        plan = self.ns['plan_contract'](base,self.authorities)
        old_worker,old_timeout = self.ns['EXCEL_WORKER_SOURCE'],self.ns['JOB_TIMEOUT_SECONDS']
        self.ns.update(EXCEL_WORKER_SOURCE='import time; time.sleep(30)',JOB_TIMEOUT_SECONDS=.3)
        try:
            with tempfile.TemporaryDirectory(dir=ROOT) as folder:
                path=Path(folder)
                with self.assertRaises(self.ns['MigrationFailure']) as error:
                    self.ns['run_excel_job'](path/'output.xlsm',base,plan,path/'logs')
                self.assertEqual(error.exception.code,'EXCEL_JOB_TIMEOUT')
        finally:
            self.ns.update(EXCEL_WORKER_SOURCE=old_worker,JOB_TIMEOUT_SECONDS=old_timeout)

    def test_noop_technical_retry_preserves_completed_register_and_log(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            register = root / 'migration_master_register.xlsx'
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = 'Contract Register'
            sheet.append(['contract_id', 'status'])
            sheet.append(['TEST_01A', 'PASSED'])
            workbook.save(register)
            workbook.close()
            original_register = register.read_bytes()
            log = root / 'migration_errors.txt'
            log.write_text('DIGDB run started yesterday\nRun finished yesterday\n', encoding='utf-8')
            original_log = log.read_bytes()

            with patch.dict(self.ns, dict(OUTPUT_ROOT=root, EXECUTION_MODE='excel',
                                         RETRY_TECHNICAL_ONLY=True, RETRY_FAILED_ONLY=False,
                                         TARGET_SCHEMA_REFRESH_ONLY=False)), contextlib.redirect_stdout(io.StringIO()):
                results = self.ns['run_batch']()

            self.assertEqual(results, [{'contract_id': 'TEST_01A', 'status': 'PASSED'}])
            self.assertEqual(register.read_bytes(), original_register)
            self.assertEqual(log.read_bytes(), original_log)

    def test_resume_verifies_output_hash_and_changed_inputs(self):
        base=self.stage['contracts']['452055_26B'][0]
        with tempfile.TemporaryDirectory(dir=ROOT) as folder:
            root=Path(folder);source=root/'source.xlsx';source.write_bytes(b'original source')
            output_root=root/'outputs'
            target=output_root/'unknown'/'source'/base.contract_id
            target.mkdir(parents=True)
            output=target/f'{base.contract_id}_corr_mfl.xlsm';output.write_bytes(b'verified output')
            audit=target/f'{base.contract_id}_migration_audit.xlsx';audit.write_bytes(b'verified audit')
            calls=[]
            def writer(*args):
                calls.append(True)
                raise self.ns['MigrationFailure']('EXCEL_AUTOMATION_FAILED','external writer boundary reached')
            stage=dict(contracts={base.contract_id:[base]},scans=[],rejected=[],skipped=[],extraction_seconds=0.)
            with patch.dict(self.ns,dict(OUTPUT_ROOT=output_root,EXECUTION_MODE='excel',RESUME_SUCCESSFUL=True,
                                         RETRY_FAILED_ONLY=False,RUN_MIGRATION_PILOT=False,
                                         excel_preflight=lambda:None,discover_sources=lambda:[source],
                                         extract_source=lambda *_:stage,run_excel_job=writer)):
                fingerprint=self.ns['fingerprint'](source)
                cached=dict(source_workbook=str(source),contract_id=base.contract_id,status='PASSED',
                            notebook_version=self.ns['NOTEBOOK_VERSION'],
                            fingerprint=fingerprint,output_digest=self.ns['file_digest'](output),
                            output_workbook=str(output),audit_workbook=str(audit))
                self.ns['atomic_json'](output_root/'checkpoint.json',{str(source.resolve())+'|'+base.contract_id:cached})
                with contextlib.redirect_stdout(io.StringIO()):results=self.ns['run_batch']()
                self.assertTrue(results[0]['reused_checkpoint'])
                self.assertEqual(calls,[])
                output.write_bytes(b'changed after verification')
                with contextlib.redirect_stdout(io.StringIO()):results=self.ns['run_batch']()
                self.assertEqual(calls,[True])
                self.assertEqual(results[0]['failure_code'],'EXCEL_AUTOMATION_FAILED')
                source.write_bytes(b'changed source')
                self.assertNotEqual(self.ns['fingerprint'](source),fingerprint)


class ProgressTrackerTests(unittest.TestCase):
    def test_physical_file_status_uses_business_meaning_and_worst_job(self):
        self.assertEqual(_file_business_state([]), 'Not started')
        self.assertEqual(_file_business_state([{'status': 'PASSED'}]), 'Accepted without review')
        self.assertEqual(_file_business_state([{'status': 'PASSED'}, {'status': 'PASSED_WITH_REVIEW'}]), 'Business review')
        self.assertEqual(_file_business_state([{'status': 'PASSED'}, {'status': 'FAILED_VALIDATION'}]), 'Data follow-up')

    def test_source_identity_survives_another_laptop_root(self):
        local = DATA_ROOT / '2024' / 'Non LaserScan' / 'legacy.xlsm'
        other = r'C:\old-laptop\data\2024\Non LaserScan\legacy.xlsm'
        self.assertEqual(_source_key(local), _source_key(other))

    def test_data_followup_counts_affected_cells_without_claiming_source_gaps(self):
        with tempfile.TemporaryDirectory(dir=ROOT) as folder:
            review = Path(folder) / 'emma-review'
            review.mkdir()
            handoff = Workbook()
            findings = handoff.active
            findings.title = 'Findings'
            findings.append(('Finding type', 'Year', 'Original file', 'Contract', 'Migrated cell', 'Missing input names', 'Reason'))
            for cell in ('Excavation!CK6', 'Excavation!CK6', 'Excavation!CK7'):
                findings.append(('Validation', 2025, 'source.xlsm', '123', cell, '', 'ID/OD identification input missing'))
            handoff.save(review / 'DIGDB_migration_handoff.xlsx')
            summaries, themes, jobs = _finding_summaries(review)
            key = ('2025', 'source.xlsm', '123')
            self.assertEqual(len(summaries[key]['cells']), 2)
            self.assertEqual(themes['ID/OD identification input'], 3)
            self.assertEqual(len(jobs['ID/OD identification input']), 1)

    def test_tracker_summarizes_target_consistency_cells(self):
        with tempfile.TemporaryDirectory(dir=ROOT) as folder:
            audit = Path(folder) / 'calculation_audit.xlsx'
            logs = audit.parent / 'logs'
            logs.mkdir()
            (logs / 'target_result.json').write_text(json.dumps({'consistency_issues': [
                {'target_col': 70, 'reason': 'Peak LENGTH Reassessed is blank'},
                {'target_col': 70, 'reason': 'Peak LENGTH Reassessed is blank'},
                {'target_col': 78, 'reason': 'RCA Category is blank'},
            ]}), encoding='utf-8')
            summary = _top_target_findings({'migration_route': 'TARGET_SCHEMA_CALCULATION_ONLY',
                                            'audit_workbook': str(audit)})
            self.assertIn('BR Peak LENGTH Reassessed is blank (2 cells)', summary)
            self.assertIn('BZ RCA Category is blank (1 cell)', summary)

    def test_tracker_reads_template_copy_check_findings(self):
        with tempfile.TemporaryDirectory(dir=ROOT) as folder:
            audit = Path(folder) / 'migration_audit.xlsx'
            book = Workbook()
            sheet = book.active
            sheet.title = 'Template Check'
            sheet.append(('issue_code', 'target_row', 'target_col', 'reason'))
            sheet.append(('TEMPLATE_CONSISTENCY_FAILURE', 6, 74, 'Reassessed length is blank'))
            book.save(audit)
            summary = _top_target_findings({'migration_route': 'TARGET_SCHEMA_TEMPLATE_COPY',
                                            'audit_workbook': str(audit)})
            self.assertIn('BV Reassessed length is blank (1 cell)', summary)

    def test_tracker_accepts_empty_template_check_sheet(self):
        with tempfile.TemporaryDirectory(dir=ROOT) as folder:
            audit = Path(folder) / 'migration_audit.xlsx'
            book = Workbook()
            book.active.title = 'Template Check'
            book.save(audit)
            self.assertEqual(_top_target_findings({'migration_route': 'TARGET_SCHEMA_TEMPLATE_COPY',
                                                   'audit_workbook': str(audit)}), '')

    def test_tracker_names_performance_only_target_failure(self):
        with tempfile.TemporaryDirectory(dir=ROOT) as folder:
            audit = Path(folder) / 'calculation_audit.xlsx'
            logs = audit.parent / 'logs'
            logs.mkdir()
            result = logs / 'target_result.json'
            job = {'migration_route': 'TARGET_SCHEMA_CALCULATION_ONLY',
                   'failure_code': 'TARGET_SCHEMA_CONSISTENCY_FAILURE', 'audit_workbook': str(audit)}
            result.write_text(json.dumps({'consistency_issues': []}), encoding='utf-8')
            self.assertEqual(_effective_failure_code(job), 'PERFORMANCE_OUTPUT_INCOMPLETE')
            result.write_text(json.dumps({'consistency_issues': [{'reason': 'Missing ILI'}]}), encoding='utf-8')
            self.assertEqual(_effective_failure_code(job), 'TARGET_SCHEMA_CONSISTENCY_FAILURE')

    def test_tracker_counts_laserscan_separately_and_exports_meeting_images(self):
        with tempfile.TemporaryDirectory(dir=ROOT) as folder:
            root = Path(folder)
            data = root / 'data'
            laser = data / '2024' / 'LaserScan - DigCom' / 'scan.xlsm'
            other = data / '2024' / 'Non LaserScan' / 'legacy.xlsm'
            laser.parent.mkdir(parents=True)
            other.parent.mkdir(parents=True)
            laser.touch()
            other.touch()
            migrated = root / 'discovery_output' / 'optimized_migration' / 'converted.xlsm'
            migrated.parent.mkdir(parents=True)
            migrated.touch()
            audit = migrated.with_name('audit.xlsx')
            audit.touch()
            register = root / 'register.xlsx'
            book = Workbook()
            sheet = book.active
            sheet.title = 'Contract Register'
            sheet.append(('source_workbook', 'contract_id', 'status', 'failure_code', 'notebook_version', 'output_rows', 'output_workbook', 'audit_workbook'))
            sheet.append((str(other), '451111_20A', 'PASSED', '', '5.97', 12, str(migrated), str(audit)))
            sheet.append((str(other), '451111_20B', 'FAILED_VALIDATION', 'PERFORMANCE_OUTPUT_INCOMPLETE', '5.97', 7, str(migrated), str(audit)))
            book.save(register)
            output = build_progress_tracker(register, data, root / 'john.xlsx')
            report = load_workbook(output)
            self.assertEqual(report['Executive Summary']['B7'].value, 2)
            self.assertEqual(report['Executive Summary']['B14'].value, 1)
            self.assertEqual(report['Executive Summary']['B35'].value, 19)
            self.assertEqual(report['Executive Summary']['E34'].value, 12)
            self.assertEqual(report['Executive Summary']['E36'].value, 7)
            self.assertEqual(report['LaserScan Inventory'].max_row, 2)
            self.assertEqual(report['Job Tracker'].max_row, 3)
            self.assertEqual(len(report['Executive Summary']._charts), 0)
            self.assertEqual(report.sheetnames[0], 'Meeting Charts')
            meeting = report['Meeting Charts']
            self.assertEqual(len(meeting._images), 4)
            self.assertEqual(len(list((root / 'john_report_assets').glob('*.png'))), 4)
            self.assertEqual([meeting[f'B{row}'].value for row in (5, 6)], [1, 1])
            self.assertEqual([meeting[f'E{row}'].value for row in (5, 6)], [0, 1])
            self.assertEqual([meeting[f'G{row}'].value for row in (5, 6)], [1, 0])
            self.assertEqual([meeting[f'I{row}'].value for row in (5, 6)], [0, 19])
            self.assertEqual([meeting[f'K{row}'].value for row in (5, 6)], [0, 2])
            self.assertEqual(report['File Readiness'].max_row, 3)
            self.assertEqual(report['Progress Kanban']['A5'].value, 2)
            self.assertEqual(report['Progress Kanban']['D5'].value, 19)
            self.assertEqual(report['Progress Kanban']['G5'].value, 0)
            self.assertEqual(report['Progress Kanban']['J5'].value, 1)
            self.assertEqual(report['Progress Kanban']['M5'].value, 1)
            self.assertEqual(report['Progress Kanban']['A21'].value, 'LaserScan column mapping')
            self.assertEqual(report['Progress Kanban']['A23'].value, 'Bulk backend upload')
            self.assertEqual(report['Data Follow-Up'].max_row, 2)
            self.assertIn('Converted - data follow-up',
                          [report['Job Tracker'][f'F{row}'].value for row in (2, 3)])
            self.assertEqual(report['Progress Kanban']['A11'].hyperlink.location, "'Job Tracker'!A2")
            self.assertEqual(report['Job Tracker']['M2'].hyperlink.target,
                             'data/2024/Non LaserScan/legacy.xlsm')
            self.assertEqual(report['Job Tracker']['N2'].hyperlink.target,
                             'discovery_output/optimized_migration/converted.xlsm')
            self.assertEqual(report['LaserScan Inventory']['G2'].value, 'Emma/Simon')
            report.close()

            report = load_workbook(output)
            report['Job Tracker']['P2'] = 'In progress'
            report['Job Tracker']['Q2'] = 'Alex'
            report['LaserScan Inventory']['E2'] = 'In progress'
            report['LaserScan Inventory']['F2'] = 'Sam'
            report.save(output)
            report.close()
            build_progress_tracker(register, data, output)
            report = load_workbook(output)
            self.assertEqual(report['Job Tracker']['P2'].value, 'In progress')
            self.assertEqual(report['Job Tracker']['Q2'].value, 'Alex')
            self.assertEqual(report['LaserScan Inventory']['E2'].value, 'In progress')
            self.assertEqual(report['LaserScan Inventory']['F2'].value, 'Sam')
            self.assertEqual(report['Progress Kanban']['D10'].value, 'IN PROGRESS  |  2')
            report.close()
            source_register = load_workbook(register)
            source_register['Contract Register']['C2'] = 'FAILED_VALIDATION'
            source_register.save(register)
            source_register.close()
            build_progress_tracker(register, data, output)
            report = load_workbook(output)
            self.assertEqual(report['Job Tracker']['P2'].value, 'Ready for data follow-up')
            self.assertEqual(report['Job Tracker']['Q2'].value, 'Alex')
            report['Job Tracker']['P2'] = 'Blocked'
            report.save(output)
            report.close()
            build_progress_tracker(register, data, output)
            report = load_workbook(output)
            self.assertEqual(report['Job Tracker']['P2'].value, 'Blocked')
            report.close()


if __name__ == '__main__':
    unittest.main()
