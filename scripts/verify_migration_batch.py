"""Independently check a completed DIGDB batch's source lineage and units.

Run from the repository root:
    .venv/Scripts/python.exe scripts/verify_migration_batch.py

The report is written next to the selected master register.
Template Check and performance failures remain separate business findings.
"""

from collections import Counter, defaultdict
from datetime import date, datetime, time
import json
import math
import os
from pathlib import Path
import sys

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from digdb.source_paths import local_source_path, source_root

root = Path.cwd()
data_root = source_root(root)
default_output = root / "discovery_output/non-laserscan"
if not (default_output / "migration_master_register.xlsx").is_file():
    default_output = root / "discovery_output/optimized_migration"
output = Path(sys.argv[1]) if len(sys.argv) > 1 else default_output
register_path = output / "migration_master_register.xlsx"
register = load_workbook(register_path, read_only=True, data_only=True)
try:
    rows = register["Contract Register"].iter_rows(values_only=True)
    headings = next(rows)
    jobs = [{name: value for name, value in zip(headings, row) if name} for row in rows]
finally:
    register.close()
sample_limit = int(os.environ.get("DIGDB_AUDIT_SAMPLE", "0"))
source_filter = os.environ.get("DIGDB_AUDIT_SOURCE", "").casefold()
allow_partial = os.environ.get("DIGDB_AUDIT_PARTIAL", "0") == "1"
if sample_limit:
    jobs = jobs[:sample_limit]
if source_filter:
    jobs = [job for job in jobs if source_filter in str(job.get("source_workbook") or "").casefold()]

years_by_output = {
    "non-laserscan": range(2021, 2026),
    "non_laserscan_2021_2022_excel": (2021, 2022),
}
expected_sources = {
    str(path.resolve()).casefold()
    for year in years_by_output.get(output.name, (2023, 2024, 2025))
    for path in (data_root / str(year)).rglob("*")
    if path.is_file() and path.suffix.casefold() in {".xlsx", ".xlsm"}
    and not path.name.startswith("~$")
    and any(part.casefold().replace("-", "").replace(" ", "") == "nonlaserscan"
            for part in path.relative_to(data_root).parts[:-1])
}
actual_sources = {str(local_source_path(job["source_workbook"], root).resolve()).casefold()
                  for job in jobs if job.get("source_workbook")}
if not sample_limit and not source_filter and not allow_partial and expected_sources != actual_sources:
    raise AssertionError(f"Source inventory mismatch: missing={expected_sources - actual_sources}, "
                         f"extra={actual_sources - expected_sources}")

target_units = {
    **{col: "mm" for col in (23, 26, 29, 32, 33, 36, 37, 50, 55, 56, 59, 60, 69, 74, 75, 77, 78)},
    40: "m", 45: "m/s", 47: "m",
}
defect_fields = {36: "length", 37: "width", 59: "length", 60: "width",
                 74: "length", 75: "width"}
inherited_unit_from = {69: 50, 74: 59, 75: 60, 77: 55, 78: 56}
factors = {
    "mm": {"mm": 1, "m": 1000, "in": 25.4, "mil": .0254, "ft": 304.8},
    "m": {"mm": .001, "m": 1, "in": .0254, "ft": .3048},
    "m/s": {"m/s": 1, "ft/s": .3048},
}


def equivalent(left, right):
    if left in (None, "") and right in (None, ""):
        return True
    if isinstance(left, (int, float)) and not isinstance(left, bool) \
            and isinstance(right, (int, float)) and not isinstance(right, bool):
        return math.isclose(left, right, rel_tol=1e-9, abs_tol=1e-8)
    if isinstance(left, (datetime, date, time)):
        left = left.isoformat(sep=" ") if isinstance(left, datetime) else left.isoformat()
    if isinstance(right, (datetime, date, time)):
        right = right.isoformat(sep=" ") if isinstance(right, datetime) else right.isoformat()
    return str(left) == str(right)


counts = Counter()
examples = defaultdict(list)
by_source = defaultdict(list)
for job in jobs:
    source = job.get("source_workbook")
    if source:
        by_source[str(local_source_path(source, root))].append(job)
    counts[f"status:{job.get('status')}"] += 1
    if job.get("status") in {"PASSED", "PASSED_WITH_REVIEW"}:
        output_path = job.get("output_workbook")
        if not output_path or not Path(output_path).is_file():
            counts["passed_output_missing"] += 1


def issue(kind, detail):
    counts[kind] += 1
    if len(examples[kind]) < 20:
        examples[kind].append(detail)


for source_path, source_jobs in by_source.items():
    source_book = load_workbook(source_path, read_only=True, data_only=True, keep_links=False)
    needed = defaultdict(lambda: defaultdict(list))
    unit_rows = {}
    defect_columns = defaultdict(dict)
    source_col_by_target = {}
    unlabelled_measurements = []
    try:
        for job in source_jobs:
            audit_path = Path(job["audit_workbook"]) if job.get("audit_workbook") else None
            if not audit_path or not audit_path.is_file():
                counts["jobs_without_audit"] += 1
                continue
            counts["audited_jobs"] += 1
            audit_book = load_workbook(audit_path, read_only=True, data_only=True)
            try:
                field_rows = audit_book["Field Comparison"].iter_rows(values_only=True)
                fields = {name: index for index, name in enumerate(next(field_rows)) if name}
                for row in field_rows:
                    counts["audited_fields"] += 1
                    def field(name):
                        return row[fields[name]] if name in fields else None
                    sheet, source_row, source_col = field("source_sheet"), field("source_excel_row"), field("source_column")
                    target_row, target_col = field("target_row"), field("target_col")
                    old, expected, saved = field("old_value"), field("expected_value"), field("persisted_value")
                    treatment, unit = field("treatment"), field("source_unit")
                    persistence = field("persistence_status")
                    counts[f"persistence:{persistence}"] += 1
                    if persistence == "MISMATCH":
                        issue("persisted_field_mismatch", f"{Path(source_path).name} {sheet}!"
                                                          f"{get_column_letter(int(source_col)) if source_col else '?'}{source_row} "
                                                          f"-> {get_column_letter(int(target_col))}{target_row}: "
                                                          f"expected={expected!r}, saved={saved!r}")
                    if sheet and source_row and source_col:
                        needed[sheet][int(source_row)].append((int(source_col), old, target_row, target_col, "mapping"))
                        source_col_by_target[(sheet, int(source_row), int(target_col))] = int(source_col)
                        if unit in {"METRIC", "IMPERIAL"} and target_col in defect_fields:
                            header = str(field("source_header") or "").casefold()
                            if "defect" not in header or defect_fields[target_col] not in header:
                                issue("defect_header_mismatch", f"{Path(source_path).name} {sheet}!"
                                                                f"{get_column_letter(int(source_col))}{source_row}: "
                                                                f"target {get_column_letter(int(target_col))}, header={header!r}")
                            defect_columns[(sheet, int(source_row))][int(target_col)] = int(source_col)
                    if target_col not in target_units or old in (None, "") or expected in (None, ""):
                        continue
                    if treatment not in {"IMPERIAL_IN_TO_MM", "IMPERIAL_FT_TO_M", "IMPERIAL_FTPS_TO_MPS",
                                         "SOURCE_COLUMN_UNIT_CONVERSION", "COPIED_TO_TEMPLATE",
                                         "INFERRED_MILS_TO_MM", "INFERRED_INCHES_TO_MM"}:
                        continue
                    try:
                        number = float(old)
                    except (TypeError, ValueError):
                        continue
                    target_unit = target_units[target_col]
                    if treatment.startswith("IMPERIAL_"):
                        source_unit = "in" if target_unit == "mm" else "ft/s" if target_unit == "m/s" else "ft"
                    elif treatment == "INFERRED_MILS_TO_MM":
                        source_unit = "mil"
                    elif treatment == "INFERRED_INCHES_TO_MM":
                        source_unit = "in"
                    else:
                        source_unit = str(unit).lower().strip(" ()")
                    if treatment == "COPIED_TO_TEMPLATE" and source_unit in {"target_schema", "target_schema_unlabelled"}:
                        if sheet not in unit_rows:
                            unit_rows[sheet] = next(source_book[sheet].iter_rows(min_row=5, max_row=5,
                                                                               values_only=True))
                        source_unit = str(unit_rows[sheet][int(source_col)-1] or "").lower().strip(" ()")
                        if not source_unit:
                            counts["unlabelled_copied_measurements"] += 1
                            counts[f"unlabelled_target:{target_col}"] += 1
                            unlabelled_measurements.append((sheet, int(source_row), int(target_col),
                                                            old, expected, saved))
                            continue
                    factor = factors[target_unit].get(source_unit)
                    if factor is None:
                        issue("unknown_unit", f"{source_path} {sheet}!{get_column_letter(source_col)}{source_row} "
                                              f"{source_unit} -> {target_unit}")
                        continue
                    counts["checked_measurements"] += 1
                    address = f"{Path(source_path).name} {sheet}!{get_column_letter(source_col)}{source_row} -> " \
                              f"{get_column_letter(target_col)}{target_row}"
                    if not equivalent(expected, number * factor):
                        issue("conversion_mismatch", f"{address}: {old!r} {source_unit} * {factor} "
                                                     f"expected {number * factor!r}, audit {expected!r}")
                    if saved not in (None, ""):
                        counts["checked_saved_measurements"] += 1
                        if not equivalent(expected, saved):
                            issue("saved_measurement_mismatch", f"{address}: expected {expected!r}, saved {saved!r}")
                    if treatment == "SOURCE_COLUMN_UNIT_CONVERSION":
                        if sheet not in unit_rows:
                            unit_rows[sheet] = next(source_book[sheet].iter_rows(min_row=5, max_row=5,
                                                                               values_only=True))
                        actual_label = unit_rows[sheet][int(source_col)-1]
                        if not equivalent(unit, actual_label):
                            issue("source_unit_label_mismatch", f"{address}: audit={unit!r}, source label={actual_label!r}")
                        counts["new_schema_conversions"] += 1
                    elif treatment in {"INFERRED_MILS_TO_MM", "INFERRED_INCHES_TO_MM"}:
                        if sheet not in unit_rows:
                            unit_rows[sheet] = next(source_book[sheet].iter_rows(min_row=5, max_row=5,
                                                                               values_only=True))
                        actual_label = str(unit_rows[sheet][int(source_col)-1] or "").lower().strip(" ()")
                        if actual_label != "mm":
                            issue("inferred_unit_label_mismatch", f"{address}: expected mislabeled mm, found {actual_label!r}")
                        counts["inferred_unit_measurements"] += 1
                    elif treatment.startswith("IMPERIAL_"):
                        counts["legacy_imperial_conversions"] += 1
                if "Review Items" in audit_book:
                    review_rows = audit_book["Review Items"].iter_rows(values_only=True)
                    review_header = next(review_rows, ())
                    review_fields = {name: index for index, name in enumerate(review_header) if name}
                    required = {"source_sheet", "source_row", "source_column", "source_value"}
                    if required <= review_fields.keys():
                        for review in review_rows:
                            sheet, source_row, source_col, old = (
                                review[review_fields[name]]
                                for name in ("source_sheet", "source_row", "source_column", "source_value")
                            )
                            if sheet and source_row and source_col and old not in (None, ""):
                                target_row = review[review_fields["target_row"]] if "target_row" in review_fields else None
                                target_col = review[review_fields["target_col"]] if "target_col" in review_fields else None
                                needed[sheet][int(source_row)].append((int(source_col), old, target_row,
                                                                        target_col, "review"))
            finally:
                audit_book.close()

        for (sheet, row), columns in defect_columns.items():
            if defect_fields.keys() <= columns.keys():
                counts["checked_defect_contexts"] += 1
                if not (columns[36] < columns[59] < columns[74]
                        and columns[37] < columns[60] < columns[75]):
                    issue("defect_context_mismatch", f"{Path(source_path).name} {sheet}!row {row}: {columns}")

        for sheet, row, target_col, old, expected, saved in unlabelled_measurements:
            initial_col = inherited_unit_from.get(target_col)
            native_initial = source_col_by_target.get((sheet, row, initial_col)) if initial_col else None
            if not native_initial:
                issue("unlabelled_unit_unverified", f"{Path(source_path).name} {sheet}!row {row}: "
                                                 f"target {target_col} has no initial measurement to inherit units from")
                continue
            if sheet not in unit_rows:
                unit_rows[sheet] = next(source_book[sheet].iter_rows(min_row=5, max_row=5,
                                                                   values_only=True))
            initial_label = str(unit_rows[sheet][native_initial-1] or "").lower().strip(" ()")
            if initial_label != "mm":
                issue("unlabelled_unit_unverified", f"{Path(source_path).name} {sheet}!row {row}: "
                                                 f"target {target_col} initial unit label {initial_label!r}")
                continue
            counts["checked_inherited_mm_measurements"] += 1
            if not equivalent(old, expected):
                issue("conversion_mismatch", f"{Path(source_path).name} {sheet}!row {row}: "
                                             f"unlabelled target {target_col}, old={old!r}, expected={expected!r}")
            if saved not in (None, "") and not equivalent(expected, saved):
                issue("saved_measurement_mismatch", f"{Path(source_path).name} {sheet}!row {row}: "
                                                     f"unlabelled target {target_col}, expected={expected!r}, saved={saved!r}")

        for sheet_name, row_items in needed.items():
            if sheet_name not in source_book:
                issue("missing_source_sheet", f"{source_path}: {sheet_name}")
                continue
            sheet = source_book[sheet_name]
            first, last = min(row_items), max(row_items)
            max_col = max(col for items in row_items.values() for col, *_ in items)
            for excel_row, cells in enumerate(sheet.iter_rows(min_row=first, max_row=last, max_col=max_col,
                                                               values_only=True), first):
                for col, old, target_row, target_col, kind in row_items.get(excel_row, ()):
                    counts[f"checked_{kind}_source_cells"] += 1
                    current = cells[col-1]
                    if not equivalent(old, current):
                        target_address = (f"{get_column_letter(int(target_col))}{target_row}"
                                          if target_col and target_row else "unlinked target")
                        issue(f"{kind}_source_cell_mismatch", f"{Path(source_path).name} {sheet_name}!"
                                                      f"{get_column_letter(col)}{excel_row} -> {target_address}: "
                                                      f"audit={old!r}, workbook={current!r}")
        counts["audited_sources"] += 1
        print(f"AUDITED {counts['audited_sources']}/{len(by_source)} {Path(source_path).name}", flush=True)
    finally:
        source_book.close()

summary = {"output": str(output), "job_count": len(jobs), "source_count": len(actual_sources),
           "counts": dict(counts), "examples": dict(examples)}
path = output / "verification_summary.json"
path.write_text(json.dumps(summary, indent=2, default=str), encoding="utf-8")
print("SUMMARY", json.dumps(summary, default=str), flush=True)
if any(counts[k] for k in ("unknown_unit", "conversion_mismatch", "saved_measurement_mismatch",
                           "persisted_field_mismatch",
                           "mapping_source_cell_mismatch", "review_source_cell_mismatch",
                           "source_unit_label_mismatch", "defect_header_mismatch", "defect_context_mismatch",
                           "unlabelled_unit_unverified", "missing_source_sheet",
                           "passed_output_missing")):
    raise SystemExit(1)
