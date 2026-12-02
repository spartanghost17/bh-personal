"""Compare current migration rules with saved outputs and inventory unresolved source values.

Run from the project root:
    .venv/Scripts/python.exe scripts/review_unmapped_values.py --register <saved register>
This is a planning audit. It reads the original files and runs the notebook planners without Excel.
"""

from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from datetime import datetime
import json
import os
from pathlib import Path
import warnings

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from analyze_migration_gaps import style


ROOT = Path(__file__).resolve().parents[1]
NOTEBOOK = ROOT / "src/notebook/digdb_discovery_cleansing_and_migration_sizing_v5_85-full-migration.ipynb"
REVIEW_CODES = {
    "TARGET_DROPDOWN_REVIEW_REQUIRED", "RCA_MAPPING_REVIEW_REQUIRED", "RCA_AUTHORITY_CONFLICT",
    "RCA_ERROR_REVIEW_REQUIRED", "RCA_DECOMPOSITION_REVIEW_REQUIRED", "FEATURE_DECOMPOSITION_REVIEW_REQUIRED",
    "FEATURE_MAPPING_SOURCE_CONFLICT", "RCA_CATEGORY_CORRECTED_FROM_ERROR",
    "EXISTING_VALUE_WITHOUT_DROPDOWN_MATCH", "DATE_FORMAT_REVIEW_REQUIRED",
    "PERIOD_CONFLICT_OR_INVALID_QUARTER", "PERIOD_MONTH_REVIEW_REQUIRED", "PERIOD_FORMAT_REVIEW_REQUIRED",
    "SOURCE_UNIT_REVIEW_REQUIRED", "SOURCE_MEASUREMENT_PLACEHOLDER", "NON_NUMERIC_SOURCE_MEASUREMENT",
    "ORIENTATION_REVIEW_REQUIRED", "WELD_ASSOCIATION_REVIEW",
}
RCA_COLUMNS = {83, 84, 85}
BUTTON_DEPTH_COLUMNS = {30, 31}


def records(sheet):
    rows = sheet.values
    header = next(rows, ())
    return (dict(zip(header, row)) for row in rows)


def blank(value):
    return value is None or isinstance(value, str) and not value.strip()


def same(left, right):
    if blank(left) and blank(right):
        return True
    if isinstance(left, float) and isinstance(right, (float, int)):
        return abs(left - right) <= max(1e-10, abs(left) * 1e-11)
    return left == right


def safe_value(value):
    if isinstance(value, str) and value.startswith("="):
        return "'" + value
    return value


def append(sheet, values):
    sheet.append([safe_value(value) for value in values])


def source_link(cell, path, output):
    cell.style = "Hyperlink"
    cell.hyperlink = os.path.relpath(path, output.parent)


def notebook_namespace():
    ns = {"__name__": "review_unmapped_values"}
    for index, cell in enumerate(json.loads(NOTEBOOK.read_text(encoding="utf-8"))["cells"]):
        code = "".join(cell["source"])
        if cell["cell_type"] == "code" and not code.startswith("migration_results ="):
            exec(compile(code, f"{NOTEBOOK.name}#{index}", "exec", dont_inherit=True), ns)
    return ns


def build(register, output):
    ns = notebook_namespace()
    authorities = ns["load_authorities"]()
    job_groups = defaultdict(list)
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Data Validation extension is not supported")
        original_register = load_workbook(register, read_only=True, data_only=True)
        try:
            for job in records(original_register["Contract Register"]):
                if job.get("source_workbook"):
                    job_groups[Path(job["source_workbook"])].append(job)
        finally:
            original_register.close()

    book = Workbook()
    summary = book.active
    summary.title = "Start here"
    mapped = book.create_sheet("Recovered values")
    unmapped = book.create_sheet("Review decisions")
    period = book.create_sheet("Period variants")
    rca_blanks = book.create_sheet("Blank RCA counts")
    extras = book.create_sheet("Headings with no target")
    choices = book.create_sheet("Template choices")
    evidence = book.create_sheet("Cell evidence")
    mapped.append(("Field", "Target", "Original value", "Previous saved value", "New planned value", "Cells", "Example"))
    unmapped.append(("Field", "Target", "Finding", "Source value", "Detail", "Cells", "Example"))
    period.append(("Original Period", "Planned Period", "Rule", "Cells", "Previous target blank", "Example"))
    rca_blanks.append(("Target", "Field", "Blank source and target", "Saved Check required it", "Reading"))
    extras.append(("Source header", "Cells with data", "Example", "Reason"))
    choices.append(("Target", "Selectable value", "Category assigned by the error lookup"))
    evidence.append(("Finding", "Source workbook", "Source sheet", "Source cell", "Source value",
                     "Contract", "Target cell", "Target field", "Saved value", "Planned value", "Explanation"))
    recovery_counts, issue_counts, period_counts, period_blank_counts, extra_counts = (Counter() for _ in range(5))
    sample = {}
    issue_details = {}
    blank_rca = Counter()
    required_blank_rca = Counter()
    totals = Counter()
    evidence_row = 1

    def note(sheet_status, path, item, old, reason, header):
        nonlocal evidence_row
        source_col = item.get("source_column")
        target = get_column_letter(item["target_col"])
        source_cell = f"{get_column_letter(source_col)}{item['source_excel_row']}" if source_col else ""
        append(evidence, (sheet_status, path.name, item["source_sheet"], source_cell, item.get("old_value"),
                          item["contract_id"], f"{target}{item['target_row']}", header,
                          old, item.get("expected_value"), reason))
        evidence_row += 1
        source_link(evidence.cell(evidence_row, 2), path, output)
        return f"{path.name} | {item['source_sheet']}!{source_cell}"

    for index, (path, jobs) in enumerate(job_groups.items(), 1):
        saved = {}
        required = set()
        for job in jobs:
            if not job.get("audit_workbook"):
                continue
            audit = load_workbook(job["audit_workbook"], read_only=True, data_only=True)
            try:
                for item in records(audit["Field Comparison"]):
                    if item.get("target_col") is not None:
                        key = (item["source_sheet"], item["source_excel_row"], item["target_col"])
                        if key in saved:
                            raise ValueError(f"{path.name}: duplicate saved source/target identity {key}")
                        saved[key] = item["persisted_value"]
                if "Review Items" in audit:
                    for issue in records(audit["Review Items"]):
                        if issue.get("issue_code") == "TEMPLATE_CONSISTENCY_FAILURE" and issue.get("target_col") in RCA_COLUMNS:
                            required.add((issue["source_sheet"], issue["source_row"], issue["target_col"]))
            finally:
                audit.close()
        if not saved:
            continue
        stage = ns["extract_source"](path, authorities)
        groups = [(rows, ns["plan_contract"], False) for rows in stage["contracts"].values()]
        groups.extend((group["records"], ns["plan_target_schema"], True) for group in stage["target_sheets"])
        seen = set()
        for rows, planner, target_schema in groups:
            plan = planner(rows, authorities)
            issues = defaultdict(list)
            for issue in plan["reviews"]:
                if issue["issue_code"] in REVIEW_CODES:
                    issues[(issue["target_row"], issue["target_col"])].append(issue)
            for item in plan["audit"]:
                col = item["target_col"]
                key = (item["source_sheet"], item["source_excel_row"], col)
                seen.add(key)
                if key not in saved or (item["target_row"], col) not in plan["writes"]:
                    continue
                totals["input cells compared"] += 1
                header = " ".join(item["target_header"].split())
                target = get_column_letter(col)
                old, proposed, raw = saved[key], item.get("expected_value"), item.get("old_value")
                if col == 2:
                    group = (str(raw) if not blank(raw) else "(blank source)", proposed, item["treatment"])
                    period_counts[group] += 1
                    period_blank_counts[group] += int(blank(old))
                    sample.setdefault(group, f"{path.name} | {item['source_sheet']} row {item['source_excel_row']}")
                if col not in BUTTON_DEPTH_COLUMNS and not blank(proposed) and not same(old, proposed):
                    group = (header, target, str(raw), old, proposed)
                    recovery_counts[group] += 1
                    example = note("Restored blank" if blank(old) else "Corrected existing value",
                                   path, item, old, item["reason"], header)
                    sample.setdefault(group, example)
                    totals["restored blanks" if blank(old) else "corrected input cells"] += 1
                elif col not in BUTTON_DEPTH_COLUMNS and blank(proposed) and not blank(old):
                    note("Value now left blank", path, item, old, item["reason"], header)
                    totals["values now left blank"] += 1
                cell_issues = issues.get((item["target_row"], col), ())
                if blank(proposed) and not blank(raw) and not cell_issues and col not in BUTTON_DEPTH_COLUMNS:
                    cell_issues = ({"source_column": item.get("source_column"), "source_value": raw,
                                    "issue_code": item["treatment"], "reason": item["reason"]},)
                for issue in cell_issues:
                    issue_item = {**item, "source_column": issue.get("source_column"),
                                  "old_value": issue.get("source_value")}
                    raw_text = str(issue.get("source_value")) if not blank(issue.get("source_value")) else "(blank source)"
                    group = (header, target, issue["issue_code"], raw_text)
                    issue_counts[group] += 1
                    example = note("Review decision", path, issue_item, old, issue["reason"], header)
                    sample.setdefault(group, example)
                    issue_details.setdefault(group, issue["reason"])
                if col in RCA_COLUMNS and blank(proposed) and blank(raw):
                    blank_rca[(target, header)] += 1
                    required_blank_rca[(target, header)] += int(key in required)
            if target_schema:
                for record in rows:
                    bindings = set(record.bindings.values())
                    for col, (header, value) in enumerate(zip(record.headers, record.values), 1):
                        if col in bindings or blank(header) or blank(value):
                            continue
                        name = " ".join(str(header).split())
                        extra_counts[name] += 1
                        sample.setdefault(name, f"{path.name} | {record.source_sheet}!{get_column_letter(col)}{record.source_excel_row}")
        totals["saved cells without matching source rows"] += len(saved.keys() - seen)
        totals["source workbooks compared"] += 1
        if index % 10 == 0:
            print(f"Compared {index}/{len(job_groups)} source workbooks", flush=True)

    for group, count in recovery_counts.most_common():
        append(mapped, (*group, count, sample[group]))
    for group, count in issue_counts.most_common():
        append(unmapped, (*group, issue_details[group], count, sample[group]))
    for group, count in period_counts.most_common():
        append(period, (*group, count, period_blank_counts[group], sample[group]))
    for (target, name), count in sorted(blank_rca.items()):
        append(rca_blanks, (target, name, count, required_blank_rca[(target, name)],
                           "Secondary is optional" if target == "CG" else "Required only where the applicable Check rule asks for it"))
    for name, count in extra_counts.most_common():
        append(extras, (name, count, sample[name], "No matching column in the current template"))
    for error, category in sorted(authorities["rca"].values()):
        append(choices, ("CF / CG RCA Error", error, category))
    for value in sorted(authorities["feature_values"].values()):
        append(choices, ("R / S / AO / AP feature or association", value, None))
    for value in sorted(authorities["weld_values"].values()):
        append(choices, ("V Weld Associations", value, None))
    for col, options in authorities["morphology_values"].items():
        for value in sorted(options.values()):
            append(choices, (get_column_letter(col) + " Morphology", value, None))

    summary.append(("Migration mapping review", "Source-to-output audit and rule preview"))
    summary.append(("Generated", datetime.now().strftime("%Y-%m-%d %H:%M")))
    summary.append(("Saved register", str(register)))
    summary.append(("Read this first", "Planned values use the current notebook rules. Excel results remain those of the saved register."))
    summary.append(("Review order", "1. Recovered values  2. Review decisions  3. Blank RCA counts  4. Cell evidence"))
    summary.append(("Vocabulary sources", "New Correlation File Example, distributed template, unique cleansing values, feature type mapping, legacy defect/error reference"))
    for metric, count in totals.items():
        summary.append((metric, count))
    summary.column_dimensions["A"].width = 49
    summary.column_dimensions["B"].width = 112
    workbook_sheets = {
        mapped: (32, 12, 44, 38, 38, 12, 100), unmapped: (32, 12, 46, 40, 72, 10, 84),
        period: (48, 23, 34, 14, 18, 90), rca_blanks: (13, 36, 24, 24, 74),
        extras: (40, 20, 100, 55), choices: (44, 50, 48),
        evidence: (26, 54, 35, 16, 40, 38, 16, 32, 36, 36, 75),
    }
    for sheet, widths in workbook_sheets.items():
        style(sheet, widths)
    output.parent.mkdir(parents=True, exist_ok=True)
    book.save(output)
    print(output, dict(totals), flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--register", type=Path, required=True, help="Saved migration master register")
    parser.add_argument("--output", type=Path, help="Defaults to migration_mapping_review.xlsx alongside the register")
    args = parser.parse_args()
    register = args.register.resolve()
    output = (args.output or register.with_name("migration_mapping_review.xlsx")).resolve()
    warnings.filterwarnings("ignore", message="Data Validation extension is not supported")
    build(register, output)


if __name__ == "__main__":
    main()
