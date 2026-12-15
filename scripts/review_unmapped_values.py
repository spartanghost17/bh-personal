"""Build Emma's mapping review from a completed Excel migration register.

Run from the project root:
    .venv/Scripts/python.exe scripts/review_unmapped_values.py --register <register>
"""

from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from datetime import datetime
import json
from pathlib import Path
import warnings

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from analyze_migration_gaps import records, style
from digdb.source_paths import local_source_path


ROOT = Path(__file__).resolve().parents[1]
NOTEBOOK = ROOT / "src/notebook/digdb_discovery_cleansing_and_migration_sizing_v5_85-full-migration.ipynb"
REVIEW_CODES = {
    "TARGET_DROPDOWN_REVIEW_REQUIRED", "RCA_MAPPING_REVIEW_REQUIRED", "RCA_AUTHORITY_CONFLICT",
    "RCA_ERROR_REVIEW_REQUIRED", "RCA_DECOMPOSED_FROM_SOURCE", "RCA_DECOMPOSITION_REVIEW_REQUIRED",
    "FEATURE_DECOMPOSITION_REVIEW_REQUIRED",
    "FEATURE_MAPPING_SOURCE_CONFLICT", "RCA_CATEGORY_CORRECTED_FROM_ERROR",
    "EXISTING_VALUE_WITHOUT_DROPDOWN_MATCH", "DATE_FORMAT_REVIEW_REQUIRED",
    "PERIOD_CONFLICT_OR_INVALID_QUARTER", "PERIOD_MONTH_REVIEW_REQUIRED", "PERIOD_FORMAT_REVIEW_REQUIRED",
    "PERIOD_ANNOTATION_IGNORED", "PERIOD_YEAR_ONLY_ASSUMED_JANUARY",
    "SOURCE_UNIT_REVIEW_REQUIRED", "SOURCE_UNIT_ASSUMPTION_REVIEW_REQUIRED",
    "SOURCE_MEASUREMENT_PLACEHOLDER", "NON_NUMERIC_SOURCE_MEASUREMENT", "NON_NUMERIC_MEASUREMENT",
    "ORIENTATION_REVIEW_REQUIRED", "WELD_ASSOCIATION_REVIEW", "MISSING_CONTRACT_ID",
}
RCA_COLUMNS = {83, 84, 85}
EXCLUDED_TREATMENTS = {"OPTIONAL_DATE_SOURCE_NOTE", "APPROVED_LEAVE_BLANK", "APPROVED_OMIT_UNMAPPABLE", "NO_ASSOCIATION_CONCEPT"}


def blank(value):
    return value is None or isinstance(value, str) and not value.strip()


def display_value(value):
    if blank(value):
        return "(blank)"
    if isinstance(value, datetime) and value.time() == datetime.min.time():
        return value.date().isoformat()
    return str(value)


def append(sheet, values):
    sheet.append(["'" + value if isinstance(value, str) and value.startswith("=") else value
                  for value in values])


def notebook_namespace():
    ns = {"__name__": "review_unmapped_values"}
    for index, cell in enumerate(json.loads(NOTEBOOK.read_text(encoding="utf-8"))["cells"]):
        code = "".join(cell["source"])
        if cell["cell_type"] == "code" and cell.get("id") not in {"migration-16", "migration-version-display"}:
            exec(compile(code, f"{NOTEBOOK.name}#{index}", "exec", dont_inherit=True), ns)
    return ns


def read_register(register):
    book = load_workbook(register, read_only=True, data_only=True)
    try:
        jobs = list(records(book["Contract Register"]))
    finally:
        book.close()
    if not jobs or any(job.get("status") in {"RUNNING", "PLANNED", "QUEUED"} for job in jobs):
        raise ValueError("Use a completed Excel migration register")
    return jobs


def build(register, output):
    ns = notebook_namespace()
    authorities = ns["load_authorities"]()
    jobs = read_register(register)
    calculated = ns["CALCULATED_COLUMNS"] | set(ns["PERFORMANCE_OUTPUT_COLS"].values())

    book = Workbook()
    summary = book.active
    summary.title = "Start here"
    decisions = book.create_sheet("Review decisions")
    evidence = book.create_sheet("Cell evidence")
    periods = book.create_sheet("Period variants")
    rca = book.create_sheet("Blank RCA counts")
    extras = book.create_sheet("Headings with no target")
    choices = book.create_sheet("Template choices")
    decisions.append(("Field", "Column", "Finding", "Source value", "Migrated value", "Cells",
                      "Review detail", "Example"))
    evidence.append(("Finding", "Original workbook", "Source sheet", "Source cell", "Source value",
                     "PPS contract", "Migrated workbook", "Migrated cell", "Target field",
                     "Migrated value", "Why it needs review"))
    periods.append(("Source Period", "Migrated Period", "Rule applied", "Cells", "Example"))
    rca.append(("Column", "Field", "Blank in the migrated workbook", "Blank and required by Excel Check"))
    extras.append(("Source heading", "Populated cells", "Example", "Review detail"))
    choices.append(("Template field", "Selectable value", "Category used for this error"))

    issue_counts, period_counts, extra_counts = Counter(), Counter(), Counter()
    rca_blanks, rca_required, totals = Counter(), Counter(), Counter()
    examples, details = {}, {}
    source_paths = set()

    def add_issue(job, item, issue, finding):
        col = item["target_col"]
        target = get_column_letter(col)
        header = " ".join(item["target_header"].split())
        source_sheet = issue.get("source_sheet") or item["source_sheet"]
        source_col = issue.get("source_column") or item.get("source_column")
        source_row = issue.get("source_row") or item.get("source_excel_row")
        source_cell = f"{get_column_letter(source_col)}{source_row}" if source_col and source_row else ""
        raw = issue.get("source_value")
        if raw is None and (source_sheet, source_row, source_col) == (
                item["source_sheet"], item.get("source_excel_row"), item.get("source_column")):
            raw = item["old_value"]
        current = item["persisted_value"]
        original = Path(job["source_workbook"]).name
        migrated = Path(job["output_workbook"]).name
        reason = issue.get("reason") or item.get("reason") or finding.replace("_", " ").capitalize()
        group = (header, target, finding, display_value(raw), display_value(current))
        issue_counts[group] += 1
        examples.setdefault(group, f"{original} | {source_sheet}!{source_cell or source_row}")
        details.setdefault(group, reason)
        append(evidence, (finding, original, source_sheet, source_cell, raw, job["contract_id"], migrated,
                          f"{target}{item['target_row']}", header, current, reason))

    for index, job in enumerate(jobs, 1):
        if job.get("status", "").startswith("SKIPPED"):
            totals["Skipped jobs"] += 1
            continue
        audit = job.get("audit_workbook")
        output_workbook = job.get("output_workbook")
        if not audit or not Path(audit).is_file() or not output_workbook or not Path(output_workbook).is_file():
            totals["Jobs without a saved workbook or audit"] += 1
            continue
        workbook = load_workbook(audit, read_only=True, data_only=True)
        try:
            fields = workbook["Field Comparison"] if "Field Comparison" in workbook else None
            required = {"old_value", "persisted_value", "target_col", "target_row", "treatment"}
            if fields is None or not required.issubset(next(fields.values, ())):
                totals["Jobs with incomplete audit"] += 1
                continue
            source_paths.add(local_source_path(job["source_workbook"], ROOT))
            totals["Migrated workbooks reviewed"] += 1
            issues = defaultdict(list)
            for tab in ("Review Items", "Validation Failures"):
                if tab not in workbook:
                    continue
                for row in records(workbook[tab]):
                    col, code = row.get("target_col"), row.get("issue_code")
                    if code in REVIEW_CODES or (code == "TEMPLATE_CONSISTENCY_FAILURE" and col in RCA_COLUMNS):
                        issues[(row.get("target_row"), col)].append(row)
            for item in records(fields):
                col = item.get("target_col")
                raw, current = item["old_value"], item["persisted_value"]
                if not isinstance(col, int):
                    continue
                if col == 2:
                    group = (display_value(raw), display_value(current), item["treatment"])
                    period_counts[group] += 1
                    examples.setdefault(group, f"{Path(job['source_workbook']).name} | "
                                               f"{item['source_sheet']} row {item['source_excel_row']}")
                    if blank(current):
                        totals["Blank migrated Period cells"] += 1
                cell_issues = issues.get((item["target_row"], col), ())
                if col in RCA_COLUMNS and blank(current):
                    rca_blanks[col] += 1
                    if any(row["issue_code"] == "TEMPLATE_CONSISTENCY_FAILURE" for row in cell_issues):
                        rca_required[col] += 1
                if not cell_issues and col not in calculated and blank(current) and not blank(raw):
                    treatment = item["treatment"]
                    if treatment not in EXCLUDED_TREATMENTS and item.get("category") != "intentionally blank":
                        reason = ("The source does not contain an unambiguous number"
                                  if treatment == "NUMERIC_EXTRACTION_FAILED" else item.get("reason"))
                        add_issue(job, item, {"reason": reason}, treatment)
                for issue in cell_issues:
                    finding = ("RCA_REQUIRED_BY_CHECK" if issue["issue_code"] == "TEMPLATE_CONSISTENCY_FAILURE"
                               else issue["issue_code"])
                    add_issue(job, item, issue, finding)
        finally:
            workbook.close()
        if index % 50 == 0:
            print(f"Reviewed {index}/{len(jobs)} jobs", flush=True)

    for path in sorted(source_paths):
        stage = ns["extract_source"](path, authorities)
        for group in stage["target_sheets"]:
            for record in group["records"]:
                bound = set(record.bindings.values())
                for col, (header, value) in enumerate(zip(record.headers, record.values), 1):
                    if col not in bound and not blank(header) and not blank(value):
                        name = " ".join(str(header).split())
                        extra_counts[name] += 1
                        examples.setdefault(name, f"{path.name} | {record.source_sheet}!"
                                                  f"{get_column_letter(col)}{record.source_excel_row}")

    for group, count in issue_counts.most_common():
        append(decisions, (*group, count, details[group], examples[group]))
    for group, count in period_counts.most_common():
        append(periods, (*group, count, examples[group]))
    for col in sorted(RCA_COLUMNS):
        append(rca, (get_column_letter(col), " ".join(authorities["headers"][col-1].split()),
                     rca_blanks[col], rca_required[col]))
    for name, count in extra_counts.most_common():
        append(extras, (name, count, examples[name], "The current template has no matching column"))
    for error, category in sorted(authorities["rca"].values()):
        append(choices, ("CF / CG RCA Error", error, category))
    for value in sorted(authorities["feature_values"].values()):
        append(choices, ("R / S / AO / AP feature or association", value, None))
    for value in sorted(authorities["weld_values"].values()):
        append(choices, ("V Weld Associations", value, None))
    for col, options in authorities["morphology_values"].items():
        for value in sorted(options.values()):
            append(choices, (get_column_letter(col) + " Morphology", value, None))

    summary.append(("Migration mapping review", "Current Excel results for Emma"))
    summary.append(("Generated", datetime.now().strftime("%Y-%m-%d %H:%M")))
    summary.append(("Review decisions", "Filter by field and source value to confirm mappings or flag values the template cannot represent."))
    summary.append(("Cell evidence", "Use the original workbook, sheet and cell to verify a finding. The migrated cell is on Excavation Correlation."))
    summary.append(("Blank RCA counts", "Excel Check requires main RCA fields in specific cases. Secondary RCA is optional."))
    summary.append(("Headings with no target", "Confirm whether these populated source fields need a destination."))
    summary.append(("Original source workbooks reviewed", len(source_paths)))
    summary.append(("Period cells migrated", sum(count for key, count in period_counts.items() if key[1] != "(blank)")))
    for label in ("Migrated workbooks reviewed", "Blank migrated Period cells", "Skipped jobs",
                  "Jobs without a saved workbook or audit", "Jobs with incomplete audit"):
        summary.append((label, totals[label]))
    summary.column_dimensions["A"].width = 45
    summary.column_dimensions["B"].width = 97
    for cell in summary[1]:
        cell.fill = PatternFill("solid", fgColor="203752")
        cell.font = Font(bold=True, color="FFFFFF")
    for row in summary.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    summary.freeze_panes = "A2"
    for sheet, widths in {
        decisions: (32, 12, 44, 45, 34, 10, 74, 84),
        evidence: (42, 54, 35, 15, 37, 20, 33, 17, 33, 34, 72),
        periods: (47, 23, 36, 12, 84), rca: (14, 36, 30, 36),
        extras: (38, 20, 90, 49), choices: (45, 50, 42),
    }.items():
        style(sheet, widths)
    output.parent.mkdir(parents=True, exist_ok=True)
    book.save(output)
    print(output, dict(totals), flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--register", type=Path, required=True, help="Completed Excel migration register")
    parser.add_argument("--output", type=Path, help="Defaults to migration_mapping_review.xlsx alongside the register")
    args = parser.parse_args()
    register = args.register.resolve()
    output = (args.output or register.with_name("migration_mapping_review.xlsx")).resolve()
    warnings.filterwarnings("ignore", message="Data Validation extension is not supported")
    build(register, output)


if __name__ == "__main__":
    main()
