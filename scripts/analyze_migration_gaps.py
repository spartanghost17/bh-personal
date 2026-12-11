"""Build a per-contract triage workbook from an existing migration run.

Run after the migration notebook. This reads saved audits; it does not run Excel
or change any migrated workbook.
"""

from __future__ import annotations

import argparse
import ast
from collections import Counter, defaultdict
from datetime import datetime
import json
import math
import os
from pathlib import Path
import warnings

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_REGISTER = ROOT / "discovery_output/non-laserscan/migration_master_register.xlsx"
if not DEFAULT_REGISTER.is_file():
    DEFAULT_REGISTER = ROOT / "discovery_output/optimized_migration/migration_master_register.xlsx"
DEFAULT_OUTPUT = DEFAULT_REGISTER.with_name("migration_gap_analysis.xlsx")
PERFORMANCE_COLUMNS = {"pod_i": "CL", "poi_i": "CM", "pos_i": "CN",
                       "pod": "CO", "poi": "CP", "pos": "CQ"}
OPTIONAL_DATE_NOTES = ("no info in oracle", "to be issued", "listing only",
                       "no report received", "report paut", "deepest points excel")


def date_interpretation(value):
    text = str(value or "").strip().lower()
    if any(marker in text for marker in OPTIONAL_DATE_NOTES):
        return "Optional report-date note; retain source text in audit and leave target blank"
    if "my-" in text:
        return "Likely month-name typo; ask source owner before changing the date"
    if "31-jun" in text:
        return "Invalid calendar date; ask source owner for correction"
    if text.count("/") == 2 and len(text.rsplit("/", 1)[-1]) == 2:
        return "Two-digit year; confirm century before mapping"
    return "Review source value; no date should be invented"


def records(sheet):
    iterator = sheet.values
    header = next(iterator, ())
    return (dict(zip(header, values)) for values in iterator)


def number(value):
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) else None


def performance_cause(item):
    reason = str(item.get("reason") or "")
    if "Feature input missing" in reason:
        return "Feature mapping or source value"
    if "AI NDE Peak POF category" in reason:
        return "NDE peak category inputs"
    if "no unique matching MagneScan" in reason:
        return "Specification lookup"
    if "ID/OD identification" in reason:
        return "ID/OD location"
    if "recognized technology" in reason:
        return "Technology or spec type"
    if "NDE depth" in reason:
        return "NDE depth"
    if "selected in-spec" in reason:
        return "In-spec calculation"
    return "Other performance input"


def source_unit_check(fields):
    try:
        wall, depth, percent = (fields[col] for col in (26, 29, 30))
    except KeyError:
        return None
    if "mm" not in str(wall.get("source_unit") or "").lower() or "mm" not in str(depth.get("source_unit") or "").lower():
        return None
    values = [number(item.get("old_value")) for item in (wall, depth, percent)]
    if any(value is None or value <= 0 for value in values):
        return None
    wall_value, depth_value, reported = values
    computed = depth_value / wall_value * 100
    ratio = computed / reported
    if 950 <= ratio <= 1050:
        return ("Strong unit contradiction", wall_value, depth_value, reported, computed, ratio)
    if abs(ratio - 1) > .03:
        return ("Depth percentage differs", wall_value, depth_value, reported, computed, ratio)
    return None


def review_action(causes, reviews, units, failures):
    actions = []
    if units:
        actions.append("Confirm source units before trusting depth and wall calculations")
    if causes.get("Feature mapping or source value"):
        actions.append("Approve a selectable feature mapping or supply feature type")
    if causes.get("NDE peak category inputs"):
        actions.append("Check mapped NDE peak length, width and actual wall thickness")
    if causes.get("ID/OD location"):
        actions.append("Supply field/initial/reassessed ID/OD location as the PDF rule requires")
    if causes.get("Specification lookup"):
        actions.append("Confirm diameter band and template spec table; do not guess a threshold")
    if causes.get("Technology or spec type"):
        actions.append("Confirm inspection technology and Spec Type")
    if causes.get("NDE depth"):
        actions.append("Supply the applicable NDE depth input")
    if causes.get("In-spec calculation"):
        actions.append("Check the selected template In Spec result at 80%")
    if failures.get("MISSING_CONTRACT_ID"):
        actions.append("Identify the contract in the original row and confirm its target workbook")
    if failures.get("NON_NUMERIC_MEASUREMENT"):
        actions.append("Inspect the cited source cells and supply numeric measurements or leave them blank")
    if failures.get("CALCULATION_OUTPUT_INCOMPLETE"):
        actions.append("Inspect the cited macro output and its source inputs; check clock orientation formatting")
    if reviews.get("TARGET_DROPDOWN_REVIEW_REQUIRED"):
        actions.append("Approve the source term's target dropdown mapping")
    if reviews.get("PERIOD_MONTH_REVIEW_REQUIRED"):
        actions.append("Supply a Period or ILI Receive Date; workbook year is not enough")
    if reviews.get("PERIOD_CONFLICT_OR_INVALID_QUARTER"):
        actions.append("Rerun annotated-quarter rule, then review the source note")
    if reviews.get("TEMPLATE_CONSISTENCY_FAILURE"):
        actions.append("Inspect the template Check findings and the specific required target cells")
    if reviews.get("MANUAL_RCA_REQUIRED"):
        actions.append("Confirm the RCA Category/Error pair for initial performance result zero")
    if not actions and reviews:
        actions.append("Review documented source-to-target decisions")
    return "; ".join(actions[:5])


def link(cell, path, output_dir):
    if not path:
        return
    target = Path(str(path))
    cell.value = target.name
    if target.is_file():
        cell.hyperlink = os.path.relpath(target, output_dir)
        cell.font = Font(color="0563C1", underline="single")


def style(sheet, widths, color_column=None):
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for col, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(col)].width = width
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="17324F")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    sheet.row_dimensions[1].height = 32
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=cell.column in (5, 6, 7, 8, 9, 10, 11, 12))
        if color_column:
            value = str(row[color_column-1].value or "")
            color = ("E2F0D9" if value == "PASSED" else
                     "FFF2CC" if value == "PASSED_WITH_REVIEW" else
                     "FCE4D6" if value == "FAILED_VALIDATION" else "D9EAF7")
            row[color_column-1].fill = PatternFill("solid", fgColor=color)


def build(register_path: Path, output_path: Path) -> Path:
    source = load_workbook(register_path, read_only=True, data_only=True)
    jobs = list(records(source["Contract Register"]))
    source.close()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    book = Workbook()
    overview = book.active
    overview.title = "Read me"
    overview.append(("Migration gap analysis", "Saved-run evidence; inspect the source before editing a migrated workbook"))
    overview.append(("Generated", datetime.now().strftime("%Y-%m-%d %H:%M")))
    overview.append(("Source register", str(register_path)))
    overview.append(("Scope", f"All {len(jobs)} registered jobs; converted files can have unresolved validation gaps"))
    overview.append(("Status", "No findings = saved output without recorded findings; Review items = saved output with decisions; Validation gaps = saved output with required results still unresolved"))
    overview.append(("Important", "These counts describe the saved run. Notebook rule fixes require a new migration run before outcome totals change."))
    overview.append(("Unit warning", "The source label can disagree with its values. Unit contradictions are flagged, never silently converted."))
    overview.column_dimensions["A"].width = 23
    overview.column_dimensions["B"].width = 115
    for row in overview:
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    overview["A1"].fill = PatternFill("solid", fgColor="17324F")
    overview["A1"].font = Font(bold=True, color="FFFFFF", size=15)

    gaps = book.create_sheet("Validation gaps")
    reviews_sheet = book.create_sheet("Review items")
    headers = ("Source year", "Original file", "Contract / sheet", "Status", "Migrated rows",
               "Primary code", "All validation findings", "Performance root causes (affected rows)",
               "Period / date findings", "Rule or format candidates", "Next action",
               "Original workbook", "Migrated workbook", "Detailed audit")
    gaps.append(headers)
    reviews_sheet.append(headers)
    period_sheet = book.create_sheet("Period evidence")
    period_sheet.append(("Original file", "Contract", "Source sheet", "Source row", "Source column",
                         "Source Period", "Migrated row", "Saved Period", "Treatment", "Interpretation"))
    date_sheet = book.create_sheet("Date evidence")
    date_sheet.append(("Original file", "Contract", "Source sheet", "Source row", "Source column",
                       "Source date or note", "Migrated row", "Target date column", "Saved value", "Interpretation"))
    unit_sheet = book.create_sheet("Depth unit checks")
    unit_sheet.append(("Original file", "Contract", "Source row", "Migrated row", "Assessment",
                       "Source depth", "Source wall", "Source depth %", "Depth / wall x 100", "Scale ratio",
                       "Action"))
    cause_sheet = book.create_sheet("Requirements")
    cause_sheet.append(("Input / result", "Required when", "Blank permitted when", "Evidence"))
    for item in (
        ("Period (B)", "Needed to bound template button processing", "Template Check itself does not check B; blank source with no ILI Receive Date remains unresolved", "Template VBA LastRow(Period)"),
        ("ILI Receive Date (K)", "Only as fallback when Period is blank", "Period already known", "Notebook period rule; CheckConsistency has no date check"),
        ("ILI Report Date (L), NDE Report Date (M)", "Not used by template Check or POD/POI/POS", "Yes", "CheckConsistency VBA and performance PDF"),
        ("NDE depth AD/AE or ILI depth BB", "At least one for every row", "Individual depth cells can be blank", "CheckConsistency VBA"),
        ("Reassessed ILI depth/length/width BU/BV/BW", "Each required by Check; blank reassessed source means copy initial value", "Zero only in documented FP/FN exceptions", "CheckConsistency VBA; Emma carry-forward instruction"),
        ("NDE Peak POF Category AI", "Metal-loss POD needs an approved POF category", "Non-metal-loss rules can exclude it", "Performance PDF; NDE POF button uses AJ, AK, Z"),
        ("ID/OD AB, AY, BR", "POI identification when feature is otherwise eligible", "Excluded POI/false-negative/below-spec cases", "Performance PDF sections 4-6"),
        ("RCA Category/Error CE/CF", "Initial POD, POI or POS equals zero", "Other initial result patterns", "CheckConsistency VBA"),
        ("POD/POI/POS CL:CQ", "All six must be -1, 0 or 1", "Never, according to PDF and Check", "Performance PDF section 7; CheckConsistency VBA"),
        ("Pipe type Q and weld association V", "Used for spec selection", "Blank Q treated as welded; blank V as pipe body by documented rules", "Performance PDF section 4"),
    ):
        cause_sheet.append(item)

    status_counts = Counter()
    failure_counts = Counter()
    cause_job_counts = Counter()
    unit_contradictions = 0
    for index, job in enumerate(jobs, 1):
        status = str(job.get("status") or "")
        status_counts[status] += 1
        if status == "FAILED_VALIDATION":
            failure_counts[str(job.get("failure_code") or "")] += 1
        audit_path = Path(str(job.get("audit_workbook"))) if job.get("audit_workbook") else None
        if audit_path is None or not audit_path.is_file():
            continue
        audit = load_workbook(audit_path, read_only=True, data_only=True)
        failures = list(records(audit["Validation Failures"])) if "Validation Failures" in audit else []
        review_items = list(records(audit["Review Items"])) if "Review Items" in audit else []
        failure_codes = Counter(str(item.get("issue_code")) for item in failures if item.get("issue_code"))
        review_codes = Counter(str(item.get("issue_code")) for item in review_items if item.get("issue_code"))
        field_by_row = defaultdict(dict)
        if "Field Comparison" in audit:
            for item in records(audit["Field Comparison"]):
                col = item.get("target_col")
                row = item.get("target_row")
                if col in (11, 12, 13) and item.get("treatment") in ("REVIEW_REQUIRED_LEFT_BLANK", "OPTIONAL_DATE_SOURCE_NOTE"):
                    date_sheet.append((Path(str(job.get("source_workbook"))).name, job.get("contract_id"),
                                       item.get("source_sheet"), item.get("source_excel_row"),
                                       get_column_letter(item["source_column"]) if isinstance(item.get("source_column"), int) else "",
                                       item.get("old_value"), row, get_column_letter(col),
                                       item.get("persisted_value"), date_interpretation(item.get("old_value"))))
                if col in (2, 26, 29, 30) and isinstance(row, int):
                    field_by_row[row][col] = item
                    if col == 2 and item.get("treatment") in ("REVIEW_REQUIRED_LEFT_BLANK", "ILI_RECEIVE_DATE_FALLBACK", "YEAR_ONLY_PERIOD_JANUARY", "PERIOD_ANNOTATION_IGNORED"):
                        raw = item.get("old_value")
                        treatment = item.get("treatment")
                        interpretation = ("Quarter with trailing note can be mapped under updated rule" if raw and "(" in str(raw) and "Q" in str(raw).upper() else
                                          "January is provisional, not a validation failure" if treatment == "YEAR_ONLY_PERIOD_JANUARY" else
                                          "Use ILI Receive Date fallback" if treatment == "ILI_RECEIVE_DATE_FALLBACK" else
                                          "No Period or usable ILI Receive Date")
                        period_sheet.append((Path(str(job.get("source_workbook"))).name, job.get("contract_id"),
                                             item.get("source_sheet"), item.get("source_excel_row"),
                                             get_column_letter(item["source_column"]) if isinstance(item.get("source_column"), int) else "",
                                             raw, row, item.get("persisted_value"), treatment, interpretation))
        units = []
        for row_number, fields in field_by_row.items():
            check = source_unit_check(fields)
            if check:
                kind, wall, depth, percent, computed, ratio = check
                if kind == "Strong unit contradiction":
                    unit_contradictions += 1
                    units.append(row_number)
                unit_sheet.append((Path(str(job.get("source_workbook"))).name, job.get("contract_id"),
                                   fields[29].get("source_excel_row"), row_number, kind,
                                   depth, wall, percent, round(computed, 3), round(ratio, 3),
                                   ("Inferred mils/inches were converted; confirm source units" if fields[29].get("treatment") == "INFERRED_MILS_TO_MM"
                                    else "Confirm source units; do not infer a conversion") if kind == "Strong unit contradiction"
                                   else "Check whether reported % reflects an older assessment"))
        affected = defaultdict(set)
        if "Performance Evidence" in audit:
            for item in records(audit["Performance Evidence"]):
                if item.get("status") == "MISSING_REQUIRED_INPUT":
                    affected[performance_cause(item)].add(item.get("target_excel_row"))
        causes = Counter({name: len(rows) for name, rows in affected.items()})
        for name in causes:
            cause_job_counts[name] += 1
        candidates = []
        if review_codes.get("PERIOD_CONFLICT_OR_INVALID_QUARTER") and any(
                "Q4_2024 (Ruled out JM - Dec19)" in str(fields.get(2, {}).get("old_value"))
                for fields in field_by_row.values()):
            candidates.append("Annotated quarter parser updated; rerun needed")
        if review_codes.get("DATE_FORMAT_REVIEW_REQUIRED"):
            candidates.append("Optional report-date notes can be left blank with audit provenance")
        if units:
            candidates.append(f"{len(units)} strong unit contradictions; source authority needed")
        if failure_codes.get("CALCULATION_OUTPUT_INCOMPLETE") and any(
                item.get("target_col") in (25, 49) for item in failures):
            candidates.append("Check Excel clock fractions in orientation source")
        if causes.get("Specification lookup"):
            candidates.append("Check conflicting template spec labels or unsupported diameter")
        label = "; ".join(candidates)
        source_parts = Path(str(job.get("source_workbook") or "")).parts
        source_year = next((part for part in source_parts if part in {"2023", "2024", "2025"}), "")
        row = [source_year,
               Path(str(job.get("source_workbook"))).name if job.get("source_workbook") else "",
               f"{job.get('contract_id') or '(missing contract)'} / {job.get('source_worksheets') or ''}",
               status, job.get("output_rows"), job.get("failure_code"),
               "; ".join(f"{name}: {count}" for name, count in failure_codes.most_common()),
               "; ".join(f"{name}: {count}" for name, count in causes.most_common()),
               "; ".join(f"{name}: {count}" for name, count in review_codes.most_common()
                         if name.startswith(("PERIOD_", "DATE_"))),
               label, review_action(causes, review_codes, units, failure_codes), "", "", ""]
        target_sheet = gaps if status == "FAILED_VALIDATION" else reviews_sheet if status == "PASSED_WITH_REVIEW" else None
        if target_sheet:
            target_sheet.append(row)
            line = target_sheet.max_row
            for column, path in ((12, job.get("source_workbook")), (13, job.get("output_workbook")), (14, job.get("audit_workbook"))):
                link(target_sheet.cell(line, column), path, output_path.parent)
        audit.close()
        if index % 50 == 0:
            print(f"Audited {index}/{len(jobs)}", flush=True)

    overview.append(("Jobs by status", ", ".join(f"{name}: {count}" for name, count in status_counts.items())))
    overview.append(("Validation primary codes", ", ".join(f"{name}: {count}" for name, count in failure_counts.items())))
    overview.append(("Performance cause jobs", ", ".join(f"{name}: {count}" for name, count in cause_job_counts.most_common())))
    overview.append(("Strong source-unit contradictions", unit_contradictions))
    for sheet in (gaps, reviews_sheet):
        style(sheet, [13, 51, 32, 21, 15, 31, 38, 62, 45, 68, 90, 33, 33, 33], 4)
    style(period_sheet, [45, 19, 36, 15, 15, 42, 15, 20, 28, 77])
    style(date_sheet, [45, 19, 36, 15, 15, 50, 15, 18, 20, 77])
    style(unit_sheet, [45, 19, 15, 15, 25, 18, 18, 18, 21, 14, 67])
    style(cause_sheet, [43, 70, 70, 56])
    book.save(output_path)
    return output_path


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--register", type=Path, default=DEFAULT_REGISTER)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()
    warnings.filterwarnings("ignore", message="Data Validation extension is not supported")
    print(build(args.register, args.output), flush=True)


if __name__ == "__main__":
    main()
