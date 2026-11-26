"""Build a concise, reproducible Excel progress report for the migration batch."""

from __future__ import annotations

import argparse
import csv
import json
import re
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink


YEARS = (2023, 2024, 2025)
BLUE = "17365D"
WHITE = "FFFFFF"
PALETTE = {
    "Converted - accepted": "D9EAD3",
    "Converted - business review": "FFF2CC",
    "Converted - data follow-up": "FCE4D6",
    "Technical conversion failure": "F4CCCC",
    "Excluded from scope": "D9E2F3",
}
WORK_STATES = ("Done", "In progress", "Ready for review", "Ready for data follow-up", "Blocked", "Not started", "Excluded")
STATE_COLORS = {
    "Done": "D9EAD3",
    "In progress": "CFE2F3",
    "Ready for review": "FFF2CC",
    "Ready for data follow-up": "FCE4D6",
    "Blocked": "FCE4D6",
    "Not started": "E7E6E6",
    "Excluded": "D9E2F3",
}


def _year(path: str) -> int | None:
    match = re.search(r"[\\/](202[3-5])[\\/]", str(path))
    return int(match.group(1)) if match else None


def _is_laserscan(path: Path | str) -> bool:
    return any(part.casefold().replace("-", "").replace(" ", "").startswith("laserscan")
               for part in Path(path).parts)


def _file_readiness(jobs: list[dict]) -> tuple[str, str]:
    if not jobs:
        return "Red", "Not started"
    statuses = {str(job.get("status") or "") for job in jobs}
    if statuses == {"SKIPPED_NOT_CORRELATION_SOURCE"}:
        return "Excluded", "Outside correlation scope"
    if any(status.startswith("FAILED") for status in statuses):
        return "Red", "Converted with data follow-up or technical failure"
    if "PASSED_WITH_REVIEW" in statuses:
        return "Amber", "Converted; business review pending"
    if statuses == {"PASSED"}:
        return "Green", "Converted; no recorded review items"
    return "Red", "Not yet converted"


def _migrated_features(jobs: list[dict]) -> int:
    return sum(int(job.get("output_rows") or 0) for job in jobs
               if job.get("status") in {"PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION"})


def _source_inventory(data_root: Path, jobs: list[dict]) -> list[dict]:
    """Count physical workbooks once, even when they contain many contract jobs."""
    by_path: dict[str, dict] = {}
    for year in YEARS:
        for path in (data_root / str(year)).rglob("*"):
            if path.is_file() and path.suffix.casefold() in {".xlsx", ".xlsm", ".xlsb"} and not path.name.startswith("~$"):
                resolved = str(path.resolve())
                by_path[resolved.casefold()] = {"year": year, "path": resolved, "jobs": []}
    for job in jobs:
        source = str(job.get("source_workbook") or "")
        if not source:
            continue
        resolved = str(Path(source).resolve())
        key = resolved.casefold()
        by_path.setdefault(key, {"year": _year(source), "path": resolved, "jobs": []})["jobs"].append(job)
    return sorted(by_path.values(), key=lambda item: (item["year"] or 0, item["path"].casefold()))


def _build_meeting_charts(book: Workbook, inventory: list[dict], register: Path) -> None:
    sheet = book.create_sheet("Meeting Charts", 0)
    sheet.sheet_view.showGridLines = False
    for column in "ABCDEFGHIJKLMNOP":
        sheet.column_dimensions[column].width = 15
    sheet.column_dimensions["A"].width = 26
    sheet.merge_cells("A1:P1")
    sheet["A1"] = "DIGDB | File readiness and migrated features"
    sheet["A1"].font = Font(size=19, bold=True, color=WHITE)
    sheet["A1"].fill = PatternFill("solid", fgColor=BLUE)
    sheet.row_dimensions[1].height = 34
    sheet.merge_cells("A2:P2")
    sheet["A2"] = ("Latest register: " + datetime.fromtimestamp(register.stat().st_mtime).strftime("%d %b %Y %H:%M")
                   + " | One source workbook counts as one file; one output data row counts as one feature.")
    sheet["A2"].font = Font(italic=True, color="44546A")
    sheet.row_dimensions[2].height = 26

    by_type = {name: [item for item in inventory if _is_laserscan(item["path"]) == (name == "LaserScan")]
               for name in ("LaserScan", "Non-LaserScan")}
    for col, value in enumerate(("File type", "Physical files", "Green", "Amber", "Red", "Excluded", "Ready %", "Migrated features", "Jobs"), 1):
        cell = sheet.cell(4, col, value)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.font = Font(color=WHITE, bold=True)
    for row, name in enumerate(("LaserScan", "Non-LaserScan"), 5):
        files = by_type[name]
        counts = Counter(_file_readiness(item["jobs"])[0] for item in files)
        eligible = sum(counts[color] for color in ("Green", "Amber", "Red"))
        values = (name, len(files), counts["Green"], counts["Amber"], counts["Red"], counts["Excluded"],
                  counts["Green"] / eligible if eligible else 0,
                  sum(_migrated_features(item["jobs"]) for item in files), sum(len(item["jobs"]) for item in files))
        for col, value in enumerate(values, 1):
            sheet.cell(row, col, value)
        sheet.cell(row, 7).number_format = "0.0%"
    sheet["A8"] = "Green: converted without review | Amber: converted, business review needed | Red: data follow-up, technical issue, or not started."
    sheet.merge_cells("A8:P8")
    sheet["A9"] = "Excluded files count in the physical file mix but not the readiness percentage. Feature counts come from register output_rows."
    sheet.merge_cells("A9:P9")
    for row in (8, 9):
        sheet.cell(row, 1).font = Font(italic=True, color="44546A")

    pie = PieChart()
    pie.title = "Source workbooks by type"
    pie.add_data(Reference(sheet, min_col=2, min_row=4, max_row=6), titles_from_data=True)
    pie.set_categories(Reference(sheet, min_col=1, min_row=5, max_row=6))
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showVal = True
    pie.dataLabels.showPercent = True
    pie.dataLabels.showCatName = True
    pie.width, pie.height = 15, 9
    sheet.add_chart(pie, "A12")

    sheet["A30"] = "Readiness by file type"
    for col, name in enumerate(("File type", "Green", "Amber", "Red"), 1):
        sheet.cell(31, col, name)
        sheet.cell(31, col).fill = PatternFill("solid", fgColor=BLUE)
        sheet.cell(31, col).font = Font(color=WHITE, bold=True)
    for row, name in enumerate(("LaserScan", "Non-LaserScan"), 32):
        files = by_type[name]
        counts = Counter(_file_readiness(item["jobs"])[0] for item in files)
        denominator = sum(counts[color] for color in ("Green", "Amber", "Red"))
        sheet.cell(row, 1, name)
        for col, color in enumerate(("Green", "Amber", "Red"), 2):
            cell = sheet.cell(row, col, counts[color] / denominator if denominator else 0)
            cell.number_format = "0.0%"
    readiness = BarChart()
    readiness.type = "bar"
    readiness.grouping = "stacked"
    readiness.overlap = 100
    readiness.title = "File readiness by type (%)"
    readiness.x_axis.title = "Share of eligible files"
    readiness.add_data(Reference(sheet, min_col=2, max_col=4, min_row=31, max_row=33), titles_from_data=True)
    readiness.set_categories(Reference(sheet, min_col=1, min_row=32, max_row=33))
    for series, color in zip(readiness.series, ("70AD47", "FFC000", "E06666")):
        series.graphicalProperties.solidFill = color
    _add_labels(readiness)
    readiness.dataLabels.numFmt = "0%"
    readiness.width, readiness.height = 19, 10
    sheet.add_chart(readiness, "I12")

    features = BarChart()
    features.title = "Migrated feature rows by file type"
    features.y_axis.title = "Output data rows"
    features.add_data(Reference(sheet, min_col=8, min_row=4, max_row=6), titles_from_data=True)
    features.set_categories(Reference(sheet, min_col=1, min_row=5, max_row=6))
    _add_labels(features)
    features.width, features.height = 18, 10
    sheet.add_chart(features, "A36")
    sheet.freeze_panes = "A4"


def _build_file_readiness(book: Workbook, inventory: list[dict]) -> None:
    sheet = book.create_sheet("File Readiness")
    sheet.append(("Year", "Type", "Source workbook", "Readiness", "Reason", "Jobs", "Migrated features", "Source path"))
    for item in inventory:
        readiness, reason = _file_readiness(item["jobs"])
        sheet.append((item["year"], "LaserScan" if _is_laserscan(item["path"]) else "Non-LaserScan",
                      Path(item["path"]).name, readiness, reason, len(item["jobs"]),
                      _migrated_features(item["jobs"]), item["path"]))
    _style_table(sheet, [9, 19, 65, 16, 58, 10, 20, 110])
    for row in sheet.iter_rows(min_row=2):
        readiness = row[3].value
        row[3].fill = PatternFill("solid", fgColor={"Green": "D9EAD3", "Amber": "FFF2CC", "Red": "F4CCCC", "Excluded": "D9E2F3"}[readiness])
        row[7].hyperlink = Path(row[7].value).as_uri()
        row[7].style = "Hyperlink"


def _category(status: str) -> str:
    if status == "PASSED":
        return "Converted - accepted"
    if status == "PASSED_WITH_REVIEW":
        return "Converted - business review"
    if status == "FAILED_VALIDATION":
        return "Converted - data follow-up"
    if status.startswith("FAILED"):
        return "Technical conversion failure"
    return "Excluded from scope"


def _action(status: str, code: str) -> str:
    if status == "PASSED":
        return "Ready for sign-off"
    if status == "PASSED_WITH_REVIEW":
        return "Resolve documented business review items"
    if code == "TARGET_SCHEMA_CONSISTENCY_FAILURE":
        return "Review highlighted cells and calculation audit; confirm required inputs with Emma"
    if code in ("PERFORMANCE_OUTPUT_INCOMPLETE", "CALCULATION_OUTPUT_INCOMPLETE"):
        return "Supply missing calculation inputs or agree an exception with Emma"
    if status.startswith("FAILED"):
        return "Investigate technical error, then rerun"
    return "Run migration"


def _work_state(status: str) -> str:
    if status == "PASSED":
        return "Done"
    if status == "PASSED_WITH_REVIEW":
        return "Ready for review"
    if status == "FAILED_VALIDATION":
        return "Ready for data follow-up"
    if status == "SKIPPED_NOT_CORRELATION_SOURCE":
        return "Excluded"
    if status.startswith("FAILED"):
        return "Blocked"
    return "Not started"


def _suggested_role(status: str, code: str) -> str:
    if status == "PASSED":
        return "John / approver"
    if status == "PASSED_WITH_REVIEW":
        return "Emma / business reviewer"
    if code == "TARGET_SCHEMA_CONSISTENCY_FAILURE":
        return "Source data owner + Emma"
    if code in ("PERFORMANCE_OUTPUT_INCOMPLETE", "CALCULATION_OUTPUT_INCOMPLETE"):
        return "Source data owner + Emma"
    if status.startswith("FAILED"):
        return "Migration team"
    return "Migration team"


def _job_key(year, source, contract, route) -> tuple[str, str, str, str]:
    return str(year or ""), str(source or ""), str(contract or ""), str(route or "")


def _existing_assignments(path: Path) -> tuple[dict, dict]:
    """Keep manually entered work states and owners when the report is rebuilt."""
    if not path.is_file():
        return {}, {}
    try:
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            jobs, lasers = {}, {}
            if "Job Tracker" in book:
                rows = book["Job Tracker"].values
                header = {name: index for index, name in enumerate(next(rows, ())) if name}
                if all(name in header for name in ("Year", "Source file", "Contract / sheet", "Route", "Status", "Outcome", "Work state", "Assigned to")):
                    for row in rows:
                        key = _job_key(*(row[header[name]] for name in ("Year", "Source file", "Contract / sheet", "Route")))
                        jobs[key] = (row[header["Status"]], row[header["Outcome"]], row[header["Work state"]], row[header["Assigned to"]])
            if "LaserScan Inventory" in book:
                rows = book["LaserScan Inventory"].values
                header = {name: index for index, name in enumerate(next(rows, ())) if name}
                if all(name in header for name in ("Source path", "Work state", "Assigned to")):
                    for row in rows:
                        lasers[str(row[header["Source path"]] or "")] = (row[header["Work state"]], row[header["Assigned to"]])
            return jobs, lasers
        finally:
            book.close()
    except (OSError, ValueError, KeyError):
        return {}, {}


def _add_state_validation(sheet, column: int) -> None:
    validation = DataValidation(type="list", formula1='"' + ",".join(WORK_STATES) + '"')
    validation.error = "Choose a work state from the list"
    validation.errorTitle = "Invalid work state"
    validation.showErrorMessage = True
    sheet.add_data_validation(validation)
    if sheet.max_row >= 2:
        validation.add(f"{get_column_letter(column)}2:{get_column_letter(column)}{sheet.max_row}")


def _add_labels(chart: BarChart) -> None:
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True


def _read_register(path: Path) -> list[dict]:
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = book["Contract Register"]
        rows = sheet.iter_rows(values_only=True)
        headers = [str(value or "") for value in next(rows)]
        return [dict(zip(headers, row)) for row in rows if any(value is not None for value in row)]
    finally:
        book.close()


def _top_target_findings(job: dict) -> str:
    if job.get("migration_route") != "TARGET_SCHEMA_CALCULATION_ONLY":
        return ""
    audit = job.get("audit_workbook")
    if not audit:
        return ""
    path = Path(str(audit)).parent / "logs" / "target_result.json"
    if not path.is_file():
        return ""
    try:
        issues = json.loads(path.read_text(encoding="utf-8")).get("consistency_issues", [])
    except (OSError, ValueError):
        return ""
    counts = Counter((item.get("target_col"), item.get("reason")) for item in issues)
    return "; ".join(
        f"{get_column_letter(int(column))} {reason} ({count} {'cell' if count == 1 else 'cells'})"
        for (column, reason), count in counts.most_common(3) if column
    )


def _effective_failure_code(job: dict) -> str:
    """Display performance-only target failures accurately in older registers."""
    code = str(job.get("failure_code") or "")
    if code != "TARGET_SCHEMA_CONSISTENCY_FAILURE" or job.get("migration_route") != "TARGET_SCHEMA_CALCULATION_ONLY":
        return code
    audit = job.get("audit_workbook")
    if not audit:
        return code
    result_path = Path(str(audit)).parent / "logs" / "target_result.json"
    try:
        result = json.loads(result_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return code
    if "consistency_issues" in result and not result["consistency_issues"]:
        return "PERFORMANCE_OUTPUT_INCOMPLETE"
    return code


def _issue_tag(finding: dict) -> str:
    reason = str(finding.get("Reason") or "")
    column = str(finding.get("Migrated column name") or "")
    if "ID/OD identification input missing" in reason:
        return "ID/OD identification input"
    if "Main RCA Category" in reason:
        return "Main RCA Category"
    if "Main RCA Error" in reason:
        return "Main RCA Error"
    if "Peak LENGTH Reassessed" in reason:
        return "Peak LENGTH Reassessed"
    if "Peak WIDTH Reassessed" in reason:
        return "Peak WIDTH Reassessed"
    if "ILI Final Peak Depth" in reason:
        return "ILI Final Peak Depth"
    if column:
        return column
    return str(finding.get("Finding code") or "Other issue")


def _finding_summaries(emma_root: Path) -> tuple[dict, Counter, dict]:
    """Summarise exact validation findings without calling dependent outputs source gaps."""
    summaries: dict[tuple[str, str, str], dict] = {}
    theme_rows: Counter = Counter()
    theme_jobs: dict[str, set] = {}
    if not emma_root.is_dir():
        return summaries, theme_rows, theme_jobs
    for path in emma_root.rglob("*_migration_findings.csv"):
        with path.open("r", encoding="utf-8-sig", newline="") as stream:
            for finding in csv.DictReader(stream):
                if finding.get("Finding type") != "Validation":
                    continue
                key = (str(finding.get("Year") or ""), str(finding.get("Original file") or ""), str(finding.get("Contract") or ""))
                item = summaries.setdefault(key, {"cells": set(), "tags": Counter(), "finding_rows": 0})
                item["finding_rows"] += 1
                cell = str(finding.get("Migrated cell") or "").strip()
                if cell:
                    item["cells"].add(cell)
                names = [name.strip() for name in str(finding.get("Missing input names") or "").split(";") if name.strip()]
                for tag in set(names or [_issue_tag(finding)]):
                    item["tags"][tag] += 1
                    theme_rows[tag] += 1
                    theme_jobs.setdefault(tag, set()).add(key)
    return summaries, theme_rows, theme_jobs


def _style_table(sheet, widths: list[int], *, status_column: int | None = None) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.font = Font(color=WHITE, bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    sheet.row_dimensions[1].height = 30
    for index, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    if status_column:
        for row in sheet.iter_rows(min_row=2):
            category = row[status_column - 1].value
            if category in PALETTE or category in STATE_COLORS:
                row[status_column - 1].fill = PatternFill("solid", fgColor=PALETTE.get(category, STATE_COLORS.get(category)))


def _build_progress_board(book: Workbook, tracker, laser_sheet, register: Path) -> None:
    """A meeting-ready snapshot; source outcomes and manual assignments stay distinct."""
    board = book.create_sheet("Progress Board", 0)
    board.sheet_view.showGridLines = False
    for col in range(1, 16):
        board.column_dimensions[get_column_letter(col)].width = 15
    board.row_dimensions[1].height = 34
    board.merge_cells("A1:O1")
    board["A1"] = "DIGDB | Conversion progress and data follow-up"
    board["A1"].font = Font(size=20, bold=True, color=WHITE)
    board["A1"].fill = PatternFill("solid", fgColor=BLUE)
    board.merge_cells("A2:O2")
    board["A2"] = ("Snapshot from the master register, "
                   + datetime.fromtimestamp(register.stat().st_mtime).strftime("%d %b %Y %H:%M")
                   + ". Counts are jobs except the LaserScan card, which counts source workbooks.")
    board["A2"].font = Font(color="44546A", italic=True)
    board.row_dimensions[2].height = 25

    job_rows = list(tracker.iter_rows(min_row=2, values_only=True))
    laser_rows = list(laser_sheet.iter_rows(min_row=2, values_only=True))
    job_states = Counter(str(row[15] or "") for row in job_rows)
    laser_states = Counter(str(row[4] or "") for row in laser_rows)
    unassigned = sum(row[16] in (None, "", "Unassigned") for row in job_rows) + sum(
        row[5] in (None, "", "Unassigned") for row in laser_rows)
    technical = sum(str(row[4] or "").startswith("FAILED_TECHNICAL") for row in job_rows)
    converted = sum(row[4] in ("PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION") for row in job_rows)
    target_updates = sum(row[3] == "TARGET_SCHEMA_CALCULATION_ONLY" and row[4] in ("PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION") for row in job_rows)
    legacy_conversions = converted - target_updates

    cards = (
        (1, "OUTPUTS PRODUCED", converted, "All eligible Non-LaserScan jobs have an output", "Migration team", "Hand off converted workbooks" , "D9EAD3"),
        (4, "BUSINESS REVIEW", sum(row[4] == "PASSED_WITH_REVIEW" for row in job_rows), "Converted; review items remain", "Emma / business reviewer", "Decide documented exceptions", "FFF2CC"),
        (7, "DATA FOLLOW-UP", sum(row[4] == "FAILED_VALIDATION" for row in job_rows), "Converted; inputs or rules need attention", "Source data owner + Emma", "Use ranked Data Follow-Up sheet", "FCE4D6"),
        (10, "TECHNICAL FAILURES", technical, "Conversion or automation failures", "Migration team", "Investigate and rerun if any appear", "F4CCCC"),
        (13, "LASERSCAN BACKLOG", laser_states["Not started"], "Source workbooks not yet processed", "Migration team", "Plan mapping and pilot", "E7E6E6"),
    )
    for start, title, count, detail, role, next_step, color in cards:
        end = start + 2
        a, b = get_column_letter(start), get_column_letter(end)
        for r1, r2, value, size in ((4, 4, title, 11), (5, 7, count, 30),
                                    (8, 10, detail, 12), (11, 12, f"Next: {next_step}", 10),
                                    (13, 14, f"Suggested: {role}", 10)):
            board.merge_cells(f"{a}{r1}:{b}{r2}")
            cell = board[f"{a}{r1}"]
            cell.value = value
            cell.fill = PatternFill("solid", fgColor=color)
            cell.font = Font(bold=r1 <= 7, size=size, color=BLUE)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = Border(bottom=Side(style="thin", color="FFFFFF"))
    for row in range(4, 15):
        board.row_dimensions[row].height = 20

    board.merge_cells("A16:O16")
    board["A16"] = (f"Produced: {converted}/{converted + technical} eligible jobs"
                     f"  |  Legacy conversions: {legacy_conversions}  |  Existing-schema calculation updates: {target_updates}"
                     f"  |  Excluded source: {job_states['Excluded']}  |  Named owners unassigned: {unassigned}")
    board["A16"].font = Font(bold=True, color=WHITE)
    board["A16"].fill = PatternFill("solid", fgColor=BLUE)
    board.row_dimensions[16].height = 25
    board.merge_cells("A17:O17")
    board["A17"] = "Data follow-up is not a failed conversion. For missing-data priorities, use Data Follow-Up and Missing Data Themes. Work state and Assigned to are editable in the detail sheets; regenerate to refresh this board."
    board["A17"].alignment = Alignment(wrap_text=True, vertical="center")
    board["A17"].font = Font(color="44546A", italic=True)
    board.row_dimensions[17].height = 30

    board.append([])  # Keep the work queue visually separate from the cards.
    headers = ("Stage", "Items", "What needs to happen", "Suggested handoff", "Named owner")
    spans = ((1, 3), (4, 4), (5, 9), (10, 12), (13, 15))
    for (start, end), label in zip(spans, headers):
        a, b = get_column_letter(start), get_column_letter(end)
        board.merge_cells(f"{a}20:{b}20")
        cell = board.cell(20, start, label)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.font = Font(color=WHITE, bold=True)
    queue = (
        ("Converted", converted, "Converted output available; acceptance and data review are separate", "Migration team"),
        ("Business review", sum(row[4] == "PASSED_WITH_REVIEW" for row in job_rows), "Resolve audit review items and decide acceptance", "Emma / business reviewer"),
        ("Data follow-up: legacy", sum(row[6] == "PERFORMANCE_OUTPUT_INCOMPLETE" for row in job_rows), "Provide missing performance inputs or agree exceptions", "Source data owner + Emma"),
        ("Data follow-up: existing schema", sum(row[6] == "TARGET_SCHEMA_CONSISTENCY_FAILURE" for row in job_rows), "Review reassessed dimensions, ID/OD and RCA inputs", "Source data owner + Emma"),
        ("Confirmed in progress", job_states["In progress"] + laser_states["In progress"], "Continue assigned work; the register does not track live activity", "Assigned owner"),
        ("LaserScan backlog", laser_states["Not started"], "Plan source mapping and first pilot", "Migration team"),
        ("Excluded", job_states["Excluded"], "Confirm this file is outside correlation scope", "Migration team"),
    )
    for number, (stage, count, action, role) in enumerate(queue, 21):
        values = (stage, count, action, role, "See detail sheets")
        for (start, end), value in zip(spans, values):
            a, b = get_column_letter(start), get_column_letter(end)
            board.merge_cells(f"{a}{number}:{b}{number}")
            cell = board.cell(number, start, value)
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            cell.fill = PatternFill("solid", fgColor="F2F5F9" if number % 2 else WHITE)
            if start == 4:
                cell.font = Font(bold=True, color=BLUE)
        board.row_dimensions[number].height = 36
    board.merge_cells("A29:O29")
    board["A29"] = "Source outcome is separate from work state: a generated workbook may still need data or business review. The register does not record live activity or named ownership."
    board["A29"].alignment = Alignment(wrap_text=True)
    board["A29"].font = Font(italic=True, color="44546A")
    board.row_dimensions[29].height = 32
    board.merge_cells("A31:O31")
    board["A31"] = "First five items in each lane | click a card to open its detail row"
    board["A31"].font = Font(bold=True, size=13, color=BLUE)
    lanes = (
        (1, "Done", [(n, row, "Job Tracker") for n, row in enumerate(job_rows, 2) if row[15] == "Done"]),
        (4, "In progress", [(n, row, "Job Tracker") for n, row in enumerate(job_rows, 2) if row[15] == "In progress"] +
         [(n, row, "LaserScan Inventory") for n, row in enumerate(laser_rows, 2) if row[4] == "In progress"]),
        (7, "Ready for review", [(n, row, "Job Tracker") for n, row in enumerate(job_rows, 2) if row[15] == "Ready for review"]),
        (10, "Ready for data follow-up", [(n, row, "Job Tracker") for n, row in enumerate(job_rows, 2) if row[15] == "Ready for data follow-up"]),
        (13, "Not started", [(n, row, "LaserScan Inventory") for n, row in enumerate(laser_rows, 2) if row[4] == "Not started"]),
    )
    for start, state, items in lanes:
        a, b = get_column_letter(start), get_column_letter(start + 2)
        board.merge_cells(f"{a}32:{b}32")
        board[f"{a}32"] = f"{state.upper()}  {len(items)}"
        board[f"{a}32"].fill = PatternFill("solid", fgColor=STATE_COLORS[state])
        board[f"{a}32"].font = Font(bold=True, color=BLUE)
        for row_number, (detail_row, item, sheet_name) in enumerate(items[:5], 33):
            board.merge_cells(f"{a}{row_number}:{b}{row_number}")
            cell = board[f"{a}{row_number}"]
            if sheet_name == "Job Tracker":
                title = f"{item[0]} / {item[2]}"
                cause = item[6] or item[4]
                owner = item[16]
            else:
                title, cause, owner = f"{item[0]} / {item[1]}", "LaserScan pilot pending", item[5]
            cell.value = f"{title}\n{cause}\nOwner: {owner}"
            cell.fill = PatternFill("solid", fgColor="F2F5F9")
            cell.font = Font(color="0563C1", size=10)
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet_name}'!A{detail_row}", tooltip="Open detail row")
        board.merge_cells(f"{a}38:{b}38")
        board[f"{a}38"] = f"{max(0, len(items) - 5)} more in detail sheets"
        board[f"{a}38"].font = Font(italic=True, color="44546A")
    for row in range(33, 38):
        board.row_dimensions[row].height = 52
    board.freeze_panes = "A4"
    board.print_options.horizontalCentered = True
    board.sheet_properties.pageSetUpPr.fitToPage = True
    board.page_setup.fitToWidth = 1
    board.page_setup.fitToHeight = 1


def build_progress_tracker(register: Path, data_root: Path, output: Path) -> Path:
    """Report job status, physical file readiness, and migrated feature counts."""
    register, data_root, output = Path(register), Path(data_root), Path(output)
    previous_jobs, previous_lasers = _existing_assignments(output)
    all_jobs = [row for row in _read_register(register) if _year(row.get("source_workbook") or "") in YEARS]
    jobs = [row for row in all_jobs if not _is_laserscan(str(row.get("source_workbook") or ""))]
    inventory = _source_inventory(data_root, all_jobs)
    finding_summaries, theme_rows, theme_jobs = _finding_summaries(register.parent.parent / "emma-review")
    lasers = []
    for item in inventory:
        if _is_laserscan(item["path"]):
            readiness, _ = _file_readiness(item["jobs"])
            lasers.append((item["year"], Path(item["path"]).name, item["path"], readiness,
                           _migrated_features(item["jobs"])))
    lasers.sort()

    book = Workbook()
    summary = book.active
    summary.title = "Executive Summary"
    summary.sheet_view.showGridLines = False
    summary.column_dimensions["A"].width = 34
    for column in "BCDEFGH":
        summary.column_dimensions[column].width = 20
    summary["A1"] = "DigDB migration progress | 2023–2025"
    summary["A1"].font = Font(size=18, bold=True, color=WHITE)
    summary["A1"].fill = PatternFill("solid", fgColor=BLUE)
    summary.merge_cells("A1:H1")
    summary.row_dimensions[1].height = 32
    summary["A2"], summary["B2"] = "Register updated", datetime.fromtimestamp(register.stat().st_mtime).strftime("%d %b %Y %H:%M")
    summary["A3"], summary["B3"] = "Register version", max((str(row.get("notebook_version") or "") for row in jobs), default="Unknown")
    summary["A4"], summary["B4"] = "Scope", "2023–2025 source workbooks only"
    summary["A5"], summary["B5"] = "Counting rule", "Jobs; a multi-contract target sheet is one job"
    categories = Counter(_category(str(row.get("status") or "")) for row in jobs)
    summary["A7"], summary["B7"] = "Non-LaserScan jobs in register", len(jobs)
    for index, category in enumerate(PALETTE, 8):
        summary.cell(index, 1, category)
        summary.cell(index, 2, categories[category])
        summary.cell(index, 2).fill = PatternFill("solid", fgColor=PALETTE[category])
    summary["A14"], summary["B14"] = "LaserScan Excel workbooks", len(lasers)
    laser_readiness = Counter(item[3] for item in lasers)
    summary["A15"], summary["B15"] = "LaserScan processing", (
        f"{laser_readiness['Green']} green / {laser_readiness['Amber']} amber / {laser_readiness['Red']} red")
    summary["A17"] = "Status by year (job count)"
    summary["A17"].font = Font(bold=True, size=13)
    category_names = list(PALETTE)
    for col, label in enumerate(("Year", *category_names), 1):
        summary.cell(18, col, label)
        summary.cell(18, col).font = Font(bold=True, color=WHITE)
        summary.cell(18, col).fill = PatternFill("solid", fgColor=BLUE)
    for row_number, year in enumerate(YEARS, 19):
        summary.cell(row_number, 1, year)
        counts = Counter(_category(str(row.get("status") or "")) for row in jobs if _year(row.get("source_workbook") or "") == year)
        for col, category in enumerate(category_names, 2):
            summary.cell(row_number, col, counts[category])
    chart = BarChart()
    chart.title = "Non-LaserScan jobs by year and outcome"
    chart.y_axis.title = "Jobs"
    chart.x_axis.title = "Source year"
    chart.grouping = "stacked"
    chart.overlap = 100
    chart.add_data(Reference(summary, min_col=2, max_col=6, min_row=18, max_row=21), titles_from_data=True)
    chart.set_categories(Reference(summary, min_col=1, min_row=19, max_row=21))
    _add_labels(chart)
    chart.width, chart.height = 20, 10
    summary.add_chart(chart, "A24")
    summary["A43"], summary["B43"] = "LaserScan source year", "Excel workbooks"
    for cell in summary[43][:2]:
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.font = Font(color=WHITE, bold=True)
    laser_counts = Counter(year for year, *_ in lasers)
    for row_number, year in enumerate(YEARS, 44):
        summary.cell(row_number, 1, year)
        summary.cell(row_number, 2, laser_counts[year])
    laser_chart = BarChart()
    laser_chart.title = "LaserScan source workbooks by year"
    laser_chart.add_data(Reference(summary, min_col=2, min_row=43, max_row=46), titles_from_data=True)
    laser_chart.set_categories(Reference(summary, min_col=1, min_row=44, max_row=46))
    _add_labels(laser_chart)
    laser_chart.width, laser_chart.height = 18, 8
    summary.add_chart(laser_chart, "D43")

    tracker = book.create_sheet("Job Tracker")
    tracker.append(("Year", "Source file", "Contract / sheet", "Route", "Status", "Outcome", "Primary cause", "Source rows", "Review items", "Seconds", "Top validation findings", "Next action", "Original workbook", "Output workbook", "Audit workbook", "Work state", "Assigned to", "Suggested owner role", "Affected migrated output cells", "Top dependencies / issues"))
    for row in sorted(jobs, key=lambda item: (_year(item.get("source_workbook") or "") or 0, str(item.get("source_workbook") or ""), str(item.get("contract_id") or ""))):
        source = str(row.get("source_workbook") or "")
        status = str(row.get("status") or "")
        code = _effective_failure_code(row)
        year, filename = _year(source), Path(source).name
        contract = row.get("contract_id") or row.get("source_worksheets") or ""
        route = row.get("migration_route") or "Legacy migration"
        previous_status, previous_outcome, saved_state, saved_owner = previous_jobs.get(_job_key(year, filename, contract, route), (None, None, None, None))
        work_state = saved_state if previous_status == status and saved_state in WORK_STATES else _work_state(status)
        if status == "FAILED_VALIDATION" and previous_outcome == "Data or calculation blocker" and work_state == "Blocked":
            work_state = "Ready for data follow-up"
        summary_item = finding_summaries.get((str(year or ""), filename, str(contract)), {})
        top_inputs = "; ".join(f"{name} ({count})" for name, count in summary_item.get("tags", Counter()).most_common(3))
        tracker.append((year, filename, contract, route, status, _category(status), code, row.get("source_rows") or 0, row.get("review_count") or 0, row.get("elapsed_seconds") or 0, _top_target_findings(row), _action(status, code), source, row.get("output_workbook") or "", row.get("audit_workbook") or "", work_state, saved_owner or "Unassigned", _suggested_role(status, code), len(summary_item.get("cells", ())), top_inputs))
    _style_table(tracker, [9, 50, 48, 28, 29, 31, 42, 14, 14, 12, 100, 75, 90, 90, 90, 28, 24, 30, 22, 100], status_column=16)
    _add_state_validation(tracker, 16)
    for row in range(2, tracker.max_row + 1):
        for col in (13, 14, 15):
            path = tracker.cell(row, col).value
            if path:
                tracker.cell(row, col).hyperlink = Path(path).as_uri()
                tracker.cell(row, col).style = "Hyperlink"
        tracker.cell(row, 10).number_format = "0.0"
        tracker.cell(row, 11).alignment = Alignment(wrap_text=True, vertical="top")

    followup = book.create_sheet("Data Follow-Up")
    followup.append(("Priority rank", "Year", "Source file", "Contract / sheet", "Route", "Affected migrated output cells", "Top dependencies / issues (finding rows)", "Next action", "Suggested owner role", "Assigned to", "Original workbook", "Migrated workbook", "Audit workbook"))
    followup_rows = sorted((row for row in tracker.iter_rows(min_row=2, values_only=True) if row[4] == "FAILED_VALIDATION"),
                           key=lambda row: (-int(row[18] or 0), int(row[0] or 0), str(row[1] or ""), str(row[2] or "")))
    for rank, row in enumerate(followup_rows, 1):
        followup.append((rank, row[0], row[1], row[2], row[3], row[18], row[19], row[11], row[17], row[16], row[12], row[13], row[14]))
    _style_table(followup, [15, 9, 54, 45, 30, 25, 100, 75, 30, 24, 90, 90, 90])
    for row in followup.iter_rows(min_row=2):
        for col in (11, 12, 13):
            path = row[col - 1].value
            if path:
                row[col - 1].hyperlink = Path(path).as_uri()
                row[col - 1].style = "Hyperlink"
        row[5].fill = PatternFill("solid", fgColor=STATE_COLORS["Ready for data follow-up"])
        row[6].alignment = Alignment(wrap_text=True, vertical="top")

    themes = book.create_sheet("Missing Data Themes")
    themes.append(("Dependency or issue", "Finding rows", "Jobs affected", "Interpretation"))
    for name, count in theme_rows.most_common():
        themes.append((name, count, len(theme_jobs[name]), "Counts affected output findings, not distinct missing source cells; one dependency can affect several outputs"))
    _style_table(themes, [65, 18, 16, 90])

    blockers = book.create_sheet("Primary Causes")
    blockers.append(("Cause / status", "Jobs", "Suggested discussion"))
    causes = Counter(_effective_failure_code(row) or str(row.get("status") or "Unknown") for row in jobs)
    for code, count in causes.most_common():
        blockers.append((code, count, _action("FAILED_VALIDATION" if code.endswith("INCOMPLETE") or code == "TARGET_SCHEMA_CONSISTENCY_FAILURE" else "", code)))
    _style_table(blockers, [48, 14, 90])
    cause_chart = BarChart()
    cause_chart.title = "Jobs by primary cause"
    cause_chart.add_data(Reference(blockers, min_col=2, min_row=1, max_row=blockers.max_row), titles_from_data=True)
    cause_chart.set_categories(Reference(blockers, min_col=1, min_row=2, max_row=blockers.max_row))
    _add_labels(cause_chart)
    cause_chart.width, cause_chart.height = 22, 11
    blockers.add_chart(cause_chart, "E2")

    laser_sheet = book.create_sheet("LaserScan Inventory")
    laser_sheet.append(("Year", "Workbook", "Source path", "Status", "Work state", "Assigned to", "Suggested owner role", "Next action", "Migrated features"))
    for item in lasers:
        saved_state, saved_owner = previous_lasers.get(item[2], (None, None))
        state = saved_state if saved_state in WORK_STATES else ("Not started" if item[3] == "Red" and item[4] == 0 else "Ready for review")
        laser_sheet.append((item[0], item[1], item[2], item[3], state, saved_owner or "Unassigned", "Migration team", "Plan LaserScan mapping and run pilot" if item[4] == 0 else "Review conversion output", item[4]))
    _style_table(laser_sheet, [9, 65, 110, 20, 22, 24, 30, 55, 20], status_column=5)
    _add_state_validation(laser_sheet, 5)
    for row in range(2, laser_sheet.max_row + 1):
        laser_sheet.cell(row, 3).hyperlink = Path(laser_sheet.cell(row, 3).value).resolve().as_uri()
        laser_sheet.cell(row, 3).style = "Hyperlink"

    _build_progress_board(book, tracker, laser_sheet, register)
    _build_meeting_charts(book, inventory, register)
    _build_file_readiness(book, inventory)

    output.parent.mkdir(parents=True, exist_ok=True)
    temporary = output.with_name(output.stem + ".tmp.xlsx")
    book.save(temporary)
    temporary.replace(output)
    return output


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--register", type=Path, default=Path("discovery_output/optimized_migration/migration_master_register.xlsx"))
    parser.add_argument("--data-root", type=Path, default=Path("data"))
    parser.add_argument("--output", type=Path, default=Path("discovery_output/optimized_migration/john_progress_tracker.xlsx"))
    args = parser.parse_args()
    print(build_progress_tracker(args.register, args.data_root, args.output))


if __name__ == "__main__":
    main()
