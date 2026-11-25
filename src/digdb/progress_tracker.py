"""Build a concise, reproducible Excel progress report for the migration batch."""

from __future__ import annotations

import argparse
import json
import re
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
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
    "Accepted": "D9EAD3",
    "Business review": "FFF2CC",
    "Data or calculation blocker": "FCE4D6",
    "Technical retry": "F4CCCC",
    "Not processed": "D9E2F3",
}
WORK_STATES = ("Done", "In progress", "Ready for review", "Blocked", "Not started", "Excluded")
STATE_COLORS = {
    "Done": "D9EAD3",
    "In progress": "CFE2F3",
    "Ready for review": "FFF2CC",
    "Blocked": "FCE4D6",
    "Not started": "E7E6E6",
    "Excluded": "D9E2F3",
}


def _year(path: str) -> int | None:
    match = re.search(r"[\\/](202[3-5])[\\/]", str(path))
    return int(match.group(1)) if match else None


def _category(status: str) -> str:
    if status == "PASSED":
        return "Accepted"
    if status == "PASSED_WITH_REVIEW":
        return "Business review"
    if status == "FAILED_VALIDATION":
        return "Data or calculation blocker"
    if status.startswith("FAILED"):
        return "Technical retry"
    return "Not processed"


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
        return "Blocked"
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
                if all(name in header for name in ("Year", "Source file", "Contract / sheet", "Route", "Status", "Work state", "Assigned to")):
                    for row in rows:
                        key = _job_key(*(row[header[name]] for name in ("Year", "Source file", "Contract / sheet", "Route")))
                        jobs[key] = (row[header["Status"]], row[header["Work state"]], row[header["Assigned to"]])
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
    board["A1"] = "DIGDB | Migration work board"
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

    cards = (
        (1, "DONE", job_states["Done"], "Non-LaserScan jobs accepted", "John / approver", "Confirm sign-off and archive"),
        (4, "IN PROGRESS", job_states["In progress"] + laser_states["In progress"], "Confirmed active items", "Named assignee needed", "Set work state and assignee in the detail sheets"),
        (7, "READY FOR REVIEW", job_states["Ready for review"], "Migrated; business decision pending", "Emma / business reviewer", "Review documented exceptions"),
        (10, "BLOCKED", job_states["Blocked"], "Validation inputs or rules unresolved", "Source data owner + Emma", "Supply inputs or approve exceptions, then rerun"),
        (13, "NOT STARTED", laser_states["Not started"], "LaserScan source workbooks", "Migration team", "Plan mapping and pilot"),
    )
    for start, title, count, detail, role, next_step in cards:
        end = start + 2
        a, b = get_column_letter(start), get_column_letter(end)
        color = STATE_COLORS[title.capitalize()]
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
    board["A16"] = (f"Migration workbooks produced: {sum(row[4] in ('PASSED', 'PASSED_WITH_REVIEW', 'FAILED_VALIDATION') for row in job_rows)}"
                     f"  |  Technical failures: {technical}  |  Named owners still unassigned: {unassigned}"
                     f"  |  Excluded source: {job_states['Excluded']}")
    board["A16"].font = Font(bold=True, color=WHITE)
    board["A16"].fill = PatternFill("solid", fgColor=BLUE)
    board.row_dimensions[16].height = 25
    board.merge_cells("A17:O17")
    board["A17"] = "Work states and Assigned to are editable in the detail sheets. Unassigned means no named owner is confirmed; suggested roles are routing guidance. Rebuild this report to refresh the board after edits."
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
        ("Done", job_states["Done"], "Confirm final sign-off", "John / approver"),
        ("In progress", job_states["In progress"] + laser_states["In progress"], "Continue assigned work; no active items are confirmed unless marked here", "Assigned owner"),
        ("Ready for review", job_states["Ready for review"], "Resolve audit review items and decide acceptance", "Emma / business reviewer"),
        ("Blocked: legacy", sum(row[6] == "PERFORMANCE_OUTPUT_INCOMPLETE" for row in job_rows), "Provide missing performance inputs or agree exceptions", "Source data owner + Emma"),
        ("Blocked: target schema", sum(row[6] == "TARGET_SCHEMA_CONSISTENCY_FAILURE" for row in job_rows), "Review reassessed dimensions, ID/OD and RCA inputs", "Source data owner + Emma"),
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
    board["A29"] = "Source outcome is separate from work state: a generated workbook may still be blocked or awaiting review. The register does not record live activity or named ownership."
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
        (10, "Blocked", [(n, row, "Job Tracker") for n, row in enumerate(job_rows, 2) if row[15] == "Blocked"]),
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
    """Report job status separately from an inventory of unstarted LaserScan workbooks."""
    register, data_root, output = Path(register), Path(data_root), Path(output)
    previous_jobs, previous_lasers = _existing_assignments(output)
    jobs = [row for row in _read_register(register) if _year(row.get("source_workbook") or "") in YEARS]
    lasers = []
    for year in YEARS:
        for file in (data_root / str(year)).rglob("*"):
            if file.is_file() and file.suffix.casefold() in {".xlsx", ".xlsm", ".xlsb"} and not file.name.startswith("~$"):
                if any(part.casefold().replace("-", "").replace(" ", "").startswith("laserscan") for part in file.parts):
                    lasers.append((year, file.name, str(file), "Not started"))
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
    summary["A15"], summary["B15"] = "LaserScan processing", "Not started"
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
    laser_chart.title = "LaserScan workbooks awaiting processing"
    laser_chart.add_data(Reference(summary, min_col=2, min_row=43, max_row=46), titles_from_data=True)
    laser_chart.set_categories(Reference(summary, min_col=1, min_row=44, max_row=46))
    _add_labels(laser_chart)
    laser_chart.width, laser_chart.height = 18, 8
    summary.add_chart(laser_chart, "D43")

    tracker = book.create_sheet("Job Tracker")
    tracker.append(("Year", "Source file", "Contract / sheet", "Route", "Status", "Outcome", "Primary cause", "Source rows", "Review items", "Seconds", "Top validation findings", "Next action", "Original workbook", "Output workbook", "Audit workbook", "Work state", "Assigned to", "Suggested owner role"))
    for row in sorted(jobs, key=lambda item: (_year(item.get("source_workbook") or "") or 0, str(item.get("source_workbook") or ""), str(item.get("contract_id") or ""))):
        source = str(row.get("source_workbook") or "")
        status = str(row.get("status") or "")
        code = str(row.get("failure_code") or "")
        year, filename = _year(source), Path(source).name
        contract = row.get("contract_id") or row.get("source_worksheets") or ""
        route = row.get("migration_route") or "Legacy migration"
        previous_status, saved_state, saved_owner = previous_jobs.get(_job_key(year, filename, contract, route), (None, None, None))
        work_state = saved_state if previous_status == status and saved_state in WORK_STATES else _work_state(status)
        tracker.append((year, filename, contract, route, status, _category(status), code, row.get("source_rows") or 0, row.get("review_count") or 0, row.get("elapsed_seconds") or 0, _top_target_findings(row), _action(status, code), source, row.get("output_workbook") or "", row.get("audit_workbook") or "", work_state, saved_owner or "Unassigned", _suggested_role(status, code)))
    _style_table(tracker, [9, 50, 48, 28, 29, 29, 42, 14, 14, 12, 100, 75, 90, 90, 90, 22, 24, 30], status_column=16)
    _add_state_validation(tracker, 16)
    for row in range(2, tracker.max_row + 1):
        for col in (13, 14, 15):
            path = tracker.cell(row, col).value
            if path:
                tracker.cell(row, col).hyperlink = Path(path).as_uri()
                tracker.cell(row, col).style = "Hyperlink"
        tracker.cell(row, 10).number_format = "0.0"
        tracker.cell(row, 11).alignment = Alignment(wrap_text=True, vertical="top")

    blockers = book.create_sheet("Primary Causes")
    blockers.append(("Cause / status", "Jobs", "Suggested discussion"))
    causes = Counter(str(row.get("failure_code") or row.get("status") or "Unknown") for row in jobs)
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
    laser_sheet.append(("Year", "Workbook", "Source path", "Status", "Work state", "Assigned to", "Suggested owner role", "Next action"))
    for item in lasers:
        saved_state, saved_owner = previous_lasers.get(item[2], (None, None))
        laser_sheet.append((*item, saved_state if saved_state in WORK_STATES else "Not started", saved_owner or "Unassigned", "Migration team", "Plan LaserScan mapping and run pilot"))
    _style_table(laser_sheet, [9, 65, 110, 20, 22, 24, 30, 55], status_column=5)
    _add_state_validation(laser_sheet, 5)
    for row in range(2, laser_sheet.max_row + 1):
        laser_sheet.cell(row, 3).hyperlink = Path(laser_sheet.cell(row, 3).value).resolve().as_uri()
        laser_sheet.cell(row, 3).style = "Hyperlink"

    _build_progress_board(book, tracker, laser_sheet, register)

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
