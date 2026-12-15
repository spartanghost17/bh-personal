"""Build a concise, reproducible Excel progress report for the migration batch."""

from __future__ import annotations

import argparse
import json
import os
import re
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

from digdb.john_visuals import render_report_images
from digdb.source_paths import source_root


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


def _source_key(path: Path | str) -> str:
    """Identify a source by its path below a year, independent of laptop root."""
    parts = Path(path).parts
    for index, part in enumerate(parts):
        if part in {str(year) for year in YEARS}:
            return "/".join(p.casefold() for p in parts[index:])
    return str(path).replace("\\", "/").casefold()


def _report_file_link(cell, path: Path | str, report_dir: Path) -> None:
    """Write a portable path and Excel hyperlink relative to the report workbook."""
    source = Path(str(path))
    if not source.is_absolute() and not source.is_file():
        source = report_dir / source
    if not source.is_file():
        cell.value = str(path)
        return
    try:
        target = Path(os.path.relpath(source.resolve(), report_dir.resolve())).as_posix()
    except ValueError:  # Different drives cannot have a relative Windows path.
        target = source.resolve().as_uri()
    cell.value = target
    cell.hyperlink = Hyperlink(ref=cell.coordinate, target=target, tooltip="Open file")
    cell.style = "Hyperlink"


def _local_output_path(value: Path | str, project_root: Path) -> Path:
    """Locate an output after a report/register is moved to another laptop."""
    path = Path(str(value))
    if path.is_file():
        return path
    parts = path.parts
    for index, part in enumerate(parts):
        if part.casefold() == "discovery_output":
            candidate = project_root.joinpath(*parts[index:])
            if candidate.is_file():
                return candidate
    return path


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


def _file_business_state(jobs: list[dict]) -> str:
    """Describe the most urgent outcome for one physical source workbook."""
    if not jobs:
        return "Not started"
    statuses = {str(job.get("status") or "") for job in jobs}
    if statuses == {"SKIPPED_NOT_CORRELATION_SOURCE"}:
        return "Excluded"
    if any(status.startswith("FAILED") and status != "FAILED_VALIDATION" for status in statuses):
        return "Technical failure"
    if "FAILED_VALIDATION" in statuses:
        return "Data follow-up"
    if "PASSED_WITH_REVIEW" in statuses:
        return "Business review"
    if statuses == {"PASSED"}:
        return "Accepted without review"
    return "Not started"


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
                by_path[_source_key(path)] = {"year": year, "path": resolved, "jobs": []}
    for job in jobs:
        source = str(job.get("source_workbook") or "")
        if not source:
            continue
        resolved = str(Path(source).resolve())
        key = _source_key(source)
        by_path.setdefault(key, {"year": _year(source), "path": resolved, "jobs": []})["jobs"].append(job)
    return sorted(by_path.values(), key=lambda item: (item["year"] or 0, item["path"].casefold()))


def _build_meeting_charts(book: Workbook, inventory: list[dict], register: Path,
                          images: list[Path]) -> None:
    sheet = book.create_sheet("Meeting Charts", 0)
    sheet.sheet_view.showGridLines = False
    for column in "ABCDEFGHIJKLMNOP":
        sheet.column_dimensions[column].width = 14
    sheet.column_dimensions["A"].width = 26
    sheet.merge_cells("A1:P1")
    sheet["A1"] = "DIGDB | Migration meeting report"
    sheet["A1"].font = Font(size=19, bold=True, color=WHITE)
    sheet["A1"].fill = PatternFill("solid", fgColor=BLUE)
    sheet.row_dimensions[1].height = 34
    sheet.merge_cells("A2:P2")
    sheet["A2"] = ("Register: " + datetime.fromtimestamp(register.stat().st_mtime).strftime("%d %b %Y %H:%M")
                   + " | Source files, derived jobs, and feature rows are distinct counts.")
    sheet["A2"].font = Font(italic=True, color="44546A")
    sheet.row_dimensions[2].height = 26

    by_type = {name: [item for item in inventory if _is_laserscan(item["path"]) == (name == "LaserScan")]
               for name in ("LaserScan", "Non-LaserScan")}
    for col, value in enumerate(("File type", "Physical files", "Accepted", "Business review",
                                 "Data follow-up", "Technical failure", "Not started", "Excluded",
                                 "Migrated rows", "Jobs", "Derived outputs"), 1):
        cell = sheet.cell(4, col, value)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.font = Font(color=WHITE, bold=True)
    for row, name in enumerate(("LaserScan", "Non-LaserScan"), 5):
        files = by_type[name]
        counts = Counter(_file_business_state(item["jobs"]) for item in files)
        values = (name, len(files), counts["Accepted without review"], counts["Business review"],
                  counts["Data follow-up"], counts["Technical failure"], counts["Not started"],
                  counts["Excluded"],
                  sum(_migrated_features(item["jobs"]) for item in files), sum(len(item["jobs"]) for item in files),
                  sum(job.get("status") in {"PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION"}
                      for item in files for job in item["jobs"]))
        for col, value in enumerate(values, 1):
            sheet.cell(row, col, value)
    sheet["A8"] = "File readiness is based on the most urgent outcome among its derived contract outputs."
    sheet.merge_cells("A8:P8")
    sheet["A9"] = "A job is one contract or target worksheet. Each converted job produces one derived output workbook. Migrated rows come from output_rows."
    sheet.merge_cells("A9:P9")
    for row in (8, 9):
        sheet.cell(row, 1).font = Font(italic=True, color="44546A")

    sheet["A10"] = "Four images for John's report are also saved beside this workbook in john_report_assets."
    sheet.merge_cells("A10:P10")
    sheet["A10"].font = Font(italic=True, color="44546A")
    for row, path in zip((12, 46, 80, 114), images):
        picture = ExcelImage(str(path))
        picture.width = 1120
        picture.height = 630
        sheet.add_image(picture, f"A{row}")
    sheet.print_options.horizontalCentered = True
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 4
    sheet.freeze_panes = "A4"


def _build_file_readiness(book: Workbook, inventory: list[dict], report_dir: Path) -> None:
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
        _report_file_link(row[7], row[7].value, report_dir)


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
        return "Emma/Simon"
    return "Emma/Simon"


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
                        lasers[_source_key(str(row[header["Source path"]] or ""))] = (row[header["Work state"]], row[header["Assigned to"]])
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
    route = job.get("migration_route")
    if route not in {"TARGET_SCHEMA_CALCULATION_ONLY", "TARGET_SCHEMA_TEMPLATE_COPY"}:
        return ""
    audit = job.get("audit_workbook")
    if not audit:
        return ""
    if route == "TARGET_SCHEMA_TEMPLATE_COPY":
        path = Path(str(audit))
        if not path.is_file():
            return ""
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            rows = book["Template Check"].iter_rows(values_only=True)
            first = next(rows, None)
            if first is None:
                return ""
            headers = [str(value or "") for value in first]
            issues = [dict(zip(headers, row)) for row in rows]
        finally:
            book.close()
    else:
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
    combined = emma_root / "DIGDB_migration_handoff.xlsx"
    paths = [combined] if combined.is_file() else list(emma_root.rglob("*_migration_findings.xlsx"))
    for path in paths:
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            if "Findings" not in workbook:
                continue
            values = workbook["Findings"].iter_rows(values_only=True)
            headers = [str(value or "") for value in next(values, ())]
            for row in values:
                finding = dict(zip(headers, row))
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
        finally:
            workbook.close()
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


def _build_progress_kanban(book: Workbook, tracker, laser_sheet, register: Path,
                           migrated_rows: int) -> None:
    """Show completed work, live assignments and next actions on one sheet."""
    board = book.create_sheet("Progress Kanban", 0)
    board.sheet_view.showGridLines = False
    for col in range(1, 16):
        board.column_dimensions[get_column_letter(col)].width = 15
    board.merge_cells("A1:O1")
    board["A1"] = "DIGDB | Progress and ownership"
    board["A1"].fill = PatternFill("solid", fgColor=BLUE)
    board["A1"].font = Font(size=18, bold=True, color=WHITE)
    board.row_dimensions[1].height = 32
    board.merge_cells("A2:O2")
    board["A2"] = ("Snapshot from " + datetime.fromtimestamp(register.stat().st_mtime).strftime("%d %b %Y %H:%M")
                   + " | Work states and named owners are editable in Job Tracker and LaserScan Inventory.")
    board["A2"].font = Font(italic=True, color="44546A")
    board.row_dimensions[2].height = 24

    job_rows = list(tracker.iter_rows(min_row=2, values_only=True))
    laser_rows = list(laser_sheet.iter_rows(min_row=2, values_only=True))
    outputs = sum(row[4] in ("PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION") for row in job_rows)
    features = migrated_rows
    reviews = sum(row[4] == "PASSED_WITH_REVIEW" for row in job_rows)
    followups = sum(row[4] == "FAILED_VALIDATION" for row in job_rows)
    laser_backlog = sum(row[4] == "Not started" for row in laser_rows)
    metrics = (
        (1, "DERIVED OUTPUT FILES", outputs, "Converted jobs"),
        (4, "MIGRATED FEATURE ROWS", features, "Rows in outputs"),
        (7, "BUSINESS REVIEW", reviews, "Outputs needing decisions"),
        (10, "DATA FOLLOW-UP", followups, "Outputs with findings"),
        (13, "LASERSCAN BACKLOG", laser_backlog, "Physical workbooks"),
    )
    for start, title, count, detail in metrics:
        a, b = get_column_letter(start), get_column_letter(start + 2)
        for r1, r2, value, size in ((4, 4, title, 10), (5, 6, count, 26), (7, 7, detail, 10)):
            board.merge_cells(f"{a}{r1}:{b}{r2}")
            cell = board[f"{a}{r1}"]
            cell.value = value
            cell.font = Font(size=size, bold=r1 != 7, color=BLUE)
            cell.fill = PatternFill("solid", fgColor="F1F4F7")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in range(4, 8):
        board.row_dimensions[row].height = 22
    board.merge_cells("A9:O9")
    board["A9"] = "KANBAN | First four items in each lane; the full queue is filterable in the detail sheets"
    board["A9"].font = Font(bold=True, color=BLUE, size=12)
    board.row_dimensions[9].height = 25

    lanes = (
        (1, "DONE", [(n, row, "Job Tracker") for n, row in enumerate(job_rows, 2) if row[15] == "Done"], "D9EAD3"),
        (4, "IN PROGRESS", [(n, row, "Job Tracker") for n, row in enumerate(job_rows, 2) if row[15] == "In progress"]
         + [(n, row, "LaserScan Inventory") for n, row in enumerate(laser_rows, 2) if row[4] == "In progress"], "DCEAF6"),
        (7, "READY FOR REVIEW", [(n, row, "Job Tracker") for n, row in enumerate(job_rows, 2) if row[15] == "Ready for review"], "FFF2CC"),
        (10, "DATA FOLLOW-UP", [(n, row, "Job Tracker") for n, row in enumerate(job_rows, 2) if row[15] == "Ready for data follow-up"], "FCE4D6"),
        (13, "NOT STARTED", [(n, row, "LaserScan Inventory") for n, row in enumerate(laser_rows, 2) if row[4] == "Not started"], "E7E6E6"),
    )
    for start, title, items, color in lanes:
        a, b = get_column_letter(start), get_column_letter(start + 2)
        board.merge_cells(f"{a}10:{b}10")
        header = board[f"{a}10"]
        header.value = f"{title}  |  {len(items)}"
        header.fill = PatternFill("solid", fgColor=color)
        header.font = Font(bold=True, color=BLUE)
        header.alignment = Alignment(vertical="center")
        for slot, (detail_row, item, sheet_name) in enumerate(items[:4], 11):
            board.merge_cells(f"{a}{slot}:{b}{slot}")
            cell = board[f"{a}{slot}"]
            if sheet_name == "Job Tracker":
                name = f"{item[0]} / {str(item[2] or item[1])[:25]}"
                reason = str(item[6] or item[5] or "Converted")[:37]
                owner = item[16] if item[16] not in (None, "", "Unassigned") else item[17]
            else:
                name = f"{item[0]} / {str(item[1])[:28]}"
                reason = "LaserScan mapping pending"
                owner = item[5] if item[5] not in (None, "", "Unassigned") else item[6]
            cell.value = f"{name}\n{reason}\nOwner: {owner}"
            cell.fill = PatternFill("solid", fgColor="F8FAFC")
            cell.font = Font(color=BLUE, size=10)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{sheet_name}'!A{detail_row}", tooltip="Open detail row")
        board.merge_cells(f"{a}15:{b}15")
        board[f"{a}15"] = (f"+ {len(items) - 4} more in detail sheet" if len(items) > 4
                            else "No additional items")
        board[f"{a}15"].font = Font(color="66788A", italic=True, size=9)
    board.row_dimensions[10].height = 28
    for row in range(11, 15):
        board.row_dimensions[row].height = 56

    board.merge_cells("A17:O17")
    board["A17"] = "NEXT ACTIONS | Timing and ownership"
    board["A17"].font = Font(size=12, bold=True, color=BLUE)
    spans = ((1, 3), (4, 6), (7, 9), (10, 12), (13, 15))
    for (start, end), label in zip(spans, ("Action", "State", "Suggested owner", "Timing", "Dependency / decision")):
        a, b = get_column_letter(start), get_column_letter(end)
        board.merge_cells(f"{a}18:{b}18")
        cell = board[f"{a}18"]
        cell.value = label
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.font = Font(bold=True, color=WHITE)
    actions = (
        ("Review converted outputs", "Ready for review", "Emma/Simon", "Now", f"{reviews} output files need business decisions"),
        ("Resolve data findings", "Data follow-up", "Emma/Simon + owners", "Now", f"{followups} output files have validation findings"),
        ("LaserScan column mapping", "Waiting for mapping", "Emma", "Midweek of 30 Nov 2026", "Emma's estimate; needed before script build"),
        ("LaserScan script and pilot", "Not started", "Emma/Simon", "After mapping arrives", f"{laser_backlog} physical files await a pilot"),
        ("Bulk backend upload", "Investigation", "Owner to confirm", "To schedule", "Assess bulk upload script and backend interface"),
    )
    for row, values in enumerate(actions, 19):
        for (start, end), value in zip(spans, values):
            a, b = get_column_letter(start), get_column_letter(end)
            board.merge_cells(f"{a}{row}:{b}{row}")
            cell = board[f"{a}{row}"]
            cell.value = value
            cell.fill = PatternFill("solid", fgColor="F4F7FA" if row % 2 else WHITE)
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        board.row_dimensions[row].height = 36
    board.freeze_panes = "A10"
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
    local_sources = {_source_key(item["path"]): item["path"] for item in inventory}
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
    summary["A5"], summary["B5"] = "Counting rule", "Physical files and per-contract outputs are separate counts"
    summary["A6"], summary["B6"] = "Non-LaserScan source workbooks", sum(not _is_laserscan(item["path"]) for item in inventory)
    categories = Counter(_category(str(row.get("status") or "")) for row in jobs)
    summary["A7"], summary["B7"] = "Non-LaserScan jobs in register", len(jobs)
    for index, category in enumerate(PALETTE, 8):
        summary.cell(index, 1, category)
        summary.cell(index, 2, categories[category])
        summary.cell(index, 2).fill = PatternFill("solid", fgColor=PALETTE[category])
    summary["A14"], summary["B14"] = "LaserScan Excel workbooks", len(lasers)
    summary["A15"], summary["B15"] = "LaserScan processing", (
        f"{sum(_file_business_state(item['jobs']) == 'Not started' for item in inventory if _is_laserscan(item['path']))} not started; column mapping pending")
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
    summary["A24"] = "Meeting visuals: see Meeting Charts or the PNG files in john_report_assets."
    summary["A24"].font = Font(color="44546A", italic=True)
    summary["A26"], summary["B26"] = "LaserScan source year", "Excel workbooks"
    for cell in summary[26][:2]:
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.font = Font(color=WHITE, bold=True)
    laser_counts = Counter(year for year, *_ in lasers)
    for row_number, year in enumerate(YEARS, 27):
        summary.cell(row_number, 1, year)
        summary.cell(row_number, 2, laser_counts[year])

    summary["A32"] = "Migrated feature rows by source year"
    summary["D32"] = "Feature rows by output outcome"
    for address in ("A32", "D32"):
        summary[address].font = Font(size=12, bold=True, color=BLUE)
    for cell, value in (("A33", "Year"), ("B33", "Rows"), ("D33", "Outcome"), ("E33", "Rows")):
        summary[cell] = value
        summary[cell].fill = PatternFill("solid", fgColor=BLUE)
        summary[cell].font = Font(bold=True, color=WHITE)
    converted_statuses = {"PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION"}
    for row_number, year in enumerate(YEARS, 34):
        summary.cell(row_number, 1, year)
        summary.cell(row_number, 2, sum(int(job.get("output_rows") or 0) for job in all_jobs
                                        if _year(job.get("source_workbook") or "") == year
                                        and job.get("status") in converted_statuses))
    for row_number, (label, status) in enumerate((("Accepted", "PASSED"),
                                                   ("Business review", "PASSED_WITH_REVIEW"),
                                                   ("Data follow-up", "FAILED_VALIDATION")), 34):
        summary.cell(row_number, 4, label)
        summary.cell(row_number, 5, sum(int(job.get("output_rows") or 0) for job in all_jobs
                                        if job.get("status") == status))
    summary["A38"] = "Rows in an output with findings are migrated rows; they are not all necessarily defective."
    summary["A38"].font = Font(italic=True, color="44546A")

    tracker = book.create_sheet("Job Tracker")
    tracker.append(("Year", "Source file", "Contract / sheet", "Route", "Status", "Outcome", "Primary cause", "Source rows", "Review items", "Seconds", "Top validation findings", "Next action", "Original workbook", "Output workbook", "Audit workbook", "Work state", "Assigned to", "Suggested owner role", "Affected migrated output cells", "Top dependencies / issues"))
    for row in sorted(jobs, key=lambda item: (_year(item.get("source_workbook") or "") or 0, str(item.get("source_workbook") or ""), str(item.get("contract_id") or ""))):
        recorded_source = str(row.get("source_workbook") or "")
        source = local_sources.get(_source_key(recorded_source), recorded_source)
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
        migrated = _local_output_path(row.get("output_workbook") or "", data_root.parent) if row.get("output_workbook") else ""
        audit = _local_output_path(row.get("audit_workbook") or "", data_root.parent) if row.get("audit_workbook") else ""
        tracker.append((year, filename, contract, route, status, _category(status), code, row.get("source_rows") or 0, row.get("review_count") or 0, row.get("elapsed_seconds") or 0, _top_target_findings(row), _action(status, code), source, str(migrated), str(audit), work_state, saved_owner or "Unassigned", _suggested_role(status, code), len(summary_item.get("cells", ())), top_inputs))
    _style_table(tracker, [9, 50, 48, 28, 29, 31, 42, 14, 14, 12, 100, 75, 90, 90, 90, 28, 24, 30, 22, 100], status_column=16)
    _add_state_validation(tracker, 16)
    for row in range(2, tracker.max_row + 1):
        for col in (13, 14, 15):
            path = tracker.cell(row, col).value
            if path:
                _report_file_link(tracker.cell(row, col), path, output.parent)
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
                _report_file_link(row[col - 1], path, output.parent)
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

    laser_sheet = book.create_sheet("LaserScan Inventory")
    laser_sheet.append(("Year", "Workbook", "Source path", "Status", "Work state", "Assigned to", "Suggested owner role", "Next action", "Migrated features"))
    for item in lasers:
        saved_state, saved_owner = previous_lasers.get(_source_key(item[2]), (None, None))
        state = saved_state if saved_state in WORK_STATES else ("Not started" if item[3] == "Red" and item[4] == 0 else "Ready for review")
        laser_sheet.append((item[0], item[1], item[2], item[3], state, saved_owner or "Unassigned", "Emma/Simon", "Plan LaserScan mapping and run pilot" if item[4] == 0 else "Review conversion output", item[4]))
    _style_table(laser_sheet, [9, 65, 110, 20, 22, 24, 30, 55, 20], status_column=5)
    _add_state_validation(laser_sheet, 5)
    for row in range(2, laser_sheet.max_row + 1):
        _report_file_link(laser_sheet.cell(row, 3), laser_sheet.cell(row, 3).value, output.parent)

    _build_progress_kanban(book, tracker, laser_sheet, register,
                           sum(_migrated_features(item["jobs"]) for item in inventory))
    by_type = {name: [item for item in inventory if _is_laserscan(item["path"]) == (name == "LaserScan")]
               for name in ("LaserScan", "Non-LaserScan")}
    image_data = {
        "snapshot_at": datetime.fromtimestamp(register.stat().st_mtime).strftime("%d %b %Y %H:%M"),
        "physical": {name: len(items) for name, items in by_type.items()},
        "converted_sources": sum(any(job.get("status") in {"PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION"}
                                     for job in item["jobs"]) for item in by_type["Non-LaserScan"]),
        "jobs": {name: sum(len(item["jobs"]) for item in items) for name, items in by_type.items()},
        "target_schema_jobs": sum(row.get("migration_route") == "TARGET_SCHEMA_TEMPLATE_COPY" for row in jobs),
        "target_schema_sheets": len({(str(row.get("source_workbook") or ""), str(row.get("source_worksheets") or ""))
                                     for row in jobs if row.get("migration_route") == "TARGET_SCHEMA_TEMPLATE_COPY"}),
        "outputs_by_type": {name: sum(job.get("status") in {"PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION"}
                                      for item in items for job in item["jobs"])
                            for name, items in by_type.items()},
        "readiness": {name: Counter(_file_readiness(item["jobs"])[0] for item in items)
                      for name, items in by_type.items()},
        "file_states": {name: Counter(_file_business_state(item["jobs"]) for item in items)
                        for name, items in by_type.items()},
        "statuses": Counter(str(row.get("status") or "") for row in all_jobs),
        "features": sum(_migrated_features(item["jobs"]) for item in inventory),
        "rows_by_year": {year: sum(int(job.get("output_rows") or 0) for job in all_jobs
                                   if _year(job.get("source_workbook") or "") == year
                                   and job.get("status") in {"PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION"})
                         for year in YEARS},
        "rows_by_status": {status: sum(int(job.get("output_rows") or 0) for job in all_jobs
                                       if job.get("status") == status)
                           for status in ("PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION")},
        "laser_backlog": sum(row[4] == "Not started" for row in laser_sheet.iter_rows(min_row=2, values_only=True)),
        "in_progress": (sum(row[15] == "In progress" for row in tracker.iter_rows(min_row=2, values_only=True))
                        + sum(row[4] == "In progress" for row in laser_sheet.iter_rows(min_row=2, values_only=True))),
    }
    images = render_report_images(output.parent / "john_report_assets", image_data)
    _build_meeting_charts(book, inventory, register, images)
    _build_file_readiness(book, inventory, output.parent)

    output.parent.mkdir(parents=True, exist_ok=True)
    temporary = output.with_name(output.stem + ".tmp.xlsx")
    book.save(temporary)
    temporary.replace(output)
    return output


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    register = Path("discovery_output/non-laserscan/migration_master_register.xlsx")
    if not register.is_file():
        register = Path("discovery_output/optimized_migration/migration_master_register.xlsx")
    parser.add_argument("--register", type=Path, default=register)
    parser.add_argument("--data-root", type=Path, default=source_root(Path.cwd()))
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()
    output = args.output or args.register.with_name("john_progress_tracker.xlsx")
    print(build_progress_tracker(args.register, args.data_root, output))


if __name__ == "__main__":
    main()
