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
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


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
            if category in PALETTE:
                row[status_column - 1].fill = PatternFill("solid", fgColor=PALETTE[category])


def build_progress_tracker(register: Path, data_root: Path, output: Path) -> Path:
    """Report job status separately from an inventory of unstarted LaserScan workbooks."""
    register, data_root, output = Path(register), Path(data_root), Path(output)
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
    laser_chart.width, laser_chart.height = 18, 8
    summary.add_chart(laser_chart, "D43")

    tracker = book.create_sheet("Job Tracker")
    tracker.append(("Year", "Source file", "Contract / sheet", "Route", "Status", "Outcome", "Primary cause", "Source rows", "Review items", "Seconds", "Top validation findings", "Next action", "Original workbook", "Output workbook", "Audit workbook"))
    for row in sorted(jobs, key=lambda item: (_year(item.get("source_workbook") or "") or 0, str(item.get("source_workbook") or ""), str(item.get("contract_id") or ""))):
        source = str(row.get("source_workbook") or "")
        status = str(row.get("status") or "")
        code = str(row.get("failure_code") or "")
        tracker.append((_year(source), Path(source).name, row.get("contract_id") or row.get("source_worksheets") or "", row.get("migration_route") or "Legacy migration", status, _category(status), code, row.get("source_rows") or 0, row.get("review_count") or 0, row.get("elapsed_seconds") or 0, _top_target_findings(row), _action(status, code), source, row.get("output_workbook") or "", row.get("audit_workbook") or ""))
    _style_table(tracker, [9, 50, 48, 28, 29, 29, 42, 14, 14, 12, 100, 75, 90, 90, 90], status_column=6)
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
    cause_chart.width, cause_chart.height = 22, 11
    blockers.add_chart(cause_chart, "E2")

    laser_sheet = book.create_sheet("LaserScan Inventory")
    laser_sheet.append(("Year", "Workbook", "Source path", "Status"))
    for item in lasers:
        laser_sheet.append(item)
    _style_table(laser_sheet, [9, 65, 110, 20])
    for row in range(2, laser_sheet.max_row + 1):
        laser_sheet.cell(row, 3).hyperlink = Path(laser_sheet.cell(row, 3).value).resolve().as_uri()
        laser_sheet.cell(row, 3).style = "Hyperlink"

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
