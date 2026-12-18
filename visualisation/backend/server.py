"""Read-only API for inspecting migration results and Excel cell lineage.

The server deliberately uses only Python's standard library plus openpyxl, which is
already part of the migration environment.  It never writes to source or migrated
workbooks.
"""

from __future__ import annotations

import argparse
import ast
import csv
import hashlib
import io
import json
import mimetypes
import os
import re
import shutil
import tempfile
import threading
import time
import uuid
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from functools import lru_cache
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Callable
from urllib.parse import parse_qs, unquote, urlparse
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

from digdb.source_paths import local_source_path, source_relative_path, source_root
from digdb.laserscan_archive import KMI_REVIEW_NAME

if __package__:
    from .audit_reader import open_audit
else:
    from audit_reader import open_audit


VISUALISATION_ROOT = Path(__file__).resolve().parents[1]
PROJECT_ROOT = VISUALISATION_ROOT.parent


def _source_key(path: str | Path) -> str:
    relative = source_relative_path(path)
    return relative.as_posix().casefold() if relative is not None else str(path).replace("\\", "/").casefold()


def _is_emat_folder(name: str) -> bool:
    return re.sub(r"[\s_-]+", "", name.casefold()).startswith(("laserscan", "emat"))


def latest_complete_register(project_root: Path, explicit_root: str | None = None) -> Path:
    """Prefer the standard register, with older complete runs as a fallback."""
    output = project_root / "discovery_output"
    canonical = output / "non-laserscan" / "migration_master_register.xlsx"
    if explicit_root:
        override = Path(explicit_root).resolve() / "migration_master_register.xlsx"
        legacy = output / "optimized_migration" / "migration_master_register.xlsx"
        if override != legacy.resolve():
            return override if override.is_file() or not canonical.is_file() else canonical
        if not canonical.is_file() and override.is_file():
            return override
    if canonical.is_file():
        return canonical
    data_root = source_root(project_root)
    expected = {
        _source_key(path)
        for year in (2023, 2024, 2025)
        for path in (data_root / str(year)).rglob("*")
        if path.is_file() and path.suffix.casefold() in {".xlsx", ".xlsm", ".xlsb"}
        and not path.name.startswith("~$")
        and not any(part.casefold().replace("-", "").replace(" ", "").startswith("laserscan")
                    for part in path.parts)
    }
    complete = []
    for path in output.glob("*/migration_master_register.xlsx"):
        if path == canonical or _is_emat_folder(path.parent.name):
            continue
        try:
            workbook = load_workbook(path, read_only=True, data_only=True)
            try:
                sheet = workbook["Contract Register"]
                rows = sheet.iter_rows(values_only=True)
                headers = {str(value): index for index, value in enumerate(next(rows)) if value is not None}
                source_index, status_index = headers["source_workbook"], headers["status"]
                sources, running = set(), False
                for row in rows:
                    if row[source_index]:
                        sources.add(_source_key(row[source_index]))
                    running |= str(row[status_index] or "") in {"RUNNING", "QUEUED", "PLANNED"}
            finally:
                workbook.close()
            if expected and expected.issubset(sources) and not running:
                complete.append(path)
        except (OSError, KeyError, StopIteration):
            continue
    return max(complete, key=lambda path: path.stat().st_mtime_ns, default=canonical)


def batch_finished(register: Path) -> bool:
    try:
        log = register.with_name("migration_errors.txt").read_text(encoding="utf-8")
    except (OSError, UnicodeError):
        return False
    return bool(re.search(r"^Run finished\b", log.rsplit("DIGDB run started", 1)[-1], flags=re.MULTILINE))


def latest_emat_register(
    project_root: Path, explicit_root: str | None = None, *, include_checkpoints: bool = False,
) -> Path:
    if explicit_root:
        return Path(explicit_root).resolve() / "migration_master_register.xlsx"
    output = project_root / "discovery_output"
    canonical = output / "laserscan" / "migration_master_register.xlsx"
    if include_checkpoints and canonical.is_file():
        return canonical
    candidates = []
    for register in output.glob("*/migration_master_register.xlsx"):
        name = register.parent.name.casefold()
        if not _is_emat_folder(name) or not register.is_file():
            continue
        if name == "laserscan_2021_2022":
            scope = 1
        elif name == "laserscan_migration_pilot" and include_checkpoints:
            scope = 0
        elif register == canonical or name.endswith("migration"):
            scope = 2
        else:
            continue
        log = register.with_name("migration_errors.txt")
        finished = not log.is_file() or batch_finished(register)
        if not finished and not include_checkpoints:
            continue
        try:
            candidates.append(((finished, scope, register == canonical, register.stat().st_mtime_ns), register))
        except FileNotFoundError:
            continue
    return max(candidates, key=lambda candidate: candidate[0])[1] if candidates else canonical


EXPLICIT_OUTPUT_ROOT = os.environ.get("DIGDB_OUTPUT_ROOT")
EXPLICIT_EMAT = bool(EXPLICIT_OUTPUT_ROOT and _is_emat_folder(Path(EXPLICIT_OUTPUT_ROOT).name))
DIST_ROOT = VISUALISATION_ROOT / "dist"

MAX_GRID_ROWS = 250
MAX_GRID_COLUMNS = 120
MAX_LINEAGE_ROWS = 30_000
AUDIT_ROWS_PER_TAB = 1_048_575

PERFORMANCE_TARGET_COLUMNS = {
    "pod_i": 90,
    "poi_i": 91,
    "pos_i": 92,
    "pod": 93,
    "poi": 94,
    "pos": 95,
}

REVIEW_TARGET_COLUMNS = {
    "EXISTING_RCA_CATEGORY_FALLBACK": 83,
    "LEGACY_PEAK_POF_RETAINED": 35,
    "NDE_PEAK_POF_SOURCE_REVIEW_REQUIRED": 35,
    "MANUAL_RCA_REQUIRED": 83,
    "WELD_ASSOCIATION_REVIEW": 22,
    "PERIOD_INFERRED_FROM_ILI_REPORT_DATE": 2,
    "PERIOD_INFERRED_FROM_ILI_RECEIVE_DATE": 2,
    "PERIOD_YEAR_ONLY_ASSUMED_JANUARY": 2,
    "PERIOD_ANNOTATION_IGNORED": 2,
}
PEAK_POF_REVIEW_CODES = {"LEGACY_PEAK_POF_RETAINED", "NDE_PEAK_POF_SOURCE_REVIEW_REQUIRED"}
DATE_FALLBACK_CODES = {
    "PERIOD_INFERRED_FROM_ILI_REPORT_DATE",
    "PERIOD_INFERRED_FROM_ILI_RECEIVE_DATE",
    "PERIOD_YEAR_ONLY_ASSUMED_JANUARY",
    "PERIOD_ANNOTATION_IGNORED",
}

CALCULATION_PREREQUISITES = {
    25: [24], 30: [29, 50], 31: [29, 26], 35: [36, 37, 26],
    49: [48], 58: [59, 60, 50], 63: [54, 30], 64: [54, 31],
    65: [35, 31, 52, 10], 66: [35, 31, 52, 10, 54],
    67: [35, 31, 52, 10], 68: [35, 31, 52, 10, 54],
    80: [73, 31], 81: [35, 31, 52, 10, 73], 82: [35, 31, 52, 10, 73],
    83: [84, 90, 91, 92],
}

EXPORT_COLUMNS = [
    "Outcome", "Year", "Type", "Original file", "Contract", "Migration status",
    "Finding type", "Finding code", "Migrated cell", "Migrated row", "Migrated column alias",
    "Migrated column name", "Original cell(s)", "Original sheet", "Original row", "Original column alias",
    "Original column name", "Original value(s)", "Missing input aliases", "Missing input names",
    "Missing original cell(s)", "Missing original column name(s)",
    "Required inputs and values", "Actual value", "Expected value", "Reason",
]


def json_value(value: Any) -> Any:
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, Path):
        return str(value)
    return str(value)


def parse_json_cell(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    stripped = value.strip()
    if not stripped or stripped[0] not in "[{":
        return value
    try:
        return json.loads(stripped)
    except (json.JSONDecodeError, TypeError):
        try:
            parsed = ast.literal_eval(stripped)
            if isinstance(parsed, (dict, list, tuple)):
                return parsed
        except (ValueError, SyntaxError):
            pass
        return value


def records_from_rows(rows, headers, include=None):
    names = [str(value) if value is not None else f"column_{index}" for index, value in enumerate(headers, 1)]
    for row in rows:
        raw = dict(zip(names, row))
        if include is not None and not include(raw):
            continue
        item = {
            name: parse_json_cell(json_value(value))
            for name, value in raw.items()
        }
        if any(value not in (None, "") for value in item.values()):
            yield item


def iter_records(
    sheet: Any, limit: int | None = None, *, include: Callable[[dict[str, Any]], bool] | None = None
):
    if limit is not None and limit <= 0:
        return
    rows = sheet.iter_rows(max_row=limit + 1 if limit is not None else None, values_only=True)
    try:
        yield from records_from_rows(rows, next(rows, ()), include)
    finally:
        rows.close()


def row_dicts(sheet: Any, limit: int | None = None, *, include=None) -> list[dict[str, Any]]:
    return list(iter_records(sheet, limit, include=include))


def audit_tabs(workbook, name):
    for sheet in workbook:
        if sheet.title == name or re.fullmatch(re.escape(name) + r" (?:[2-9]|[1-9]\d+)", sheet.title):
            yield sheet


def laser_audit_row(workbook, name, row, width, row_key):
    sheets = list(audit_tabs(workbook, name))
    if not sheets:
        return []
    # Generated LaserScan audits store one ordered group per destination row.
    start = (row - 6) * width
    remaining = width
    result = []
    while remaining:
        part, index = divmod(start, AUDIT_ROWS_PER_TAB)
        take = min(remaining, AUDIT_ROWS_PER_TAB - index)
        if part >= len(sheets):
            break
        sheet = sheets[part]
        headers = sheet.window(1, 1)
        values = sheet.window(index + 2, index + take + 1)
        if not headers or len(values) != take:
            break
        result.extend(records_from_rows(values, headers[0]))
        start += take
        remaining -= take
    if len(result) == width and all(item.get(row_key) == row for item in result):
        return result
    # Some earlier workbook writers changed the layout. Read by the saved key.
    return [item for sheet in sheets
            for item in row_dicts(sheet, include=lambda item: item.get(row_key) == row)]


def comparison_mapping(row):
    return {
        "sourceSheet": row.get("source_sheet"),
        "sourceRow": row.get("source_excel_row"),
        "sourceColumn": row.get("source_column"),
        "sourceHeader": row.get("source_header"),
        "sourceDocument": row.get("source_document"),
        "sourcePdfPage": row.get("source_pdf_page"),
        "targetRow": row.get("target_row"),
        "targetColumn": row.get("target_col"),
        "targetHeader": row.get("target_header"),
        "category": row.get("category"),
        "oldValue": row.get("old_value"),
        "expectedValue": row.get("expected_value"),
        "persistedValue": row.get("persisted_value"),
        "status": row.get("persistence_status"),
        "treatment": row.get("treatment"),
        "sourceUnit": row.get("source_unit"),
        "reason": row.get("reason"),
        "sourceInputs": row.get("source_inputs"),
    }


def safe_path(value: Any) -> Path | None:
    if not value:
        return None
    try:
        return Path(str(value)).resolve()
    except (OSError, RuntimeError):
        return None


def source_identity(value: Any) -> dict[str, str | None]:
    path = safe_path(value)
    if path is None:
        return {"source_year": None, "source_type": None, "source_file": None}
    relative = source_relative_path(path)
    year: str | None = None
    source_type: str | None = None
    if relative:
        year, raw_type, *_ = relative.parts
        key = re.sub(r"[^a-z]+", " ", raw_type.casefold()).strip()
        if "non" in key.split() and "laser" in key:
            source_type = "Non-LaserScan"
        elif "laser" in key and "digcom" in key:
            source_type = "LaserScan - DigCom"
        elif "laser" in key:
            source_type = "LaserScan"
        else:
            source_type = raw_type
    return {"source_year": year, "source_type": source_type, "source_file": path.name}


def outcome_category(status: Any) -> str:
    value = str(status or "")
    if value == "PASSED":
        return "No findings"
    if value == "PASSED_WITH_REVIEW":
        return "Review items"
    if value == "FAILED_VALIDATION":
        return "Validation gaps"
    if value.startswith("FAILED"):
        return "Conversion error"
    if value.startswith("SKIPPED"):
        return "Skipped"
    return "In progress"


def emma_outcome_slug(status: Any) -> str | None:
    return {
        "No findings": "no-findings",
        "Review items": "review-items",
        "Validation gaps": "validation-gaps",
        "Conversion error": "conversion-error",
    }.get(outcome_category(status))


def source_type_slug(value: Any) -> str:
    key = re.sub(r"[^a-z0-9]+", "-", str(value or "unclassified").casefold()).strip("-")
    return key or "unclassified"


def performance_reason(evidence: dict[str, Any]) -> str:
    field = str(evidence.get("field") or "").removesuffix("_i")
    reason = str(evidence.get("reason") or "")
    # Older audits stored the same combined reason for all three calculations.
    parts = reason.split("; ")
    legacy_geometry = evidence.get("group") == "GEO" and "H/AZ recognized technology/specification" in reason
    if (len(parts) < 2 and not legacy_geometry
            or not all(part.startswith(("POD minimum depth unavailable:", "ID/OD identification input missing", "POS ")) for part in parts)):
        return reason
    pod = next((part for part in parts if part.startswith("POD ")), "")
    if evidence.get("group") == "GEO" and pod:
        inputs = evidence.get("inputs") or {}
        tech = inputs.get("H")
        if str(tech or "").strip().casefold() in {"mfl3", "mf3", "calscan", "mfl4", "mf4"}:
            pod = pod.replace("H/AZ recognized technology/specification",
                              f"check Geometry Specs for H {tech!r} and J {inputs.get('J')} in")
        else:
            pod = pod.replace("H/AZ recognized technology/specification", "H recognized geometry inspection technology")
    if field == "pod":
        return pod
    if field == "poi":
        return next((part for part in parts if part.startswith("ID/OD")), "") or (
            f"POI depends on the detection threshold. {pod}" if pod else "")
    if field == "pos":
        pos = next((part for part in parts if part.startswith("POS ")), "")
        return f"{pos}. {pod}" if pos == "POS depends on unresolved POD" and pod else pos
    return reason


def performance_related_columns(evidence: dict[str, Any]) -> list[int]:
    reason = performance_reason(evidence)
    if reason.startswith("ID/OD identification input missing"):
        return [28, 51 if evidence.get("field") == "poi_i" else 70]
    aliases = re.findall(r"\b(?:R|AO|AD|AE|AI|AJ|AK|AZ|BB|BN|BP|BU|CC|CD|H|J|Z)\b", reason)
    return [column_index_from_string(alias) for alias in dict.fromkeys(aliases)]


def distinct_review_rows(validation_rows: list[dict], review_rows: list[dict]) -> list[dict]:
    performance_gaps = {(row.get("target_row"), row.get("target_col")) for row in validation_rows
                        if row.get("issue_code") == "PERFORMANCE_OUTPUT_INCOMPLETE"}
    rca_rows = {row.get("target_row") for row in review_rows if row.get("issue_code") == "MANUAL_RCA_REQUIRED"}
    return [
        row for row in review_rows
        if row.get("issue_code") != "TEMPLATE_CONSISTENCY_FAILURE"
        or not (
            (row.get("target_row"), row.get("target_col")) in performance_gaps
            and row.get("reason") == "POD/POI/POS must be -1, 0 or 1"
            or row.get("target_row") in rca_rows and row.get("target_col") in (83, 84)
            and row.get("reason") == "RCA category and error required when an initial POD/POI/POS is 0"
        )
    ]


def export_cell(value: Any) -> Any:
    if isinstance(value, (dict, list, tuple)):
        return json.dumps(value, ensure_ascii=False, default=json_value)
    return json_value(value)


def safe_filename(value: Any, fallback: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", str(value or "")).strip("._")
    return cleaned[:120] or fallback


def compact_filename(value: Any, fallback: str, limit: int = 36) -> str:
    """Return a readable, collision-resistant component that stays Windows-safe."""
    cleaned = safe_filename(value, fallback)
    if len(cleaned) <= limit:
        return cleaned
    digest = hashlib.sha1(cleaned.encode("utf-8")).hexdigest()[:7]
    return f"{cleaned[:limit-9].rstrip('._-')}__{digest}"


def migration_folder_name(value: Any, fallback: str = "unnamed") -> str:
    """Use the same readable source/contract components as the migration notebook."""
    cleaned = re.sub(r"\s+", " ", str(value or "").replace("\n", " ").strip())
    return re.sub(r'[<>:"/\\|?*]', "_", cleaned).strip(" .")[:110] or fallback


def bounded_migration_folder_name(value: str, limit: int) -> str:
    if limit < 12:
        raise ValueError("Emma package path is too long for the original workbook name")
    if len(value) <= limit:
        return value
    digest = hashlib.sha1(value.encode("utf-8")).hexdigest()[:7]
    return f"{value[:limit-9].rstrip(' ._')}__{digest}"


def effective_failure_code(job: dict[str, Any]) -> str | None:
    """Older target registers called performance-only failures consistency failures."""
    code = job.get("failure_code")
    if code != "TARGET_SCHEMA_CONSISTENCY_FAILURE" or job.get("migration_route") != "TARGET_SCHEMA_CALCULATION_ONLY":
        return code
    audit = safe_path(job.get("audit_workbook"))
    if audit is None:
        return code
    result_path = audit.parent / "logs" / "target_result.json"
    try:
        result = json.loads(result_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return code
    if "consistency_issues" in result and not result["consistency_issues"]:
        return "PERFORMANCE_OUTPUT_INCOMPLETE"
    return code


def workbook_sheet_names(path: Path | None) -> list[str]:
    if path is None or not path.is_file():
        return []
    workbook = load_workbook(path, read_only=True, data_only=False, keep_links=False)
    try:
        # Chartsheets have titles but no cells/rows. Excluding them prevents a
        # misleading selectable worksheet that can never be shown in the grid.
        return [sheet.title for sheet in workbook.worksheets]
    finally:
        workbook.close()


@dataclass
class RegisterCache:
    mtime_ns: int = -1
    jobs: list[dict[str, Any]] | None = None


class EmmaFindingsWriter:
    """Write the package's styled reports with bounded memory."""

    def __init__(self, jobs: list[dict[str, Any]], *, include_manual_review: bool = False) -> None:
        self.workbook = Workbook(write_only=True)
        self.header_font = Font(bold=True, color="FFFFFF")
        self.header_fill = PatternFill("solid", fgColor="1F4E78")
        self.red = PatternFill("solid", fgColor="FFC7CE")
        self.amber = PatternFill("solid", fgColor="FFEB9C")
        self.blue = PatternFill("solid", fgColor="D9EAF7")
        self.green = PatternFill("solid", fgColor="C6EFCE")
        self.wrap = Alignment(wrap_text=True, vertical="top")
        self.outcome_fills = {
            "No findings": self.green, "Review items": self.amber, "Validation gaps": self.red,
            "Conversion error": self.blue, "Skipped": self.blue,
        }
        self.attention = {"Finding type", "Finding code", "Reason"}
        self.coordinates = {"Migrated cell", "Migrated row", "Migrated column alias", "Migrated column name"}
        self.missing = {"Original cell(s)", "Original row", "Original column alias", "Original column name",
                        "Missing input aliases", "Missing input names"}
        self.wrapped = {"Original cell(s)", "Required inputs and values", "Reason"}
        guide = self.workbook.create_sheet("How to review")
        guide.column_dimensions["A"].width = 30
        guide.column_dimensions["B"].width = 115
        for label, description in (
            ("DIGDB migration handoff", "Filter the File Summary by file type, year or outcome."),
            ("Green", "Migrated workbook has no recorded findings."),
            ("Amber", "Migrated workbook has review items or provisional decisions."),
            ("Red", "Migrated workbook has unresolved validation requirements."),
            ("Blue", "Source and migrated cell coordinates."),
            ("Findings", "Filter by source file, finding code or migrated row."),
            ("Validation", "Start with the stated blocker. One source input can affect several calculated cells on the same row."),
            ("Review", "Check the recorded source ambiguity or template check. A review entry alone does not make a calculation invalid."),
            ("Date Fallbacks", "Period dates inferred from other source evidence or a documented default."),
        ):
            guide.append([label, description])
        headers = ("Outcome", "Year", "Type", "Original file", "Contract", "Migration status", "Source rows",
                   "Migrated rows", "Review items", "Primary failure", "Source note")
        summary = self._sheet("File Summary", headers)
        manual = None
        manual_count = 0
        for job in jobs:
            outcome = outcome_category(job.get("status"))
            source_note = job.get("source_worksheets") if outcome == "Skipped" else job.get("source_review_note")
            values = [job.get("source_year"), job.get("source_type"),
                export_cell(job.get("source_file")), export_cell(job.get("contract_id")),
                job.get("status"), job.get("source_rows"), job.get("output_rows"), job.get("review_count"),
                job.get("effective_failure_code") or job.get("failure_code")]
            fill = self.outcome_fills.get(outcome)
            summary.append([self._cell(summary, outcome, fill), *values, self._cell(summary, source_note)])
            if (include_manual_review and outcome in {"Review items", "Validation gaps"}
                    and str(job.get("source_year")) in {"2023", "2024", "2025"}
                    and source_type_slug(job.get("source_type")) == "non-laserscan"):
                if manual is None:
                    manual = self._sheet("Manual Review 2023-2025", headers)
                    guide.append(["Manual Review 2023-2025", "Non-LaserScan contracts with review items or validation gaps."])
                manual.append([self._cell(manual, outcome, fill), *values, self._cell(manual, source_note)])
                manual_count += 1
        summary.auto_filter.ref = f"A1:K{len(jobs) + 1}"
        if manual is not None:
            manual.auto_filter.ref = f"A1:K{manual_count + 1}"
        self.findings = self._sheet("Findings", EXPORT_COLUMNS)
        self.finding_count = 0
        self.finding_part = 1
        self.dates = None
        self.date_count = 0

    def _cell(self, sheet, value, fill=None, wrap=False):
        cell = WriteOnlyCell(sheet, value=export_cell(value))
        if cell.data_type == "f":
            cell.data_type = "s"
        if fill is not None:
            cell.fill = fill
        if wrap:
            cell.alignment = self.wrap
        return cell

    def _sheet(self, name, headers):
        sheet = self.workbook.create_sheet(name)
        sheet.freeze_panes = "A2"
        header_cells = []
        for col, title in enumerate(headers, 1):
            cell = self._cell(sheet, title, self.header_fill)
            cell.font = self.header_font
            header_cells.append(cell)
            width = 54 if title in self.wrapped | {"Original file", "Source note"} else max(15, len(title) + 2)
            sheet.column_dimensions[get_column_letter(col)].width = width
        sheet.append(header_cells)
        return sheet

    def _append(self, sheet, row):
        cells = []
        for name in EXPORT_COLUMNS:
            fill = None
            if name == "Outcome":
                fill = self.outcome_fills.get(row.get(name))
            elif name in self.attention:
                fill = self.red if row.get("Finding type") == "Validation" else self.amber
            elif name in self.coordinates:
                fill = self.blue
            elif name in self.missing and row.get("Missing input aliases"):
                fill = self.red
            cells.append(self._cell(sheet, row.get(name), fill, name in self.wrapped))
        sheet.append(cells)

    def _filter(self, sheet, count):
        sheet.auto_filter.ref = f"A1:{get_column_letter(len(EXPORT_COLUMNS))}{count + 1}"

    def append(self, row):
        if self.finding_count == AUDIT_ROWS_PER_TAB:
            self._filter(self.findings, self.finding_count)
            self.finding_part += 1
            self.findings = self._sheet(f"Findings {self.finding_part}", EXPORT_COLUMNS)
            self.finding_count = 0
        self._append(self.findings, row)
        self.finding_count += 1
        if row.get("Finding code") in DATE_FALLBACK_CODES:
            if self.dates is None:
                self.dates = self._sheet("Date Fallbacks", EXPORT_COLUMNS)
            self._append(self.dates, row)
            self.date_count += 1

    def save(self, path: Path) -> None:
        self._filter(self.findings, self.finding_count)
        if self.dates is not None:
            self._filter(self.dates, self.date_count)
        self.workbook.save(path)


class MigrationRepository:
    def __init__(self, register_path: Path | None = None) -> None:
        self.register_path = register_path or latest_complete_register(PROJECT_ROOT, EXPLICIT_OUTPUT_ROOT)
        self._cache = RegisterCache()
        self._lock = threading.RLock()

    def _load_jobs(self) -> list[dict[str, Any]]:
        if not self.register_path.is_file():
            return []
        mtime_ns = self.register_path.stat().st_mtime_ns
        with self._lock:
            if self._cache.jobs is not None and self._cache.mtime_ns == mtime_ns:
                return self._cache.jobs

            workbook = load_workbook(self.register_path, read_only=True, data_only=True)
            try:
                sheet = workbook["Contract Register"]
                jobs = row_dicts(sheet)
            finally:
                workbook.close()

            for index, job in enumerate(jobs):
                job["job_id"] = str(index)
                if original := job.get("source_workbook"):
                    job["source_workbook"] = str(local_source_path(original, PROJECT_ROOT))
                job.update(source_identity(job.get("source_workbook")))
                job["source_exists"] = bool((path := safe_path(job.get("source_workbook"))) and path.is_file())
                job["output_exists"] = bool((path := safe_path(job.get("output_workbook"))) and path.is_file())
                job["audit_exists"] = bool((path := safe_path(job.get("audit_workbook"))) and path.is_file())
                job["effective_failure_code"] = effective_failure_code(job)
                job["primary_cause"] = job.get("primary_cause") or job["effective_failure_code"]
                if not job["primary_cause"] and job.get("status") == "PASSED_WITH_REVIEW" and job["audit_exists"]:
                    try:
                        audit = load_workbook(safe_path(job.get("audit_workbook")), read_only=True, data_only=True)
                        try:
                            if "Review Items" in audit.sheetnames:
                                codes = Counter(str(item.get("issue_code")) for item in row_dicts(audit["Review Items"]) if item.get("issue_code"))
                                job["primary_cause"] = codes.most_common(1)[0][0] if codes else None
                        finally:
                            audit.close()
                    except (OSError, KeyError):
                        job["primary_cause"] = None

            self._cache = RegisterCache(mtime_ns=mtime_ns, jobs=jobs)
            return jobs

    def health(self) -> dict[str, Any]:
        jobs = self._load_jobs()
        return {
            "ok": self.register_path.is_file(),
            "outputRoot": str(self.register_path.parent),
            "register": str(self.register_path),
            "jobs": len(jobs),
        }

    @staticmethod
    def _summary_metrics(jobs: list[dict[str, Any]]) -> dict[str, Any]:
        status_counts = Counter(str(job.get("status") or "UNKNOWN") for job in jobs)
        failure_counts = Counter(str(job.get("effective_failure_code") or "None") for job in jobs)
        total_source_rows = sum(int(job.get("source_rows") or 0) for job in jobs)
        total_output_rows = sum(int(job.get("output_rows") or 0) for job in jobs)
        skipped = sum(1 for job in jobs if str(job.get("status") or "").startswith("SKIPPED_"))
        completed = sum(
            1
            for job in jobs
            if job.get("status") and job.get("status") not in {"QUEUED", "RUNNING", "PLANNED"}
        )
        technical_failures = sum(
            1
            for job in jobs
            if job.get("status") in {"FAILED_TECHNICAL", "FAILED_EXECUTION"}
            or job.get("failure_stage") in {"EXTRACTION", "EXCEL", "AUDIT"}
        )
        converted = [
            job for job in jobs
            if job.get("output_exists") and job.get("status") in {"PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION"}
        ]
        converted_sources = {
            _source_key(source) for job in converted if (source := job.get("source_workbook"))
        }
        return {
            "totalJobs": len(jobs),
            "migrationJobs": len(jobs) - skipped,
            "skippedJobs": skipped,
            "completedJobs": completed,
            "convertedOutputs": len(converted),
            "convertedSources": len(converted_sources),
            "technicalFailures": technical_failures,
            "sourceRows": total_source_rows,
            "outputRows": total_output_rows,
            "statusCounts": dict(status_counts),
            "failureCounts": dict(failure_counts),
        }

    @property
    def staged_laserscan_path(self) -> Path:
        return self.register_path.parent / "2021" / "2021 LaserScan review candidates.xlsx"

    def summary(self, *, include_staged_review: bool = False) -> dict[str, Any]:
        return self._summarize(self._load_jobs(), include_staged_review)

    def dashboard(self, *, include_staged_review: bool = False) -> dict[str, Any]:
        jobs = self._load_jobs()
        return {"summary": self._summarize(jobs, include_staged_review), "jobs": jobs}

    def _summarize(self, jobs: list[dict[str, Any]], include_staged_review: bool) -> dict[str, Any]:
        by_year = defaultdict(list)
        for job in jobs:
            by_year[job.get("source_year") or "Other"].append(job)
        staged_review = None
        if include_staged_review and self.staged_laserscan_path.is_file():
            try:
                workbook = load_workbook(self.staged_laserscan_path, read_only=True, data_only=True)
                try:
                    staged_review = {
                        "year": "2021",
                        "rows": max(0, (workbook["Laser-tagged candidates"].max_row or 1) - 1),
                        "sourceFile": Path(workbook["Source and rules"]["B2"].value).name,
                    }
                finally:
                    workbook.close()
            except (OSError, BadZipFile, KeyError, TypeError, ValueError):
                pass
        return {
            "generatedAt": datetime.now().astimezone().isoformat(),
            "registerPath": str(self.register_path),
            "registerAvailable": self.register_path.is_file(),
            "checkpointOnly": self.register_path.with_name("migration_errors.txt").is_file()
            and not batch_finished(self.register_path),
            **self._summary_metrics(jobs),
            "yearCounts": {year: len(items) for year, items in sorted(by_year.items())},
            "yearSummaries": {year: self._summary_metrics(items) for year, items in by_year.items()},
            "stagedReview": staged_review,
        }

    def jobs(self) -> list[dict[str, Any]]:
        return self._load_jobs()

    def job(self, job_id: str) -> dict[str, Any]:
        jobs = self._load_jobs()
        try:
            index = int(job_id)
            return jobs[index]
        except (ValueError, IndexError):
            raise KeyError(f"Unknown job: {job_id}") from None

    def job_detail(self, job_id: str, *, findings_evidence_only: bool = False) -> dict[str, Any]:
        job = dict(self.job(job_id))
        source_path = safe_path(job.get("source_workbook"))
        output_path = safe_path(job.get("output_workbook"))
        audit_path = safe_path(job.get("audit_workbook"))
        skip_reason = job.get("source_worksheets") if str(job.get("status") or "").startswith("SKIPPED_") else None
        detail: dict[str, Any] = {
            "job": job,
            "sourceSheets": workbook_sheet_names(source_path),
            "targetSheets": workbook_sheet_names(output_path),
            "mappings": [],
            "mappingLimitReached": False,
            "rowLineage": [],
            "issues": [],
            "columnMapping": [],
            "performanceEvidence": [],
            "rowTraceAvailable": False,
            "auditAvailable": bool(audit_path and audit_path.is_file()),
            "sourceNotes": [skip_reason] if skip_reason else [],
            "sourceColumnHeaders": {},
        }
        if source_path and (relative := source_relative_path(source_path)):
            if audit_path:
                scan_path = audit_path.parent.parent / "source_scan.json"
            else:
                digest = hashlib.sha256(relative.as_posix().casefold().encode()).hexdigest()[:8]
                scan_path = self.register_path.parent / relative.parts[0] / f"{source_path.stem[:55]}__{digest}" / "source_scan.json"
            try:
                scan = json.loads(scan_path.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                scan = None
            if isinstance(scan, dict) and scan.get("migration_route") == "LASERSCAN_TEMPLATE_COPY":
                detail["sourceNotes"] = scan.get("skipped") or detail["sourceNotes"]
                match = next((item for item in scan.get("scans", []) if item["source_sheet"] == job.get("source_worksheets")), None)
                if match and match["source_sheet"] in detail["sourceSheets"]:
                    source_workbook = open_audit(source_path)
                    try:
                        headers = next(source_workbook[match["source_sheet"]].iter_rows(
                            min_row=match["header_row"], max_row=match["header_row"], values_only=True), ())
                        detail["sourceColumnHeaders"] = {i: str(value) for i, value in enumerate(headers, 1) if value}
                    finally:
                        source_workbook.close()
        if audit_path is None or not audit_path.is_file():
            return detail

        laser = job.get("migration_route") == "LASERSCAN_TEMPLATE_COPY" and bool(job.get("output_rows"))
        workbook = open_audit(audit_path)
        try:
            detail["rowTraceAvailable"] = laser and "Field Comparison" in workbook.sheetnames
            if laser and "Performance Evidence" in workbook.sheetnames:
                first = row_dicts(workbook["Performance Evidence"], 1)
                if first:
                    detail["performanceCertainty"] = first[0].get("certainty")
            if "Field Comparison" in workbook.sheetnames:
                if not laser:
                    mappings = row_dicts(workbook["Field Comparison"], MAX_LINEAGE_ROWS + 1)
                    detail["mappingLimitReached"] = len(mappings) > MAX_LINEAGE_ROWS or "Field Comparison 2" in workbook.sheetnames
                    detail["mappings"] = [comparison_mapping(row) for row in mappings[:MAX_LINEAGE_ROWS]]
            if "Row Lineage" in workbook.sheetnames:
                detail["rowLineage"] = row_dicts(workbook["Row Lineage"])
            if "Column Mapping" in workbook.sheetnames:
                detail["columnMapping"] = row_dicts(workbook["Column Mapping"])

            validation_rows = [row for sheet in audit_tabs(workbook, "Validation Failures") for row in row_dicts(sheet)]
            if "Performance Evidence" in workbook.sheetnames and not laser:
                related_cells = {(int(row.get("target_row") or 0), int(row.get("target_col") or 0))
                                 for row in validation_rows}

                def relevant_evidence(row):
                    cell = (int(row.get("target_excel_row") or 0),
                            PERFORMANCE_TARGET_COLUMNS.get(str(row.get("field") or "")))
                    return cell in related_cells

                performance = row_dicts(
                    workbook["Performance Evidence"],
                    include=relevant_evidence if findings_evidence_only else None,
                ) if related_cells or not findings_evidence_only else []
                for row in performance:
                    row["target_col"] = PERFORMANCE_TARGET_COLUMNS.get(str(row.get("field") or ""))
                detail["performanceEvidence"] = performance

            lineage_by_source = {
                (str(row.get("source_sheet") or ""), int(row.get("source_row") or 0)): int(row.get("target_row") or 0)
                for row in detail["rowLineage"]
                if row.get("source_row") and row.get("target_row")
            }
            target_headers = {
                (int(row.get("targetRow") or 0), int(row.get("targetColumn") or 0)): row.get("targetHeader")
                for row in detail["mappings"]
                if row.get("targetRow") and row.get("targetColumn")
            }
            column_headers = {int(row["target_col"]): row.get("target_name") for row in detail["columnMapping"]
                              if row.get("target_col")}
            mappings_by_cell = {
                (int(row.get("targetRow") or 0), int(row.get("targetColumn") or 0)): row
                for row in detail["mappings"]
                if row.get("targetRow") and row.get("targetColumn")
            }
            performance_by_cell = {
                (int(row.get("target_excel_row") or 0), int(row.get("target_col") or 0)): row
                for row in detail["performanceEvidence"]
                if row.get("target_excel_row") and row.get("target_col")
            }

            issues: list[dict[str, Any]] = []
            for row in validation_rows:
                target_row = int(row.get("target_row") or 0)
                target_col = int(row.get("target_col") or 0)
                evidence = performance_by_cell.get((target_row, target_col))
                if evidence:
                    row["performance_evidence"] = evidence
                    row["reason"] = performance_reason(evidence) or row.get("reason")
                row["target_header"] = target_headers.get((target_row, target_col)) or column_headers.get(target_col)
                issues.append({"kind": "validation", **row})
            for sheet in audit_tabs(workbook, "Review Items"):
                for row in row_dicts(sheet):
                    code = str(row.get("issue_code") or "")
                    if not row.get("target_row") and row.get("source_row"):
                        row["target_row"] = lineage_by_source.get(
                            (str(row.get("source_sheet") or ""), int(row.get("source_row") or 0))
                        )
                    if not row.get("target_col"):
                        row["target_col"] = REVIEW_TARGET_COLUMNS.get(code)
                    target_row = int(row.get("target_row") or 0)
                    target_col = int(row.get("target_col") or 0)
                    if code in {"MANUAL_RCA_REQUIRED", "EXISTING_RCA_CATEGORY_FALLBACK", "RCA_MAPPING_REVIEW_REQUIRED", "RCA_PAIR_MISMATCH"}:
                        dependency = mappings_by_cell.get((target_row, 84))
                        if dependency and not row.get("source_column"):
                            row["source_sheet"] = dependency.get("sourceSheet")
                            row["source_row"] = dependency.get("sourceRow")
                            row["source_column"] = dependency.get("sourceColumn")
                        if dependency and row.get("source_value") in (None, ""):
                            row["source_value"] = dependency.get("oldValue")
                        if not row.get("required_inputs"):
                            row["required_inputs"] = {
                                get_column_letter(column): mappings_by_cell.get((target_row, column), {}).get("persistedValue")
                                for column in (84, 83, 90, 91, 92)
                            }
                    row["target_header"] = target_headers.get((target_row, target_col)) or column_headers.get(target_col)
                    issues.append({"kind": "review", **row})
            detail["issues"] = issues
        finally:
            workbook.close()
        return detail

    def audit_trace(self, job_id: str, target_row: int) -> dict[str, Any]:
        job = self.job(job_id)
        audit_path = safe_path(job.get("audit_workbook"))
        if job.get("migration_route") != "LASERSCAN_TEMPLATE_COPY" or not 6 <= target_row < 6 + int(job.get("output_rows") or 0):
            raise ValueError("Choose a migrated LaserScan data row")
        if not audit_path or not audit_path.is_file():
            raise FileNotFoundError("The calculation audit is unavailable")
        workbook = open_audit(audit_path)
        try:
            fields = laser_audit_row(workbook, "Field Comparison", target_row, 94, "target_row")
            performance = laser_audit_row(workbook, "Performance Evidence", target_row, 6, "target_excel_row")
            for row in performance:
                row["target_col"] = PERFORMANCE_TARGET_COLUMNS.get(row.get("field"))
            return {"mappings": [comparison_mapping(item) for item in fields], "performanceEvidence": performance}
        finally:
            workbook.close()

    def export_rows_for_job(self, job: dict[str, Any]) -> list[dict[str, Any]]:
        audit_path = safe_path(job.get("audit_workbook"))
        if audit_path is None or not audit_path.is_file():
            if not str(job.get("status") or "").startswith("FAILED"):
                return []
            return [{
                "Outcome": outcome_category(job.get("status")), "Year": job.get("source_year"),
                "Type": job.get("source_type"), "Original file": job.get("source_file"),
                "Contract": job.get("contract_id"), "Migration status": job.get("status"),
                "Finding type": "Source", "Finding code": job.get("failure_code"),
                "Reason": job.get("error"),
            }]

        workbook = open_audit(audit_path)
        try:
            column_mapping = row_dicts(workbook["Column Mapping"]) if "Column Mapping" in workbook.sheetnames else []
            columns = {
                int(row.get("target_col") or 0): row
                for row in column_mapping
                if row.get("target_col")
            }
            lineage_rows = row_dicts(workbook["Row Lineage"]) if "Row Lineage" in workbook.sheetnames else []
            lineage = {
                (str(row.get("source_sheet") or ""), int(row.get("source_row") or 0)): int(row.get("target_row") or 0)
                for row in lineage_rows
                if row.get("source_row") and row.get("target_row")
            }
            validation_rows = [row for sheet in audit_tabs(workbook, "Validation Failures") for row in row_dicts(sheet)]
            review_rows = [row for sheet in audit_tabs(workbook, "Review Items") for row in row_dicts(sheet)]
            review_rows = distinct_review_rows(validation_rows, review_rows)
            affected_performance = {
                (row.get("target_row"), row.get("target_col")) for row in validation_rows
                if row.get("target_col") in PERFORMANCE_TARGET_COLUMNS.values()
            }
            performance_rows = [row for sheet in audit_tabs(workbook, "Performance Evidence")
                                for row in row_dicts(sheet, include=lambda row:
                                    (row.get("target_excel_row"), PERFORMANCE_TARGET_COLUMNS.get(row.get("field"))) in affected_performance)]
            performance_by_cell = {(row["target_excel_row"], PERFORMANCE_TARGET_COLUMNS[row["field"]]): row
                                   for row in performance_rows}
            needed_columns = defaultdict(set)
            needed_sources = set()
            for issue in validation_rows:
                row, col = issue.get("target_row"), issue.get("target_col")
                evidence = performance_by_cell.get((row, col))
                needed_columns[row].add(col)
                needed_columns[row].update(performance_related_columns(evidence) if evidence
                                           else CALCULATION_PREREQUISITES.get(col, ()))
            for issue in review_rows:
                row = issue.get("target_row") or lineage.get((issue.get("source_sheet"), issue.get("source_row")))
                code = issue.get("issue_code")
                col = issue.get("target_col") or REVIEW_TARGET_COLUMNS.get(code)
                needed_columns[row].add(col)
                if code in PEAK_POF_REVIEW_CODES:
                    needed_columns[row].update((35, 36, 37, 26))
                if code in {"MANUAL_RCA_REQUIRED", "EXISTING_RCA_CATEGORY_FALLBACK", "RCA_MAPPING_REVIEW_REQUIRED", "RCA_PAIR_MISMATCH"}:
                    needed_columns[row].update((83, 84))
                if code == "PERIOD_INFERRED_FROM_ILI_RECEIVE_DATE":
                    needed_columns[row].add(11)
                if issue.get("source_column"):
                    needed_sources.add((row, issue.get("source_sheet"), issue["source_column"]))

            def needed(comparison):
                row = comparison.get("target_row")
                return (comparison.get("target_col") in needed_columns.get(row, ())
                        or (row, comparison.get("source_sheet"), comparison.get("source_column")) in needed_sources)

            comparisons_by_target: dict[tuple[int, int], list[dict[str, Any]]] = {}
            comparisons_by_source: dict[tuple[int, str, int], dict[str, Any]] = {}
            for sheet in audit_tabs(workbook, "Field Comparison"):
                for comparison in iter_records(sheet, include=needed):
                    key = (int(comparison.get("target_row") or 0), int(comparison.get("target_col") or 0))
                    if key[0] and key[1]:
                        comparisons_by_target.setdefault(key, []).append(comparison)
                    source_key = (key[0], str(comparison.get("source_sheet") or ""), int(comparison.get("source_column") or 0))
                    if source_key[0] and source_key[1] and source_key[2]:
                        comparisons_by_source[source_key] = comparison

            def column_name(column: int) -> str:
                return str(columns.get(column, {}).get("target_name") or f"Column {get_column_letter(column)}")

            def source_name(column: int) -> str | None:
                value = columns.get(column, {}).get("source_name")
                return str(value) if value not in (None, "") else None

            def add_required_inputs(row: dict[str, Any], target_row: int, required: list[int]) -> None:
                if not required or not target_row:
                    return
                details = []
                missing = []
                for column in dict.fromkeys(required):
                    comparison = comparisons_by_target.get((target_row, column), [])
                    value = comparison[0].get("persisted_value") if comparison else None
                    alias = get_column_letter(column)
                    details.append(f"{alias} — {column_name(column)} = {export_cell(value) if value not in (None, '') else 'blank'}")
                    if value in (None, ''):
                        missing.append(column)
                row["Required inputs and values"] = "; ".join(details)
                row["Missing input aliases"] = ", ".join(get_column_letter(column) for column in missing) or None
                row["Missing input names"] = "; ".join(column_name(column) for column in missing) or None
                if missing:
                    missing_source = [mapping for column in missing for mapping in comparisons_by_target.get((target_row, column), [])]
                    row["Missing original cell(s)"] = "; ".join(dict.fromkeys(
                        f"{item.get('source_sheet')}!{get_column_letter(int(item.get('source_column')))}{int(item.get('source_excel_row') or item.get('source_row'))}"
                        for item in missing_source if item.get("source_column") and item.get("source_excel_row")
                    )) or None
                    row["Missing original column name(s)"] = "; ".join(dict.fromkeys(
                        str(item.get("source_header")) for item in missing_source if item.get("source_header")
                    )) or None

            def add_source_evidence(row: dict[str, Any], mappings: list[dict[str, Any]]) -> None:
                evidence: list[dict[str, Any]] = []
                seen: set[tuple[str, int, int, int]] = set()
                for mapping in mappings:
                    sheet = str(mapping.get("source_sheet") or "")
                    source_row = int(mapping.get("source_excel_row") or mapping.get("source_row") or 0)
                    source_col = int(mapping.get("source_column") or 0)
                    target_col = int(mapping.get("target_col") or 0)
                    key = (sheet, source_row, source_col, target_col)
                    if not sheet or not source_row or key in seen:
                        continue
                    seen.add(key)
                    evidence.append(mapping)
                if not evidence:
                    return
                row["Original cell(s)"] = "; ".join(
                    (
                        f"{item.get('source_sheet')}!{get_column_letter(int(item.get('source_column')))}{int(item.get('source_excel_row') or item.get('source_row'))}"
                        if item.get("source_column")
                        else f"{item.get('source_sheet')}!row {int(item.get('source_excel_row') or item.get('source_row'))} "
                             f"(target {get_column_letter(int(item.get('target_col') or 0))} is derived; no one-to-one source column)"
                    )
                    for item in evidence
                )
                row["Original sheet"] = "; ".join(dict.fromkeys(str(item.get("source_sheet")) for item in evidence))
                row["Original row"] = "; ".join(dict.fromkeys(str(int(item.get("source_excel_row") or item.get("source_row"))) for item in evidence))
                row["Original column alias"] = "; ".join(
                    dict.fromkeys(
                        get_column_letter(int(item.get("source_column")))
                        if item.get("source_column")
                        else f"— (target {get_column_letter(int(item.get('target_col') or 0))} derived)"
                        for item in evidence
                    )
                )
                row["Original column name"] = "; ".join(
                    dict.fromkeys(
                        str(item.get("source_header"))
                        if item.get("source_header")
                        else f"No one-to-one legacy column for {item.get('target_header') or column_name(int(item.get('target_col') or 0))}"
                        for item in evidence
                    )
                )
                row["Original value(s)"] = "; ".join(
                    (
                        f"{get_column_letter(int(item.get('source_column')))} = "
                        f"{export_cell(item.get('old_value')) if item.get('old_value') not in (None, '') else 'blank'}"
                        if item.get("source_column")
                        else f"Target {get_column_letter(int(item.get('target_col') or 0))} derived input = blank"
                    )
                    for item in evidence
                )

            def base_row(kind: str, code: Any, target_row: int, target_col: int) -> dict[str, Any]:
                return {
                    "Outcome": outcome_category(job.get("status")),
                    "Year": job.get("source_year"),
                    "Type": job.get("source_type"),
                    "Original file": job.get("source_file"),
                    "Contract": job.get("contract_id"),
                    "Migration status": job.get("status"),
                    "Finding type": kind,
                    "Finding code": str(code or "REVIEW_REQUIRED"),
                    "Migrated cell": f"Excavation Correlation!{get_column_letter(target_col)}{target_row}" if target_row and target_col else None,
                    "Migrated row": target_row or None,
                    "Migrated column alias": get_column_letter(target_col) if target_col else None,
                    "Migrated column name": column_name(target_col) if target_col else None,
                    "Original sheet": None,
                    "Original row": None,
                    "Original column alias": None,
                    "Original column name": source_name(target_col) if target_col else None,
                    "Original cell(s)": None,
                    "Original value(s)": None,
                    "Missing input aliases": None,
                    "Missing input names": None,
                    "Missing original cell(s)": None,
                    "Missing original column name(s)": None,
                    "Required inputs and values": None,
                    "Actual value": None,
                    "Expected value": None,
                    "Reason": None,
                }

            results: list[dict[str, Any]] = []
            if validation_rows:
                for issue in validation_rows:
                    target_row = int(issue.get("target_row") or 0)
                    target_col = int(issue.get("target_col") or 0)
                    evidence = performance_by_cell.get((target_row, target_col))
                    row = base_row("Validation", issue.get("issue_code") or issue.get("failure_code"), target_row, target_col)
                    row["Actual value"] = export_cell(issue.get("actual"))
                    row["Expected value"] = export_cell(issue.get("expected"))
                    row["Reason"] = str(performance_reason(evidence or {}) or issue.get("reason") or "")
                    if evidence:
                        inputs = evidence.get("inputs") if isinstance(evidence.get("inputs"), dict) else {}
                        related = performance_related_columns(evidence)
                        missing = [
                            column for column in related
                            if inputs.get(get_column_letter(column)) in (None, "")
                        ]
                        row["Missing input aliases"] = ", ".join(get_column_letter(column) for column in missing) or None
                        row["Missing input names"] = "; ".join(column_name(column) for column in missing) or None
                        row["Required inputs and values"] = "; ".join(
                            f"{get_column_letter(column)} — {column_name(column)} = {export_cell(inputs.get(get_column_letter(column))) if inputs.get(get_column_letter(column)) not in (None, '') else 'blank'}"
                            for column in related
                        )
                        source_mappings = [
                            mapping
                            for column in missing
                            for mapping in comparisons_by_target.get((target_row, column), [])
                        ]
                        add_source_evidence(row, source_mappings)
                    else:
                        add_source_evidence(row, comparisons_by_target.get((target_row, target_col), []))
                        if target_col in CALCULATION_PREREQUISITES:
                            add_required_inputs(row, target_row, CALCULATION_PREREQUISITES[target_col])
                    results.append(row)

            if review_rows:
                for issue in review_rows:
                    code = str(issue.get("issue_code") or "REVIEW_REQUIRED")
                    source_sheet = str(issue.get("source_sheet") or "")
                    source_row = int(issue.get("source_row") or 0)
                    source_col = int(issue.get("source_column") or 0)
                    target_row = int(issue.get("target_row") or 0)
                    if not target_row and source_row:
                        target_row = lineage.get((source_sheet, source_row), 0)
                    target_col = int(issue.get("target_col") or REVIEW_TARGET_COLUMNS.get(code) or 0)
                    row = base_row("Review", code, target_row, target_col)
                    target_comparisons = comparisons_by_target.get((target_row, target_col), [])
                    target_comparison = target_comparisons[0] if target_comparisons else None
                    row["Original sheet"] = source_sheet or None
                    row["Original row"] = source_row or None
                    row["Original column alias"] = get_column_letter(source_col) if source_col else None
                    row["Original column name"] = source_name(target_col)
                    matching_source = comparisons_by_source.get((target_row, source_sheet, source_col))
                    if matching_source:
                        row["Original column name"] = matching_source.get("source_header")
                    if source_sheet and source_row and source_col:
                        row["Original cell(s)"] = f"{source_sheet}!{get_column_letter(source_col)}{source_row}"
                        value = issue.get("source_value")
                        if value in (None, "") and matching_source:
                            value = matching_source.get("old_value")
                        row["Original value(s)"] = (
                            f"{get_column_letter(source_col)} = {export_cell(value) if value not in (None, '') else 'blank'}"
                        )
                    else:
                        related_col = 84 if code in {
                            "MANUAL_RCA_REQUIRED", "EXISTING_RCA_CATEGORY_FALLBACK",
                            "RCA_MAPPING_REVIEW_REQUIRED", "RCA_PAIR_MISMATCH",
                        } else target_col
                        add_source_evidence(row, comparisons_by_target.get((target_row, related_col), []))
                    row["Actual value"] = export_cell(target_comparison.get("persisted_value")) if target_comparison else None
                    row["Expected value"] = export_cell(target_comparison.get("expected_value")) if target_comparison else None
                    row["Reason"] = str(issue.get("reason") or "")
                    required_inputs = issue.get("required_inputs")
                    if isinstance(required_inputs, dict):
                        row["Required inputs and values"] = "; ".join(
                            f"{name} = {export_cell(value) if value not in (None, '') else 'blank'}"
                            for name, value in required_inputs.items()
                        )
                    if code == "MANUAL_RCA_REQUIRED":
                        row["Missing input aliases"] = f"{get_column_letter(83)}, {get_column_letter(84)}"
                        row["Missing input names"] = "Main RCA Category; Main RCA Error"
                    elif code == "LEGACY_PEAK_POF_RETAINED":
                        add_required_inputs(row, target_row, [35, 36, 37, 26])
                    elif code == "NDE_PEAK_POF_SOURCE_REVIEW_REQUIRED":
                        add_required_inputs(row, target_row, [36, 37, 26])
                    elif code in {"EXISTING_RCA_CATEGORY_FALLBACK", "RCA_MAPPING_REVIEW_REQUIRED"}:
                        add_required_inputs(row, target_row, [83, 84])
                    elif code == "PERIOD_YEAR_ONLY_ASSUMED_JANUARY":
                        period_source = target_comparison or matching_source
                        if period_source:
                            original = export_cell(period_source.get("old_value"))
                            row["Required inputs and values"] = f"Original Period = {original} (year only)"
                        row["Reason"] = (f"Year-only Period {export_cell(issue.get('source_value'))} was provisionally "
                                         f"set to January. Confirm this assumption with Emma; migrated Period is {row['Actual value']}.")
                    elif code == "PERIOD_INFERRED_FROM_ILI_RECEIVE_DATE":
                        receive_comparisons = comparisons_by_target.get((target_row, 11), [])
                        evidence = [item for item in (target_comparison, receive_comparisons[0] if receive_comparisons else None) if item]
                        add_source_evidence(row, evidence)
                        row["Required inputs and values"] = "; ".join(
                            f"{get_column_letter(int(item['source_column']))} (original) {item.get('source_header') or item.get('target_header')} = "
                            f"{export_cell(item.get('old_value')) if item.get('old_value') not in (None, '') else 'blank'}"
                            for item in evidence if item.get("source_column")
                        ) or None
                        if target_comparison and receive_comparisons:
                            receive = receive_comparisons[0]
                            source_address = (
                                f"{receive.get('source_sheet')}!"
                                f"{get_column_letter(int(receive['source_column']))}"
                                f"{int(receive.get('source_excel_row') or receive.get('source_row'))}"
                                if receive.get("source_sheet") and receive.get("source_column")
                                and (receive.get("source_excel_row") or receive.get("source_row")) else "original ILI Receive Date cell"
                            )
                            period_value = export_cell(target_comparison.get("old_value"))
                            receive_value = export_cell(receive.get("old_value"))
                            row["Reason"] = (
                                f"Source Period {period_value if period_value not in (None, '') else 'blank'} had no month/quarter; "
                                f"used ILI Receive Date {receive_value} at {source_address} "
                                f"to set migrated Period {row['Actual value']}."
                            )
                    results.append(row)
            return results
        finally:
            workbook.close()

    def job_findings_csv(self, job_id: str) -> tuple[str, bytes]:
        job = dict(self.job(job_id))
        rows = self.export_rows_for_job(job)
        return self.findings_csv_for_job(job, rows, fallback=f"job_{job_id}")

    def findings_csv_for_job(
        self,
        job: dict[str, Any],
        rows: list[dict[str, Any]] | None = None,
        fallback: str = "job",
    ) -> tuple[str, bytes]:
        rows = self.export_rows_for_job(job) if rows is None else rows
        output = io.StringIO(newline="")
        writer = csv.DictWriter(output, fieldnames=EXPORT_COLUMNS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
        contract = safe_filename(job.get("contract_id") or job.get("source_file"), fallback)
        return f"{contract}_migration_findings.csv", ("\ufeff" + output.getvalue()).encode("utf-8")

    def _handoff_workbook(self, jobs: list[dict[str, Any]], findings: list[dict[str, Any]]) -> Workbook:
        workbook = Workbook()
        summary = workbook.active
        summary.title = "File Summary"
        summary_headers = [
            "Outcome", "Year", "Type", "Original file", "Contract", "Migration status",
            "Source rows", "Migrated rows", "Review items", "Primary failure",
        ]
        summary.append(summary_headers)
        for job in jobs:
            summary.append([
                outcome_category(job.get("status")), job.get("source_year"), job.get("source_type"),
                job.get("source_file"), job.get("contract_id"), job.get("status"),
                job.get("source_rows"), job.get("output_rows"), job.get("review_count"), job.get("effective_failure_code") or job.get("failure_code"),
            ])

        findings_sheet = workbook.create_sheet("Findings")
        findings_sheet.append(EXPORT_COLUMNS)
        for row in findings:
            findings_sheet.append([export_cell(row.get(column)) for column in EXPORT_COLUMNS])
        date_rows = [row for row in findings if row.get("Finding code") in DATE_FALLBACK_CODES]
        date_sheet = None
        if date_rows:
            date_sheet = workbook.create_sheet("Date Fallbacks")
            date_sheet.append(EXPORT_COLUMNS)
            for row in date_rows:
                date_sheet.append([export_cell(row.get(column)) for column in EXPORT_COLUMNS])

        guide = workbook.create_sheet("How to review", 0)
        guide.append(["DIGDB migration handoff"])
        guide.append(["Colour", "Meaning"])
        guide.append(["Green", "Migrated workbook has no recorded validation or review findings"])
        guide.append(["Amber", "Migrated workbook has review items or provisional decisions"])
        guide.append(["Red", "Migrated workbook has unresolved validation requirements"])
        guide.append(["Blue", "Source/target cell coordinates for traceability"])
        guide.append([])
        guide.append(["How to use the Findings sheet"])
        guide.append(["Filter by Original file, Finding code or Migrated row. Original cell(s) gives the exact legacy worksheet address; Missing input aliases lists the migrated prerequisites that prevented a result."])
        guide.column_dimensions["A"].width = 24
        guide.column_dimensions["B"].width = 110
        guide["A1"].font = Font(bold=True, size=16, color="FFFFFF")
        guide["A1"].fill = PatternFill("solid", fgColor="1F4E78")
        guide["A2"].font = guide["B2"].font = Font(bold=True, color="FFFFFF")
        guide["A2"].fill = guide["B2"].fill = PatternFill("solid", fgColor="1F4E78")
        for row_number, color in ((3, "C6EFCE"), (4, "FFEB9C"), (5, "FFC7CE"), (6, "D9EAF7")):
            guide.cell(row_number, 1).fill = PatternFill("solid", fgColor=color)
        guide["A9"].alignment = Alignment(wrap_text=True, vertical="top")
        guide.merge_cells("A9:B11")
        if date_rows:
            guide["A12"] = "Date Fallbacks lists Period dates inferred from a source date, a year-only January assumption, or an annotated quarter. It shows source evidence, the expected date and the saved migrated date."
            guide["A12"].alignment = Alignment(wrap_text=True, vertical="top")
            guide.merge_cells("A12:B13")

        fills = {
            "No findings": PatternFill("solid", fgColor="C6EFCE"),
            "Review items": PatternFill("solid", fgColor="FFEB9C"),
            "Validation gaps": PatternFill("solid", fgColor="FFC7CE"),
            "Conversion error": PatternFill("solid", fgColor="D9EAF7"),
            "Skipped": PatternFill("solid", fgColor="D9EAF7"),
        }
        validation_fill = PatternFill("solid", fgColor="FFC7CE")
        review_fill = PatternFill("solid", fgColor="FFEB9C")
        link_fill = PatternFill("solid", fgColor="D9EAF7")
        header_fill = PatternFill("solid", fgColor="1F4E78")
        finding_columns = {cell.value: cell.column - 1 for cell in findings_sheet[1]}
        attention_columns = tuple(finding_columns[name] for name in ("Finding type", "Finding code", "Reason"))
        link_columns = tuple(finding_columns[name] for name in ("Migrated cell", "Migrated row", "Migrated column alias", "Migrated column name"))
        missing_columns = tuple(finding_columns[name] for name in ("Original cell(s)", "Original row", "Original column alias", "Original column name", "Missing input aliases", "Missing input names"))
        wrapped_columns = tuple(finding_columns[name] for name in ("Original cell(s)", "Required inputs and values", "Reason"))
        wrapped_alignment = Alignment(wrap_text=True, vertical="top")
        for sheet in (summary, findings_sheet, *([date_sheet] if date_sheet is not None else [])):
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            for cell in sheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = header_fill
            for row in sheet.iter_rows(min_row=2):
                outcome = row[0].value
                if outcome in fills:
                    row[0].fill = fills[outcome]
                if sheet.title in {"Findings", "Date Fallbacks"}:
                    attention_fill = validation_fill if row[finding_columns["Finding type"]].value == "Validation" else review_fill
                    for column in attention_columns:
                        row[column].fill = attention_fill
                    for column in link_columns:
                        row[column].fill = link_fill
                    if row[finding_columns["Missing input aliases"]].value:
                        for column in missing_columns:
                            row[column].fill = validation_fill
                    for column in wrapped_columns:
                        row[column].alignment = wrapped_alignment
            for column_number, header in enumerate(sheet[1], 1):
                sample_values = [str(sheet.cell(row_number, column_number).value or "") for row_number in range(1, min(sheet.max_row, 200) + 1)]
                sheet.column_dimensions[get_column_letter(column_number)].width = min(60, max(11, max(map(len, sample_values), default=len(str(header.value))) + 2))

        return workbook

    def _workbook_bytes(self, workbook: Workbook) -> bytes:
        output = io.BytesIO()
        workbook.save(output)
        return output.getvalue()

    def job_findings_xlsx(self, job_id: str) -> tuple[str, bytes]:
        job = dict(self.job(job_id))
        rows = self.export_rows_for_job(job)
        contract = safe_filename(job.get("contract_id") or job.get("source_file"), f"job_{job_id}")
        return f"{contract}_migration_findings.xlsx", self._workbook_bytes(self._handoff_workbook([job], rows))

    def bulk_findings_xlsx(self) -> tuple[str, bytes]:
        jobs = [dict(job) for job in self.jobs()]
        audit_jobs = [job for job in jobs if job.get("audit_exists")]
        with ThreadPoolExecutor(max_workers=4) as executor:
            findings_by_job = list(executor.map(self.export_rows_for_job, audit_jobs))
        findings = [row for rows in findings_by_job for row in rows]
        return "DIGDB_migration_handoff.xlsx", self._workbook_bytes(self._handoff_workbook(jobs, findings))

    @staticmethod
    def _deploy_emma_review_tree(staging: Path, destination: Path) -> None:
        if staging.parent != destination.parent:
            raise ValueError("Emma staging and destination must share a parent")
        if not destination.exists():
            staging.replace(destination)
            return
        # Match the staging name length so Windows can still reach deep files
        # after the old package has been renamed.
        backup = destination.with_name(f".b-{uuid.uuid4().hex[:8]}")
        if backup.exists():
            raise FileExistsError(f"An earlier Emma package backup needs attention: {backup}")
        try:
            destination.replace(backup)
        except OSError as exc:
            raise PermissionError(f"Close open files in {destination} before rebuilding Emma review") from exc
        try:
            staging.replace(destination)
        except Exception:
            backup.replace(destination)
            raise
        # The replacement is complete. Remove only the sibling backup made above.
        if backup.parent.resolve() != destination.parent.resolve():
            raise RuntimeError("Emma backup is outside its destination parent")
        for attempt in range(5):
            try:
                shutil.rmtree(backup)
                break
            except OSError as exc:
                if attempt < 4:
                    time.sleep(0.25 * (attempt + 1))
                else:
                    print(f"[Emma review] New package is ready at {destination}; "
                          f"old backup remains at {backup}: {exc}", flush=True)

    def build_emma_review_tree(
        self, destination: Path, *, emat: MigrationRepository | None = None, staged_laserscan: Path | None = None,
        staged_kmi: Path | None = None, mapping_review: Path | None = None, laser_only: bool = False,
    ) -> Path:
        destination = destination.resolve()
        destination.parent.mkdir(parents=True, exist_ok=True)
        # A short staging name keeps the same path budget as emma-review on Windows.
        staging = Path(tempfile.mkdtemp(prefix=".e-", dir=destination.parent))
        longest_root = max((staging, destination), key=lambda path: len(str(path)))
        jobs = [] if laser_only else [dict(job) for job in self.jobs()]
        laser_repository = self if laser_only else emat
        if laser_repository is not None:
            overlap_notes = laser_repository.source_overlap_notes()
            jobs.extend({**job, "source_type": "LaserScan", "source_review_note": overlap_notes.get(
                str(safe_path(job.get("source_workbook"))).casefold())} for job in laser_repository.jobs())
        combined = EmmaFindingsWriter(jobs, include_manual_review=True)
        source_groups: dict[tuple[str, str, str, str], set[str]] = {}
        source_limits: dict[tuple[str, str, str, str, str], int] = {}
        for job in jobs:
            outcome = emma_outcome_slug(job.get("status"))
            if outcome is None:
                continue
            source_path = safe_path(job.get("source_workbook"))
            source_value = str(source_path or job.get("source_workbook") or "").casefold()
            source_name = migration_folder_name(source_path.stem if source_path else job.get("source_file"))
            type_name = source_type_slug(job.get("source_type"))
            year = str(job.get("source_year") or "unknown-year")
            group = (type_name, outcome, year, source_name)
            source_groups.setdefault(group, set()).add(source_value)
            contract = compact_filename(job.get("contract_id"), "source-review")
            output_path = safe_path(job.get("output_workbook"))
            output_name = f"{contract}_corr_mfl{output_path.suffix.lower()}" if output_path else ""
            finding_name = f"{contract}_migration_findings.xlsx"
            # Each descendant carries its own original. Reserve enough space for
            # the contract folder and the longest of its three filenames.
            parent = longest_root / type_name / outcome / year
            max_original_length = 250 - len(str(parent)) - len(contract) - 19
            original_length = min(len(source_path.name) + 10, max_original_length) if source_path else 0
            tail_length = len(contract) + 5 + max(original_length, len(output_name), len(finding_name))
            limit = 250 - len(str(parent)) - 2 - tail_length
            key = (*group, source_value)
            source_limits[key] = min(source_limits.get(key, 110), limit)
        used_contracts: Counter[tuple[str, str, str, str, str]] = Counter()
        for index, job in enumerate(jobs, 1):
            outcome = emma_outcome_slug(job.get("status"))
            if outcome is None:
                continue
            if index == 1 or index % 10 == 0 or index == len(jobs):
                print(f"[Emma review {index}/{len(jobs)}] {job.get('contract_id') or job.get('source_file')}", flush=True)
            # Keep the whole package path within Windows' usual 260-character
            # limit for long multi-contract worksheet labels.
            contract = compact_filename(job.get("contract_id"), "source-review")
            type_name = source_type_slug(job.get("source_type"))
            year = str(job.get("source_year") or "unknown-year")
            source_path = safe_path(job.get("source_workbook"))
            source_name = migration_folder_name(source_path.stem if source_path else job.get("source_file"))
            source_key = (type_name, outcome, year, source_name)
            source_value = str(source_path or job.get("source_workbook") or "").casefold()
            if len(source_groups.get(source_key, ())) > 1:
                source_hash = hashlib.sha1(str(source_path or job.get("source_workbook")).casefold().encode("utf-8")).hexdigest()[:7]
                source_name = f"{source_name[:101].rstrip(' .')}__{source_hash}"
            source_name = bounded_migration_folder_name(source_name, source_limits[(*source_key, source_value)])
            source_folder = staging / type_name / outcome / year / source_name
            source_folder.mkdir(parents=True, exist_ok=True)
            contract_key = (type_name, outcome, year, source_name, contract)
            used_contracts[contract_key] += 1
            folder_name = contract if used_contracts[contract_key] == 1 else f"{contract[:100]}__{used_contracts[contract_key]}"
            folder = source_folder / folder_name
            folder.mkdir(parents=True, exist_ok=True)
            output_path = safe_path(job.get("output_workbook"))
            output_name = f"{contract}_corr_mfl{output_path.suffix.lower()}" if output_path else ""
            if source_path and source_path.is_file():
                # An existing new-correlation source can already have the exact
                # derived filename. Keep the derived name stable and distinguish
                # the original only for that collision.
                original_name = (f"original__{source_path.name}"
                                 if source_path.name.casefold() == output_name.casefold()
                                 else source_path.name)
                final_folder = longest_root / folder.relative_to(staging)
                max_filename = 250 - len(str(final_folder)) - 1
                if len(original_name) > max_filename:
                    stem = bounded_migration_folder_name(Path(original_name).stem, max_filename - len(source_path.suffix))
                    original_name = stem + source_path.suffix
                shutil.copy2(source_path, folder / original_name)
            if output_path and output_path.is_file():
                shutil.copy2(output_path, folder / output_name)
            if job.get("output_digest") and (not output_path or not output_path.is_file()):
                raise FileNotFoundError(f"Saved migration workbook missing: {job.get('output_workbook')}")
            rows = self.export_rows_for_job(job)
            individual = EmmaFindingsWriter([job])
            for row in rows:
                individual.append(row)
                combined.append(row)
            individual.save(folder / f"{contract}_migration_findings.xlsx")
        for staged_review, year in ((staged_laserscan, "2021"), (staged_kmi, "2023")):
            if staged_review is None or not staged_review.is_file():
                continue
            review = load_workbook(staged_review, read_only=True)
            try:
                rules = review["Source and rules"]
                original = local_source_path(rules["B2"].value, PROJECT_ROOT)
                originals = [original]
                if year == "2023" and (companion := rules["B3"].value):
                    originals.append(local_source_path(companion, PROJECT_ROOT))
            finally:
                review.close()
            prefix = staging / "laserscan" / "review-items" / year
            source_label = bounded_migration_folder_name(original.stem, 45)
            folder = prefix / source_label / "source-review"
            folder.mkdir(parents=True)
            for source in originals:
                original_name = bounded_migration_folder_name(source.stem, 45) + source.suffix
                if source.is_file():
                    shutil.copy2(source, folder / original_name)
                else:
                    print(f"[Emma review] Original for the staged LaserScan workbook is unavailable: {source}", flush=True)
            shutil.copy2(staged_review, folder / staged_review.name)
        print("[Emma review] Building combined findings workbook", flush=True)
        combined.save(staging / "DIGDB_migration_handoff.xlsx")
        if mapping_review is not None and mapping_review.is_file():
            shutil.copy2(mapping_review, staging / mapping_review.name)
        (staging / "README.txt").write_text(
            "DIGDB Emma review package\n\n"
            "Folders are organised as <file-type>/<no-findings|review-items|validation-gaps|conversion-error>/<year>/<original-file-name>/<contract>.\n"
            "Open the File Summary and Findings tabs for the outcome of each source, including jobs held before a workbook could be created.\n"
            "Each contract folder contains the original workbook, its migrated workbook when available, and a styled .xlsx findings workbook.\n"
            "When available, the 2021 LaserScan source-review folder includes staged evidence for the mixed Enbridge workbook. Those rows are pending approval for template conversion.\n"
            "The 2023 LaserScan source-review folder includes the mixed KMI listing and correlation cross-check when available. PPS and units require confirmation.\n"
            "If the original and migrated filenames would collide, the original is prefixed original__.\n"
            "Very long original filenames or folder names are shortened with a stable hash to keep Windows paths usable. The register preserves the original name.\n"
            "Open DIGDB_migration_handoff.xlsx for the complete filterable register.\n",
            encoding="utf-8",
        )
        self._deploy_emma_review_tree(staging, destination)
        return destination

    def source_overlap_notes(self) -> dict[str, str]:
        report = self.register_path.with_name("LaserScan provenance and verification.xlsx")
        if not report.is_file():
            return {}
        workbook = load_workbook(report, data_only=True)
        notes = defaultdict(list)
        try:
            if "Repeated feature listings" not in workbook.sheetnames:
                return {}
            for row in workbook["Repeated feature listings"].iter_rows(min_row=2):
                if not row[9].hyperlink or not row[10].hyperlink:
                    continue
                for link, year, other_name in ((row[9], row[3].value, row[4].value),
                                               (row[10], row[1].value, row[2].value)):
                    source = (report.parent / link.hyperlink.target).resolve()
                    notes[str(source).casefold()].append(f"{row[7].value:,} matching rows with {year} {other_name}.")
        finally:
            workbook.close()
        return {source: " ".join(items) + " Confirm the intended report before release." for source, items in notes.items()}

    def grid(
        self,
        job_id: str,
        side: str,
        sheet_name: str,
        row_start: int,
        row_end: int,
        column_start: int,
        column_end: int,
    ) -> dict[str, Any]:
        job = self.job(job_id)
        key = "source_workbook" if side == "source" else "output_workbook"
        path = safe_path(job.get(key))
        if path is None or not path.is_file():
            raise FileNotFoundError(f"{side.title()} workbook is unavailable")

        row_start = max(1, row_start)
        row_end = min(max(row_start, row_end), row_start + MAX_GRID_ROWS - 1)
        column_start = max(1, column_start)
        column_end = min(max(column_start, column_end), column_start + MAX_GRID_COLUMNS - 1)

        # Match the migration extractor and audit, which read saved formula
        # results. Showing formula text here makes the original grid disagree
        # with the value that was actually migrated.
        workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        try:
            worksheet_names = {sheet.title for sheet in workbook.worksheets}
            if sheet_name not in worksheet_names:
                raise KeyError(f"Worksheet not found: {sheet_name}")
            sheet = workbook[sheet_name]
            columns = [
                {"field": get_column_letter(column), "excelColumn": column}
                for column in range(column_start, column_end + 1)
            ]
            rows: list[dict[str, Any]] = []
            for excel_row, values in enumerate(
                sheet.iter_rows(
                    min_row=row_start,
                    max_row=row_end,
                    min_col=column_start,
                    max_col=column_end,
                    values_only=True,
                ),
                row_start,
            ):
                item: dict[str, Any] = {"__row": excel_row}
                for offset, value in enumerate(values, column_start):
                    item[get_column_letter(offset)] = json_value(value)
                rows.append(item)
            return {
                "path": str(path),
                "sheet": sheet_name,
                "side": side,
                "rowStart": row_start,
                "rowEnd": row_end,
                "columnStart": column_start,
                "columnEnd": column_end,
                "maxRow": sheet.max_row,
                "maxColumn": sheet.max_column,
                "columns": columns,
                "rows": rows,
            }
        finally:
            workbook.close()


def resolve_emma_registers(
    project_root: Path, *, nonlaser_output: str | Path | None = None,
    laser_output: str | Path | None = None, require_both: bool = True,
) -> dict[str, Path]:
    """Select saved handoff registers from the standard folders or explicit overrides."""
    output = (project_root / "discovery_output").resolve()
    filename = "migration_master_register.xlsx"
    settings = {
        "Non-LaserScan": ("non-laserscan", nonlaser_output, "NON_LASERSCAN_OUTPUT_DIRECTORY"),
        "LaserScan": ("laserscan", laser_output, "LASERSCAN_OUTPUT_DIRECTORY"),
    }
    selected: dict[str, Path] = {}
    missing: dict[str, Path] = {}
    for kind, (folder, override, setting) in settings.items():
        location = output / (override or folder)
        register = location if location.suffix.casefold() == ".xlsx" else location / filename
        if not register.is_file():
            if require_both:
                raise FileNotFoundError(f"{kind} register missing at {register}. Check {setting}.")
            missing[kind] = register
            continue
        selected[kind] = register.resolve()

    if not selected:
        raise FileNotFoundError("No saved migration registers found. Expected " + " or ".join(map(str, missing.values())))
    if len(selected) == 2 and selected["Non-LaserScan"].samefile(selected["LaserScan"]):
        raise ValueError("Select a separate register for each inspection type.")
    for kind, path in missing.items():
        print(f"[Emma review] Skipping {kind}. No saved register at {path}.", flush=True)
    return selected


def build_emma_review(project_root: Path, registers: dict[str, Path]) -> Path:
    """Build a handoff for the explicitly selected inspection types."""
    nonlaser = registers.get("Non-LaserScan")
    laser = registers.get("LaserScan")
    primary_register = nonlaser or laser
    if primary_register is None:
        raise FileNotFoundError("Select at least one saved migration register for the Emma handoff.")
    for kind, path in registers.items():
        if not path.is_file():
            raise FileNotFoundError(f"{kind} migration register missing: {path}")
    if nonlaser is not None and laser is not None and laser.samefile(nonlaser):
        raise ValueError(f"Use different registers for Non-LaserScan and LaserScan: {laser}")
    primary = MigrationRepository(primary_register)
    emat = MigrationRepository(laser) if nonlaser is not None and laser is not None else None
    return primary.build_emma_review_tree(
        project_root / "discovery_output" / "emma-review",
        emat=emat,
        staged_laserscan=(emat or primary).staged_laserscan_path if laser is not None else None,
        staged_kmi=laser.parent / "2023" / KMI_REVIEW_NAME if laser is not None else None,
        mapping_review=nonlaser.parent / "migration_mapping_review.xlsx" if nonlaser else None,
        laser_only=nonlaser is None,
    )


def build_latest_emma_review(
    project_root: Path, *, register: Path | None = None, laser_register: Path | None = None,
) -> Path:
    """Package the saved Non-LaserScan and LaserScan batches side by side."""
    nonlaser = register or latest_complete_register(project_root)
    laser = laser_register if laser_register is not None else latest_emat_register(project_root)
    selected = {"Non-LaserScan": nonlaser}
    if laser_register is not None or laser.is_file():
        selected["LaserScan"] = laser
    return build_emma_review(project_root, selected)


@lru_cache(maxsize=8)
def repository_for_register(register_path: Path) -> MigrationRepository:
    return MigrationRepository(register_path)


def nonlaser_repository() -> MigrationRepository:
    override = None if EXPLICIT_EMAT else EXPLICIT_OUTPUT_ROOT
    return repository_for_register(latest_complete_register(PROJECT_ROOT, override))


def emat_repository() -> MigrationRepository:
    override = os.environ.get("DIGDB_EMAT_OUTPUT_ROOT") or (EXPLICIT_OUTPUT_ROOT if EXPLICIT_EMAT else None)
    return repository_for_register(latest_emat_register(PROJECT_ROOT, override, include_checkpoints=True))


class RequestHandler(BaseHTTPRequestHandler):
    server_version = "MigrationReview/1.0"

    def log_message(self, format_string: str, *args: Any) -> None:
        print(f"[{self.log_date_time_string()}] {format_string % args}")

    def send_json(self, payload: Any, status: int = HTTPStatus.OK) -> None:
        body = json.dumps(payload, ensure_ascii=False, allow_nan=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def send_error_json(self, status: int, message: str) -> None:
        self.send_json({"error": message}, status)

    def send_download(self, filename: str, body: bytes, content_type: str) -> None:
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def send_workbook(self, path: Path, filename: str) -> None:
        with path.open("rb") as stream:
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
            self.send_header("Content-Length", str(os.fstat(stream.fileno()).st_size))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            try:
                shutil.copyfileobj(stream, self.wfile)
            except ConnectionError:
                return

    def do_GET(self) -> None:  # noqa: N802 - BaseHTTPRequestHandler API
        parsed = urlparse(self.path)
        path = parsed.path
        scoped = re.match(r"^/api/(non-laserscan|emat)(?=/)", path)
        emat_scope = scoped is not None and scoped[1] == "emat"
        try:
            if not path.startswith("/api/"):
                self.serve_static(path)
                return
            repository = emat_repository() if emat_scope or (scoped is None and EXPLICIT_EMAT) else nonlaser_repository()
            if scoped:
                path = "/api" + path[scoped.end():]
            if path == "/api/health":
                self.send_json(repository.health())
                return
            if path == "/api/summary":
                self.send_json(repository.summary(include_staged_review=emat_scope))
                return
            if path == "/api/dashboard":
                self.send_json(repository.dashboard(include_staged_review=emat_scope))
                return
            if path == "/api/jobs":
                self.send_json(repository.jobs())
                return
            if path == "/api/exports/register.xlsx":
                self.send_workbook(repository.register_path, "migration_master_register.xlsx")
                return
            if emat_scope and path == "/api/exports/staged-review.xlsx":
                review_path = repository.staged_laserscan_path.resolve()
                if not review_path.is_relative_to(repository.register_path.parent.resolve()):
                    raise FileNotFoundError("This run has no staged LaserScan review workbook")
                self.send_workbook(review_path, repository.staged_laserscan_path.name)
                return

            audit_match = re.fullmatch(r"/api/jobs/([^/]+)/audit\.xlsx", path)
            if audit_match:
                job = repository.job(unquote(audit_match.group(1)))
                audit_path = safe_path(job.get("audit_workbook"))
                if (audit_path is None or audit_path.suffix.casefold() != ".xlsx"
                        or not audit_path.is_relative_to(repository.register_path.parent.resolve())
                        or not audit_path.is_file()):
                    raise FileNotFoundError("This job has no audit workbook")
                contract = compact_filename(job.get("contract_id"), f"job_{job['job_id']}")
                self.send_workbook(audit_path, f"{contract}_migration_audit.xlsx")
                return

            if path == "/api/exports/migration-findings.xlsx":
                filename, body = repository.bulk_findings_xlsx()
                self.send_download(
                    filename,
                    body,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                return

            csv_match = re.fullmatch(r"/api/jobs/([^/]+)/findings\.csv", path)
            if csv_match:
                filename, body = repository.job_findings_csv(unquote(csv_match.group(1)))
                self.send_download(filename, body, "text/csv; charset=utf-8")
                return

            xlsx_match = re.fullmatch(r"/api/jobs/([^/]+)/findings\.xlsx", path)
            if xlsx_match:
                filename, body = repository.job_findings_xlsx(unquote(xlsx_match.group(1)))
                self.send_download(
                    filename,
                    body,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                return

            detail_match = re.fullmatch(r"/api/jobs/([^/]+)", path)
            if detail_match:
                findings_only = parse_qs(parsed.query).get("findingsEvidence") == ["1"]
                self.send_json(repository.job_detail(
                    unquote(detail_match.group(1)), findings_evidence_only=findings_only,
                ))
                return

            trace_match = re.fullmatch(r"/api/jobs/([^/]+)/trace", path)
            if trace_match:
                query = parse_qs(parsed.query)
                self.send_json(repository.audit_trace(unquote(trace_match.group(1)), int(query.get("row", ["0"])[0])))
                return

            grid_match = re.fullmatch(r"/api/jobs/([^/]+)/grid", path)
            if grid_match:
                query = parse_qs(parsed.query)
                side = query.get("side", ["source"])[0]
                if side not in {"source", "target"}:
                    raise ValueError("side must be source or target")
                sheet = query.get("sheet", [""])[0]
                if not sheet:
                    raise ValueError("sheet is required")
                payload = repository.grid(
                    unquote(grid_match.group(1)),
                    side,
                    sheet,
                    int(query.get("rowStart", ["1"])[0]),
                    int(query.get("rowEnd", ["100"])[0]),
                    int(query.get("columnStart", ["1"])[0]),
                    int(query.get("columnEnd", ["60"])[0]),
                )
                self.send_json(payload)
                return

            self.send_error_json(HTTPStatus.NOT_FOUND, "API endpoint not found")
        except KeyError as error:
            self.send_error_json(HTTPStatus.NOT_FOUND, str(error))
        except FileNotFoundError as error:
            self.send_error_json(HTTPStatus.NOT_FOUND, str(error))
        except (ValueError, TypeError) as error:
            self.send_error_json(HTTPStatus.BAD_REQUEST, str(error))
        except Exception as error:  # keep the local review app inspectable
            self.send_error_json(HTTPStatus.INTERNAL_SERVER_ERROR, f"{type(error).__name__}: {error}")

    def serve_static(self, request_path: str) -> None:
        if not DIST_ROOT.is_dir():
            self.send_error_json(
                HTTPStatus.NOT_FOUND,
                "Frontend is not built. Run `npm install` and `npm run dev` in visualisation/.",
            )
            return
        relative = unquote(request_path).lstrip("/") or "index.html"
        candidate = (DIST_ROOT / relative).resolve()
        if DIST_ROOT not in candidate.parents and candidate != DIST_ROOT:
            self.send_error_json(HTTPStatus.FORBIDDEN, "Invalid path")
            return
        if not candidate.is_file():
            candidate = DIST_ROOT / "index.html"
        body = candidate.read_bytes()
        mime_type, _ = mimetypes.guess_type(candidate.name)
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", mime_type or "application/octet-stream")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def main() -> None:
    parser = argparse.ArgumentParser(description="Serve the migration review API and built frontend")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8765)
    args = parser.parse_args()
    server = ThreadingHTTPServer((args.host, args.port), RequestHandler)
    print(f"Migration Review API: http://{args.host}:{args.port}")
    print(f"Non-LaserScan register: {nonlaser_repository().register_path}")
    print(f"LaserScan register: {emat_repository().register_path}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
