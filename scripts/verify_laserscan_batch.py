"""Verify saved LaserScan workbooks and report their source locations."""

import argparse
from collections import Counter, defaultdict
from datetime import date, time
from functools import lru_cache
from hashlib import file_digest
from itertools import combinations
import json
from math import isclose, isfinite
import os
from pathlib import Path
import re
import sys
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT / "visualisation"))
from backend.audit_reader import open_audit
from backend.server import iter_records
from digdb.laserscan import _discover
from digdb.laserscan_pdf import KINGSVALE_HOPE_REPORT, _read_report, kingsvale_hope_technology
from digdb.source_paths import local_source_path, source_relative_path, source_root

UNITY_FIELDS = (26, 30, 31, 36, 37, 40, 45, 50, 54, 59, 60, 69, 73, 74, 75)
FEATURE_KEY_COLUMNS = (14, 15, 23, 26, 30, 36, 37, 39, 40, 47, 48, 51, 54, 59, 60)
CARRIED = {69: (50, "Reassessed ILI Nominal Wall Thickness", "Reassessed ILI NWT"),
           73: (54, "ILI Final Peak Depth (%)", "Reassessed ILI Peak Depth (%)"),
           74: (59, "Peak Length Reassessed", "Reassessed ILI Length"),
           75: (60, "Peak Width Reassessed", "Reassessed ILI Width")}
DIGCOM_FIELDS = {26: 5, 30: 12, 31: 12, 36: 13, 37: 14, 54: 6, 59: 7, 60: 8, 73: 6, 74: 7, 75: 8}
NAMES = {26: "Actual Wall Thickness", 30: "Initial NDE depth", 36: "NDE peak length",
         37: "NDE peak width", 54: "Reported ILI depth", 59: "Reported ILI length", 60: "Reported ILI width",
         74: "Reassessed ILI length", 75: "Reassessed ILI width"}


def number(value):
    try:
        if value in (None, "") or isinstance(value, bool):
            return None
        parsed = float(value)
        return parsed if isfinite(parsed) else None
    except (TypeError, ValueError):
        return None


def same_value(left, right):
    if isinstance(left, (int, float)) and isinstance(right, (int, float)):
        return isclose(left, right, rel_tol=1e-9, abs_tol=1e-8)
    if isinstance(left, (date, time)):
        left = left.isoformat()
    if isinstance(right, (date, time)):
        right = right.isoformat()
    return left == right


def text_key(value):
    return " ".join(re.sub(r"[^a-z0-9]+", " ", str(value or "").casefold()).split())


def write_link(sheet, row, col, path, base):
    if path:
        cell = sheet.cell(row, col, "Open")
        cell.hyperlink = os.path.relpath(path, base).replace(os.sep, "/")
        cell.style = "Hyperlink"


@lru_cache(maxsize=32)
def pdf_origins(document):
    if document.name == KINGSVALE_HOPE_REPORT:
        match = kingsvale_hope_technology(document)
        return {"8AL1 overall tool performance": match} if match else {}
    cover = _read_report(document)
    values = {label: (value, cover.field_pages.get(column, 1))
              for column, (label, value) in (cover.fields or {}).items()}
    if cover.contract:
        values["Contract on cover"] = (cover.contract, 1)
    return values


def inspect(job, specs, add_provenance, feature_keys=None):
    source, target, audit = (Path(job[key]) for key in ("source_workbook", "output_workbook", "audit_workbook"))
    contract = job["contract_id"]
    count = job["output_rows"]
    with target.open("rb") as stream:
        if file_digest(stream, "sha256").hexdigest() != job["output_digest"]:
            raise ValueError(f"Saved workbook digest differs from the register for {target}")
    with ZipFile(target) as archive:
        if "xl/vbaProject.bin" not in archive.namelist():
            raise ValueError(f"Missing template VBA in {target}")
    scan = json.loads((audit.parent.parent / "source_scan.json").read_text(encoding="utf-8"))
    sheet = job["source_worksheets"]
    info = next(row for row in scan["scans"] if row["source_sheet"] == sheet)
    saved_performance = json.loads((audit.parent / "logs/performance_writes.json").read_text(encoding="utf-8"))
    flags = {(r["target_row"], r["target_col"]): r["value"] for r in saved_performance}
    source_book, audit_book, output_book = (open_audit(p) for p in (source, audit, target))
    try:
        original = list(source_book[sheet].values)
        headers = {str(v).strip().casefold(): i for i, v in enumerate(original[info["header_row"] - 1]) if v}
        origin_rows = iter_records(audit_book["Row Lineage"])
        saved = output_book["Excavation Correlation"]
        result_rows = saved.iter_rows(min_row=5, max_row=count + 5, max_col=95, values_only=True)
        selectors = next(result_rows)
        if selectors[91] != selectors[94] or selectors[91] not in (.8, .9):
            raise ValueError(f"Invalid POS selectors in {target}")
        counts, findings = Counter(), []

        def compare(label, source_row, row, col, expected, actual):
            if same_value(expected, actual):
                counts[label] += 1
            else:
                findings.append((contract, source.name, source_row, row, get_column_letter(col), label, expected, actual))

        seen = set()
        excluded = set(info["excluded_cluster_match_rows"])
        for row, (origin, values) in enumerate(zip(origin_rows, result_rows, strict=True), 6):
            source_row = origin["source_row"]
            if (origin["target_row"] != row or origin["source_sheet"] != sheet or
                    source_row in seen or source_row in excluded):
                raise ValueError(f"Invalid source row lineage for {contract}, row {row}")
            seen.add(source_row)
            if feature_keys is not None:
                feature_keys[tuple(values[col - 1] for col in FEATURE_KEY_COLUMNS)] += 1
            raw = original[source_row - 1]
            if sheet.casefold() == "source data individual box":
                status_column = headers.get("matched / false negative / false positive / feature of interest")
                if status_column is not None:
                    status = text_key(raw[status_column])
                    if status in {"matched", "feature of interest", "feature of intr", "false positive", "false negative"}:
                        nde = ("Nothing Found" if status == "false positive" else None
                               if status == "false negative" else "Metal Loss")
                        ili = "nothing_reported" if status == "false negative" else "Metal Loss"
                        compare("feature classification comparisons", source_row, row, 18, nde, values[17])
                        compare("feature classification comparisons", source_row, row, 41, ili, values[40])
                for col in UNITY_FIELDS:
                    primary, *alternates = CARRIED.get(col, (col,))
                    heading = specs.get(primary)
                    source_col = headers.get(str(heading or "").casefold())
                    expected = raw[source_col] if source_col is not None and source_col < len(raw) else None
                    for alternate in alternates:
                        alternate_col = headers.get(alternate.casefold())
                        if alternate_col is not None and alternate_col < len(raw) and raw[alternate_col] not in (None, ""):
                            expected = raw[alternate_col]
                            break
                    compare("source measurement comparisons", source_row, row, col, number(expected), values[col - 1])
            elif sheet.casefold() == "digcom output" and "8al1" in source.name.casefold():
                # The companion crosswalk gates these measurements. Check all quantities that it permitted.
                for col, native in DIGCOM_FIELDS.items():
                    if values[col - 1] is not None:
                        compare("source measurement comparisons", source_row, row, col,
                                number(raw[native - 1]), values[col - 1])
            for col in range(90, 96):
                compare("saved performance flag comparisons", source_row, row, col,
                        flags.get((row, col)), values[col - 1])
            for pod, pos, tolerance in ((90, 92, 66 if selectors[91] == .9 else 68),
                                        (93, 95, 81 if selectors[94] == .9 else 82)):
                if values[pod - 1] == 1 and values[pos - 1] != -1:
                    label = values[tolerance - 1]
                    key = " ".join(str(label or "").strip().casefold().split())
                    expected_pos = 1 if label == 1 or key == "in spec" else 0 if label == 0 or key == "out of spec" else None
                    compare("independent POS tolerance comparisons", source_row, row, pos, expected_pos, values[pos - 1])
            expected_pps = None if contract.endswith(" (missing contract)") else contract
            compare("PPS placement comparisons", source_row, row, 9, expected_pps, values[8])
        if len(seen) != count:
            raise ValueError(f"Saved row total differs from the register for {target}")
        counts["saved rows with verified lineage"] = len(seen)

        sampled = set()
        for field in iter_records(audit_book["Field Comparison"], 94 * min(count, 24)):
            col = field["target_col"]
            document = field.get("source_document")
            role = document or "worksheet"
            if ((col, role) in sampled or not (field.get("source_column") or document)
                    or field.get("persisted_value") in (None, "")):
                continue
            sampled.add((col, role))
            source_column = field.get("source_column")
            source_sheet = field.get("source_sheet")
            source_row = field.get("source_excel_row")
            if source_column and source_sheet and source_row:
                if source_sheet == sheet:
                    source_values = original[source_row - 1]
                    source_value = source_values[source_column - 1] if source_column <= len(source_values) else None
                else:
                    source_value = source_book[source_sheet].cell(source_row, source_column).value
                compare("spot-checked audit source addresses", source_row, field["target_row"], col,
                        source_value, field.get("old_value"))
            if document and Path(document).suffix.casefold() == ".pdf":
                proof = pdf_origins(local_source_path(document, ROOT)).get(field.get("source_header"))
                recorded = (field.get("old_value"), field.get("source_pdf_page"))
                compare("PDF origin comparisons", source_row, field["target_row"], col, str(proof), str(recorded))
            add_provenance(job, field)
        return counts, findings, selectors[91]
    finally:
        source_book.close()
        audit_book.close()
        output_book.close()


def verify(output, register=None, *, check_inventory=False):
    output = output.resolve()
    register = register or output / "migration_master_register.xlsx"
    authority = load_workbook(ROOT / "migration_input_config/LaserScan old vs new correlation mapping.xlsx",
                              read_only=True, data_only=True)
    try:
        specs = {row[0]: row[6] for row in authority.worksheets[0].iter_rows(max_col=9, values_only=True)
                 if isinstance(row[0], int)}
    finally:
        authority.close()
    read = open_audit(register)
    try:
        jobs = list(iter_records(read["Contract Register"]))
    finally:
        read.close()
    for job in jobs:
        job["source_workbook"] = str(local_source_path(job["source_workbook"], ROOT))
    if check_inventory:
        expected = set(_discover(source_root(ROOT), map(str, range(2021, 2026)), text_key))
        recorded = {Path(job["source_workbook"]).resolve() for job in jobs}
        if expected != recorded:
            missing = sorted(str(path) for path in expected - recorded)
            extra = sorted(str(path) for path in recorded - expected)
            raise ValueError(f"LaserScan source inventory differs from the register. Missing: {missing}. Extra: {extra}.")
        print(f"LaserScan source inventory: all {len(expected)} discovered workbooks accounted for.", flush=True)
    book = Workbook()
    summary = book.active
    summary.title = "Files verified"
    summary.append(["PPS", "Original file", "Outcome", "Saved rows", "Source measurements compared",
                    "Performance flags compared", "POS certainty", "Exceptions", "Original", "Migrated", "Audit",
                    "Skip reason"])
    provenance = book.create_sheet("Field provenance")
    provenance.append(["PPS", "Archive source", "Target field", "Migrated cell", "Source tab or document",
                       "Source cell", "Page", "Source field", "Source value", "Saved value", "Rule", "Source link"])
    issues = book.create_sheet("Verification exceptions")
    issues.append(["PPS", "Original file", "Source row", "Target row", "Target column", "Check", "Expected", "Saved"])
    repeats = book.create_sheet("Repeated feature listings")
    repeats.append(["PPS", "First source year", "First original", "Second source year", "Second original",
                    "First rows", "Second rows", "Rows with matching feature keys", "Review note",
                    "First source", "Second source"])

    def add_provenance(job, field):
        document = field.get("source_document")
        native = field.get("source_column")
        col = field["target_col"]
        source_address = f'{get_column_letter(native)}{field["source_excel_row"]}' if native else None
        if document and not source_address and (address := re.search(r"ILI vs NDE![A-Z]+\d+", field.get("reason") or "")):
            source_address = address[0]
        provenance.append([
            job["contract_id"], Path(job["source_workbook"]).name, field.get("target_header") or NAMES.get(col),
            f'{get_column_letter(col)}{field["target_row"]}',
            Path(document).name if document else field.get("source_sheet"),
            source_address,
            field.get("source_pdf_page"), field.get("source_header"), field.get("old_value"),
            field.get("persisted_value"), field.get("reason"),
        ])
        source_path = local_source_path(document or job["source_workbook"], ROOT)
        write_link(provenance, provenance.max_row, 12, source_path, output)

    total = Counter()
    saved_per_contract = Counter(job.get("contract_id") for job in jobs if job.get("output_digest"))
    compared = defaultdict(list)
    for job in jobs:
        keys = Counter() if saved_per_contract[job.get("contract_id")] > 1 else None
        counts, findings, certainty = inspect(job, specs, add_provenance, keys) if job.get("output_digest") else ({}, [], None)
        status = job["status"]
        skipped = str(status).startswith("SKIPPED_")
        name = Path(job["source_workbook"]).name
        if check_inventory and (
            (skipped and not job.get("source_worksheets"))
            or (not skipped and (not job.get("output_digest") or job.get("macro_status") != "CALCULATION_CONTROLS_RAN"))
            or status not in {"PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION", "SKIPPED_NOT_CORRELATION_SOURCE"}
        ):
            findings.append((job.get("contract_id"), name, None, None, None, "Completed disposition",
                             "Saved workbook with calculation controls completed, or a documented skip", status))
        if keys:
            compared[job["contract_id"]].append((job, keys))
        summary.append([job.get("contract_id"), name, status,
                        job.get("output_rows"), counts.get("source measurement comparisons"),
                        counts.get("saved performance flag comparisons"), certainty, len(findings),
                        None, None, None, job.get("source_worksheets") if skipped else None])
        for col, key in ((9, "source_workbook"), (10, "output_workbook"), (11, "audit_workbook")):
            path = job.get(key)
            if path and Path(path).is_file():
                write_link(summary, summary.max_row, col, path, output)
        for finding in findings:
            issues.append(finding)
        total.update(counts)
        print(job.get("contract_id") or name, dict(counts),
              "exceptions", len(findings), flush=True)
    for contract, entries in compared.items():
        for (left, left_keys), (right, right_keys) in combinations(entries, 2):
            matched = sum((left_keys & right_keys).values())
            if not matched:
                continue
            left_path, right_path = (Path(job["source_workbook"]) for job in (left, right))
            left_year, right_year = (source_relative_path(path).parts[0] for path in (left_path, right_path))
            repeats.append([contract, left_year, left_path.name, right_year, right_path.name,
                            left["output_rows"], right["output_rows"], matched,
                            ("Same feature keys on every row. Confirm the intended report before release."
                             if left_keys == right_keys else "Partial overlap. Confirm which features belong in the upload.")])
            for col, path in ((10, left_path), (11, right_path)):
                write_link(repeats, repeats.max_row, col, path, output)
    for tab, widths in ((summary, (22, 68, 35, 16, 22, 22, 17, 17, 15, 15, 15, 86)),
                        (provenance, (21, 60, 37, 16, 60, 13, 10, 42, 33, 32, 83, 16)),
                        (issues, (22, 67, 16, 16, 16, 37, 35, 35)),
                        (repeats, (22, 17, 65, 17, 65, 14, 14, 27, 92, 14, 14))):
        tab.freeze_panes = "A2"
        tab.auto_filter.ref = tab.dimensions
        for i, width in enumerate(widths, 1):
            tab.column_dimensions[get_column_letter(i)].width = width
            cell = tab.cell(1, i)
            cell.fill = PatternFill("solid", fgColor="183A56")
            cell.font = Font(bold=True, color="FFFFFF")
        for row in tab.iter_rows(min_row=2):
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
    report = output / "LaserScan provenance and verification.xlsx"
    book.save(report)
    print(report, dict(total), "exceptions", issues.max_row - 1, flush=True)
    return issues.max_row - 1


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path, help="Folder containing the saved migration register")
    parser.add_argument("--register", type=Path, help="Optional stable register snapshot")
    parser.add_argument("--check-inventory", action="store_true", help="Reconcile the full 2021–2025 input inventory")
    args = parser.parse_args()
    sys.exit(bool(verify(args.output, args.register, check_inventory=args.check_inventory)))
