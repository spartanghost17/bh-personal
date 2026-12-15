"""Calculation-only processing for correlation workbooks already in a target schema.

The source workbook is copied unchanged before Excel automation starts.  Historical
target layouts are bound by semantic header occurrence, so optional columns do not
shift calculations.  The worker never displays the template's blocking message box;
it applies the same consistency gates and returns cell-level evidence to the notebook.
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
import time
import unicodedata
from pathlib import Path
from typing import Any, Callable

from digdb.io_retry import read_json_with_retry, read_text_with_retry, replace_with_retry
from digdb.tolerances import format_tolerance_bounds


CALCULATED_COLUMNS = {25, 30, 31, 35, 49, 58, 63, 64, 65, 66, 67, 68, 80, 81, 82}
PERFORMANCE_COLUMNS = {90, 91, 92, 93, 94, 95}
RECOMPUTED_COLUMNS = (CALCULATED_COLUMNS - {30, 31}) | PERFORMANCE_COLUMNS


def unchanged_ili_carryforwards(values: dict[int, Any]) -> dict[int, tuple[int, Any]]:
    """Copy reported ILI measurements only when reassessed cells are genuinely blank."""
    carried: dict[int, tuple[int, Any]] = {}
    for reassessed, reported in ((73, 54), (74, 59), (75, 60)):
        source = values.get(reported)
        if values.get(reassessed) not in (None, "") or source in (None, "") or isinstance(source, bool):
            continue
        try:
            numeric = float(source)
        except (TypeError, ValueError):
            continue
        if numeric == numeric and abs(numeric) != float("inf"):
            carried[reassessed] = reported, source
    return carried


def depth_consistency_issues(cell, number):
    """Apply the reviewed depth exceptions to the canonical correlation columns."""
    ili_depth_optional = _key(cell(41)) in {"nothing reported", "girth weld anomaly"}
    if all(cell(col) in (None, "") for col in (30, 31, 54)):
        for col in ((30, 31) if ili_depth_optional else (30, 31, 54)):
            yield col, "At least one NDE depth percentage or ILI reported depth is required"

    for col in (30, 31, 54, 73):
        raw = cell(col)
        if raw in (None, "") and (col != 73 or ili_depth_optional):
            continue
        value = number(raw)
        zero_allowed = (col in (30, 31) and _key(cell(18)) == "nothing found"
                        or col in (54, 73) and ili_depth_optional
                        or col == 73 and str(cell(84) or "").startswith(("FP ", "FN ")))
        if value is None:
            yield col, "This depth needs a numeric value"
        elif col != 73 and value > 100:
            yield col, "Depth percentage must be at most 100%"
        elif value < 0 or value == 0 and not zero_allowed:
            yield col, "Depth must be positive for this feature classification"


def _clean(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("\n", " ").strip())


def _key(value: Any) -> str:
    text = unicodedata.normalize("NFKD", _clean(value))
    text = "".join(character for character in text if not unicodedata.combining(character))
    text = text.casefold().replace("&", " and ")
    return re.sub(r"[^a-z0-9+]+", " ", text).strip()


def build_target_column_map(headers: tuple | list, specs: list[dict]) -> dict[int, int]:
    """Map current canonical columns to a historical target layout by occurrence.

    Duplicate labels such as the two tolerance and two in/out columns are matched in
    left-to-right order.  This is stable across the six supplied target generations.
    """

    occurrences: dict[str, list[int]] = {}
    for column, header in enumerate(headers, 1):
        if header not in (None, ""):
            occurrences.setdefault(_key(header), []).append(column)
    historical_aliases = {
        "period month and yr": ("period yr and month", "period month year mm yy", "period month and year",
                                "period year and month", "period yr and qtr",
                                "period year and quarter", "period"),
        "nominal wall thickness i": ("nominal wall thickness",),
        "int ext i": ("int ext",),
        "pod i": ("pod",),
        "poi i": ("poi",),
        "pos i": ("pos",),
    }
    used: dict[str, int] = {}
    result: dict[int, int] = {}
    for spec in sorted(specs, key=lambda item: item["target_col"]):
        key = _key(spec["target_name"])
        candidates_keys = (key, *historical_aliases.get(key, ()))
        occurrence_key = next((alias for alias in candidates_keys if alias in occurrences), key)
        position = used.get(occurrence_key, 0)
        candidates = occurrences.get(occurrence_key, [])
        if position < len(candidates):
            result[int(spec["target_col"])] = candidates[position]
            used[occurrence_key] = position + 1
    return result


def _atomic_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(json.dumps(value, indent=2, default=str), encoding="utf-8")
    replace_with_retry(temporary, path)


def _read_events(path: Path) -> list[dict]:
    if not path.exists():
        return []
    result = []
    for line in read_text_with_retry(path).splitlines():
        try:
            result.append(json.loads(line))
        except json.JSONDecodeError:
            pass
    return result


def _stop_private_worker(process: subprocess.Popen, events_path: Path) -> None:
    """Stop only the Excel instance created by this worker, never the user's Excel."""
    import psutil

    for item in _read_events(events_path):
        if item.get("stage") != "excel_started" or not item.get("excel_pid"):
            continue
        try:
            excel_process = psutil.Process(int(item["excel_pid"]))
            if (
                excel_process.name().casefold() == "excel.exe"
                and abs(excel_process.create_time() - float(item["excel_create_time"])) < 0.001
            ):
                excel_process.kill()
        except (psutil.NoSuchProcess, psutil.AccessDenied, ValueError):
            pass
    if process.poll() is None:
        process.kill()
    process.wait(timeout=10)


def run_target_schema_calculation(
    *,
    source: Path,
    output: Path,
    sheet: str,
    row_numbers: list[int],
    column_map: dict[int, int],
    headers: tuple | list,
    template: Path,
    work_dir: Path,
    timeout_seconds: int,
    performance_callback: Callable[[dict[int, list], int], tuple[list[dict], list[dict], float | None]],
) -> dict:
    """Copy and recalculate one existing target-schema worksheet in a private Excel process."""

    output.parent.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, output)
    matrix_path = work_dir / "target_matrix.json"
    performance_path = work_dir / "target_performance.json"
    result_path = work_dir / "target_result.json"
    events_path = work_dir / "target_events.jsonl"
    for path in (matrix_path, performance_path, result_path, events_path):
        path.unlink(missing_ok=True)
    job = {
        "output": str(output.resolve()),
        "sheet": sheet,
        "rows": row_numbers,
        "column_map": {str(key): value for key, value in column_map.items()},
        "headers": list(headers),
        "template": str(template.resolve()),
        "matrix": str(matrix_path.resolve()),
        "performance": str(performance_path.resolve()),
        "result": str(result_path.resolve()),
        "events": str(events_path.resolve()),
    }
    job_path = work_dir / "target_job.json"
    _atomic_json(job_path, job)
    process = subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "--worker", str(job_path)])
    started = time.perf_counter()
    performance_evidence: list[dict] = []
    certainty = None
    try:
        next_report = 30
        while process.poll() is None:
            elapsed = time.perf_counter() - started
            if elapsed > timeout_seconds:
                raise TimeoutError(f"Target-schema Excel calculation exceeded {timeout_seconds}s; events: {events_path}")
            if elapsed >= next_report:
                latest = _read_events(events_path)
                stage = latest[-1].get("stage") if latest else "starting Excel"
                print(f"    [target calculation {int(elapsed)}s] {sheet}: {stage}", flush=True)
                next_report += 30
            if matrix_path.exists() and not performance_path.exists():
                payload = read_json_with_retry(matrix_path)
                dense = {6 + index: values for index, values in enumerate(payload["canonical_rows"])}
                writes, performance_evidence, certainty = performance_callback(dense, len(dense))
                translated = []
                for item in writes:
                    canonical_column = int(item["target_col"])
                    native_column = column_map.get(canonical_column)
                    if native_column is None:
                        continue
                    translated.append(
                        {
                            **item,
                            "target_row": row_numbers[int(item["target_row"]) - 6],
                            "target_col": native_column,
                            "canonical_col": canonical_column,
                        }
                    )
                for item in performance_evidence:
                    dense_row = int(item["target_excel_row"])
                    item["target_excel_row"] = row_numbers[dense_row - 6]
                _atomic_json(performance_path, translated)
            time.sleep(0.05)
    except Exception:
        _stop_private_worker(process, events_path)
        raise
    if process.returncode != 0 or not result_path.exists():
        detail = read_text_with_retry(events_path) if events_path.exists() else "no worker log"
        _stop_private_worker(process, events_path)
        raise RuntimeError(f"Target-schema Excel worker failed ({process.returncode}): {detail[-4000:]}")
    result = read_json_with_retry(result_path)
    result["performance"] = performance_evidence
    result["certainty"] = certainty
    result["elapsed_seconds"] = time.perf_counter() - started
    return result


def _worker(job_path: Path) -> None:  # pragma: no cover - exercised with desktop Excel
    import traceback

    import pythoncom
    import psutil
    import win32com.client
    import win32process

    job = read_json_with_retry(job_path)
    events = Path(job["events"])
    started = time.perf_counter()

    def event(stage: str, **extra: Any) -> None:
        with events.open("a", encoding="utf-8") as stream:
            stream.write(json.dumps({"stage": stage, "elapsed_seconds": time.perf_counter() - started, **extra}, default=str) + "\n")

    def number(value: Any) -> float | None:
        if isinstance(value, bool) or value in (None, ""):
            return None
        try:
            result = float(value)
        except (TypeError, ValueError):
            return None
        return result if result == result and abs(result) != float("inf") else None

    column_map = {int(key): int(value) for key, value in job["column_map"].items()}
    rows = [int(value) for value in job["rows"]]
    headers = job["headers"]
    status_column = 1 if headers and headers[0] in (None, "") else None
    excel = book = provider = None
    pythoncom.CoInitialize()
    try:
        event("com_startup")
        excel = win32com.client.DispatchEx("Excel.Application")
        _, excel_pid = win32process.GetWindowThreadProcessId(excel.Hwnd)
        event("excel_started", excel_pid=excel_pid, excel_create_time=psutil.Process(excel_pid).create_time())
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = True
        excel.AutomationSecurity = 1
        book = excel.Workbooks.Open(job["output"], UpdateLinks=0, ReadOnly=False, IgnoreReadOnlyRecommended=True)
        ws = book.Worksheets(job["sheet"])
        excel.Calculation = -4135

        last_column = max(len(headers), max(column_map.values()))
        first_row, last_row = min(rows), max(rows)
        block = ws.Range(ws.Cells(first_row, 1), ws.Cells(last_row, last_column)).Value2
        if first_row == last_row and (
            not isinstance(block, (tuple, list)) or
            (block and not isinstance(block[0], (tuple, list)))
        ):
            block = (block,)
        row_cache = {row: list(block[row - first_row]) for row in rows}
        pending: dict[int, dict[int, Any]] = {}

        def flush() -> None:
            for native, values in pending.items():
                ordered = sorted(values)
                runs: list[list[int]] = []
                for row in ordered:
                    if not runs or row != runs[-1][-1] + 1:
                        runs.append([])
                    runs[-1].append(row)
                for run in runs:
                    if len(run) == 1:
                        ws.Cells(run[0], native).Value2 = values[run[0]]
                    else:
                        ws.Range(ws.Cells(run[0], native), ws.Cells(run[-1], native)).Value2 = tuple((values[row],) for row in run)
            pending.clear()

        def get(row: int, canonical_column: int) -> Any:
            native = column_map.get(canonical_column)
            return None if native is None else row_cache[row][native - 1]

        def put(row: int, canonical_column: int, value: Any) -> bool:
            native = column_map.get(canonical_column)
            if native is None:
                return False
            row_cache[row][native - 1] = value
            pending.setdefault(native, {})[row] = value
            return True

        unit_cells = {column: ws.Cells(5, column_map.get(column, 1)).Value2 for column in (36, 59)}

        def orientation(value: Any) -> int | None:
            if value in (None, ""):
                return None
            if isinstance(value, (int, float)):
                total_minutes = round((float(value) % 1) * 24 * 60)
            else:
                match = re.search(r"(\d{1,2})\s*:\s*(\d{1,2})", str(value))
                if not match:
                    return None
                total_minutes = int(match.group(1)) * 60 + int(match.group(2)) + 1
            degrees = int((total_minutes // 60) * 30 + (total_minutes % 60) / 2)
            return degrees - 360 if degrees > 360 else degrees

        def pof(length: Any, width: Any, thickness: Any, unit_cell: Any) -> str | None:
            length_value, width_value, thickness_value = number(length), number(width), number(thickness)
            if length_value is None or width_value is None or thickness_value is None or length_value <= 0 or width_value <= 0:
                return None
            conversion = 25.4 if "(in)" in str(unit_cell or "").casefold() else 1.0
            a = max(thickness_value * conversion, 10.0)
            length_value *= conversion
            width_value *= conversion
            if width_value >= 3 * a and length_value >= 3 * a:
                return "GC"
            if a <= width_value < 6 * a and a <= length_value < 6 * a and 0.5 < length_value / width_value < 2:
                return "PT"
            if a <= width_value < 3 * a and length_value / width_value >= 2:
                return "AG"
            if a <= length_value < 3 * a and length_value / width_value <= 0.5:
                return "CG"
            if 0 <= width_value < a and 0 <= length_value < a:
                return "PH"
            if 0 < width_value < a and length_value >= a:
                return "AS"
            if width_value >= a and 0 < length_value < a:
                return "CS"
            return None

        calculation_findings: list[dict] = []

        def missing(row: int, output_column: int, required: list[int], reason: str) -> None:
            absent = [column for column in required if get(row, column) in (None, "")]
            if absent:
                calculation_findings.append(
                    {
                        "issue_code": "CALCULATION_INPUT_MISSING",
                        "target_row": row,
                        "canonical_col": output_column,
                        "target_col": column_map.get(output_column),
                        "missing_canonical_columns": absent,
                        "missing_native_columns": [column_map.get(column) for column in absent],
                        "reason": reason,
                    }
                )

        valid_pof = {"GC", "PT", "AG", "CG", "PH", "AS", "CS"}
        carryforwards: list[dict[str, int]] = []
        event("native_calculations_start", rows=len(rows))
        # AD/AE are direct mapped field measurements in the approved mapping.
        # All other calculated outputs must come from this run, never from stale
        # values already present in a historical target-schema workbook.
        for row in rows:
            for column in RECOMPUTED_COLUMNS:
                put(row, column, None)
        event("calculated_outputs_cleared", rows=len(rows), columns=len(RECOMPUTED_COLUMNS))
        for row in rows:
            measurements = {column: get(row, column) for column in (54, 59, 60, 73, 74, 75)}
            for reassessed, (reported, value) in unchanged_ili_carryforwards(measurements).items():
                if put(row, reassessed, value):
                    carryforwards.append({"target_row": row, "canonical_col": reassessed,
                                          "reported_canonical_col": reported})
            nde_orientation = orientation(get(row, 24))
            if nde_orientation is not None:
                put(row, 25, nde_orientation)
            ili_orientation = orientation(get(row, 48))
            if ili_orientation is not None:
                put(row, 49, ili_orientation)
            # Historical workbooks may label source units incorrectly. Their
            # supplied AD/AE percentages are authoritative; never infer a
            # missing percentage from raw depth and wall thickness here.
            if "metal loss" in str(get(row, 18) or "").casefold():
                nde_pof = pof(get(row, 36), get(row, 37), get(row, 26), unit_cells[36])
                if nde_pof:
                    put(row, 35, nde_pof)
                elif get(row, 35) not in valid_pof:
                    missing(row, 35, [36, 37, 26], "NDE Peak POF needs positive NDE peak length, width and actual wall thickness")
            if "metal loss" in str(get(row, 41) or "").casefold():
                ili_pof = pof(get(row, 59), get(row, 60), get(row, 50), unit_cells[59])
                if ili_pof:
                    put(row, 58, ili_pof)
                elif get(row, 58) not in valid_pof:
                    missing(row, 58, [59, 60, 50], "ILI Peak POF needs positive ILI peak length, width and nominal wall thickness")
            for output_column, reported_column, field_column in ((63, 54, 30), (64, 54, 31), (80, 73, 31)):
                reported, field = number(get(row, reported_column)), number(get(row, field_column))
                if reported is not None and field is not None:
                    put(row, output_column, reported - field)
        event("native_calculations_complete", ili_carryforwards=len(carryforwards))

        provider_name = book.Name
        if not book.HasVBProject:
            provider = excel.Workbooks.Open(job["template"], UpdateLinks=0, ReadOnly=True)
            provider_name = provider.Name
        spec_cache: dict[tuple, tuple[float, float] | None] = {}
        findspec_arity = 9
        event("findspec_start", provider=provider_name)
        for row in rows:
            feature, technology, category, specification = get(row, 18), get(row, 8), get(row, 35), get(row, 52)
            field, diameter = number(get(row, 31)), number(get(row, 10))
            supported = feature in ("Metal Loss", "Seam Weld Metal Loss", "Metal Loss Box", "Dent", "Ovality", "Deformation")
            if field is None or diameter is None or not supported:
                continue
            kind = "Deformation" if feature in ("Dent", "Ovality", "Deformation") else "Metal Loss"
            if kind == "Metal Loss" and (category not in valid_pof or not specification):
                missing(row, 65, [35, 52, 31, 10], "Tolerance needs POF category, Spec Type, reassessed NDE depth and pipeline diameter")
                continue
            for confidence, tolerance_column, initial_column, reassessed_column in ((0.9, 65, 66, 81), (0.8, 67, 68, 82)):
                arguments = (
                    str(feature), kind, str(category or ""), float(field),
                    str((technology if kind == "Deformation" else specification) or ""), confidence,
                    bool(get(row, 22)) if kind == "Metal Loss" else False, int(diameter), str(technology or ""),
                )
                if arguments not in spec_cache:
                    try:
                        macro = "'" + provider_name.replace("'", "''") + "'!FindSpec"
                        try:
                            bounds = excel.Run(macro, *arguments[:findspec_arity])
                        except Exception as exc:
                            # Older distributed workbooks have an eight-argument FindSpec;
                            # the current template adds an optional inspection technology.
                            if findspec_arity == 9 and "-2147352562" in str(exc):
                                bounds = excel.Run(macro, *arguments[:8])
                                findspec_arity = 8
                                event("findspec_legacy_signature", arguments=8)
                            elif provider is None and "Cannot run the macro" in str(exc):
                                provider = excel.Workbooks.Open(job["template"], UpdateLinks=0, ReadOnly=True)
                                provider_name = provider.Name
                                macro = "'" + provider_name.replace("'", "''") + "'!FindSpec"
                                findspec_arity = 9
                                event("findspec_template_fallback", source=book.Name, provider=provider_name)
                                bounds = excel.Run(macro, *arguments)
                            else:
                                raise
                        flat: list[Any] = []

                        def flatten(value: Any) -> None:
                            if isinstance(value, (tuple, list)):
                                for child in value:
                                    flatten(child)
                            else:
                                flat.append(value)

                        flatten(bounds)
                        if len(flat) != 2 or any(number(value) is None for value in flat) or flat == [0, 0]:
                            raise ValueError("FindSpec returned no usable tolerance")
                        spec_cache[arguments] = (float(flat[0]), float(flat[1]))
                    except Exception as exc:
                        spec_cache[arguments] = None
                        event("findspec_failed", row=row, confidence=confidence, error=str(exc))
                bounds = spec_cache[arguments]
                if bounds is None:
                    calculation_findings.append(
                        {
                            "issue_code": "FINDSPEC_NO_MATCH",
                            "target_row": row,
                            "canonical_col": tolerance_column,
                            "target_col": column_map.get(tolerance_column),
                            "reason": f"FindSpec found no {confidence:.0%} specification for the row inputs",
                        }
                    )
                    continue
                lower, upper = bounds
                low, high = abs(lower), abs(upper)
                put(row, tolerance_column, format_tolerance_bounds(lower, upper))
                for output_column, depth_column in ((initial_column, 54), (reassessed_column, 73)):
                    depth = number(get(row, depth_column))
                    if depth is not None:
                        put(row, output_column, int(field - low <= depth <= field + high))
                    else:
                        missing(row, output_column, [depth_column], "In/Out result needs the corresponding ILI peak depth")
        event("findspec_complete", unique_queries=len(spec_cache))

        canonical_rows = [[get(row, column) for column in range(1, 96)] for row in rows]
        flush()
        _atomic_json(Path(job["matrix"]), {"canonical_rows": canonical_rows})
        event("await_performance")
        performance_path = Path(job["performance"])
        while not performance_path.exists():
            time.sleep(0.05)
        performance_writes = read_json_with_retry(performance_path)
        for item in performance_writes:
            row, column = int(item["target_row"]), int(item["target_col"])
            row_cache[row][column - 1] = item["value"]
            pending.setdefault(column, {})[row] = item["value"]
        flush()
        event("performance_written", count=len(performance_writes))

        consistency_issues: list[dict] = []

        def issue(row: int, canonical_column: int, reason: str) -> None:
            native = column_map.get(canonical_column)
            if native is None:
                return
            ws.Cells(row, native).Interior.Color = 42495  # RGB(255, 165, 0)
            consistency_issues.append(
                {
                    "issue_code": "TEMPLATE_CONSISTENCY_FAILURE",
                    "target_row": row,
                    "target_col": native,
                    "canonical_col": canonical_column,
                    "source_row": row,
                    "source_column": native,
                    "reason": reason,
                }
            )

        allowed = {-1, 0, 1}
        for row in rows:
            for column, reason in depth_consistency_issues(lambda col: get(row, col), number):
                issue(row, column, reason)
            for column, label in ((74, "Peak LENGTH Reassessed"), (75, "Peak WIDTH Reassessed")):
                value = number(get(row, column))
                zero_allowed = get(row, 41) == "nothing_reported" or str(get(row, 84) or "").startswith(("FP ", "FN "))
                if value is None or (value < 0 if zero_allowed else value <= 0):
                    issue(row, column, f"{label} must be positive, or zero for nothing_reported/FP/FN; copy reported value when unchanged")
            for column, label in zip(range(90, 96), ("POD (I)", "POI (I)", "POS (I)", "POD", "POI", "POS")):
                value = number(get(row, column))
                if value is None or value not in allowed:
                    issue(row, column, f"{label} must be populated with -1, 0 or 1")
            if any(number(get(row, column)) == 0 for column in (90, 91, 92)):
                if get(row, 83) in (None, ""):
                    issue(row, 83, "Main RCA Category is required when an initial POD, POI or POS result is 0")
                if get(row, 84) in (None, ""):
                    issue(row, 84, "Main RCA Error is required when an initial POD, POI or POS result is 0")
            if status_column:
                ws.Cells(row, status_column).Value2 = "check" if any(item["target_row"] == row for item in consistency_issues) else ""
        if status_column:
            ws.Cells(5, status_column).Value2 = "fail" if consistency_issues else "pass: automated calculation review"
            ws.Cells(5, status_column).Interior.Color = 42495 if consistency_issues else 5296274
        excel.Calculate()
        book.Save()
        final_rows = [[get(row, column) for column in range(1, 96)] for row in rows]
        result = {
            "events": [json.loads(line) for line in read_text_with_retry(events).splitlines() if line.strip()],
            "calculation_findings": calculation_findings,
            "carryforwards": carryforwards,
            "consistency_issues": consistency_issues,
            "canonical_rows": final_rows,
        }
        _atomic_json(Path(job["result"]), result)
        event("saved", consistency_issues=len(consistency_issues), calculation_findings=len(calculation_findings))
    except Exception as exc:
        event("error", error_type=type(exc).__name__, error=str(exc), traceback=traceback.format_exc())
        raise
    finally:
        if provider is not None:
            provider.Close(SaveChanges=False)
        if book is not None:
            book.Close(SaveChanges=False)
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__" and len(sys.argv) == 3 and sys.argv[1] == "--worker":
    _worker(Path(sys.argv[2]))
