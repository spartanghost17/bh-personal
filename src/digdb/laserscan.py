"""Read LaserScan feature tables and feed the common correlation template pipeline."""

from collections import defaultdict
from dataclasses import dataclass
from datetime import time
from hashlib import sha256
import json
from math import isclose
from pathlib import Path
import re
from time import perf_counter
from xml.etree.ElementTree import ParseError, fromstring
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from digdb.laserscan_pdf import (
    KINGSVALE_HOPE_REPORT, PPS_ID, companion_candidates, kingsvale_hope_technology, read_companion_cover,
)
from digdb.source_paths import source_root


MAPPING_NAME = "LaserScan old vs new correlation mapping.xlsx"
NOTEBOOK_VERSION = "laserscan-1.6"
BASE_NOTEBOOK = "digdb_discovery_cleansing_and_migration_sizing_v5_85-full-migration.ipynb"
SHARED_CELLS = ("migration-01", "migration-03", "migration-05", "migration-07",
                "migration-09", "migration-11", "migration-13", "migration-15")
STATUS_HEADER = "Matched / False Negative / False Positive / Feature of Interest"
FEATURE_SHEETS = {"source data individual box", "digcom output", "digcom listing"}
REPORT_SHEETS = {"title page", "information", "cover", "report", "procedure"}
MIXED_DIGCOM_SHEETS = {"digcom output all", "digcom output ls", "digcom output ap"}
METADATA_LABELS = {
    5: ("client entity", "client name", "customer name", "client"),
    6: ("line details", "pipeline name", "line name"),
    7: ("launch receive", "launch and receive names", "launcher receiver"),
    8: ("in line inspection type", "inspection technology", "inspection technology used", "tool type", "ili tool"),
    9: ("contract job number", "pps contract", "ili project code"),
    27: ("ili steel grade",),
    52: ("spec type", "specification type", "inspection resolution", "ili resolution"),
}

# Observed alternate DigCom export headings. Depths with no declared percentage
# basis and report/run dates with a different meaning need separate mappings.
DIGCOM_ALIASES = {
    36: ("Field Length (cm)",), 37: ("Field Width (cm)",),
    38: ("Ref GWD",), 39: ("Feature ID",), 40: ("chainage m",),
    48: ("clockPosition",), 59: ("Sized Length (cm)",), 60: ("Sized Width (cm)",),
}
REASSESSED_ILI_FIELDS = {
    # Match only explicitly reassessed headings in these source layouts.
    69: (50, ("Reassessed ILI Nominal Wall Thickness", "Reassessed ILI NWT")),
    70: (51, ("Reassessed ILI Wall Surface", "Reassessed ILI INT/EXT", "Reassessed ILI ID/OD")),
    73: (54, ("ILI Final Peak Depth (%)", "Reassessed ILI Peak Depth (%)")),
    74: (59, ("Peak Length Reassessed", "Reassessed ILI Length")),
    75: (60, ("Peak Width Reassessed", "Reassessed ILI Width")),
    77: (55, ("Cluster Length Reassessed", "Reassessed ILI Cluster Length")),
    78: (56, ("Cluster Width Reassessed", "Reassessed ILI Cluster Width")),
    79: (57, ("Cluster PSR Reassessed", "Reassessed ILI Cluster PSR")),
}
LASER_DERIVED_COLUMNS = {8, 9, 10, 18, 22, 28, 41, 52, 53} | set(REASSESSED_ILI_FIELDS)
UNITS = {"mm": ("mm", 1), "cm": ("mm", 10), "m": ("mm", 1000),
         "in": ("mm", 25.4), "ft": ("mm", 304.8)}
CONTRACT_ID = re.compile(r"(?<![A-Z0-9])\d{6}_\d{2}[A-Z](?![A-Z0-9])", re.I)
KINGSVALE_HOPE_DIMENSIONS = {36: 7, 37: 8, 59: 17, 60: 18}
KINGSVALE_HOPE_MEASUREMENTS = {
    26: ("Wall Thickness (mm)", 9, "mm"),
    30: ("Field Depth", 11, "%"),
    31: ("Field Depth", 11, "%"),
    54: ("Sized Depth", 20, "%"),
}
KINGSVALE_HOPE_REFERENCE = "NPS30_8AL1_Kingsvale-Hope_2022_Verification_Summary.xlsx"
KINGSVALE_HOPE_SURFACE = "8AL1 CER Unity Plot.xlsx"
ARCHIVE_REPORT_COPIES = {
    "0_correlation_unity plot report_rev_0_mfl-axial_hr_geo.xlsm": (
        "451573_36K", "7149abf4221b4813a62d71c028e7ad6dc7ed157929c3e7de2c1d73f8b4c22024",
        "1669d7fc12b7f58a958bcbcaa273c548afb11a6ca1b13a4183f453cfc098cde3",
    ),
    "161584.0_correlation_unity plot report_rev_0_mfl-axial_hr_geo.xlsm": (
        "451970_30D", "ba115ac77813d5e56623db347e677c15c9a5929d164a33eb9c282d3c2b03c009",
        "d7d3526b0d1b5ec91ebaad692db42d4903dfbe973f474333e5f6fdf5797226f9",
    ),
    "216303_correlation_unity plot report_rev_0_mfl-axial_hr_geo.xlsm": (
        "451970_20A", "9bdcac236f38425c44104983b5bbb8ea4ac0134f2a37211bb4556db751c4dac2",
        "bd1acb4c24b77577c6772c552389e7094fc2bf68027cda83e49f83d3da9892c4",
    ),
    "tcenergy_nps30_quebec_av1-av5_vsummary_report_issuea.xlsm": (
        "451970_30F", "f8b1fb9b9f3b8cd80eb38b4310bd545fa3ed89994169853ba6e44052597e1e47",
        "30b6fdce557c2e1a0b4a555a668cf7a783d0ff90cedfc649170d8377bc3d8316",
    ),
}


@dataclass(frozen=True)
class SourceCell:
    sheet: str | None
    row: int | None
    column: int | None
    header: str
    value: object
    document: Path | None = None
    page: int | None = None


def _contract_from_cell(value, normalise, *, run_label=False):
    canonical = normalise(value)
    if canonical:
        return canonical
    text = str(value or "").strip()
    match = PPS_ID.fullmatch(text)
    if match is None and run_label:
        # LPIT Run Number may append a named mainline valve location to the PPS.
        prefix = PPS_ID.match(text)
        if (prefix and re.fullmatch(r"_MLV\d+(?:_[A-Z0-9]+)+", text[prefix.end():], re.I)
                and len(list(PPS_ID.finditer(text))) == 1):
            match = prefix
    return f"{match[1]}_{match[2].upper()}" if match else None


def _is_present(value):
    return value is not None and (not isinstance(value, str) or bool(value.strip()))


def _match_status(value, key):
    status = key(value)
    return {"feature of intr": "feature of interest"}.get(status, status)


def _unit(header):
    match = re.search(r"\b(mm|cm|m/s|ft/s|m|inches|inch|in|feet|ft)\s*\)?$", str(header or ""), re.I)
    if match:
        value = match[1].lower()
        return {"inches": "in", "inch": "in", "feet": "ft"}.get(value, value)
    return None


def _header_key(value, key):
    text = str(value or "").strip()
    return key(re.sub(r"\s*\((?:mm|cm|m/s|ft/s|m|inches|inch|in|feet|ft)\)$", "", text, flags=re.I))


def _8al1_reference(path):
    if path.stem.casefold().startswith("enbridge_nps30_8al1__vsummary"):
        return path.with_name(KINGSVALE_HOPE_REFERENCE)
    return None


def _8al1_reference_rows(path, key):
    by_feature = defaultdict(list)
    if not path.is_file():
        return by_feature
    try:
        with path.open("rb") as stream:
            book = load_workbook(stream, read_only=True, data_only=True, keep_links=False)
            try:
                if "Raw_Data" not in book.sheetnames:
                    return by_feature
                rows = enumerate(book["Raw_Data"].iter_rows(max_col=20, values_only=True), 1)
                _, groups = next(rows, (None, ()))
                _, headings = next(rows, (None, ()))
                if (len(groups) != 20 or len(headings) != 20
                        or [key(groups[i]) for i in (2, 12)] != ["field measured data", "ili data"]
                        or [key(headings[i]) for i in (6, 7, 12, 13, 16, 17)] !=
                        ["length mm", "width mm", "log reference weld id", "log distance m", "length mm", "width mm"]
                        or any(_unit(headings[i]) != "mm" for i in (6, 7, 8, 16, 17))
                        or "%" not in str(headings[10]) or "%" not in str(headings[19])):
                    return by_feature
                for row_no, row in rows:
                    if _is_present(row[0]):
                        by_feature[key(row[0])].append((row_no, row))
            finally:
                book.close()
    except (OSError, BadZipFile, KeyError, ParseError):
        return defaultdict(list)
    return by_feature


def _8al1_surface_rows(path, key):
    by_feature = defaultdict(list)
    try:
        with path.open("rb") as stream:
            book = load_workbook(stream, read_only=True, data_only=True, keep_links=False)
            try:
                if "ILI vs NDE" not in book.sheetnames:
                    return by_feature
                rows = enumerate(book["ILI vs NDE"].iter_rows(min_row=7, max_col=13, values_only=True), 7)
                _, groups = next(rows, (None, ()))
                _, headers = next(rows, (None, ()))
                if (len(groups) == 13 and len(headers) == 13 and key(groups[2]) == "ili data"
                        and [key(headers[i]) for i in (1, 2, 5, 10, 11, 12)] ==
                        ["gis gwd", "ili fid", "wall surface", "length mm", "width mm", "ili depth wt"]):
                    for row_no, row in rows:
                        if _is_present(row[2]):
                            by_feature[key(row[2])].append((row_no, row))
            finally:
                book.close()
    except (OSError, BadZipFile, KeyError, ParseError):
        return defaultdict(list)
    return by_feature


def _mapping_specs(mapping_path, base_specs, key):
    """Use the supplied workbook for direct source headings, notes and audit metadata."""
    with mapping_path.open("rb") as stream:
        book = load_workbook(stream, read_only=True, data_only=True)
        try:
            rows = [(i, row) for i, row in enumerate(book.worksheets[0].iter_rows(max_col=9, values_only=True), 1)
                    if isinstance(row[0], int)]
        finally:
            book.close()
    if sorted(row[0] for _, row in rows) != list(range(2, 96)):
        raise ValueError(f"{mapping_path.name} must map each target column B:CQ exactly once")
    by_col = {row[0]: (i, row) for i, row in rows}
    specs = []
    for spec in base_specs:
        col = spec["target_col"]
        mapping_row, row = by_col[col]
        if key(spec["target_name"]) != key(row[3]):
            # These fields have spelling variants in the LaserScan mapping.
            variants = {25: {"cluster orientation"}, 49: {"cluster orientation"}}
            if key(row[3]) not in variants.get(col, set()):
                raise ValueError(f"LaserScan mapping row {mapping_row}, column {col}: "
                                 f"{row[3]!r} does not match template {spec['target_name']!r}")
        source_name, context, rule = row[6:9]
        category = spec["category"]
        if col >= 90:
            category = "derived"
        elif category != "macro-populated" and col not in {63, 64, 80}:
            category = ("derived" if col in LASER_DERIVED_COLUMNS else "direct" if source_name or col in (6, 12, 27)
                        else "intentionally blank")
        specs.append({**spec, "mapping_row": mapping_row, "source_name": source_name,
                      "category": category, "required": col == 9,
                      "missing_behavior": "Preserve blank and audit unsupported values",
                      "reason": rule or "LaserScan mapping", "laser_source": source_name,
                      "laser_context": context, "laser_rule": rule})
    return specs


def _laser_folder(part, key):
    return key(part) in {"laser scan", "laserscan", "laser scan digcom", "laserscan digcom"}


def _laser_listing_outside_folder(path, key):
    if re.search(r"\blaser\s*scan\b|\bdigcom\b", key(path.stem)):
        return True
    try:
        with ZipFile(path) as archive:
            book = fromstring(archive.read("xl/workbook.xml"))
        tabs = {key(sheet.get("name")) for sheet in book.iterfind(".//{*}sheet")}
        return bool(tabs & (FEATURE_SHEETS | MIXED_DIGCOM_SHEETS))
    except (OSError, BadZipFile, KeyError, ParseError):
        return False


def _discover(data_root, years, key):
    sources = []
    for year in sorted(years):
        for path in (data_root / year).rglob("*"):
            if path.suffix.casefold() not in {".xlsx", ".xlsm"} or path.name.startswith("~$") or not path.is_file():
                continue
            parts = path.relative_to(data_root).parts
            if len(parts) >= 3 and (_laser_folder(parts[1], key) or _laser_listing_outside_folder(path, key)):
                sources.append(path)
    return sorted(sources, key=lambda path: str(path).casefold())


def _metadata(book, key):
    candidates = defaultdict(list)
    by_label = {label: target for target, labels in METADATA_LABELS.items() for label in labels}
    for sheet in book:
        name = key(sheet.title)
        if name == "lpit summary":
            for col, cell in _ili_run_metadata(sheet, key).items():
                candidates[col].append(cell)
        if name not in REPORT_SHEETS:
            continue
        for row_no, row in enumerate(sheet.iter_rows(max_row=80, max_col=35, values_only=True), 1):
            for index, value in enumerate(row):
                label, colon, inline_value = str(value or "").partition(":")
                target = by_label.get(key(label))
                if target is None:
                    continue
                if colon and inline_value.strip():
                    value_cell = SourceCell(sheet.title, row_no, index + 1, label, inline_value.strip())
                else:
                    value_cell = None
                    for offset, neighbor in enumerate(row[index + 1:index + 7], index + 2):
                        if _is_present(neighbor):
                            if key(str(neighbor).partition(":")[0]) not in by_label:
                                value_cell = SourceCell(sheet.title, row_no, offset, label, neighbor)
                            break
                if value_cell:
                    # Some Information tabs store the whole pipeline description under Launch/Receive.
                    if target == 7 and re.match(r"^NPS\s*\d", str(value_cell.value).strip(), re.I):
                        target = 6
                    candidates[target].append(value_cell)
    return {col: cells[0] for col, cells in candidates.items() if len({key(c.value) for c in cells}) == 1}


def _ili_run_metadata(sheet, key):
    """Use the labelled ILI run table only when it identifies one run."""
    header = None
    found = []
    for row_no, row in enumerate(sheet.iter_rows(max_row=80, max_col=35, values_only=True), 1):
        keys = [key(value) for value in row]
        if "report name" in keys and "report date" in keys and ({"run number", "run"} & set(keys)):
            if header is not None:
                return {}
            header = {col: (keys.index(label), str(row[keys.index(label)]))
                      for col, label in ((12, "report date"), (8, "tool"), (11, "received date"))
                      if label in keys}
            name_index = keys.index("report name")
            continue
        if header is None:
            continue
        name, value = row[name_index], row[header[12][0]]
        if not any(_is_present(v) for v in row):
            if found:
                break
            continue
        if key(name) in {"", "name"} and not _is_present(value):
            continue
        if not _is_present(name) or not _is_present(value):
            return {}
        found.append({
            col: SourceCell(sheet.title, row_no, i + 1, f"{label.strip()} in ILI run summary", row[i])
            for col, (i, label) in header.items() if _is_present(row[i])
        })
    return found[0] if len(found) == 1 else {}


def _bindings(headers, specs, digcom, key):
    indices = defaultdict(list)
    for col, heading in enumerate(headers, 1):
        if _is_present(heading):
            indices[_header_key(heading, key)].append(col)
    bindings = {}
    for spec in specs:
        col = spec["target_col"]
        if col in {5, 7, 28} or not spec["laser_source"]:
            continue
        names = (spec["laser_source"], *DIGCOM_ALIASES.get(col, ())) if digcom else (spec["laser_source"],)
        if col == 9:
            names += ("Contract / Job Number", "PPS Contract#", "Run Number")
        matches = [i for name in names for i in indices.get(_header_key(name, key), ())]
        if matches:
            # The report's feature block ID precedes the alternate ID at the far right.
            if col == 39 or len(set(matches)) == 1:
                bindings[col] = matches[0]
    extras = {}
    for col, (_, headings) in REASSESSED_ILI_FIELDS.items():
        matches = [i for heading in headings for i in indices.get(_header_key(heading, key), ())]
        if len(matches) == 1:
            bindings[col] = matches[0]
        elif len(matches) > 1:
            extras[f"ambiguous_reassessed_{col}"] = matches[0]
    for name, headings in {
        "status": (STATUS_HEADER, "Defect Class") if digcom else (STATUS_HEADER,),
        "sw": ("Proximity to SWD",),
        "tech": ("In-line Inspection Type",),
        "spec": ("Spec Type",),
        "grade": ("ILI Steel Grade",),
    }.items():
        matches = [i for heading in headings for i in indices.get(_header_key(heading, key), ())]
        if len(matches) == 1:
            extras[name] = matches[0]
    return bindings, extras


def _extract(path, authorities, common, data_root, sibling_pdfs=()):
    started = perf_counter()
    key = common["match_key"]
    target_sheets, scans, skipped = [], [], []
    parents = path.relative_to(data_root).parts[2:-1]
    path_contracts = set(CONTRACT_ID.findall("/".join((*parents, path.stem)).upper()))
    path_contract = next(iter(path_contracts)) if len(path_contracts) == 1 else ""
    pdf = read_companion_cover(path, sibling_pdfs)
    pdf_matches, pdf_conflicts = set(), set()
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        workbook_sheets = book.sheetnames
        reference = _8al1_reference(path)
        reference_rows = _8al1_reference_rows(reference, key) if reference else {}
        surface = path.with_name(KINGSVALE_HOPE_SURFACE) if reference else None
        surface_rows = _8al1_surface_rows(surface, key) if surface else {}
        has_feature_sheet = any(key(sheet.title) in FEATURE_SHEETS for sheet in book)
        metadata = _metadata(book, key) if has_feature_sheet else {}
        verified_tech = None
        if reference and path_contract == "451617_30C":
            report = path.with_name(KINGSVALE_HOPE_REPORT)
            if tool := kingsvale_hope_technology(report):
                verified_tech = SourceCell(None, None, None, "8AL1 overall tool performance", tool[0], report, tool[1])
        for sheet in book:
            name = key(sheet.title)
            if name not in FEATURE_SHEETS:
                continue
            rows = enumerate(sheet.iter_rows(values_only=True), 1)
            for header_row, headers in rows:
                if header_row > 20:
                    skipped.append(f"{sheet.title}: no supported feature header in first 20 rows")
                    break
                digcom = name != "source data individual box"
                bindings, extras = _bindings(headers, authorities["specs"], digcom, key)
                identifiers = {14, 15, 39} & bindings.keys()
                if identifiers and "status" in extras and len({36, 37, 59, 60} & bindings.keys()) >= 2:
                    break
            else:
                skipped.append(f"{sheet.title}: empty feature table or missing supported header")
                continue
            if header_row > 20:
                continue
            if reference and name == "digcom output":
                for col, (heading, _, _) in KINGSVALE_HOPE_MEASUREMENTS.items():
                    matching = [pos for pos, header in enumerate(headers, 1) if key(header) == key(heading)]
                    if len(matching) == 1:
                        bindings[col] = matching[0]
            grouped = defaultdict(list)
            excluded = []
            for row_no, row in rows:
                get = lambda col: row[col - 1] if col and col <= len(row) else None
                kind = get(bindings.get(41))
                status = _match_status(get(extras["status"]), key)
                if "cluster match" in {key(kind), status}:
                    excluded.append(row_no)
                    continue
                if not any(_is_present(get(bindings[col])) for col in identifiers):
                    if status not in {"matched", "false negative", "false positive", "feature of interest"}:
                        continue
                raw_contract = get(bindings.get(9))
                explicit = _contract_from_cell(raw_contract, common["normalise_contract_id"],
                                               run_label=bool(bindings.get(9)) and key(headers[bindings[9] - 1]) == "run number")
                listed_contract = _contract_from_cell(
                    metadata[9].value, common["normalise_contract_id"]
                ) if 9 in metadata else None
                known_contract = explicit or listed_contract or path_contract
                pdf_contract = pdf.contract if pdf else None
                pdf_agrees = pdf_contract and (
                    (known_contract and known_contract == pdf_contract)
                    or (not known_contract and not path_contracts and not _is_present(raw_contract))
                )
                contract = known_contract or (pdf_contract if pdf_agrees else "")
                record = common["SourceRecord"](path, sheet.title, row_no, contract, row, headers,
                                                bindings, f"{sheet.title}!{row_no}")
                record.laser_extra = {name: SourceCell(sheet.title, row_no, col, str(headers[col-1]), get(col))
                                      for name, col in extras.items()}
                record.laser_metadata = metadata
                if reference and name == "digcom output":
                    number = common["_numeric"]
                    feature = key(get(bindings.get(39)))
                    gwd, chainage = (number(get(bindings.get(col))) for col in (38, 40))
                    matches = [(i, ref) for i, ref in reference_rows.get(feature, ())
                               if gwd is not None and gwd == number(ref[12])
                               and chainage is not None and (ref_chainage := number(ref[13])) is not None
                               and isclose(chainage, ref_chainage, rel_tol=0, abs_tol=1e-6)]
                    record.laser_unit_reference = (reference, matches[0] if len(matches) == 1 else None)
                    if len(matches) == 1:
                        gis_weld = number(matches[0][1][1])
                        expected = [number(get(bindings.get(col))) for col in (59, 60, 54)]
                        matched_surfaces = [(i, ref[5]) for i, ref in surface_rows.get(feature, ())
                                            if gis_weld is not None and gis_weld == number(ref[1])
                                            and all(a is not None and b is not None and isclose(a, b, rel_tol=0, abs_tol=1e-6)
                                                    for a, b in zip(expected, (number(ref[j]) for j in (10, 11, 12))))]
                        if len(matched_surfaces) == 1:
                            i, value = matched_surfaces[0]
                            record.laser_ili_surface = SourceCell(None, None, None, "ILI Wall Surface", value, surface)
                            record.laser_ili_surface_address = f"ILI vs NDE!F{i}"
                record.laser_path_contract = path_contract
                record.laser_listed_contract = listed_contract
                record.laser_pdf = pdf if pdf_agrees else None
                record.laser_technology = verified_tech if contract == path_contract else None
                record.laser_pdf_conflict = pdf if pdf_contract and known_contract and not pdf_agrees else None
                if pdf_agrees:
                    pdf_matches.add(contract)
                elif record.laser_pdf_conflict:
                    pdf_conflicts.add(known_contract)
                grouped[contract].append(record)
            scans.append(dict(source_sheet=sheet.title, header_row=header_row,
                              source_rows=sum(map(len, grouped.values())), rejected_rows=len(excluded),
                              excluded_cluster_match_rows=excluded))
            target_sheets.extend(dict(sheet=sheet.title, contract_id=contract, records=records)
                                 for contract, records in grouped.items())
    finally:
        book.close()
    if not target_sheets:
        if MIXED_DIGCOM_SHEETS <= {key(name) for name in workbook_sheets}:
            skipped.append("Mixed KMI LaserScan and additional-points workbook. Confirm PPS IDs, Comp/Ref roles and "
                           "measurement units for DigCom Output LS before migrating. All includes LS and AP rows.")
        else:
            skipped.append("No mapped feature rows. Summary, plot and uncatalogued layouts require source review.")
    # Short and stable even when different report folders use the same filename.
    source_hash = sha256(path.relative_to(data_root).as_posix().casefold().encode()).hexdigest()[:8]
    pdf_evidence = dict(path=str(pdf.path), status=pdf.status, contract=pdf.contract, page=1,
                        field_pages=pdf.field_pages,
                        matched_contracts=sorted(pdf_matches), conflicting_contracts=sorted(pdf_conflicts)) if pdf else {
                            "status": "No unambiguous companion Unity Plot PDF",
                            "other_pdfs_in_folder": sorted(f.name for f in path.parent.glob("*.pdf")),
                        }
    return dict(contracts={}, target_sheets=target_sheets, scans=scans, skipped=skipped,
                workbook_sheets=workbook_sheets, companion_pdf=pdf_evidence,
                migration_route="LASERSCAN_TEMPLATE_COPY",
                source_folder_name=f"{path.stem[:55]}__{source_hash}",
                extraction_seconds=perf_counter() - started)


def _technology(value, key):
    name = key(str(value).translate(str.maketrans("", "", "™®")))
    if re.search(r"\bnew\s+mag(?:ne|na)\s*scan\b|\b(?:mfl4|mf4)\b", name):
        return "MFL4"
    if "vectra hd" in name or name == "gemini hd" or re.search(r"\bvg hd\b", name):
        return "Vectra HD"
    if re.search(r"\bvectra(?: gemini)?$", name):
        return "Vectra"
    if re.search(r"\b(?:mfl3|mf3)\b", name):
        return "MFL3"
    return value


def _spec_type(value, key):
    name = key(str(value).translate(str.maketrans("", "", "™®")))
    if "vectra hd" in name or name == "gemini hd" or re.search(r"\bvg hd\b", name):
        return "MFL - VECTRA HD"
    if re.search(r"\bvectra(?: gemini)?$", name):
        return "MFL - VECTRA"
    for pattern, spec in ((r"\bshr\+", "MFL - SHR+"), (r"\bshr\b", "MFL - SHR"), (r"\bhr\b", "MFL - HR")):
        if re.search(pattern, name):
            return spec
    return value


def _clock(value):
    if isinstance(value, time):
        hour, minute = value.hour, value.minute
    elif isinstance(value, (int, float)) and not isinstance(value, bool) and 0 <= value < 1:
        hour, minute = divmod(round(value * 1440) % 1440, 60)
    else:
        match = re.fullmatch(r"(\d{1,2}):(\d{2})(?::\d{2})?", str(value).strip())
        if match is None:
            return None
        hour, minute = map(int, match.groups())
    return f"{hour % 12 or 12:02d}:{minute:02d}" if 0 <= hour <= 12 and minute < 60 else None


def _plan(records, authorities, common, proximity_unit):
    started = perf_counter()
    key, number = common["match_key"], common["_numeric"]
    start_row = common["TARGET_START_ROW"]
    calculated = common["CALCULATED_COLUMNS"] | set(common["PERFORMANCE_OUTPUT_COLS"].values())
    writes, audit, reviews, notes = {}, [], [], []
    for row_no, record in enumerate(records, start_row):
        source = {
            col: SourceCell(record.source_sheet, record.source_excel_row, native, str(record.headers[native - 1]),
                            record.values[native - 1] if native <= len(record.values) else None)
            for col, native in record.bindings.items()
        }
        raw = {col: cell.value for col, cell in source.items()}
        values, reasons = {}, {}
        effective_units, unit_evidence = {}, {}
        review_reasons = {}
        extra, metadata = record.laser_extra, record.laser_metadata
        reference = getattr(record, "laser_unit_reference", None)
        pdf = record.laser_pdf
        pdf_cells = {col: SourceCell(None, None, None, label, value, pdf.path, pdf.field_pages.get(col, 1))
                     for col, (label, value) in (pdf.fields or {}).items()} if pdf else {}

        def put(col, value, rule, cell=None):
            values[col], reasons[col] = value, rule
            if cell:
                source[col] = cell

        def review(col, rule, cell=None, code="LASERSCAN_MAPPING_REVIEW_REQUIRED"):
            cell = cell or source.get(col)
            review_reasons[col] = rule
            reviews.append(dict(issue_code=code, target_row=row_no, target_col=col, reason=rule,
                                source_sheet=cell.sheet if cell else record.source_sheet,
                                source_row=cell.row if cell else record.source_excel_row,
                                source_column=cell.column if cell else None,
                                source_value=cell.value if cell else None,
                                source_document=str(cell.document) if cell and cell.document else None,
                                source_pdf_page=cell.page if cell else None))

        for col, value in raw.items():
            if not _is_present(value) or col in calculated:
                continue
            cell = source[col]
            rule = "Direct LaserScan mapping"
            if col in (11, 12, 13):
                try:
                    value = common["parse_explicit_date"](value)
                except common["MigrationFailure"] as exc:
                    review(col, str(exc), code=exc.code)
                    continue
            elif col in (24, 48):
                value = _clock(value)
                if value is None:
                    review(col, "Expected a 12-hour clock orientation")
                    continue
            elif col in (51, 70):
                value = common["canonical_id_od_location"](value)
                if value not in authorities["dropdown_values"][col]:
                    review(col, "Source wall surface has no approved ID/OD value")
                    continue
            elif col == 53:
                value = {"yes": "Manual", "y": "Manual", "no": "Auto", "n": "Auto",
                         "manual": "Manual", "auto": "Auto"}.get(key(value))
                if value is None:
                    review(col, "Expected Yes/No for Manually Sized")
                    continue
            elif col in common["NUMERIC_TARGET_COLUMNS"]:
                value = number(value)
                if value is None:
                    review(col, "Source measurement is not a finite number", code="NON_NUMERIC_SOURCE_MEASUREMENT")
                    continue
                unit = _unit(cell.header)
                check_dimension = col in KINGSVALE_HOPE_DIMENSIONS and unit == "cm"
                check_measurement = col in KINGSVALE_HOPE_MEASUREMENTS
                if reference and (check_dimension or check_measurement):
                    filename, match = reference
                    if match is None:
                        review(col, "This DigCom measurement requires unit or measurement-context verification. "
                               f"No unique match by feature, weld and chainage in {filename.name}, Raw_Data.",
                               code="SOURCE_UNIT_REVIEW_REQUIRED")
                        continue
                    reference_row, reference_values = match
                    reference_col, verified_unit = ((KINGSVALE_HOPE_DIMENSIONS[col], "mm") if check_dimension
                                                    else KINGSVALE_HOPE_MEASUREMENTS[col][1:])
                    reference_cell = f"{filename.name}, Raw_Data!{get_column_letter(reference_col)}{reference_row}"
                    reference_value = number(reference_values[reference_col - 1])
                    if reference_value is None or not isclose(value, reference_value, rel_tol=0, abs_tol=1e-6):
                        review(col, f"{reference_cell} has no matching {verified_unit} value. Confirm the reported measurement.",
                               code="SOURCE_UNIT_REVIEW_REQUIRED")
                        continue
                    effective_units[col] = verified_unit
                    unit = verified_unit if verified_unit != "%" else None
                    context = "DigCom header says cm. " if check_dimension else ""
                    rule = unit_evidence[col] = f"{context}Identical {verified_unit} value verified in {reference_cell}."
                if col == 23:
                    unit = unit or proximity_unit
                    if unit is None and value != 0:
                        review(col, "Girth weld proximity has no unit; confirm the source unit before converting to mm",
                               code="SOURCE_UNIT_REVIEW_REQUIRED")
                        continue
                elif col in (26, 50, 69) and unit is None:
                    unit, rule = "mm", "LaserScan report wall thickness interpreted as mm per mapping context"
                if unit:
                    try:
                        value, conversion = common["convert_target_schema_measurement"](value, col, unit)
                    except common["MigrationFailure"] as exc:
                        review(col, str(exc), code=exc.code)
                        continue
                    if conversion:
                        before, after, factor = conversion
                        rule = f"Converted {cell.value} {before} × {factor:g} to {value:g} {after}"
            if col not in (9, 18, 41):
                put(col, value, rule)

        contract = record.contract_id or None
        listed_contract = getattr(record, "laser_listed_contract", None)
        put(9, contract, "Source contract/job number")
        raw_pps = _contract_from_cell(raw.get(9), common["normalise_contract_id"]) if contract else None
        if (contract and raw_pps is None and 9 in source and key(source[9].header) == "run number"
                and _contract_from_cell(raw.get(9), common["normalise_contract_id"], run_label=True) == contract):
            put(9, contract, "PPS prefix of the explicitly labelled Run Number", source[9])
            review(9, "PPS extracted from a run label with an additional mainline valve location suffix; confirm during review.",
                   source[9], "LASERSCAN_RUN_LABEL_PPS")
        elif contract and raw_pps is None:
            if listed_contract == contract:
                put(9, contract, "Contract from the labelled Excel report information", metadata[9])
            elif pdf:
                pdf_contract = SourceCell(None, None, None, "Contract on cover", pdf.contract, pdf.path, 1)
                put(9, contract, "Contract from the matching companion PDF cover", pdf_contract)
            else:
                put(9, contract, "Contract inferred from an unambiguous report folder or filename")
                review(9, reasons[9])
        if contract and record.laser_path_contract and record.laser_path_contract != contract:
            review(9, f"Row contract retained. Report path identifies {record.laser_path_contract}.")
        if contract and listed_contract and listed_contract != contract:
            review(9, f"Row contract retained. Workbook-level Excel metadata identifies {listed_contract} and was withheld.",
                   metadata[9], "LASERSCAN_EXCEL_CONTRACT_CONFLICT")
            metadata = {}
        if conflicting := record.laser_pdf_conflict:
            cell = SourceCell(None, None, None, "Contract on cover", conflicting.contract, conflicting.path, 1)
            review(9, f"Companion PDF identifies {conflicting.contract} and workbook identifies {contract}; PDF metadata ignored.",
                   cell, "LASERSCAN_PDF_CONTRACT_CONFLICT")
        if contract:
            diameter = re.fullmatch(r"\d{6}_(\d{2})[A-Z]", contract)
            if diameter:
                inches = int(diameter[1])
                pdf_diameter = pdf_cells.get(10)
                if pdf_diameter and inches != pdf_diameter.value:
                    review(10, f"Cover NPS differs from contract diameter {inches} in; confirm the pipeline diameter.",
                           pdf_diameter, "LASERSCAN_PDF_DIAMETER_CONFLICT")
                elif pdf_diameter:
                    put(10, inches, "Cover NPS agrees with the contract suffix", pdf_diameter)
                else:
                    put(10, inches, "Pipeline diameter in inches from the contract suffix", source.get(9))
        for col in (5, 6, 7, 12, 27):
            if col in values:
                continue
            cell = extra.get("grade") if col == 27 else None
            cell = cell if cell and _is_present(cell.value) else metadata.get(col)
            if col == 12 and cell:
                try:
                    value = common["parse_explicit_date"](cell.value)
                except common["MigrationFailure"] as exc:
                    review(col, str(exc), cell, exc.code)
                else:
                    put(col, value, "Report Date from the single ILI run in the LPIT Summary", cell)
            elif cell:
                put(col, cell.value, "Labelled source report metadata", cell)
            elif cell := pdf_cells.get(col):
                put(col, cell.value, "Pipeline metadata from the matching companion PDF", cell)
        if not _is_present(raw.get(11)) and (received := metadata.get(11)):
            try:
                received_value = common["parse_explicit_date"](received.value)
                report_value = common["parse_explicit_date"](metadata[12].value) if 12 in metadata else None
            except common["MigrationFailure"] as exc:
                review(11, str(exc), received, exc.code)
            else:
                if received_value and (report_value is None or received_value <= report_value):
                    put(11, received_value, "Received Date from the single ILI run in the LPIT Summary", received)
                elif received_value:
                    review(11, "LPIT Summary gives a Received Date after the ILI Report Date. Confirm the correct date.",
                           received, "LASERSCAN_ILI_DATE_CONFLICT")

        tech = extra.get("tech")
        tech = tech if tech and _is_present(tech.value) else metadata.get(8)
        spec = extra.get("spec")
        spec = spec if spec and _is_present(spec.value) else metadata.get(52)
        pdf_tech = pdf_cells.get(8) or getattr(record, "laser_technology", None)
        if tech and pdf_tech and key(_technology(tech.value, key)) != key(_technology(pdf_tech.value, key)):
            review(8, "Excel and the matching PDF give different inspection types. Kept Excel metadata for review.",
                   pdf_tech, "LASERSCAN_PDF_TECH_CONFLICT")
            pdf_tech = None
        spec_origin = spec or tech or pdf_tech
        if not spec and pdf_tech and tech and _spec_type(tech.value, key) == tech.value:
            spec_origin = pdf_tech  # A matching cover may supply the resolution omitted in Excel.
        report_folder = record.source_workbook.parent.name
        for col, cell, transform in ((8, tech or pdf_tech, _technology), (52, spec_origin, _spec_type)):
            original = cell.value if cell else report_folder
            candidate = transform(original, key)
            selectable = next((v for v in authorities["dropdown_values"][col] if key(v) == key(candidate)), None)
            if selectable and (cell or candidate != original):
                reason = ("Mapped inspection type from the companion PDF" if cell and cell.document else
                          "Mapped labelled inspection type" if cell else "Inferred from inspection type in report folder")
                put(col, selectable, reason, cell)
                if not cell:
                    review(col, reasons[col])
            elif cell or col == 8:
                reason = ("No approved inspection technology could be identified" if col == 8 else
                          "Source tool label does not identify a selectable Spec Type")
                review(col, reason, cell)

        status_cell = extra.get("status")
        status = _match_status(status_cell.value, key) if status_cell else ""
        if status in {"matched", "feature of interest", "false positive", "false negative"}:
            if status != "false negative":
                found = "Nothing Found" if status == "false positive" else "Metal Loss"
                put(18, authorities["feature_values"][key(found)], "NDE feature from LaserScan match status", status_cell)
                if status == "false positive":
                    review(18, "Used Nothing Found for False Positive; mapping has conflicting NDE wording", status_cell)
            else:
                review(18, "The mapping does not specify the NDE feature for False Negative", status_cell)
            reported = "nothing_reported" if status == "false negative" else "Metal Loss"
            put(41, authorities["feature_values"][key(reported)], "ILI defect from LaserScan match status", status_cell)
        else:
            review(18, "LaserScan match status missing or unmapped", status_cell)
            review(41, "LaserScan match status missing or unmapped", status_cell)
        put(28, "External", "LaserScan mapping sets field location to External")
        if not _is_present(raw.get(51)) and (surface_cell := getattr(record, "laser_ili_surface", None)):
            location = common["canonical_id_od_location"](surface_cell.value)
            if location in authorities["dropdown_values"][51]:
                put(51, location, f"ILI wall surface verified in {surface_cell.document.name}, "
                    f"{record.laser_ili_surface_address}. Feature ID, GIS weld and three ILI measurements agree.",
                    surface_cell)
        if values.get(30) is not None or values.get(31) is not None:
            notes.append(dict(issue_code="NDE_DEPTH_BUTTON_REQUIRES_MM",
                              source_sheet=record.source_sheet, source_row=record.source_excel_row,
                              target_row=row_no, target_col=29,
                              reason="Source supplies field depth percentage. The depth buttons need measured mm."))

        welds = []
        weld_sources = {"GWD": source.get(23), "SWD": extra.get("sw")}
        for weld, cell in weld_sources.items():
            if cell is None or not _is_present(cell.value):
                continue
            raw_distance = number(cell.value)
            candidate_unit = _unit(cell.header) or proximity_unit
            if raw_distance is None or raw_distance < 0:
                review(22, f"Expected a nonnegative {weld} proximity", cell)
            elif raw_distance == 0:
                welds.append((weld, "On", cell))
            elif candidate_unit not in UNITS:
                if weld == "SWD":
                    review(22, "Seam weld proximity has no unit; confirm before applying the weld rule", cell,
                           "SOURCE_UNIT_REVIEW_REQUIRED")
            elif values.get(26) is None:
                review(22, f"Field AWT is missing, so the {weld} near-weld threshold is unresolved", cell)
            elif raw_distance * UNITS[candidate_unit][1] < 2 * max(10, values[26]):
                welds.append((weld, "Near", cell))
        if welds:
            weld, position, origin = welds[0]
            choice = f"{position} {weld}" if len(welds) == 1 else "BOTH-SWD-GWD"
            put(22, authorities["weld_values"][key(choice)], "Weld association from proximity and Field AWT", origin)

        carried = set()
        for col, (initial, _) in REASSESSED_ILI_FIELDS.items():
            if ambiguous := extra.get(f"ambiguous_reassessed_{col}"):
                review(col, "Multiple source columns match this reassessed field; confirm the correct one", ambiguous)
            elif not _is_present(raw.get(col)) and values.get(initial) is not None:
                reason = "Blank reassessed ILI field carried from reported ILI on the same row"
                if initial in unit_evidence:
                    effective_units[col] = effective_units[initial]
                    reason += f". {unit_evidence[initial]}"
                put(col, values[initial], reason, source.get(initial))
                carried.add(col)

        for spec_row in authorities["specs"]:
            col = spec_row["target_col"]
            cell = source.get(col)
            value = values.get(col)
            if col not in calculated:
                fmt = "@" if col in (24, 48) else "dd-mm-yyyy" if col in (11, 12, 13) else None
                writes[row_no, col] = dict(target_row=row_no, target_col=col, value=value, number_format=fmt)
            reason = reasons.get(col)
            if reason is None:
                reason = (review_reasons[col] if col in review_reasons else
                          "Current template calculation" if col in calculated else
                          "Mapped source field blank or missing" if spec_row["laser_source"] else
                          spec_row["laser_rule"] or "No source specified by the LaserScan mapping")
            audit.append(dict(source_workbook=str(record.source_workbook),
                              source_sheet=cell.sheet if cell else record.source_sheet,
                              source_excel_row=cell.row if cell else record.source_excel_row,
                              source_column=cell.column if cell else None,
                              source_header=cell.header if cell else "",
                              source_document=str(cell.document) if cell and cell.document else None,
                              source_pdf_page=cell.page if cell else None,
                              old_value=cell.value if cell else None,
                              source_unit=effective_units.get(col, _unit(cell.header)) if cell else None,
                              record_id=record.record_id, contract_id=record.contract_id,
                              target_row=row_no, target_col=col, target_header=spec_row["target_name"],
                              expected_value=value, category=spec_row["category"],
                              treatment=("RECALCULATED_IN_TEMPLATE" if col in calculated else
                                         "ILI_REASSESSED_CARRIED_FORWARD" if col in carried else
                                         "LASERSCAN_UNIT_VERIFIED_BY_COMPANION" if col in unit_evidence else
                                         ("LASERSCAN_PDF_COVER" if cell.page == 1 else
                                          "LASERSCAN_PDF_DETAILS" if cell.page else "LASERSCAN_COMPANION_WORKBOOK")
                                         if cell and cell.document else "LASERSCAN_MAPPING"),
                              reason=reason))
    _, preliminary, certainty = common["plan_performance_writes"](writes, start_row, len(records))
    return dict(writes=writes, audit=audit, reviews=reviews, operational_notes=notes,
                target_rows=list(range(start_row, start_row + len(records))),
                preliminary_performance=preliminary, certainty=certainty, extend_template_dropdowns=True,
                planning_seconds=perf_counter() - started)


def run_laserscan(root, *, years, mode, template, certainty, proximity_unit=None, limit=None, output_root=None,
                  job_timeout_seconds=1200, retry_technical=False, source_workbooks=None):
    """Run the maintained Excel worker, validation and checkpoint code in an isolated namespace."""
    if mode not in {"plan", "excel"} or certainty not in {0.8, 0.9}:
        raise ValueError("Use plan or excel mode and a POS certainty of 0.8 or 0.9")
    if proximity_unit is not None and proximity_unit not in UNITS:
        raise ValueError(f"Unsupported proximity unit: {proximity_unit}")
    if not isinstance(job_timeout_seconds, int) or job_timeout_seconds <= 0:
        raise ValueError("Use a positive Excel deadline in seconds")
    if retry_technical and (mode != "excel" or limit is not None or source_workbooks is not None):
        raise ValueError("Technical retries require Excel mode and the full source scope")
    data_root = source_root(root)
    template = Path(template).resolve()
    mapping_path = root / "migration_input_config" / MAPPING_NAME
    notebook = root / "src" / "notebook" / BASE_NOTEBOOK
    cells = {c["id"]: c for c in json.loads(notebook.read_text(encoding="utf-8"))["cells"]}
    common = {"__name__": "digdb.laserscan_runtime", "PRINT_MIGRATION_CONFIG": False}
    for cell in SHARED_CELLS:
        exec(compile("".join(cells[cell]["source"]), f"{notebook.name}#{cell}", "exec"), common)

    key = common["match_key"]
    load_base_authorities = common["load_authorities"]
    base_fingerprint = common["fingerprint"]
    years = {str(y) for y in years}
    available = _discover(data_root, years, key)
    if source_workbooks is not None:
        requested = {Path(path).as_posix().casefold() for path in source_workbooks}
        available_keys = {path.relative_to(data_root).as_posix().casefold() for path in available}
        if unmatched := requested - available_keys:
            raise ValueError(f"Selected sources are outside the LaserScan inventory: {sorted(unmatched)}")
        available = [path for path in available if path.relative_to(data_root).as_posix().casefold() in requested]
    suffix = f"laserscan_{'migration' if mode == 'excel' else 'planning'}"
    if limit is not None:
        suffix += "_pilot"
    output_root = Path(output_root or (root / "discovery_output" / suffix)).resolve()
    if output_root in {(root / "discovery_output" / name).resolve() for name in ("non-laserscan", "optimized_migration")}:
        raise ValueError("Choose an output folder dedicated to LaserScan")
    if retry_technical:
        checkpoint = json.loads((output_root / "checkpoint.json").read_text(encoding="utf-8"))
        previous_reviews = {(row["source_workbook"], row["contract_id"], row["source_worksheets"]):
                            row.get("review_items", []) for row in checkpoint.values()
                            if row.get("status") != "FAILED_TECHNICAL" and row.get("source_worksheets")}
        write_register = common["write_register"]

        def write_retry_register(results):
            for row in results:
                key = row.get("source_workbook"), row.get("contract_id"), row.get("source_worksheets")
                if "review_items" not in row and key in previous_reviews:
                    row["review_items"] = previous_reviews[key]
            return write_register(results)

        common["write_register"] = write_retry_register
    pdfs_by_year_contract = defaultdict(list)
    for year in years:
        for path in sorted((data_root / year).rglob("*.pdf")):
            parts = path.relative_to(data_root).parts
            if len(parts) >= 3 and _laser_folder(parts[1], key):
                for contract in set(CONTRACT_ID.findall("/".join(parts[2:-1]).upper())):
                    pdfs_by_year_contract[year, contract].append(path)

    def sibling_pdfs(source):
        parts = source.relative_to(data_root).parts
        contracts = set(CONTRACT_ID.findall("/".join(parts[2:]).upper()))
        if len(contracts) == 1:
            return pdfs_by_year_contract[parts[0], next(iter(contracts))]
        return ()

    def load_authorities():
        authorities = load_base_authorities()
        authorities["specs"] = _mapping_specs(mapping_path, authorities["specs"], key)
        return authorities

    def fingerprint(source):
        parts = [base_fingerprint(source), common["file_digest"](mapping_path),
                 common["file_digest"](Path(__file__)), common["file_digest"](Path(__file__).with_name("laserscan_pdf.py")),
                 str(certainty), str(proximity_unit)]
        for pdf in companion_candidates(source, sibling_pdfs(source)):
            parts.extend((str(pdf.relative_to(data_root)), common["file_digest"](pdf)))
        if (reference := _8al1_reference(source)) and reference.is_file():
            parts.extend((str(reference.relative_to(data_root)), common["file_digest"](reference)))
            report = source.with_name(KINGSVALE_HOPE_REPORT)
            if report.is_file():
                parts.extend((str(report.relative_to(data_root)), common["file_digest"](report)))
            surface = source.with_name(KINGSVALE_HOPE_SURFACE)
            if surface.is_file():
                parts.extend((str(surface.relative_to(data_root)), common["file_digest"](surface)))
        return sha256("|".join(parts).encode()).hexdigest()

    def extract_source(path, authorities):
        parts = path.relative_to(data_root).parts
        copy = (ARCHIVE_REPORT_COPIES.get(parts[-1].casefold())
                if len(parts) == 3 and parts[:2] == ("2022", "LaserScan") else None)
        if copy:
            folder, duplicate_digest, retained_digest = copy
            retained = path.parent / folder / path.name
            if folder == "451970_30F":
                retained = retained.with_stem(f"{retained.stem} (2021)")
            digest = common["file_digest"]
            if retained.is_file() and digest(path) == duplicate_digest and digest(retained) == retained_digest:
                return dict(contracts={}, target_sheets=[], scans=[], skipped=[
                    f"Repeat archive feature table. The reviewed report is under 2022/LaserScan/{folder}."
                ])
        return _extract(path, authorities, common, data_root, sibling_pdfs(path))

    print(f"LaserScan mode: {mode} | years: {', '.join(sorted(years))} | POS certainty: {certainty:.0%} "
          f"| Excel deadline: {job_timeout_seconds}s")
    common.update(EXECUTION_MODE=mode, OUTPUT_ROOT=output_root, TEMPLATE_PATH=template,
                  NOTEBOOK_VERSION=NOTEBOOK_VERSION, TARGET_SCHEMA_REFRESH_ONLY=False,
                  JOB_TIMEOUT_SECONDS=job_timeout_seconds, RETRY_FAILED_ONLY=False, RETRY_TECHNICAL_ONLY=retry_technical,
                  infer_source_year=lambda source: int(source.relative_to(data_root).parts[0]),
                  discover_sources=lambda: available[:limit],
                  extract_source=extract_source,
                  plan_target_schema=lambda records, authorities: _plan(records, authorities, common, proximity_unit),
                  load_authorities=load_authorities, fingerprint=fingerprint,
                  certainty_for_matrix=lambda matrix: certainty)
    return common["run_batch"](source_scope="LaserScan")
