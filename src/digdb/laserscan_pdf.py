"""Read contract-scoped metadata from Unity Plot reports."""

from dataclasses import dataclass, field, replace
from pathlib import Path
import re

from pypdf import PdfReader
from pypdf.errors import PyPdfError


PPS_ID = re.compile(r"(?<![A-Z0-9])(\d{6})\s*[_-]\s*(\d{2}[A-Z])(?![A-Z0-9])", re.I)
CONTRACT_LABEL = re.compile(r"^(?:Contract\s*/\s*Job Number|ILI Project code)\s*:", re.I)
TECH_LABEL = re.compile(r"^In[- ]Line Inspection Type\s*:\s*(.+)$", re.I)
LINE_LABEL = re.compile(r"^NPS\s*(\d{1,2})(?:\s*[-–]\s*|\s+)(\S.*)$", re.I)
STATIONS_LABEL = re.compile(r"^Launch\s*(?:/|and)\s*Receive(?: names)?\s*:\s*(.+)$", re.I)
JOB_LABEL = re.compile(r"^Baker Hughes Job Number\b", re.I)
KINGSVALE_HOPE_REPORT = "BH Dig Verification investigation for Enbridge WestCoast_8AL1_v1.pdf"


@dataclass(frozen=True)
class PdfCover:
    path: Path
    status: str
    contract: str | None = None
    fields: dict[int, tuple[str, object]] | None = None
    field_pages: dict[int, int] = field(default_factory=dict)


def kingsvale_hope_technology(path: Path) -> tuple[str, int] | None:
    """Read the named 8AL1 tool-performance statement rather than inferring a tool from the folder."""
    try:
        with path.open("rb") as stream:
            report = PdfReader(stream)
            for page_no, page in enumerate(report.pages[:5], 1):
                text = " ".join((page.extract_text() or "").split())
                if re.search(r"\b8AL1\b.*\btool performance\b.*\bGEMINI HD tool\b", text, re.I):
                    return "GEMINI HD", page_no
    except (OSError, PyPdfError, ValueError, IndexError):
        return None
    return None


def parse_cover(path: Path, text: str) -> PdfCover:
    lines = [" ".join(line.replace("\ufffd", "").split()) for line in text.splitlines() if line.strip()]
    title = next((i for i, line in enumerate(lines) if line.casefold() == "field verification analysis"), None)
    if title is None or not title:
        return PdfCover(path, "Unrecognized report cover or page has no selectable text")
    contract_lines = [(i, m) for i, line in enumerate(lines) if CONTRACT_LABEL.match(line)
                      for m in PPS_ID.finditer(line)]
    contracts = {f"{m[1]}_{m[2].upper()}" for _, m in contract_lines}
    if len(contracts) != 1:
        return PdfCover(path, "Missing or conflicting cover contract numbers")
    contract = contracts.pop()
    first_contract = contract_lines[0][0]
    fields = {5: ("Client on cover", lines[title - 1])}
    line_details = [m for line in lines[title + 1:first_contract] if (m := LINE_LABEL.fullmatch(line))]
    if len(line_details) == 1:
        diameter, details = line_details[0].groups()
        fields[6] = ("Pipeline details on cover", details)
        fields[10] = ("NPS on cover (in)", int(diameter))
    for col, label, pattern in (
        (7, "Launch and Receive names on cover", STATIONS_LABEL),
        (8, "In-Line Inspection Type on cover", TECH_LABEL),
    ):
        values = {m[1] for line in lines if (m := pattern.fullmatch(line))}
        if len(values) == 1:
            fields[col] = (label, values.pop())
    return PdfCover(path, "Cover parsed", contract, fields)


def _body_fields(pages, contract):
    """Accept the named pipeline/inspection tables only when their job IDs agree."""
    for page_number, text in pages:
        lines = [" ".join(line.split()) for line in text.splitlines() if line.strip()]
        jobs = {f"{m[1]}_{m[2].upper()}" for line in lines if JOB_LABEL.match(line) for m in PPS_ID.finditer(line)}
        if jobs != {contract} or not any(line.startswith("Table 1.1: Pipeline Details") for line in lines):
            continue
        fields = {}
        def unique(label):
            values = {line[len(label):].strip(" :") for line in lines
                      if line.casefold().startswith(label.casefold() + " ")}
            return next(iter(values)) if len(values) == 1 else None
        launch, receive = unique("Launch Site"), unique("Receive Site")
        if launch and receive and not any(v.casefold() in {"n/a", "none", "-"} for v in (launch, receive)):
            fields[7] = ("Launch Site and Receive Site in Pipeline Details", f"{launch} / {receive}")
        return fields, {column: page_number for column in fields}
    return {}, {}


def _read_report(candidate: Path) -> PdfCover:
    try:
        with candidate.open("rb") as stream:
            report = PdfReader(stream)
            cover = parse_cover(candidate, (report.pages[0].extract_text() or "") if report.pages else "")
            if not cover.contract:
                return cover
            tables = ((i + 1, report.pages[i].extract_text() or "") for i in range(1, min(len(report.pages), 9)))
            fields, pages = _body_fields(tables, cover.contract)
            return replace(cover, status="Cover and pipeline details parsed" if fields else cover.status,
                           fields={**cover.fields, **fields}, field_pages=pages)
    except (OSError, PyPdfError, ValueError, IndexError) as exc:
        return PdfCover(candidate, f"Report could not be read ({type(exc).__name__})")


def _report_name(path):
    # The Excel export can append a tool-resolution suffix omitted in the PDF.
    return re.sub(r"_hr$", "", path.stem.casefold())


def companion_candidates(workbook: Path, sibling_reports=()) -> tuple[Path, ...]:
    exact = workbook.with_suffix(".pdf")
    if exact.is_file():
        return (exact,)
    name = _report_name(workbook)
    local = tuple(p for p in sorted(workbook.parent.glob("*.pdf")) if _report_name(p) == name)
    return local or tuple(p for p in sibling_reports if _report_name(p) == name)


def read_companion_cover(workbook: Path, sibling_reports=()) -> PdfCover | None:
    candidates = companion_candidates(workbook, sibling_reports)
    if not candidates:
        return None
    reports = [_read_report(path) for path in candidates]
    first = reports[0]
    if len(reports) > 1 and (not first.contract or any(
        (r.contract, r.fields) != (first.contract, first.fields) for r in reports[1:]
    )):
        return PdfCover(first.path, "Same report name has conflicting PDF candidates")
    return first
