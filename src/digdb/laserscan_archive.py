"""Prepare review evidence for the mixed 2021 Enbridge assessment workbook."""

from collections import Counter, defaultdict
from math import isclose
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def _key(value):
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value or "").strip().casefold()


def _matches(left, right):
    return (isinstance(left, (int, float)) and isinstance(right, (int, float))
            and isclose(left, right, rel_tol=1e-9, abs_tol=1e-7))


def _sheet_records(sheet, header_row, columns):
    used = sheet.UsedRange
    end = used.Row + used.Rows.Count - 1
    header = sheet.Range(sheet.Cells(header_row, 1), sheet.Cells(header_row, columns)).Value2[0]
    headers = {str(value).strip(): index for index, value in enumerate(header) if value}
    for start in range(header_row + 1, end + 1, 5000):
        block = sheet.Range(sheet.Cells(start, 1), sheet.Cells(min(end, start + 4999), columns)).Value2
        for row, values in enumerate(block, start):
            yield row, {name: values[index] for name, index in headers.items()}


def build_2021_review(data_root, destination):
    """Stage verified measurements and their cell references without changing the original XLSB."""
    import win32com.client

    candidates = [path for path in (Path(data_root) / "2021").rglob("*.xlsb")
                  if path.name.casefold().startswith("3557 and 3749_")]
    if len(candidates) != 1:
        raise ValueError(f"Expected one copy of the mixed 2021 Enbridge assessment workbook, found {len(candidates)}")
    source = candidates[0].resolve()
    excel = win32com.client.DispatchEx("Excel.Application")
    book = None
    try:
        excel.AutomationSecurity = 3
        excel.EnableEvents = False
        excel.DisplayAlerts = False
        book = excel.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True, AddToMru=False)
        nde_sheet = book.Worksheets("NDE Data")
        ili_sheet = book.Worksheets("ILI Data")
        if tuple(nde_sheet.Range("F4:G4").Value2[0]) != ("mm", "mm") or nde_sheet.Range("L4").Value2 != "% Fraction":
            raise ValueError("The NDE table no longer declares millimetres and fractional depth")
        if tuple(ili_sheet.Range("E4:F4").Value2[0]) != ("mm", "mm") or ili_sheet.Range("N4").Value2 != "% Fraction":
            raise ValueError("The ILI table no longer declares millimetres and fractional depth")

        nde = defaultdict(list)
        for row, item in _sheet_records(nde_sheet, 5, 25):
            if _key(item["Assessment Method"]) == "laser scan":
                index = tuple(_key(item[name]) for name in ("Girthweld", "Feature ID", "NDE Assessment ID"))
                nde[index].append((row, item))

        paired = [(row, item) for row, item in _sheet_records(book.Worksheets("Data"), 13, 100)
                  if _key(item["Assessment Method"]) == "laser scan"]
        if not paired:
            raise ValueError("No explicitly laser-tagged rows in the assessment workbook")
        stage1 = [(row, item) for row, item in _sheet_records(book.Worksheets("Data_STAGE_1"), 13, 100)
                  if _key(item["Assessment Method"]) == "laser scan"]
        identity_fields = ("Field Reference Girthweld", "Field Feature ID", "NDE Assessment ID",
                           "ILI Reference Girthweld", "ILI Feature ID")
        by_identity = Counter(tuple(_key(item[name]) for name in identity_fields) for _, item in paired)
        stage1_identity = Counter(tuple(_key(item[name]) for name in identity_fields) for _, item in stage1)
        if by_identity != stage1_identity:
            raise ValueError("The Data and Data_STAGE_1 LaserScan feature identities differ. Confirm the archive sheet.")
        wanted = {(item["ILI Reference Girthweld"], _key(item["ILI Feature ID"]))
                  for _, item in paired if _key(item["ILI-NDE Correlation Category"]) == "true positive"}
        ili = defaultdict(list)
        for row, item in _sheet_records(ili_sheet, 5, 14):
            index = item["Girthweld"], _key(item["Feature ID"])
            if index in wanted:
                ili[index].append((row, item))
    finally:
        try:
            if book is not None:
                book.Close(False)
        finally:
            excel.Quit()

    result = Workbook()
    sheet = result.active
    sheet.title = "Laser-tagged candidates"
    sheet.append(["Correlation row", "Class", "Field weld", "Field feature ID", "NDE assessment ID",
                  "NDE source rows", "Field length mm", "Field width mm", "Field depth %", "Field wall thickness mm",
                  "ILI feature ID", "ILI source rows", "ILI length mm", "ILI width mm", "ILI depth %", "Review"])
    for row, item in paired:
        nde_id = tuple(_key(item[name]) for name in ("Field Reference Girthweld", "Field Feature ID", "NDE Assessment ID"))
        field = [(number, data) for number, data in nde[nde_id]
                 if _matches(item["Field Length"], data["Length"])
                 and _matches(item["Field Depth Percent"], data["Depth Percent"])
                 and _matches(item["Field Actual Wall Thickness"], data["Actual Wall Thickness"])]
        widths = {data["Width"] for _, data in field if isinstance(data["Width"], (int, float)) and data["Width"] > 0}
        field_width = next(iter(widths)) if len(widths) == 1 and len(field) and all(d["Width"] in widths for _, d in field) else None
        classification = item["ILI-NDE Correlation Category"]
        tool_rows = []
        if _key(classification) == "true positive":
            index = item["ILI Reference Girthweld"], _key(item["ILI Feature ID"])
            tool_rows = [(number, data) for number, data in ili[index]
                         if _matches(item["ILI Length of Defect"], data["Length"])
                         and _matches(item["ILI Depth Percent"], data["Depth Percent"])
                         and _key(item["ILI Radial Position"]) == _key(data["Radial Position"])]
        issues = []
        if field_width is None:
            issues.append("NDE width unresolved")
        elif len(field) > 1:
            issues.append("Multiple NDE source rows agree")
        if _key(classification) == "true positive" and len(tool_rows) != 1:
            issues.append("ILI join unresolved")
        tool = tool_rows[0][1] if len(tool_rows) == 1 else {}
        sheet.append([
            row, classification, item["Field Reference Girthweld"], item["Field Feature ID"],
            item["NDE Assessment ID"], ", ".join(str(n) for n, _ in field) or None,
            field[0][1]["Length"] if field else None, field_width,
            field[0][1]["Depth Percent"] * 100 if field else None,
            field[0][1]["Actual Wall Thickness"] if field else None,
            item["ILI Feature ID"] if tool_rows else None, ", ".join(str(n) for n, _ in tool_rows) or None,
            tool.get("Length"), tool.get("Width"), tool["Depth Percent"] * 100 if tool else None,
            ", ".join(issues) or "Review before import",
        ])
    readme = result.create_sheet("Source and rules", 0)
    readme.append(["Evidence", "Rule"])
    readme.append(["Original workbook", str(source)])
    readme.append(["PPS reference", "The associated project presentation identifies 451591_34A. Confirm release and mapping for this mixed workbook."])
    readme.append(["Data", "Correlation row numbers refer to Data. Select rows whose assessment method explicitly says Laser Scan. The Stage 1 feature identities match."])
    readme.append(["NDE Data", "Match field weld, feature ID and assessment ID, then verify length, depth and actual wall thickness. Use G for width."])
    readme.append(["ILI Data", "Match reported weld and feature ID, then verify length, percent depth and radial position. Use F for width."])
    readme.append(["Depth units", "The original units rows declare fractional depth. Multiply by 100 for the displayed percentage."])
    readme.append(["Review only", "Confirm the approved 2021 mapping before generating final correlation files from this mixed source."])
    for tab in result:
        tab.freeze_panes = "A2"
        tab.auto_filter.ref = tab.dimensions
        for cell in tab[1]:
            cell.fill = PatternFill("solid", fgColor="183A56")
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(wrap_text=True)
            tab.column_dimensions[get_column_letter(cell.column)].width = max(18, len(str(cell.value)) + 4)
        tab.column_dimensions["B"].width = 95 if tab == readme else 22
        for row in tab.iter_rows(min_row=2):
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
                if isinstance(cell.value, float):
                    cell.number_format = "0.00##"
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    result.save(destination)
    return destination
