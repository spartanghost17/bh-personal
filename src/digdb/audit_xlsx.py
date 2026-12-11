"""Write audit tables that can extend beyond one Excel worksheet."""

from datetime import datetime
from itertools import islice
from math import isfinite

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

from digdb.io_retry import replace_with_retry


EXCEL_DATA_ROWS = 1_048_575  # One row is reserved for the header.


def _excel_value(sheet, value):
    if isinstance(value, (dict, list, tuple)):
        value = str(value)
    if isinstance(value, float) and not isfinite(value):
        return None
    if isinstance(value, datetime) and value.tzinfo is not None:
        return value.isoformat()
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)
        if value.startswith("="):
            cell = WriteOnlyCell(sheet, value=value)
            cell.data_type = "s"
            return cell
    return value


def write_audit_workbook(path, tables):
    """Keep rows intact by streaming them to numbered tabs in the same audit."""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.stem + ".tmp.xlsx")
    workbook = Workbook(write_only=True)
    for name, records in tables.items():
        headers = tuple(dict.fromkeys(key for row in records for key in row))
        rows = iter(records)
        for part, _ in enumerate(range(0, max(1, len(records)), EXCEL_DATA_ROWS), 1):
            sheet = workbook.create_sheet(name if part == 1 else f"{name} {part}")
            sheet.freeze_panes = "A2"
            if headers:
                sheet.append(headers)
                for row in islice(rows, EXCEL_DATA_ROWS):
                    sheet.append(_excel_value(sheet, row.get(header)) for header in headers)
    workbook.save(temporary)
    replace_with_retry(temporary, path)
