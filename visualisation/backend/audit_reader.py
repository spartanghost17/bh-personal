"""Read generated audits without scanning every worksheet to infer its dimensions."""

from io import BytesIO
from xml.etree.ElementTree import iterparse

from openpyxl.reader.excel import ExcelReader
from openpyxl.styles.stylesheet import apply_stylesheet
from openpyxl.utils.cell import range_boundaries
from openpyxl.worksheet._read_only import ReadOnlyWorksheet
from openpyxl.worksheet._reader import WorkSheetParser


class AuditSheet(ReadOnlyWorksheet):
    def _get_size(self):
        with self._get_source() as stream:
            for _, element in iterparse(stream, events=("start",)):
                name = element.tag.rsplit("}", 1)[-1]
                if name == "dimension":
                    self._min_column, self._min_row, self._max_column, self._max_row = range_boundaries(element.get("ref"))
                    break
                if name == "sheetData":
                    break

    def window(self, first, last):
        """Read a consecutive range from an openpyxl-generated audit sheet."""
        start = f'<row r="{first}">'.encode()
        stop = f'<row r="{last}">'.encode()
        with self._get_source() as stream:
            tail = b""
            for block in iter(lambda: stream.read(1024 * 1024), b""):
                data = tail + block
                offset = data.find(start)
                if offset >= 0:
                    data = data[offset:]
                    break
                tail = data[-len(start):]
            else:
                return []
            while (end := data.find(stop)) < 0 or (close := data.find(b"</row>", end)) < 0:
                block = stream.read(1024 * 1024)
                if not block:
                    return []
                data += block
        wrapper = b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
        xml = wrapper + data[:close + len(b"</row>")] + b"</sheetData></worksheet>"
        parser = WorkSheetParser(BytesIO(xml), self._shared_strings, data_only=True, epoch=self.parent.epoch,
                                 date_formats=self.parent._date_formats, timedelta_formats=self.parent._timedelta_formats)
        return [self._get_row(row, values_only=True) for _, row in parser.parse()]


def open_audit(path):
    reader = ExcelReader(path, read_only=True, data_only=True, keep_links=False)
    try:
        reader.read_manifest()
        reader.read_strings()
        reader.read_workbook()
        apply_stylesheet(reader.archive, reader.wb)
        for sheet, relation in reader.parser.find_sheets():
            if relation.target in reader.valid_files and not relation.Type.endswith("/chartsheet"):
                reader.wb._sheets.append(AuditSheet(reader.wb, sheet.name, relation.target, reader.shared_strings))
    except BaseException:
        reader.archive.close()
        raise
    return reader.wb
