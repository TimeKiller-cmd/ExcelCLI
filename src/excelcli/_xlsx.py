"""Serialize an XLSX without openpyxl's system-temp worksheet files."""

from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
from openpyxl.worksheet._writer import WorksheetWriter
from openpyxl.writer.excel import ExcelWriter


class LocalExcelWriter(ExcelWriter):
    def write_worksheet(self, sheet):
        sheet._drawing = SpreadsheetDrawing()
        sheet._drawing.charts = sheet._charts
        sheet._drawing.images = sheet._images
        with BytesIO() as buffer:
            writer = WorksheetWriter(sheet, out=buffer)
            writer.write()
            sheet._rels = writer._rels
            self._archive.writestr(sheet.path[1:], buffer.getvalue())
        self.manifest.append(sheet)


def save(book, destination):
    with ZipFile(destination, "w", ZIP_DEFLATED, allowZip64=True) as archive:
        LocalExcelWriter(book, archive).write_data()
