"""Workbook inspection and stable content anchors."""

import hashlib
import json
from datetime import date, time, timedelta
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.compat.strings import safe_string


def open_book(path, data_only=False):
    if hasattr(path, "read"):
        return load_workbook(path, data_only=data_only, rich_text=True)
    with BytesIO(Path(path).read_bytes()) as stream:
        return load_workbook(stream, data_only=data_only, rich_text=True)


def _content(cell):
    value = cell.value
    if isinstance(value, str) and not value:
        value = None
    elif cell.data_type == "n" and type(value) in (float, int):
        serialized = safe_string(value)
        if serialized:
            value = float(serialized) if any(char in serialized for char in ".eE") else int(serialized)
        else:
            value = None
    if cell.data_type == "f" and not isinstance(value, str):
        value = {"kind": type(value).__name__, **dict(value), "text": getattr(value, "text", None)}
    elif isinstance(value, (date, time)):
        value = value.isoformat()
    elif isinstance(value, timedelta):
        value = str(value)
    elif value is not None and not isinstance(value, (str, bool, int, float)):
        value = str(value)
    return [cell.data_type if value is not None else None, value]


def _hash(value):
    return hashlib.sha256(json.dumps(value, sort_keys=True, ensure_ascii=False).encode()).hexdigest()[:8]


def cell_hash(cell):
    return _hash(_content(cell))


def cell_record(cell):
    kind, value = _content(cell)
    return {"cell": cell.coordinate, "value": None if kind == "f" else value,
            "formula": value if kind == "f" else None, "hash": cell_hash(cell)}


def _cached_record(cell, cached_cell):
    record = cell_record(cell)
    if cached_cell is not None and cell.data_type == "f":
        record["value"] = _content(cached_cell)[1]
        record["formula"] = None
    return record


def _row_entries(sheet):
    rows = {}
    for (row, column), cell in sorted(sheet._cells.items()):
        if cell.value is not None:
            rows.setdefault(row, []).append([column, _content(cell)])
    return rows


def row_hash(sheet, index):
    return _hash(_row_entries(sheet).get(index, []))


def outline(book):
    result = []
    for sheet in book.worksheets:
        rows = _row_entries(sheet)
        records = [cell_record(cell) for _, cell in sorted(sheet._cells.items()) if cell.value is not None]
        height = sheet.max_row if sheet._cells else 0
        width = sheet.max_column if sheet._cells else 0
        result.append({"name": sheet.title, "rows": height, "columns": width,
                       "headers": [_content(sheet._cells[(1, column)])[1]
                                   if (1, column) in sheet._cells else None
                                   for column in range(1, width + 1)] if width else [],
                       "formulas": [record for record in records if record["formula"] is not None],
                       "merged_ranges": sorted(map(str, sheet.merged_cells.ranges)),
                       "data_validations": [{"type": rule.type, "operator": rule.operator,
                                             "formula1": rule.formula1, "formula2": rule.formula2,
                                             "allow_blank": rule.allow_blank, "sqref": str(rule.sqref)}
                                            for rule in sheet.data_validations.dataValidation],
                       "cell_hashes": {record["cell"]: record["hash"] for record in records},
                       "row_hashes": {str(row): _hash(values) for row, values in rows.items()}})
    return {"sheets": result}


def read(book, sheet, area=None, formulas=False, values_book=None):
    worksheet = book[sheet]
    cached = values_book[sheet] if values_book is not None and not formulas else None
    if area is not None:
        left, top, right, bottom = range_boundaries(area)
        if not (left and top and right and bottom and left <= right <= 16384 and top <= bottom <= 1048576):
            raise ValueError("Expected a bounded Excel A1 range")
    else:
        left = top = 1
        right = worksheet.max_column if worksheet._cells else 0
        bottom = worksheet.max_row if worksheet._cells else 0
    if (right - left + 1) * (bottom - top + 1) > 250000:
        raise ValueError("Read range exceeds 250,000 cells; pass a smaller --range")
    rows = []
    entries = _row_entries(worksheet)
    for index in range(top, bottom + 1):
        cells = [_cached_record(worksheet.cell(index, column), cached.cell(index, column) if cached is not None else None)
                 for column in range(left, right + 1)]
        rows.append({"row": index, "hash": _hash(entries.get(index, [])), "cells": cells})
    return {"sheet": sheet, "range": area or worksheet.calculate_dimension(), "formulas": formulas,
            "columns": [get_column_letter(column) for column in range(left, right + 1)], "rows": rows}


def search(book, query):
    if not query:
        raise ValueError("Search query cannot be empty")
    matches = []
    for sheet in book.worksheets:
        for _, cell in sorted(sheet._cells.items()):
            payload = _content(cell)[1]
            if cell.value is not None and query.casefold() in str(payload).casefold():
                matches.append({"sheet": sheet.title, **cell_record(cell)})
    return {"query": query, "matches": matches}


def markdown(result):
    def escape(value):
        if value is None:
            return ""
        return str(value).replace("\\", "\\\\").replace("|", "\\|").replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")

    def line(values):
        return "| " + " | ".join(map(escape, values)) + " |"

    columns = ["Row", *result["columns"]]
    lines = [line(columns), line(["---"] * len(columns))]
    lines.extend(line([row["row"], *(cell["formula"] if result["formulas"] and cell["formula"] is not None
                                     else cell["value"] for cell in row["cells"])]) for row in result["rows"])
    return "\n".join(lines)
