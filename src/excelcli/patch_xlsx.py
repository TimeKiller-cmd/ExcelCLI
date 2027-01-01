"""Validated workbook mutations and atomic persistence."""

import csv
import hashlib
import math
import os
import re
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import coordinate_to_tuple

from ._xlsx import save
from .ir import cell_hash, cell_record, row_hash


class ProtectedContentError(Exception):
    """The operation would modify protected content."""


class ConflictError(Exception):
    """The source no longer matches an expected anchor."""


def atomic_save(book, path, expected=None):
    path = Path(path).absolute()
    if path.is_symlink():
        raise ValueError("Refusing to replace a symbolic link")
    with NamedTemporaryFile(dir=path.parent, prefix=".excelcli-", suffix=".tmp", delete=False) as stream:
        temporary = Path(stream.name)
    try:
        save(book, temporary)
        digest = hashlib.sha256(temporary.read_bytes()).hexdigest()
        if expected is not None:
            actual = hashlib.sha256(path.read_bytes()).hexdigest() if path.exists() else None
            if actual != expected:
                raise ConflictError("Workbook changed before commit")
        os.replace(temporary, path)
        return digest
    finally:
        temporary.unlink(missing_ok=True)


def _anchor(actual, expected):
    if expected is not None and (not isinstance(expected, str) or not re.fullmatch(r"[0-9a-f]{8}", expected)):
        raise ValueError("hash must be an 8-digit lowercase SHA-256 prefix")
    if expected is not None and actual != expected:
        raise ConflictError(f"Expected hash {expected}, found {actual}")


def get_cell(sheet, address):
    if not isinstance(address, str) or not re.fullmatch(r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}", address):
        raise ValueError("Expected a single A1 cell address")
    row, column = coordinate_to_tuple(address.replace("$", "").upper())
    if row > 1048576 or column > 16384:
        raise ValueError("Cell is outside Excel bounds")
    return sheet.cell(row, column)


def _validate_value(value):
    if value is not None and type(value) not in (str, bool, int, float):
        raise ValueError("Cell values must be JSON scalars")
    if type(value) is float and not math.isfinite(value):
        raise ValueError("Cell numbers must be finite")
    if type(value) is int and not -(2**53) < value < 2**53:
        raise ValueError("Cell integer exceeds the exactly representable Excel range")
    if isinstance(value, str) and len(value) > 32767:
        raise ValueError("Cell text exceeds Excel's length limit")
    if isinstance(value, str) and re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", value):
        raise ValueError("Cell text contains characters not supported by XLSX")


def _protect(cell, allow_formula=False):
    if isinstance(cell, MergedCell):
        raise ProtectedContentError(f"{cell.coordinate} is not the top-left cell of its merge")
    if cell.data_type == "f" and not allow_formula:
        raise ProtectedContentError(f"{cell.coordinate} contains a formula")
    if cell.value is not None and getattr(cell, "has_array", False) and not allow_formula:
        raise ProtectedContentError(f"{cell.coordinate} belongs to an array formula")


def _formula(value):
    return isinstance(value, str) and value.startswith("=") and len(value) > 1


def _literal_text(cell, value):
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"


def _guard_rows(sheet, index):
    if any(region.max_row >= index for region in sheet.merged_cells.ranges):
        raise ProtectedContentError("Row operation would move or intersect a merged region")
    if any(region.max_row >= index for rule in sheet.data_validations.dataValidation for region in rule.sqref.ranges):
        raise ProtectedContentError("Row operation would move or intersect a data validation range")
    if sheet.tables or sheet.auto_filter.ref:
        raise ProtectedContentError("Row operations on sheets with tables or filters are not supported")


def _title(book, value, current=None):
    if (not isinstance(value, str) or not value.strip() or len(value) > 31
            or value.startswith("'") or value.endswith("'") or re.search(r"[\x00-\x1f\\/*?:\[\]]", value)):
        raise ValueError("Invalid Excel sheet name")
    if any(name != current and name.casefold() == value.casefold() for name in book.sheetnames):
        raise ValueError(f"Sheet already exists: {value}")
    return value


def edit(book, op):
    kind = op.get("op")
    shapes = {"cell.set": ({"sheet", "cell", "value"}, {"hash", "allow_formula"}),
              "row.add": ({"sheet", "index", "values"}, set()),
              "row.del": ({"sheet", "index"}, {"hash"}),
              "sheet.add": ({"name"}, set()), "sheet.rename": ({"sheet", "name"}, set())}
    if not isinstance(kind, str) or kind not in shapes:
        raise ValueError(f"Unknown operation: {kind}")
    required, optional = shapes[kind]
    if not required <= op.keys() or op.keys() - {"op"} - required - optional:
        raise ValueError(f"Missing or unknown fields for {kind}")
    if kind == "sheet.add":
        name = _title(book, op["name"])
        book.create_sheet(name)
        return {"op": kind, "sheet": name}
    sheet = book[op["sheet"]]
    change = {"op": kind, "sheet": sheet.title}
    if kind == "sheet.rename":
        name = _title(book, op["name"], sheet.title)
        if name != sheet.title:
            if name.casefold() == sheet.title.casefold():
                interim = "_excelcli_tmp"
                while interim.casefold() in {title.casefold() for title in book.sheetnames}:
                    interim += "_"
                sheet.title = interim
            sheet.title = name
        return {**change, "name": name}
    if kind == "cell.set":
        cell = get_cell(sheet, op["cell"])
        allowed = op.get("allow_formula", False)
        if type(allowed) is not bool:
            raise ValueError("allow_formula must be a boolean")
        _anchor(cell_hash(cell), op.get("hash"))
        _protect(cell, allowed)
        value = op["value"]
        _validate_value(value)
        if _formula(value) and not allowed:
            raise ProtectedContentError("Writing formulas requires allow_formula")
        before = cell_record(cell)
        cell.value = value
        return {**change, "cell": cell.coordinate, "before": before, "after": cell_record(cell)}
    index = op["index"]
    height = sheet.max_row if sheet._cells else 0
    last_used = max((row for row, _ in sheet._cells), default=0)
    if type(index) is not int or not 1 <= index <= min(1048576, last_used + (kind == "row.add")):
        raise ValueError("Row index is out of bounds")
    _guard_rows(sheet, index)
    if kind == "row.del":
        _anchor(row_hash(sheet, index), op.get("hash"))
        removed = [cell_record(cell) for (row, _), cell in sorted(sheet._cells.items())
                   if row == index and cell.value is not None]
        if any(cell["formula"] is not None for cell in removed):
            raise ProtectedContentError(f"Row {index} contains formulas")
        sheet.delete_rows(index)
        return {**change, "index": index, "before": removed}
    values = op["values"]
    if height >= 1048576 or not isinstance(values, list) or not 1 <= len(values) <= 16384:
        raise ValueError("Row values must be a nonempty JSON array within Excel bounds")
    for value in values:
        _validate_value(value)
        if _formula(value):
            raise ProtectedContentError("Use cell.set with allow_formula to write formulas")
    sheet.insert_rows(index)
    for column, value in enumerate(values, 1):
        sheet.cell(index, column).value = value
    return {**change, "index": index, "values": values}


def _csv_value(text, infer_types):
    if not text or not infer_types:
        return text or None
    if re.fullmatch(r"[+-]?(?:0|[1-9][0-9]*)", text):
        if len(text.lstrip("+-")) <= 16:
            number = int(text)
            if abs(number) < 2**53:
                return number
    elif re.fullmatch(r"[+-]?(?:(?:0|[1-9][0-9]*)(?:[.][0-9]*)?|[.][0-9]+)(?:[eE][+-]?[0-9]+)?", text):
        number = float(text)
        if math.isfinite(number):
            return number
    return text


def _csv_column_map(csv_header, existing):
    destinations = {}
    for column, name in enumerate(existing, 1):
        if name:
            destinations.setdefault(name, []).append(column)
    mapping = {}
    used = set()
    for offset, name in enumerate(csv_header):
        columns = destinations.get(name, [])
        if not columns:
            continue
        if len(columns) != 1 or columns[0] in used:
            raise ConflictError(f"Ambiguous CSV column header: {name!r}")
        mapping[offset] = columns[0]
        used.add(columns[0])
    if not mapping:
        raise ConflictError("No CSV headers match worksheet row 1")
    return mapping, used


def import_csv(book, sheet, path, replace_body, header, *, match_columns=False, infer_types=True):
    worksheet = book[sheet]
    with Path(path).open(encoding="utf-8-sig", newline="") as stream:
        rows = list(csv.reader(stream, strict=True))
    if not rows or not rows[0] or max(map(len, rows)) > 16384:
        raise ValueError("CSV is empty or outside Excel column bounds")
    populated = {key: cell for key, cell in worksheet._cells.items() if cell.value is not None}
    height = max((row for row, _ in populated), default=0)
    width = max((col for row, col in populated if row == 1), default=0)
    existing = [str(populated[1, col].value) if (1, col) in populated else "" for col in range(1, width + 1)]
    if match_columns:
        mapping, matched_columns = _csv_column_map(rows[0], existing)
        if any(len(values) > len(rows[0]) for values in rows[1:]):
            raise ValueError("CSV row has more fields than its header")
        rows = rows[1:]
    else:
        matches = bool(existing) and rows[0] == existing
        if header == "match" and not matches:
            raise ConflictError("CSV header does not match worksheet row 1")
        if header == "skip" or header == "match" or header == "auto" and matches:
            rows = rows[1:]
    start = height + 1
    if replace_body:
        start = 2 if height else 1
        targets = [cell for (row, col), cell in populated.items()
                   if row >= 2 and (not match_columns or col in matched_columns)]
        for cell in targets:
            _protect(cell)
    else:
        targets = []
    if start + len(rows) - 1 > 1048576:
        raise ValueError("CSV exceeds Excel row bounds")
    writes = []
    for index, values in enumerate(rows, start):
        fields = ((column, values[offset]) for offset, column in mapping.items()
                  if offset < len(values)) if match_columns else enumerate(values, 1)
        for column, field in fields:
            value = _csv_value(field, infer_types)
            _validate_value(value)
            cell = worksheet.cell(index, column)
            _protect(cell)
            writes.append((cell, value))
    for cell in targets:
        cell.value = None
    for cell, value in writes:
        if isinstance(value, str):
            _literal_text(cell, value)
        else:
            cell.value = value
    return {"op": "import-csv", "sheet": sheet, "rows_imported": len(rows), "start_row": start, "replaced_body": replace_body}


def export_csv(book, sheet, path):
    worksheet = book[sheet]
    max_row = worksheet.max_row if worksheet._cells else 0
    target = Path(path).resolve()
    with target.open("x", encoding="utf-8-sig", newline="") as stream:
        if max_row:
            csv.writer(stream).writerows(worksheet.values)
    return {"op": "export-csv", "sheet": sheet, "rows_exported": max_row, "path": str(target),
            "csv_hash": hashlib.sha256(target.read_bytes()).hexdigest()}
