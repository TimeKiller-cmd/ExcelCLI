"""Report workbook diagnostics without calculating or editing formulas."""

import re

from .ir import cell_record


ERRORS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A"}
STRING_LITERAL = re.compile(r""""(?:[^"]|"")*"|'(?:[^']|'')*'""")


def check(book, cached):
    issues = []

    def report(code, severity, sheet, cell, **details):
        issues.append({"code": code, "severity": severity, "sheet": sheet,
                       "address": cell.coordinate, **details})

    for sheet in book.worksheets:
        active_columns = set()
        for _, cell in sorted(sheet._cells.items()):
            if cell.value is None:
                continue
            active_columns.add(cell.column)
            if cell.data_type == "e" or isinstance(cell.value, str) and cell.value in ERRORS:
                report("cell_error", "error", sheet.title, cell, value=cell.value)
            if cell.data_type != "f":
                continue
            formula = cell_record(cell)["formula"]
            if isinstance(formula, str) and "#REF!" in STRING_LITERAL.sub("", formula):
                report("formula_invalid_reference", "error", sheet.title, cell, formula=formula)
            stored = cached[sheet.title][cell.coordinate]
            if stored.data_type == "e":
                report("formula_error", "error", sheet.title, cell, value=stored.value)
            elif stored.value is None:
                report("formula_cache_empty", "warning", sheet.title, cell)
        for column in sorted(active_columns):
            header = sheet.cell(1, column)
            if header.value is None or isinstance(header.value, str) and not header.value.strip():
                if not any(header.coordinate in region and region.min_row == 1
                           and sheet.cell(1, region.min_col).value is not None for region in sheet.merged_cells.ranges):
                    report("empty_header", "warning", sheet.title, header)

    errors = sum(issue["severity"] == "error" for issue in issues)
    return {"ok": errors == 0, "summary": {"errors": errors, "warnings": len(issues) - errors}, "issues": issues}
