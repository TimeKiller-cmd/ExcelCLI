"""Compare values and formulas, aligning uniquely named columns."""

from collections import Counter

from .ir import cell_record


def _index(sheet):
    if sheet is None:
        return {}
    cells = {key: cell for key, cell in sheet._cells.items() if cell.value is not None}
    headers = {col: cell.value for (row, col), cell in cells.items()
               if row == 1 and cell.data_type != "f" and isinstance(cell.value, str) and cell.value.strip()}
    counts = Counter(headers.values())
    return {(row, ("header", headers[col]) if col in headers and counts[headers[col]] == 1
             else ("column", col)): cell for (row, col), cell in cells.items()}


def compare(before, after):
    sheets = []
    old_sheets = {sheet.title: sheet for sheet in before.worksheets}
    new_sheets = {sheet.title: sheet for sheet in after.worksheets}
    for name in dict.fromkeys([*old_sheets, *new_sheets]):
        old, new = _index(old_sheets.get(name)), _index(new_sheets.get(name))
        changes = []
        for key in sorted(old.keys() | new.keys()):
            left = cell_record(old[key]) if key in old else None
            right = cell_record(new[key]) if key in new else None
            for field in ("value", "formula"):
                prior = left[field] if left else None
                current = right[field] if right else None
                if type(prior) is not type(current) or prior != current:
                    changes.append({"type": f"{field}_change", "before": prior, "after": current,
                                    "before_cell": old[key].coordinate if left else None,
                                    "after_cell": new[key].coordinate if right else None})
        moves = [{"header": key[1][1], "before": old[key].coordinate, "after": new[key].coordinate}
                 for key in sorted(old.keys() & new.keys()) if key[0] == 1 and key[1][0] == "header"
                 and old[key].column != new[key].column]
        if changes or moves or name not in old_sheets or name not in new_sheets:
            status = "removed" if name not in new_sheets else "added" if name not in old_sheets else "changed"
            sheets.append({"sheet": name, "status": status, "changes": changes, "column_moves": moves})
    order = {"before": list(old_sheets), "after": list(new_sheets)}
    return {"identical": not sheets and order["before"] == order["after"], "sheet_order": order, "sheets": sheets}
