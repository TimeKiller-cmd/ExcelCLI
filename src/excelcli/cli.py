"""Command-line interface and exit-code contract."""

import argparse
import hashlib
import json
import sys
from contextlib import ExitStack
from io import BytesIO
from pathlib import Path

from . import __version__, diff, ir, patch_xlsx as edits, preview, style_check


class Parser(argparse.ArgumentParser):
    json_errors = False

    def error(self, message):
        if self.json_errors:
            print(json.dumps({"error": message, "code": 1}, ensure_ascii=False))
        else:
            self.print_usage(sys.stderr)
            print(f"{self.prog}: {message}", file=sys.stderr)
        raise SystemExit(1)


def parser():
    root = Parser(prog="excelcli", description="Inspect and patch .xlsx workbooks")
    commands = root.add_subparsers(dest="command", required=True)

    def leaf(parent, name, sheet=False):
        command = parent.add_parser(name)
        command.add_argument("file", type=Path)
        if sheet:
            command.add_argument("--sheet", required=True)
        return command

    leaf(commands, "outline")
    read = leaf(commands, "read", True)
    read.add_argument("--range", dest="area")
    read.add_argument("--formulas", action="store_true")
    leaf(commands, "search").add_argument("query")
    cell = commands.add_parser("cell").add_subparsers(dest="action", required=True)
    leaf(cell, "get", True).add_argument("cell")
    set_cell = leaf(cell, "set", True)
    set_cell.add_argument("cell")
    set_cell.add_argument("value")
    set_cell.add_argument("--hash")
    set_cell.add_argument("--allow-formula", action="store_true")
    row = commands.add_parser("row").add_subparsers(dest="action", required=True)
    add = leaf(row, "add", True)
    add.add_argument("index", type=int)
    values = add.add_mutually_exclusive_group(required=True)
    values.add_argument("--values")
    values.add_argument("--values-file", type=Path)
    delete = leaf(row, "del", True)
    delete.add_argument("index", type=int)
    delete.add_argument("--hash")
    for name in ("import-csv", "export-csv"):
        csv_command = leaf(commands, name, True)
        csv_command.add_argument("csv", type=Path)
        if name == "import-csv":
            csv_command.add_argument("--replace-body", action="store_true")
            csv_command.add_argument("--header", choices=("auto", "match", "skip", "keep"), default="auto")
            csv_command.add_argument("--match-columns", action="store_true",
                                     help="Map CSV headers to worksheet row 1 instead of using --header")
            csv_command.add_argument("--infer-types", action=argparse.BooleanOptionalAction, default=True,
                                     help="Infer numeric CSV values (default: enabled)")
    sheet = commands.add_parser("sheet").add_subparsers(dest="action", required=True)
    leaf(sheet, "add").add_argument("name")
    rename = leaf(sheet, "rename")
    rename.add_argument("sheet")
    rename.add_argument("name")
    patch = leaf(commands, "patch")
    patch.add_argument("--ops", required=True, type=Path)
    patch.add_argument("--apply")
    leaf(commands, "diff").add_argument("after", type=Path)
    style = commands.add_parser("style").add_subparsers(dest="action", required=True)
    leaf(style, "check")
    return root


def run(args):
    command = args.command
    if args.file.suffix.lower() != ".xlsx":
        raise ValueError("Expected an .xlsx workbook")
    if command == "patch":
        return preview.patch(args.file, args.ops, args.apply)
    if command == "diff" and args.after.suffix.lower() != ".xlsx":
        raise ValueError("Expected an .xlsx workbook")
    with ExitStack() as stack:
        snapshot = args.file.read_bytes()

        def load(data, cached=False):
            stream = stack.enter_context(BytesIO(data))
            book = ir.open_book(stream, data_only=cached)
            stack.callback(book.close)
            return book

        book = load(snapshot)
        if command == "outline":
            result = ir.outline(book)
            return result
        if command == "read":
            source = book if args.formulas else load(snapshot, True)
            return ir.read(book, args.sheet, args.area, args.formulas, values_book=source)
        if command == "search":
            return ir.search(book, args.query)
        if command == "diff":
            return diff.compare(book, load(args.after.read_bytes()))
        if command == "style":
            return style_check.check(book, load(snapshot, True))
        if command in ("export-csv", "import-csv") and args.csv.exists() and args.file.samefile(args.csv):
            raise ValueError("CSV and workbook must be different files")
        if command == "export-csv":
            return edits.export_csv(book, args.sheet, args.csv)
        if command == "import-csv":
            result = edits.import_csv(book, args.sheet, args.csv, args.replace_body, args.header,
                                      match_columns=args.match_columns, infer_types=args.infer_types)
        elif command == "cell" and args.action == "get":
            return ir.cell_record(edits.get_cell(book[args.sheet], args.cell))
        else:
            op = {key: value for key, value in vars(args).items()
                  if key in {"sheet", "cell", "hash", "allow_formula", "index", "name"}
                  and value is not None}
            op["op"] = f"{command}.{args.action}"
            if command == "cell":
                try:
                    op["value"] = json.loads(args.value)
                except json.JSONDecodeError:
                    op["value"] = args.value
            if command == "row" and args.action == "add":
                raw = args.values_file.read_text(encoding="utf-8-sig") if args.values_file else args.values
                op["values"] = json.loads(raw)
            result = edits.edit(book, op)
        result["workbook_hash"] = edits.atomic_save(book, args.file, expected=hashlib.sha256(snapshot).hexdigest())
        return result


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if "--" in argv:
        separator = argv.index("--")
        options, tail = argv[:separator], argv[separator:]
    else:
        options, tail = argv, []
    as_json = "--json" in options
    if "--version" in options:
        print(json.dumps({"version": __version__}) if as_json else f"excelcli {__version__}")
        return 0
    command_parser = parser()
    Parser.json_errors = as_json
    try:
        args = command_parser.parse_args([arg for arg in options if arg != "--json"] + tail)
        result = run(args)
        if args.command == "read" and not as_json:
            print(ir.markdown(result))
        elif args.command == "outline" and not as_json:
            for sheet in result["sheets"]:
                print(f"{sheet['name']}: {sheet['rows']} rows × {sheet['columns']} columns")
                print("  Headers: " + ", ".join(str(header) for header in sheet["headers"]))
        elif args.command == "diff" and not as_json:
            print(json.dumps(result, ensure_ascii=False, indent=2))
        elif args.command == "style" and not as_json:
            print(json.dumps(result, ensure_ascii=False, indent=2))
        else:
            print(json.dumps(result, ensure_ascii=False, default=str, indent=2))
        return 0
    except edits.ConflictError as exc:
        code, message = 2, str(exc)
    except edits.ProtectedContentError as exc:
        code, message = 3, str(exc)
    except Exception as exc:
        code, message = 1, f"{type(exc).__name__}: {exc}"
    if as_json:
        print(json.dumps({"error": message, "code": code}, ensure_ascii=False))
    else:
        print(f"excelcli: {message}", file=sys.stderr)
    return code
