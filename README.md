# ExcelCLI v0.3.0

Inspect, compare, and edit local XLSX workbooks without Microsoft Excel.

## Install

Run pip install . with Python 3.10 or later. On Windows, excelcli.cmd can run directly from a checkout with openpyxl installed. It uses EXCELCLI_PYTHON, then a checkout-local .excelcli.local.cmd, then python on PATH. The optional com extra installs pywin32 on Windows; this release does not automate Excel.

## Commands

~~~text
excelcli outline FILE
excelcli read FILE --sheet NAME [--range A1:F20] [--formulas]
excelcli search FILE QUERY
excelcli cell get FILE --sheet NAME CELL
excelcli cell set FILE --sheet NAME CELL VALUE [--hash HASH] [--allow-formula]
excelcli row add FILE --sheet NAME INDEX (--values JSON | --values-file PATH)
excelcli row del FILE --sheet NAME INDEX [--hash HASH]
excelcli sheet add FILE NAME
excelcli sheet rename FILE OLD NEW
excelcli import-csv FILE CSV --sheet NAME [--replace-body] [--match-columns | --header auto|match|skip|keep] [--infer-types | --no-infer-types]
excelcli export-csv FILE CSV --sheet NAME
excelcli patch FILE --ops OPS_JSON [--apply TOKEN]
excelcli diff BEFORE AFTER
excelcli style check FILE
~~~

Use --json for structured results and errors, and --version to identify the release. Excel row indices start at 1. Cell values parse as JSON scalars when possible and otherwise as plain text; use null to clear. Prefer --values-file on Windows to avoid shell quoting problems.

## Preview and apply

Place a JSON array in ops.json:

~~~json
[{"op":"cell.set","sheet":"Orders","cell":"B2","value":42}]
~~~

Operations: cell.set (sheet, cell, value; optional hash and allow_formula), row.add (sheet, index, values), row.del (sheet, index; optional hash), sheet.add (name), and sheet.rename (sheet, name). Operations execute in order. Later addresses refer to the workbook as changed by earlier operations.

~~~text
excelcli patch report.xlsx --ops ops.json --json
excelcli patch report.xlsx --ops ops.json --apply TOKEN --json
~~~

Review changes before using the returned preview_token. It binds the resolved workbook path, complete file digest, and operation content. Changed inputs require a new preview. Workbook saves replace the original atomically after serialization and a snapshot check. Avoid concurrent editing of the same workbook.

Exit codes: **0** success, **1** input or operation error, **2** stale hash, preview token or CSV header conflict, **3** protected content. With `--json`, failures return an object with `error` and `code`.

Workbook edits return `workbook_hash` (the full SHA-256 of the saved XLSX). A patch preview reports the source file's hash instead. CSV export creates a new file without overwriting an existing one and returns `csv_hash`. These file digests are not `--hash` arguments: use the eight-digit cell or row hash from inspection output. Even in cached-value reads, those hashes refer to the underlying workbook content, including formulas. Read back the target after a write.

CSV import appends by default. With `--replace-body`, it keeps row 1 on a populated sheet and replaces the body. In positional mode, `--header match` requires the first CSV record to match worksheet row 1 and skips it; `auto` skips it only on a match, `skip` skips it unconditionally, and `keep` imports it as data.

Use `--match-columns` to consume the first CSV record as headers instead of using `--header`. Names match worksheet row 1 exactly, regardless of column order. Unmatched CSV columns are ignored; no matches or ambiguous matches cause an error. With `--replace-body`, only matched columns are cleared below row 1. Omitted columns, including formula columns, remain in place. Formula protection still applies in matched columns.

Numeric inference is on by default: `120` and `20.4` become numbers, while `001` remains text. Use `--no-infer-types` to keep all nonempty fields as text. CSV text is never imported as a formula or an Excel error cell.

ExcelCLI does not calculate formulas. By default read shows stored cached values; use --formulas for expressions. Saving with openpyxl can clear caches and does not guarantee round-trip preservation of advanced Excel features. Work on a copy for important workbooks and verify affected references after structural edits.

## Tests

~~~text
python -B -W error -m unittest discover -s tests -v
~~~

MIT licensed.
