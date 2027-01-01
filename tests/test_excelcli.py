"""Regression tests for CLI behavior with synthetic workbooks only."""

import csv
import hashlib
import json
import os
import subprocess
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from excelcli._xlsx import save
from excelcli.patch_xlsx import ConflictError, atomic_save


class ExcelCLITest(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory(dir=ROOT)
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)
        self.file = self.directory / "sample.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.title = "Sales"
        sheet.append(["Name", "Units", "Total"])
        sheet.append(["Tea", 3, "=B2*2"])
        sheet.append(["Coffee", 4])
        sheet["D2"] = "Group"
        sheet.merge_cells("D2:E2")
        validation = DataValidation(type="whole", operator="greaterThan", formula1="0")
        sheet.add_data_validation(validation)
        validation.add("B2")
        other = book.create_sheet("Incoming")
        other.append(["Name", "Units"])
        other.append(["Old", 1])
        other["D2"] = "#DIV/0!"
        save(book, self.file)
        book.close()

    def cli(self, *args, expected=0, as_json=True):
        env = dict(os.environ, PYTHONPATH=str(ROOT / "src"), PYTHONUTF8="1")
        cmd = [sys.executable, "-B", "-W", "error", "-m", "excelcli", *map(str, args)]
        if as_json:
            cmd.append("--json")
        result = subprocess.run(cmd, capture_output=True, encoding="utf-8", env=env, cwd=ROOT, timeout=30)
        self.assertEqual(result.returncode, expected, result.stdout + result.stderr)
        self.assertEqual(result.stderr, "")
        return json.loads(result.stdout) if as_json else result.stdout

    def cell(self, action, address, *args, **kwargs):
        return self.cli("cell", action, self.file, "--sheet", "Sales", address, *args, **kwargs)

    def assert_workbook_hash(self, result):
        self.assertEqual(result["workbook_hash"], hashlib.sha256(self.file.read_bytes()).hexdigest())

    def test_outline_read_search(self):
        sales = self.cli("outline", self.file)["sheets"][0]
        self.assertEqual(sales["headers"][:3], ["Name", "Units", "Total"])
        self.assertEqual(sales["merged_ranges"], ["D2:E2"])
        self.assertEqual(sales["data_validations"][0]["sqref"], "B2")
        self.assertRegex(sales["row_hashes"]["2"], r"^[0-9a-f]{8}$")
        self.assertRegex(sales["cell_hashes"]["C2"], r"^[0-9a-f]{8}$")
        table = self.cli("read", self.file, "--sheet", "Sales", "--range", "A2:C2", "--formulas", as_json=False)
        self.assertIn("| 2 | Tea | 3 | =B2*2 |", table)
        row = self.cli("read", self.file, "--sheet", "Sales", "--range", "A2:C2")["rows"][0]
        self.assertEqual(row["cells"][1]["value"], 3)
        self.assertEqual(row["hash"], sales["row_hashes"]["2"])
        self.assertEqual(row["cells"][2]["hash"], sales["cell_hashes"]["C2"])
        self.assertIsNone(row["cells"][2]["formula"])
        formula_row = self.cli("read", self.file, "--sheet", "Sales", "--formulas")["rows"][1]
        self.assertEqual(formula_row["cells"][2]["formula"], "=B2*2")
        self.assertEqual(self.cli("search", self.file, "b2*2")["matches"][0]["cell"], "C2")
        self.assertEqual(self.cli("search", self.file, "OLD")["matches"][0]["sheet"], "Incoming")

    def test_cell_and_protection(self):
        anchor = self.cell("get", "B2")["hash"]
        self.assert_workbook_hash(self.cell("set", "B2", "9", "--hash", anchor))
        snapshot = self.file.read_bytes()
        self.assertEqual(self.cell("get", "B2")["value"], 9)
        self.cell("set", "B2", "8", "--hash", anchor, expected=2)
        self.cell("set", "C2", "7", expected=3)
        self.cell("set", "E2", "7", "--allow-formula", expected=3)
        self.cell("set", "B2", "=4", expected=3)
        self.cli("row", "del", self.file, "--sheet", "Sales", 2, expected=3)
        self.assertEqual(self.file.read_bytes(), snapshot)
        self.cell("set", "C2", "=B2*3", "--allow-formula")
        self.assertEqual(self.cell("get", "C2")["formula"], "=B2*3")

    def test_returned_cell_hash_survives_reload(self):
        written = self.cell("set", "B2", "1.0")
        self.assertEqual(written["after"], self.cell("get", "B2"))
        self.cell("set", "B2", "2", "--hash", written["after"]["hash"])

    def test_rows_and_sheets(self):
        values = self.directory / "values.json"
        values.write_text(json.dumps(['Quoted "value"', 5]), encoding="utf-8")
        self.assert_workbook_hash(self.cli("row", "add", self.file, "--sheet", "Sales", 3, "--values-file", values))
        self.assertEqual(self.cell("get", "A3")["value"], 'Quoted "value"')
        self.assertEqual(self.cell("get", "A4")["value"], "Coffee")
        row_hash = self.cli("outline", self.file)["sheets"][0]["row_hashes"]["3"]
        self.assert_workbook_hash(self.cli("row", "del", self.file, "--sheet", "Sales", 3, "--hash", row_hash))
        self.assertEqual(self.cell("get", "A3")["value"], "Coffee")
        self.cli("row", "add", self.file, "--sheet", "Sales", 4, "--values", '["Cocoa",2]')
        self.assert_workbook_hash(self.cli("sheet", "add", self.file, "Notes"))
        self.assert_workbook_hash(self.cli("sheet", "rename", self.file, "Notes", "notes"))
        self.assertEqual(self.cli("outline", self.file)["sheets"][-1]["name"], "notes")

    def test_csv(self):
        source = self.directory / "in.csv"
        source.write_text("Wrong,Units\nTea,12\n", encoding="utf-8")
        args = ("import-csv", self.file, source, "--sheet", "Incoming", "--header", "match", "--replace-body")
        snapshot = self.file.read_bytes()
        self.cli(*args, expected=2)
        self.assertEqual(self.file.read_bytes(), snapshot)
        source.write_text("Name,Units\nTea,12\n=1+1,3\n", encoding="utf-8")
        self.assert_workbook_hash(self.cli(*args))
        target = self.directory / "out.csv"
        exported = self.cli("export-csv", self.file, target, "--sheet", "Incoming")
        self.assertEqual(exported["csv_hash"], hashlib.sha256(target.read_bytes()).hexdigest())
        with target.open(encoding="utf-8-sig", newline="") as stream:
            self.assertEqual([row[:2] for row in csv.reader(stream)], [["Name", "Units"], ["Tea", "12"], ["=1+1", "3"]])
        literal = self.cli("cell", "get", self.file, "--sheet", "Incoming", "A3")
        self.assertIsNone(literal["formula"])
        self.assertEqual(literal["value"], "=1+1")

    def test_csv_match_appends_without_overwriting(self):
        source = self.directory / "append.csv"
        source.write_text("Name,Units\n#REF!,2\n", encoding="utf-8")
        result = self.cli("import-csv", self.file, source, "--sheet", "Incoming", "--header", "match")
        self.assertEqual(result["start_row"], 3)
        self.assertEqual(self.cli("cell", "get", self.file, "--sheet", "Incoming", "A2")["value"], "Old")
        issues = self.cli("style", "check", self.file)["issues"]
        self.assertFalse(any(issue.get("cell") == "A3" and issue["code"] == "cell_error" for issue in issues))

    def test_csv_match_columns_replaces_only_matched_body(self):
        book = Workbook()
        sheet = book.active
        sheet.append(["ID", "Count", "Result", "Voltage", "Unit", "Note"])
        sheet.append(["old", 2, "=B2*D2", 1, "V", "old"])
        sheet.append(["stale", 3, "=B3*D3", 4, "V", "stale"])
        save(book, self.file)
        book.close()
        source = self.directory / "measurements.csv"
        source.write_text("Voltage,Note,ID,Unit,Count\n20.4,=1+1,001,V,120\n", encoding="utf-8")
        args = ("import-csv", self.file, source, "--sheet", "Sheet", "--match-columns", "--replace-body")
        self.assert_workbook_hash(self.cli(*args))

        def read_cells(area):
            rows = self.cli("read", self.file, "--sheet", "Sheet", "--range", area, "--formulas")["rows"]
            return [row["cells"] for row in rows]

        first, second, third = read_cells("A1:F3")
        self.assertEqual([cell["value"] for cell in first], ["ID", "Count", "Result", "Voltage", "Unit", "Note"])
        self.assertEqual([second[i]["value"] for i in (0, 1, 3, 4, 5)], ["001", 120, 20.4, "V", "=1+1"])
        self.assertIs(type(second[1]["value"]), int)
        self.assertIs(type(second[3]["value"]), float)
        self.assertIsNone(second[5]["formula"])
        self.assertEqual(second[2]["formula"], "=B2*D2")
        self.assertEqual(third[2]["formula"], "=B3*D3")
        self.assertTrue(all(third[i]["value"] is None for i in (0, 1, 3, 4, 5)))

        self.cli(*args, "--no-infer-types")
        second = read_cells("A2:F2")[0]
        self.assertEqual([second[i]["value"] for i in (0, 1, 3)], ["001", "120", "20.4"])

        snapshot = self.file.read_bytes()
        for csv_text, code in (("Unknown\n1\n", 2), ("ID,ID\n1,2\n", 2), ("Result\n1\n", 3)):
            with self.subTest(csv_text=csv_text):
                source.write_text(csv_text, encoding="utf-8")
                self.cli(*args, expected=code)
                self.assertEqual(self.file.read_bytes(), snapshot)

    def test_preview_diff_and_style(self):
        before = self.directory / "before.xlsx"
        before.write_bytes(self.file.read_bytes())
        ops = self.directory / "ops.json"
        ops.write_text(json.dumps([
            {"op": "cell.set", "sheet": "Sales", "cell": "B2", "value": 10},
            {"op": "cell.set", "sheet": "Sales", "cell": "C2", "value": "=#REF!", "allow_formula": True},
        ]), encoding="utf-8")
        args = ("patch", self.file, "--ops", ops)
        preview = self.cli(*args)
        self.assert_workbook_hash(preview)
        self.assertEqual(before.read_bytes(), self.file.read_bytes())
        token = preview["preview_token"]
        self.assertEqual(len(preview["changes"]), 2)
        self.cli("patch", before, "--ops", ops, "--apply", token, expected=2)
        self.assert_workbook_hash(self.cli(*args, "--apply", token))
        self.cli(*args, "--apply", token, expected=2)
        diff = self.cli("diff", before, self.file)
        changes = diff["sheets"][0]["changes"]
        self.assertTrue(any(change["type"] == "value_change" and change["after"] == 10 for change in changes))
        self.assertTrue(any(change["type"] == "formula_change" and "#REF!" in change["after"] for change in changes))
        issues = self.cli("style", "check", self.file)["issues"]
        self.assertTrue({"cell_error", "formula_invalid_reference", "formula_cache_empty"}
                        <= {entry["code"] for entry in issues})

    def test_full_workbook_hash_and_version(self):
        self.assertRegex(hashlib.sha256(self.file.read_bytes()).hexdigest(), r"^[0-9a-f]{64}$")
        self.assertEqual(self.cli("--version"), {"version": "0.3.0"})
        self.assertEqual(self.cli("--version", as_json=False).strip(), "excelcli 0.3.0")
        self.assertEqual(self.cli("read", self.file, expected=1)["code"], 1)

    def test_invalid_operation_is_structured(self):
        ops = self.directory / "invalid.json"
        ops.write_text('[{"op": []}]', encoding="utf-8")
        result = self.cli("patch", self.file, "--ops", ops, expected=1)
        self.assertEqual(result["code"], 1)
        self.assertIn("Unknown operation", result["error"])


class AtomicSaveTest(unittest.TestCase):
    def test_stale_hash_leaves_existing_workbook_unchanged(self):
        with TemporaryDirectory(dir=ROOT) as directory:
            path = Path(directory) / "sample.xlsx"
            original = b"owner content"
            path.write_bytes(original)
            book = Workbook()
            with self.assertRaises(ConflictError):
                atomic_save(book, path, expected="0" * 64)
            self.assertEqual(path.read_bytes(), original)
            self.assertEqual(list(Path(directory).iterdir()), [path])


if __name__ == "__main__":
    unittest.main()
