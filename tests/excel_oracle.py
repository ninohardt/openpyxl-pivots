"""Ask desktop Excel what a generated PivotTable should look like.

Windows only; needs desktop Excel and ``pywin32``.  Each catalogue case is
saved with ``refresh_on_load=False`` so Excel first shows exactly the cells
this package wrote.  The oracle then

* checks the workbook opens without a repair,
* reads the report as written, refreshes the PivotTable, and reads it again,
* saves the workbook from Excel and extracts the PivotTable definition Excel
  wrote for the refreshed report.

Run ``python tests/excel_oracle.py --write`` to regenerate
``tests/fixtures/excel_reference.json`` after adding or changing cases.
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from cases import CASES, CASES_BY_NAME, build_case, random_case

NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
FIXTURE = Path(__file__).parent / "fixtures" / "excel_reference.json"

# COM returns cell errors as these integers.
_COM_ERRORS = {
    -2146826288: "#NULL!",
    -2146826281: "#DIV/0!",
    -2146826273: "#VALUE!",
    -2146826265: "#REF!",
    -2146826259: "#NAME?",
    -2146826252: "#NUM!",
    -2146826246: "#N/A",
}


def _cell(value):
    if isinstance(value, bool) or value is None or isinstance(value, str):
        return value
    if isinstance(value, int) and value in _COM_ERRORS:
        return _COM_ERRORS[value]
    return float(value)


def _grid(cell_range):
    values = cell_range.Value2
    if not isinstance(values, tuple):
        values = ((values,),)
    return [[_cell(value) for value in row] for row in values]


def pivot_structure(root):
    """The parts of a pivotTableDefinition that describe its shape."""

    def items(path):
        result = []
        for item in root.findall(path, NS):
            result.append({
                "t": item.get("t", "data"),
                "r": int(item.get("r", 0)),
                "i": int(item.get("i", 0)),
                "x": [int(x.get("v", 0)) for x in item.findall("x:x", NS)],
            })
        return result

    location = root.find("x:location", NS)
    fields = []
    for field in root.findall("x:pivotFields/x:pivotField", NS):
        if field.get("axis") is None:
            # Excel drops the members of fields that are not on an axis.
            fields.append(None)
            continue
        fields.append({
            "axis": field.get("axis"),
            "items": [
                ("default" if item.get("t") == "default" else int(item.get("x", 0)))
                for item in field.findall("x:items/x:item", NS)
            ],
            "hidden": [
                int(item.get("x", 0))
                for item in field.findall("x:items/x:item", NS)
                if item.get("h") in ("1", "true")
            ],
        })
    return {
        "location": {
            "ref": location.get("ref"),
            "firstHeaderRow": int(location.get("firstHeaderRow")),
            "firstDataRow": int(location.get("firstDataRow")),
            "firstDataCol": int(location.get("firstDataCol")),
            "rowPageCount": int(location.get("rowPageCount", 0)),
            "colPageCount": int(location.get("colPageCount", 0)),
        },
        "rowFields": [int(f.get("x")) for f in root.findall("x:rowFields/x:field", NS)],
        "colFields": [int(f.get("x")) for f in root.findall("x:colFields/x:field", NS)],
        "pageFields": [
            [int(f.get("fld")), None if f.get("item") is None else int(f.get("item"))]
            for f in root.findall("x:pageFields/x:pageField", NS)
        ],
        "dataFields": [
            [f.get("name"), int(f.get("fld")), f.get("subtotal", "sum"), f.get("showDataAs", "normal")]
            for f in root.findall("x:dataFields/x:dataField", NS)
        ],
        "rowItems": items("x:rowItems/x:i"),
        "colItems": items("x:colItems/x:i"),
        "pivotFields": fields,
    }


def read_structure(path):
    with ZipFile(path) as archive:
        names = [n for n in archive.namelist() if n.startswith("xl/pivotTables/pivotTable")]
        assert len(names) == 1, names
        structure = pivot_structure(ET.fromstring(archive.read(names[0])))
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        repaired = any(
            recovery.get("repairLoad") in ("1", "true")
            for recovery in workbook.findall("x:fileRecoveryPr", NS)
        )
    return structure, repaired


class Excel:
    """A private, hidden Excel instance that is always quit again."""

    def __enter__(self):
        import win32com.client

        self.app = win32com.client.DispatchEx("Excel.Application")
        self.app.Visible = False
        self.app.DisplayAlerts = False
        self.version = f"{self.app.Version} build {self.app.Build}"
        self._directory = TemporaryDirectory()
        self.directory = Path(self._directory.name)
        return self

    def __exit__(self, *exc_info):
        try:
            self.app.Quit()
        finally:
            self._directory.cleanup()

    def examine(self, case):
        """Open one generated workbook in Excel and report what Excel sees."""
        workbook, _, _ = build_case(case, refresh_on_load=False)
        generated = self.directory / f"{case['name']}.xlsx"
        saved = self.directory / f"{case['name']}-excel.xlsx"
        workbook.save(generated)
        ours, _ = read_structure(generated)
        try:
            book = self.app.Workbooks.Open(
                str(generated), UpdateLinks=0, ReadOnly=False, CorruptLoad=0, AddToMru=False
            )
        except Exception as exc:  # pywintypes.com_error: Excel refused the file
            return {"pivots": 0, "ours": ours, "open_error": str(exc)}
        try:
            pivots = book.Worksheets("Pivot").PivotTables()
            count = pivots.Count
            result = {"pivots": count, "ours": ours}
            if count != 1:
                return result
            pivot = pivots.Item(1)
            result["written"] = _grid(pivot.TableRange2)
            result["written_range"] = pivot.TableRange2.Address
            result["refreshed_ok"] = bool(pivot.RefreshTable())
            result["grid"] = _grid(pivot.TableRange2)
            result["range"] = pivot.TableRange2.Address
            result["table_range"] = pivot.TableRange1.Address
            book.SaveAs(str(saved), FileFormat=51)
        finally:
            book.Close(SaveChanges=False)
        result["excel"], result["repaired"] = read_structure(saved)
        return result


def same_value(left, right):
    if isinstance(left, float) and isinstance(right, float):
        return abs(left - right) <= 1e-9 * max(1.0, abs(left), abs(right))
    return left == right and type(left) is type(right)


def same_grid(left, right):
    return (
        len(left) == len(right)
        and all(len(a) == len(b) for a, b in zip(left, right))
        and all(same_value(a, b) for x, y in zip(left, right) for a, b in zip(x, y))
    )


def differences(result):
    """Human-readable mismatches between this package and Excel."""
    problems = []
    if "open_error" in result:
        return [f"Excel could not open the workbook: {result['open_error']}"]
    if result["pivots"] != 1:
        return [f"Excel found {result['pivots']} PivotTables (the file was probably repaired)"]
    if result["repaired"]:
        problems.append("Excel repaired the workbook")
    if not result["refreshed_ok"]:
        problems.append("RefreshTable() returned False")
    if result["written_range"] != result["range"]:
        problems.append(f"range {result['written_range']} became {result['range']} after refresh")
    if not same_grid(result["written"], result["grid"]):
        problems.append("cells changed on refresh")
        for ours, theirs in zip(result["written"], result["grid"]):
            marker = "  " if same_grid([ours], [theirs]) else "! "
            problems.append(f"   {marker}{ours}\n      {theirs}")
    for key, expected in result["excel"].items():
        if result["ours"][key] != expected:
            problems.append(f"{key}:\n      ours  {result['ours'][key]}\n      excel {expected}")
    return problems


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("names", nargs="*", help="case names (default: all)")
    parser.add_argument("--write", action="store_true", help="rewrite the reference fixture")
    parser.add_argument("--show", action="store_true", help="print Excel's refreshed grid")
    parser.add_argument("--fuzz", type=int, default=0, metavar="N",
                        help="check N random configurations instead of the catalogue")
    parser.add_argument("--seed", type=int, default=0, help="seed for --fuzz")
    arguments = parser.parse_args(argv)
    cases = [CASES_BY_NAME[name] for name in arguments.names] or CASES
    if arguments.fuzz:
        import random

        rng = random.Random(arguments.seed)
        cases = [random_case(rng, number) for number in range(arguments.fuzz)]
    reference = {}
    failures = 0
    with Excel() as excel:
        print(f"Desktop Excel {excel.version}")
        for case in cases:
            try:
                result = excel.examine(case)
            except Exception as exc:
                if not arguments.fuzz or type(exc).__name__ != "PivotBuildError":
                    raise
                # e.g. random filters that leave no record: not a layout bug.
                print(f"skip {case['name']}: {exc}")
                continue
            problems = differences(result)
            if problems and arguments.fuzz:
                problems.append(f"options: {case['options']!r}")
            print(("FAIL " if problems else "ok   ") + case["name"])
            for problem in problems:
                print("   " + problem)
            if arguments.show and "grid" in result:
                for row in result["grid"]:
                    print("     |", " | ".join("" if v is None else str(v) for v in row))
            failures += bool(problems)
            if not problems:
                reference[case["name"]] = {
                    "range": result["range"],
                    "grid": result["grid"],
                    "structure": result["excel"],
                }
    print(f"{len(cases) - failures}/{len(cases)} cases match Excel")
    if arguments.write:
        if failures or arguments.names or arguments.fuzz:
            print("fixture not written: run all cases and fix the mismatches first")
            return 1
        FIXTURE.parent.mkdir(exist_ok=True)
        document = {"excel": excel.version, "cases": reference}
        with open(FIXTURE, "w", encoding="utf8", newline="\n") as stream:
            stream.write(json.dumps(document, indent=1, sort_keys=True) + "\n")
        print(f"wrote {FIXTURE}")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
