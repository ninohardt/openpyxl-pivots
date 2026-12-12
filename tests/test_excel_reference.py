"""Compare every catalogue PivotTable with what desktop Excel made of it.

``fixtures/excel_reference.json`` is recorded by ``excel_oracle.py`` from a
real Excel: for each case in ``cases.py`` it holds the cells Excel showed after
refreshing the PivotTable and the definition Excel saved for it. These tests
need neither Windows nor Excel; they fail when the package starts to write
something Excel would change on refresh.
"""
from datetime import date, datetime
from io import BytesIO
import json
from pathlib import Path
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries
from openpyxl.utils.datetime import to_excel

from cases import CASES, build_case
from excel_oracle import pivot_structure, same_value

FIXTURE = Path(__file__).parent / "fixtures" / "excel_reference.json"
REFERENCE = json.loads(FIXTURE.read_text(encoding="utf8"))["cases"]


def cell_value(value):
    """A worksheet value the way Excel's ``Range.Value2`` reports it."""
    if isinstance(value, bool) or value is None or isinstance(value, str):
        return value
    if isinstance(value, (date, datetime)):
        return float(to_excel(value))
    return float(value)


def read_grid(worksheet, reference):
    min_col, min_row, max_col, max_row = range_boundaries(reference.replace("$", ""))
    return [
        [cell_value(worksheet.cell(row, column).value) for column in range(min_col, max_col + 1)]
        for row in range(min_row, max_row + 1)
    ]


def saved(workbook):
    stream = BytesIO()
    workbook.save(stream)
    stream.seek(0)
    return stream


class ExcelReferenceTests(unittest.TestCase):
    maxDiff = None

    def assert_grid(self, grid, expected, name):
        self.assertEqual(len(grid), len(expected), name)
        for number, (ours, theirs) in enumerate(zip(grid, expected)):
            self.assertEqual(len(ours), len(theirs), f"{name} row {number}")
            for column, (left, right) in enumerate(zip(ours, theirs)):
                if not same_value(left, right):
                    self.fail(
                        f"{name}: row {number}, column {column}: wrote {left!r}, Excel shows {right!r}\n"
                        f"   ours  {ours}\n   excel {theirs}"
                    )

    def test_fixture_covers_exactly_the_catalogue(self):
        self.assertEqual(sorted(REFERENCE), sorted(case["name"] for case in CASES))

    def test_cells_match_excel_after_refresh(self):
        for case in CASES:
            with self.subTest(case=case["name"]):
                _, worksheet, _ = build_case(case)
                expected = REFERENCE[case["name"]]
                self.assert_grid(read_grid(worksheet, expected["range"]), expected["grid"], case["name"])

    def test_nothing_is_written_outside_the_report(self):
        for case in CASES:
            with self.subTest(case=case["name"]):
                _, worksheet, _ = build_case(case)
                min_col, min_row, max_col, max_row = range_boundaries(
                    REFERENCE[case["name"]]["range"].replace("$", "")
                )
                outside = [
                    cell.coordinate
                    for row in worksheet.iter_rows()
                    for cell in row
                    if cell.value is not None
                    and not (min_row <= cell.row <= max_row and min_col <= cell.column <= max_col)
                ]
                self.assertEqual(outside, [])

    def test_definition_matches_the_one_excel_saves(self):
        for case in CASES:
            with self.subTest(case=case["name"]):
                workbook, _, _ = build_case(case)
                with ZipFile(saved(workbook)) as archive:
                    root = ET.fromstring(archive.read("xl/pivotTables/pivotTable1.xml"))
                # JSON turned the tuples-as-lists of the recording into lists.
                ours = json.loads(json.dumps(pivot_structure(root)))
                expected = REFERENCE[case["name"]]["structure"]
                for key in expected:
                    self.assertEqual(ours[key], expected[key], f"{case['name']}: {key}")

    def test_reports_survive_an_openpyxl_round_trip(self):
        for case in CASES:
            with self.subTest(case=case["name"]):
                workbook, _, _ = build_case(case)
                first = saved(workbook)
                with ZipFile(first) as archive:
                    before = ET.fromstring(archive.read("xl/pivotTables/pivotTable1.xml"))
                first.seek(0)
                loaded = load_workbook(first)
                worksheet = loaded["Pivot"]
                self.assertEqual(len(worksheet._pivots), 1)
                expected = REFERENCE[case["name"]]
                self.assert_grid(read_grid(worksheet, expected["range"]), expected["grid"], case["name"])
                with ZipFile(saved(loaded)) as archive:
                    after = ET.fromstring(archive.read("xl/pivotTables/pivotTable1.xml"))
                    self.assertIn("xl/pivotCache/pivotCacheRecords1.xml", archive.namelist())
                self.assertEqual(pivot_structure(after), pivot_structure(before))


if __name__ == "__main__":
    unittest.main()
