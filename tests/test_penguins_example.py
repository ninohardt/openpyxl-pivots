"""The worked example in docs/penguins.md: the reports agree with pandas.

``examples/penguins.py`` builds six PivotTables over the Palmer Penguins
data, and ``examples/penguins_pandas.py`` computes the same reports with
pandas.  Desktop Excel was checked separately (``examples/penguins_excel.py``):
refreshing each PivotTable leaves every cell as this package wrote it.
"""
import contextlib
import io
import math
import runpy
import sys
import unittest
from pathlib import Path

from openpyxl import load_workbook

from test_docs import scratch_directory

EXAMPLES = Path(__file__).resolve().parent.parent / "examples"

# Excel leaves a count blank where no penguin exists; pandas.crosstab says 0.
EMPTY_COUNTS = {"Sex", "Flippers"}


@contextlib.contextmanager
def examples_on_path():
    sys.path.insert(0, str(EXAMPLES))
    try:
        yield
    finally:
        sys.path.remove(str(EXAMPLES))
        for name in ("penguins", "penguins_pandas"):
            sys.modules.pop(name, None)


def report_cells(sheet):
    """``{(row label, column label): value}`` for the body of the report."""
    location = sheet._pivots[0].location
    rows = list(sheet.iter_rows(values_only=True))
    header = rows[location.firstHeaderRow]
    return {
        (str(row[0]), str(header[column])): row[column]
        for row in rows[location.firstDataRow:]
        for column in range(location.firstDataCol, len(header))
    }


def frame_cells(frame):
    return {
        (str(label), str(column)): value
        for label, row in frame.iterrows()
        for column, value in row.items()
    }


@unittest.skipUnless((EXAMPLES / "penguins.py").exists(), "the examples are not part of this installation")
class PenguinsExampleTests(unittest.TestCase):
    def test_script_writes_the_workbook(self):
        with examples_on_path(), scratch_directory() as directory, contextlib.redirect_stdout(io.StringIO()):
            runpy.run_path(str(EXAMPLES / "penguins.py"), run_name="__main__")
            workbook = load_workbook(directory / "penguins-pivots.xlsx")
        self.assertEqual(workbook.sheetnames, ["Data", "Body mass", "Bill length", "Sex", "Islands", "Flippers", "Years"])
        self.assertEqual(workbook["Data"].max_row, 345)
        self.assertEqual([len(sheet._pivots) for sheet in workbook], [0, 1, 1, 1, 1, 1, 1])

    def test_reports_as_excel_shows_them(self):
        with examples_on_path():
            from penguins import build_workbook

            workbook = build_workbook()
        mass = report_cells(workbook["Body mass"])
        self.assertAlmostEqual(mass[("Grand Total", "Grand Total")], 4201.754385964912)
        self.assertIsNone(mass[("Gentoo", "Dream")])  # no Gentoo live on Dream
        sex = report_cells(workbook["Sex"])
        self.assertEqual(sex[("Grand Total", "(blank)")], 11)
        self.assertEqual(sex[("Grand Total", "Grand Total")], 344)
        self.assertIsNone(sex[("Chinstrap", "(blank)")])
        bills = report_cells(workbook["Bill length"])
        self.assertEqual(bills[("Grand Total", "Measured")], 342)  # two were not measured
        self.assertAlmostEqual(bills[("Adelie", "Std dev")], 2.6634048483686197)
        islands = report_cells(workbook["Islands"])
        self.assertEqual(islands[("Torgersen", "Adelie")], 1.0)
        self.assertEqual(islands[("Torgersen", "Gentoo")], 0.0)  # a percentage is never blank
        flippers = report_cells(workbook["Flippers"])
        self.assertEqual(flippers[("<170 or (blank)", "Grand Total")], 2)  # never measured
        self.assertEqual(flippers[("230-239", "Gentoo")], 8)
        years = report_cells(workbook["Years"])
        self.assertEqual(years[("Grand Total", "Grand Total")], 1437000)

    def test_reports_match_pandas(self):
        try:
            import pandas  # noqa: F401
        except ImportError:
            self.skipTest("pandas is not installed")
        with examples_on_path():
            from penguins import build_workbook
            from penguins_pandas import REPORTS, load

            workbook = build_workbook()
            data = load()
            for title, report in REPORTS.items():
                with self.subTest(report=title):
                    ours = report_cells(workbook[title])
                    theirs = frame_cells(report(data))
                    self.assertEqual(set(ours), set(theirs))
                    for key, value in ours.items():
                        expected = theirs[key]
                        if value is None:
                            if title in EMPTY_COUNTS:
                                self.assertEqual(expected, 0, key)
                            else:
                                self.assertTrue(math.isnan(expected), key)
                        else:
                            self.assertTrue(math.isclose(value, expected, rel_tol=1e-12), (key, value, expected))


    def test_pandas_output_printed_in_the_docs(self):
        page = EXAMPLES.parent / "docs" / "penguins.md"
        if not page.exists():
            self.skipTest("the docs are not part of this installation")
        try:
            import pandas  # noqa: F401
        except ImportError:
            self.skipTest("pandas is not installed")
        text = page.read_text(encoding="utf-8")
        with examples_on_path():
            from penguins_pandas import bill_length, body_mass, load, sex

            data = load()
            printed = {
                "Body mass": body_mass(data).round(0),
                "Bill length": bill_length(data).round(2),
                "Sex": sex(data),
            }
        for title, table in printed.items():
            with self.subTest(report=title):
                # The page drops the trailing spaces pandas pads lines with.
                output = "\n".join(line.rstrip() for line in str(table).splitlines())
                self.assertIn(f"```text\n{output}\n```", text)


if __name__ == "__main__":
    unittest.main()
