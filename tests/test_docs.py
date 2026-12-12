"""The README snippets and the example script must keep working."""
import contextlib
import os
from pathlib import Path
import re
import runpy
from tempfile import TemporaryDirectory
import unittest

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent


@contextlib.contextmanager
def scratch_directory():
    previous = os.getcwd()
    with TemporaryDirectory() as directory:
        os.chdir(directory)
        try:
            yield Path(directory)
        finally:
            os.chdir(previous)


class DocumentationTests(unittest.TestCase):
    def test_readme_snippets_run_in_order(self):
        readme = ROOT / "README.md"
        if not readme.exists():
            self.skipTest("README.md is not part of this installation")
        blocks = re.findall(r"```python\n(.*?)```", readme.read_text(encoding="utf8"), re.S)
        self.assertGreaterEqual(len(blocks), 3)
        with scratch_directory() as directory:
            scope = {}
            for block in blocks:
                exec(compile(block, "README.md", "exec"), scope)
            workbook = load_workbook(directory / "sales-pivot.xlsx")
        pivots = workbook["Pivot"]._pivots
        self.assertEqual(len(pivots), 1)  # saved before the later snippets ran
        self.assertEqual(pivots[0].name, "SalesPivot")
        self.assertEqual(workbook["Pivot"]["A1"].value, "Channel")
        self.assertEqual(len(scope["pivot_sheet"]._pivots), 3)

    def test_example_script(self):
        script = ROOT / "examples" / "create_sales_pivot.py"
        if not script.exists():
            self.skipTest("the examples are not part of this installation")
        with scratch_directory() as directory:
            runpy.run_path(str(script), run_name="__main__")
            workbook = load_workbook(directory / "sales-pivot.xlsx")
        self.assertEqual(
            {sheet.title: [pivot.name for pivot in sheet._pivots] for sheet in workbook},
            {"Data": [], "Overview": ["Overview"], "Timeline": ["Timeline"], "Shares": ["Shares"]},
        )
        self.assertEqual(workbook["Overview"]["A15"].value, "Grand Total")
        self.assertEqual(workbook["Overview"]["F15"].value, 1170.5)
        self.assertEqual(workbook["Timeline"]["C4"].value, "n/a")


if __name__ == "__main__":
    unittest.main()
