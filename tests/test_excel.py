"""Opt-in check against a real desktop Excel. Never runs in ordinary CI.

Set ``OPENPYXL_PIVOTS_EXCEL=1`` on Windows with desktop Excel and ``pywin32``
installed. Every catalogue case, plus a batch of random configurations, is
opened in a hidden Excel instance: the workbook must load without a repair,
refreshing the PivotTable must not change a single cell, and the definition
Excel saves must describe the same report (see ``excel_oracle.py``).
"""
import os
import random
import sys
import unittest

from openpyxl_pivots import PivotBuildError

from cases import CASES, random_case
from excel_oracle import Excel, differences

FUZZ_CASES = int(os.environ.get("OPENPYXL_PIVOTS_EXCEL_FUZZ", "25"))
FUZZ_SEED = int(os.environ.get("OPENPYXL_PIVOTS_EXCEL_SEED", "0"))


@unittest.skipUnless(sys.platform == "win32" and os.environ.get("OPENPYXL_PIVOTS_EXCEL") == "1",
                     "requires Windows desktop Excel and OPENPYXL_PIVOTS_EXCEL=1")
class ExcelTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.excel = Excel()
        cls.excel.__enter__()
        print(f"Desktop Excel {cls.excel.version}")

    @classmethod
    def tearDownClass(cls):
        cls.excel.__exit__(None, None, None)

    def test_catalogue_matches_excel(self):
        for case in CASES:
            with self.subTest(case=case["name"]):
                self.assertEqual(differences(self.excel.examine(case)), [])

    def test_random_configurations_match_excel(self):
        rng = random.Random(FUZZ_SEED)
        for number in range(FUZZ_CASES):
            case = random_case(rng, number)
            with self.subTest(case=case["name"], options=case["options"]):
                try:
                    result = self.excel.examine(case)
                except PivotBuildError:
                    continue  # e.g. random filters that leave no record
                self.assertEqual(differences(result), [])


if __name__ == "__main__":
    unittest.main()
