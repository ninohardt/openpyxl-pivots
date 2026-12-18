"""A worked example: PivotTables over the Palmer Penguins data.

The data are 344 penguins observed on three islands of the Palmer
Archipelago, Antarctica, from 2007 to 2009 (Horst, Hill and Gorman, 2020,
https://allisonhorst.github.io/palmerpenguins/, released under CC0).  Missing
measurements are written as empty cells, as they would be in a real export.

Run ``python examples/penguins.py`` to write ``penguins-pivots.xlsx`` with the
data on one sheet and six PivotTables on the others.  The same reports are
computed with pandas in ``examples/penguins_pandas.py``;
``tests/test_penguins_example.py`` checks that the two agree.
"""
from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo

from openpyxl_pivots import Field, NumberGroup, Value, add_pivot_table

DATA = Path(__file__).parent / "data" / "penguins.csv"
NUMERIC = {"bill_length_mm", "bill_depth_mm", "flipper_length_mm", "body_mass_g", "year"}


def load_penguins(path=DATA):
    """The CSV as a header and a list of rows; ``NA`` becomes ``None``."""
    with open(path, newline="", encoding="utf-8") as handle:
        reader = csv.reader(handle)
        header = next(reader)
        rows = []
        for record in reader:
            row = []
            for name, text in zip(header, record):
                if text == "NA":
                    row.append(None)
                elif name in NUMERIC:
                    number = float(text)
                    row.append(int(number) if number.is_integer() else number)
                else:
                    row.append(text)
            rows.append(row)
    return header, rows


# Each report: the sheet it goes on and the arguments for add_pivot_table.
REPORTS = {
    # Average body mass of each species on each island.
    "Body mass": dict(
        rows=["species"],
        columns=["island"],
        values=[Value("body_mass_g", "average", name="Average body mass (g)", number_format="#,##0")],
    ),
    # Several statistics of one measurement side by side.
    "Bill length": dict(
        rows=["species"],
        values=[
            Value("bill_length_mm", "count", name="Measured", number_format="0"),
            Value("bill_length_mm", "average", name="Mean", number_format="0.00"),
            Value("bill_length_mm", "stdDev", name="Std dev", number_format="0.00"),
            Value("bill_length_mm", "min", name="Min", number_format="0.0"),
            Value("bill_length_mm", "max", name="Max", number_format="0.0"),
        ],
    ),
    # How many penguins of each sex, including the ones with no recorded sex.
    "Sex": dict(
        rows=["species"],
        columns=["sex"],
        values=[Value("species", "count", name="Penguins")],
    ),
    # Where each species lives, as a share of each island's penguins.
    "Islands": dict(
        rows=["island"],
        columns=["species"],
        values=[Value("species", "count", name="Share", show_as="percentOfRow", number_format="0.0%")],
    ),
    # Flipper lengths in 10 mm ranges.  Two penguins were never measured;
    # Excel puts them in the first range, "<170 or (blank)".
    "Flippers": dict(
        rows=[Field("flipper_length_mm", group=NumberGroup(10, start=170, end=239))],
        columns=["species"],
        values=[Value("species", "count", name="Penguins")],
    ),
    # Year by year, with the years as columns.
    "Years": dict(
        rows=["island"],
        columns=["year"],
        values=[Value("body_mass_g", "sum", name="Total body mass (kg)", number_format='#,##0.0,')],
    ),
}


def build_workbook(path=DATA, refresh_on_load=True):
    """The data sheet as the table ``Penguins``, plus one sheet per report."""
    header, rows = load_penguins(path)
    workbook = Workbook()
    data = workbook.active
    data.title = "Data"
    data.append(header)
    for row in rows:
        data.append(row)
    table = Table(displayName="Penguins", ref=f"A1:H{len(rows) + 1}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    data.add_table(table)
    data.freeze_panes = "A2"
    for column in "ABCDEFGH":
        data.column_dimensions[column].width = 18

    for title, options in REPORTS.items():
        sheet = workbook.create_sheet(title)
        add_pivot_table(
            sheet,
            source="Penguins",
            destination="A1",
            name=title.replace(" ", ""),
            sort="ascending",
            refresh_on_load=refresh_on_load,
            **options,
        )
    return workbook


if __name__ == "__main__":
    build_workbook().save("penguins-pivots.xlsx")
    print("wrote penguins-pivots.xlsx")
