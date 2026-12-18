"""The reports of ``examples/penguins.py``, computed with pandas.

Each function returns a DataFrame laid out like the PivotTable on the sheet of
the same name, totals included, so the numbers can be compared cell by cell.
pandas is not a dependency of openpyxl-pivots; this module needs it.
"""
from __future__ import annotations

import pandas as pd

from penguins import DATA


def load():
    # read_csv turns the "NA" text into missing values, like the empty cells
    # on the Data sheet.
    return pd.read_csv(DATA)


def body_mass(df):
    return pd.pivot_table(
        df, index="species", columns="island", values="body_mass_g",
        aggfunc="mean", margins=True, margins_name="Grand Total",
    )


def bill_length(df):
    stats = ["count", "mean", "std", "min", "max"]
    table = df.groupby("species")["bill_length_mm"].agg(stats)
    table.loc["Grand Total"] = df["bill_length_mm"].agg(stats)
    table.columns = ["Measured", "Mean", "Std dev", "Min", "Max"]
    # pandas 2 turns the counts into floats when the total row is added.
    table["Measured"] = table["Measured"].astype(int)
    return table


def sex(df):
    # pandas leaves rows with a missing key out of a group; Excel shows them
    # as "(blank)".  Filling the gaps first keeps them.
    return pd.crosstab(
        df["species"], df["sex"].fillna("(blank)"),
        margins=True, margins_name="Grand Total",
    )


def islands(df):
    return pd.crosstab(
        df["island"], df["species"],
        normalize="index", margins=True, margins_name="Grand Total",
    ).assign(**{"Grand Total": 1.0})


def flippers(df):
    # pd.cut makes the same 10 mm ranges.  Excel adds the unmeasured penguins
    # to its first range, "<170 or (blank)"; pandas needs to be told.
    ranges = pd.cut(
        df["flipper_length_mm"], bins=range(170, 250, 10), right=False,
        labels=[f"{start}-{start + 9}" for start in range(170, 240, 10)],
    )
    ranges = ranges.cat.add_categories("<170 or (blank)").fillna("<170 or (blank)")
    return pd.crosstab(ranges, df["species"], margins=True, margins_name="Grand Total")


def years(df):
    return pd.pivot_table(
        df, index="island", columns="year", values="body_mass_g",
        aggfunc="sum", margins=True, margins_name="Grand Total",
    )


REPORTS = {
    "Body mass": body_mass,
    "Bill length": bill_length,
    "Sex": sex,
    "Islands": islands,
    "Flippers": flippers,
    "Years": years,
}
