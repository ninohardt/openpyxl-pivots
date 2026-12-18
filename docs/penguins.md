# Worked example: Palmer Penguins

This page builds six PivotTables from a well-known public dataset and
compares each one with the same report computed in pandas. The pictures are
from desktop Excel. Before each picture was taken, Excel refreshed the
PivotTable, and every cell stayed exactly as openpyxl-pivots wrote it.

The data are 344 penguins of three species, observed on three islands of the
Palmer Archipelago, Antarctica, from 2007 to 2009
([palmerpenguins](https://allisonhorst.github.io/palmerpenguins/), Horst, Hill
and Gorman, 2020, released under CC0). A copy is in
[`examples/data/penguins.csv`](https://github.com/ninohardt/openpyxl-pivots/blob/main/examples/data/penguins.csv).
Like most real data it has gaps: two penguins were never measured, and eleven
have no recorded sex. On the Data sheet these are empty cells.

| File | What it does |
| --- | --- |
| [`examples/penguins.py`](https://github.com/ninohardt/openpyxl-pivots/blob/main/examples/penguins.py) | Writes `penguins-pivots.xlsx`: the data as the table `Penguins`, and one PivotTable per sheet. |
| [`examples/penguins_pandas.py`](https://github.com/ninohardt/openpyxl-pivots/blob/main/examples/penguins_pandas.py) | The same six reports in pandas. |
| [`tests/test_penguins_example.py`](https://github.com/ninohardt/openpyxl-pivots/blob/main/tests/test_penguins_example.py) | Checks that the two agree, cell by cell. |
| [`examples/penguins_excel.py`](https://github.com/ninohardt/openpyxl-pivots/blob/main/examples/penguins_excel.py) | Opens the workbook in desktop Excel, refreshes every PivotTable, checks that nothing changed, and exports the pictures on this page. |

```console
python -m pip install openpyxl-pivots
python examples/penguins.py
```

Each report below is one call:

```python
add_pivot_table(
    workbook.create_sheet("Body mass"),
    source="Penguins",  # the table on the Data sheet
    destination="A1",
    name="Bodymass",
    sort="ascending",
    rows=["species"],
    columns=["island"],
    values=[Value("body_mass_g", "average", name="Average body mass (g)", number_format="#,##0")],
)
```

The sections show only the arguments that change. The pandas snippets start
from the same CSV:

```python
import pandas as pd

df = pd.read_csv("examples/data/penguins.csv")  # "NA" becomes a missing value
```

## Average body mass by species and island

![Average body mass by species and island, in Excel](images/penguins-body-mass.png)

```python
rows=["species"],
columns=["island"],
values=[Value("body_mass_g", "average", name="Average body mass (g)", number_format="#,##0")],
```

```python
table = pd.pivot_table(
    df, index="species", columns="island", values="body_mass_g",
    aggfunc="mean", margins=True, margins_name="Grand Total",
)
print(table.round(0))
```

```text
island       Biscoe   Dream  Torgersen  Grand Total
species
Adelie       3710.0  3688.0     3706.0       3701.0
Chinstrap       NaN  3733.0        NaN       3733.0
Gentoo       5076.0     NaN        NaN       5076.0
Grand Total  4716.0  3713.0     3706.0       4202.0
```

The numbers are the ones in the Excel picture. Gentoo penguins live only on
Biscoe and Chinstraps only on Dream. Excel leaves those cells empty, where
pandas has `NaN`. Both averages skip the two
penguins with no body mass.

## Several statistics of one measurement

![Count, mean, standard deviation, minimum and maximum of bill length by species, in Excel](images/penguins-bill-length.png)

```python
rows=["species"],
values=[
    Value("bill_length_mm", "count", name="Measured", number_format="0"),
    Value("bill_length_mm", "average", name="Mean", number_format="0.00"),
    Value("bill_length_mm", "stdDev", name="Std dev", number_format="0.00"),
    Value("bill_length_mm", "min", name="Min", number_format="0.0"),
    Value("bill_length_mm", "max", name="Max", number_format="0.0"),
],
```

```python
stats = ["count", "mean", "std", "min", "max"]
table = df.groupby("species")["bill_length_mm"].agg(stats)
table.loc["Grand Total"] = df["bill_length_mm"].agg(stats)
table.columns = ["Measured", "Mean", "Std dev", "Min", "Max"]
table["Measured"] = table["Measured"].astype(int)  # pandas 2 makes them floats
print(table.round(2))
```

```text
             Measured   Mean  Std dev   Min   Max
species
Adelie            151  38.79     2.66  32.1  46.0
Chinstrap          68  48.83     3.34  40.9  58.0
Gentoo            123  47.50     3.08  40.9  59.6
Grand Total       342  43.92     5.46  32.1  59.6
```

With two or more values and no column field, Excel puts the values side by
side under a `Values` header. Excel's StdDev is the sample standard deviation,
the same as pandas' `std()` (`ddof=1`). For the population version use
`"stdDevp"`, which matches `std(ddof=0)`. The grand total is computed from
all the penguins, not from the three species rows, in both tools.

## Counting, blanks included

![Penguins by species and sex, with a (blank) column, in Excel](images/penguins-sex.png)

```python
rows=["species"],
columns=["sex"],
values=[Value("species", "count", name="Penguins")],
```

```python
table = pd.crosstab(
    df["species"], df["sex"].fillna("(blank)"),
    margins=True, margins_name="Grand Total",
)
print(table)
```

```text
sex          (blank)  female  male  Grand Total
species
Adelie             6      73    73          152
Chinstrap          0      34    34           68
Gentoo             5      58    61          124
Grand Total       11     165   168          344
```

Excel keeps the eleven penguins with no recorded sex as a `(blank)` item.
pandas leaves rows with a missing key out of a group unless you fill the gaps
first (or pass `dropna=False` to `groupby`). Without that, its total would be
333 instead of 344. Excel lists `(blank)` after the other items; pandas sorts
the text `"(blank)"` first. Where there are no penguins at all (Chinstraps
without a recorded sex), Excel leaves the cell empty and `crosstab` shows 0.

`"count"` counts non-empty cells of any kind, like Excel's Count. To count
only numbers, use `"countNums"` (Excel's Count Numbers).

## Shares of a row

![Each island's penguins by species, as a percentage of the row, in Excel](images/penguins-islands.png)

```python
rows=["island"],
columns=["species"],
values=[Value("species", "count", name="Share", show_as="percentOfRow", number_format="0.0%")],
```

```python
pd.crosstab(
    df["island"], df["species"],
    normalize="index", margins=True, margins_name="Grand Total",
)
```

`show_as="percentOfRow"` is Excel's *% of Row Total*. Unlike a count, a
percentage is never empty: a species missing from an island shows 0.0%.
`normalize="index"` in pandas gives the same numbers. pandas leaves out the
row-total column, which is always 100%.

## Grouping numbers into ranges

![Penguins by flipper length in 10 mm ranges and by species, in Excel](images/penguins-flippers.png)

```python
rows=[Field("flipper_length_mm", group=NumberGroup(10, start=170, end=239))],
columns=["species"],
values=[Value("species", "count", name="Penguins")],
```

```python
ranges = pd.cut(
    df["flipper_length_mm"], bins=range(170, 250, 10), right=False,
    labels=[f"{start}-{start + 9}" for start in range(170, 240, 10)],
)
ranges = ranges.cat.add_categories("<170 or (blank)").fillna("<170 or (blank)")
pd.crosstab(ranges, df["species"], margins=True, margins_name="Grand Total")
```

`NumberGroup(10, start=170, end=239)` is Excel's Grouping dialog with
*Starting at* 170, *Ending at* 239 and *By* 10. In pandas the same ranges
come from `pd.cut` with `right=False`, so that 180 starts a range instead of
ending one.

The two penguins that were never measured show how Excel treats blanks in a
grouped field: they join the first range, which Excel labels
`<170 or (blank)`. That item would also hold any flipper shorter than 170 mm.
pandas leaves missing values out of every range, so the snippet adds them
explicitly. Without a `start`, Excel puts the blanks in an item of their own,
`(blank)`, instead. Excel lists `<170 or (blank)` first and pandas last,
because it was added as the last category.

## Number formats

![Total body mass by island and year, shown in kilograms, in Excel](images/penguins-years.png)

```python
rows=["island"],
columns=["year"],
values=[Value("body_mass_g", "sum", name="Total body mass (kg)", number_format="#,##0.0,")],
```

```python
pd.pivot_table(
    df, index="island", columns="year", values="body_mass_g",
    aggfunc="sum", margins=True, margins_name="Grand Total",
)
```

The values are grams. The trailing comma in the number format makes Excel
show them in thousands, so the report reads in kilograms while the cells keep
the exact sums. pandas leaves display formatting to you.

## What was checked

- **pandas:** `tests/test_penguins_example.py` compares every cell of every
  report with the pandas result, and checks that the pandas output printed on
  this page is what pandas prints. It runs in CI. The only differences it allows
  are the ones described above: an empty cell where pandas has `NaN`, or 0 for
  a count of nothing.
- **Excel:** `examples/penguins_excel.py` opens the workbook in desktop Excel
  (16.0, build 20326), refreshes each PivotTable, and requires every cell to be
  identical before and after the refresh. All six were. The pictures were
  exported in the same run.

To check again and regenerate the pictures, on Windows with desktop Excel:

```console
python -m pip install -e ".[dev]" pywin32
python examples/penguins_excel.py
```
