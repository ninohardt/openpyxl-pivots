# openpyxl-pivots

Native creation of worksheet-backed PivotTables for openpyxl 3.1.5.

`openpyxl` can preserve existing PivotTables, but it does not expose a public
API for creating them. `openpyxl-pivots` builds the required object graph and
uses openpyxl's existing OOXML serializers and package writer.

> **Note:** This package is pre-1.0 (beta): the API may still evolve, and automated
> verification currently runs against desktop Excel on Windows (English).
> Validate generated workbooks in the Excel versions and platforms your
> application targets.

## Installation

From PyPI:

```console
python -m pip install openpyxl-pivots
```

The development version, directly from GitHub:

```console
python -m pip install git+https://github.com/ninohardt/openpyxl-pivots.git
```

From a source checkout:

```console
python -m pip install .
```

For development:

```console
python -m pip install -e ".[dev]"
pytest
```

The package writes the PivotTable definition, the pivot cache definition and
records, the package relationships, and the report cells themselves, so the
workbook shows the finished report in any viewer. The cache is marked
`refreshOnLoad` by default, so Excel rebuilds the view from the source range
when it opens the file.

## Example

```python
from openpyxl import Workbook
from openpyxl_pivots import Field, Value, add_pivot_table

wb = Workbook()
data = wb.active
data.title = "Data"
data.append(["Region", "Product", "Channel", "Year", "Units", "Revenue"])
data.append(["North", "Widget", "Online", 2025, 3, 120.5])
data.append(["South", "Widget", "Retail", 2025, 5, 80.0])
data.append(["North", "Gadget", "Online", 2026, 2, 150.25])
data.append(["West", "Gadget", "Retail", 2026, 7, 95.0])

pivot_sheet = wb.create_sheet("Pivot")
add_pivot_table(
    pivot_sheet,
    source="Data!A1:F5",
    destination="A1",
    name="SalesPivot",
    rows=["Region", "Product"],
    columns=["Year"],
    values=[
        Value("Revenue", number_format="#,##0.00"),
        Value("Units", "average", name="Avg units"),
    ],
    filters={"Channel": "Online"},
    layout="compact",
)
wb.save("sales-pivot.xlsx")
```

The original single-field arguments still work:

```python
add_pivot_table(pivot_sheet, source="Data!A1:F5", destination="J1", name="Simple",
                row="Region", column="Year", value="Revenue", aggregation="sum")
```

You can optionally install a worksheet convenience method:

```python
from openpyxl_pivots import install

install()
pivot_sheet.add_pivot_table(source="Data!A1:F5", destination="P1", name="ByRegion",
                            rows=["Region"], values=["Revenue"])
```

## Features

### Fields

`rows`, `columns`, and `filters` take field names, `Field(...)` objects, or a
list of them; `values` takes field names, `(field, aggregation)` pairs, or
`Value(...)` objects.

| Area | What is supported |
| --- | --- |
| Rows and columns | Any number of fields on each axis, or none. |
| Values | Any number of value fields, shown side by side (`values_on="columns"`) or stacked (`values_on="rows"`). The same source field can be summarised several times and can also sit on an axis. |
| Aggregations | `sum`, `count`, `countNums`, `average`, `max`, `min`, `product`, `stdDev`, `stdDevp`, `var`, `varp`. |
| Show values as | `Value(..., show_as=...)`: `percentOfTotal`, `percentOfRow`, `percentOfCol`. |
| Number formats | `Value(..., number_format="#,##0.00")`, applied to the cells and stored on the data field. |
| Report filters | `filters=["Channel"]` shows `(All)`; `filters={"Channel": "Retail"}` selects one item; `Field("Region", items=[...])` or `hide=[...]` selects several. |
| Hidden items | `Field("Region", hide=["South"])` or `items=[...]` on rows and columns; hidden items leave the totals, as in Excel. |
| Sorting | `sort="ascending"` / `"descending"` for the whole table or per field; `Field("Region", sort="descending", sort_by="Sum of Revenue")` sorts by a value. The default keeps the order of first appearance in the source. |
| Date grouping | `Field("Date", group=["years", "quarters", "months"])` (also `"days"`), with the grouped cache fields Excel creates. |
| Number grouping | `Field("Age", group=NumberGroup(10))`, optionally with `start` and `end`. |

### Layout and totals

| Option | Meaning |
| --- | --- |
| `layout` | `"tabular"` (default, one column per row field), `"outline"`, or `"compact"` (Excel's own default, all row fields in one column). |
| `subtotals` | `True`, `False`, `"top"`, or `"bottom"`; `Field(..., subtotal=False)` switches one field off. |
| `grand_total_row`, `grand_total_column` | Switch the grand totals at the bottom and on the right off. |
| `row_header_caption`, `column_header_caption`, `grand_total_caption` | Replace `Row Labels`, `Column Labels`, and `Grand Total`. |
| `missing_caption` | Text for cells without source data (Excel's "For empty cells show"). |
| `style`, `show_row_stripes`, `show_column_stripes` | PivotTable style name and banding. |
| `refresh_on_load` | Set to `False` to keep Excel from refreshing when the file is opened. |

`destination` is the top-left cell of the whole report. Report filters occupy
one row each, followed by one blank row, above the table.

### Sources

`source` can be a range (`"Data!A1:F100"`, `"'My sheet'!$A$1:$F$100"`,
`(worksheet, "A1:F100")`), the name of a worksheet table or an openpyxl `Table`
object, or a defined name. Tables and names are referenced by name in the
cache, so the PivotTable follows them when they grow.

## Behaviour worth knowing

- Cells without source records are left empty for every aggregation, as in
  Excel (0.2 wrote `0` for sums and counts).
- Items are matched the way Excel matches them: `north` and `North` are one
  item (the first spelling is shown), while `1`, `"1"`, and `TRUE` stay apart.
- A sorted field uses Excel's ordering: numbers, then text (month and weekday
  names in calendar order first), then `FALSE`/`TRUE`, then `(blank)`. Excel
  re-sorts such a field with the collation and custom lists of the user's
  locale when it refreshes; the built-in English lists are assumed here.
- Sample statistics of a single value (`stdDev`, `var`) are written as the
  `#DIV/0!` error Excel shows, and a sum, product, variance, or percentage too
  large for a number as `#NUM!`.
- A percentage of a total that holds no number at all (only blank source
  cells) is `#DIV/0!`; a missing intersection shows 0%.
- Sorting by a value counts an empty cell as 0 and puts error values last in
  both directions, as Excel does. Items with *equal* values keep their label
  order here; Excel may arrange such ties differently when it refreshes.
- With explicit `NumberGroup(start=..., end=...)` bounds, values outside them
  are collected in `<start` and `>end` items that can be hidden or selected
  like any other item.
- `filters={"name": "Alice"}` filters a column called `name`. A mapping that
  holds `name` together with other `Field` options
  (`{"name": "Region", "selected": "North"}`) describes one field instead; use
  `Field(...)` objects when a source has columns named like those options.
- Column widths are only ever increased, so a column that is already wider
  keeps its width.
- A `missing_caption` that is blank, `-`, or a small whole number is shown by
  Excel as a number (`"-"` becomes 0); the cells are written the same way.

## Current limits

- worksheet data in the same workbook only; no external, OLAP, or Data Model
  sources, and every PivotTable gets its own cache
- no calculated fields or items, slicers, timelines, PivotCharts, conditional
  formats, manual item order, or "repeat item labels"
- show-values-as is limited to the three percentages above; no running totals,
  differences, ranks, or index
- date grouping by years, quarters, months, and days; no hours/minutes/seconds,
  week (7-day) groups, or manual groups
- `hide`, `items`, `selected`, and `sort_by` need a single date group on a
  field that is grouped by several date parts
- arithmetic aggregations require a numeric (or blank) value column
- literal strings, finite numbers, booleans, and timezone-naive dates/datetimes;
  numbers beyond Excel's range (±9.99999999999999E+307) are rejected because
  Excel refuses a PivotTable cache that holds them
- formulas and Excel error cells, in the header row too, are rejected with a
  cell-specific error;
  openpyxl does not calculate formulas. Use literal data or load an already
  calculated workbook with `data_only=True` (missing formula caches appear blank)
- source and target must be normal worksheets in the same workbook
- output must fit within Excel's sheet limits and avoid occupied or merged cells
- the report cells get basic bold/fill emphasis; Excel applies the real
  PivotTable style when it renders the table
- openpyxl renumbers custom number formats when it re-saves a loaded workbook,
  which can detach a PivotTable's custom `number_format`; build PivotTables in
  the session that saves the final file

## Validation status

Every feature above is checked against desktop Excel, not only against the
OOXML schema. A catalogue of 103 PivotTable configurations
([`tests/cases.py`](https://github.com/ninohardt/openpyxl-pivots/blob/main/tests/cases.py)) is opened in a hidden Excel instance:
the workbook must load without a repair, refreshing the PivotTable must not
change a single cell, and the definition Excel saves afterwards must describe
the same rows, columns, items, and location. Excel's answers are recorded in
[`tests/fixtures/excel_reference.json`](https://github.com/ninohardt/openpyxl-pivots/blob/main/tests/fixtures/excel_reference.json),
and the ordinary test suite compares the package with that recording on every
platform. Random field combinations are checked the same way on demand; the
latest runs matched Excel in 240 of 240 random configurations.

The recording was made with Excel 16.0 (build 20326, English) on Windows. It is
strong evidence for the catalogue, not a guarantee for every combination, data
type, locale, or Excel version: keep validating generated files in the Excel
versions your application targets. See [testing and benchmarks](https://github.com/ninohardt/openpyxl-pivots/blob/main/docs/testing.md).

Construction keeps all source cells and cache records in memory, and rendering
costs grow with the number of row groups times column groups. Profile
representative workloads before using this in a request/response path.

## Project direction

`openpyxl-pivots` is maintained as a standalone companion package for
`openpyxl`. Contributing PivotTable creation upstream to `openpyxl` remains
desirable — a focused proposal for a smaller initial upstream API is in
[`docs/upstream-proposal.md`](https://github.com/ninohardt/openpyxl-pivots/blob/main/docs/upstream-proposal.md) — and in the meantime
this package provides a usable high-level builder on top of `openpyxl`.

## License

MIT
