"""PivotTable configurations shared by the offline and desktop-Excel tests.

Every case is built from one of the small datasets below.  Desktop Excel opens
each generated workbook, refreshes the PivotTable and records what it shows;
that recording lives in ``tests/fixtures/excel_reference.json`` and is the
expected result for the ordinary test run (see ``docs/testing.md``).
"""
from datetime import date, datetime

from openpyxl import Workbook
from openpyxl.worksheet.table import Table

from openpyxl_pivots import Field, NumberGroup, Value, add_pivot_table

SALES_HEADERS = ["Region", "Product", "Channel", "Date", "Units", "Revenue"]
SALES = [
    ("North", "Widget", "Online", datetime(2025, 1, 15), 3, 120.5),
    ("South", "Widget", "Retail", datetime(2025, 2, 3), 5, 80.0),
    ("North", "Gadget", "Online", datetime(2025, 2, 20), 2, 150.25),
    ("West", "Widget", "Retail", datetime(2025, 7, 9), 7, 95.0),
    ("South", "Gadget", "Online", datetime(2025, 11, 30), 1, 60.0),
    ("North", "Widget", "Retail", datetime(2026, 1, 5), 4, 110.0),
    ("West", "Gadget", "Online", datetime(2026, 3, 14), 6, 125.75),
    ("South", "Widget", "Online", datetime(2026, 3, 28), 8, 99.0),
    ("North", "Gadget", "Retail", datetime(2026, 8, 1), 9, 20.0),
    ("West", "Widget", "Online", datetime(2026, 12, 24), 2, 310.0),
]

# Blanks, mixed label types, text in a value column, and time-of-day values.
MIXED_HEADERS = ["Key", "Amount", "Label", "Count", "Score", "When"]
MIXED = [
    ("allblank", None, "b", 1, 0.5, datetime(2025, 1, 15, 10, 30)),
    ("allblank", None, "B", 5, 2.5, datetime(2025, 3, 1)),
    ("single", 7, "a", 10, 9.99, datetime(2025, 3, 31, 23, 59)),
    ("two", 3, 10, 12, 10.0, datetime(2026, 2, 28)),
    ("two", 5, 2, 20, 10.01, datetime(2026, 12, 31, 12, 0)),
    ("mixedblank", None, True, 21, 19.5, datetime(2024, 12, 31)),
    ("mixedblank", 4, False, 7, 20.0, datetime(2025, 6, 15)),
    ("zero", 0, None, 3, 3.3, datetime(2025, 6, 16)),
    ("text", "abc", "a10", 4, 4.4, datetime(2025, 6, 17)),
    ("text", 2, "A2", 6, 6.6, datetime(2025, 6, 18)),
    ("text", True, "-x", 6, 7.0, datetime(2025, 6, 19)),
]

# A numeric value column with blanks: empty groups, single values, and zero.
SPARSE_HEADERS = ["Key", "Amount"]
SPARSE = [
    ("allblank", None),
    ("allblank", None),
    ("single", 7),
    ("two", 3),
    ("two", 5),
    ("mixedblank", None),
    ("mixedblank", 4),
    ("zero", 0),
]

# Labels from Excel's custom lists (month and weekday names) and numbers that
# land in ranges whose text order differs from their numeric order.
CALENDAR_HEADERS = ["Month", "Weekday", "Size", "Amount"]
CALENDAR = [
    ("Mar", "Wednesday", 1, 10),
    ("zebra", "Saturday", 7, 20),
    ("Dec", "Sunday", 12, 30),
    ("Jan", "apple", 18, 40),
    ("May", "monday", 23, 50),
    ("apple", "Friday", 104, 60),
    ("Sep", "zebra", 55, 70),
    ("feb", "Saturday", 31, 80),
    (5, "Sunday", 99, 90),
    ("Jun", "Friday", 3, 100),
]

# Blank and zero totals, numbers whose product or sum overflows, dates before
# 1970, and sizes that fall outside the range 0-20.
EDGE_HEADERS = ["Key", "Amount", "Big", "Huge", "Born", "Size"]
EDGE = [
    ("a", 1, 1e200, 1, datetime(1965, 5, 1), 3),
    ("a", 2, 1e200, 1, datetime(1999, 1, 1), 12),
    ("b", None, 1e200, 1, datetime(1950, 1, 1), 25),
    ("c", 5, 2.0, 1, datetime(1965, 5, 1), -4),
    ("d", None, 0, 1, datetime(1930, 7, 4), 12),
    ("e", -3, 1e200, 1, datetime(1999, 1, 1), 40),
    ("f", 7, 3.0, 9e307, datetime(1950, 1, 1), 7),
    ("f", 9, 4.0, 9e307, datetime(1965, 5, 1), 8),
    ("g", 0, 1e200, 1, datetime(1930, 7, 4), 19),
]

# Row "a" adds up to 1e-300 although it holds huge numbers, so a share of the
# row total is too large for a number.
CANCEL_HEADERS = ["Key", "Part", "Amount"]
CANCEL = [
    ("a", "x", 9e307), ("a", "y", -9e307), ("a", "z", 1e-300),
    ("b", "x", 1), ("b", "y", 1), ("b", "z", 2),
]

# Rows "a", "c" and "d" and column "z" have records but no number at all.
BLANKS_HEADERS = ["Key", "Part", "Amount"]
BLANKS = [
    ("a", "x", None), ("a", "x", None), ("b", "x", 1), ("b", "y", 2),
    ("c", "y", None), ("d", "z", None), ("b", "y", 3),
]

# A number column with blank cells to group into ranges, one blank row
# entirely blank but for its labels, and a length below 180.
LENGTHS_HEADERS = ["Species", "Island", "Flipper", "Mass"]
LENGTHS = [
    ("Adelie", "Torgersen", 181, 3750),
    ("Adelie", "Torgersen", 186, 3800),
    ("Adelie", "Torgersen", None, None),
    ("Adelie", "Biscoe", 172, 3400),
    ("Gentoo", "Biscoe", 217, 5400),
    ("Gentoo", "Biscoe", 230, 5700),
    ("Gentoo", "Biscoe", None, 4800),
    ("Chinstrap", "Dream", 195, 3650),
    ("Chinstrap", "Dream", 201, 4050),
    ("Adelie", "Dream", 190, 3500),
]

DATASETS = {
    "blanks": (BLANKS_HEADERS, BLANKS),
    "lengths": (LENGTHS_HEADERS, LENGTHS),
    "calendar": (CALENDAR_HEADERS, CALENDAR),
    "cancel": (CANCEL_HEADERS, CANCEL),
    "edge": (EDGE_HEADERS, EDGE),
    "sales": (SALES_HEADERS, SALES),
    "mixed": (MIXED_HEADERS, MIXED),
    "sparse": (SPARSE_HEADERS, SPARSE),
}

ALL_AGGREGATIONS = [
    "sum", "count", "average", "max", "min", "product",
    "countNums", "stdDev", "stdDevp", "var", "varp",
]


def _case(name, dataset="sales", **options):
    return {"name": name, "dataset": dataset, "options": options}


TWO_VALUES = [Value("Revenue"), Value("Units", "average")]

CASES = [
    # --- one row field, the original feature set ---------------------------
    _case("row_only", rows=["Region"], values=["Revenue"]),
    _case("row_and_column", rows=["Region"], columns=["Channel"], values=["Revenue"]),
    _case("legacy_arguments", row="Region", column="Channel", value="Revenue", aggregation="average"),
    # --- layouts -------------------------------------------------------------
    _case("tabular_two_rows", rows=["Region", "Product"], columns=["Channel"], values=["Revenue"]),
    _case("outline_two_rows", rows=["Region", "Product"], columns=["Channel"], values=["Revenue"], layout="outline"),
    _case("compact_two_rows", rows=["Region", "Product"], columns=["Channel"], values=["Revenue"], layout="compact"),
    _case("tabular_three_rows", rows=["Region", "Product", "Channel"], values=["Revenue"]),
    _case("outline_three_rows", rows=["Region", "Product", "Channel"], values=["Revenue"], layout="outline"),
    _case("compact_three_rows", rows=["Region", "Product", "Channel"], values=["Revenue"], layout="compact"),
    _case("compact_row_and_column", rows=["Region"], columns=["Channel"], values=["Revenue"], layout="compact"),
    _case("two_columns", rows=["Region"], columns=["Channel", "Product"], values=["Revenue"]),
    _case("two_columns_compact", rows=["Region"], columns=["Channel", "Product"], values=["Revenue"], layout="compact"),
    # --- several value fields ------------------------------------------------
    _case("two_values_tabular", rows=["Region"], columns=["Channel"], values=TWO_VALUES),
    _case("two_values_compact", rows=["Region"], columns=["Channel"], values=TWO_VALUES, layout="compact"),
    _case("two_values_no_column", rows=["Region"], values=TWO_VALUES),
    _case("two_values_no_column_compact", rows=["Region"], values=TWO_VALUES, layout="compact"),
    _case("two_values_deep_outline", rows=["Region", "Product"], values=TWO_VALUES, layout="outline"),
    _case("two_values_deep_columns", rows=["Region"], columns=["Channel", "Product"],
          values=[Value("Revenue"), Value("Units")], layout="compact"),
    _case("values_on_rows_tabular", rows=["Region"], columns=["Channel"], values=TWO_VALUES, values_on="rows"),
    _case("values_on_rows_compact", rows=["Region"], columns=["Channel"], values=TWO_VALUES,
          values_on="rows", layout="compact"),
    _case("values_on_rows_deep_tabular", rows=["Region", "Product"], columns=["Channel"],
          values=TWO_VALUES, values_on="rows"),
    _case("values_on_rows_deep_outline", rows=["Region", "Product"], columns=["Channel"],
          values=TWO_VALUES, values_on="rows", layout="outline"),
    _case("values_on_rows_deep_compact", rows=["Region", "Product"], columns=["Channel"],
          values=TWO_VALUES, values_on="rows", layout="compact"),
    _case("values_on_rows_no_column", rows=["Region"], values=TWO_VALUES, values_on="rows"),
    _case("all_aggregations", rows=["Region"],
          values=[Value("Revenue", aggregation, name=f"Revenue {aggregation}") for aggregation in ALL_AGGREGATIONS]),
    _case("same_field_as_row_and_value", rows=["Region"], values=[Value("Region", "count")]),
    # --- no row fields / no column fields ------------------------------------
    _case("values_only", values=["Revenue"]),
    _case("values_only_two", values=TWO_VALUES, layout="compact"),
    _case("values_only_two_on_rows", values=TWO_VALUES, values_on="rows", layout="compact"),
    _case("columns_only", columns=["Channel"], values=["Revenue"], layout="compact"),
    _case("columns_only_two_values", columns=["Channel"], values=TWO_VALUES, layout="compact"),
    _case("columns_only_values_on_rows", columns=["Channel"], values=TWO_VALUES, values_on="rows"),
    # --- totals ----------------------------------------------------------------
    _case("no_grand_totals", rows=["Region", "Product"], columns=["Channel"], values=["Revenue"],
          layout="compact", grand_total_row=False, grand_total_column=False),
    _case("no_grand_total_row", rows=["Region"], columns=["Channel"], values=["Revenue"], grand_total_row=False),
    _case("no_grand_total_column", rows=["Region"], columns=["Channel"], values=["Revenue"], grand_total_column=False),
    _case("no_grand_totals_two_values", rows=["Region"], columns=["Channel"], values=TWO_VALUES,
          grand_total_row=False, grand_total_column=False),
    _case("no_subtotals_tabular", rows=["Region", "Product"], columns=["Channel"], values=["Revenue"], subtotals=False),
    _case("no_subtotals_compact", rows=["Region", "Product"], columns=["Channel"], values=["Revenue"],
          subtotals=False, layout="compact"),
    _case("no_subtotals_outline", rows=["Region", "Product"], columns=["Channel"], values=["Revenue"],
          subtotals=False, layout="outline"),
    _case("subtotals_bottom_compact", rows=["Region", "Product"], columns=["Channel"], values=["Revenue"],
          subtotals="bottom", layout="compact"),
    _case("subtotals_bottom_outline", rows=["Region", "Product", "Channel"], values=["Revenue"],
          subtotals="bottom", layout="outline"),
    _case("subtotal_per_field", rows=[Field("Region", subtotal=False), "Product", "Channel"], values=["Revenue"]),
    _case("no_column_subtotals", rows=["Region"], columns=[Field("Channel", subtotal=False), "Product"],
          values=["Revenue"]),
    # --- report filters --------------------------------------------------------
    _case("filter_all", rows=["Region"], values=["Revenue"], filters=["Channel"]),
    _case("filter_selected", rows=["Region"], values=["Revenue"], filters={"Channel": "Retail"}),
    _case("filter_multiple", rows=["Region"], values=["Revenue"],
          filters=[Field("Product", hide=["Gadget"]), "Channel"]),
    _case("filter_multiple_items", rows=["Product"], values=["Revenue"],
          filters=[Field("Region", items=["North", "West"])]),
    _case("filter_with_columns", rows=["Region"], columns=["Product"], values=["Revenue"],
          filters=["Channel"], layout="compact"),
    # --- hidden items and sorting ----------------------------------------------
    _case("hidden_row_item", rows=[Field("Region", hide=["South"])], columns=["Channel"], values=["Revenue"]),
    _case("visible_items_only", rows=[Field("Region", items=["West", "North"])], values=["Revenue"]),
    _case("sort_ascending", rows=["Product"], columns=["Channel"], values=["Revenue"], sort="ascending"),
    _case("sort_descending", rows=[Field("Region", sort="descending")], values=["Revenue"]),
    _case("sort_by_value_descending", rows=[Field("Region", sort="descending", sort_by="Sum of Revenue")],
          values=["Revenue"]),
    _case("sort_by_value_ascending_inner", rows=["Region", Field("Product", sort="ascending", sort_by="Sum of Revenue")],
          values=["Revenue"], layout="compact"),
    _case("sort_mixed_labels", dataset="mixed", rows=[Field("Label", sort="ascending")], values=["Count"]),
    _case("sort_mixed_labels_descending", dataset="mixed", rows=[Field("Label", sort="descending")], values=["Count"]),
    _case("sort_month_names", dataset="calendar", rows=[Field("Month", sort="ascending")], values=["Amount"]),
    _case("sort_month_names_descending", dataset="calendar", rows=[Field("Month", sort="descending")],
          values=["Amount"]),
    _case("sort_weekday_names", dataset="calendar", rows=["Month"], columns=["Weekday"], values=["Amount"],
          sort="ascending"),
    # --- value presentation ----------------------------------------------------
    _case("number_format_and_caption", rows=["Region"],
          values=[Value("Revenue", name="Total revenue", number_format="#,##0.00")]),
    _case("custom_number_format", rows=["Region"], values=[Value("Revenue", number_format='0.0" EUR"')]),
    _case("percent_of_total", rows=["Region"], columns=["Channel"], values=[Value("Revenue", show_as="percentOfTotal")]),
    _case("percent_of_row", rows=["Region"], columns=["Channel"], values=[Value("Revenue", show_as="percentOfRow")]),
    _case("percent_of_column", rows=["Region", "Product"], columns=["Channel"],
          values=[Value("Revenue", show_as="percentOfCol")]),
    _case("captions", rows=["Region"], columns=["Channel"], values=["Revenue"], layout="compact",
          row_header_caption="Regions", column_header_caption="Channels", grand_total_caption="Everything",
          missing_caption="-", show_row_stripes=True),
    _case("missing_caption_sparse", rows=["Region", "Product"], columns=["Channel"], values=["Revenue"],
          missing_caption="n/a"),
    _case("missing_caption_dash", rows=["Region", "Product"], columns=["Channel"],
          values=["Revenue", Value("Units", "average")], missing_caption="-"),
    _case("missing_caption_number", rows=["Region", "Product"], columns=["Channel"], values=["Revenue"],
          missing_caption="007"),
    # --- grouping --------------------------------------------------------------
    _case("group_months", rows=[Field("Date", group="months")], values=["Revenue"]),
    _case("group_years_quarters_months", rows=[Field("Date", group=["years", "quarters", "months"])],
          values=["Revenue"], layout="compact"),
    _case("group_years_columns", rows=["Region"], columns=[Field("Date", group="years")], values=["Revenue"]),
    _case("group_days_with_times", dataset="mixed",
          rows=[Field("When", group=["years", "quarters", "months", "days"])], values=["Count"], layout="compact"),
    _case("group_numbers_auto", dataset="mixed", rows=[Field("Count", group=NumberGroup(5))],
          values=[Value("Amount", "count")]),
    _case("group_numbers_explicit", dataset="mixed", rows=[Field("Count", group=NumberGroup(10, start=0, end=20))],
          values=[Value("Amount", "count")]),
    _case("group_floats_auto", dataset="mixed", rows=[Field("Score", group=NumberGroup(5))],
          values=[Value("Count", "count")]),
    _case("group_floats_explicit", dataset="mixed", rows=[Field("Score", group=NumberGroup(2.5, start=0, end=10))],
          values=[Value("Count", "count")]),
    _case("group_dates_sorted_ascending", rows=[Field("Date", group=["years", "quarters", "months", "days"])],
          values=["Revenue"], sort="ascending"),
    _case("group_dates_sorted_descending", rows=["Product", Field("Date", group=["years", "months"], sort="descending")],
          values=["Revenue"], layout="compact"),
    _case("group_numbers_sorted_ascending", dataset="calendar",
          rows=[Field("Size", group=NumberGroup(10), sort="ascending")], values=["Amount"]),
    _case("group_numbers_sorted_descending", dataset="calendar",
          columns=[Field("Size", group=NumberGroup(10), sort="descending")], values=["Amount"]),
    # Size 23 lies inside the last range's label, "20-29", but above the
    # explicit end of 22, so Excel counts it as ">30".
    _case("group_numbers_above_end_in_last_range", dataset="calendar",
          rows=[Field("Size", group=NumberGroup(10, start=0, end=22))], values=["Amount"]),
    # Blank cells join the first range: "(blank)" with an automatic start,
    # "<start or (blank)" with an explicit one.
    _case("group_numbers_blanks_auto", dataset="lengths",
          rows=[Field("Flipper", group=NumberGroup(10))], values=["Mass", Value("Species", "count")]),
    _case("group_numbers_blanks_explicit", dataset="lengths",
          rows=[Field("Flipper", group=NumberGroup(10, start=180, end=239))],
          values=[Value("Species", "count")]),
    _case("group_numbers_blanks_explicit_wide", dataset="lengths",
          rows=[Field("Flipper", group=NumberGroup(10, start=150, end=239))],
          values=[Value("Species", "count")]),
    _case("group_numbers_blanks_floats", dataset="lengths",
          rows=[Field("Flipper", group=NumberGroup(12.5))], values=[Value("Species", "count")]),
    _case("group_numbers_blanks_columns", dataset="lengths", rows=["Species"],
          columns=[Field("Flipper", group=NumberGroup(20))], values=[Value("Island", "count")]),
    _case("group_numbers_blanks_compact", dataset="lengths",
          rows=["Species", Field("Flipper", group=NumberGroup(25, start=175, end=250))],
          values=["Mass"], layout="compact"),
    _case("group_numbers_blanks_filter", dataset="lengths", rows=["Species"], values=["Mass"],
          filters=[Field("Flipper", group=NumberGroup(20))]),
    _case("group_numbers_blanks_filter_selected", dataset="lengths", rows=["Species"],
          values=[Value("Island", "count")], filters=[Field("Flipper", group=NumberGroup(20), selected=None)]),
    _case("group_numbers_blanks_filter_explicit", dataset="lengths", rows=["Island"],
          values=[Value("Island", "count")],
          filters=[Field("Flipper", group=NumberGroup(20, start=180, end=239), items=[None, "200-219"])]),
    _case("group_numbers_blanks_hidden", dataset="lengths",
          rows=[Field("Flipper", group=NumberGroup(10, start=180, end=239), hide=[None])],
          values=[Value("Species", "count")]),
    _case("group_numbers_blanks_sorted_ascending", dataset="lengths",
          rows=[Field("Flipper", group=NumberGroup(10), sort="ascending")], values=[Value("Species", "count")]),
    _case("group_numbers_blanks_sorted_descending", dataset="lengths",
          rows=[Field("Flipper", group=NumberGroup(10), sort="descending")], values=[Value("Species", "count")]),
    _case("group_numbers_blanks_explicit_descending", dataset="lengths",
          columns=[Field("Flipper", group=NumberGroup(10, start=180, end=239), sort="descending")],
          values=[Value("Species", "count")]),
    # --- awkward source data ---------------------------------------------------
    _case("blank_and_text_values", dataset="mixed", rows=["Key"],
          values=[Value("Amount", "count"), Value("Amount", "countNums", name="Numbers in Amount")]),
    _case("blank_values_numeric", dataset="sparse", rows=["Key"],
          values=[Value("Amount", aggregation, name=f"Amount {aggregation}") for aggregation in ALL_AGGREGATIONS]),
    _case("date_labels", dataset="mixed", rows=["When"], values=["Count"]),
    _case("mixed_labels_on_columns", dataset="mixed", rows=["Key"], columns=["Label"], values=["Count"]),
    _case("dates_before_1970", dataset="edge", rows=[Field("Born", sort="descending")], values=["Amount"]),
    _case("product_overflow", dataset="edge", rows=["Key"], values=[Value("Big", "product")]),
    _case("sum_overflow", dataset="edge", rows=["Key"],
          values=[Value("Huge", "sum"), Value("Huge", "average"), Value("Huge", "var")]),
    _case("percent_of_overflow", dataset="edge", rows=["Key"],
          values=[Value("Huge", show_as="percentOfTotal"),
                  Value("Big", "product", show_as="percentOfTotal", name="Share of product")]),
    _case("percent_of_row_overflow", dataset="cancel", rows=["Key"], columns=["Part"],
          values=[Value("Amount", show_as="percentOfRow")]),
    _case("percent_of_blank_row_total", dataset="blanks", rows=["Key"], columns=["Part"],
          values=[Value("Amount", show_as="percentOfRow"),
                  Value("Amount", "average", show_as="percentOfRow", name="Average share")]),
    _case("percent_of_blank_column_total", dataset="blanks", rows=["Key"], columns=["Part"],
          values=[Value("Amount", show_as="percentOfCol"),
                  Value("Amount", "count", show_as="percentOfCol", name="Count share")]),
    _case("percent_of_blank_grand_total", dataset="blanks", rows=["Key"], values=[Value("Amount", show_as="percentOfTotal")],
          filters={"Part": "z"}),
    # --- details a code review turned up -----------------------------------------
    # Equal sort values are left out: Excel orders ties unpredictably.
    _case("sort_by_value_blank_is_zero", dataset="edge",
          rows=[Field("Key", sort="ascending", sort_by="Sum of Amount", hide=["d", "g"])], values=["Amount"]),
    _case("sort_by_value_blank_is_zero_descending", dataset="edge",
          rows=[Field("Key", sort="descending", sort_by="Sum of Amount", hide=["d", "g"])], values=["Amount"]),
    _case("sort_by_value_errors_last", dataset="edge",
          rows=[Field("Key", sort="ascending", sort_by="StdDev of Amount", items=["a", "b", "c", "f"])],
          values=[Value("Amount", "stdDev")]),
    _case("sort_by_value_errors_last_descending", dataset="edge",
          rows=[Field("Key", sort="descending", sort_by="StdDev of Amount", items=["a", "b", "c", "f"])],
          values=[Value("Amount", "stdDev")]),
    _case("group_months_hidden", rows=[Field("Date", group="months", hide=["Jan", "dec"])], values=["Revenue"]),
    _case("group_quarters_filter", rows=["Region"], values=["Revenue"],
          filters=[Field("Date", group="quarters", selected="qtr1")]),
    _case("group_numbers_outside_hidden", dataset="edge",
          rows=[Field("Size", group=NumberGroup(10, start=0, end=20), hide=[">20"])], values=["Amount"]),
    _case("group_numbers_outside_selected", dataset="edge",
          rows=[Field("Size", group=NumberGroup(10, start=0, end=20), items=["<0", "0-9"])], values=["Amount"]),
    _case("filter_on_a_date", rows=["Region"], values=["Revenue"], filters={"Date": datetime(2025, 2, 3)}),
    # --- sources ---------------------------------------------------------------
    _case("table_source", source="table", rows=["Region"], values=["Revenue"]),
    _case("defined_name_source", source="defined_name", rows=["Region"], values=["Revenue"]),
]

CASES_BY_NAME = {case["name"]: case for case in CASES}


def _fuzz_dataset(seed=20261212, size=60):
    """A larger deterministic dataset with blanks for randomised layouts."""
    import random

    rng = random.Random(seed)
    rows = []
    for _ in range(size):
        rows.append((
            rng.choice(["North", "South", "East", "West"]),
            rng.choice(["Widget", "Gadget", "Gizmo"]),
            rng.choice(["Online", "Retail"]),
            rng.choice(["Consumer", "Business", "Public", None]),
            datetime(2024 + rng.randrange(3), 1 + rng.randrange(12), 1 + rng.randrange(28)),
            rng.choice([None, 1, 2, 3, 5, 8, 13, 21]),
            round(rng.uniform(-50, 500), 2),
        ))
    return ["Region", "Product", "Channel", "Segment", "Date", "Units", "Revenue"], rows


DATASETS["fuzz"] = _fuzz_dataset()


def random_case(rng, number):
    """One random but valid PivotTable configuration over the fuzz dataset."""
    labels = ["Region", "Product", "Channel", "Segment"]
    rng.shuffle(labels)
    items = {
        "Region": ["North", "South", "East", "West"],
        "Product": ["Widget", "Gadget", "Gizmo"],
        "Channel": ["Online", "Retail"],
        "Segment": ["Consumer", "Business", "Public", None],
    }

    def field(name, axis):
        options = {}
        roll = rng.random()
        if roll < 0.2:
            options["hide"] = [rng.choice(items[name])]
        elif roll < 0.3:
            options["items"] = rng.sample(items[name], rng.randint(1, len(items[name]) - 1))
        if axis == "filter":
            if not options and rng.random() < 0.5:
                options["selected"] = rng.choice(items[name])
            return Field(name, **options) if options else name
        if rng.random() < 0.3:
            options["subtotal"] = rng.random() < 0.5
        if rng.random() < 0.4:
            options["sort"] = rng.choice(["ascending", "descending", "source"])
        return Field(name, **options) if options else name

    row_count = rng.choice([0, 1, 1, 2, 2, 3])
    col_count = rng.choice([0, 0, 1, 1, 2])
    filter_count = rng.choice([0, 0, 0, 1, 2])
    rows = [field(name, "row") for name in labels[:row_count]]
    labels = labels[row_count:]
    columns = [field(name, "column") for name in labels[:col_count]]
    labels = labels[col_count:]
    filters = [field(name, "filter") for name in labels[:filter_count]]
    grouping = rng.random()
    if grouping < 0.12:
        parts = rng.sample(["years", "quarters", "months"], rng.randint(1, 3))
        target = rows if rng.random() < 0.7 else columns
        target.insert(rng.randint(0, len(target)), Field("Date", group=parts))
    elif grouping < 0.24:
        # Units has blank cells, which join the first range.
        start = rng.choice([None, None, 0, 4])
        end = rng.choice([None, 15]) if start is None else rng.choice([None, 15, 30])
        options = {}
        if rng.random() < 0.3:
            options["hide"] = [None]
        grouped = Field("Units", group=NumberGroup(rng.choice([2, 5, 10]), start=start, end=end), **options)
        target = rng.choice([rows, rows, columns, filters])
        target.insert(rng.randint(0, len(target)), grouped)
    value_count = rng.choice([1, 1, 1, 2, 2, 3])
    values = []
    for index in range(value_count):
        source = rng.choice(["Revenue", "Units"])
        aggregation = rng.choice(ALL_AGGREGATIONS)
        show_as = "normal"
        if aggregation == "sum" and rng.random() < 0.3:
            show_as = rng.choice(["percentOfTotal", "percentOfRow", "percentOfCol"])
        values.append(Value(source, aggregation, name=f"V{index} {aggregation} {source}", show_as=show_as))
    options = dict(
        rows=rows,
        columns=columns,
        filters=filters,
        values=values,
        layout=rng.choice(["tabular", "outline", "compact"]),
        values_on=rng.choice(["columns", "columns", "rows"]),
        grand_total_row=rng.random() < 0.8,
        grand_total_column=rng.random() < 0.8,
        subtotals=rng.choice([True, True, False, "top", "bottom"]),
        sort=rng.choice([None, None, "ascending", "descending"]),
    )
    if rng.random() < 0.2:
        options["missing_caption"] = "-"
    return {"name": f"fuzz{number}", "dataset": "fuzz", "options": options}


def source_range(dataset):
    headers, rows = DATASETS[dataset]
    return f"A1:{chr(ord('A') + len(headers) - 1)}{len(rows) + 1}"


def build_case(case, *, destination="B5", refresh_on_load=False):
    """Return ``(workbook, pivot_sheet, pivot)`` for one catalogue entry."""
    headers, rows = DATASETS[case["dataset"]]
    wb = Workbook()
    data = wb.active
    data.title = "Data"
    data.append(headers)
    for record in rows:
        data.append(record)
    for column, header in enumerate(headers, 1):
        if header in ("Date", "When"):
            for row in range(2, len(rows) + 2):
                data.cell(row, column).number_format = "yyyy-mm-dd"
    options = dict(case["options"])
    source = options.pop("source", None)
    ref = source_range(case["dataset"])
    if source == "table":
        table = Table(displayName="Sales", ref=ref)
        data.add_table(table)
        options["source"] = "Sales"
    elif source == "defined_name":
        from openpyxl.workbook.defined_name import DefinedName

        absolute = ref.replace("A1:", "$A$1:$")
        absolute = absolute[:-len(str(len(rows) + 1))] + "$" + str(len(rows) + 1)
        wb.defined_names["SalesData"] = DefinedName("SalesData", attr_text=f"Data!{absolute}")
        options["source"] = "SalesData"
    else:
        options["source"] = f"Data!{ref}"
    target = wb.create_sheet("Pivot")
    pivot = add_pivot_table(
        target,
        destination=destination,
        name="Report",
        refresh_on_load=refresh_on_load,
        **options,
    )
    return wb, target, pivot


__all__ = ["CASES", "CASES_BY_NAME", "DATASETS", "build_case", "date"]
