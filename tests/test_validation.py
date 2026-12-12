"""Argument validation: clear errors, and never a half-written worksheet."""
from datetime import datetime
import unittest

from openpyxl import Workbook
from openpyxl.worksheet.table import Table

from openpyxl_pivots import ALL, Field, NumberGroup, PivotBuildError, Value, add_pivot_table
from openpyxl_pivots.spec import as_field_list, as_filter_list, as_value_list

from cases import DATASETS


class SpecTests(unittest.TestCase):
    def test_field_rejects_bad_options(self):
        for options, message in (
            (dict(name=""), "field name must be a non-empty string"),
            (dict(name=3), "field name must be a non-empty string"),
            (dict(name="A", sort="up"), "sort must be one of"),
            (dict(name="A", sort_by=""), "sort_by must be the caption"),
            (dict(name="A", sort="source", sort_by="Sum of X"), "sort_by needs sort="),
            (dict(name="A", subtotal="yes"), "subtotal must be True, False, or None"),
            (dict(name="A", hide="North"), "hide must be a sequence"),
            (dict(name="A", items="North"), "items must be a sequence"),
            (dict(name="A", items=[]), "at least one item visible"),
            (dict(name="A", hide=["x"], items=["y"]), "either hide or items"),
            (dict(name="A", group="weeks"), "unknown date group 'weeks'"),
            (dict(name="A", group=["months", "months"]), "must not repeat"),
            (dict(name="A", group=5), "group must be a date part"),
            (dict(name="A", group=[]), "group must be a date part"),
        ):
            with self.subTest(options=options):
                with self.assertRaisesRegex(PivotBuildError, message):
                    Field(**options)

    def test_field_normalises_its_options(self):
        field = Field("Date", hide=["a"], group=["months", "years"])
        self.assertEqual(field.hide, ("a",))
        self.assertEqual(field.group, ("years", "months"))
        self.assertEqual(field.date_groups, ("years", "months"))
        self.assertEqual(Field("Date", group="days").group, ("days",))
        self.assertEqual(Field("N", group=NumberGroup(5)).date_groups, ())
        self.assertEqual(Field("A", items=["x", None]).items, ("x", None))
        self.assertEqual(Field("A"), Field("A"))
        self.assertEqual(hash(Field("A", hide=["x"])), hash(Field("A", hide=("x",))))

    def test_number_group_rejects_bad_ranges(self):
        for arguments, message in (
            ((0,), "interval must be positive"),
            ((-1,), "interval must be positive"),
            ((True,), "interval must be a finite number"),
            (("5",), "interval must be a finite number"),
            ((float("inf"),), "interval must be a finite number"),
            ((5, float("nan")), "start must be a finite number"),
            ((5, 0, "10"), "end must be a finite number"),
            ((5, 10, 10), "end must be greater than start"),
            ((10 ** 400,), "interval is outside the range Excel supports"),
            ((5, -1e308), "start is outside the range Excel supports"),
            ((5, 0, 10 ** 400), "end is outside the range Excel supports"),
        ):
            with self.subTest(arguments=arguments):
                with self.assertRaisesRegex(PivotBuildError, message):
                    NumberGroup(*arguments)
        self.assertEqual(NumberGroup(2.5, start=0).end, None)

    def test_value_rejects_bad_options(self):
        for options, message in (
            (dict(field=""), "value must be a single source field name"),
            (dict(field=["Revenue"]), "value must be a single source field name"),
            (dict(field="R", aggregation="median"), "aggregation must be one of"),
            (dict(field="R", aggregation=None), "aggregation must be one of"),
            (dict(field="R", name=" "), "value name must be a non-empty string"),
            (dict(field="R", number_format=""), "number_format must be a non-empty string"),
            (dict(field="R", number_format=4), "number_format must be a non-empty string"),
            (dict(field="R", show_as="runningTotal"), "show_as must be one of"),
            (dict(field="R", show_as=None), "show_as must be one of"),
        ):
            with self.subTest(options=options):
                with self.assertRaisesRegex(PivotBuildError, message):
                    Value(**options)

    def test_value_captions_and_aliases(self):
        self.assertEqual(Value("Revenue").caption, "Sum of Revenue")
        self.assertEqual(Value("Revenue", "countNums").caption, "Count of Revenue")
        self.assertEqual(Value("Revenue", "stdDevp").caption, "StdDevp of Revenue")
        self.assertEqual(Value("Revenue", name="Turnover").caption, "Turnover")
        for alias in ("percentOfCol", "percent_of_col", "percent_of_column", "PERCENTOFCOLUMN"):
            self.assertEqual(Value("Revenue", show_as=alias).show_as, "percentOfCol")

    def test_argument_spellings(self):
        self.assertEqual(as_field_list(None, "rows"), [])
        self.assertEqual(as_field_list("Region", "rows"), [Field("Region")])
        self.assertEqual(as_field_list(("Region", Field("Product")), "rows"), [Field("Region"), Field("Product")])
        self.assertEqual(as_field_list({"name": "Region", "sort": "ascending"}, "rows"),
                         [Field("Region", sort="ascending")])
        self.assertEqual(as_filter_list({"Channel": "Retail", "Year": 2025}),
                         [Field("Channel", selected="Retail"), Field("Year", selected=2025)])
        self.assertEqual(as_filter_list({"Channel": None})[0].selected, None)
        # A lone "name" key is a source column called "name"; next to field
        # options it names the field.
        self.assertEqual(as_filter_list({"name": "Alice"}), [Field("name", selected="Alice")])
        self.assertEqual(as_filter_list({"name": "Alice", "Region": "North"}),
                         [Field("name", selected="Alice"), Field("Region", selected="North")])
        self.assertEqual(as_filter_list({"name": "Region", "selected": "North"}),
                         [Field("Region", selected="North")])
        self.assertIs(as_filter_list("Channel")[0].selected, ALL)
        self.assertEqual(as_value_list("Revenue"), [Value("Revenue")])
        self.assertEqual(as_value_list(("Revenue", "max")), [Value("Revenue", "max")])
        self.assertEqual(as_value_list(["Revenue", ("Units", "min")]), [Value("Revenue"), Value("Units", "min")])
        # A two-tuple of field names is two values, not a field and an aggregation.
        self.assertEqual(as_value_list(("Revenue", "Units")), [Value("Revenue"), Value("Units")])
        for bad in (5, {"Revenue"}, [("Revenue", "sum", "x")], [None]):
            with self.subTest(values=bad):
                with self.assertRaises(PivotBuildError):
                    as_value_list(bad)
        for bad in (5, [5], [""], {"name": "Region", "colour": "red"}):
            with self.subTest(rows=bad):
                with self.assertRaises(PivotBuildError):
                    as_field_list(bad, "rows")


class RejectedBuildTests(unittest.TestCase):
    """Every rejected call must leave the workbook exactly as it was."""

    def setUp(self):
        headers, rows = DATASETS["sales"]
        self.wb = Workbook()
        data = self.wb.active
        data.title = "Data"
        data.append(headers)
        for record in rows:
            data.append(record)
        self.data = data
        self.target = self.wb.create_sheet("Pivot")
        self.target["J1"] = "existing"

    def snapshot(self):
        return (
            {key: (cell.value, cell.style_id) for key, cell in self.target._cells.items()},
            list(self.wb._number_formats),
            list(self.target._pivots),
            dict(self.target.column_dimensions),
        )

    def assert_rejected(self, message, **options):
        arguments = dict(source="Data!A1:F11", destination="A1", name="P",
                         rows=["Region"], values=["Revenue"])
        arguments.update(options)
        before = self.snapshot()
        with self.assertRaisesRegex(PivotBuildError, message):
            add_pivot_table(self.target, **arguments)
        self.assertEqual(self.snapshot(), before)

    def test_table_options(self):
        for options, message in (
            (dict(layout="classic"), "layout must be one of: tabular, outline, compact"),
            (dict(values_on="pages"), "values_on must be 'columns' or 'rows'"),
            (dict(subtotals="middle"), "subtotals must be True, False, 'top', or 'bottom'"),
            (dict(sort="random"), "sort must be one of"),
            (dict(grand_total_row=1), "grand_total_row must be a boolean"),
            (dict(grand_total_column="no"), "grand_total_column must be a boolean"),
            (dict(show_row_stripes=None), "show_row_stripes must be a boolean"),
            (dict(refresh_on_load=0), "refresh_on_load must be a boolean"),
            (dict(missing_caption=""), "missing_caption must be a non-empty string"),
            (dict(missing_caption=0), "missing_caption must be a non-empty string"),
            (dict(row_header_caption=""), "row_header_caption must be a non-empty string"),
            (dict(grand_total_caption=5), "grand_total_caption must be a non-empty string"),
            (dict(style=""), "style must be a non-empty string"),
            (dict(name=""), "name must be a non-empty string"),
        ):
            with self.subTest(options=options):
                self.assert_rejected(message, **options)

    def test_field_placement(self):
        for options, message in (
            (dict(rows=["Nope"]), "unknown source field\\(s\\): Nope"),
            (dict(filters=["Nope"]), "unknown source field"),
            (dict(values=["Nope"]), "unknown source field"),
            (dict(rows=["Region"], columns=["Region"]), "'Region' can be used only once"),
            (dict(rows=["Region", "Region"]), "'Region' can be used only once"),
            (dict(columns=["Channel"], filters=["Channel"]), "'Channel' can be used only once"),
            (dict(values=[]), "at least one value field is required"),
            (dict(values=None), "at least one value field is required"),
            (dict(rows="Region", row="Region"), "use either row or rows, not both"),
            (dict(columns=["Channel"], column="Channel"), "use either column or columns, not both"),
            (dict(value="Units"), "use either value or values, not both"),
            (dict(aggregation="max"), "aggregation applies to value="),
            (dict(values=None, value=Value("Units"), aggregation="max"), "aggregation applies only when value"),
            (dict(rows=[Field("Region", selected="North")]), "selected applies to report filters only"),
            (dict(filters=[Field("Channel", sort="ascending", sort_by="Sum of Revenue")]),
             "sort_by does not apply to report filters"),
            (dict(filters=[Field("Channel", selected="Retail", hide=["Online"])]),
             "use either selected or hide/items"),
        ):
            with self.subTest(options=options):
                self.assert_rejected(message, **options)

    def test_values(self):
        for options, message in (
            (dict(values=["Revenue", "Revenue"]), "'Sum of Revenue' is used more than once"),
            (dict(values=[Value("Revenue", name="X"), Value("Units", name="x")]), "'X' is used more than once"),
            (dict(values=[Value("Revenue", name="units")]), "must differ from the source field names"),
            (dict(values=[Value("Region", "sum")]), "sum requires numeric values in 'Region'; found 'North'"),
            (dict(values=[Value("Date", "average")]), "average requires numeric values in 'Date'"),
        ):
            with self.subTest(options=options):
                self.assert_rejected(message, **options)

    def test_items_and_sorting(self):
        for options, message in (
            (dict(rows=[Field("Region", hide=["East"])]), "field 'Region' has no item 'East'"),
            (dict(rows=[Field("Region", items=["North", 5])]), "field 'Region' has no item 5"),
            (dict(rows=[Field("Region", hide=[["North"]])]), "field 'Region' has no item"),
            (dict(rows=[Field("Units", hide=[10 ** 400])]), "field 'Units' has no item 1000"),
            (dict(filters={"Units": -10 ** 400}), "field 'Units' has no item -1000"),
            (dict(rows=[Field("Region", hide=["North", "South", "West"])]), "must keep at least one item visible"),
            (dict(filters={"Channel": "Wholesale"}), "field 'Channel' has no item 'Wholesale'"),
            (dict(rows=[Field("Region", sort="ascending", sort_by="Revenue")]),
             "sort_by 'Revenue' is not a value field; use one of: Sum of Revenue"),
            (dict(rows=[Field("Region", sort_by="Sum of Revenue")]), "sort_by needs sort="),
            (dict(rows=["Product"], filters=[Field("Region", hide=["North"]), {"name": "Channel", "selected": "Retail"}],
                  columns=[Field("Units", items=[1])]), "exclude every source record"),
        ):
            with self.subTest(options=options):
                self.assert_rejected(message, **options)

    def test_grouping(self):
        self.data["G1"] = "Years (Date)"
        for row in range(2, 12):
            self.data.cell(row, 7, row)
        for options, message in (
            (dict(rows=[Field("Region", group="years")]), "can only be grouped by date"),
            (dict(rows=[Field("Date", group=NumberGroup(5))]), "can only be grouped by number"),
            (dict(rows=[Field("Units", group=NumberGroup(1e-9))]), "would create"),
            (dict(rows=[Field("Date", group=["years", "months"], hide=["2025"])]), "need a single date group"),
            (dict(rows=[Field("Date", group=["years", "months"], sort="ascending", sort_by="Sum of Revenue")]),
             "sort_by needs a single date group"),
            (dict(source="Data!A1:G11", rows=[Field("Date", group="years")]),
             "needs the field name 'Years \\(Date\\)', which already exists"),
            (dict(rows=[Field("Date", group="years")], values=[Value("Revenue", name="years (date)")]),
             "needs the field name 'Years \\(Date\\)', which already exists"),
        ):
            with self.subTest(options=options):
                self.assert_rejected(message, **options)
        self.data["D5"] = None
        self.assert_rejected("can only be grouped by date", rows=[Field("Date", group="months")])
        self.data["D5"] = datetime(2025, 7, 9)
        self.data["E5"] = "seven"
        self.assert_rejected("can only be grouped by number", rows=[Field("Units", group=NumberGroup(2))])

    def test_placement(self):
        self.target["B3"] = "occupied"
        self.assert_rejected("would overwrite non-empty cells: B3")
        self.assert_rejected("would overwrite non-empty cells: J1", destination="I1", columns=["Channel"])
        # The filter rows and the blank row under them belong to the report.
        self.target["B3"] = None
        self.target["A2"] = "occupied"
        self.assert_rejected("would overwrite non-empty cells: A2", filters=["Channel"])
        self.assert_rejected("exceeds Excel worksheet limits", destination="XFD1")
        self.assert_rejected("source worksheet does not exist: '$", source="'!A1:F11")
        self.assert_rejected("exceeds Excel worksheet limits", destination="A1048573")
        self.target = self.data
        self.assert_rejected("must not overlap its source range", source="A1:F11", destination="F11")

    def test_source_headers_must_be_literal_text(self):
        for header in ("=A2", "#REF!"):
            with self.subTest(header=header):
                self.data["B1"] = header
                self.assert_rejected("formulas and Excel errors are unsupported in source cell Data!B1")

    def test_source_numbers_must_fit_excel(self):
        for number in (1e308, -1.7976931348623157e308, 10 ** 400):
            with self.subTest(number=number):
                self.data["F5"] = number
                self.assert_rejected("source cell Data!F5 is outside the range Excel supports")
        self.data["F5"] = float("inf")
        self.assert_rejected("source cell Data!F5 must contain a finite number")

    def test_number_group_over_an_unbounded_range(self):
        self.data["E2"], self.data["E3"] = -9e307, 9e307
        self.assert_rejected("the range of 'Units' is too wide to be grouped",
                             rows=[Field("Units", group=NumberGroup(1e300))])

    def test_broken_tables(self):
        table = Table(displayName="Sales", ref="A1:F11")
        self.data.add_table(table)

        def check(message):
            for source in (table, "Sales"):
                with self.subTest(source=source, message=message):
                    self.assert_rejected(message, source=source)

        table.ref = "A:F"
        check("table 'Sales' has an invalid range: A:F")
        table.ref = "A1:F11"
        table.totalsRowCount = 11
        check("table 'Sales' has no rows besides its totals row")
        table.totalsRowCount = None
        table.headerRowCount = 0
        check("table 'Sales' must have a header row")
        table.headerRowCount = 1
        table.name = None
        self.assert_rejected("the source table needs a name", source=table)

    def test_source_headers_are_unique_without_regard_to_case(self):
        self.data["B1"] = "REGION"
        self.assert_rejected("header")

    def test_a_valid_call_still_works_afterwards(self):
        self.assert_rejected("layout must be one of", layout="classic")
        table = add_pivot_table(self.target, source="Data!A1:F11", destination="A1", name="P",
                                rows=["Region"], values=["Revenue"])
        self.assertEqual(self.target._pivots, [table])
        self.assertEqual(self.target["B5"].value, 1170.5)
        self.assertEqual(self.target["J1"].value, "existing")


if __name__ == "__main__":
    unittest.main()
