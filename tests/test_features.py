"""Readable, hand-checked examples of each PivotTable feature.

``test_excel_reference.py`` proves the same features against desktop Excel on
a wider catalogue; the tests here spell the expected reports out so a reader
can see what each option does.
"""
from datetime import date, datetime
from io import BytesIO
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table

from openpyxl_pivots import ALL, Field, NumberGroup, PivotBuildError, Value, add_pivot_table, install

from cases import DATASETS

NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REVENUE_AND_UNITS = ["Revenue", Value("Units", "average")]


def workbook(dataset="sales"):
    headers, rows = DATASETS[dataset]
    wb = Workbook()
    data = wb.active
    data.title = "Data"
    data.append(headers)
    for record in rows:
        data.append(record)
    return wb, data, f"Data!A1:{chr(64 + len(headers))}{len(rows) + 1}"


def pivot(dataset="sales", destination="A1", **options):
    wb, _, source = workbook(dataset)
    target = wb.create_sheet("Pivot")
    options.setdefault("source", source)
    table = add_pivot_table(target, destination=destination, name="Report", **options)
    return wb, target, table


def grid(worksheet):
    return [list(row) for row in worksheet.iter_rows(values_only=True)]


def report(dataset="sales", **options):
    return grid(pivot(dataset, **options)[1])


def custom(headers, records, **options):
    """A report over ad-hoc data instead of one of the shared datasets."""
    wb = Workbook()
    data = wb.active
    data.title = "Data"
    data.append(headers)
    for record in records:
        data.append(record)
    target = wb.create_sheet("Pivot")
    source = (data, f"A1:{chr(64 + len(headers))}{len(records) + 1}")
    table = add_pivot_table(target, source=source, destination="A1", name="Report", **options)
    return wb, target, table


def _saved(wb):
    stream = BytesIO()
    wb.save(stream)
    return stream.getvalue()


def pivot_xml(wb, part="xl/pivotTables/pivotTable1.xml"):
    with ZipFile(BytesIO(_saved(wb))) as archive:
        return ET.fromstring(archive.read(part))


class LayoutTests(unittest.TestCase):
    def test_tabular_gives_each_row_field_a_column_and_subtotals_below(self):
        wb, target, table = pivot(rows=["Region", "Product"], columns=["Channel"], values=["Revenue"])
        self.assertEqual(grid(target), [
            ["Sum of Revenue", None, "Channel", None, None],
            ["Region", "Product", "Online", "Retail", "Grand Total"],
            ["North", "Widget", 120.5, 110.0, 230.5],
            [None, "Gadget", 150.25, 20.0, 170.25],
            ["North Total", None, 270.75, 130.0, 400.75],
            ["South", "Widget", 99.0, 80.0, 179.0],
            [None, "Gadget", 60.0, None, 60.0],
            ["South Total", None, 159.0, 80.0, 239.0],
            ["West", "Widget", 310.0, 95.0, 405.0],
            [None, "Gadget", 125.75, None, 125.75],
            ["West Total", None, 435.75, 95.0, 530.75],
            ["Grand Total", None, 865.5, 305.0, 1170.5],
        ])
        self.assertEqual(table.location.ref, "A1:E12")
        self.assertEqual((table.location.firstDataRow, table.location.firstDataCol), (2, 2))
        self.assertFalse(table.compact)
        self.assertFalse(table.outline)

    def test_outline_shows_the_subtotal_on_the_group_row(self):
        wb, target, table = pivot(
            rows=["Region", "Product"], columns=["Channel"], values=["Revenue"], layout="outline"
        )
        self.assertEqual(grid(target)[2:6], [
            ["North", None, 270.75, 130.0, 400.75],
            [None, "Widget", 120.5, 110.0, 230.5],
            [None, "Gadget", 150.25, 20.0, 170.25],
            ["South", None, 159.0, 80.0, 239.0],
        ])
        self.assertFalse(table.compact)
        self.assertTrue(table.outline)
        self.assertTrue(table.pivotFields[0].outline)
        self.assertFalse(table.pivotFields[0].compact)

    def test_compact_nests_every_row_field_in_one_column(self):
        wb, target, table = pivot(
            rows=["Region", "Product"], columns=["Channel"], values=["Revenue"], layout="compact"
        )
        self.assertEqual(grid(target), [
            ["Sum of Revenue", "Column Labels", None, None],
            ["Row Labels", "Online", "Retail", "Grand Total"],
            ["North", 270.75, 130.0, 400.75],
            ["Widget", 120.5, 110.0, 230.5],
            ["Gadget", 150.25, 20.0, 170.25],
            ["South", 159.0, 80.0, 239.0],
            ["Widget", 99.0, 80.0, 179.0],
            ["Gadget", 60.0, None, 60.0],
            ["West", 435.75, 95.0, 530.75],
            ["Widget", 310.0, 95.0, 405.0],
            ["Gadget", 125.75, None, 125.75],
            ["Grand Total", 865.5, 305.0, 1170.5],
        ])
        self.assertEqual(table.location.firstDataCol, 1)
        self.assertTrue(table.compact)
        self.assertTrue(table.outline)

    def test_two_column_fields_get_subtotal_columns(self):
        self.assertEqual(report(rows=["Region"], columns=["Channel", "Product"], values=["Revenue"]), [
            ["Sum of Revenue", "Channel", "Product", None, None, None, None, None],
            [None, "Online", None, "Online Total", "Retail", None, "Retail Total", "Grand Total"],
            ["Region", "Widget", "Gadget", None, "Widget", "Gadget", None, None],
            ["North", 120.5, 150.25, 270.75, 110.0, 20.0, 130.0, 400.75],
            ["South", 99.0, 60.0, 159.0, 80.0, None, 80.0, 239.0],
            ["West", 310.0, 125.75, 435.75, 95.0, None, 95.0, 530.75],
            ["Grand Total", 529.5, 336.0, 865.5, 285.0, 20.0, 305.0, 1170.5],
        ])

    def test_values_only_and_columns_only_reports(self):
        self.assertEqual(report(values=["Revenue"]), [["Sum of Revenue"], [1170.5]])
        self.assertEqual(report(columns=["Channel"], values=["Revenue"], layout="compact"), [
            [None, "Column Labels", None, None],
            [None, "Online", "Retail", "Grand Total"],
            ["Sum of Revenue", 865.5, 305.0, 1170.5],
        ])

    def test_empty_intersections_stay_blank_like_in_excel(self):
        for aggregation in ("sum", "count", "average", "max", "product", "stdDev"):
            with self.subTest(aggregation=aggregation):
                cells = report(rows=["Region", "Product"], columns=["Channel"],
                               values=[Value("Revenue", aggregation)])
                self.assertEqual(cells[6][:2], [None, "Gadget"])  # South / Gadget
                self.assertIsNone(cells[6][3])  # ... was never sold in Retail

    def test_header_and_total_rows_are_emphasised(self):
        _, target, _ = pivot(rows=["Region", "Product"], values=["Revenue"])
        self.assertTrue(target["A1"].font.bold)
        self.assertTrue(target["A4"].font.bold)   # North Total
        self.assertFalse(target["B2"].font.bold)
        self.assertTrue(target["A11"].font.bold)  # Grand Total
        self.assertEqual(target["A11"].value, "Grand Total")

    def test_columns_are_widened_but_never_narrowed(self):
        wb, _, source = workbook()
        target = wb.create_sheet("Pivot")
        target.column_dimensions["A"].width = 40
        target.column_dimensions["B"].width = 3
        add_pivot_table(target, source=source, destination="A1", name="P", rows=["Region"], values=["Revenue"])
        self.assertEqual(target.column_dimensions["A"].width, 40)
        self.assertGreater(target.column_dimensions["B"].width, 10)


class ValueTests(unittest.TestCase):
    def test_several_values_add_a_values_level_on_columns(self):
        wb, target, table = pivot(rows=["Region"], columns=["Channel"], values=REVENUE_AND_UNITS)
        self.assertEqual(grid(target), [
            [None, "Channel", "Values", None, None, None, None],
            [None, "Online", None, "Retail", None, "Total Sum of Revenue", "Total Average of Units"],
            ["Region", "Sum of Revenue", "Average of Units", "Sum of Revenue", "Average of Units", None, None],
            ["North", 270.75, 2.5, 130.0, 6.5, 400.75, 4.5],
            ["South", 159.0, 4.5, 80.0, 5.0, 239.0, 14 / 3],
            ["West", 435.75, 4.0, 95.0, 7.0, 530.75, 5.0],
            ["Grand Total", 865.5, 11 / 3, 305.0, 6.25, 1170.5, 4.7],
        ])
        self.assertEqual([field.x for field in table.colFields], [2, -2])
        self.assertEqual([(field.name, field.fld, field.subtotal) for field in table.dataFields],
                         [("Sum of Revenue", 5, "sum"), ("Average of Units", 4, "average")])

    def test_values_on_rows(self):
        wb, target, table = pivot(
            rows=["Region"], columns=["Channel"], values=REVENUE_AND_UNITS, values_on="rows"
        )
        self.assertEqual(grid(target), [
            [None, None, "Channel", None, None],
            ["Region", "Values", "Online", "Retail", "Grand Total"],
            ["North", "Sum of Revenue", 270.75, 130.0, 400.75],
            [None, "Average of Units", 2.5, 6.5, 4.5],
            ["South", "Sum of Revenue", 159.0, 80.0, 239.0],
            [None, "Average of Units", 4.5, 5.0, 14 / 3],
            ["West", "Sum of Revenue", 435.75, 95.0, 530.75],
            [None, "Average of Units", 4.0, 7.0, 5.0],
            ["Total Sum of Revenue", None, 865.5, 305.0, 1170.5],
            ["Total Average of Units", None, 11 / 3, 6.25, 4.7],
        ])
        self.assertTrue(table.dataOnRows)
        self.assertEqual([field.x for field in table.rowFields], [0, -2])

    def test_values_on_rows_changes_nothing_for_a_single_value(self):
        self.assertEqual(
            report(rows=["Region"], values=["Revenue"], values_on="rows"),
            report(rows=["Region"], values=["Revenue"]),
        )

    def test_value_spellings(self):
        expected = report(rows=["Region"], values=[Value("Units", "max")])
        self.assertEqual(expected[1], ["North", 9])
        for spelling in (("Units", "max"), [("Units", "max")], {"field": "Units", "aggregation": "max"},
                         Value("Units", "max")):
            with self.subTest(spelling=spelling):
                self.assertEqual(report(rows=["Region"], values=spelling), expected)
        self.assertEqual(report(row="Region", value="Units", aggregation="max"), expected)

    def test_the_same_field_can_be_summarised_several_times(self):
        cells = report(rows=["Region"], values=[
            Value("Revenue", "min", name="Lowest"),
            Value("Revenue", "max", name="Highest"),
            Value("Revenue", "count", name="Orders"),
        ])
        self.assertEqual(cells[1], ["Region", "Lowest", "Highest", "Orders"])
        self.assertEqual(cells[2], ["North", 20.0, 150.25, 4])
        self.assertEqual(cells[-1], ["Grand Total", 20.0, 310.0, 10])

    def test_a_field_can_be_on_an_axis_and_in_the_values(self):
        wb, target, table = pivot(rows=["Region"], values=[Value("Region", "count")])
        self.assertEqual(grid(target), [
            ["Region", "Count of Region"], ["North", 4], ["South", 3], ["West", 3], ["Grand Total", 10],
        ])
        field = table.pivotFields[0]
        self.assertEqual(field.axis, "axisRow")
        self.assertTrue(field.dataField)

    def test_number_formats(self):
        wb, target, table = pivot(rows=["Region"], values=[
            Value("Revenue", number_format="#,##0.00"),
            Value("Units", number_format='0" pcs"'),
        ])
        self.assertEqual(target["B3"].number_format, "#,##0.00")
        self.assertEqual(target["C3"].number_format, '0" pcs"')
        self.assertEqual(target["B6"].number_format, "#,##0.00")  # grand total
        self.assertEqual(target["A3"].number_format, "General")
        built_in, custom = (field.numFmtId for field in table.dataFields)
        self.assertEqual(built_in, 4)
        self.assertGreaterEqual(custom, 164)
        stream = BytesIO()
        wb.save(stream)
        with ZipFile(stream) as archive:
            styles = ET.fromstring(archive.read("xl/styles.xml"))
        codes = {fmt.get("numFmtId"): fmt.get("formatCode") for fmt in styles.findall("x:numFmts/x:numFmt", NS)}
        self.assertEqual(codes[str(custom)], '0" pcs"')

    def test_show_values_as_percentages(self):
        wb, target, table = pivot(
            rows=["Region"], columns=["Channel"], values=[Value("Revenue", show_as="percent_of_row")]
        )
        cells = grid(target)
        self.assertAlmostEqual(cells[2][1], 270.75 / 400.75)
        self.assertAlmostEqual(cells[2][2], 130.0 / 400.75)
        self.assertEqual(cells[2][3], 1.0)
        self.assertAlmostEqual(cells[5][1], 865.5 / 1170.5)
        self.assertEqual(table.dataFields[0].showDataAs, "percentOfRow")
        self.assertEqual(target["B3"].number_format, "0.00%")
        self.assertEqual(table.dataFields[0].numFmtId, 10)

        total = report(rows=["Region"], columns=["Channel"], values=[Value("Revenue", show_as="percentOfTotal")])
        self.assertAlmostEqual(total[2][1], 270.75 / 1170.5)
        self.assertEqual(total[5][3], 1.0)
        column = report(rows=["Region"], columns=["Channel"], values=[Value("Revenue", show_as="percentOfCol")])
        self.assertAlmostEqual(column[2][1], 270.75 / 865.5)
        self.assertEqual(column[5][1:], [1.0, 1.0, 1.0])

    def test_standard_deviation_of_a_single_value_is_an_error_cell(self):
        wb, target, _ = pivot("sparse", rows=["Key"], values=[
            Value("Amount", "stdDev"), Value("Amount", "varp"), Value("Amount", "count"),
        ])
        cells = {row[0]: row[1:] for row in grid(target)}
        self.assertEqual(cells["single"], ["#DIV/0!", 0.0, 1])
        self.assertEqual(target["B4"].data_type, "e")
        self.assertEqual(cells["allblank"], [None, None, None])
        self.assertAlmostEqual(cells["two"][0], 2 ** 0.5)

    def test_summaries_too_large_for_a_number_are_num_errors(self):
        wb, target, _ = pivot("edge", rows=["Key"], values=[Value("Big", "product"), Value("Huge", "sum")])
        self.assertEqual(grid(target)[2:], [
            ["a", "#NUM!", 2.0],  # 1e200 * 1e200
            ["b", 1e200, 1.0],
            ["c", 2.0, 1.0],
            ["d", 0.0, 1.0],
            ["e", 1e200, 1.0],
            ["f", 12.0, "#NUM!"],  # 9e307 + 9e307
            ["g", 1e200, 1.0],
            ["Grand Total", "#NUM!", "#NUM!"],
        ])
        self.assertEqual((target["B3"].data_type, target["C8"].data_type), ("e", "e"))
        load_workbook(BytesIO(_saved(wb)))  # no "inf" or "nan" reaches the file

    def test_a_share_of_a_total_without_numbers_is_a_division_by_zero(self):
        # Rows a, c and d and column z have records, but only blank amounts.
        cells = report("blanks", rows=["Key"], columns=["Part"], values=[Value("Amount", show_as="percentOfCol")])
        self.assertEqual(cells[2:], [
            ["a", 0.0, 0.0, "#DIV/0!", 0.0],
            ["b", 1.0, 1.0, "#DIV/0!", 1.0],
            ["c", 0.0, 0.0, "#DIV/0!", 0.0],
            ["d", 0.0, 0.0, "#DIV/0!", 0.0],
            ["Grand Total", 1.0, 1.0, "#DIV/0!", 1.0],
        ])
        cells = report("blanks", rows=["Key"], columns=["Part"], values=[Value("Amount", show_as="percentOfRow")])
        self.assertEqual(cells[2:4], [
            ["a", "#DIV/0!", "#DIV/0!", "#DIV/0!", "#DIV/0!"],
            ["b", 1 / 6, 5 / 6, 0.0, 1.0],
        ])

    def test_a_share_too_large_for_a_number_is_a_num_error(self):
        # Row "a" holds 9e307, -9e307 and 1e-300: its total is 1e-300.
        cells = report("cancel", rows=["Key"], columns=["Part"], values=[Value("Amount", show_as="percentOfRow")])
        self.assertEqual(cells[2:], [
            ["a", "#NUM!", "#NUM!", 1.0, 1.0],
            ["b", 0.25, 0.25, 0.5, 1.0],
            ["Grand Total", 2.25e307, -2.25e307, 0.5, 1.0],
        ])

    def test_an_empty_cell_caption_spelled_like_an_error_stays_text(self):
        wb, target, _ = pivot(rows=["Region", "Product"], columns=["Channel"],
                              values=[Value("Revenue", "stdDev")], missing_caption="#DIV/0!")
        # North/Widget/Retail has one record: a real error. South/Gadget was
        # never sold in Retail: the caption.
        self.assertEqual((target["D3"].value, target["D3"].data_type), ("#DIV/0!", "e"))
        self.assertEqual((target["D7"].value, target["D7"].data_type), ("#DIV/0!", "s"))


class TotalsTests(unittest.TestCase):
    def test_grand_totals_can_be_switched_off(self):
        wb, target, table = pivot(
            rows=["Region"], columns=["Channel"], values=["Revenue"],
            grand_total_row=False, grand_total_column=False,
        )
        self.assertEqual(grid(target), [
            ["Sum of Revenue", "Channel", None],
            ["Region", "Online", "Retail"],
            ["North", 270.75, 130.0],
            ["South", 159.0, 80.0],
            ["West", 435.75, 95.0],
        ])
        # OOXML names these the other way round: rowGrandTotals is the bottom row.
        self.assertFalse(table.rowGrandTotals)
        self.assertFalse(table.colGrandTotals)
        self.assertEqual([item.t for item in table.rowItems], ["data"] * 3)

    def test_one_grand_total_at_a_time(self):
        no_row = report(rows=["Region"], columns=["Channel"], values=["Revenue"], grand_total_row=False)
        self.assertEqual(no_row[-1], ["West", 435.75, 95.0, 530.75])
        no_column = report(rows=["Region"], columns=["Channel"], values=["Revenue"], grand_total_column=False)
        self.assertEqual(no_column[-1], ["Grand Total", 865.5, 305.0])

    def test_subtotals_off(self):
        wb, target, table = pivot(rows=["Region", "Product"], values=["Revenue"], subtotals=False)
        self.assertEqual([row[0] for row in grid(target)],
                         ["Region", "North", None, "South", None, "West", None, "Grand Total"])
        self.assertFalse(table.pivotFields[0].defaultSubtotal)

    def test_subtotals_per_field(self):
        cells = report(rows=[Field("Region", subtotal=False), "Product", "Channel"], values=["Revenue"])
        labels = [label for row in cells for label in row[:3] if isinstance(label, str) and "Total" in label]
        self.assertEqual(labels, ["Widget Total", "Gadget Total"] * 3 + ["Grand Total"])

    def test_subtotals_at_the_bottom_of_compact_groups(self):
        cells = report(rows=["Region", "Product"], values=["Revenue"], layout="compact", subtotals="bottom")
        self.assertEqual(cells[1:5], [
            ["North", None], ["Widget", 230.5], ["Gadget", 170.25], ["North Total", 400.75],
        ])
        top = report(rows=["Region", "Product"], values=["Revenue"], layout="compact", subtotals="top")
        self.assertEqual(top[1:4], [["North", 400.75], ["Widget", 230.5], ["Gadget", 170.25]])

    def test_captions(self):
        wb, target, table = pivot(
            rows=["Region"], columns=["Channel"], values=["Revenue"], layout="compact",
            row_header_caption="Regions", column_header_caption="Channels",
            grand_total_caption="Everything",
        )
        cells = grid(target)
        self.assertEqual(cells[0], ["Sum of Revenue", "Channels", None, None])
        self.assertEqual(cells[1], ["Regions", "Online", "Retail", "Everything"])
        self.assertEqual(cells[-1][0], "Everything")
        self.assertEqual(table.rowHeaderCaption, "Regions")
        self.assertEqual(table.colHeaderCaption, "Channels")
        self.assertEqual(table.grandTotalCaption, "Everything")

    def test_missing_caption_fills_empty_cells(self):
        wb, target, table = pivot(
            rows=["Region", "Product"], columns=["Channel"], values=["Revenue"], missing_caption="n/a"
        )
        self.assertEqual(grid(target)[6], [None, "Gadget", 60.0, "n/a", 60.0])
        self.assertEqual(target["D7"].data_type, "s")
        self.assertEqual(table.missingCaption, "n/a")

    def test_number_like_missing_captions_become_numbers_as_in_excel(self):
        for caption, shown in (("-", 0.0), ("007", 7.0), ("-5", -5.0), (" ", 0.0)):
            with self.subTest(caption=caption):
                wb, target, table = pivot(
                    rows=["Region", "Product"], columns=["Channel"], values=["Revenue"],
                    missing_caption=caption,
                )
                self.assertEqual(target["D7"].value, shown)
                self.assertEqual(target["D7"].data_type, "n")
                self.assertEqual(table.missingCaption, caption)


class FilterTests(unittest.TestCase):
    def test_report_filter_showing_all_items(self):
        wb, target, table = pivot(rows=["Region"], values=["Revenue"], filters=["Channel"], destination="B2")
        self.assertEqual([[cell.value for cell in row] for row in target["B2:C8"]], [
            ["Channel", "(All)"],
            [None, None],
            ["Region", "Sum of Revenue"],
            ["North", 400.75],
            ["South", 239.0],
            ["West", 530.75],
            ["Grand Total", 1170.5],
        ])
        self.assertEqual(table.location.ref, "B4:C8")
        self.assertEqual((table.location.rowPageCount, table.location.colPageCount), (1, 1))
        self.assertEqual([(page.fld, page.item) for page in table.pageFields], [(2, None)])
        self.assertEqual(table.pivotFields[2].axis, "axisPage")

    def test_filter_on_one_item(self):
        for spelling in ({"Channel": "Retail"}, [Field("Channel", selected="Retail")]):
            with self.subTest(spelling=spelling):
                wb, target, table = pivot(rows=["Region"], values=["Revenue"], filters=spelling)
                self.assertEqual(grid(target), [
                    ["Channel", "Retail"],
                    [None, None],
                    ["Region", "Sum of Revenue"],
                    ["North", 130.0],
                    ["South", 80.0],
                    ["West", 95.0],
                    ["Grand Total", 305.0],
                ])
                page = table.pageFields[0]
                self.assertEqual(table.pivotFields[2].items[page.item].x, 1)  # Retail is shared item 1

    def test_filter_on_several_items(self):
        wb, target, table = pivot(
            rows=["Product"], values=["Revenue"], filters=[Field("Region", items=["North", "West"])]
        )
        cells = grid(target)
        self.assertEqual(cells[0], ["Region", "(Multiple Items)"])
        self.assertEqual(cells[3:], [["Widget", 635.5], ["Gadget", 296.0], ["Grand Total", 931.5]])
        field = table.pivotFields[0]
        self.assertTrue(field.multipleItemSelectionAllowed)
        self.assertEqual([bool(item.h) for item in field.items if item.t != "default"], [False, True, False])
        self.assertIsNone(table.pageFields[0].item)

    def test_several_filters_stack_above_the_report(self):
        wb, target, table = pivot(
            rows=["Region"], values=["Revenue"], filters=[Field("Product", hide=["Gadget"]), "Channel"]
        )
        cells = grid(target)
        self.assertEqual(cells[:4], [
            ["Product", "Widget"], ["Channel", "(All)"], [None, None], ["Region", "Sum of Revenue"],
        ])
        self.assertEqual(cells[-1], ["Grand Total", 814.5])
        self.assertEqual(table.location.ref, "A4:B8")
        self.assertEqual(table.location.rowPageCount, 2)

    def test_filter_wider_than_the_report_is_checked_for_free_space(self):
        wb, _, source = workbook()
        target = wb.create_sheet("Pivot")
        target["B1"] = "taken"
        with self.assertRaisesRegex(PivotBuildError, "overwrite non-empty cells: B1"):
            add_pivot_table(target, source=source, destination="A1", name="P",
                            values=["Revenue"], filters=["Channel"])
        self.assertEqual(target._pivots, [])

    def test_hidden_row_items_drop_out_of_the_totals(self):
        wb, target, table = pivot(rows=[Field("Region", hide=["South"])], columns=["Channel"], values=["Revenue"])
        self.assertEqual(grid(target)[2:], [
            ["North", 270.75, 130.0, 400.75],
            ["West", 435.75, 95.0, 530.75],
            ["Grand Total", 706.5, 225.0, 931.5],
        ])
        items = table.pivotFields[0].items
        self.assertEqual([(item.x, bool(item.h)) for item in items if item.t != "default"],
                         [(0, False), (1, True), (2, False)])

    def test_items_keeps_only_the_named_items(self):
        self.assertEqual(
            report(rows=[Field("Region", items=["West", "North"])], values=["Revenue"]),
            [["Region", "Sum of Revenue"], ["North", 400.75], ["West", 530.75], ["Grand Total", 931.5]],
        )

    def test_blank_and_typed_items_can_be_hidden(self):
        cells = report("mixed", rows=[Field("Label", hide=[None, True, 10])], values=[Value("Count", "count")])
        labels = [row[0] for row in cells[1:-1]]
        self.assertNotIn("(blank)", labels)
        self.assertNotIn("TRUE", labels)
        self.assertNotIn(10, labels)
        self.assertIn("FALSE", labels)
        self.assertIn(2, labels)

    def test_item_names_match_like_excel_without_regard_to_case(self):
        self.assertEqual(
            report(rows=[Field("Region", items=["WEST"])], values=["Revenue"])[1], ["West", 530.75]
        )

    def test_filter_on_a_column_called_name(self):
        headers = ["name", "Region", "V"]
        records = [("Alice", "North", 1), ("Bob", "North", 2), ("Alice", "South", 4)]
        wb, target, _ = custom(headers, records, rows=["Region"], values=["V"], filters={"name": "Alice"})
        self.assertEqual(grid(target), [
            ["name", "Alice"], [None, None], ["Region", "Sum of V"],
            ["North", 1.0], ["South", 4.0], ["Grand Total", 5.0],
        ])
        wb, target, _ = custom(headers, records, values=["V"], filters={"name": "Alice", "Region": "South"})
        self.assertEqual(grid(target), [
            ["name", "Alice"], ["Region", "South"], [None, None], ["Sum of V", None], [4.0, None],
        ])
        # Next to field options, "name" still names the field.
        wb, target, _ = custom(headers, records, values=["V"], filters={"name": "Region", "selected": "North"})
        self.assertEqual(grid(target)[0], ["Region", "North"])

    def test_a_selected_date_keeps_the_source_number_format(self):
        wb, data, source = workbook()
        for row in range(2, 12):
            data.cell(row, 4).number_format = "dd/mm/yyyy"
        target = wb.create_sheet("Pivot")
        add_pivot_table(target, source=source, destination="A1", name="P", rows=["Region"],
                        values=["Revenue"], filters={"Date": datetime(2025, 2, 3)})
        self.assertEqual(target["B1"].value, datetime(2025, 2, 3))
        self.assertEqual(target["B1"].number_format, "dd/mm/yyyy")
        self.assertEqual(grid(target)[3:], [["South", 80.0], ["Grand Total", 80.0]])


class SortTests(unittest.TestCase):
    def test_source_order_is_the_default(self):
        wb, target, table = pivot(rows=["Region"], values=["Revenue"])
        self.assertEqual([row[0] for row in grid(target)[1:-1]], ["North", "South", "West"])
        self.assertEqual(table.pivotFields[0].sortType, "manual")

    def test_sort_labels(self):
        wb, target, table = pivot(rows=["Product"], columns=[Field("Channel", sort="descending")],
                                  values=["Revenue"], sort="ascending")
        cells = grid(target)
        self.assertEqual(cells[1], ["Product", "Retail", "Online", "Grand Total"])
        self.assertEqual([row[0] for row in cells[2:]], ["Gadget", "Widget", "Grand Total"])
        self.assertEqual(table.pivotFields[1].sortType, "ascending")
        self.assertEqual(table.pivotFields[2].sortType, "descending")
        # Items are stored in display order and point at the shared items.
        self.assertEqual([item.x for item in table.pivotFields[1].items if item.t != "default"], [1, 0])

    def test_sort_by_value(self):
        wb, target, table = pivot(
            rows=[Field("Region", sort="descending", sort_by="Sum of Revenue")], values=["Revenue"]
        )
        self.assertEqual(grid(target)[1:], [
            ["West", 530.75], ["North", 400.75], ["South", 239.0], ["Grand Total", 1170.5],
        ])
        scope = table.pivotFields[0].autoSortScope
        self.assertIsNotNone(scope)
        root = pivot_xml(wb)
        reference = root.find("x:pivotFields/x:pivotField/x:autoSortScope/x:pivotArea/x:references/x:reference", NS)
        self.assertEqual(reference.get("field"), "4294967294")  # the data field

    def test_sort_inner_field_by_value_within_each_group(self):
        cells = report(rows=["Region", Field("Product", sort="ascending", sort_by="Sum of Revenue")],
                       values=["Revenue"], layout="compact")
        self.assertEqual(cells[1:4], [["North", 400.75], ["Gadget", 170.25], ["Widget", 230.5]])

    def test_mixed_labels_sort_like_excel(self):
        ascending = [row[0] for row in report("mixed", rows=[Field("Label", sort="ascending")],
                                              values=["Count"])[1:-1]]
        self.assertEqual(ascending, [2, 10, "a", "a10", "A2", "b", "-x", "FALSE", "TRUE", "(blank)"])
        descending = [row[0] for row in report("mixed", rows=[Field("Label", sort="descending")],
                                               values=["Count"])[1:-1]]
        self.assertEqual(descending, ascending[::-1])

    def test_month_and_weekday_names_sort_in_calendar_order(self):
        months = [row[0] for row in report("calendar", rows=[Field("Month", sort="ascending")],
                                           values=["Amount"])[1:-1]]
        self.assertEqual(months, [5, "Jan", "feb", "Mar", "May", "Jun", "Sep", "Dec", "apple", "zebra"])
        days = report("calendar", columns=[Field("Weekday", sort="ascending")], values=["Amount"])[1][1:-1]
        self.assertEqual(days, ["Sunday", "monday", "Wednesday", "Friday", "Saturday", "apple", "zebra"])

    def test_dates_before_1970_sort(self):
        cells = report("edge", rows=[Field("Born", sort="descending")], values=["Amount"])
        self.assertEqual([row[0] for row in cells[1:-1]], [
            datetime(1999, 1, 1), datetime(1965, 5, 1), datetime(1950, 1, 1), datetime(1930, 7, 4),
        ])

    def test_sort_by_value_counts_an_empty_cell_as_zero(self):
        def by_amount(sort):
            return [Field("Key", sort=sort, sort_by="Sum of Amount", hide=["d", "g"])]

        self.assertEqual(report("edge", rows=by_amount("descending"), values=["Amount"])[1:-1],
                         [["f", 16.0], ["c", 5.0], ["a", 3.0], ["b", None], ["e", -3.0]])
        self.assertEqual(report("edge", rows=by_amount("ascending"), values=["Amount"])[1:-1],
                         [["e", -3.0], ["b", None], ["a", 3.0], ["c", 5.0], ["f", 16.0]])

    def test_sort_by_value_puts_errors_last_either_way(self):
        def labels(sort):
            rows = [Field("Key", sort=sort, sort_by="StdDev of Amount", items=["a", "b", "c", "f"])]
            return [row[0] for row in report("edge", rows=rows, values=[Value("Amount", "stdDev")])[1:-1]]

        # a 0.71, b empty, c #DIV/0! (one number), f 1.41
        self.assertEqual(labels("ascending"), ["b", "a", "f", "c"])
        self.assertEqual(labels("descending"), ["f", "a", "b", "c"])


class GroupTests(unittest.TestCase):
    def test_group_dates_by_month(self):
        wb, target, table = pivot(rows=[Field("Date", group="months")], values=["Revenue"])
        self.assertEqual(grid(target), [
            ["Months (Date)", "Sum of Revenue"],
            ["Jan", 230.5], ["Feb", 230.25], ["Mar", 224.75], ["Jul", 95.0],
            ["Aug", 20.0], ["Nov", 60.0], ["Dec", 310.0],
            ["Grand Total", 1170.5],
        ])
        # Like Excel, the date field keeps its dates and a grouped field is
        # appended to the cache.
        self.assertEqual([field.name for field in table.cache.cacheFields][6:], ["Months (Date)"])
        self.assertEqual(table.cache.cacheFields[3].fieldGroup.par, 6)
        field = table.cache.cacheFields[6]
        self.assertFalse(field.databaseField)
        self.assertEqual(field.fieldGroup.base, 3)
        self.assertEqual(field.fieldGroup.rangePr.groupBy, "months")
        self.assertEqual(field.fieldGroup.rangePr.startDate, datetime(2025, 1, 15))
        self.assertEqual(field.fieldGroup.rangePr.endDate, datetime(2026, 12, 25))
        labels = [item.v for item in field.fieldGroup.groupItems.s]
        self.assertEqual(labels[:2] + labels[-2:], ["<1/15/2025", "Jan", "Dec", ">12/25/2026"])
        self.assertEqual([field.x for field in table.rowFields], [6])

    def test_group_dates_by_year_quarter_and_month(self):
        wb, target, table = pivot(
            rows=[Field("Date", group=["months", "years", "quarters"])], values=["Revenue"], layout="compact"
        )
        self.assertEqual(grid(target)[:9], [
            ["Row Labels", "Sum of Revenue"],
            ["2025", 505.75],
            ["Qtr1", 350.75],
            ["Jan", 120.5],
            ["Feb", 230.25],
            ["Qtr3", 95.0],
            ["Jul", 95.0],
            ["Qtr4", 60.0],
            ["Nov", 60.0],
        ])
        names = [field.name for field in table.cache.cacheFields]
        self.assertEqual(names[6:], ["Months (Date)", "Quarters (Date)", "Years (Date)"])
        # Excel nests years > quarters > months whatever order was asked for.
        self.assertEqual([field.x for field in table.rowFields], [8, 7, 6])
        for extra in table.cache.cacheFields[6:]:
            self.assertFalse(extra.databaseField)
            self.assertEqual(extra.fieldGroup.base, 3)
        self.assertEqual(table.cache.cacheFields[3].fieldGroup.par, 8)
        root = pivot_xml(wb, "xl/pivotCache/pivotCacheRecords1.xml")
        self.assertEqual(len(root[0]), 6)  # records hold the six source fields only

    def test_date_groups_on_columns(self):
        cells = report(rows=["Region"], columns=[Field("Date", group="years")], values=["Revenue"])
        self.assertEqual(cells[:3], [
            ["Sum of Revenue", "Years (Date)", None, None],
            ["Region", "2025", "2026", "Grand Total"],
            ["North", 270.75, 130.0, 400.75],
        ])

    def test_sorted_group_fields_use_text_order_like_excel(self):
        days = report(rows=[Field("Date", group=["months", "days"], sort="ascending")],
                      values=["Revenue"], subtotals=False)
        self.assertEqual(days[1:5], [
            ["Jan", "15-Jan", 120.5], [None, "5-Jan", 110.0], ["Feb", "20-Feb", 150.25], [None, "3-Feb", 80.0],
        ])
        sizes = report("calendar", rows=[Field("Size", group=NumberGroup(10), sort="ascending")],
                       values=["Amount"])
        self.assertEqual([row[0] for row in sizes[1:-1]],
                         ["101-110", "1-10", "11-20", "21-30", "31-40", "51-60", "91-100"])

    def test_group_numbers(self):
        wb, target, table = pivot("calendar", rows=[Field("Size", group=NumberGroup(10))], values=["Amount"])
        self.assertEqual(grid(target), [
            ["Size", "Sum of Amount"],
            ["1-10", 130.0], ["11-20", 70.0], ["21-30", 50.0], ["31-40", 80.0],
            ["51-60", 70.0], ["91-100", 90.0], ["101-110", 60.0],
            ["Grand Total", 550.0],
        ])
        group = table.cache.cacheFields[2].fieldGroup
        self.assertEqual(group.base, 2)
        self.assertEqual((group.rangePr.startNum, group.rangePr.endNum, group.rangePr.groupInterval),
                         (1, 104, 10))
        labels = [item.v for item in group.groupItems.s]
        self.assertEqual(labels[0], "<1")
        self.assertEqual(labels[-1], ">111")
        self.assertEqual(len(labels), 13)

    def test_group_numbers_with_explicit_bounds(self):
        cells = report("mixed", rows=[Field("Count", group=NumberGroup(10, start=0, end=20))],
                       values=[Value("Amount", "count")])
        self.assertEqual([row[0] for row in cells], ["Count", "0-9", "10-20", ">20", "Grand Total"])
        floats = report("mixed", rows=[Field("Score", group=NumberGroup(2.5, start=0, end=10))],
                        values=[Value("Count", "count")])
        self.assertEqual([row[0] for row in floats[1:-1]], ["0-2.5", "2.5-5", "5-7.5", "7.5-10", ">10"])

    def test_grouped_filter_field(self):
        cells = report(rows=["Region"], values=["Revenue"],
                       filters=[Field("Date", group="years", selected="2026")])
        self.assertEqual(cells[0], ["Years (Date)", "2026"])
        self.assertEqual(cells[-1], ["Grand Total", 664.75])

    def test_grouping_rejects_unsuitable_fields(self):
        for field, message in (
            (Field("Region", group="months"), "every value is a date"),
            (Field("Region", group=NumberGroup(5)), "every value is a number"),
            (Field("Units", group=NumberGroup(5, start=50, end=60)), None),
        ):
            with self.subTest(field=field):
                if message is None:
                    cells = report(rows=[field], values=["Revenue"])
                    self.assertEqual(cells[1][0], "<50")
                    continue
                with self.assertRaisesRegex(PivotBuildError, message):
                    report(rows=[field], values=["Revenue"])

    def test_group_numbers_with_blank_cells(self):
        # Excel puts blank cells in the first range: "(blank)" when the start
        # is automatic, "<start or (blank)" when it is given.
        flipper = [Field("Flipper", group=NumberGroup(10))]
        wb, target, table = pivot("lengths", rows=flipper, values=[Value("Species", "count")])
        self.assertEqual(grid(target), [
            ["Flipper", "Count of Species"],
            ["(blank)", 2], ["172-181", 2], ["182-191", 2], ["192-201", 2],
            ["212-221", 1], ["222-231", 1], ["Grand Total", 10],
        ])
        # The "(blank)" item holds data, so it is listed like any other item.
        self.assertEqual([item.x for item in table.pivotFields[2].items][:7], list(range(7)))
        explicit = [Field("Flipper", group=NumberGroup(10, start=180, end=239))]
        cells = report("lengths", rows=explicit, values=[Value("Species", "count")])
        self.assertEqual(cells[1], ["<180 or (blank)", 3])
        self.assertEqual(cells[-1], ["Grand Total", 10])

    def test_blank_number_groups_in_the_cache(self):
        wb, _, _ = pivot("lengths", rows=[Field("Flipper", group=NumberGroup(10, start=180, end=239))],
                         values=["Mass"])
        root = pivot_xml(wb, "xl/pivotCache/pivotCacheDefinition1.xml")
        field = root.findall("x:cacheFields/x:cacheField", NS)[2]
        shared = field.find("x:sharedItems", NS)
        # The attributes Excel writes for a grouped number field with blanks.
        for name, value in (("containsBlank", "1"), ("containsString", "0"), ("containsNumber", "1"),
                            ("containsInteger", "1"), ("minValue", "172"), ("maxValue", "230")):
            self.assertEqual(shared.get(name), value, name)
        self.assertEqual(len(shared.findall("x:m", NS)), 1)
        range_pr = field.find("x:fieldGroup/x:rangePr", NS)
        self.assertEqual(
            (range_pr.get("autoStart"), range_pr.get("autoEnd"), range_pr.get("startNum"),
             range_pr.get("endNum"), range_pr.get("groupInterval")),
            ("0", "0", "180", "239", "10"),
        )
        labels = [item.get("v") for item in field.findall("x:fieldGroup/x:groupItems/x:s", NS)]
        self.assertEqual(labels[0], "<180 or (blank)")
        self.assertEqual(labels[-1], ">240")
        # The blank's index in the records points at the <m/> shared item.
        records = pivot_xml(wb, "xl/pivotCache/pivotCacheRecords1.xml")
        third = records.findall("x:r", NS)[2]
        self.assertEqual(third.findall("x:x", NS)[2].get("v"), "2")

    def test_none_names_the_number_group_holding_blank_cells(self):
        def flipper(**options):
            return Field("Flipper", group=NumberGroup(20), **options)

        count = [Value("Island", "count")]
        cells = report("lengths", rows=["Species"], values=count, filters=[flipper(selected=None)])
        self.assertEqual(cells[0], ["Flipper", "(blank)"])
        self.assertEqual(cells[-1], ["Grand Total", 2])
        by_label = report("lengths", rows=["Species"], values=count, filters=[flipper(selected="(blank)")])
        self.assertEqual(by_label, cells)
        hidden = report("lengths", rows=[Field("Flipper", group=NumberGroup(10, start=180, end=239),
                                               hide=[None])], values=count)
        self.assertEqual(hidden[1][0], "180-189")
        self.assertEqual(hidden[-1], ["Grand Total", 7])
        explicit = report("lengths", rows=[Field("Flipper", group=NumberGroup(10, start=180, end=239),
                                                 items=["<180 or (blank)"])], values=count)
        self.assertEqual(explicit[1:], [["<180 or (blank)", 3], ["Grand Total", 3]])
        # Without blank cells there is no such item.
        with self.assertRaisesRegex(PivotBuildError, "has no item None"):
            report("mixed", rows=[Field("Count", group=NumberGroup(5), hide=[None])],
                   values=[Value("Amount", "count")])

    def test_group_items_are_named_like_any_other_item(self):
        cells = report(rows=[Field("Date", group="months", hide=["Jan", "dec"])], values=["Revenue"])
        self.assertEqual(cells[1:], [
            ["Feb", 230.25], ["Mar", 224.75], ["Jul", 95.0], ["Aug", 20.0], ["Nov", 60.0],
            ["Grand Total", 630.0],
        ])
        cells = report(rows=["Region"], values=["Revenue"],
                       filters=[Field("Date", group="quarters", selected="qtr1")])
        self.assertEqual(cells, [
            ["Quarters (Date)", "Qtr1"], [None, None], ["Region", "Sum of Revenue"],
            ["North", 380.75], ["South", 179.0], ["West", 125.75], ["Grand Total", 685.5],
        ])

    def test_values_outside_explicit_bounds_get_items_of_their_own(self):
        def size(**options):
            return [Field("Size", group=NumberGroup(10, start=0, end=20), **options)]

        wb, target, table = pivot("edge", rows=size(), values=["Amount"])
        self.assertEqual(grid(target), [
            ["Size", "Sum of Amount"],
            ["<0", 5.0], ["0-9", 17.0], ["10-20", 2.0], [">20", -3.0],
            ["Grand Total", 21.0],
        ])
        self.assertEqual([item.h for item in table.pivotFields[5].items], [None] * 5)
        wb, target, table = pivot("edge", rows=size(hide=[">20"]), values=["Amount"])
        self.assertEqual(grid(target)[1:], [["<0", 5.0], ["0-9", 17.0], ["10-20", 2.0], ["Grand Total", 24.0]])
        self.assertEqual([item.h for item in table.pivotFields[5].items], [None, None, None, True, None])
        self.assertEqual(report("edge", rows=size(items=["0-9"]), values=["Amount"])[1:],
                         [["0-9", 17.0], ["Grand Total", 17.0]])


class SourceTests(unittest.TestCase):
    expected = [["Region", "Sum of Revenue"], ["North", 400.75], ["South", 239.0],
                ["West", 530.75], ["Grand Total", 1170.5]]

    def build(self, source_for):
        wb, data, _ = workbook()
        target = wb.create_sheet("Pivot")
        table = add_pivot_table(target, source=source_for(wb, data), destination="A1", name="P",
                                rows=["Region"], values=["Revenue"])
        self.assertEqual(grid(target), self.expected)
        return wb, table.cache.cacheSource.worksheetSource

    def test_range_spellings(self):
        for source in ("Data!A1:F11", "Data!$A$1:$F$11", "'Data'!A1:F11"):
            with self.subTest(source=source):
                _, worksheet_source = self.build(lambda wb, data: source)
                self.assertEqual((worksheet_source.sheet, worksheet_source.ref), ("Data", "A1:F11"))
        _, worksheet_source = self.build(lambda wb, data: (data, "A1:F11"))
        self.assertEqual((worksheet_source.sheet, worksheet_source.ref), ("Data", "A1:F11"))

    def test_table_by_name_or_object(self):
        def by_name(wb, data):
            data.add_table(Table(displayName="Sales", ref="A1:F11"))
            return "Sales"

        def by_object(wb, data):
            table = Table(displayName="Sales", ref="A1:F11")
            data.add_table(table)
            return table

        for source_for in (by_name, by_object):
            with self.subTest(source=source_for.__name__):
                wb, worksheet_source = self.build(source_for)
                # The cache follows the table when it grows.
                self.assertEqual(worksheet_source.name, "Sales")
                self.assertIsNone(worksheet_source.ref)
                root = pivot_xml(wb, "xl/pivotCache/pivotCacheDefinition1.xml")
                self.assertEqual(root.find("x:cacheSource/x:worksheetSource", NS).attrib, {"name": "Sales"})

    def test_table_totals_row_is_not_data(self):
        def with_totals(wb, data):
            data.append(["Total", None, None, None, 47, 1170.5])
            table = Table(displayName="Sales", ref="A1:F12")
            table.totalsRowCount = 1
            data.add_table(table)
            return "Sales"

        self.build(with_totals)

    def test_defined_name(self):
        def named(wb, data):
            wb.defined_names["SalesData"] = DefinedName("SalesData", attr_text="Data!$A$1:$F$11")
            return "SalesData"

        _, worksheet_source = self.build(named)
        self.assertEqual(worksheet_source.name, "SalesData")

    def test_sheet_names_with_an_apostrophe(self):
        def named(wb, data):
            data.title = "O'Brien"
            wb.defined_names["SalesData"] = DefinedName("SalesData", attr_text="'O''Brien'!$A$1:$F$11")
            return "SalesData"

        def quoted(wb, data):
            data.title = "O'Brien"
            return "'O''Brien'!A1:F11"

        _, worksheet_source = self.build(named)
        self.assertEqual(worksheet_source.name, "SalesData")
        _, worksheet_source = self.build(quoted)
        self.assertEqual((worksheet_source.sheet, worksheet_source.ref), ("O'Brien", "A1:F11"))

    def test_unknown_names_and_foreign_tables_are_rejected(self):
        wb, data, _ = workbook()
        target = wb.create_sheet("Pivot")
        foreign = Table(displayName="Elsewhere", ref="A1:F11")
        for source in ("NoSuchTable", foreign, 42, ("Data", "A1:F11")):
            with self.subTest(source=source):
                with self.assertRaises(PivotBuildError):
                    add_pivot_table(target, source=source, destination="A1", name="P",
                                    rows=["Region"], values=["Revenue"])
                self.assertEqual(target._cells, {})

    def test_date_items_keep_the_source_number_format(self):
        wb, data, source = workbook()
        for row in range(2, 12):
            data.cell(row, 4).number_format = "dd/mm/yyyy"
        target = wb.create_sheet("Pivot")
        add_pivot_table(target, source=source, destination="A1", name="P", rows=["Date"], values=["Revenue"])
        self.assertEqual(target["A2"].value, datetime(2025, 1, 15))
        self.assertEqual(target["A2"].number_format, "dd/mm/yyyy")


class PackageTests(unittest.TestCase):
    def test_worksheet_method_accepts_the_new_arguments(self):
        install()
        wb, _, source = workbook()
        target = wb.create_sheet("Pivot")
        table = target.add_pivot_table(
            source=source, destination="A1", name="P", rows=["Region"],
            values=REVENUE_AND_UNITS, filters={"Channel": "Online"}, layout="compact",
        )
        self.assertEqual(target["A1"].value, "Channel")
        self.assertEqual(table.location.ref, "A3:C8")

    def test_two_feature_rich_pivots_round_trip_through_openpyxl(self):
        wb, _, source = workbook()
        target = wb.create_sheet("Pivot")
        add_pivot_table(target, source=source, destination="A1", name="ByMonth",
                        rows=[Field("Date", group=["years", "months"])], columns=["Channel"],
                        values=[Value("Revenue", number_format="#,##0.00")], layout="compact")
        add_pivot_table(target, source=source, destination="H1", name="ByRegion",
                        rows=[Field("Region", sort="descending", sort_by="Units sold")],
                        values=[Value("Units", name="Units sold"), Value("Revenue", show_as="percentOfTotal")],
                        filters={"Product": "Widget"}, values_on="rows")
        before = grid(target)
        stream = BytesIO()
        wb.save(stream)
        stream.seek(0)
        loaded = load_workbook(stream)
        after = grid(loaded["Pivot"])
        self.assertEqual(len(after), len(before))
        for written, reloaded in zip(before, after):
            for left, right in zip(written, reloaded):
                if isinstance(left, float):  # the file keeps 15 significant digits
                    self.assertAlmostEqual(left, right, places=9)
                else:
                    self.assertEqual(left, right)
        self.assertEqual(sorted(table.name for table in loaded["Pivot"]._pivots), ["ByMonth", "ByRegion"])
        again = BytesIO()
        loaded.save(again)
        with ZipFile(again) as archive:
            names = archive.namelist()
        for part in ("pivotTables/pivotTable1.xml", "pivotTables/pivotTable2.xml",
                     "pivotCache/pivotCacheRecords1.xml", "pivotCache/pivotCacheRecords2.xml"):
            self.assertIn(f"xl/{part}", names)

    def test_refresh_on_load_flag(self):
        self.assertTrue(pivot(rows=["Region"], values=["Revenue"])[2].cache.refreshOnLoad)
        static = pivot(rows=["Region"], values=["Revenue"], refresh_on_load=False)[2]
        self.assertFalse(static.cache.refreshOnLoad)

    def test_styles_and_stripes(self):
        table = pivot(rows=["Region"], values=["Revenue"], style="PivotStyleLight16",
                      show_row_stripes=True, show_column_stripes=True)[2]
        info = table.pivotTableStyleInfo
        self.assertEqual((info.name, info.showRowStripes, info.showColStripes),
                         ("PivotStyleLight16", True, True))

    def test_all_is_a_singleton_with_a_readable_name(self):
        import copy
        import pickle

        self.assertIs(copy.deepcopy(ALL), ALL)
        self.assertIs(pickle.loads(pickle.dumps(ALL)), ALL)
        self.assertEqual(repr(ALL), "ALL")
        self.assertIs(Field("Region").selected, ALL)


if __name__ == "__main__":
    unittest.main()
