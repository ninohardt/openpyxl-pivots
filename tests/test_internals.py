"""The building blocks: aggregation, item identity, ordering, and grouping."""
from datetime import date, datetime
from decimal import Decimal
from fractions import Fraction
import random
import statistics
import unittest

from openpyxl_pivots import NumberGroup, PivotBuildError
from openpyxl_pivots.aggregate import DIV0, NUM, Accumulator, aggregate, is_number, show_as
from openpyxl_pivots.cache import (
    build_field_cache,
    cache_key,
    custom_list_ranks,
    date_group_bounds,
    date_group_items,
    date_group_position,
    display_label,
    fold_text,
    missing_cell_value,
    number_grouping,
    sorted_order,
)
from openpyxl_pivots.spec import AGGREGATIONS


def ordered(values, sort="ascending"):
    return [values[index] for index in sorted_order(values, sort)]


class AggregationTests(unittest.TestCase):
    def test_matches_the_statistics_module(self):
        rng = random.Random(7)
        for size in (2, 3, 10, 500):
            values = [rng.uniform(-1000, 1000) for _ in range(size)]
            with self.subTest(size=size):
                expected = {
                    "sum": sum(values),
                    "count": size,
                    "countNums": size,
                    "average": statistics.fmean(values),
                    "max": max(values),
                    "min": min(values),
                    "stdDev": statistics.stdev(values),
                    "stdDevp": statistics.pstdev(values),
                    "var": statistics.variance(values),
                    "varp": statistics.pvariance(values),
                }
                for aggregation, value in expected.items():
                    self.assertAlmostEqual(aggregate(values, aggregation), value, delta=abs(value) * 1e-9)
        self.assertEqual(aggregate([2, 3, 4], "product"), 24.0)
        self.assertEqual(set(AGGREGATIONS), set(expected) | {"product"})

    def test_variance_stays_accurate_for_large_offsets(self):
        values = [1e9 + offset for offset in (4, 7, 13, 16)]
        self.assertAlmostEqual(aggregate(values, "var"), 30.0, places=6)
        self.assertAlmostEqual(aggregate(values, "varp"), 22.5, places=6)
        self.assertEqual(aggregate([5.5] * 1000, "stdDev"), 0.0)

    def test_blanks_text_and_booleans(self):
        values = [None, "text", True, 4, None, 6.5]
        self.assertEqual(aggregate(values, "count"), 4)      # everything but blanks
        self.assertEqual(aggregate(values, "countNums"), 2)  # numbers only; TRUE is not 1
        self.assertEqual(aggregate(values, "sum"), 10.5)
        self.assertEqual(aggregate(values, "average"), 5.25)
        self.assertEqual(aggregate(values, "max"), 6.5)

    def test_empty_groups_are_empty_cells(self):
        for aggregation in AGGREGATIONS:
            with self.subTest(aggregation=aggregation):
                self.assertIsNone(aggregate([], aggregation))
                self.assertIsNone(aggregate([None, None], aggregation))

    def test_groups_without_numbers(self):
        # What Excel shows for a group that only holds text.
        expected = {"sum": 0.0, "count": 2, "countNums": 0, "average": DIV0, "max": 0.0, "min": 0.0,
                    "product": 0.0, "stdDev": DIV0, "stdDevp": DIV0, "var": DIV0, "varp": DIV0}
        for aggregation, value in expected.items():
            with self.subTest(aggregation=aggregation):
                self.assertEqual(aggregate(["a", "b"], aggregation), value)

    def test_sample_statistics_need_two_numbers(self):
        self.assertEqual(aggregate([5], "stdDev"), DIV0)
        self.assertEqual(aggregate([5], "var"), DIV0)
        self.assertEqual(aggregate([5], "stdDevp"), 0.0)
        self.assertEqual(aggregate([5], "varp"), 0.0)

    def test_one_accumulator_answers_every_function(self):
        accumulator = Accumulator()
        for value in (1, 2, 3, 4):
            accumulator.add(value)
        self.assertEqual([accumulator.result(name) for name in ("sum", "count", "average", "min", "max", "product")],
                         [10.0, 4, 2.5, 1.0, 4.0, 24.0])

    def test_show_as(self):
        totals = dict(row_total=50.0, column_total=200.0, grand_total=1000.0)
        self.assertEqual(show_as(10.0, "normal", **totals), 10.0)
        self.assertEqual(show_as(10.0, "percentOfRow", **totals), 0.2)
        self.assertEqual(show_as(10.0, "percentOfCol", **totals), 0.05)
        self.assertEqual(show_as(10.0, "percentOfTotal", **totals), 0.01)
        self.assertIsNone(show_as(None, "normal", **totals))
        self.assertEqual(show_as(None, "percentOfRow", **totals), 0.0)  # Excel shows 0.00%
        self.assertEqual(show_as(10.0, "percentOfRow", row_total=0.0, column_total=1.0, grand_total=1.0), DIV0)
        # A total without any number counts as 0, like the cell itself.
        self.assertEqual(show_as(None, "percentOfRow", row_total=None, column_total=1.0, grand_total=1.0), DIV0)
        self.assertEqual(show_as(5.0, "percentOfCol", row_total=1.0, column_total=None, grand_total=1.0), DIV0)
        self.assertEqual(show_as(DIV0, "percentOfTotal", **totals), DIV0)
        # An error in the cell or in the total it is compared with is shown as it is.
        self.assertEqual(show_as(NUM, "percentOfTotal", **totals), NUM)
        self.assertEqual(show_as(10.0, "percentOfRow", row_total=NUM, column_total=1.0, grand_total=1.0), NUM)
        for value in (1e307, -1e307):
            self.assertEqual(show_as(value, "percentOfRow", row_total=1e-300, column_total=1.0, grand_total=1.0), NUM)

    def test_results_beyond_the_largest_number_are_num_errors(self):
        self.assertEqual(aggregate([1e200, 1e200], "product"), NUM)
        # Not nan: the overflow happened before the zero came along.
        self.assertEqual(aggregate([1e200, 1e200, 0.0], "product"), NUM)
        self.assertEqual(aggregate([0.0, 1e200, 1e200], "product"), 0.0)
        self.assertEqual(aggregate([1e200, 1e-200, 1e200, 1e-200], "product"), 1.0)
        huge = [9e307, 9e307]
        for aggregation in ("sum", "average", "var", "varp", "stdDev", "stdDevp"):
            with self.subTest(aggregation=aggregation):
                self.assertEqual(aggregate(huge, aggregation), NUM)
        self.assertEqual([aggregate(huge, name) for name in ("count", "countNums", "min", "max")],
                         [2, 2, 9e307, 9e307])
        self.assertEqual(aggregate([-9e307, -9e307], "sum"), NUM)
        self.assertEqual(aggregate([9e307], "var"), DIV0)

    def test_what_counts_as_a_number(self):
        for value in (1, -2.5, 0, Fraction(1, 3)):
            self.assertTrue(is_number(value), value)
        for value in (True, False, None, "1", date(2025, 1, 1), Decimal("1.5")):
            self.assertFalse(is_number(value), value)


class ItemIdentityTests(unittest.TestCase):
    """Excel refuses a workbook whose cache lists one item twice."""

    def test_text_items_ignore_case_only(self):
        self.assertEqual(cache_key("north"), cache_key("NORTH"))
        self.assertEqual(cache_key("é"), cache_key("É"))
        self.assertNotEqual(cache_key("a"), cache_key("a "))
        self.assertNotEqual(cache_key("é"), cache_key("e"))
        self.assertNotEqual(cache_key("ß"), cache_key("SS"))  # no expanding case mappings
        self.assertEqual(fold_text("straße"), "STRAßE")
        self.assertEqual(fold_text("ǆ"), "Ǆ")
        self.assertEqual(fold_text("ŉ"), "ŉ")  # upper() would give two characters

    def test_field_cache_indexes_each_distinct_item_once(self):
        cache = build_field_cache(["b", "A", "B", 2, 2.0, None, "a", True], categorical=True)
        self.assertEqual(cache.unique, ("b", "A", 2, None, True))
        self.assertEqual(cache.indices, (0, 1, 0, 2, 2, 3, 1, 4))
        self.assertEqual(len(cache.shared_items._fields), 5)
        # Numbers that are only summarised are stored inline, without items.
        cache = build_field_cache([1, 2.5, None], categorical=False)
        self.assertEqual((cache.indices, cache.unique), (None, ()))

    def test_types_stay_apart(self):
        keys = [cache_key(value) for value in (1, "1", True, "TRUE", None, "", date(2025, 1, 1))]
        self.assertEqual(len(set(keys)), len(keys))
        self.assertEqual(cache_key(1), cache_key(1.0))
        self.assertEqual(cache_key(date(2025, 1, 1)), cache_key(datetime(2025, 1, 1)))
        self.assertNotEqual(cache_key(date(2025, 1, 1)), cache_key(datetime(2025, 1, 1, 12)))

    def test_labels(self):
        self.assertEqual(display_label(None), "(blank)")
        self.assertEqual(display_label(True), "TRUE")
        self.assertEqual(display_label(False), "FALSE")
        self.assertEqual(display_label(5), 5)
        self.assertEqual(display_label("x"), "x")


class OrderingTests(unittest.TestCase):
    def test_types_sort_numbers_text_logicals_blank(self):
        values = [None, True, "b", 10, False, "A", 2.5, "a1"]
        self.assertEqual(ordered(values), [2.5, 10, "A", "a1", "b", False, True, None])
        self.assertEqual(ordered(values, "descending"), [None, True, False, "b", "a1", "A", 10, 2.5])
        self.assertEqual(ordered(values, "source"), values)

    def test_text_uses_word_sort(self):
        # Symbols, then digits, then letters; hyphens and apostrophes are ignored.
        self.assertEqual(ordered(["b", "co-op", "coop", "_x", "9", "10", "a", "Coat", "it's", "item"]),
                         ["_x", "10", "9", "a", "b", "Coat", "co-op", "coop", "item", "it's"])
        self.assertEqual(ordered(["Zoë", "zoe", "Zoo", "apple"]), ["apple", "zoe", "Zoë", "Zoo"])

    def test_dates_sort_chronologically(self):
        values = [datetime(2026, 1, 1), date(2025, 6, 1), datetime(2025, 6, 1, 8)]
        self.assertEqual(ordered(values), [date(2025, 6, 1), datetime(2025, 6, 1, 8), datetime(2026, 1, 1)])

    def test_dates_from_any_era_sort_without_the_local_time_zone(self):
        values = [datetime(1999, 1, 1), date(1930, 7, 4), datetime(1601, 1, 1), datetime(1965, 5, 1, 12)]
        self.assertEqual(ordered(values), [values[2], values[1], values[3], values[0]])
        self.assertEqual(ordered(values, "descending"), [values[0], values[3], values[1], values[2]])
        self.assertEqual(ordered([datetime(1950, 1, 1), 5, "x", None]), [5, "x", datetime(1950, 1, 1), None])

    def test_custom_lists_come_before_other_text(self):
        self.assertEqual(ordered(["Mar", "zebra", "Jan", "apple", "DEC", "feb"]),
                         ["Jan", "feb", "Mar", "DEC", "apple", "zebra"])
        self.assertEqual(ordered(["Wednesday", "Sunday", "apple", "Monday"], "descending"),
                         ["apple", "Wednesday", "Monday", "Sunday"])
        self.assertEqual(ordered(["Sat", "Mon", "Sun"]), ["Sun", "Mon", "Sat"])
        self.assertEqual(ordered(["September", "May", "January"]), ["January", "May", "September"])
        # Abbreviations Excel does not list sort as ordinary text.
        self.assertEqual(ordered(["Sept", "Jan", "Thurs"]), ["Jan", "Sept", "Thurs"])

    def test_custom_list_ranks(self):
        self.assertEqual(custom_list_ranks(["apple", 5, None]), {})
        ranks = custom_list_ranks(["May", "June", "July"])
        self.assertEqual(sorted(ranks, key=ranks.get), ["may", "june", "july"])
        short = custom_list_ranks(["May", "Jun", "Jul"])
        self.assertEqual(sorted(short, key=short.get), ["may", "jun", "jul"])


class MissingCaptionTests(unittest.TestCase):
    def test_excel_reads_small_whole_numbers_as_numbers(self):
        for caption, value in (("-", 0.0), (" ", 0.0), ("- ", 0.0), ("0", 0.0), ("-0", 0.0), ("5", 5.0),
                               (" 5 ", 5.0), ("05", 5.0), ("007", 7.0), ("-5", -5.0), ("32767", 32767.0),
                               ("000000000000000000001", 1.0)):
            with self.subTest(caption=caption):
                result = missing_cell_value(caption)
                self.assertEqual(result, value)
                self.assertIsInstance(result, float)

    def test_everything_else_stays_text(self):
        for caption in ("n/a", "--", "1.5", "+5", "5-", "- 5", "1 2", "(5)", "1,000", "1e3", "32768",
                        "65536", "TRUE", "12%", "٣"):
            with self.subTest(caption=caption):
                self.assertEqual(missing_cell_value(caption), caption)
        self.assertIsNone(missing_cell_value(None))


class GroupingTests(unittest.TestCase):
    def test_date_bounds_follow_excel(self):
        start, end = date_group_bounds([datetime(2025, 3, 5), datetime(2025, 1, 15, 9, 30)], "Date")
        self.assertEqual((start, end), (datetime(2025, 1, 15), datetime(2025, 3, 6)))
        # A latest value with a time of day is the end itself.
        _, end = date_group_bounds([date(2025, 1, 1), datetime(2025, 3, 5, 18)], "Date")
        self.assertEqual(end, datetime(2025, 3, 5, 18))
        for values in ([], [datetime(2025, 1, 1), None], [datetime(2025, 1, 1), 45000]):
            with self.assertRaises(PivotBuildError):
                date_group_bounds(values, "Date")

    def test_date_group_items(self):
        start, end = datetime(2024, 11, 3), datetime(2026, 2, 2)
        values = [datetime(2024, 11, 3), datetime(2026, 2, 1)]
        self.assertEqual(date_group_items("years", start, end, values),
                         ["<11/3/2024", "2024", "2025", "2026", ">2/2/2026"])
        self.assertEqual(date_group_items("quarters", start, end, values),
                         ["<11/3/2024", "Qtr1", "Qtr2", "Qtr3", "Qtr4", ">2/2/2026"])
        self.assertEqual(len(date_group_items("months", start, end, values)), 14)
        days = date_group_items("days", start, end, values)
        self.assertEqual(len(days), 368)  # every day of a leap year plus both ends
        self.assertEqual(days[1], "1-Jan")
        self.assertEqual(days[60], "29-Feb")
        self.assertEqual(days[366], "31-Dec")

    def test_date_group_positions(self):
        moment = datetime(2025, 3, 1)
        self.assertEqual(date_group_position("years", moment, 2024), 2)
        self.assertEqual(date_group_position("quarters", moment, 2024), 1)
        self.assertEqual(date_group_position("months", moment, 2024), 3)
        # 1 March is item 61 in every year: the list always holds 29 February.
        self.assertEqual(date_group_position("days", moment, 2024), 61)
        self.assertEqual(date_group_position("days", datetime(2024, 12, 31), 2024), 366)
        self.assertEqual(date_group_position("quarters", date(2025, 12, 31), 2024), 4)

    def test_whole_number_ranges_are_inclusive(self):
        grouping = number_grouping([1, 4, 5, 9, 12], NumberGroup(5), "N")
        self.assertEqual(grouping.labels, ["<1", "1-5", "6-10", "11-15", ">16"])
        self.assertEqual(grouping.positions, [1, 1, 1, 2, 3])
        # When the ranges end exactly on the largest value, the last one includes it.
        exact = number_grouping([1, 20, 21], NumberGroup(5), "N")
        self.assertEqual(exact.labels, ["<1", "1-5", "6-10", "11-15", "16-21", ">21"])
        self.assertEqual(exact.positions, [1, 4, 4])
        self.assertEqual((grouping.start, grouping.end, grouping.interval), (1.0, 12.0, 5.0))
        self.assertTrue(grouping.auto_start and grouping.auto_end)

    def test_explicit_bounds_add_under_and_over_ranges(self):
        grouping = number_grouping([-3, 0, 9, 10, 20, 21, 99], NumberGroup(10, start=0, end=20), "N")
        self.assertEqual(grouping.labels, ["<0", "0-9", "10-20", ">20"])
        self.assertEqual(grouping.positions, [0, 1, 1, 2, 2, 3, 3])
        self.assertFalse(grouping.auto_start or grouping.auto_end)
        range_pr = grouping.field_group(4).rangePr
        self.assertEqual((range_pr.autoStart, range_pr.autoEnd), (False, False))
        self.assertEqual(grouping.field_group(4).base, 4)

    def test_values_above_an_explicit_end_inside_the_last_range_are_over(self):
        # Excel: 4..15 by 10 gives "4-13", "14-23", ">24"; 16 and 21 are above
        # the end, so they count as ">24" although "14-23" reads as if it held them.
        grouping = number_grouping([5, 13, 14, 15, 16, 21, 24, 25], NumberGroup(10, start=4, end=15), "N")
        self.assertEqual(grouping.labels, ["<4", "4-13", "14-23", ">24"])
        self.assertEqual(grouping.positions, [1, 1, 2, 2, 3, 3, 3, 3])
        floats = number_grouping([0.5, 1.2, 1.5, 1.6, 1.9, 2.5], NumberGroup(1, start=0, end=1.5), "N")
        self.assertEqual(floats.labels, ["<0", "0-1", "1-2", ">2"])
        self.assertEqual(floats.positions, [1, 2, 2, 3, 3, 3])

    def test_fractional_ranges_share_their_edges(self):
        grouping = number_grouping([0.5, 2.5, 4.9, 5.5], NumberGroup(2.5, start=0, end=5), "N")
        self.assertEqual(grouping.labels, ["<0", "0-2.5", "2.5-5", ">5"])
        self.assertEqual(grouping.positions, [1, 2, 2, 3])
        tenths = number_grouping([0.1, 0.2, 0.3], NumberGroup(0.1), "N")
        self.assertEqual(tenths.labels[1:-1], ["0.1-0.2", "0.2-0.3"])

    def test_blank_cells_join_the_first_range(self):
        # Excel: an automatic start is the smallest number, so the first item
        # holds only the blanks and is called "(blank)".
        auto = number_grouping([172, None, 185, 201, None], NumberGroup(10), "N")
        self.assertEqual(auto.labels, ["(blank)", "172-181", "182-191", "192-201", ">202"])
        self.assertEqual(auto.positions, [1, 0, 2, 3, 0])
        self.assertEqual(auto.blank_group, 0)
        self.assertEqual((auto.start, auto.end), (172.0, 201.0))
        # An explicit start shares the first item with the numbers below it.
        explicit = number_grouping([150, 172, None, 185], NumberGroup(10, start=170, end=239), "N")
        self.assertEqual(explicit.labels[0], "<170 or (blank)")
        self.assertEqual(explicit.labels[-1], ">240")
        self.assertEqual(explicit.positions, [0, 1, 0, 2])
        floats = number_grouping([1.5, None, 3.25, 7.0], NumberGroup(2), "N")
        self.assertEqual(floats.labels, ["(blank)", "1.5-3.5", "3.5-5.5", "5.5-7.5", ">7.5"])
        self.assertEqual(floats.positions, [1, 0, 1, 3])
        self.assertIsNone(number_grouping([1, 9], NumberGroup(5), "N").blank_group)

    def test_number_grouping_errors(self):
        for values, group, message in (
            ([], NumberGroup(5), "when it holds a number"),
            ([None, None], NumberGroup(5), "when it holds a number"),
            ([1, "2"], NumberGroup(5), "every value is a number or blank"),
            ([1, True], NumberGroup(5), "every value is a number or blank"),
            ([1, None, "2"], NumberGroup(5), "every value is a number or blank"),
            ([3, 3], NumberGroup(5), "needs a wider range"),
            ([1, 2], NumberGroup(5, start=10), "needs a wider range"),
            ([0, 1e9], NumberGroup(1), "would create"),
            ([-9e307, 9e307], NumberGroup(1e300), "too wide to be grouped"),
            # One range, but it would end at 9e307 + 9.5e307.
            ([9e307, 9.5e307], NumberGroup(9.5e307), "too wide to be grouped"),
        ):
            with self.subTest(values=values):
                with self.assertRaisesRegex(PivotBuildError, message):
                    number_grouping(values, group, "N")


if __name__ == "__main__":
    unittest.main()
