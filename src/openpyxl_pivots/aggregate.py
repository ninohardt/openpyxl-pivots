"""Streaming aggregation matching Excel's PivotTable summary functions."""

from __future__ import annotations

from math import isfinite, sqrt
from numbers import Real
from typing import Any

#: What Excel displays when a statistic is undefined (for example the sample
#: standard deviation of a single value).
DIV0 = "#DIV/0!"
#: What Excel displays when a summary overflows the range of a number.
NUM = "#NUM!"


def is_number(value: Any) -> bool:
    # The concrete types first: the abstract ``Real`` check is slow and this
    # runs for every source cell.
    kind = type(value)
    if kind is float or kind is int:
        return True
    if kind is str or kind is bool or value is None:
        return False
    return isinstance(value, Real) and not isinstance(value, bool)


class Accumulator:
    """Running statistics for one group of source values.

    One accumulator answers every summary function, so a PivotTable that shows
    the sum, average and count of the same field reads the records only once.
    Variance uses Welford's update to stay accurate without keeping the values.
    """

    __slots__ = (
        "count", "numbers", "total", "minimum", "maximum", "product", "_mean", "_m2", "_squares",
    )

    def __init__(self):
        self.count = 0  # non-blank values of any type
        self.numbers = 0  # numeric values
        self.total = 0.0
        self.minimum = None
        self.maximum = None
        self.product = 1.0
        self._mean = 0.0
        self._m2 = 0.0
        self._squares = 0.0  # only to notice the overflow Excel reports

    def add(self, value: Any) -> None:
        if value is None:
            return
        self.count += 1
        if not is_number(value):
            return
        number = float(value)
        self.numbers += 1
        self.total += number
        self.product *= number
        self._squares += number * number
        if self.minimum is None or number < self.minimum:
            self.minimum = number
        if self.maximum is None or number > self.maximum:
            self.maximum = number
        delta = number - self._mean
        self._mean += delta / self.numbers
        self._m2 += delta * (number - self._mean)

    def result(self, aggregation: str):
        """Return the summary Excel shows, ``None`` for an empty cell."""
        # Excel leaves the cell empty when the group has no non-blank value,
        # whichever summary function is used.
        if self.count == 0:
            return None
        if aggregation == "count":
            return self.count
        if aggregation == "countNums":
            return self.numbers
        if aggregation == "sum":
            return self.total if isfinite(self.total) else NUM
        if aggregation == "product":
            if not self.numbers:
                return 0.0
            # An overflow followed by a zero gives nan, not 0: still no number.
            return self.product if isfinite(self.product) else NUM
        if self.numbers == 0:
            return 0.0 if aggregation in {"min", "max"} else DIV0
        if aggregation == "average":
            return self.total / self.numbers if isfinite(self.total) else NUM
        if aggregation == "min":
            return self.minimum
        if aggregation == "max":
            return self.maximum
        if aggregation in {"var", "stdDev"} and self.numbers < 2:
            return DIV0
        if not (isfinite(self.total) and isfinite(self._squares) and isfinite(self._m2)):
            return NUM
        if aggregation in {"var", "stdDev"}:
            variance = max(self._m2, 0.0) / (self.numbers - 1)
        elif aggregation in {"varp", "stdDevp"}:
            variance = max(self._m2, 0.0) / self.numbers
        else:
            raise AssertionError(f"unhandled aggregation {aggregation}")
        return sqrt(variance) if aggregation.startswith("stdDev") else variance


def aggregate(values, aggregation: str):
    """Summarise an iterable of source values the way Excel would."""
    accumulator = Accumulator()
    for value in values:
        accumulator.add(value)
    return accumulator.result(aggregation)


def show_as(value, calculation: str, *, row_total, column_total, grand_total):
    """Apply a "Show Values As" calculation to an already aggregated value."""
    if calculation == "normal":
        return value
    base = {
        "percentOfTotal": grand_total,
        "percentOfRow": row_total,
        "percentOfCol": column_total,
    }[calculation]
    if isinstance(value, str):
        return value
    if isinstance(base, str):
        return base
    # Excel counts an empty cell as 0 on both sides of the division: a total
    # that is empty (only blank source cells) gives #DIV/0!, and a missing
    # intersection shows 0% rather than an empty cell.
    if base is None or base == 0:
        return DIV0
    result = (value or 0.0) / base
    return result if isfinite(result) else NUM
