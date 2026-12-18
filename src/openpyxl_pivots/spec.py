"""Public descriptions of the fields placed on a PivotTable."""

from __future__ import annotations

from dataclasses import dataclass
from math import isfinite
from numbers import Real
from typing import Any, Mapping, Sequence

from .errors import PivotBuildError


class _All:
    """Sentinel: a report filter that shows every item."""

    _instance = None

    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance

    def __repr__(self):
        return "ALL"

    def __reduce__(self):
        return (_All, ())


#: Default for :attr:`Field.selected`; the report filter shows ``(All)``.
ALL = _All()

#: OOXML subtotal function -> the label Excel uses in "Sum of Revenue".
AGGREGATIONS = {
    "sum": "Sum",
    "count": "Count",
    "countNums": "Count",
    "average": "Average",
    "max": "Max",
    "min": "Min",
    "product": "Product",
    "stdDev": "StdDev",
    "stdDevp": "StdDevp",
    "var": "Var",
    "varp": "Varp",
}

#: Aggregations that count values instead of doing arithmetic on them.
COUNTING_AGGREGATIONS = frozenset({"count", "countNums"})

#: Supported "Show Values As" calculations (OOXML ``showDataAs``).
SHOW_AS = ("normal", "percentOfTotal", "percentOfRow", "percentOfCol")

_SHOW_AS_ALIASES = {
    "normal": "normal",
    "percentoftotal": "percentOfTotal",
    "percent_of_total": "percentOfTotal",
    "percentofrow": "percentOfRow",
    "percent_of_row": "percentOfRow",
    "percentofcol": "percentOfCol",
    "percent_of_col": "percentOfCol",
    "percentofcolumn": "percentOfCol",
    "percent_of_column": "percentOfCol",
}

SORTS = ("source", "ascending", "descending")
DATE_GROUPS = ("years", "quarters", "months", "days")
LAYOUTS = ("tabular", "outline", "compact")

#: The largest magnitude Excel accepts for a number in a worksheet cell.
EXCEL_MAX_NUMBER = 9.99999999999999e307


@dataclass(frozen=True)
class NumberGroup:
    """Group a numeric row, column, or filter field into equal ranges.

    Used as ``Field("Age", group=NumberGroup(10))``. This is Excel's Grouping
    dialog for numbers.

    Empty cells join the first range, as in Excel. It is called ``(blank)``
    when ``start`` is automatic (nothing lies below the smallest number) and
    ``<start or (blank)``, such as ``<170 or (blank)``, when ``start`` is
    given. ``None`` names that item in ``Field.hide``, ``items``, and
    ``selected``.

    Attributes:
        interval: Width of each range (Excel's *By*).
        start: Start of the first range (*Starting at*). Defaults to the
            smallest source value, as Excel proposes.
        end: End of the last range (*Ending at*). Defaults to the largest
            source value. Values below ``start`` or above ``end`` are
            collected in ``<start`` and ``>end`` items.
    """

    interval: float
    start: float | None = None
    end: float | None = None

    def __post_init__(self):
        for label, number in (("interval", self.interval), ("start", self.start), ("end", self.end)):
            if number is None and label != "interval":
                continue
            if isinstance(number, bool) or not isinstance(number, Real):
                raise PivotBuildError(f"NumberGroup {label} must be a finite number")
            try:
                finite = isfinite(number)
            except OverflowError:  # an int too large to become a float
                finite = True
            if not finite:
                raise PivotBuildError(f"NumberGroup {label} must be a finite number")
            if abs(number) > EXCEL_MAX_NUMBER:
                raise PivotBuildError(f"NumberGroup {label} is outside the range Excel supports")
        if self.interval <= 0:
            raise PivotBuildError("NumberGroup interval must be positive")
        if self.start is not None and self.end is not None and self.end <= self.start:
            raise PivotBuildError("NumberGroup end must be greater than start")


@dataclass(frozen=True)
class Field:
    """A source field placed on the row, column, or report-filter axis.

    A plain field name is the same as ``Field(name)``.

    Attributes:
        name: Header of the source column.
        sort: ``"ascending"``, ``"descending"``, ``"source"`` (order of first
            appearance), or ``None`` to use the PivotTable-wide ``sort``.
        sort_by: Caption of a value field, such as ``"Sum of Revenue"``.
            Items are then ordered by that value instead of by their labels.
        subtotal: Show a subtotal for this field when it has inner fields.
            ``None`` uses the PivotTable-wide ``subtotals`` setting.
        hide: Items to hide. Use ``None`` for the ``(blank)`` item.
        items: The only items to keep visible; the opposite of ``hide``.
        selected: Report filters only: the single item to filter on.
        group: ``"years"``, ``"quarters"``, ``"months"``, or ``"days"`` (or
            a sequence of them) for a date field, or a ``NumberGroup`` for a
            number field.
    """

    name: str
    sort: str | None = None
    sort_by: str | None = None
    subtotal: bool | None = None
    hide: Sequence[Any] = ()
    items: Sequence[Any] | None = None
    selected: Any = ALL
    group: Any = None

    def __post_init__(self):
        if not isinstance(self.name, str) or not self.name:
            raise PivotBuildError(
                f"field name must be a non-empty string, got {type(self.name).__name__}"
            )
        if self.sort is not None and self.sort not in SORTS:
            raise PivotBuildError(f"sort must be one of: {', '.join(SORTS)}")
        if self.sort_by is not None and (not isinstance(self.sort_by, str) or not self.sort_by):
            raise PivotBuildError("sort_by must be the caption of a value field")
        if self.sort_by is not None and self.sort == "source":
            raise PivotBuildError("sort_by needs sort='ascending' or sort='descending'")
        if self.subtotal is not None and not isinstance(self.subtotal, bool):
            raise PivotBuildError("subtotal must be True, False, or None")
        if isinstance(self.hide, (str, bytes)) or not _is_sequence(self.hide):
            raise PivotBuildError("hide must be a sequence of items")
        if self.items is not None and (isinstance(self.items, (str, bytes)) or not _is_sequence(self.items)):
            raise PivotBuildError("items must be a sequence of items")
        if self.items is not None and len(self.items) == 0:
            raise PivotBuildError("items must keep at least one item visible")
        if self.items is not None and len(self.hide):
            raise PivotBuildError("use either hide or items, not both")
        object.__setattr__(self, "hide", tuple(self.hide))
        if self.items is not None:
            object.__setattr__(self, "items", tuple(self.items))
        object.__setattr__(self, "group", _normalise_group(self.group))

    @property
    def date_groups(self) -> tuple[str, ...]:
        return self.group if isinstance(self.group, tuple) else ()


@dataclass(frozen=True)
class Value:
    """A source field summarised in the values area.

    A plain field name is the same as ``Value(name)``, a sum.

    Attributes:
        field: Header of the source column.
        aggregation: ``"sum"``, ``"count"``, ``"countNums"``, ``"average"``,
            ``"max"``, ``"min"``, ``"product"``, ``"stdDev"``, ``"stdDevp"``,
            ``"var"``, or ``"varp"``. ``"count"`` counts non-empty cells,
            ``"countNums"`` only numbers.
        name: Caption, by default like Excel's ``"Sum of Revenue"``.
        number_format: Excel number format for the values, such as
            ``"#,##0.00"``.
        show_as: ``"normal"``, ``"percentOfTotal"``, ``"percentOfRow"``, or
            ``"percentOfCol"`` (Excel's *Show Values As*).
    """

    field: str
    aggregation: str = "sum"
    name: str | None = None
    number_format: str | None = None
    show_as: str = "normal"

    def __post_init__(self):
        if not isinstance(self.field, str) or not self.field:
            raise PivotBuildError(
                f"value must be a single source field name, got {type(self.field).__name__}"
            )
        if not isinstance(self.aggregation, str) or self.aggregation not in AGGREGATIONS:
            raise PivotBuildError(f"aggregation must be one of: {', '.join(AGGREGATIONS)}")
        if self.name is not None and (not isinstance(self.name, str) or not self.name.strip()):
            raise PivotBuildError("value name must be a non-empty string")
        if self.number_format is not None and (
            not isinstance(self.number_format, str) or not self.number_format
        ):
            raise PivotBuildError("number_format must be a non-empty string")
        show_as = _SHOW_AS_ALIASES.get(self.show_as.lower()) if isinstance(self.show_as, str) else None
        if show_as is None:
            raise PivotBuildError(f"show_as must be one of: {', '.join(SHOW_AS)}")
        object.__setattr__(self, "show_as", show_as)

    @property
    def caption(self) -> str:
        return self.name or f"{AGGREGATIONS[self.aggregation]} of {self.field}"


def _is_sequence(value: Any) -> bool:
    return isinstance(value, (list, tuple, set, frozenset))


def _normalise_group(group: Any):
    if group is None or isinstance(group, NumberGroup):
        return group
    if isinstance(group, str):
        group = (group,)
    if _is_sequence(group) and group and all(isinstance(part, str) for part in group):
        unknown = [part for part in group if part not in DATE_GROUPS]
        if unknown:
            raise PivotBuildError(
                f"unknown date group {unknown[0]!r}; use one of: {', '.join(DATE_GROUPS)}"
            )
        if len(set(group)) != len(group):
            raise PivotBuildError("date groups must not repeat")
        # Excel always nests date parts from the coarsest to the finest.
        return tuple(part for part in DATE_GROUPS if part in group)
    raise PivotBuildError(
        "group must be a date part (years, quarters, months, days) or a NumberGroup"
    )


def as_field(spec: Any, argument: str) -> Field:
    """Accept ``"Region"``, ``Field(...)`` or ``{"name": "Region", ...}``."""
    if isinstance(spec, Field):
        return spec
    if isinstance(spec, str) and spec:
        return Field(spec)
    if isinstance(spec, Mapping):
        try:
            return Field(**spec)
        except TypeError as exc:
            raise PivotBuildError(f"invalid {argument} field options: {exc}") from exc
    raise PivotBuildError(
        f"{argument} must be a single source field name, got {type(spec).__name__}"
    )


def as_value(spec: Any) -> Value:
    """Accept ``"Revenue"``, ``("Revenue", "sum")``, ``Value(...)`` or a mapping."""
    if isinstance(spec, Value):
        return spec
    if isinstance(spec, str) and spec:
        return Value(spec)
    if isinstance(spec, tuple) and len(spec) == 2:
        return Value(spec[0], spec[1])
    if isinstance(spec, Mapping):
        try:
            return Value(**spec)
        except TypeError as exc:
            raise PivotBuildError(f"invalid value field options: {exc}") from exc
    raise PivotBuildError(
        f"value must be a single source field name, got {type(spec).__name__}"
    )


def as_field_list(specs: Any, argument: str) -> list[Field]:
    if specs is None:
        return []
    if isinstance(specs, (str, Field, Mapping)):
        specs = [specs]
    if not isinstance(specs, (list, tuple)):
        raise PivotBuildError(f"{argument} must be a field or a list of fields")
    return [as_field(spec, argument) for spec in specs]


_FIELD_OPTIONS = frozenset(
    {"name", "sort", "sort_by", "subtotal", "hide", "items", "selected", "group"}
)


def _is_field_options(specs: Mapping) -> bool:
    """Tell ``{"name": "Channel", "selected": "Retail"}`` from ``{"name": "Alice"}``.

    A lone ``"name"`` key, or one next to keys that are not field options, is
    a source column that happens to be called "name".
    """
    return "name" in specs and len(specs) > 1 and set(specs) <= _FIELD_OPTIONS


def as_filter_list(specs: Any) -> list[Field]:
    """Like :func:`as_field_list`; also accepts ``{"Channel": "Retail"}``."""
    if isinstance(specs, Mapping) and not _is_field_options(specs):
        fields = []
        for name, selected in specs.items():
            if not isinstance(name, str) or not name:
                raise PivotBuildError("filters must map field names to the selected item")
            fields.append(Field(name, selected=selected))
        return fields
    return as_field_list(specs, "filters")


def as_value_list(specs: Any) -> list[Value]:
    if specs is None:
        return []
    if isinstance(specs, (str, Value, Mapping)) or (
        isinstance(specs, tuple) and len(specs) == 2 and all(isinstance(part, str) for part in specs)
        and specs[1] in AGGREGATIONS
    ):
        specs = [specs]
    if not isinstance(specs, (list, tuple)):
        raise PivotBuildError("values must be a value field or a list of value fields")
    return [as_value(spec) for spec in specs]
