"""Pivot cache fields: shared items, record indices, and grouped fields."""

from __future__ import annotations

from dataclasses import dataclass, field as dataclass_field
from datetime import date, datetime, timedelta
from math import ceil, floor, isfinite
import re
import unicodedata
from typing import Any, Iterable, Sequence

from openpyxl.pivot.cache import FieldGroup, GroupItems, RangePr, SharedItems
from openpyxl.pivot.fields import (
    Boolean,
    DateTimeField,
    Index,
    Missing,
    Number,
    Text,
)
from openpyxl.pivot.record import Record

from .aggregate import is_number
from .errors import PivotBuildError
from .spec import NumberGroup


@dataclass(frozen=True)
class FieldCache:
    shared_items: SharedItems
    indices: tuple[int, ...] | None
    #: The distinct source values behind the shared items, in the same order.
    unique: tuple = ()


@dataclass
class AxisItem:
    """One member of a row, column, or filter field."""

    label: Any  # the value shown in the worksheet
    key: tuple  # identity used to match user-supplied items
    x: int  # index into the cache field's shared or group items
    hidden: bool = False
    #: Group sentinels such as "<1/15/2025" exist in the file but hold no data.
    placeholder: bool = False


@dataclass
class AxisField:
    """A cache field prepared for use on an axis."""

    index: int  # cache/pivot field index
    name: str
    items: list[AxisItem]  # in display order
    #: Position (index into ``items``) of each source record.
    positions: list[int]
    subtotal: bool = True
    sort: str = "source"
    sort_by: str | None = None
    selected: int | None = None  # report filters: position of the single item
    multiple: bool = False  # report filters: several items selected
    number_format: str | None = None
    group_items: list[str] | None = None
    extra: dict = dataclass_field(default_factory=dict)


def index_values(values: Iterable[Any]) -> tuple[list[Any], tuple[int, ...]]:
    """Distinct values in order of first appearance, and each value's index."""
    lookup: dict[tuple, int] = {}
    unique: list[Any] = []
    indices: list[int] = []
    for value in values:
        key = cache_key(value)
        index = lookup.get(key)
        if index is None:
            index = lookup[key] = len(unique)
            unique.append(value)
        indices.append(index)
    return unique, tuple(indices)


def fold_text(text: str) -> str:
    """Fold case the way Excel does when it decides two labels are one item.

    Excel compares PivotTable items with a simple, one-character-to-one
    uppercase mapping: ``b`` equals ``B`` and ``é`` equals ``É``, but ``ß`` is
    not ``SS`` and trailing spaces still count. ``str.casefold`` and
    ``str.upper`` expand such characters and would merge too much.
    """
    if text.isascii():
        return text.upper()
    folded = []
    for character in text:
        upper = character.upper()
        folded.append(upper if len(upper) == 1 else character)
    return "".join(folded)


def cache_key(value: Any) -> tuple:
    """Use the same OOXML identity for cache indices and displayed groups.

    Numbers share one category, as do dates and datetimes. Booleans remain
    distinct from numbers even though Python considers True == 1. Text is
    case-insensitive, as it is in Excel: writing ``north`` and ``North`` as
    two shared items produces a workbook Excel refuses to open.
    """
    if type(value) is str:  # by far the most common label type
        return ("s", fold_text(value))
    if value is None:
        return ("m", None)
    if isinstance(value, bool):
        return ("b", value)
    if is_number(value):
        return ("n", float(value))
    if isinstance(value, (date, datetime)):
        return ("d", as_datetime(value))
    return ("s", fold_text(value))


def as_datetime(value: date | datetime) -> datetime:
    if isinstance(value, datetime):
        return value
    return datetime(value.year, value.month, value.day)


def pivot_value(value: Any):
    if value is None:
        return Missing()
    if isinstance(value, bool):
        return Boolean(v=value)
    if isinstance(value, datetime):
        return DateTimeField(v=value)
    if isinstance(value, date):
        return DateTimeField(v=as_datetime(value))
    if is_number(value):
        return Number(v=float(value))
    return Text(v=str(value))


def build_field_cache(values: Sequence[Any], *, categorical: bool) -> FieldCache:
    if not categorical and all(value is None or is_number(value) for value in values):
        numbers = [float(value) for value in values if value is not None]
        has_blank = len(numbers) != len(values)
        kwargs = dict(
            _fields=(),
            containsInteger=bool(numbers) and all(number.is_integer() for number in numbers),
            containsNumber=bool(numbers),
            containsString=False,
            minValue=min(numbers) if numbers else None,
            maxValue=max(numbers) if numbers else None,
        )
        if has_blank:
            # Excel: containsString="0" containsBlank="1" containsNumber="1".
            # A blank makes the field semi-mixed, which is the schema default.
            kwargs["containsBlank"] = True
        else:
            kwargs["containsSemiMixedTypes"] = False
        return FieldCache(SharedItems(**kwargs), None)

    unique, indices = index_values(values)
    fields = [pivot_value(value) for value in unique]
    types = {cache_key(value)[0] for value in unique if value is not None}
    has_blank = any(value is None for value in unique)
    numeric = [float(value) for value in unique if is_number(value)]
    dates = [as_datetime(value) for value in unique if isinstance(value, (date, datetime))]
    shared_kwargs = {"_fields": fields}
    # Excel emits no redundant type flags for a pure string cache. For numeric
    # caches it emits only the numeric characteristics below. Keeping the XML
    # close to Excel's own output avoids a cache-repair pass on open.
    if types == {"n"} and not has_blank:
        shared_kwargs.update(
            containsInteger=bool(numeric) and all(number.is_integer() for number in numeric),
            containsNumber=True,
            containsSemiMixedTypes=False,
            containsString=False,
            minValue=min(numeric) if numeric else None,
            maxValue=max(numeric) if numeric else None,
        )
    elif types == {"d"} and not has_blank:
        shared_kwargs.update(
            containsDate=True,
            containsNonDate=False,
            containsSemiMixedTypes=False,
            containsString=False,
            minDate=min(dates),
            maxDate=max(dates),
        )
    elif len(types) > 1 or has_blank:
        shared_kwargs.update(
            containsBlank=has_blank,
            containsDate=bool(dates),
            containsInteger=bool(numeric) and all(number.is_integer() for number in numeric),
            containsMixedTypes=len(types) > 1,
            containsNonDate=any(
                not isinstance(value, (date, datetime))
                for value in unique
                if value is not None
            ),
            containsNumber=bool(numeric),
            # Office requires this for text, blank, boolean, or error items.
            containsSemiMixedTypes=any(
                value is None or isinstance(value, (str, bool)) for value in unique
            ),
            containsString=any(isinstance(value, (str, bool)) for value in unique),
            # OOXML date bounds must not be mixed with numeric bounds.
            minValue=min(numeric) if numeric and not dates else None,
            maxValue=max(numeric) if numeric and not dates else None,
            minDate=min(dates) if dates and not numeric else None,
            maxDate=max(dates) if dates and not numeric else None,
        )
    if dates and numeric:
        # Excel's native mixed date/number caches retain both <d> and <n>
        # items, and omit numeric type flags. Numeric flags are invalid here
        # because the field also carries date items.
        shared_kwargs.pop("containsNumber", None)
        shared_kwargs.pop("containsInteger", None)
    if any(isinstance(value, str) and len(value) > 255 for value in unique):
        shared_kwargs["longText"] = True
    return FieldCache(SharedItems(**shared_kwargs), indices, tuple(unique))


def build_cache_records(records, field_caches):
    output = []
    for row_number, record in enumerate(records):
        fields = []
        for idx, value in enumerate(record):
            cache = field_caches[idx]
            if cache.indices is not None:
                fields.append(Index(v=cache.indices[row_number]))
            else:
                fields.append(pivot_value(value))
        output.append(Record(_fields=fields))
    return output


# --- item ordering ---------------------------------------------------------

_WHOLE_NUMBER = re.compile(r"(-?)([0-9]*)")
_TYPE_RANK = {"n": 0, "s": 1, "b": 2, "d": 3, "m": 4}


def _text_sort_key(text: str) -> tuple:
    """Approximate Excel's (Windows word sort) ordering of text labels.

    Symbols sort before digits, digits before letters, case and accents only
    break ties, and hyphens and apostrophes are ignored. Excel applies the
    exact collation of the user's locale when it refreshes a sorted field.
    """
    primary = []
    decomposed = unicodedata.normalize("NFKD", text.casefold())
    for character in decomposed:
        if character in "-'" or unicodedata.combining(character):
            continue
        if character.isalpha():
            rank = 2
        elif character.isdigit():
            rank = 1
        else:
            rank = 0
        primary.append((rank, character))
    return (tuple(primary), text.casefold(), text)


#: Excel's built-in custom lists (English). With "use Custom Lists when
#: sorting" on, the default, their members sort in list order ahead of other text.
CUSTOM_LISTS = (
    ("sun", "mon", "tue", "wed", "thu", "fri", "sat"),
    ("sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"),
    ("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"),
    (
        "january", "february", "march", "april", "may", "june",
        "july", "august", "september", "october", "november", "december",
    ),
)


def custom_list_ranks(values: Iterable[Any]) -> dict[str, tuple[int, int]]:
    """Map the text labels that belong to a built-in custom list to their rank.

    Excel's result is only well defined when the listed labels of a field all
    come from one list, the usual case (month or weekday names). Labels from
    several lists are ranked list by list here; Excel may order such a mix
    differently when it refreshes.
    """
    texts = {value.casefold() for value in values if isinstance(value, str)}
    members = [[text for text in texts if text in names] for names in CUSTOM_LISTS]
    listed = {text for found in members for text in found}
    if not listed:
        return {}
    # Prefer the list covering most labels ("May" is in both month lists).
    preference = sorted(range(len(CUSTOM_LISTS)), key=lambda number: (-len(members[number]), number))
    ranks: dict[str, tuple[int, int]] = {}
    for order, number in enumerate(preference):
        for text in members[number]:
            ranks.setdefault(text, (order, CUSTOM_LISTS[number].index(text)))
    return ranks


def label_sort_key(value: Any, custom: dict[str, tuple[int, int]] | None = None):
    """Order items the way Excel sorts PivotTable labels A to Z.

    Numbers come first, then text (custom-list members such as month names
    before the rest), then FALSE/TRUE, then (blank). Dates in a pure date
    field sort chronologically; Excel puts the date items of a mixed-type
    field after everything but the blank.
    """
    kind = cache_key(value)[0]
    rank = _TYPE_RANK[kind]
    if kind == "n":
        return (rank, float(value), ())
    if kind == "d":
        # Not .timestamp(): it depends on the local time zone and fails for
        # dates before 1970 on Windows.
        return (rank, 0.0, as_datetime(value))
    if kind == "s":
        listed = custom.get(value.casefold()) if custom else None
        if listed is not None:
            return (rank, 0.0, (0, listed))
        return (rank, 0.0, (1, _text_sort_key(value)))
    if kind == "b":
        return (rank, float(value), ())
    return (rank, 0.0, ())


def sorted_order(values: list[Any], sort: str) -> list[int]:
    """Indices of ``values`` in the item order of a field sorted ``sort``."""
    order = list(range(len(values)))
    if sort in {"ascending", "descending"}:
        custom = custom_list_ranks(values)
        order.sort(key=lambda idx: label_sort_key(values[idx], custom), reverse=sort == "descending")
    return order


def missing_cell_value(caption: str | None):
    """The cell value Excel shows for an empty-cell caption.

    Excel turns a caption that is blank, a lone minus sign, or a small whole
    number into a number (``"-"`` shows 0, ``"007"`` shows 7); observed for
    values from -32000 to 32767. Everything else stays text.
    """
    if caption is None:
        return None
    match = _WHOLE_NUMBER.fullmatch(caption.strip())
    if match is None:
        return caption
    number = int(match.group(2) or "0")
    if match.group(1):
        number = -number
    if -32000 <= number <= 32767:
        return float(number)
    return caption


def display_label(value: Any):
    """The cell value Excel writes for an item label."""
    if value is None:
        return "(blank)"
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"  # Excel writes logical items as text
    return value


def plain_axis_field(index, name, field_cache: FieldCache, sort: str) -> AxisField:
    """Axis field whose items are the field's distinct source values."""
    if field_cache.indices is None:
        raise AssertionError("axis field did not receive a shared-item cache")
    # Same order as the shared items, but keeping the source types (an int
    # year stays an int label instead of becoming the cache's float).
    values = list(field_cache.unique)
    order = sorted_order(values, sort)
    position_of = {shared: position for position, shared in enumerate(order)}
    items = [
        AxisItem(label=display_label(values[shared]), key=cache_key(values[shared]), x=shared)
        for shared in order
    ]
    positions = [position_of[shared] for shared in field_cache.indices]
    return AxisField(index=index, name=name, items=items, positions=positions, sort=sort)


# --- grouping --------------------------------------------------------------

_MONTHS = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
_DAYS_IN_MONTH = (31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)  # a leap year
_DATE_GROUP_TITLES = {
    "years": "Years",
    "quarters": "Quarters",
    "months": "Months",
    "days": "Days",
}
#: Excel appends the grouped fields to the cache from the finest part up.
DATE_GROUP_CACHE_ORDER = ("days", "months", "quarters", "years")


def date_group_name(part: str, base_name: str) -> str:
    return f"{_DATE_GROUP_TITLES[part]} ({base_name})"


def _short_date(value: datetime) -> str:
    return f"{value.month}/{value.day}/{value.year}"


def date_group_bounds(values: list[Any], field_name: str) -> tuple[datetime, datetime]:
    if not values or any(not isinstance(value, (date, datetime)) for value in values):
        raise PivotBuildError(
            f"field {field_name!r} can only be grouped by date when every value is a date"
        )
    moments = [as_datetime(value) for value in values]
    start = min(moments).replace(hour=0, minute=0, second=0, microsecond=0)
    end = max(moments)
    if end == end.replace(hour=0, minute=0, second=0, microsecond=0):
        # Excel ends the range one day after a latest value that has no time.
        end += timedelta(days=1)
    return start, end


def date_group_items(part: str, start: datetime, end: datetime, values: list[Any]) -> list[str]:
    if part == "years":
        first = min(as_datetime(value).year for value in values)
        last = max(as_datetime(value).year for value in values)
        middle = [str(year) for year in range(first, last + 1)]
    elif part == "quarters":
        middle = ["Qtr1", "Qtr2", "Qtr3", "Qtr4"]
    elif part == "months":
        middle = list(_MONTHS)
    elif part == "days":
        middle = [
            f"{day}-{month}"
            for month, days in zip(_MONTHS, _DAYS_IN_MONTH)
            for day in range(1, days + 1)
        ]
    else:
        raise AssertionError(part)
    return [f"<{_short_date(start)}"] + middle + [f">{_short_date(end)}"]


def date_group_position(part: str, value: Any, first_year: int) -> int:
    moment = as_datetime(value)
    if part == "years":
        return 1 + moment.year - first_year
    if part == "quarters":
        return 1 + (moment.month - 1) // 3
    if part == "months":
        return moment.month
    return 1 + sum(_DAYS_IN_MONTH[: moment.month - 1]) + moment.day - 1


def date_group_field(part, base_index, start, end, group_items) -> FieldGroup:
    return FieldGroup(
        base=base_index,
        rangePr=RangePr(
            autoStart=None,
            autoEnd=None,
            groupBy=part,
            startDate=start,
            endDate=end,
            groupInterval=None,
        ),
        groupItems=GroupItems(s=[Text(v=label) for label in group_items]),
    )


def grouped_axis_field(index, name, group_items, positions, sort, blank_group=None) -> AxisField:
    """Axis field whose items are the labels of a date or number grouping.

    A sorted group field is ordered by its labels as text, the way Excel does
    it: ``101-110`` before ``11-20``, the ``<`` and ``>`` range ends first,
    and only month names keep their calendar order (they are a custom list).
    ``blank_group`` is the group that holds blank source cells, if any; ``None``
    then names it in ``hide``, ``items`` and ``selected``.
    """
    order = sorted_order(list(group_items), sort)
    position_of = {group: position for position, group in enumerate(order)}
    last = len(group_items) - 1
    # The "<start" and ">end" items are placeholders unless explicit bounds
    # left source values outside the range; then they are ordinary items.
    used = set(positions)
    items = [
        AxisItem(
            label=group_items[group],
            key=cache_key(group_items[group]),
            x=group,
            placeholder=group in (0, last) and group not in used,
        )
        for group in order
    ]
    field = AxisField(
        index=index,
        name=name,
        items=items,
        positions=[position_of[group] for group in positions],
        sort=sort,
        group_items=list(group_items),
    )
    if blank_group is not None:
        field.extra["blank_position"] = position_of[blank_group]
    return field


def _format_number(number: float) -> str:
    if float(number).is_integer():
        return str(int(number))
    return f"{number:.15g}"


@dataclass(frozen=True)
class NumberGrouping:
    start: float
    end: float
    interval: float
    auto_start: bool
    auto_end: bool
    labels: list[str]
    positions: list[int]
    #: The group that holds blank source cells, or None without blanks.
    blank_group: int | None = None

    def field_group(self, base_index: int) -> FieldGroup:
        return FieldGroup(
            base=base_index,
            rangePr=RangePr(
                autoStart=None if self.auto_start else False,
                autoEnd=None if self.auto_end else False,
                groupBy=None,
                startNum=self.start,
                endNum=self.end,
                groupInterval=self.interval,
            ),
            groupItems=GroupItems(s=[Text(v=label) for label in self.labels]),
        )


def number_grouping(values: Sequence[Any], group: NumberGroup, field_name: str) -> NumberGrouping:
    """Reproduce the ranges Excel builds in its numeric Grouping dialog.

    Blank cells join the first group, as in Excel: with an explicit ``start``
    it reads ``<start or (blank)``; with an automatic start (the smallest
    number, so nothing falls below it) it is just ``(blank)``.
    """
    if any(value is not None and not is_number(value) for value in values):
        raise PivotBuildError(
            f"field {field_name!r} can only be grouped by number when every value "
            "is a number or blank"
        )
    numbers = [float(value) for value in values if value is not None]
    if not numbers:
        raise PivotBuildError(
            f"field {field_name!r} can only be grouped by number when it holds a number"
        )
    has_blank = len(numbers) != len(values)
    start = float(group.start) if group.start is not None else min(numbers)
    end = float(group.end) if group.end is not None else max(numbers)
    interval = float(group.interval)
    if end <= start:
        raise PivotBuildError(
            f"field {field_name!r} needs a wider range than {start:g} to {end:g} to be grouped"
        )
    # Guard the division against binary noise such as 0.30000000000000004.
    ratio = (end - start) / interval
    if not isfinite(ratio):
        raise PivotBuildError(f"the range of {field_name!r} is too wide to be grouped")
    count = max(1, ceil(round(ratio, 9)))
    if count > 100000:
        raise PivotBuildError(f"grouping {field_name!r} would create {count} ranges")
    upper = start + count * interval
    if not isfinite(upper):
        # The last range would end beyond the largest number.
        raise PivotBuildError(f"the range of {field_name!r} is too wide to be grouped")
    whole = (
        all(number.is_integer() for number in numbers)
        and start.is_integer()
        and interval.is_integer()
    )
    if not has_blank:
        labels = [f"<{_format_number(start)}"]
    elif group.start is None:
        labels = ["(blank)"]
    else:
        labels = [f"<{_format_number(start)} or (blank)"]
    for bucket in range(count):
        low = start + bucket * interval
        high = low + interval
        if whole:
            # Integer ranges are shown inclusively: 1-3, 4-6, ...; the last one
            # stretches to the requested end (10-20 for 0..20 by 10).
            high = high - 1 if bucket < count - 1 else max(high - 1, end)
        labels.append(f"{_format_number(low)}-{_format_number(high)}")
    labels.append(f">{_format_number(upper)}")

    positions = []
    for value in values:
        if value is None:
            positions.append(0)
            continue
        number = float(value)
        if number < start:
            positions.append(0)
        elif number > end:
            # Excel: above an explicit end means the ">" item, even where the
            # last range's label reaches further (">24" holds 21 for 4..15 by 10).
            positions.append(count + 1)
        else:
            positions.append(1 + min(count - 1, floor(round((number - start) / interval, 9))))
    return NumberGrouping(
        start=start,
        end=end,
        interval=interval,
        auto_start=group.start is None,
        auto_end=group.end is None,
        labels=labels,
        positions=positions,
        blank_group=0 if has_blank else None,
    )
