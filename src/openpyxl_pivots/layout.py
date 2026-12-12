"""Turn fields and records into the grid Excel draws for a PivotTable.

The same axis description produces both the OOXML ``rowItems``/``colItems``
and the cell values written to the worksheet, so the two cannot disagree.
"""

from __future__ import annotations

from dataclasses import dataclass, field as dataclass_field
from datetime import date, datetime
from typing import Any, Callable

from .aggregate import Accumulator, show_as
from .cache import AxisField

DATA, HEADER, SUBTOTAL, GRAND = "data", "header", "subtotal", "grand"


@dataclass(frozen=True)
class DataField:
    """A value field resolved against the source."""

    caption: str
    index: int  # source/cache field index
    aggregation: str
    show_as: str
    number_format: str | None
    slot: int  # accumulator slot shared by values of the same source field


@dataclass(frozen=True)
class Line:
    """One row or column of the report body.

    ``path`` holds item positions from the outermost field inwards. ``r`` and
    ``x`` are the OOXML repeat count and member indices of the ``<i>`` element.
    """

    kind: str
    path: tuple[int, ...]
    r: int
    x: tuple[int, ...]
    data: int | None = None  # set when the line belongs to one value field
    has_values: bool = True
    label_from: int = 0  # tabular rows/columns: first level that shows a label

    @property
    def level(self) -> int:
        return len(self.path) - 1


@dataclass
class Report:
    """Geometry and contents of a rendered PivotTable."""

    width: int
    height: int
    header_rows: int
    label_columns: int
    cells: dict[tuple[int, int], Any] = dataclass_field(default_factory=dict)
    #: Data cells and the value field they show: (row, column) -> data index.
    value_cells: dict[tuple[int, int], int] = dataclass_field(default_factory=dict)
    #: Row/column label cells holding an item of an axis field.
    item_cells: dict[tuple[int, int], AxisField] = dataclass_field(default_factory=dict)
    #: Data cells without source records that show the empty-cell caption.
    missing_cells: set[tuple[int, int]] = dataclass_field(default_factory=set)
    total_rows: set[int] = dataclass_field(default_factory=set)
    grand_rows: set[int] = dataclass_field(default_factory=set)
    row_lines: list[Line] = dataclass_field(default_factory=list)
    col_lines: list[Line] = dataclass_field(default_factory=list)


def build_tree(paths) -> dict:
    root: dict = {}
    for path in paths:
        node = root
        for position in path:
            node = node.setdefault(position, {})
    return root


def axis_lines(
    tree: dict,
    fields: list[AxisField],
    data_count: int,
    *,
    form: str,
    order: Callable[[int, tuple, dict], list[int]],
    grand: bool,
    subtotal_top: bool = False,
) -> list[Line]:
    """List the lines of one axis in display order.

    ``data_count`` is the number of value fields laid out on this axis (zero
    when they live on the other axis or there is only one). ``form`` is
    ``"tabular"`` for columns and for tabular rows; outline and compact rows
    give every outer item a line of its own.
    """
    depth = len(fields)
    lines: list[Line] = []
    previous_leaf: list[tuple | None] = [None]

    def leaf(path: tuple) -> None:
        if form == "tabular":
            common = 0
            previous = previous_leaf[0]
            if previous is not None:
                while common < depth - 1 and previous[common] == path[common]:
                    common += 1
            members = path[common:]
            if data_count:
                lines.append(Line(DATA, path, common, members + (0,), data=0, label_from=common))
                for data in range(1, data_count):
                    lines.append(Line(DATA, path, depth, (data,), data=data, label_from=depth))
            else:
                lines.append(Line(DATA, path, common, members, label_from=common))
        elif data_count:
            lines.append(Line(HEADER, path, depth - 1, (path[-1],), has_values=False))
            for data in range(data_count):
                lines.append(Line(DATA, path, depth, (data,), data=data))
        else:
            lines.append(Line(DATA, path, depth - 1, (path[-1],)))
        previous_leaf[0] = path

    def subtotal(path: tuple) -> None:
        for data in range(data_count or 1):
            lines.append(
                Line(SUBTOTAL, path, len(path) - 1, (path[-1],), data=data if data_count else None)
            )

    def walk(node: dict, path: tuple) -> None:
        level = len(path)
        for position in order(level, path, node):
            here = path + (position,)
            if level == depth - 1:
                leaf(here)
                continue
            wants_subtotal = fields[level].subtotal
            if form == "tabular":
                walk(node[position], here)
                if wants_subtotal:
                    subtotal(here)
            else:
                # With several value fields on rows a single line cannot hold
                # the subtotal, so Excel moves it below the group.
                on_top = wants_subtotal and subtotal_top and not data_count
                lines.append(Line(HEADER, here, level, (position,), has_values=on_top))
                walk(node[position], here)
                if wants_subtotal and not on_top:
                    subtotal(here)

    if depth:
        walk(tree, ())
        if grand:
            for data in range(data_count or 1):
                lines.append(Line(GRAND, (), 0, (0,), data=data if data_count else None))
    elif data_count:
        for data in range(data_count):
            lines.append(Line(DATA, (), 0, (data,), data=data))
    else:
        lines.append(Line(DATA, (), 0, ()))
    return lines


class Totals:
    """Aggregates for every combination of row prefix and column prefix."""

    def __init__(self, slots: int):
        self._slots = slots
        self._groups: dict[tuple, list[Accumulator]] = {}

    def add(self, row: tuple, column: tuple, values: list[Any]) -> None:
        groups = self._groups
        for row_length in range(len(row) + 1):
            row_prefix = row[:row_length]
            for column_length in range(len(column) + 1):
                key = (row_prefix, column[:column_length])
                accumulators = groups.get(key)
                if accumulators is None:
                    accumulators = groups[key] = [Accumulator() for _ in range(self._slots)]
                for accumulator, value in zip(accumulators, values):
                    accumulator.add(value)

    def raw(self, row: tuple, column: tuple, data: DataField):
        accumulators = self._groups.get((row, column))
        if accumulators is None:
            return None
        return accumulators[data.slot].result(data.aggregation)

    def value(self, row: tuple, column: tuple, data: DataField):
        value = self.raw(row, column, data)
        if data.show_as == "normal":
            return value
        return show_as(
            value,
            data.show_as,
            row_total=self.raw(row, (), data),
            column_total=self.raw((), column, data),
            grand_total=self.raw((), (), data),
        )


def sibling_order(fields: list[AxisField], sort_value: Callable[[int, tuple], Any]):
    """Return the ``order`` callback used by :func:`axis_lines`.

    Items are stored in label order, so positions already sort correctly;
    fields sorted by a value field reorder their siblings by that value.
    """

    def order(level: int, path: tuple, node: dict) -> list[int]:
        positions = sorted(node)
        field = fields[level]
        if field.sort_by is None:
            return positions
        # As in Excel: an empty cell sorts as 0, and error values come last
        # whichever way the field is sorted.
        values = {position: sort_value(level, path + (position,)) for position in positions}
        errors = [position for position in positions if isinstance(values[position], str)]
        numbers = [position for position in positions if not isinstance(values[position], str)]
        numbers.sort(
            key=lambda position: float(values[position] or 0.0),
            reverse=field.sort == "descending",
        )
        return numbers + errors

    return order


def build_report(
    *,
    row_fields: list[AxisField],
    col_fields: list[AxisField],
    data_fields: list[DataField],
    data_on_rows: bool,
    layout: str,
    row_lines: list[Line],
    col_lines: list[Line],
    totals: Totals,
    row_header_caption: str,
    col_header_caption: str,
    grand_total_caption: str,
    missing_value: Any = None,
) -> Report:
    """Compute every cell of the report relative to its top-left corner."""
    several = len(data_fields) > 1
    data_rows = several and data_on_rows
    data_cols = several and not data_on_rows
    row_depth = len(row_fields)
    col_depth = len(col_fields)
    row_levels = row_depth + (1 if data_rows else 0)
    col_levels = col_depth + (1 if data_cols else 0)

    if row_levels:
        label_columns = 1 if layout == "compact" else row_levels
    else:
        # Without row fields a single value is named in the row header.
        label_columns = 1 if col_levels and not several else 0
    header_rows = col_levels + 1 if col_levels else 1

    width = label_columns + len(col_lines)
    if layout != "compact" and col_levels:
        width = max(width, label_columns + col_levels)
    report = Report(
        width=width,
        height=header_rows + len(row_lines),
        header_rows=header_rows,
        label_columns=label_columns,
        row_lines=row_lines,
        col_lines=col_lines,
    )
    cells = report.cells

    def total_label(field: AxisField, position: int, data: int | None) -> str:
        label = field.items[position].label
        if data is None:
            return f"{_text(label)} Total"
        return f"{_text(label)} {data_fields[data].caption}"

    def grand_label(data: int | None) -> str:
        if data is None:
            return grand_total_caption
        return f"Total {data_fields[data].caption}"

    # --- header ------------------------------------------------------------
    caption_row = header_rows - 1
    if row_levels:
        if layout == "compact":
            cells[(caption_row, 0)] = "Values" if not row_depth else row_header_caption
        else:
            for level, field in enumerate(row_fields):
                cells[(caption_row, level)] = field.name
            if data_rows:
                cells[(caption_row, row_depth)] = "Values"

    if not col_levels:
        if not several:
            cells[(0, label_columns)] = data_fields[0].caption
    else:
        if not several and row_levels:
            cells[(0, 0)] = data_fields[0].caption
        if layout == "compact":
            cells[(0, label_columns)] = "Values" if not col_depth else col_header_caption
        else:
            for level, field in enumerate(col_fields):
                cells[(0, label_columns + level)] = field.name
            if data_cols:
                cells[(0, label_columns + col_depth)] = "Values"
        for offset, line in enumerate(col_lines):
            column = label_columns + offset
            if line.kind == GRAND:
                cells[(1, column)] = grand_label(line.data)
            elif line.kind == SUBTOTAL:
                field = col_fields[line.level]
                cells[(1 + line.level, column)] = total_label(field, line.path[-1], line.data)
            else:
                for level in range(line.label_from, col_depth):
                    field = col_fields[level]
                    cells[(1 + level, column)] = field.items[line.path[level]].label
                    report.item_cells[(1 + level, column)] = field
                if line.data is not None:
                    cells[(1 + col_depth, column)] = data_fields[line.data].caption

    # --- body --------------------------------------------------------------
    for offset, line in enumerate(row_lines):
        row = header_rows + offset
        if line.kind == GRAND:
            report.grand_rows.add(row)
            cells[(row, 0)] = grand_label(line.data)
        elif line.kind == SUBTOTAL:
            report.total_rows.add(row)
            field = row_fields[line.level]
            column = 0 if layout == "compact" else line.level
            cells[(row, column)] = total_label(field, line.path[-1], line.data)
        elif not row_levels:
            if label_columns:
                cells[(row, 0)] = data_fields[0].caption
        elif layout == "tabular":
            for level in range(line.label_from, row_depth):
                field = row_fields[level]
                cells[(row, level)] = field.items[line.path[level]].label
                report.item_cells[(row, level)] = field
            if line.data is not None:
                cells[(row, row_depth)] = data_fields[line.data].caption
        elif line.data is not None:
            column = 0 if layout == "compact" else row_depth
            cells[(row, column)] = data_fields[line.data].caption
        else:
            field = row_fields[line.level]
            column = 0 if layout == "compact" else line.level
            cells[(row, column)] = field.items[line.path[-1]].label
            report.item_cells[(row, column)] = field
            if line.kind == HEADER and line.has_values:
                report.total_rows.add(row)

        if not line.has_values:
            continue
        for col_offset, col_line in enumerate(col_lines):
            if line.data is not None:
                data = line.data
            elif col_line.data is not None:
                data = col_line.data
            else:
                data = 0
            value = totals.value(line.path, col_line.path, data_fields[data])
            position = (row, label_columns + col_offset)
            if value is None and missing_value is not None:
                value = missing_value
                report.missing_cells.add(position)
            if value is not None:
                cells[position] = value
            report.value_cells[position] = data
    return report


def _text(label: Any) -> str:
    if isinstance(label, bool):
        return "TRUE" if label else "FALSE"
    if isinstance(label, datetime):
        text = f"{label.month}/{label.day}/{label.year}"
        if (label.hour, label.minute, label.second) != (0, 0, 0):
            text += f" {label.hour}:{label.minute:02d}"
        return text
    if isinstance(label, date):
        return f"{label.month}/{label.day}/{label.year}"
    if isinstance(label, float) and label.is_integer():
        return str(int(label))
    return str(label)
