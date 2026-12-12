"""Locate and read the worksheet data behind a PivotTable."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from math import isfinite
from typing import Any

from openpyxl.styles import numbers
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.table import Table
from openpyxl.worksheet.worksheet import Worksheet

from .aggregate import is_number
from .cache import fold_text
from .errors import PivotBuildError
from .spec import EXCEL_MAX_NUMBER


@dataclass(frozen=True)
class Source:
    worksheet: Any
    ref: str
    min_col: int
    min_row: int
    max_col: int
    max_row: int
    #: Table or defined name the cache refers to instead of a fixed range.
    name: str | None = None


@dataclass(frozen=True)
class SourceData:
    headers: list[str]
    records: list[list[Any]]
    #: Number format of the first date cell in each column (``None`` if none).
    date_formats: list[str | None]


def resolve_source(target_ws, source) -> Source:
    name = None
    if isinstance(source, Table):
        source_ws, name = _find_table(target_ws.parent, source)
        ref = _table_data_ref(source)
    elif isinstance(source, tuple):
        if len(source) != 2:
            raise PivotBuildError("source tuple must be (worksheet, range)")
        source_ws, ref = source
    elif isinstance(source, str):
        if "!" in source:
            sheet_token, ref = source.rsplit("!", 1)
            if len(sheet_token) >= 2 and sheet_token.startswith("'") and sheet_token.endswith("'"):
                sheet_name = sheet_token[1:-1].replace("''", "'")
            else:
                sheet_name = sheet_token
            try:
                source_ws = target_ws.parent[sheet_name]
            except KeyError as exc:
                raise PivotBuildError(f"source worksheet does not exist: {sheet_name}") from exc
        else:
            # A table or defined name wins; "ABC" is a legal name as well as a
            # column reference, and Excel resolves it as the name.
            named = _resolve_name(target_ws.parent, source)
            if named is not None:
                source_ws, ref, name = named
            elif _looks_like_range(source):
                source_ws, ref = target_ws, source
            else:
                raise PivotBuildError(
                    f"source is not a range, table, or defined name: {source}"
                )
    else:
        raise PivotBuildError(
            "source must be a range string, a table or defined name, a Table, "
            "or (worksheet, range)"
        )

    if not isinstance(source_ws, Worksheet) or source_ws.parent is not target_ws.parent:
        raise PivotBuildError("source worksheet must belong to the same workbook as the target")
    if not isinstance(ref, str):
        raise PivotBuildError("source range must be a string")
    ref = ref.replace("$", "")
    try:
        min_col, min_row, max_col, max_row = range_boundaries(ref)
    except ValueError as exc:
        raise PivotBuildError(f"invalid source range: {ref}") from exc
    if None in (min_col, min_row, max_col, max_row):
        raise PivotBuildError("source must be a bounded rectangular range")
    if not (1 <= min_col <= max_col <= 16384 and 1 <= min_row <= max_row <= 1048576):
        raise PivotBuildError("source range must be ordered and within Excel worksheet limits")
    return Source(source_ws, ref, min_col, min_row, max_col, max_row, name)


def _looks_like_range(text: str) -> bool:
    try:
        range_boundaries(text.replace("$", ""))
    except (ValueError, TypeError):
        return False
    # Anything openpyxl parses as cells, columns or rows is a range attempt;
    # unbounded ones are rejected later with a precise message.
    return True


def _table_data_ref(table: Table) -> str:
    """Header and data rows of a table, without its totals row."""
    if not table.ref:
        raise PivotBuildError(f"table {table.name!r} has no range")
    if (table.headerRowCount or 0) != 1:
        raise PivotBuildError(f"table {table.name!r} must have a header row")
    try:
        min_col, min_row, max_col, max_row = range_boundaries(table.ref.replace("$", ""))
    except (ValueError, TypeError) as exc:
        raise PivotBuildError(f"table {table.name!r} has an invalid range: {table.ref}") from exc
    if None in (min_col, min_row, max_col, max_row):
        raise PivotBuildError(f"table {table.name!r} has an invalid range: {table.ref}")
    totals = table.totalsRowCount or 0
    if not isinstance(totals, int) or totals < 0 or max_row - totals < min_row:
        raise PivotBuildError(f"table {table.name!r} has no rows besides its totals row")
    max_row -= totals
    return f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"


def _find_table(workbook, table: Table):
    if not isinstance(table.name, str) or not table.name:
        raise PivotBuildError("the source table needs a name")
    for worksheet in workbook.worksheets:
        if any(candidate is table for candidate in worksheet.tables.values()):
            return worksheet, table.name
    raise PivotBuildError(f"table {table.name!r} does not belong to the target workbook")


def _resolve_name(workbook, name: str):
    for worksheet in workbook.worksheets:
        for table in worksheet.tables.values():
            if isinstance(table.name, str) and table.name.casefold() == name.casefold():
                return worksheet, _table_data_ref(table), table.name
    defined = None
    for key, candidate in workbook.defined_names.items():
        if key.casefold() == name.casefold():
            defined = candidate
            break
    if defined is None:
        return None
    try:
        destinations = list(defined.destinations)
    except Exception as exc:  # openpyxl raises on formulas and constants
        raise PivotBuildError(f"defined name {name!r} does not refer to a cell range") from exc
    if len(destinations) != 1:
        raise PivotBuildError(f"defined name {name!r} must refer to exactly one cell range")
    sheet_name, ref = destinations[0]
    # openpyxl strips the quotes of 'O''Brien'!A1 but keeps the doubled
    # apostrophe; try the name as given first, then unescaped.
    for candidate in (sheet_name, sheet_name.replace("''", "'")):
        if candidate in workbook.sheetnames:
            return workbook[candidate], ref, defined.name
    raise PivotBuildError(f"source worksheet does not exist: {sheet_name}")


def read_source(source: Source) -> SourceData:
    # Streamed: the cells are not kept next to the records built from them.
    rows = source.worksheet.iter_rows(
        min_row=source.min_row,
        max_row=source.max_row,
        min_col=source.min_col,
        max_col=source.max_col,
        values_only=False,
    )
    header_cells = next(rows, None)
    if header_cells is None:
        raise PivotBuildError("source range is empty")
    title = source.worksheet.title
    for cell in header_cells:
        if cell.value is not None and cell.data_type in {"f", "e"}:
            raise PivotBuildError(
                f"formulas and Excel errors are unsupported in source cell "
                f"{title}!{cell.coordinate}; use literal or cached values"
            )
    raw_headers = [cell.value for cell in header_cells]
    if any(value is None or str(value).strip() == "" for value in raw_headers):
        raise PivotBuildError("every source column must have a non-empty header")
    headers = [str(value) for value in raw_headers]
    if len({fold_text(header) for header in headers}) != len(headers):
        raise PivotBuildError("source headers must be unique")
    records = []
    date_formats: list[str | None] = [None] * len(headers)
    for cells in rows:
        record = []
        for column, cell in enumerate(cells):
            value = cell.value
            if value is None:
                record.append(None)
                continue
            if cell.data_type in {"f", "e"}:
                raise PivotBuildError(
                    f"formulas and Excel errors are unsupported in source cell "
                    f"{title}!{cell.coordinate}; use literal or cached values"
                )
            if is_number(value):
                try:
                    finite = isfinite(value)
                except OverflowError:  # an int too large to become a float
                    finite = True
                if not finite:
                    raise PivotBuildError(
                        f"source cell {title}!{cell.coordinate} must contain a finite number"
                    )
                if abs(value) > EXCEL_MAX_NUMBER:
                    # Excel opens such a cell, but refuses a pivot cache with it.
                    raise PivotBuildError(
                        f"the number in source cell {title}!{cell.coordinate} is "
                        "outside the range Excel supports"
                    )
            elif isinstance(value, date):
                if isinstance(value, datetime) and value.tzinfo is not None:
                    raise PivotBuildError(
                        f"source cell {title}!{cell.coordinate} must contain a "
                        "timezone-naive datetime"
                    )
                if date_formats[column] is None:
                    number_format = cell.number_format
                    if number_format and number_format != numbers.FORMAT_GENERAL:
                        date_formats[column] = number_format
            elif not isinstance(value, (str, bool)):
                raise PivotBuildError(
                    f"unsupported source value type in {title}!{cell.coordinate}: "
                    f"{type(value).__name__}"
                )
            record.append(value)
        records.append(record)
    return SourceData(headers, records, date_formats)
