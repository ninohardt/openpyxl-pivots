"""Build worksheet-backed OOXML PivotTables.

openpyxl already contains serializers and package writers for PivotTables.  It
does not expose a creation API, however.  This module derives the required
cache and table definitions from a source range and attaches them to the
target worksheet using openpyxl's existing writer pipeline.
"""

from __future__ import annotations

from datetime import date, datetime
from typing import Any

from openpyxl.pivot.cache import (
    CacheDefinition,
    CacheField,
    CacheSource,
    FieldGroup,
    WorksheetSource,
)
from openpyxl.pivot.fields import Index
from openpyxl.pivot.record import RecordList
from openpyxl.pivot.table import (
    AutoSortScope,
    DataField as PivotDataField,
    FieldItem,
    Location,
    PageField,
    PivotArea,
    PivotField,
    PivotTableStyle,
    Reference,
    RowColField,
    RowColItem,
    TableDefinition,
)
from openpyxl.styles import Font, PatternFill
from openpyxl.styles.numbers import BUILTIN_FORMATS_MAX_SIZE, builtin_format_id
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.worksheet import Worksheet

from .aggregate import DIV0, is_number
from .cache import (
    DATE_GROUP_CACHE_ORDER,
    AxisField,
    build_cache_records,
    build_field_cache,
    cache_key,
    date_group_bounds,
    date_group_field,
    date_group_items,
    date_group_name,
    date_group_position,
    fold_text,
    grouped_axis_field,
    missing_cell_value,
    number_grouping,
    plain_axis_field,
)
from .errors import PivotBuildError
from .layout import (
    GRAND,
    SUBTOTAL,
    DataField,
    Totals,
    axis_lines,
    build_report,
    build_tree,
    sibling_order,
)
from .source import read_source, resolve_source
from .spec import (
    ALL,
    AGGREGATIONS,
    COUNTING_AGGREGATIONS,
    LAYOUTS,
    SORTS,
    Field,
    NumberGroup,
    Value,
    as_field,
    as_field_list,
    as_filter_list,
    as_value,
    as_value_list,
)

# Kept for callers and tests that reached into the original single module.
_build_field_cache = build_field_cache
_cache_key = cache_key

#: OOXML's "data" pseudo-field: where the value captions sit on an axis.
_DATA_FIELD = -2
#: The same pseudo-field inside a pivotArea reference (unsigned -2).
_DATA_REFERENCE = 4294967294

_PERCENT_FORMAT = "0.00%"


def add_pivot_table(
    worksheet,
    *,
    source,
    destination: str,
    name: str,
    rows=None,
    columns=None,
    values=None,
    filters=None,
    row=None,
    column=None,
    value=None,
    aggregation=None,
    layout: str = "tabular",
    values_on: str = "columns",
    grand_total_row: bool = True,
    grand_total_column: bool = True,
    subtotals=True,
    sort: str | None = None,
    style: str = "PivotStyleMedium9",
    show_row_stripes: bool = False,
    show_column_stripes: bool = False,
    missing_caption: str | None = None,
    row_header_caption: str | None = None,
    column_header_caption: str | None = None,
    grand_total_caption: str | None = None,
    refresh_on_load: bool = True,
):
    """Create a PivotTable on ``worksheet`` and write its report cells.

    Everything is checked before anything is written: if an argument is
    rejected, the worksheet and workbook are left unchanged.

    Args:
        worksheet: The worksheet that receives the PivotTable.
        source: Where the data is: ``"Data!A1:D100"``, ``"A1:D100"`` (on
            ``worksheet`` itself), ``(source_worksheet, "A1:D100")``, an
            openpyxl ``Table``, or the name of a worksheet table or defined
            name. Tables and names are referenced by name, so the
            PivotTable follows them when they grow.
        destination: Top-left cell of the report, such as ``"A1"``. Report
            filters are written there, one row each, with the PivotTable
            starting two rows below the last filter.
        name: PivotTable name, unique within the workbook.
        rows: Row fields, outermost first: field names or ``Field`` objects.
        columns: Column fields, outermost first: field names or ``Field``
            objects.
        values: Value fields: field names (summed), ``(field, aggregation)``
            pairs, or ``Value`` objects.
        filters: Report filter fields: field names, ``Field`` objects, or a
            mapping such as ``{"Channel": "Retail"}`` that selects one item.
        row: Single-field shorthand for ``rows``, kept from earlier releases.
        column: Single-field shorthand for ``columns``.
        value: Single-field shorthand for ``values``.
        aggregation: Aggregation for ``value``.
        layout: ``"tabular"`` (one column per row field), ``"outline"``, or
            ``"compact"`` (Excel's own default, all row fields in one column).
        values_on: ``"columns"`` puts several value fields side by side,
            ``"rows"`` stacks them.
        grand_total_row: Show the grand total row at the bottom.
        grand_total_column: Show the grand total column on the right.
        subtotals: ``True`` (Excel's default position for the layout),
            ``False``, ``"top"``, or ``"bottom"``. Tabular reports always
            subtotal at the bottom. ``Field(subtotal=...)`` overrides it for
            one field.
        sort: Default item order for row and column fields: ``None`` or
            ``"source"`` (order of first appearance), ``"ascending"``, or
            ``"descending"``. ``Field(sort=...)`` overrides it for one field.
        style: PivotTable style name, such as ``"PivotStyleMedium9"``.
        show_row_stripes: Band the rows.
        show_column_stripes: Band the columns.
        missing_caption: Text for cells without source data (Excel's "For
            empty cells show").
        row_header_caption: Replaces ``Row Labels``.
        column_header_caption: Replaces ``Column Labels``.
        grand_total_caption: Replaces ``Grand Total``.
        refresh_on_load: Let Excel rebuild the PivotTable from the source
            when it opens the file.

    Returns:
        The openpyxl ``TableDefinition`` that was attached to ``worksheet``.

    Raises:
        PivotBuildError: An argument or the source data cannot be turned into
            a PivotTable that Excel accepts.
    """
    if not isinstance(worksheet, Worksheet):
        raise PivotBuildError("target must be a normal, writable worksheet")
    wb = worksheet.parent

    row_specs = _axis_argument("row", row, "rows", rows)
    col_specs = _axis_argument("column", column, "columns", columns)
    value_specs = _value_argument(value, values, aggregation)
    filter_specs = as_filter_list(filters)

    if not isinstance(style, str) or not style:
        raise PivotBuildError("style must be a non-empty string")
    for label, flag in (
        ("refresh_on_load", refresh_on_load),
        ("grand_total_row", grand_total_row),
        ("grand_total_column", grand_total_column),
        ("show_row_stripes", show_row_stripes),
        ("show_column_stripes", show_column_stripes),
    ):
        if not isinstance(flag, bool):
            raise PivotBuildError(f"{label} must be a boolean")
    if layout not in LAYOUTS:
        raise PivotBuildError(f"layout must be one of: {', '.join(LAYOUTS)}")
    if values_on not in ("columns", "rows"):
        raise PivotBuildError("values_on must be 'columns' or 'rows'")
    if not (isinstance(subtotals, bool) or (isinstance(subtotals, str) and subtotals in ("top", "bottom"))):
        raise PivotBuildError("subtotals must be True, False, 'top', or 'bottom'")
    if sort is not None and sort not in SORTS:
        raise PivotBuildError(f"sort must be one of: {', '.join(SORTS)}")
    for label, caption in (
        ("missing_caption", missing_caption),
        ("row_header_caption", row_header_caption),
        ("column_header_caption", column_header_caption),
        ("grand_total_caption", grand_total_caption),
    ):
        if caption is not None and (not isinstance(caption, str) or not caption):
            raise PivotBuildError(f"{label} must be a non-empty string")

    _validate_name(wb, name)
    left, top = _destination_cell(destination)
    source_info = resolve_source(worksheet, source)
    data = read_source(source_info)
    headers, records = data.headers, data.records
    field_index = {header: idx for idx, header in enumerate(headers)}

    axis_specs = row_specs + col_specs + filter_specs
    requested = [spec.name for spec in axis_specs] + [spec.field for spec in value_specs]
    missing = list(dict.fromkeys(field for field in requested if field not in field_index))
    if missing:
        raise PivotBuildError(f"unknown source field(s): {', '.join(missing)}")
    axis_names = [spec.name for spec in axis_specs]
    if len(set(axis_names)) != len(axis_names):
        repeated = next(field for field in axis_names if axis_names.count(field) > 1)
        raise PivotBuildError(
            f"field {repeated!r} can be used only once across rows, columns, and filters"
        )
    if not value_specs:
        raise PivotBuildError("at least one value field is required")
    if not records:
        raise PivotBuildError("the source range has headers but no data rows")
    for spec in row_specs + col_specs:
        if spec.selected is not ALL:
            raise PivotBuildError(
                f"selected applies to report filters only; use items=[...] for {spec.name!r}"
            )
    for spec in filter_specs:
        if spec.sort_by is not None:
            raise PivotBuildError("sort_by does not apply to report filters")
        if spec.selected is not ALL and (spec.hide or spec.items is not None):
            raise PivotBuildError(
                f"filter {spec.name!r}: use either selected or hide/items, not both"
            )

    data_fields = _resolve_values(value_specs, field_index, headers, records)
    several = len(data_fields) > 1
    data_rows = several and values_on == "rows"
    data_cols = several and not data_rows

    # --- cache -------------------------------------------------------------
    axis_indices = {field_index[spec.name] for spec in axis_specs}
    value_indices = {field.index for field in data_fields}
    columns_of_values = list(zip(*records))
    field_caches = [
        build_field_cache(
            columns_of_values[idx],
            categorical=idx in axis_indices or idx not in value_indices,
        )
        for idx in range(len(headers))
    ]

    default_sort = sort or "source"
    default_subtotal = subtotals is not False
    groups: dict[int, dict] = {}
    extra_names: list[str] = []
    # Excel keeps field names and value captions in one namespace.
    taken_names = {fold_text(header) for header in headers}
    taken_names.update(fold_text(field.caption) for field in data_fields)

    def expand(spec: Field, axis: str) -> list[AxisField]:
        idx = field_index[spec.name]
        column_values = columns_of_values[idx]
        field_sort = spec.sort or default_sort
        if isinstance(spec.group, NumberGroup):
            grouping = number_grouping(column_values, spec.group, spec.name)
            groups[idx] = {"number": grouping}
            fields = [
                grouped_axis_field(
                    idx, spec.name, grouping.labels, grouping.positions, field_sort,
                    blank_group=grouping.blank_group,
                )
            ]
        elif spec.date_groups:
            start, end = date_group_bounds(column_values, spec.name)
            first_year = min(moment.year for moment in column_values)
            parts: dict[str, dict] = {}
            for part in DATE_GROUP_CACHE_ORDER:
                if part not in spec.date_groups:
                    continue
                group_name = date_group_name(part, spec.name)
                if fold_text(group_name) in taken_names:
                    raise PivotBuildError(
                        f"grouping {spec.name!r} needs the field name {group_name!r}, "
                        "which already exists"
                    )
                taken_names.add(fold_text(group_name))
                parts[part] = {
                    "index": len(headers) + len(extra_names),
                    "name": group_name,
                    "items": date_group_items(part, start, end, column_values),
                }
                extra_names.append(group_name)
            groups[idx] = {"date": parts, "start": start, "end": end}
            fields = []
            for part in spec.date_groups:  # coarsest first, like Excel
                info = parts[part]
                positions = [date_group_position(part, moment, first_year) for moment in column_values]
                fields.append(
                    grouped_axis_field(info["index"], info["name"], info["items"], positions, field_sort)
                )
                info["field"] = fields[-1]
            if len(fields) > 1 and (spec.hide or spec.items is not None or spec.selected is not ALL):
                raise PivotBuildError(
                    f"hide, items, and selected need a single date group on {spec.name!r}"
                )
            if len(fields) > 1 and spec.sort_by is not None:
                raise PivotBuildError(f"sort_by needs a single date group on {spec.name!r}")
        else:
            fields = [
                plain_axis_field(idx, spec.name, field_caches[idx], field_sort)
            ]
            fields[0].number_format = data.date_formats[idx]
        for field in fields:
            field.subtotal = default_subtotal if spec.subtotal is None else spec.subtotal
        if spec.sort_by is not None:
            if field_sort == "source":
                raise PivotBuildError("sort_by needs sort='ascending' or sort='descending'")
            captions = [candidate.caption for candidate in data_fields]
            if spec.sort_by not in captions:
                raise PivotBuildError(
                    f"sort_by {spec.sort_by!r} is not a value field; use one of: "
                    + ", ".join(captions)
                )
            fields[0].sort_by = spec.sort_by
            fields[0].extra["sort_data"] = captions.index(spec.sort_by)
        _apply_visibility(fields[0], spec, axis)
        return fields

    row_fields = [field for spec in row_specs for field in expand(spec, "row")]
    col_fields = [field for spec in col_specs for field in expand(spec, "column")]
    page_fields = [field for spec in filter_specs for field in expand(spec, "filter")]

    # --- records that survive the filters ------------------------------------
    filtering = [
        (field, _visible_positions(field))
        for field in row_fields + col_fields + page_fields
        if field.selected is not None or any(item.hidden for item in field.items)
    ]
    totals = Totals(1 + max(field.slot for field in data_fields))
    slot_sources = _slot_sources(data_fields)
    row_paths = set()
    col_paths = set()
    for number, record in enumerate(records):
        if any(field.positions[number] not in visible for field, visible in filtering):
            continue
        row_path = tuple(field.positions[number] for field in row_fields)
        col_path = tuple(field.positions[number] for field in col_fields)
        row_paths.add(row_path)
        col_paths.add(col_path)
        totals.add(row_path, col_path, [record[idx] for idx in slot_sources])
    if not row_paths:
        raise PivotBuildError("the filters and hidden items exclude every source record")

    # --- layout ------------------------------------------------------------
    def row_sort_value(level, path):
        return totals.raw(path, (), data_fields[row_fields[level].extra["sort_data"]])

    def col_sort_value(level, path):
        return totals.raw((), path, data_fields[col_fields[level].extra["sort_data"]])

    subtotal_top = layout != "tabular" and subtotals != "bottom"
    row_lines = axis_lines(
        build_tree(row_paths),
        row_fields,
        len(data_fields) if data_rows else 0,
        form="tabular" if layout == "tabular" else "outline",
        order=sibling_order(row_fields, row_sort_value),
        grand=grand_total_row,
        subtotal_top=subtotal_top,
    )
    col_lines = axis_lines(
        build_tree(col_paths),
        col_fields,
        len(data_fields) if data_cols else 0,
        form="tabular",
        order=sibling_order(col_fields, col_sort_value),
        grand=grand_total_column,
    )
    missing_value = missing_cell_value(missing_caption)
    report = build_report(
        row_fields=row_fields,
        col_fields=col_fields,
        data_fields=data_fields,
        data_on_rows=data_rows,
        layout=layout,
        row_lines=row_lines,
        col_lines=col_lines,
        totals=totals,
        row_header_caption=row_header_caption or "Row Labels",
        col_header_caption=column_header_caption or "Column Labels",
        grand_total_caption=grand_total_caption or "Grand Total",
        missing_value=missing_value,
    )

    # --- placement ---------------------------------------------------------
    page_rows = len(page_fields) + 1 if page_fields else 0
    table_top = top + page_rows
    total_width = max(report.width, 2) if page_fields else report.width
    total_height = page_rows + report.height
    right = left + total_width - 1
    bottom = top + total_height - 1
    if bottom > 1048576 or right > 16384:
        raise PivotBuildError("PivotTable output exceeds Excel worksheet limits")
    if worksheet is source_info.worksheet and not (
        right < source_info.min_col
        or left > source_info.max_col
        or bottom < source_info.min_row
        or top > source_info.max_row
    ):
        raise PivotBuildError("PivotTable output must not overlap its source range")
    _ensure_blank(worksheet, top, left, total_height, total_width)

    # Nothing has been modified up to this point; every check has passed.
    value_formats = [
        field.number_format or (_PERCENT_FORMAT if field.show_as != "normal" else None)
        for field in data_fields
    ]
    _render(
        worksheet,
        report,
        left=left,
        top=top,
        table_top=table_top,
        page_fields=page_fields,
        value_formats=value_formats,
    )

    # --- cache definition --------------------------------------------------
    cache_fields = []
    for idx, (header, field_cache) in enumerate(zip(headers, field_caches)):
        group = groups.get(idx, {})
        field_group = None
        if "number" in group:
            field_group = group["number"].field_group(idx)
        elif "date" in group:
            field_group = FieldGroup(par=max(info["index"] for info in group["date"].values()))
        cache_fields.append(
            CacheField(
                name=header,
                sharedItems=field_cache.shared_items,
                fieldGroup=field_group,
                uniqueList=None,
                numFmtId=_number_format_id(wb, data.date_formats[idx]) or 0,
                sqlType=None,
                hierarchy=None,
                level=None,
                databaseField=None,
            )
        )
    for idx, group in groups.items():
        for part in DATE_GROUP_CACHE_ORDER:
            info = group.get("date", {}).get(part)
            if info is None:
                continue
            cache_fields.append(
                CacheField(
                    name=info["name"],
                    fieldGroup=date_group_field(
                        part, idx, group["start"], group["end"], info["items"]
                    ),
                    uniqueList=None,
                    numFmtId=0,
                    sqlType=None,
                    hierarchy=None,
                    level=None,
                    databaseField=False,
                )
            )

    cache_id = _next_cache_id(wb)
    if source_info.name is not None:
        worksheet_source = WorksheetSource(name=source_info.name)
    else:
        worksheet_source = WorksheetSource(
            ref=source_info.ref, sheet=source_info.worksheet.title
        )
    cache = CacheDefinition(
        saveData=None,
        # openpyxl deduplicates caches by serialized definition equality, but
        # does not repair the referencing cacheIds. Persist per-pivot builder
        # provenance so independent caches stay distinct after save/load/save.
        refreshedBy=f"openpyxl-pivots ({name})",
        refreshOnLoad=refresh_on_load,
        enableRefresh=None,
        createdVersion=6,
        refreshedVersion=8,
        minRefreshableVersion=3,
        recordCount=len(records),
        cacheSource=CacheSource(type="worksheet", worksheetSource=worksheet_source),
        cacheFields=cache_fields,
    )
    cache.records = RecordList(r=build_cache_records(records, field_caches))

    # --- table definition --------------------------------------------------
    compact = layout == "compact"
    outline = layout != "tabular"
    axis_of = {}
    for axis, fields in (("axisRow", row_fields), ("axisCol", col_fields), ("axisPage", page_fields)):
        for field in fields:
            axis_of[field.index] = (axis, field)

    pivot_fields = []
    for idx in range(len(cache_fields)):
        axis, field = axis_of.get(idx, (None, None))
        options = dict(
            axis=axis,
            dataField=True if idx in value_indices else None,
            showAll=False,
            compact=compact,
            outline=outline,
            subtotalTop=subtotal_top,
            includeNewItemsInFilter=True,
        )
        if field is not None:
            options.update(
                items=_field_items(field),
                defaultSubtotal=field.subtotal,
                numFmtId=_number_format_id(wb, field.number_format),
                multipleItemSelectionAllowed=True if field.multiple else None,
            )
            if field.sort in ("ascending", "descending"):
                options["sortType"] = field.sort
            if field.sort_by is not None:
                options["autoSortScope"] = _auto_sort_scope(field.extra["sort_data"])
        elif "date" in groups.get(idx, {}):
            # Excel keeps the members of a grouped date field listed even
            # though only its Years/Quarters/Months fields are on an axis.
            count = field_caches[idx].shared_items.count
            options["items"] = [FieldItem(x=item) for item in range(count)] + [
                FieldItem(t="default")
            ]
            options["numFmtId"] = _number_format_id(wb, data.date_formats[idx])
        pivot_fields.append(PivotField(**options))

    row_field_refs = [RowColField(x=field.index) for field in row_fields]
    col_field_refs = [RowColField(x=field.index) for field in col_fields]
    if data_rows:
        row_field_refs.append(RowColField(x=_DATA_FIELD))
    if data_cols:
        col_field_refs.append(RowColField(x=_DATA_FIELD))

    table_left = get_column_letter(left)
    table_right = get_column_letter(left + report.width - 1)
    pivot = TableDefinition(
        name=name,
        cacheId=cache_id,
        dataOnRows=data_rows,
        dataCaption="Values",
        grandTotalCaption=grand_total_caption,
        missingCaption=missing_caption,
        updatedVersion=8,
        minRefreshableVersion=3,
        createdVersion=6,
        useAutoFormatting=True,
        applyWidthHeightFormats=True,
        itemPrintTitles=True,
        indent=0,
        compact=compact,
        compactData=compact,
        outline=outline,
        outlineData=outline,
        rowGrandTotals=grand_total_row,
        colGrandTotals=grand_total_column,
        multipleFieldFilters=False,
        rowHeaderCaption=row_header_caption,
        colHeaderCaption=column_header_caption,
        location=Location(
            ref=f"{table_left}{table_top}:{table_right}{table_top + report.height - 1}",
            firstHeaderRow=1,
            firstDataRow=report.header_rows,
            firstDataCol=report.label_columns,
            rowPageCount=len(page_fields) or None,
            colPageCount=1 if page_fields else None,
        ),
        pivotFields=pivot_fields,
        rowFields=row_field_refs,
        rowItems=[_axis_item(line) for line in row_lines],
        colFields=col_field_refs,
        colItems=[_axis_item(line) for line in col_lines],
        pageFields=[
            PageField(fld=field.index, item=field.selected, hier=-1) for field in page_fields
        ],
        dataFields=[
            PivotDataField(
                name=field.caption,
                fld=field.index,
                subtotal=field.aggregation,
                showDataAs=field.show_as,
                baseField=0,
                baseItem=0,
                numFmtId=_number_format_id(wb, number_format),
            )
            for field, number_format in zip(data_fields, value_formats)
        ],
        pivotTableStyleInfo=PivotTableStyle(
            name=style,
            showRowHeaders=True,
            showColHeaders=True,
            showRowStripes=show_row_stripes,
            showColStripes=show_column_stripes,
            showLastColumn=False,
        ),
    )
    pivot.cache = cache
    worksheet.add_pivot(pivot)
    return pivot


# --- arguments -------------------------------------------------------------


def _axis_argument(single_name, single, plural_name, plural) -> list[Field]:
    if single is not None and plural is not None:
        raise PivotBuildError(f"use either {single_name} or {plural_name}, not both")
    if single is not None:
        return [as_field(single, single_name)]
    return as_field_list(plural, plural_name)


def _value_argument(value, values, aggregation) -> list[Value]:
    if value is not None and values is not None:
        raise PivotBuildError("use either value or values, not both")
    if aggregation is not None and (
        not isinstance(aggregation, str) or aggregation not in AGGREGATIONS
    ):
        raise PivotBuildError(f"aggregation must be one of: {', '.join(AGGREGATIONS)}")
    if value is not None:
        if isinstance(value, str):
            return [Value(value, aggregation or "sum")]
        if aggregation is not None:
            raise PivotBuildError("aggregation applies only when value is a field name")
        return [as_value(value)]
    if aggregation is not None and values is not None:
        raise PivotBuildError(
            "aggregation applies to value=...; give each entry of values its own aggregation"
        )
    return as_value_list(values)


def _resolve_values(value_specs, field_index, headers, records) -> list[DataField]:
    captions = [spec.caption for spec in value_specs]
    folded = [fold_text(caption) for caption in captions]
    for caption in captions:
        if folded.count(fold_text(caption)) > 1:
            raise PivotBuildError(
                f"value field caption {caption!r} is used more than once; set Value(name=...)"
            )
    header_names = {fold_text(header) for header in headers}
    slots: dict[int, int] = {}
    resolved = []
    for spec in value_specs:
        if fold_text(spec.caption) in header_names:
            raise PivotBuildError(
                f"value field caption {spec.caption!r} must differ from the source field names"
            )
        idx = field_index[spec.field]
        _validate_values(records, idx, spec.aggregation, spec.field)
        resolved.append(
            DataField(
                caption=spec.caption,
                index=idx,
                aggregation=spec.aggregation,
                show_as=spec.show_as,
                number_format=spec.number_format,
                slot=slots.setdefault(idx, len(slots)),
            )
        )
    return resolved


def _slot_sources(data_fields) -> list[int]:
    sources: dict[int, int] = {}
    for field in data_fields:
        sources[field.slot] = field.index
    return [sources[slot] for slot in range(len(sources))]


def _validate_name(workbook, name: str) -> None:
    if not isinstance(name, str) or not name.strip():
        raise PivotBuildError("name must be a non-empty string")
    existing = {
        pivot.name.casefold()
        for ws in workbook.worksheets
        for pivot in ws._pivots
    }
    if name.casefold() in existing:
        raise PivotBuildError(f"PivotTable name already exists: {name}")


def _validate_values(records, value_idx, aggregation, field_name):
    if aggregation in COUNTING_AGGREGATIONS:
        return
    for record in records:
        value = record[value_idx]
        if value is not None and not is_number(value):
            raise PivotBuildError(
                f"{aggregation} requires numeric values in {field_name!r}; found {value!r}"
            )


def _apply_visibility(field: AxisField, spec: Field, axis: str) -> None:
    lookup = {item.key: position for position, item in enumerate(field.items)}
    if "blank_position" in field.extra:
        # None names the number group that holds the blank cells.
        lookup.setdefault(cache_key(None), field.extra["blank_position"])

    def position_of(value: Any) -> int:
        scalar = value is None or isinstance(value, (str, bool, date, datetime)) or is_number(value)
        try:
            position = lookup.get(cache_key(value)) if scalar else None
        except OverflowError:  # an int too large to be an Excel number
            position = None
        if position is None:
            raise PivotBuildError(f"field {field.name!r} has no item {value!r}")
        if field.items[position].placeholder:
            raise PivotBuildError(f"field {field.name!r} has no item {value!r}")
        return position

    if spec.selected is not ALL:
        field.selected = position_of(spec.selected)
        return
    if spec.items is not None:
        keep = {position_of(value) for value in spec.items}
        for position, item in enumerate(field.items):
            item.hidden = position not in keep and not item.placeholder
    elif spec.hide:
        for value in spec.hide:
            field.items[position_of(value)].hidden = True
    if not any(item.hidden for item in field.items):
        return
    if all(item.hidden or item.placeholder for item in field.items):
        raise PivotBuildError(f"field {field.name!r} must keep at least one item visible")
    if axis == "filter":
        field.multiple = True


def _visible_positions(field: AxisField) -> set[int]:
    if field.selected is not None:
        return {field.selected}
    return {position for position, item in enumerate(field.items) if not item.hidden}


# --- OOXML pieces ----------------------------------------------------------


def _number_format_id(workbook, number_format: str | None) -> int | None:
    if not number_format:
        return None
    builtin = builtin_format_id(number_format)
    if builtin is not None:
        return builtin
    return workbook._number_formats.add(number_format) + BUILTIN_FORMATS_MAX_SIZE


def _field_items(field: AxisField) -> list[FieldItem]:
    items = [
        FieldItem(x=item.x, h=True if item.hidden else None) for item in field.items
    ]
    if field.subtotal:
        items.append(FieldItem(t="default"))
    return items


def _axis_item(line) -> RowColItem:
    """Encode member zero using OOXML's omitted-value default.

    Excel writes the first member as ``<i><x/></i>`` and grand totals as
    ``<i t="grand"><x/></i>``.  A literal ``v="0"`` is semantically similar
    but was one of the structures Excel normalized while repairing v0.1.
    """
    kind = {GRAND: "grand", SUBTOTAL: "default"}.get(line.kind, "data")
    return RowColItem(
        t=kind,
        r=line.r,
        i=line.data or 0,
        x=[Index(v=None if member == 0 else member) for member in line.x],
    )


def _auto_sort_scope(data_index: int) -> AutoSortScope:
    return AutoSortScope(
        pivotArea=PivotArea(
            dataOnly=False,
            outline=False,
            fieldPosition=0,
            references=[
                Reference(field=_DATA_REFERENCE, selected=False, x=[Index(v=data_index)])
            ],
        )
    )


def _next_cache_id(workbook) -> int:
    ids = [
        pivot.cacheId
        for ws in workbook.worksheets
        for pivot in ws._pivots
        if pivot.cacheId is not None
    ]
    # Zero is schema-valid, but native Excel-created caches conventionally use
    # positive identifiers and Excel reassigned the v0.1 cache during repair.
    return max(ids, default=0) + 1


# --- worksheet output ------------------------------------------------------


def _render(ws, report, *, left, top, table_top, page_fields, value_formats):
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    total_fill = PatternFill("solid", fgColor="E2F0D9")
    bold = Font(bold=True)

    for offset, field in enumerate(page_fields):
        _write_label(ws, top + offset, left, field.name)
        caption = _page_caption(field)
        selected = _write_label(ws, top + offset, left + 1, caption)
        if field.number_format and isinstance(caption, (date, datetime)):
            selected.number_format = field.number_format
        ws.cell(top + offset, left).font = bold

    for (row, column), value in report.cells.items():
        cell_row, cell_column = table_top + row, left + column
        data = report.value_cells.get((row, column))
        if data is None or (isinstance(value, str) and (row, column) in report.missing_cells):
            cell = _write_label(ws, cell_row, cell_column, value)
        else:
            cell = ws.cell(cell_row, cell_column, value)
        if data is not None and value_formats[data] and not isinstance(value, str):
            cell.number_format = value_formats[data]
        field = report.item_cells.get((row, column))
        if field is not None and field.number_format and isinstance(value, (date, datetime)):
            cell.number_format = field.number_format

    def paint(row, font, fill=None):
        for column in range(left, left + report.width):
            cell = ws.cell(table_top + row, column)
            cell.font = font
            if fill is not None:
                cell.fill = fill

    for row in range(report.header_rows):
        paint(row, bold, header_fill)
    for row in report.total_rows:
        paint(row, bold)
    for row in report.grand_rows:
        paint(row, bold, total_fill)

    # Pivot labels such as "Sum of Revenue" and "Grand Total" should be
    # visible before Excel performs its own refresh/autofit pass.
    longest: dict[int, int] = {}
    for (row, column), value in report.cells.items():
        longest[column] = max(longest.get(column, 0), len(str(value)))
    for offset, field in enumerate(page_fields):
        longest[0] = max(longest.get(0, 0), len(field.name))
        longest[1] = max(longest.get(1, 0), len(str(_page_caption(field))))
    for column in range(max(report.width, 2 if page_fields else 0)):
        natural_width = longest.get(column, 6) + 2
        letter = get_column_letter(left + column)
        wanted = min(max(natural_width, 10), 22)
        # Never narrow a column another report or the user already widened.
        dimension = ws.column_dimensions.get(letter)
        if dimension is None or dimension.width is None or dimension.width < wanted:
            ws.column_dimensions[letter].width = wanted


def _page_caption(field: AxisField):
    if field.selected is not None:
        return field.items[field.selected].label
    if not field.multiple:
        return "(All)"
    visible = [item for item in field.items if not item.hidden and not item.placeholder]
    if len(visible) == 1:
        return visible[0].label
    return "(Multiple Items)"


def _write_label(ws, row, col, value):
    cell = ws.cell(row, col, value)
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def _destination_cell(destination):
    if not isinstance(destination, str):
        raise PivotBuildError("destination must be a single cell")
    try:
        min_col, min_row, max_col, max_row = range_boundaries(destination.replace("$", ""))
    except ValueError as exc:
        raise PivotBuildError(f"invalid destination: {destination}") from exc
    if (None in (min_col, min_row, max_col, max_row)
            or (min_col, min_row) != (max_col, max_row)
            or not (1 <= min_col <= 16384 and 1 <= min_row <= 1048576)):
        raise PivotBuildError("destination must be a single cell within Excel worksheet limits")
    return min_col, min_row


def _ensure_blank(ws, min_row, min_col, height, width):
    max_row, max_col = min_row + height - 1, min_col + width - 1
    if max_row > 1048576 or max_col > 16384:
        raise PivotBuildError("PivotTable output exceeds Excel worksheet limits")
    for merged in ws.merged_cells.ranges:
        if not (max_col < merged.min_col or min_col > merged.max_col
                or max_row < merged.min_row or min_row > merged.max_row):
            raise PivotBuildError(f"PivotTable output overlaps merged cells: {merged}")
    occupied = []
    if height * width <= len(ws._cells):
        candidates = (
            ws._cells.get((row, col))
            for row in range(min_row, min_row + height)
            for col in range(min_col, min_col + width)
        )
    else:
        candidates = (
            cell
            for (row, col), cell in ws._cells.items()
            if min_row <= row <= max_row and min_col <= col <= max_col
        )
    for cell in candidates:
        if cell is not None and cell.value is not None:
            occupied.append(cell.coordinate)
    if occupied:
        raise PivotBuildError(
            "PivotTable output would overwrite non-empty cells: " + ", ".join(sorted(occupied)[:5])
        )


__all__ = ["PivotBuildError", "add_pivot_table", "DIV0"]
