# Changelog

All notable changes to this project are documented here.

## 0.4.0 - 2026-12-18

### Added

- A worked example on the Palmer Penguins dataset (`docs/penguins.md`): six
  PivotTables with pictures from Excel, the same reports in pandas, and a test
  that compares them cell by cell. `examples/penguins_excel.py` re-checks the
  reports in desktop Excel and regenerates the pictures.
- pandas is a development dependency, for that comparison.
- The docstrings of `add_pivot_table`, `Field`, `Value`, and `NumberGroup`
  describe every argument, in a format the API reference can render.
- A documentation site built with MkDocs (`mkdocs.yml`), ready for Read the
  Docs (`.readthedocs.yaml`): home page, user guide, and validation pages
  taken from the README, the worked example, an API reference generated from
  the docstrings, and the changelog. CI builds it in strict mode.
- The README opens with badges, a short introduction, and a picture of its
  example in Excel (`examples/readme_excel.py` regenerates the picture).
- `NumberGroup` now groups a number field that has empty cells, as Excel
  does: the blanks join the first range, which is labelled `(blank)` when the
  start is automatic and, for example, `<170 or (blank)` when `start=170` is
  given. `None` names that item in `hide`, `items`, and `selected`. Text,
  booleans, or a field without any number are still refused, as Excel
  refuses them. The penguins example groups flipper lengths this way.
- 14 catalogue cases for number grouping (117 in all), and random number
  groupings with blanks in the oracle's fuzzing.

### Fixed

- A number above an explicit `NumberGroup` end now counts in the `>` item even
  when the last range's label reaches past the end: for `start=4, end=15` in
  steps of 10, Excel shows 21 under `>24`, not `14-23`.

## 0.3.0 - 2026-12-13

The first release published on PyPI.

### Added

- Any number of row and column fields (`rows=`, `columns=`), several value
  fields (`values=`) on columns or rows (`values_on=`), and report filters
  (`filters=`) with one, several, or all items selected.
- `Field` and `Value` descriptions: per-field sorting (by label or by a value),
  hidden/visible items, subtotals, custom value captions, number formats, and
  "show values as" percentages of the grand total, row, or column.
- Compact and outline layouts next to the tabular one; subtotal position;
  grand totals for rows and columns can be switched off; custom captions for
  the headers, the grand total, and empty cells; style and banding options.
- Date grouping by years, quarters, months, and days, and number grouping with
  `NumberGroup`, including the grouped cache fields Excel creates.
- `product`, `stdDev`, `stdDevp`, `var`, and `varp` aggregations.
- Worksheet tables and defined names as sources.
- A catalogue of 103 PivotTable configurations verified against desktop Excel,
  an Excel oracle (`tests/excel_oracle.py`) with random-configuration fuzzing,
  and an offline test that compares the package with Excel's recorded answers.

### Changed

- Cells without source records are now empty for `sum`, `count`, and
  `countNums` too, which is what Excel shows; 0.2 wrote `0`.
- A source field may be used on an axis and in the values at the same time.
- Value captions must differ from the source field names (Excel's rule) and
  from the names of generated group fields such as `Years (Date)`.
- Header cells holding a formula or an Excel error are rejected like data cells.
- Numbers beyond ±9.99999999999999E+307 are rejected: Excel opens such a
  worksheet but refuses a PivotTable cache built from it.
- Sums, products, variances, and percentages that overflow are written as
  `#NUM!`, as Excel shows them, instead of `inf`/`nan`.
- `NumberGroup` bounds beyond Excel's number range are rejected.
- A percentage of a row, column, or grand total without any number is
  `#DIV/0!`, as in Excel, instead of an empty cell.
- Sorting by a value counts empty cells as 0 and puts errors last, as Excel does.
- Column widths are only increased, never reduced.
- The builder is split into `spec`, `source`, `cache`, `aggregate`, `layout`,
  and `builder` modules; `openpyxl_pivots.builder._build_field_cache` and
  `_cache_key` remain as aliases.

### Fixed

- Text items that differ only by case (`north`, `North`) are one item, as in
  Excel. Writing them as separate shared items produced workbooks that Excel
  refused to open. Source headers are compared the same way.
- Boolean item labels are written as the text `TRUE`/`FALSE` Excel shows.
- Sorting a field with dates before 1970 no longer fails on Windows.
- `hide`, `items`, and `selected` find the items of a date-grouped field
  (`Field("Date", group="months", hide=["Jan"])`).
- With explicit `NumberGroup` bounds, the `<start` and `>end` items that hold
  out-of-range values can be hidden or selected and respect `items=[...]`.
- `filters={"name": ...}` works for a source column called `name`.
- Defined names pointing at a sheet with an apostrophe in its title resolve.
- Broken table definitions, extreme number-group ranges, and Python integers
  too large for a float raise `PivotBuildError` instead of leaking other
  exception types.
- A `missing_caption` spelled like an error (`"#DIV/0!"`) no longer turns real
  error cells into text; a selected date in a report filter keeps the source
  number format.
- The source is read in one streaming pass and each column is indexed once.

### Earlier unreleased changes

- Keep independent pivot caches distinct across repeated openpyxl save/load
  cycles by recording per-pivot builder provenance in `refreshedBy`.
- Use consistent numeric/date keys for both cache indexing and aggregation;
  equivalent `int`/`float` and `date`/`datetime` labels no longer lose values.
- Replace quadratic cache scans and repeated column-total scans with lookups.
- Correct numeric-plus-blank cache flags, declare long text, and avoid combining
  numeric and date bounds in mixed caches.
- Reject malformed ranges, cross-workbook sources, merged/occupied output,
  non-finite numbers, timezone-aware dates, formulas, and Excel errors explicitly.
  Formula/error rejection replaces the previous conversion to cache text.
- Preserve quoted sheet names and literal formula-like text labels.
- Expand semantic XML, aggregation, package-relationship, and failure tests;
  exercise both XML backends and installed distribution artifacts in CI.
- Add an opt-in desktop Excel open/refresh/save test and synthetic benchmark.

## 0.2.2 - 2026-08-21

- Route date fields containing blanks through the mixed-item cache path so the
  generated cache declares both `containsBlank` and `containsSemiMixedTypes`.
- Mark boolean shared items as strings, matching the attributes Microsoft Excel
  requires when a boolean field also contains blanks.
- Add regression coverage for date-plus-blank and boolean-plus-blank axis fields.

## 0.2.1 - 2026-08-21

- Mark text-or-blank shared-item caches as semi-mixed so Microsoft Excel can
  open PivotTables whose row or column field contains blank values.
- Raise a descriptive `PivotBuildError` when `row`, `column`, or `value` is not
  a single field name instead of leaking an internal unhashable-type error.
- Add regression coverage for blank categorical axis values.

## 0.2.0 - 2026-08-20

- Correct the PivotTable location for Excel's two-header-row layout.
- Use positive pivot-cache identifiers.
- Match Excel's axis-item encoding and simplify cache-field attributes.
- Add Microsoft Excel validation following the corrections.

## 0.1.0 - 2026-08-20

- Add the initial worksheet-backed PivotTable builder.
- Support one row field, an optional column field, one value field, and six
  aggregation modes.
- Materialize the initial result and mark the cache for refresh on load.
