# Testing and performance

## Automated tests

```console
python -m pip install -e ".[dev]"
python -m unittest discover -s tests -v
pytest
```

The suite has four layers:

- `test_excel_reference.py` builds every configuration in `tests/cases.py` and
  compares the report cells, the PivotTable location, the row/column items, and
  the field items with what desktop Excel recorded for the same configuration
  in `tests/fixtures/excel_reference.json`. It also checks that nothing is
  written outside the report and that each case survives an openpyxl
  load/save round trip. This runs everywhere; it needs neither Windows nor Excel.
- `test_features.py` spells out hand-checked reports for each feature, so the
  expected behaviour can be read without the fixture.
- `test_validation.py` checks every rejected argument and that a rejected call
  leaves the worksheet, the workbook's number formats, and the pivot list
  untouched.
- `test_internals.py`, `test_builder.py`, `test_regressions.py`, and
  `test_package.py` cover aggregation maths, Excel's item identity and sort
  order, grouping labels, cache XML attributes, package relationships, and
  save/load/save cycles with several pivots.

CI tests Python 3.9–3.13 with both stdlib XML and lxml, then installs and tests
the wheel and sdist.

The cache comparison test bounds equality operations instead of wall-clock time
to catch the quadratic algorithm without a machine-dependent timing threshold.

## Desktop Excel

### The oracle

`tests/excel_oracle.py` asks a real Excel what a generated PivotTable should
look like. On Windows with desktop Excel installed:

```powershell
python -m pip install -e ".[dev]" pywin32
python tests/excel_oracle.py                      # every catalogue case
python tests/excel_oracle.py compact_two_rows --show
python tests/excel_oracle.py --fuzz 60 --seed 1   # random configurations
python tests/excel_oracle.py --write              # re-record the fixture
```

For each case the workbook is saved with `refresh_on_load=False`, so Excel
first shows exactly the cells this package wrote. The oracle then requires that

1. Excel opens the file with a normal load (no repair) and finds the PivotTable;
2. the report range and every cell are identical before and after
   `RefreshTable()` - whatever the package wrote is what Excel computes;
3. after Excel saves the workbook, its own `pivotTableDefinition` has the same
   location, row/column/page/data fields, row and column items, and field items
   (including hidden ones) as the one this package wrote.

`--write` stores Excel's refreshed cells and saved definition as the fixture,
and refuses to do so while any case differs. Re-record the fixture whenever a
case is added or its expected output changes, and mention the Excel version and
build in the pull request (they are printed and stored in the fixture).

It launches a separate, hidden Excel instance that is quit even if a case
fails. No user workbooks are opened.

### Opt-in test

```powershell
$env:OPENPYXL_PIVOTS_EXCEL = "1"
python -m unittest discover -s tests -p test_excel.py -v
```

This runs the whole catalogue plus 25 random configurations through the oracle
(`OPENPYXL_PIVOTS_EXCEL_FUZZ` and `OPENPYXL_PIVOTS_EXCEL_SEED` change the
batch). It is skipped unless explicitly enabled.

### What this does and does not show

The fixture was recorded with Excel 16.0 build 20326 (English, Windows); the
latest fuzz runs (four of 60 configurations) matched Excel completely. An
earlier run found one mismatch, a percentage of a blank total, which is now a
catalogue case. A green
ordinary CI run means "still identical to that recording", not "validated in
your Excel". Known gaps:

- Sorting depends on the user's locale and custom lists; the package assumes
  Excel's English month and weekday lists and an approximation of the Windows
  word sort. A field mixing names from several custom lists (`Mon` and `Jan`)
  is ordered by Excel in a way that is not reproduced.
- A field sorted by a value keeps items with equal values in label order.
  Excel arranges such ties in an order that depends on what it sorted before
  (two refreshes of the same file can differ from a fresh sort), so a refresh
  may move them. The catalogue therefore sorts by values without ties.
- Numbers of magnitude 1e308 and above are rejected. Excel opens a worksheet
  holding them, turns the largest into errors, and refuses some PivotTable
  caches that contain them.
- Number-like captions for empty cells are converted the way this Excel build
  does it (observed for whole numbers from -32000 to 32767).
- Only the visible structure is compared, not styles or column widths.

## Benchmark

```console
PYTHONPATH=src python benchmarks/benchmark_builder.py --rows 2000 --columns 11 --repeats 3
```

The script reports median build and save times separately. Workbook setup is
excluded. It uses ten row labels, four column labels, and distinct strings in
every additional source column, exposing the former cache-indexing bottleneck.
Use the same script, runtime, arguments, and machine for both revisions.

This is synthetic data, not the previously reported 35,380-row survey dataset.
Results should not be interpreted as a speedup guarantee for that dataset.

The feature work in 0.3.0 kept this workload on par with the previous code
(0.26 s versus 0.30 s to build 2,000 rows, 5.8 s versus 5.9 s for 35,380 rows,
same machine, Python 3.12.9; saving is unchanged at 0.6 s and 10.9 s). The table below is the earlier comparison.

Measured locally on Python 3.12.13 / openpyxl 3.1.5, with 2,000 rows and 11
columns (three repetitions, median):

| Revision | Build | Save |
| --- | ---: | ---: |
| `60203a9` baseline | 8.347 s | 0.338 s |
| Review changes | 0.229 s | 0.370 s |

The build improvement is about 36× for this high-cardinality workload. A single
35,380-row/11-column run of the review changes took 4.989 s to build and 7.254 s
to save; no matching baseline was timed at that size.

## Cache compatibility notes

The original 0.2.2 date/blank and boolean/blank corrections are retained. New
regressions also check numeric/blank fields on both axes. Blank-only and inline
numeric cache records are different cases: attributes describing shared items
need not be present when there are no shared items.

Microsoft's [SharedItems reference](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.shareditems)
documents blank flags, long-text declarations, and the rule against mixing date
and numeric bounds. The Office-specific boolean/text flags also follow the
desktop Excel evidence recorded with PR #1.

openpyxl 3.1.5 deduplicates caches by serialized definition equality but does not
consistently remap the referencing cache IDs. Generated independent caches now
carry per-pivot builder provenance in the standard `refreshedBy` attribute, which
keeps them distinct after loading and saving. This protects newly generated
caches; it is not a repair utility for pre-existing damaged workbooks.
