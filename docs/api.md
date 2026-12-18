# API reference

Everything below is importable from `openpyxl_pivots`:

```python
from openpyxl_pivots import ALL, Field, NumberGroup, PivotBuildError, Value, add_pivot_table
```

::: openpyxl_pivots.add_pivot_table

::: openpyxl_pivots.Field

::: openpyxl_pivots.Value

::: openpyxl_pivots.NumberGroup

## `ALL`

The default for `Field.selected`: a report filter that shows every item,
displayed by Excel as `(All)`. Pass it to make that explicit:

```python
add_pivot_table(..., filters=[Field("Channel", selected=ALL)])
```

::: openpyxl_pivots.PivotBuildError

::: openpyxl_pivots.install
