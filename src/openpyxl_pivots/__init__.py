"""Native PivotTable creation for openpyxl."""

from .builder import add_pivot_table
from .errors import PivotBuildError
from .spec import ALL, Field, NumberGroup, Value

__all__ = [
    "ALL",
    "Field",
    "NumberGroup",
    "PivotBuildError",
    "Value",
    "add_pivot_table",
    "install",
]
__version__ = "0.3.0"


def install():
    """Install ``Worksheet.add_pivot_table`` as a convenience method."""
    from openpyxl.worksheet.worksheet import Worksheet

    if not hasattr(Worksheet, "add_pivot_table"):
        Worksheet.add_pivot_table = add_pivot_table
