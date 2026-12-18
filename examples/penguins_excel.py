"""Check the penguin reports in desktop Excel and export pictures of them.

Windows only; needs desktop Excel and ``pywin32``.  The workbook from
``penguins.py`` is saved with ``refresh_on_load=False``, so Excel first shows
exactly the cells this package wrote.  For every PivotTable the script then

* reads the report, refreshes the PivotTable, and reads it again: the two must
  be identical, so the numbers on the sheet are the numbers Excel computes;
* exports the refreshed report as ``docs/images/penguins-<sheet>.png``.

    python examples/penguins_excel.py
"""
from __future__ import annotations

import sys
import time
from pathlib import Path
from tempfile import TemporaryDirectory

from penguins import REPORTS, build_workbook

IMAGES = Path(__file__).resolve().parent.parent / "docs" / "images"
XL_SCREEN, XL_PICTURE = 1, -4147
SCALE = 2  # pictures at twice the size on screen, for high-DPI displays


def _same(left, right):
    if isinstance(left, float) and isinstance(right, float):
        return abs(left - right) <= 1e-12 * max(1.0, abs(left), abs(right))
    return left == right


def _values(cell_range):
    return [list(row) for row in cell_range.Value2]


def export_picture(sheet, cell_range, path):
    """Save a picture of ``cell_range`` as it looks on screen."""
    for attempt in range(5):
        try:
            cell_range.CopyPicture(XL_SCREEN, XL_PICTURE)
            break
        except Exception:  # the clipboard can be busy for a moment
            time.sleep(0.5)
    else:
        raise RuntimeError(f"could not copy {cell_range.Address}")
    width, height = cell_range.Width * SCALE, cell_range.Height * SCALE
    # With a cell of the PivotTable selected, a new chart would be a PivotChart.
    sheet.Cells(1, cell_range.Column + cell_range.Columns.Count + 2).Select()
    holder = sheet.ChartObjects().Add(0, 0, width, height)
    try:
        holder.Activate()
        while holder.Chart.SeriesCollection().Count:
            holder.Chart.SeriesCollection(1).Delete()
        holder.Chart.ChartArea.Format.Line.Visible = False
        holder.Chart.Paste()
        # The pasted picture is vector graphics, so it stays sharp when scaled.
        shape = holder.Chart.Shapes(holder.Chart.Shapes.Count)
        shape.LockAspectRatio = False
        shape.Left, shape.Top, shape.Width, shape.Height = 0, 0, width, height
        holder.Chart.Export(str(path), "PNG")
    finally:
        holder.Delete()


def main():
    import win32com.client

    IMAGES.mkdir(parents=True, exist_ok=True)
    failures = []
    app = win32com.client.DispatchEx("Excel.Application")
    try:
        app.Visible = True  # CopyPicture needs a window to draw into
        app.DisplayAlerts = False
        print(f"Excel {app.Version} build {app.Build}")
        with TemporaryDirectory() as directory:
            path = Path(directory) / "penguins.xlsx"
            build_workbook(refresh_on_load=False).save(path)
            book = app.Workbooks.Open(str(path), UpdateLinks=0, AddToMru=False)
            try:
                for title in REPORTS:
                    sheet = book.Worksheets(title)
                    sheet.Activate()
                    app.ActiveWindow.DisplayGridlines = False
                    pivot = sheet.PivotTables(1)
                    written = _values(pivot.TableRange2)
                    pivot.RefreshTable()
                    refreshed = _values(pivot.TableRange2)
                    same = len(written) == len(refreshed) and all(
                        len(a) == len(b) and all(_same(x, y) for x, y in zip(a, b))
                        for a, b in zip(written, refreshed)
                    )
                    print(f"{title:12} {'same after refresh' if same else 'CHANGED by refresh'}")
                    if not same:
                        failures.append(title)
                    sheet.Columns.AutoFit()
                    picture = IMAGES / f"penguins-{title.lower().replace(' ', '-')}.png"
                    export_picture(sheet, pivot.TableRange2, picture)
            finally:
                book.Close(SaveChanges=False)
    finally:
        app.Quit()
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
