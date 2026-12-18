"""Export the README's picture: its first example, opened in desktop Excel.

Windows only; needs desktop Excel and ``pywin32``.  Runs the first Python
block of README.md, opens the workbook it saves, and writes
``docs/images/readme-example.png``.

    python examples/readme_excel.py
"""
from __future__ import annotations

import os
import re
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

from penguins_excel import IMAGES, export_picture

README = Path(__file__).resolve().parent.parent / "README.md"


def main():
    import win32com.client

    block = re.findall(r"```python\n(.*?)```", README.read_text(encoding="utf-8"), re.S)[0]
    IMAGES.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory() as directory:
        previous = os.getcwd()
        os.chdir(directory)
        try:
            exec(compile(block, "README.md", "exec"), {})
        finally:
            os.chdir(previous)
        saved = re.search(r'\.save\("([^"]+)"\)', block).group(1)
        app = win32com.client.DispatchEx("Excel.Application")
        try:
            app.Visible = True  # CopyPicture needs a window to draw into
            app.DisplayAlerts = False
            book = app.Workbooks.Open(str(Path(directory) / saved), UpdateLinks=0, AddToMru=False)
            try:
                sheet = book.Worksheets("Pivot")
                sheet.Activate()
                app.ActiveWindow.DisplayGridlines = False
                pivot = sheet.PivotTables(1)
                sheet.Columns.AutoFit()
                export_picture(sheet, pivot.TableRange2, IMAGES / "readme-example.png")
            finally:
                book.Close(SaveChanges=False)
        finally:
            app.Quit()
    return 0


if __name__ == "__main__":
    sys.exit(main())
