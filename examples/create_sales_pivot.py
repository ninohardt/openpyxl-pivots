"""Create a workbook with three PivotTables that show the main features."""
from datetime import date

from openpyxl import Workbook
from openpyxl.worksheet.table import Table

from openpyxl_pivots import Field, NumberGroup, Value, add_pivot_table


wb = Workbook()
data = wb.active
data.title = "Data"
data.append(["Region", "Product", "Channel", "Date", "Units", "Revenue"])
for row in [
    ("North", "Widget", "Online", date(2025, 1, 15), 3, 120.5),
    ("South", "Widget", "Retail", date(2025, 2, 3), 5, 80.0),
    ("North", "Gadget", "Online", date(2025, 2, 20), 2, 150.25),
    ("West", "Widget", "Retail", date(2025, 7, 9), 7, 95.0),
    ("South", "Gadget", "Online", date(2025, 11, 30), 1, 60.0),
    ("North", "Widget", "Retail", date(2026, 1, 5), 4, 110.0),
    ("West", "Gadget", "Online", date(2026, 3, 14), 6, 125.75),
    ("South", "Widget", "Online", date(2026, 3, 28), 8, 99.0),
    ("North", "Gadget", "Retail", date(2026, 8, 1), 9, 20.0),
    ("West", "Widget", "Online", date(2026, 12, 24), 2, 310.0),
]:
    data.append(row)
for cell in data["D"][1:]:
    cell.number_format = "yyyy-mm-dd"
# A table source lets the PivotTables follow the data when rows are added.
data.add_table(Table(displayName="Sales", ref="A1:F11"))

# 1. Two row fields, a column field, two values, and a report filter.
overview = wb.create_sheet("Overview")
add_pivot_table(
    overview,
    source="Sales",
    destination="A1",
    name="Overview",
    rows=["Region", "Product"],
    columns=["Channel"],
    values=[
        Value("Revenue", number_format="#,##0.00"),
        Value("Units", "average", name="Avg units", number_format="0.0"),
    ],
    filters=["Date"],
    layout="compact",
)

# 2. Dates grouped by year and quarter, regions sorted by revenue.
timeline = wb.create_sheet("Timeline")
add_pivot_table(
    timeline,
    source="Sales",
    destination="A1",
    name="Timeline",
    rows=[Field("Date", group=["years", "quarters"])],
    columns=[Field("Region", sort="descending", sort_by="Sum of Revenue")],
    values=["Revenue"],
    layout="outline",
    missing_caption="n/a",
)

# 3. Order sizes in ranges, as a share of each channel, without one product.
shares = wb.create_sheet("Shares")
add_pivot_table(
    shares,
    source="Sales",
    destination="A1",
    name="Shares",
    rows=[Field("Units", group=NumberGroup(3))],
    columns=["Channel"],
    values=[Value("Revenue", show_as="percentOfCol", name="Share of revenue")],
    filters=[Field("Product", hide=["Gadget"])],
    grand_total_column=False,
)

wb.save("sales-pivot.xlsx")
