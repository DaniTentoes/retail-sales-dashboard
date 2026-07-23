import random
from datetime import date, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.utils import get_column_letter

random.seed(42)

regions = ["North", "South", "East", "West"]
categories = ["Home & Kitchen", "Electronics", "Clothing", "Sporting Goods"]
products = {
    "Home & Kitchen": ["Kettle", "Cookware Set", "Blender", "Toaster"],
    "Electronics": ["Headphones", "Bluetooth Speaker", "Power Bank", "Webcam"],
    "Clothing": ["Rain Jacket", "Running Shoes", "Wool Jumper", "Baseball Cap"],
    "Sporting Goods": ["Yoga Mat", "Dumbbell Set", "Water Bottle", "Cycling Gloves"],
}
unit_prices = {
    "Kettle": 24.99, "Cookware Set": 89.00, "Blender": 39.50, "Toaster": 22.00,
    "Headphones": 45.00, "Bluetooth Speaker": 32.99, "Power Bank": 19.99, "Webcam": 29.50,
    "Rain Jacket": 59.99, "Running Shoes": 74.00, "Wool Jumper": 42.00, "Baseball Cap": 14.99,
    "Yoga Mat": 18.50, "Dumbbell Set": 55.00, "Water Bottle": 12.00, "Cycling Gloves": 16.50,
}

start = date(2025, 1, 1)
rows = []
for i in range(220):
    d = start + timedelta(days=random.randint(0, 179))
    region = random.choice(regions)
    category = random.choice(categories)
    product = random.choice(products[category])
    units = random.randint(1, 25)
    price = unit_prices[product]
    rows.append([d, region, category, product, units, price])

rows.sort(key=lambda r: r[0])

wb = Workbook()

# ---------- Raw Data sheet ----------
ws = wb.active
ws.title = "Raw Data"
headers = ["Date", "Region", "Category", "Product", "Units Sold", "Unit Price", "Revenue"]
ws.append(headers)
for c in range(1, len(headers) + 1):
    cell = ws.cell(row=1, column=c)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="2F5496")
    cell.alignment = Alignment(horizontal="center")

for r, row in enumerate(rows, start=2):
    ws.cell(row=r, column=1, value=row[0]).number_format = "yyyy-mm-dd"
    ws.cell(row=r, column=2, value=row[1])
    ws.cell(row=r, column=3, value=row[2])
    ws.cell(row=r, column=4, value=row[3])
    ws.cell(row=r, column=5, value=row[4])
    ws.cell(row=r, column=6, value=row[5]).number_format = "$#,##0.00"
    ws.cell(row=r, column=7, value=f"=E{r}*F{r}").number_format = "$#,##0.00"

last_row = len(rows) + 1
for col, width in zip("ABCDEFG", [12, 10, 16, 18, 11, 11, 12]):
    ws.column_dimensions[col].width = width

ws.freeze_panes = "A2"

# ---------- Summary sheet (SUMIFS-based pivot) ----------
ws2 = wb.create_sheet("Summary")

ws2["A1"] = "Revenue by Region"
ws2["A1"].font = Font(bold=True, size=13)
ws2.append([])
ws2.append(["Region", "Revenue", "Units Sold", "Orders"])
for c in range(1, 5):
    cell = ws2.cell(row=3, column=c)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="2F5496")

for i, reg in enumerate(regions, start=4):
    ws2.cell(row=i, column=1, value=reg)
    ws2.cell(row=i, column=2,
              value=f"=SUMIFS('Raw Data'!G2:G{last_row},'Raw Data'!B2:B{last_row},A{i})").number_format = "$#,##0.00"
    ws2.cell(row=i, column=3,
              value=f"=SUMIFS('Raw Data'!E2:E{last_row},'Raw Data'!B2:B{last_row},A{i})")
    ws2.cell(row=i, column=4,
              value=f"=COUNTIF('Raw Data'!B2:B{last_row},A{i})")

region_end = 3 + len(regions)

cat_start = region_end + 3
ws2.cell(row=cat_start, column=1, value="Revenue by Category").font = Font(bold=True, size=13)
ws2.cell(row=cat_start + 2, column=1, value="Category")
ws2.cell(row=cat_start + 2, column=2, value="Revenue")
ws2.cell(row=cat_start + 2, column=3, value="Units Sold")
for c in range(1, 4):
    cell = ws2.cell(row=cat_start + 2, column=c)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="2F5496")

for i, cat in enumerate(categories):
    r = cat_start + 3 + i
    ws2.cell(row=r, column=1, value=cat)
    ws2.cell(row=r, column=2,
              value=f"=SUMIFS('Raw Data'!G2:G{last_row},'Raw Data'!C2:C{last_row},A{r})").number_format = "$#,##0.00"
    ws2.cell(row=r, column=3,
              value=f"=SUMIFS('Raw Data'!E2:E{last_row},'Raw Data'!C2:C{last_row},A{r})")

cat_end = cat_start + 2 + len(categories)

# Top 5 products by revenue, built with a helper column + LARGE/INDEX/MATCH (no XLOOKUP)
top_start = cat_end + 3
ws2.cell(row=top_start, column=1, value="Top 5 Products by Revenue").font = Font(bold=True, size=13)
ws2.cell(row=top_start + 2, column=1, value="Rank")
ws2.cell(row=top_start + 2, column=2, value="Product")
ws2.cell(row=top_start + 2, column=3, value="Revenue")
for c in range(1, 4):
    cell = ws2.cell(row=top_start + 2, column=c)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="2F5496")

# Helper table (hidden-ish, placed to the right) listing each unique product with total revenue
all_products = sorted({p for plist in products.values() for p in plist})
helper_col_start = 6  # column F
ws2.cell(row=1, column=helper_col_start, value="Helper: Product Revenue Totals").font = Font(bold=True, italic=True)
ws2.cell(row=2, column=helper_col_start, value="Product")
ws2.cell(row=2, column=helper_col_start + 1, value="Revenue")
for i, prod in enumerate(all_products, start=3):
    ws2.cell(row=i, column=helper_col_start, value=prod)
    ws2.cell(row=i, column=helper_col_start + 1,
              value=f"=SUMIFS('Raw Data'!G2:G{last_row},'Raw Data'!D2:D{last_row},F{i})").number_format = "$#,##0.00"
helper_last = 2 + len(all_products)
helper_rev_range = f"$G$3:$G${helper_last}"
helper_prod_range = f"$F$3:$F${helper_last}"

for i in range(5):
    r = top_start + 3 + i
    ws2.cell(row=r, column=1, value=i + 1)
    ws2.cell(row=r, column=3,
              value=f"=LARGE({helper_rev_range},{i + 1})").number_format = "$#,##0.00"
    ws2.cell(row=r, column=2,
              value=f"=INDEX({helper_prod_range},MATCH(C{r},{helper_rev_range},0))")

for col, width in zip("ABCDEFG", [12, 20, 14, 12, 20, 14, 12]):
    ws2.column_dimensions[col].width = width

# ---------- Dashboard sheet with charts ----------
ws3 = wb.create_sheet("Dashboard")
ws3["A1"] = "Retail Sales Dashboard"
ws3["A1"].font = Font(bold=True, size=16)
ws3["A2"] = "Sample / practice dataset — synthetic data, built to demonstrate Excel reporting skills."
ws3["A2"].font = Font(italic=True, size=10, color="666666")

bar = BarChart()
bar.title = "Revenue by Region"
bar.y_axis.title = "Revenue"
bar.x_axis.title = "Region"
data = Reference(ws2, min_col=2, min_row=3, max_row=region_end)
cats = Reference(ws2, min_col=1, min_row=4, max_row=region_end)
bar.add_data(data, titles_from_data=True)
bar.set_categories(cats)
bar.height = 8
bar.width = 16
ws3.add_chart(bar, "A4")

pie = PieChart()
pie.title = "Revenue Share by Category"
data2 = Reference(ws2, min_col=2, min_row=cat_start + 2, max_row=cat_end)
cats2 = Reference(ws2, min_col=1, min_row=cat_start + 3, max_row=cat_end)
pie.add_data(data2, titles_from_data=True)
pie.set_categories(cats2)
pie.height = 8
pie.width = 16
ws3.add_chart(pie, "A20")

wb.save("Retail_Sales_Dashboard.xlsx")
print("saved", last_row - 1, "rows")
