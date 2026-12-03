from datetime import date
from openpyxl import Workbook

wb = Workbook()
ws = wb.active
ws.append(["product", "category", "quantity", "unit_price", "sale_date"])
ws.append(["Laptop", "Electronics", 2, 899.99, date(2026, 11, 3)])
ws.append(["Desk", "Furniture", 1, 250.0, date(2026, 11, 5)])
ws.append(["Mouse", "Electronics", 10, 15.5, date(2026, 11, 8)])
ws.append(["Chair", "Furniture", -1, 120.0, date(2026, 11, 9)])   # bad: quantity <= 0
ws.append(["", "Misc", 3, 9.0, date(2026, 11, 10)])               # bad: empty product
ws.append(["Monitor", "Electronics", 2, "abc", date(2026, 11, 11)])  # bad: price not a number
wb.save("sample_sales.xlsx")