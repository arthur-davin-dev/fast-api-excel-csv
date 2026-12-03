from datetime import datetime, time
from io import BytesIO

import xlsxwriter
from openpyxl import load_workbook
from pydantic import ValidationError

from app.schemas.sale import RowError, SaleRow

EXPECTED = ["product", "category", "quantity", "unit_price", "sale_date"]


def parse_excel(content: bytes) -> tuple[list[SaleRow], list[RowError], int]:
    try:
        wb = load_workbook(BytesIO(content), data_only=True)
    except Exception:
        raise ValueError("File is not a valid .xlsx workbook")

    rows = wb.active.iter_rows(values_only=True)
    header = next(rows, None)
    if header is None:
        raise ValueError("Workbook is empty")

    headers = [str(h).strip().lower() if h is not None else "" for h in header]
    missing = [h for h in EXPECTED if h not in headers]
    if missing:
        raise ValueError(f"Missing columns: {', '.join(missing)}")

    valid: list[SaleRow] = []
    errors: list[RowError] = []
    total = 0

    for row_num, row in enumerate(rows, start=2):  # row 1 is the header
        if all(cell is None for cell in row):
            continue  # skip blank rows
        total += 1
        data = dict(zip(headers, row))
        payload = {k: data.get(k) for k in EXPECTED}
        if isinstance(payload["sale_date"], datetime):
            payload["sale_date"] = payload["sale_date"].date()
        try:
            valid.append(SaleRow(**payload))
        except ValidationError as e:
            errors.append(
                RowError(
                    row=row_num,
                    errors=[f"{'.'.join(map(str, err['loc']))}: {err['msg']}" for err in e.errors()],
                )
            )
    return valid, errors, total


def build_report(sales: list[SaleRow]) -> BytesIO:
    buf = BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True})
    ws = wb.add_worksheet("Sales Report")

    head = wb.add_format({"bold": True, "bg_color": "#1F4E78", "font_color": "white",
                          "border": 1, "align": "center"})
    cell = wb.add_format({"border": 1})
    money = wb.add_format({"num_format": "$#,##0.00", "border": 1})
    datef = wb.add_format({"num_format": "yyyy-mm-dd", "border": 1})
    tot_lbl = wb.add_format({"bold": True, "bg_color": "#DDEBF7", "top": 2})
    tot_num = wb.add_format({"bold": True, "bg_color": "#DDEBF7", "top": 2})
    tot_money = wb.add_format({"bold": True, "bg_color": "#DDEBF7", "top": 2,
                               "num_format": "$#,##0.00"})

    for col, title in enumerate(["Product", "Category", "Quantity", "Unit Price", "Date", "Line Total"]):
        ws.write(0, col, title, head)

    for i, s in enumerate(sales, start=1):
        excel_row = i + 1
        ws.write(i, 0, s.product, cell)
        ws.write(i, 1, s.category, cell)
        ws.write_number(i, 2, s.quantity, cell)
        ws.write_number(i, 3, s.unit_price, money)
        ws.write_datetime(i, 4, datetime.combine(s.sale_date, time()), datef)
        ws.write_formula(i, 5, f"=C{excel_row}*D{excel_row}", money, s.quantity * s.unit_price)

    last = len(sales) + 1  # index of totals row
    ws.write(last, 0, "TOTAL", tot_lbl)
    ws.write(last, 1, "", tot_lbl)
    ws.write_formula(last, 2, f"=SUM(C2:C{last})", tot_num, sum(s.quantity for s in sales))
    ws.write(last, 3, "", tot_lbl)
    ws.write(last, 4, "", tot_lbl)
    ws.write_formula(last, 5, f"=SUM(F2:F{last})", tot_money,
                     sum(s.quantity * s.unit_price for s in sales))

    ws.set_column("A:B", 20)
    ws.set_column("C:F", 14)
    ws.freeze_panes(1, 0)
    wb.close()
    buf.seek(0)
    return buf