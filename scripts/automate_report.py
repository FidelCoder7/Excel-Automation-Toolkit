import pandas as pd

from openpyxl import load_workbook as ws
from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment,
    Border,
    Side
)


header_font = Font(
    bold=True
)

for cell in ws[1]:
    cell.font = header_font


header_fill = PatternFill(
    fill_type="solid",
    fgColor="D9EAD3"
)

for cell in ws[1]:
    cell.fill = header_fill


for cell in ws[1]:
    cell.alignment = Alignment(
        horizontal="center"
    )

thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
)

for row in ws.iter_rows():
    for cell in row:
        cell.border = thin_border


for cell in ws["E"][1:]:
    cell.number_format = '"KSh" #,##0'


for column in ws.columns:

    max_length = 0

    column_letter = column[0].column_letter

    for cell in column:

        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass

    ws.column_dimensions[
        column_letter
    ].width = max_length + 3




df = pd.read_excel(
    "data/raw/sales_data.xlsx"
)


total_revenue = df["Revenue"].sum()

average_revenue = df["Revenue"].mean()

transactions = len(df)


top_product = (
    df.groupby("Product")["Revenue"]
    .sum()
    .idxmax()
)


top_region = (
    df.groupby("Region")["Revenue"]
    .sum()
    .idxmax()
)

