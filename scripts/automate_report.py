import pandas as pd

from openpyxl import load_workbook
from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment,
    Border,
    Side
)

# ==========================================
# STEP 1: LOAD DATA
# ==========================================

print("Loading sales data...")

df = pd.read_excel(
    "data/raw/sales_data.xlsx"
)

print(f"Loaded {len(df)} records.")

# ==========================================
# STEP 2: CALCULATE KPIs
# ==========================================

print("Calculating KPIs...")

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

# ==========================================
# STEP 3: CREATE SUMMARY SHEET DATA
# ==========================================

summary = pd.DataFrame({
    "Metric": [
        "Total Revenue",
        "Average Revenue",
        "Transactions",
        "Top Product",
        "Top Region"
    ],
    "Value": [
        total_revenue,
        average_revenue,
        transactions,
        top_product,
        top_region
    ]
})

# ==========================================
# STEP 4: CREATE KPI DASHBOARD DATA
# ==========================================

dashboard = pd.DataFrame({
    "KPI": [
        "Total Revenue",
        "Average Revenue",
        "Transactions",
        "Top Product",
        "Top Region"
    ],
    "Value": [
        total_revenue,
        average_revenue,
        transactions,
        top_product,
        top_region
    ]
})

# ==========================================
# STEP 5: EXPORT WORKBOOK
# ==========================================

print("Creating workbook...")

output_file = (
    "data/processed/automated_report.xlsx"
)

with pd.ExcelWriter(
    output_file,
    engine="openpyxl"
)  as writer:

    df.to_excel(
        writer,
        sheet_name="Raw Data",
        index=False
    )

    summary.to_excel(
        writer,
        sheet_name="Summary",
        index=False
    )

    dashboard.to_excel(
        writer,
        sheet_name="KPI Dashboard",
        index=False
    )

# ==========================================
# STEP 6: LOAD WORKBOOK
# ==========================================

wb = load_workbook(output_file)

# ==========================================
# STEP 7: STYLES
# ==========================================

header_font = Font(
    bold=True,
    size=12
)

header_fill = PatternFill(
    fill_type="solid",
    fgColor="D9EAD3"
)

thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
)

# ==========================================
# STEP 8: FORMAT ALL SHEETS
# ==========================================

for ws in wb.worksheets:

    # Header formatting
    for cell in ws[1]:

        cell.font = header_font

        cell.fill = header_fill

        cell.alignment = Alignment(
            horizontal="center"
        )

        cell.border = thin_border

    # Border formatting
    for row in ws.iter_rows():

        for cell in row:

            cell.border = thin_border

    # Auto-size columns
    for column in ws.columns:

        max_length = 0

        column_letter = (
            column[0].column_letter
        )

        for cell in column:

            try:

                if len(str(cell.value)) > max_length:

                    max_length = len(
                        str(cell.value)
                    )

            except:
                pass

        ws.column_dimensions[
            column_letter
        ].width = max_length + 3

# ==========================================
# STEP 9: FORMAT CURRENCY CELLS
# ==========================================

summary_ws = wb["Summary"]

summary_ws["B2"].number_format = '"KSh" #,##0'
summary_ws["B3"].number_format = '"KSh" #,##0'

dashboard_ws = wb["KPI Dashboard"]

dashboard_ws["B2"].number_format = '"KSh" #,##0'
dashboard_ws["B3"].number_format = '"KSh" #,##0'

raw_ws = wb["Raw Data"]

for cell in raw_ws["E"][1:]:

    cell.number_format = '"KSh" #,##0'

# ==========================================
# STEP 10: DASHBOARD TITLE
# ==========================================

dashboard_ws.insert_rows(1)

dashboard_ws["A1"] = "SALES KPI DASHBOARD"

dashboard_ws["A1"].font = Font(
    bold=True,
    size=16
)

# ==========================================
# STEP 11: SAVE WORKBOOK
# ==========================================

wb.save(output_file)

# ==========================================
# STEP 12: CONSOLE OUTPUT
# ==========================================

print()
print("=" * 50)
print("EXCEL AUTOMATION TOOLKIT")
print("=" * 50)

print(
    f"Total Revenue: KSh {total_revenue:,.0f}"
)

print(
    f"Average Revenue: KSh {average_revenue:,.0f}"
)

print(
    f"Transactions: {transactions}"
)

print(
    f"Top Product: {top_product}"
)

print(
    f"Top Region: {top_region}"
)

print()
print("Workbook created successfully.")
print(f"Saved to: {output_file}")
print("=" * 50)
