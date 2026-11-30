"""
Builds the two files to LOAD INTO THE TOOL in the video (with the Browse... buttons):
    video_demo/Video_Inventory.xlsx      -> Inventory file box
    video_demo/Video_Sales_Orders.xlsx   -> Sales Orders file box

They start from the files in data/ and add a few more rows, so the results visibly change
after loading them. Rows that are not in HAB's original files are highlighted light yellow.

Run:  python video_demo/make_video_files.py
"""
from datetime import datetime as d
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

HERE = Path(__file__).parent
DATA = HERE.parent / "data"

NEW_STOCK = [
    ("HAB-0154", "Atorvastatin 10 mg", "AT1A2501", d(2025, 1, 15), d(2026, 12, 15), 200, "Unit 1 FG Store"),
    ("HAB-0154", "Atorvastatin 10 mg", "AT1A2608", d(2026, 8, 10), d(2028, 7, 31), 500, "Unit 1 FG Store"),
    ("HAB-0149", "Ondansetron 4 mg MD", "ON4A2412", d(2024, 12, 1), d(2026, 11, 15), 60, "Unit 1 FG Store"),
]
NEW_MASTER = [
    ("HAB-0154", "Atorvastatin 10 mg", "Tablet", "10x10", 600, "Alu Pack Industries", 21),
]
NEW_ORDERS = [
    ("SO/26-27/1066", d(2026, 11, 30), "Shiv Shakti Pharma, Lucknow", "Trade", "HAB-0154", "Atorvastatin 10", 300,
     d(2026, 12, 12), "Pending"),
    ("SO/26-27/1067", d(2026, 11, 30), "Ganga Pharma Distributors, Dehradun", "Trade", "HAB-0141", "Paracetamol 650",
     400, d(2026, 12, 18), "Pending"),
]

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
NEW_FILL = PatternFill("solid", fgColor="FFF2CC")


def style(ws, original_rows):
    for i, row in enumerate(ws.iter_rows(), start=1):
        for cell in row:
            if i == 1:
                cell.fill, cell.font = HEADER_FILL, Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(wrap_text=True, vertical="center")
            else:
                if isinstance(cell.value, d):
                    cell.number_format = "DD-MMM-YYYY"
                if i > original_rows:
                    cell.fill = NEW_FILL
    ws.freeze_panes = "A2"
    for col in ws.columns:
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 12), 45)


orig_inv = load_workbook(DATA / "original" / "Inventory_Dummy.xlsx")
orig_sales = load_workbook(DATA / "original" / "Sales_Orders_Dummy.xlsx")

inv = load_workbook(DATA / "Inventory_Dummy.xlsx")
for r in NEW_STOCK:
    inv["Stock"].append(list(r))
for r in NEW_MASTER:
    inv["Item Master"].append(list(r))
style(inv["Stock"], orig_inv["Stock"].max_row)
style(inv["Item Master"], orig_inv["Item Master"].max_row)
inv.save(HERE / "Video_Inventory.xlsx")

sales = load_workbook(DATA / "Sales_Orders_Dummy.xlsx")
for r in NEW_ORDERS:
    sales["Sales Orders"].append(list(r))
style(sales["Sales Orders"], orig_sales["Sales Orders"].max_row)
sales.save(HERE / "Video_Sales_Orders.xlsx")

print("Created:", HERE / "Video_Inventory.xlsx")
print("Created:", HERE / "Video_Sales_Orders.xlsx")
