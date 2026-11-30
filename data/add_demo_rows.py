"""
Adds extra dummy rows to the two Excel files in data/, for the video demo.
The untouched HAB files are kept in data/original/. This script always starts from those,
so running it twice does not add the rows twice.

Run:  python data/add_demo_rows.py
"""
from datetime import datetime as d
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

YELLOW = PatternFill("solid", fgColor="FFF2CC")  # dummy rows are highlighted

DATA = Path(__file__).parent
ORIGINAL = DATA / "original"

# ---- Extra stock batches (Item Code, Product, Batch, Mfg, Expiry, Qty, Location) ----
EXTRA_STOCK = [
    # CRITICAL (0-30 days) - covered by pending orders -> "DISPATCH FIRST"
    ("HAB-0144", "Pantoprazole 40 mg", "PT4A2501", d(2025, 1, 10), d(2026, 12, 20), 150, "Unit 5 FG Store"),
    # CRITICAL - no pending orders -> all "AT RISK"
    ("HAB-0150", "Rabeprazole 20 mg + Domperidone 30 mg SR", "RD2A2501", d(2025, 1, 5), d(2026, 12, 25), 80,
     "Unit 2 FG Store"),
    # HIGH (31-60 days)
    ("HAB-0112", "Vega 50 (Sildenafil 50 mg)", "VG5A2501", d(2025, 1, 20), d(2027, 1, 20), 200, "Vasai FG Store"),
    ("HAB-0145", "Metformin 500 mg SR", "MF5A2412", d(2024, 12, 15), d(2027, 1, 15), 90, "Unit 5 FG Store"),
    # Another expired batch
    ("HAB-0102", "Nervigesic 150 (Pregabalin 150 mg)", "NV1A2409", d(2024, 9, 10), d(2026, 10, 31), 120,
     "Unit 2 FG Store"),
    # New item with healthy stock
    ("HAB-0153", "Omeprazole 20 mg", "OM2A2607", d(2026, 7, 1), d(2028, 6, 30), 400, "Unit 1 FG Store"),
    ("HAB-0153", "Omeprazole 20 mg", "OM2A2511", d(2025, 11, 5), d(2027, 2, 20), 150, "Unit 1 FG Store"),
]

# ---- Extra Item Master rows ----
EXTRA_MASTER = [
    ("HAB-0153", "Omeprazole 20 mg", "Capsule", "10x10", 300, "Shree Ganesh Packaging", 21),
]

# ---- Extra sales orders (Order No, Date, Customer, Segment, Item Code, Product, Qty, Required By, Status) ----
EXTRA_ORDERS = [
    ("SO/26-27/1062", d(2026, 11, 29), "Balaji Medicos, Indore", "Trade", "HAB-0153", "Omeprazole 20", 250,
     d(2026, 12, 18), "Pending"),
    ("SO/26-27/1063", d(2026, 11, 30), "Export Customer C (Kenya)", "Export", "HAB-0112", "Vega 50", 100,
     d(2027, 1, 5), "Dispatched"),                     # not Pending -> ignored
    ("SO/26-27/1064", d(2026, 11, 30), "Client B Healthcare (CMO)", "BD-CMO", "HAB-0145", "Metformin SR 500", 80,
     d(2026, 12, 28), "On Hold"),                      # not Pending -> ignored
    ("SO/26-27/1065", d(2026, 11, 30), "Om Sai Enterprises, Nagpur", "Trade", "hab-0146 ", "Cetirizine 10mg", 150,
     d(2026, 12, 20), " pending"),                     # messy code/status -> still counted
]


def append_rows(ws, rows):
    """Add the dummy rows at the bottom and highlight them yellow."""
    start = ws.max_row + 1
    for r in rows:
        ws.append(list(r))
    for row in ws.iter_rows(min_row=start, max_row=ws.max_row):
        for cell in row:
            cell.fill = YELLOW


inv = load_workbook(ORIGINAL / "Inventory_Dummy.xlsx")
append_rows(inv["Stock"], EXTRA_STOCK)
append_rows(inv["Item Master"], EXTRA_MASTER)
inv["Read Me"].append([])
inv["Read Me"].append(["DEMO DATA: extra dummy rows (highlighted yellow) were added at the bottom of Stock, Item Master "
                       "and Sales Orders for the video demo."])
inv.save(DATA / "Inventory_Dummy.xlsx")

sales = load_workbook(ORIGINAL / "Sales_Orders_Dummy.xlsx")
append_rows(sales["Sales Orders"], EXTRA_ORDERS)
sales["Read Me"].append([])
sales["Read Me"].append(["DEMO DATA: extra dummy rows (highlighted yellow) were added at the bottom of Sales Orders "
                         "for the video demo. HAB's original file is in data/original/."])
sales.save(DATA / "Sales_Orders_Dummy.xlsx")

print("Updated:", DATA / "Inventory_Dummy.xlsx")
print("Updated:", DATA / "Sales_Orders_Dummy.xlsx")
