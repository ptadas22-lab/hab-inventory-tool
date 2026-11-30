"""
All business rules in ONE place.

If you are asked to change how the tool behaves (a different "today",
a different near-expiry window, which order statuses count, etc.),
change it here. Nothing else needs to be edited.
"""
from datetime import date
from pathlib import Path

HERE = Path(__file__).parent  # project folder, so the tool works from any terminal location

# Rule 1: treat this as today's date.
TODAY = date(2026, 12, 1)

# Rule 4: a batch is "near expiry" if it expires within this many days of TODAY
# (01-Dec-2026 + 90 days = 01-Mar-2027), but is not already expired.
NEAR_EXPIRY_DAYS = 90

# Rule 5: only orders with these statuses count (compared case-insensitively).
COUNTED_ORDER_STATUSES = ["Pending"]

# If the exact same order line appears twice (same order no, item, qty, ...),
# count it only once and report it. Set to False to count every line.
REMOVE_DUPLICATE_ORDER_LINES = True

# Default input files (used when no file is uploaded in the app).
INVENTORY_FILE = str(HERE / "data" / "Inventory_Dummy.xlsx")
SALES_ORDERS_FILE = str(HERE / "data" / "Sales_Orders_Dummy.xlsx")

# Sheet names inside the Excel files.
STOCK_SHEET = "Stock"
ITEM_MASTER_SHEET = "Item Master"
SALES_ORDERS_SHEET = "Sales Orders"

# Email settings.
EMAIL_TO = "Purchase / PPIC Team"
EMAIL_FROM = "Inventory Planning"
