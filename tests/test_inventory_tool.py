"""
Tests for the inventory tool.  Run with:  python -m pytest -q

The expected numbers below were worked out by hand from the sample files,
following the rules in the Read Me sheet.
"""
import sys
from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import inventory_tool as tool  # noqa: E402

# Expected numbers were worked out from HAB's ORIGINAL files (before demo rows were added).
ORIG_INV = str(ROOT / "data" / "original" / "Inventory_Dummy.xlsx")
ORIG_SALES = str(ROOT / "data" / "original" / "Sales_Orders_Dummy.xlsx")


@pytest.fixture(scope="module")
def result():
    return tool.analyse(ORIG_INV, ORIG_SALES)


def item(result, code):
    return next(s for s in result["summary"] if s["Item Code"] == code)


# --- Reorder calculation --------------------------------------------------
# (item code, expected net available, expected suggested order qty, 0 = OK)
EXPECTED = [
    ("HAB-0101", 180, 620),   # 420+510 stock - (350+400) orders; trailing space in name ignored
    ("HAB-0111", 50, 550),    # 90-box batch expired 30-Nov-2026 -> excluded; 350-300
    ("HAB-0141", 600, 400),   # 'NA' batch counted as 0; 1500-900
    ("HAB-0145", 110, 390),   # duplicate order line counted once; 310-200
    ("HAB-0150", 260, 140),   # cancelled order ignored
    ("HAB-0121", 110, 290),   # text expiry date '15/02/2027' still counted (near expiry)
    ("HAB-0131", -60, 310),   # orders exceed stock -> negative net available
    ("HAB-0147", -40, 490),
    ("HAB-0112", 370, 0),     # OK
    ("HAB-0146", 500, 0),     # OK
    ("HAB-0152", 470, 0),     # OK (near-expiry batch still sellable)
]


@pytest.mark.parametrize("code,net,order", EXPECTED)
def test_net_available_and_suggested_qty(result, code, net, order):
    row = item(result, code)
    assert row["Net Available"] == net
    assert row["Suggested Order Qty"] == order
    assert row["Status"] == ("ORDER" if order else "OK")


def test_reorder_list(result):
    assert len(result["reorder"]) == 16
    assert sum(s["Suggested Order Qty"] for s in result["reorder"]) == 4610


def test_missing_reorder_level_is_not_guessed(result):
    row = item(result, "HAB-0149")
    assert row["Status"].startswith("Cannot check")
    assert row["Suggested Order Qty"] is None


# --- Expiry ---------------------------------------------------------------
def test_expiry_flags(result):
    status = {b["Batch No"]: b["Expiry Status"] for b in result["expiry"]}
    assert status == {
        "VG1A2410": "Expired",       # 30-Nov-2026, one day before "today"
        "AC6A2511": "Near expiry",   # 31-Jan-2027
        "IB4A2502": "Near expiry",   # 31-Jan-2027
        "SD3A2508": "Near expiry",   # 15-Feb-2027 (stored as text)
        "DC5A2503": "Near expiry",   # 15-Feb-2027
        "PG7A2505": "Near expiry",   # 28-Feb-2027
    }
    # Azithromycin expires 31-Mar-2027 -> after 01-Mar-2027, so NOT near expiry.
    assert "AZ5A2504" not in status


# --- Helpers to build small test files ------------------------------------
def make_files(tmp_path, stock, master, orders):
    inv, sales = tmp_path / "inv.xlsx", tmp_path / "sales.xlsx"
    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in [("Stock", stock), ("Item Master", master)]:
        ws = wb.create_sheet(name)
        for r in rows:
            ws.append(r)
    wb.save(inv)
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales Orders"
    for r in orders:
        ws.append(r)
    wb.save(sales)
    return inv, sales


STOCK_HDR = ["Item Code", "Product", "Batch No", "Mfg Date", "Expiry Date", "Stock Qty (boxes)", "Location"]
MASTER_HDR = ["Item Code", "Product", "Dosage Form", "Pack", "Reorder Level (boxes)", "PM Vendor", "Lead Time (days)"]
ORDER_HDR = ["Order No", "Order Date", "Customer", "Segment", "Item Code", "Product (as entered)",
             "Order Qty (boxes)", "Required By", "Status"]


def test_near_expiry_boundary_is_inclusive(tmp_path):
    """Expiring exactly on 01-Mar-2027 = near expiry; expiring today = not expired."""
    inv, sales = make_files(
        tmp_path,
        [STOCK_HDR,
         ["X1", "a", "B1", None, datetime(2027, 3, 1), 1, "L"],
         ["X1", "a", "B2", None, datetime(2027, 3, 2), 1, "L"],
         ["X1", "a", "B3", None, datetime(2026, 12, 1), 1, "L"]],
        [MASTER_HDR, ["X1", "a", "T", "x", 1, "V", 1]],
        [ORDER_HDR])
    r = tool.analyse(inv, sales, today=date(2026, 12, 1), near_days=90)
    status = {b["Batch No"]: b["Expiry Status"] for b in r["expiry"]}
    assert status == {"B1": "Near expiry", "B3": "Near expiry"}


def test_messy_values_do_not_crash(tmp_path):
    inv, sales = make_files(
        tmp_path,
        [STOCK_HDR,
         [" hab-0001 ", "A", "B1", None, "not a date", "1,200", "L"],    # bad date -> not sellable
         ["HAB-0001", "A", "B2", None, datetime(2030, 1, 1), -5, "L"],    # negative -> 0
         [None, "?", "B3", None, datetime(2030, 1, 1), 10, "L"],          # no item code -> ignored
         ["HAB-0002", "B", "B4", None, "31-12-2029", "abc", "L"]],        # text qty -> 0
        [MASTER_HDR,
         ["HAB-0001", "A", "T", "x", 100, "V", 10],
         ["HAB-0002", "B", "T", "x", "lots", None, None],
         ["HAB-0002", "B", "T", "x", 5, "V", 1]],                          # duplicate master row
        [ORDER_HDR,
         ["S1", None, "C", "T", "hab-0001", "a", 50, None, " pending "],
         ["S2", None, "C", "T", "HAB-0001", "a", "ten", None, "PENDING"]])
    r = tool.analyse(inv, sales)
    a = item(r, "HAB-0001")
    assert a["Sellable Stock"] == 0 and a["Pending Orders"] == 50 and a["Suggested Order Qty"] == 150
    assert len(r["issues"]) >= 6


def test_data_issues_reported(result):
    text = " ".join(i["Problem"] for i in result["issues"])
    assert "'NA'" in text                     # bad stock quantity
    assert "15/02/2027" in text               # text date
    assert "Reorder level is blank" in text   # HAB-0149
    assert "duplicate" in text                # SO/26-27/1050
    assert "HAB-0199" in {i["Item Code"] for i in result["issues"]}   # unknown item
    assert "Cancelled" in text


def test_email_contains_key_lines(result):
    body = result["email_body"]
    assert "ITEMS TO ORDER (16)" in body
    assert "HAB-0101" in body and "620" in body
    assert "VG1A2410" in body
    assert "HAB-0199" in body


def test_wrong_file_gives_clear_error(tmp_path):
    bad = tmp_path / "bad.xlsx"
    wb = Workbook()
    wb.active.title = "Something else"
    wb.save(bad)
    with pytest.raises(tool.InputFileError):
        tool.analyse(bad)


def test_excel_report_is_written(result, tmp_path):
    out = tmp_path / "report.xlsx"
    tool.save_excel_report(result, out)
    assert out.exists() and out.stat().st_size > 0
