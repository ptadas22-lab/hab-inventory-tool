"""
Tests for the EXPIRY ADD-ON.  Run with:  python -m pytest -q
Expected numbers worked out by hand from the sample files (today = 01-Dec-2026).
"""
import sys
from datetime import date
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import expiry_addon as addon  # noqa: E402

# Expected numbers were worked out from HAB's ORIGINAL files (before demo rows were added).
ROOT = Path(__file__).resolve().parents[1]
ORIG_INV = str(ROOT / "data" / "original" / "Inventory_Dummy.xlsx")
ORIG_SALES = str(ROOT / "data" / "original" / "Sales_Orders_Dummy.xlsx")


@pytest.fixture(scope="module")
def res():
    return addon.run(ORIG_INV, ORIG_SALES)


def batch(res, batch_no):
    return next(b for b in res["batches"] if b["Batch No"] == batch_no)


def test_alert_levels():
    assert addon.alert_level(-1) == "EXPIRED"
    assert addon.alert_level(0) == "CRITICAL"
    assert addon.alert_level(30) == "CRITICAL"
    assert addon.alert_level(31) == "HIGH"
    assert addon.alert_level(60) == "HIGH"
    assert addon.alert_level(61) == "WATCH"
    assert addon.alert_level(90) == "WATCH"
    assert addon.alert_level(91) == "OK"
    assert addon.alert_level(None) == "UNKNOWN"


def test_shelf_life_pct():
    # Amox-Clav AC6A2511: mfg 20-Nov-2025, exp 31-Jan-2027 -> 61 of 437 days left = 14%
    assert addon.shelf_life_pct(date(2025, 11, 20), date(2027, 1, 31), date(2026, 12, 1)) == 14
    assert addon.shelf_life_pct(None, date(2027, 1, 31), date(2026, 12, 1)) is None


# (batch, stock, allocated to pending orders by FEFO, at-risk boxes)
AT_RISK = [
    ("DC5A2503", 330, 150, 180),   # Diclofenac, near expiry
    ("SD3A2508", 260, 150, 110),   # Signa D3, near expiry (expiry date was text)
    ("PG7A2505", 180, 120, 60),    # Pregabalin 75, near expiry
    ("AC6A2511", 220, 180, 40),    # Amox-Clav, near expiry
    ("AZ5A2504", 380, 250, 130),   # Azithromycin: 120 days left but only 17% shelf life
    ("CT1A2506", 700, 200, 500),   # Cetirizine: 181 days left but only 25% shelf life
]


@pytest.mark.parametrize("batch_no,stock,allocated,risk", AT_RISK)
def test_fefo_at_risk(res, batch_no, stock, allocated, risk):
    b = batch(res, batch_no)
    assert (b["Stock Qty"], b["Allocated to Orders"], b["At Risk Qty"]) == (stock, allocated, risk)
    assert b["Action"].startswith("SELL FAST")


def test_total_at_risk(res):
    assert sum(b["At Risk Qty"] for b in res["at_risk"]) == 1020


def test_fefo_uses_oldest_batch_first(res):
    # Ibuprofen: 250 pending. Old batch IB4A2502 (Jan-2027, 120) is used fully first,
    # the remaining 130 come from the new batch IB4A2608 (Jul-2029).
    old, new = batch(res, "IB4A2502"), batch(res, "IB4A2608")
    assert old["Allocated to Orders"] == 120 and old["At Risk Qty"] == 0
    assert new["Allocated to Orders"] == 130
    assert old["Action"].startswith("DISPATCH FIRST")


def test_expired_batch_is_quarantined_and_not_allocated(res):
    b = batch(res, "VG1A2410")
    assert b["Alert"] == "EXPIRED" and b["Allocated to Orders"] == 0
    assert b["Action"].startswith("QUARANTINE")
    # Vega 100's 300 pending boxes go to the good batch instead.
    assert batch(res, "VG1A2603")["Allocated to Orders"] == 300


def test_na_quantity_batch_is_zero(res):
    b = batch(res, "PC6A2603")
    assert b["Stock Qty"] == 0 and b["At Risk Qty"] == 0


def test_moving_today_changes_alert_levels():
    later = addon.run(ORIG_INV, ORIG_SALES, today=date(2027, 1, 15))
    assert batch(later, "AC6A2511")["Alert"] == "CRITICAL"   # 16 days left
    assert batch(later, "DC5A2503")["Alert"] == "HIGH"       # 31 days left


def test_email(res):
    body = res["email_body"]
    assert "1,020 boxes at risk" in body
    assert "VG1A2410" in body and "CT1A2506" in body and "IB4A2502" in body


def test_near_expiry_window_changes_watch_level():
    # Default window 90: 100 days left is OK. With a 120-day window it becomes WATCH.
    assert addon.alert_level(100) == "OK"
    assert addon.alert_level(100, near_days=120) == "WATCH"
    # A short 45-day window: 40 days is HIGH, 50 days is OK.
    assert addon.alert_level(40, near_days=45) == "HIGH"
    assert addon.alert_level(50, near_days=45) == "OK"


def test_changing_window_in_run_changes_results():
    base = addon.run(ORIG_INV, ORIG_SALES, near_days=90)
    wide = addon.run(ORIG_INV, ORIG_SALES, near_days=120)
    count = lambda r: sum(1 for b in r["batches"] if b["Alert"] == "WATCH")
    assert count(wide) > count(base)      # Azithromycin (120 days left) is now WATCH
