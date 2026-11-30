"""
EXPIRY ADD-ON: FEFO allocation, alert levels and remaining shelf life.

This is a separate add-on. It does NOT change the main tool; it only reuses
its functions (reading files, cleaning values, pending-order totals).

What it answers, batch by batch:
  1. Alert level  - EXPIRED / CRITICAL (0-30 days) / HIGH (31-60) / WATCH (61-90) / OK
  2. Shelf life % - how much of the batch's total shelf life is left
  3. FEFO         - pending orders are given to the earliest-expiring batch first
                    (First Expiry, First Out). Whatever is left unsold in a
                    near-expiry or low-shelf-life batch is "AT RISK".
  4. Action       - what QA / Warehouse / Sales should do with the batch
  5. Email        - a separate expiry email to QA / Warehouse / Sales

Command line:
    python expiry_addon.py
"""
import sys
from datetime import timedelta

import config
import expiry_config as xc
import inventory_tool as tool


def alert_level(days_left, near_days=None):
    """EXPIRED / CRITICAL / HIGH / WATCH / OK.
    The last level (WATCH) always ends at the near-expiry window, so changing the window
    (e.g. 90 -> 120 days) changes which batches are flagged."""
    near_days = config.NEAR_EXPIRY_DAYS if near_days is None else near_days
    if days_left is None:
        return "UNKNOWN"
    if days_left < 0:
        return "EXPIRED"
    *upper_levels, (_, last_name) = xc.ALERT_LEVELS
    for limit, name in upper_levels:
        if days_left <= min(limit, near_days):
            return name
    if days_left <= near_days:
        return last_name
    return "OK"


def shelf_life_pct(mfg, expiry, today):
    """Percent of total shelf life still left, or None if dates are missing/invalid."""
    if not mfg or not expiry or expiry <= mfg:
        return None
    left = max((expiry - today).days, 0)
    return round(100 * left / (expiry - mfg).days)


def run(inventory_path=None, sales_path=None, today=None, near_days=None, min_shelf_pct=None):
    today = today or config.TODAY
    near_days = config.NEAR_EXPIRY_DAYS if near_days is None else near_days
    min_shelf_pct = xc.MIN_SHELF_LIFE_PCT if min_shelf_pct is None else min_shelf_pct
    inventory_path = inventory_path or config.INVENTORY_FILE
    sales_path = sales_path or config.SALES_ORDERS_FILE

    # Reuse the main tool for pending orders (same cleaning: Pending only, duplicates once, etc.)
    main = tool.analyse(inventory_path, sales_path, today=today, near_days=near_days)
    pending = {s["Item Code"]: s["Pending Orders"] for s in main["summary"]}
    products = {s["Item Code"]: s["Product"] for s in main["summary"]}

    # Read every batch (the main tool only lists the flagged ones).
    rows = tool.read_sheet(inventory_path, config.STOCK_SHEET,
                           ["Item Code", "Batch No", "Mfg Date", "Expiry Date", "Stock Qty (boxes)", "Location"],
                           "Inventory file")
    batches = []
    for r in rows:
        code = tool.clean_code(r["Item Code"])
        if not code:
            continue
        qty = tool.parse_number(r["Stock Qty (boxes)"])
        qty = qty if qty is not None and qty >= 0 else 0      # same rule as main tool: bad qty = 0
        mfg, _ = tool.parse_date(r["Mfg Date"])
        expiry, _ = tool.parse_date(r["Expiry Date"])
        days_left = (expiry - today).days if expiry else None
        batches.append({
            "Item Code": code, "Product": products.get(code, tool.clean_text(r.get("Product"))),
            "Batch No": tool.clean_text(r["Batch No"]), "Location": tool.clean_text(r["Location"]),
            "Mfg Date": mfg, "Expiry Date": expiry, "Days Left": days_left, "Stock Qty": qty,
            "Alert": alert_level(days_left, near_days), "Shelf Life %": shelf_life_pct(mfg, expiry, today),
            "Allocated to Orders": 0, "Unsold Qty": qty, "At Risk Qty": 0, "Action": "",
        })

    # ---- FEFO: give each item's pending orders to its earliest-expiring sellable batch first ----
    for code, need in pending.items():
        sellable = sorted([b for b in batches if b["Item Code"] == code
                           and b["Alert"] not in ("EXPIRED", "UNKNOWN")],
                          key=lambda b: b["Expiry Date"])
        for b in sellable:
            take = min(b["Stock Qty"], need)
            b["Allocated to Orders"] = take
            b["Unsold Qty"] = b["Stock Qty"] - take
            need -= take

    # ---- Risk and action for each batch ----
    for b in batches:
        near = b["Days Left"] is not None and 0 <= b["Days Left"] <= near_days
        low_shelf = b["Shelf Life %"] is not None and b["Shelf Life %"] < min_shelf_pct
        if b["Alert"] == "OK" and low_shelf:
            b["Alert"] = "LOW SHELF"   # not near expiry yet, but hard to sell to trade/export
        if b["Alert"] == "EXPIRED":
            b["Unsold Qty"] = b["Stock Qty"]
            b["At Risk Qty"] = b["Stock Qty"]
            b["Action"] = "QUARANTINE - expired, do not dispatch"
        elif b["Alert"] == "UNKNOWN":
            b["Action"] = "QA to confirm expiry date - hold batch"
        elif (near or low_shelf) and b["Unsold Qty"] > 0:
            b["At Risk Qty"] = b["Unsold Qty"]
            why = "near expiry" if near else f"only {b['Shelf Life %']}% shelf life left"
            b["Action"] = (f"SELL FAST - {tool.fmt_qty(b['Unsold Qty'])} boxes not covered by orders ({why}); "
                           "push sales / scheme / liquidate")
        elif near or low_shelf:
            b["Action"] = "DISPATCH FIRST (FEFO) - fully covered by pending orders"
        else:
            b["Action"] = "-"

    order = {"EXPIRED": 0, "CRITICAL": 1, "HIGH": 2, "WATCH": 3, "LOW SHELF": 4, "UNKNOWN": 5, "OK": 6}
    batches.sort(key=lambda b: (order[b["Alert"]], b["Days Left"] if b["Days Left"] is not None else 0))

    attention = [b for b in batches if b["Action"] != "-"]
    at_risk = [b for b in batches if b["At Risk Qty"] > 0 and b["Alert"] != "EXPIRED"]
    result = {"today": today, "near_days": near_days, "min_shelf_pct": min_shelf_pct,
              "batches": batches, "attention": attention, "at_risk": at_risk,
              "expired": [b for b in batches if b["Alert"] == "EXPIRED"]}
    result["email_subject"], result["email_body"] = draft_email(result)
    return result


def draft_email(res):
    today = res["today"]
    at_risk_total = sum(b["At Risk Qty"] for b in res["at_risk"])
    subject = (f"Expiry alert as on {tool.fmt_date(today)} - {len(res['expired'])} expired batch(es), "
               f"{tool.fmt_qty(at_risk_total)} boxes at risk")
    out = [f"To: {xc.EXPIRY_EMAIL_TO}", f"Subject: {subject}", "", "Dear Team,", "",
           f"Expiry position as on {tool.fmt_date(today)}. Pending orders have been allocated to the "
           "earliest-expiring batch first (FEFO).", ""]

    out += [f"1. EXPIRED - QUARANTINE NOW ({len(res['expired'])})", ""]
    if res["expired"]:
        out.append(tool.text_table(["Item Code", "Product", "Batch", "Expiry", "Qty", "Location"],
                                   [[b["Item Code"], b["Product"], b["Batch No"], tool.fmt_date(b["Expiry Date"]),
                                     tool.fmt_qty(b["Stock Qty"]), b["Location"]] for b in res["expired"]]))
    else:
        out.append("None.")

    out += ["", f"2. STOCK AT RISK - WILL NOT BE SOLD BY CURRENT ORDERS ({tool.fmt_qty(at_risk_total)} boxes)", ""]
    if res["at_risk"]:
        out.append(tool.text_table(
            ["Item Code", "Product", "Batch", "Expiry", "Days", "Shelf %", "Stock", "In Orders", "AT RISK"],
            [[b["Item Code"], b["Product"], b["Batch No"], tool.fmt_date(b["Expiry Date"]), b["Days Left"],
              f"{b['Shelf Life %']}%", tool.fmt_qty(b["Stock Qty"]), tool.fmt_qty(b["Allocated to Orders"]),
              tool.fmt_qty(b["At Risk Qty"])] for b in res["at_risk"]]))
        out += ["", "Request Sales to push these batches (schemes / institutional / liquidation) before expiry."]
    else:
        out.append("None.")

    covered = [b for b in res["attention"] if b["Action"].startswith("DISPATCH FIRST")]
    out += ["", f"3. DISPATCH FIRST (FEFO) - covered by pending orders ({len(covered)})", ""]
    if covered:
        out.append(tool.text_table(["Item Code", "Product", "Batch", "Expiry", "Qty", "Location"],
                                   [[b["Item Code"], b["Product"], b["Batch No"], tool.fmt_date(b["Expiry Date"]),
                                     tool.fmt_qty(b["Stock Qty"]), b["Location"]] for b in covered]))
        out += ["", "Warehouse: please pick these batches first for the pending orders."]
    else:
        out.append("None.")

    out += ["", f"(Alert levels: CRITICAL 0-30 days, HIGH 31-60, WATCH up to {res['near_days']} days. "
                f"Low shelf life = below {res['min_shelf_pct']}% of total shelf life left.)",
            "", "Regards,", xc.EXPIRY_EMAIL_FROM, "",
            "(This email was drafted automatically. Please review before sending.)"]
    return subject, "\n".join(out)


def main():
    try:
        res = run()
    except tool.InputFileError as exc:
        print(f"ERROR: {exc}")
        return 1
    out = config.HERE / "output"
    out.mkdir(exist_ok=True)
    (out / "expiry_email.txt").write_text(res["email_body"], encoding="utf-8")
    print(res["email_body"])
    print("\n" + "=" * 70)
    print(f"Expired: {len(res['expired'])} | Batches at risk: {len(res['at_risk'])} "
          f"({tool.fmt_qty(sum(b['At Risk Qty'] for b in res['at_risk']))} boxes) | "
          f"Need attention: {len(res['attention'])}")
    print(f"Saved: {out / 'expiry_email.txt'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
