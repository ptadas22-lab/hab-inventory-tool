"""
HAB Pharmaceuticals - Inventory Reorder & Expiry Tool (core logic)

Plain Python + openpyxl only (no pandas), so it runs on locked-down laptops.

What it does:
  1. Reads the Inventory file (Stock + Item Master) and the Sales Orders file.
  2. Cleans the data and records every problem it finds (never crashes on bad rows).
  3. Flags items whose net available stock is below the reorder level.
  4. Flags batches that are expired or near expiry.
  5. Drafts an email to the Purchase / PPIC team.

Command line:
    python inventory_tool.py
    python inventory_tool.py path/to/Inventory.xlsx path/to/Sales_Orders.xlsx
"""
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook

import config


class InputFileError(Exception):
    """A file or sheet cannot be used at all (wrong file, missing sheet or column)."""


# ---------------------------------------------------------------------------
# Small helpers for messy values
# ---------------------------------------------------------------------------
def is_blank(value):
    return value is None or (isinstance(value, str) and value.strip() == "")


def clean_text(value):
    return "" if is_blank(value) else str(value).strip()


def clean_code(value):
    """Item codes: trim spaces and upper-case, so ' hab-0101 ' matches 'HAB-0101'."""
    return clean_text(value).upper()


def parse_number(value):
    """Return a number, or None if it is not a usable number (e.g. 'NA')."""
    if is_blank(value) or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return value
    try:
        return float(str(value).strip().replace(",", ""))
    except ValueError:
        return None


DATE_FORMATS = ["%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d-%b-%Y", "%d %b %Y", "%Y-%m-%d"]


def parse_date(value):
    """Return (date or None, was_text). Text dates are read as DD/MM/YYYY (Indian format)."""
    if is_blank(value):
        return None, False
    if isinstance(value, datetime):
        return value.date(), False
    if isinstance(value, date):
        return value, False
    text = str(value).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date(), True
        except ValueError:
            pass
    return None, True


def fmt_date(d):
    return d.strftime("%d-%b-%Y") if d else ""


def fmt_qty(q):
    if q is None:
        return "-"
    return f"{int(q):,}" if float(q).is_integer() else f"{q:,.1f}"


# ---------------------------------------------------------------------------
# Reading the files
# ---------------------------------------------------------------------------
def read_sheet(path, sheet_name, required_cols, label):
    """Return a list of rows as dicts: {column name: value, '_row': excel row number}."""
    try:
        wb = load_workbook(path, data_only=True, read_only=True)
    except FileNotFoundError:
        raise InputFileError(f"{label}: file not found ({path})")
    except Exception as exc:
        raise InputFileError(f"{label}: could not be read as an Excel file ({exc})")

    if sheet_name not in wb.sheetnames:
        raise InputFileError(f"{label}: sheet '{sheet_name}' not found. Sheets in file: {wb.sheetnames}")

    rows = list(wb[sheet_name].iter_rows(values_only=True))
    wb.close()
    if not rows:
        raise InputFileError(f"{label} / '{sheet_name}': sheet is empty")

    headers = [" ".join(str(h).split()) if h is not None else "" for h in rows[0]]
    missing = [c for c in required_cols if c not in headers]
    if missing:
        raise InputFileError(f"{label} / '{sheet_name}': missing column(s) {missing}")

    records = []
    for excel_row, values in enumerate(rows[1:], start=2):
        if all(is_blank(v) for v in values):
            continue  # skip empty rows
        rec = dict(zip(headers, values))
        rec["_row"] = excel_row
        records.append(rec)
    return records


# ---------------------------------------------------------------------------
# The analysis
# ---------------------------------------------------------------------------
def analyse(inventory_path=None, sales_path=None, today=None, near_days=None,
            statuses=None, remove_duplicates=None):
    """Run every check and return a dict with all results."""
    inventory_path = inventory_path or config.INVENTORY_FILE
    sales_path = sales_path or config.SALES_ORDERS_FILE
    today = today or config.TODAY
    near_days = config.NEAR_EXPIRY_DAYS if near_days is None else near_days
    statuses = statuses or config.COUNTED_ORDER_STATUSES
    remove_duplicates = config.REMOVE_DUPLICATE_ORDER_LINES if remove_duplicates is None else remove_duplicates
    near_cutoff = today + timedelta(days=near_days)

    issues = []

    def issue(severity, source, row, code, problem, action):
        issues.append({"Severity": severity, "Source": source, "Excel Row": row,
                       "Item Code": code, "Problem": problem, "Action Taken": action})

    stock_rows = read_sheet(inventory_path, config.STOCK_SHEET,
                            ["Item Code", "Product", "Batch No", "Expiry Date", "Stock Qty (boxes)", "Location"],
                            "Inventory file")
    master_rows = read_sheet(inventory_path, config.ITEM_MASTER_SHEET,
                             ["Item Code", "Product", "Reorder Level (boxes)", "PM Vendor", "Lead Time (days)"],
                             "Inventory file")
    order_rows = read_sheet(sales_path, config.SALES_ORDERS_SHEET,
                            ["Order No", "Item Code", "Product (as entered)", "Order Qty (boxes)", "Status"],
                            "Sales Orders file")

    # ---- 1. Item Master ---------------------------------------------------
    items = {}  # item code -> master info
    for r in master_rows:
        src, row = "Item Master", r["_row"]
        code = clean_code(r["Item Code"])
        if not code:
            issue("Warning", src, row, "", "Item Code is blank", "Row ignored")
            continue
        if code in items:
            issue("Warning", src, row, code, "Item Code appears more than once", "Kept the first row only")
            continue
        reorder = parse_number(r["Reorder Level (boxes)"])
        if reorder is None or reorder < 0:
            raw = r["Reorder Level (boxes)"]
            problem = "Reorder level is blank" if is_blank(raw) else f"Reorder level is not valid ('{raw}')"
            issue("Warning", src, row, code, problem,
                  "Item cannot be checked for reordering - please update Item Master")
            reorder = None
        items[code] = {"Product": clean_text(r["Product"]), "Reorder Level": reorder,
                       "PM Vendor": clean_text(r["PM Vendor"]),
                       "Lead Time (days)": parse_number(r["Lead Time (days)"])}

    # ---- 2. Stock (batch by batch) ----------------------------------------
    batches = []
    seen_batches = set()
    for r in stock_rows:
        src, row = "Stock", r["_row"]
        code = clean_code(r["Item Code"])
        batch = clean_text(r["Batch No"])
        if not code:
            issue("Warning", src, row, "", f"Item Code is blank (batch '{batch}')", "Row ignored")
            continue
        if code not in items:
            issue("Warning", src, row, code, "Item Code not found in Item Master",
                  "Stock counted, but there is no reorder level to compare against")
            items[code] = {"Product": clean_text(r["Product"]), "Reorder Level": None,
                           "PM Vendor": "", "Lead Time (days)": None}
        if (code, batch) in seen_batches:
            issue("Warning", src, row, code, f"Batch {batch} appears more than once",
                  "Both rows counted - please check for double entry")
        seen_batches.add((code, batch))

        qty_raw = r["Stock Qty (boxes)"]
        qty = parse_number(qty_raw)
        if qty is None or qty < 0:
            issue("Warning", src, row, code, f"Stock quantity is not valid ('{qty_raw}') for batch {batch}",
                  "Counted as 0 boxes - please verify physical stock")
            qty = 0

        expiry, was_text = parse_date(r["Expiry Date"])
        if expiry is None:
            issue("Warning", src, row, code,
                  f"Expiry date missing or unreadable ('{r['Expiry Date']}') for batch {batch}",
                  "Batch NOT counted as sellable until expiry is confirmed")
            status, days_left = "Expiry unknown", None
        else:
            if was_text:
                issue("Info", src, row, code, f"Expiry date stored as text ('{r['Expiry Date']}') for batch {batch}",
                      f"Read as {fmt_date(expiry)} (DD/MM/YYYY)")
            days_left = (expiry - today).days
            if expiry < today:                 # Rule 3
                status = "Expired"
            elif expiry <= near_cutoff:        # Rule 4
                status = "Near expiry"
            else:
                status = "OK"

        batches.append({"Item Code": code, "Product": clean_text(r["Product"]), "Batch No": batch,
                        "Expiry Date": expiry, "Days to Expiry": days_left, "Stock Qty": qty,
                        "Location": clean_text(r["Location"]), "Expiry Status": status})

    # ---- 3. Sales orders --------------------------------------------------
    counted = {s.strip().lower() for s in statuses}
    pending = {}           # item code -> total pending qty
    seen_lines = {}        # identical line -> first excel row
    for r in order_rows:
        src, row = "Sales Orders", r["_row"]
        code = clean_code(r["Item Code"])
        order_no = clean_text(r["Order No"])
        status = clean_text(r["Status"])

        if status.lower() not in counted:                       # Rule 5
            issue("Info", src, row, code, f"Order {order_no} has status '{status or 'blank'}'",
                  f"Ignored (only {', '.join(statuses)} orders count)")
            continue
        if not code:
            issue("Warning", src, row, "", f"Order {order_no}: Item Code is blank", "Line ignored")
            continue
        qty = parse_number(r["Order Qty (boxes)"])
        if qty is None or qty < 0:
            issue("Warning", src, row, code,
                  f"Order {order_no}: quantity is not valid ('{r['Order Qty (boxes)']}')", "Line ignored")
            continue

        line_key = tuple(str(v).strip().upper() for k, v in r.items() if k != "_row")
        if remove_duplicates and line_key in seen_lines:
            issue("Warning", src, row, code,
                  f"Order {order_no} line is an exact duplicate of Excel row {seen_lines[line_key]} "
                  f"({fmt_qty(qty)} boxes)", "Counted once only - please confirm with Sales")
            continue
        seen_lines.setdefault(line_key, row)

        if code not in items:
            issue("Warning", src, row, code,
                  f"Order {order_no}: Item Code not found in Item Master or Stock "
                  f"('{clean_text(r['Product (as entered)'])}', {fmt_qty(qty)} boxes)",
                  "Not included in reorder calculation - please check the item code")
            continue
        pending[code] = pending.get(code, 0) + qty

    # ---- 4. Per-item calculation (Rules 6-8) ------------------------------
    summary = []
    for code, info in items.items():
        item_batches = [b for b in batches if b["Item Code"] == code]
        sellable = sum(b["Stock Qty"] for b in item_batches if b["Expiry Status"] in ("OK", "Near expiry"))
        expired = sum(b["Stock Qty"] for b in item_batches if b["Expiry Status"] == "Expired")
        pend = pending.get(code, 0)
        net = sellable - pend
        reorder = info["Reorder Level"]
        if reorder is None:
            status, suggested = "Cannot check - no reorder level", None
        elif net < reorder:
            status, suggested = "ORDER", reorder - net
        else:
            status, suggested = "OK", 0
        summary.append({"Item Code": code, "Product": info["Product"], "Sellable Stock": sellable,
                        "Expired Stock": expired, "Pending Orders": pend, "Net Available": net,
                        "Reorder Level": reorder, "Suggested Order Qty": suggested,
                        "PM Vendor": info["PM Vendor"], "Lead Time (days)": info["Lead Time (days)"],
                        "Status": status})

    reorder_list = sorted([s for s in summary if s["Status"] == "ORDER"],
                          key=lambda s: s["Suggested Order Qty"], reverse=True)
    expiry_list = sorted([b for b in batches if b["Expiry Status"] != "OK"],
                         key=lambda b: -99999 if b["Days to Expiry"] is None else b["Days to Expiry"])
    issues.sort(key=lambda i: 0 if i["Severity"] == "Warning" else 1)

    result = {"today": today, "near_days": near_days, "summary": summary, "reorder": reorder_list,
              "expiry": expiry_list, "issues": issues}
    result["email_subject"], result["email_body"] = draft_email(result)
    return result


# ---------------------------------------------------------------------------
# Email draft
# ---------------------------------------------------------------------------
def text_table(headers, rows):
    widths = [max(len(str(h)), *(len(str(r[i])) for r in rows)) for i, h in enumerate(headers)]
    line = lambda vals: "  ".join(str(v).ljust(w) for v, w in zip(vals, widths)).rstrip()
    return "\n".join([line(headers), line(["-" * w for w in widths])] + [line(r) for r in rows])


def draft_email(res):
    today, reorder = res["today"], res["reorder"]
    subject = f"Reorder requirement as on {fmt_date(today)} - {len(reorder)} item(s) below reorder level"
    out = [f"To: {config.EMAIL_TO}", f"Subject: {subject}", "", "Dear Team,", "",
           f"Please find below the stock position as on {fmt_date(today)}, after deducting pending "
           "sales orders and excluding expired stock.", "", f"1. ITEMS TO ORDER ({len(reorder)})", ""]

    if reorder:
        out.append(text_table(
            ["Item Code", "Product", "Net Avail", "Reorder", "ORDER QTY", "PM Vendor", "Lead"],
            [[s["Item Code"], s["Product"], fmt_qty(s["Net Available"]), fmt_qty(s["Reorder Level"]),
              fmt_qty(s["Suggested Order Qty"]), s["PM Vendor"] or "-", fmt_qty(s["Lead Time (days)"])]
             for s in reorder]))
        total = sum(s["Suggested Order Qty"] for s in reorder)
        out += ["", "(Quantities in boxes. Lead = PM vendor lead time in days.)",
                f"Total suggested quantity: {fmt_qty(total)} boxes. "
                "Items with longer lead times should be released first."]
    else:
        out.append("No item is below its reorder level.")

    near = [b for b in res["expiry"] if b["Expiry Status"] == "Near expiry"]
    expired = [b for b in res["expiry"] if b["Expiry Status"] == "Expired"]
    cutoff = today + timedelta(days=res["near_days"])

    out += ["", f"2. NEAR-EXPIRY BATCHES (expiring by {fmt_date(cutoff)})", ""]
    if near:
        out.append(text_table(["Item Code", "Product", "Batch", "Expiry", "Days Left", "Qty"],
                              [[b["Item Code"], b["Product"], b["Batch No"], fmt_date(b["Expiry Date"]),
                                b["Days to Expiry"], fmt_qty(b["Stock Qty"])] for b in near]))
        out += ["", "These batches are still counted as sellable. Please prioritise their dispatch (FEFO)."]
    else:
        out.append("None.")

    out += ["", "3. EXPIRED BATCHES (not counted as stock)", ""]
    if expired:
        out.append(text_table(["Item Code", "Product", "Batch", "Expiry", "Qty"],
                              [[b["Item Code"], b["Product"], b["Batch No"], fmt_date(b["Expiry Date"]),
                                fmt_qty(b["Stock Qty"])] for b in expired]))
        out += ["", "Please arrange quarantine / destruction as per SOP."]
    else:
        out.append("None.")

    warnings = [i for i in res["issues"] if i["Severity"] == "Warning"]
    out += ["", "4. DATA ISSUES TO CHECK", ""]
    for w in warnings:
        prefix = f"{w['Item Code']}: " if w["Item Code"] else ""
        out.append(f"- {prefix}{w['Problem']}. {w['Action Taken']}.")
    if not warnings:
        out.append("None.")

    out += ["", "Regards,", config.EMAIL_FROM, "",
            "(This email was drafted automatically. Please review before sending.)"]
    return subject, "\n".join(out)


# ---------------------------------------------------------------------------
# Excel report
# ---------------------------------------------------------------------------
def save_excel_report(res, path):
    wb = Workbook()
    wb.remove(wb.active)

    def add_sheet(title, rows, columns):
        ws = wb.create_sheet(title)
        ws.append(columns)
        for r in rows:
            ws.append([fmt_date(r[c]) if isinstance(r[c], date) else r[c] for c in columns])
        for col in ws.columns:
            width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(width + 2, 70)

    item_cols = ["Item Code", "Product", "Sellable Stock", "Expired Stock", "Pending Orders", "Net Available",
                 "Reorder Level", "Suggested Order Qty", "PM Vendor", "Lead Time (days)", "Status"]
    add_sheet("Reorder", res["reorder"], item_cols)
    add_sheet("Expiry", res["expiry"], ["Item Code", "Product", "Batch No", "Expiry Date", "Days to Expiry",
                                        "Stock Qty", "Location", "Expiry Status"])
    add_sheet("All Items", res["summary"], item_cols)
    add_sheet("Data Issues", res["issues"], ["Severity", "Source", "Excel Row", "Item Code", "Problem",
                                             "Action Taken"])
    ws = wb.create_sheet("Email Draft")
    for line in res["email_body"].splitlines():
        ws.append([line])
    wb.save(path)


# ---------------------------------------------------------------------------
# Command line
# ---------------------------------------------------------------------------
def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    try:
        res = analyse(*argv[:2])
    except InputFileError as exc:
        print(f"ERROR: {exc}")
        return 1

    out = config.HERE / "output"
    out.mkdir(exist_ok=True)
    (out / "email_draft.txt").write_text(res["email_body"], encoding="utf-8")
    save_excel_report(res, out / "inventory_report.xlsx")

    print(res["email_body"])
    print("\n" + "=" * 70)
    print(f"Items to order: {len(res['reorder'])} | Expiry alerts: {len(res['expiry'])} | "
          f"Data issues: {len(res['issues'])}")
    print(f"Saved: {out / 'email_draft.txt'} and {out / 'inventory_report.xlsx'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
