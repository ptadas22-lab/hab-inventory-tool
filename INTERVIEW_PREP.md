# Interview prep: likely "small modifications" and where to make them

Practise each of these once before the interview. After every change, run `python -m pytest -q`. Some tests may then fail on purpose, because the expected numbers change.

| They might ask… | File → place | What to change |
|---|---|---|
| "Use a 60-day near-expiry window" | `config.py` | `NEAR_EXPIRY_DAYS = 60` (or set it with the ▲▼ arrows in the window; it updates automatically) |
| "Treat today as 15-Dec-2026" | `config.py` | `TODAY = date(2026, 12, 15)` |
| "Also count Confirmed orders" | `config.py` | `COUNTED_ORDER_STATUSES = ["Pending", "Confirmed"]` |
| "Don't count near-expiry stock as available" | `inventory_tool.py`, section 4 | Change `in ("OK", "Near expiry")` to `== "OK"` in the `sellable = ...` line |
| "Order up to 1.2× reorder level (safety stock)" | `inventory_tool.py`, section 4 | `status, suggested = "ORDER", reorder * 1.2 - net` |
| "Round order qty up to multiples of 50" | `inventory_tool.py`, section 4 | `suggested = math.ceil((reorder - net) / 50) * 50` (add `import math` at the top) |
| "Sort the reorder list by lead time" | `inventory_tool.py`, `reorder_list = sorted(...)` | `key=lambda s: s["Lead Time (days)"] or 0, reverse=True` |
| "Group the email by vendor" | `inventory_tool.py` → `draft_email` | Loop over the vendors and print one table per vendor |
| "Add location to the email expiry list" | `inventory_tool.py` → `draft_email` | Add `"Location"` to the headers and `b["Location"]` to the rows |
| "Treat the duplicate order as real" | `config.py` | `REMOVE_DUPLICATE_ORDER_LINES = False` |

## Questions they may ask, and short answers

- **Why is HAB-0149 not flagged?** Its reorder level is blank. Guessing could cause a wrong order, so the tool reports it instead.
- **Why is HAB-0199 not in the reorder list?** It isn't in the Item Master or in Stock, so there's no reorder level to compare against. It's reported for Sales to check the code.
- **Why do 16 of 19 items need ordering?** Pending orders take up most of the stock. HAB-0131 and HAB-0147 are already negative.
- **Why not pandas?** Windows on my laptop blocked pandas' compiled files. Plain Python is enough for this size of data and runs anywhere.
- **Why not use AI to write the email?** The numbers must be exact and repeatable. AI could later be added to rewrite the wording only.

## 3-minute recording plan

1. **0:00–0:20:** Show the two Excel files briefly and the Read Me rules.
2. **0:20–0:45:** Show `config.py` (all the rules in one place) and run `python -m pytest -q` (20 passing).
3. **0:45–2:15:** Run `python app.py`. Show the headline line, then each tab:
   - Reorder: explain HAB-0101 (930 − 750 = 180, order 620).
   - Expiry: the pink row is expired, the yellow rows are near expiry.
   - Data issues.
   - Email draft: click **Copy email**.
4. **2:15–2:45:** Change the near-expiry window from 90 to 120 with the ▲ arrow, and show the list update automatically (Azithromycin moves into WATCH).
5. **2:45–3:00:** Click **Save Excel report**, open the file and close.
