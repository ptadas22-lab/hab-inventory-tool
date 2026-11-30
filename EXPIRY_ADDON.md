# Expiry Control Add-on

A separate add-on to the main tool. **The main tool (`app.py`, `inventory_tool.py`, `config.py`) is unchanged.** The add-on only reuses its functions.

In pharma, expiry is checked by hand again and again. This add-on answers the questions a QA, warehouse or sales person actually asks.

## What it adds

| Feature | What it answers |
|---|---|
| **Alert levels** | How urgent is each batch? EXPIRED, CRITICAL (0–30 days), HIGH (31–60), WATCH (61–90) |
| **FEFO allocation** | Pending orders are assigned to the **earliest-expiring batch first** (First Expiry, First Out), as GMP warehouses dispatch |
| **AT RISK quantity** | Boxes in a near-expiry or low-shelf-life batch that **current orders will not use up**, so they'll expire unsold unless Sales acts |
| **Remaining shelf life %** | Trade and export buyers often reject low shelf-life stock. This flags batches like Azithromycin (17% left) that aren't "near expiry" yet but are hard to sell |
| **Action per batch** | QUARANTINE / SELL FAST / DISPATCH FIRST |
| **Separate email** | Goes to QA / Warehouse / Sales, while the main tool's email goes to Purchase / PPIC |

## Run

```bash
python expiry_app.py
```

or, from the command line:

```bash
python expiry_addon.py
```

## Files (all new)

| File | Purpose |
|---|---|
| `expiry_config.py` | Add-on settings: alert levels and minimum shelf life % |
| `expiry_addon.py` | FEFO logic, alert levels, shelf life %, expiry email |
| `expiry_app.py` | The add-on's own window |
| `tests/test_expiry_addon.py` | 14 tests, with numbers worked out by hand |

## Result on the sample data (today = 01-Dec-2026)

- **1 expired:** Vega 100, VG1A2410. Quarantine.
- **1,020 boxes at risk** across 6 batches:
  - Diclofenac: 180
  - Signa D3: 110
  - Pregabalin 75: 60
  - Amox-Clav: 40
  - Azithromycin: 130 (low shelf life)
  - Cetirizine: 500 (low shelf life)
- **Dispatch first:** Ibuprofen IB4A2502. Its 120 boxes are fully used by pending orders, so no risk.

Try changing "Today" to 15/01/2027 in the window. Amox-Clav becomes **CRITICAL** and Diclofenac becomes **HIGH**.

## Possible next steps

- Run it automatically every morning with Windows Task Scheduler, so nobody has to remember to check.
- Use each order's "Required By" date, so a batch is only allocated if it won't expire before delivery.
- Set a minimum shelf life per customer (export customers often need 60%+).

## Controls in the window

- **Today:** use **−30 / −1 / +1 / +30** to move the date, **Reset** to go back, or type a date (15/01/2027, 15-01-2027 or 15-Jan-2027).
- **Near-expiry (days)** and **Min shelf life %:** use the ▲▼ arrows or type a number and press Enter.
- Results **update automatically** when any setting changes. **⟳ Refresh (F5)** re-reads the Excel files after you edit and save them.
- Mistakes (like an invalid date) show as a red message under the summary. Nothing crashes.
