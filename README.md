# HAB Inventory Reorder & Expiry Tool

A small tool, built with Claude Code, that reads the Inventory and Sales Orders Excel files and:

1. Flags items whose **net available stock** (sellable stock − pending orders) is **below the reorder level**, and suggests how much to order.
2. Flags **expired** and **near-expiry** batches.
3. Lists every **data problem** it finds, and what it did about each one, instead of crashing.
4. Drafts an **email to the Purchase / PPIC team**.

It's written in plain Python. The only library it needs is `openpyxl`, to read Excel files. The window uses tkinter, which comes with Python.

## Setup (one time)

```bash
python -m pip install -r requirements.txt
```

## Run

**Desktop window:**

```bash
python app.py
```

**Command line:** prints the email and saves `output/email_draft.txt` and `output/inventory_report.xlsx`.

```bash
python inventory_tool.py
```

**Tests:**

```bash
python -m pytest -q
```

On Mac, use `python3` instead of `python`.

## Files

| File | What it contains |
|---|---|
| `config.py` | **All the rules**: today's date, the near-expiry window, which statuses count, file and sheet names |
| `inventory_tool.py` | Reading, cleaning, calculation, email draft and Excel report |
| `app.py` | Desktop window (tkinter). Display only, no business logic |
| `tests/` | 20 tests, with expected numbers worked out by hand |
| `data/` | The two sample Excel files |

## Rules applied (from the Read Me sheet)

- Today = 01-Dec-2026. All quantities are in boxes.
- Expired = expiry date before today. Expired stock is **not** counted.
- Near expiry = expires on or before 01-Mar-2027 (today + 90 days) and isn't already expired. It is still counted as sellable.
- Only `Pending` orders count. Status is compared ignoring case and extra spaces.
- Net available = sellable stock − pending orders.
- Order when net available < reorder level. Suggested qty = reorder level − net available.
- Items are matched on **Item Code** only, after trimming spaces and upper-casing. Product names are ignored.

## How messy data is handled

| Problem in data | What the tool does |
|---|---|
| Stock qty is text, e.g. `NA` (HAB-0141) | Counts it as 0 and reports it: "please verify physical stock" |
| Expiry date typed as text `15/02/2027` (HAB-0121) | Reads it as DD/MM/YYYY and reports it as info |
| Expiry date missing or unreadable | Doesn't count the batch as sellable and reports it |
| Reorder level blank (HAB-0149) | Doesn't guess. Marks the item "Cannot check" and asks for the Item Master to be updated |
| Exact duplicate order line (SO/26-27/1050) | Counts it once and asks Sales to confirm |
| Order for an unknown item code (HAB-0199) | Leaves it out of the calculation and reports it |
| Cancelled or other non-pending status | Ignores it and lists it as info |
| Wrong file, missing sheet or missing column | Shows a clear error message instead of a crash |

## Result on the sample data

16 items to order (4,610 boxes in total), 1 expired batch (VG1A2410), 5 near-expiry batches and 4 data warnings.

## Demo rows (for the video)

Extra dummy rows were added to the files in `data/` so that the video shows every alert level, including CRITICAL, HIGH, a second expired batch and more order statuses. The **untouched HAB files are in `data/original/`**, and the tests use those. To rebuild the demo files from the originals:

```bash
python data/add_demo_rows.py
```

With the demo rows: 16 items to order (4,290 boxes), 2 expired batches, 1,000 boxes at risk of expiring unsold.
