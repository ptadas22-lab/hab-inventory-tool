# How I built the tool (half-page note)

**Goal.** Build a small tool that reads the Inventory and Sales Orders files, finds items below their reorder level after pending orders, flags expired and near-expiry batches, and drafts an email to the Purchase/PPIC team.

**Approach with Claude Code.** I first had Claude Code read both workbooks and the *Read Me* rules, then list every row that didn't follow the expected format. That surfaced these traps before any logic was written:
- a stock quantity of `NA`
- an expiry date stored as text (`15/02/2027`)
- a blank reorder level (HAB-0149)
- a duplicated order line (SO/26-27/1050)
- an order for an item code that doesn't exist (HAB-0199)
- a cancelled order
- a batch that expired the day before "today"
- product names that differ between the files

**Design.** The tool has three small files:
1. `config.py` holds every business rule (today's date, the 90-day window, the counted statuses), so a rule change is a one-line edit.
2. `inventory_tool.py` holds the logic. Each sheet is cleaned row by row, and every problem is written to an issue log with the action taken. The tool never stops on bad data, and it never quietly guesses (e.g. it won't invent a missing reorder level).
3. `app.py` is a simple desktop window that shows the results in tabs, plus an Excel export and the email draft.

My first version used pandas and Streamlit, but my laptop's Windows security policy blocked pandas' compiled files. I asked Claude Code to rewrite it in plain Python with only `openpyxl` and the built-in tkinter. The result is lighter, and it runs on any machine with Python.

**Checking the numbers.** I worked out the expected results for the tricky items by hand and wrote them as automated tests (20 tests, all passing). For example:
- HAB-0111: the expired batch is excluded, so 350 − 300 = 50 and the suggested order is 550.
- HAB-0141: the `NA` batch counts as 0, so 1,500 − 900 = 600 and the suggested order is 400.
- HAB-0145: the duplicate order is counted once.
- A batch expiring exactly on 01-Mar-2027 counts as near expiry.

**Key decisions.**
- Items are matched on Item Code only, after trimming spaces and upper-casing.
- Unclear data is handled conservatively and always shown to the user.
- The email is built from the calculated numbers, not written by an AI model, so the quantities are always exact.

**Result.** 16 items to order (4,610 boxes), 1 expired and 5 near-expiry batches, and 4 data warnings for the team to fix.
