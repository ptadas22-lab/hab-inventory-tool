"""
EXPIRY ADD-ON - desktop window.

Start it with:
    python expiry_app.py

Separate from the main tool window (app.py), which is unchanged.
"""
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

import config
import expiry_addon as addon
import expiry_config as xc
import inventory_tool as tool
from controls import DateField, NumberField

BATCH_COLS = ["Alert", "Item Code", "Product", "Batch No", "Expiry Date", "Days Left", "Shelf Life %",
              "Stock Qty", "Allocated to Orders", "At Risk Qty", "Location", "Action"]
SHORT = {"Allocated to Orders": "In Orders", "At Risk Qty": "AT RISK", "Shelf Life %": "Shelf %",
         "Expiry Date": "Expiry", "Stock Qty": "Stock"}
WIDTH = {"Alert": 100, "Product": 230, "Batch No": 85, "Expiry Date": 100, "Location": 110, "Action": 480}
NUMERIC = {"Days Left", "Shelf Life %", "Stock Qty", "Allocated to Orders", "At Risk Qty"}
COLOURS = {"EXPIRED": "#f5b7b1", "CRITICAL": "#f8c9a0", "HIGH": "#fde2a7", "WATCH": "#fff3cd",
           "LOW SHELF": "#e8daef", "UNKNOWN": "#d6d8db"}


def show(col, v):
    if v is None:
        return "-"
    if hasattr(v, "strftime"):
        return tool.fmt_date(v)
    if col == "Shelf Life %":
        return f"{v}%"
    if isinstance(v, (int, float)):
        return tool.fmt_qty(v)
    return str(v)


class ExpiryApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("HAB Pharmaceuticals - Expiry Control (Add-on)")
        w, h = min(1300, self.winfo_screenwidth() - 40), min(760, self.winfo_screenheight() - 80)
        self.geometry(f"{w}x{h}+10+10")
        try:
            self.state("zoomed")
        except tk.TclError:
            pass

        self.inv_path = tk.StringVar(value=config.INVENTORY_FILE)
        self.sales_path = tk.StringVar(value=config.SALES_ORDERS_FILE)
        self._pending = None
        self.only_attention = tk.BooleanVar(value=True)
        self.result = None

        self.build()
        self.bind("<F5>", self.refresh)
        self.run()

    def build(self):
        box = ttk.LabelFrame(self, text="Input files and rules", padding=8)
        box.pack(fill="x", padx=10, pady=(10, 4))
        for row, (label, var) in enumerate([("Inventory file:", self.inv_path),
                                            ("Sales Orders file:", self.sales_path)]):
            ttk.Label(box, text=label).grid(row=row, column=0, sticky="w")
            ttk.Entry(box, textvariable=var).grid(row=row, column=1, sticky="we", padx=5, pady=2)
            ttk.Button(box, text="Browse...", command=lambda v=var: self.browse(v)).grid(row=row, column=2)
        box.columnconfigure(1, weight=1)

        rules = ttk.Frame(box)
        rules.grid(row=2, column=0, columnspan=3, sticky="w", pady=(6, 0))
        # Settings: change any of them and the results update automatically.
        ttk.Label(rules, text="Today:").pack(side="left")
        self.date_field = DateField(rules, config.TODAY, self.schedule_run)
        self.date_field.pack(side="left", padx=(4, 16))
        ttk.Label(rules, text="Near-expiry (days):").pack(side="left")
        self.near_field = NumberField(rules, config.NEAR_EXPIRY_DAYS, 0, 730, 5, self.schedule_run)
        self.near_field.pack(side="left", padx=(4, 16))
        ttk.Label(rules, text="Min shelf life %:").pack(side="left")
        self.shelf_field = NumberField(rules, xc.MIN_SHELF_LIFE_PCT, 0, 100, 5, self.schedule_run)
        self.shelf_field.pack(side="left", padx=(4, 16))
        ttk.Button(rules, text="⟳ Refresh (F5)", command=self.refresh).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(rules, text="Show only batches needing action", variable=self.only_attention,
                        command=self.show_results).pack(side="left")

        self.summary = ttk.Label(self, font=("Segoe UI", 12, "bold"), padding=(12, 6))
        self.summary.pack(fill="x")
        # Shows which files are loaded and when, so a Refresh is visible.
        self.status = ttk.Label(self, foreground="#555555", padding=(12, 0, 12, 4))
        self.status.pack(fill="x")

        self.tabs = ttk.Notebook(self)
        self.tabs.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        # Tab 1: batches
        frame = ttk.Frame(self.tabs, padding=6)
        self.tabs.add(frame, text="Batch alerts (FEFO)")
        self.tree = ttk.Treeview(frame, columns=BATCH_COLS, show="headings")
        for c in BATCH_COLS:
            self.tree.heading(c, text=SHORT.get(c, c))
            self.tree.column(c, width=WIDTH.get(c, 75), minwidth=50, stretch=True,
                             anchor="e" if c in NUMERIC else "w")
        for tag, colour in COLOURS.items():
            self.tree.tag_configure(tag, background=colour)
        sy = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        sx = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        ttk.Label(frame, wraplength=1100, justify="left",
                  text="Colours: EXPIRED (red) · CRITICAL 0-30 days (orange) · HIGH 31-60 (amber) · "
                       "WATCH 61 days up to the near-expiry window (yellow) · LOW SHELF = below min shelf life % (purple).   "
                       "'In Orders' = boxes taken by pending orders, oldest expiry first (FEFO).   "
                       "'AT RISK' = boxes that will not be sold before they expire.").pack(
            side="bottom", fill="x", pady=(4, 0))
        sx.pack(side="bottom", fill="x")
        sy.pack(side="right", fill="y")
        self.tree.pack(fill="both", expand=True)

        # Tab 2: email
        frame = ttk.Frame(self.tabs, padding=6)
        self.tabs.add(frame, text="Expiry email (QA / Warehouse / Sales)")
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x")
        ttk.Button(buttons, text="Copy email", command=self.copy_email).pack(side="left")
        ttk.Button(buttons, text="Save email as .txt", command=self.save_email).pack(side="left", padx=6)
        self.email = tk.Text(frame, font=("Consolas", 10), wrap="none")
        ey = ttk.Scrollbar(frame, orient="vertical", command=self.email.yview)
        ex = ttk.Scrollbar(frame, orient="horizontal", command=self.email.xview)
        self.email.configure(yscrollcommand=ey.set, xscrollcommand=ex.set)
        ex.pack(side="bottom", fill="x")
        ey.pack(side="right", fill="y")
        self.email.pack(fill="both", expand=True, pady=(6, 0))

    def browse(self, var):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if path:
            var.set(path)
            self.schedule_run()   # load the new file straight away

    def schedule_run(self):
        """Called when a setting changes: recalculate shortly after (so fast clicking stays smooth)."""
        if self._pending:
            self.after_cancel(self._pending)
        self._pending = self.after(250, self.run)

    def run(self):
        self._pending = None
        today, near_days, min_shelf = self.date_field.get(), self.near_field.get_int(), self.shelf_field.get_int()
        problems = []
        if today is None:
            problems.append("Today: type a date like 15/01/2027")
        if near_days is None:
            problems.append("Near-expiry: whole number 0-730")
        if min_shelf is None:
            problems.append("Min shelf life: whole number 0-100")
        if problems:
            self.show_error("   ".join(problems))
            return
        try:
            self.result = addon.run(self.inv_path.get(), self.sales_path.get(), today=today,
                                    near_days=near_days, min_shelf_pct=min_shelf)
        except tool.InputFileError as exc:
            self.show_error(f"{exc}  -  If the file is open in Excel, save it (Ctrl+S) and press Refresh.")
            return
        self.show_results()
        self.set_status()

    def refresh(self, event=None):
        """Re-read both Excel files from disk (after you edit and SAVE them) and recalculate."""
        self.run()

    def show_error(self, message):
        self.status.config(text="⚠ " + message, foreground="#b00020")

    def set_status(self):
        from pathlib import Path
        self.status.config(foreground="#555555",
                           text=f"⟳ Updated at {datetime.now():%H:%M:%S}   |   "
                                f"Files: {Path(self.inv_path.get()).name} + {Path(self.sales_path.get()).name}   |   "
                                f"Today {self.result['today']:%d-%b-%Y} · near-expiry {self.result['near_days']} days · min shelf {self.result['min_shelf_pct']}%   (edit the Excel, Ctrl+S, then Refresh / F5)")

    def show_results(self):
        r = self.result
        if not r:
            return
        count = {lvl: sum(1 for b in r["batches"] if b["Alert"] == lvl)
                 for lvl in ("EXPIRED", "CRITICAL", "HIGH", "WATCH", "LOW SHELF")}
        at_risk = sum(b["At Risk Qty"] for b in r["at_risk"])
        self.summary.config(text=f"Expired: {count['EXPIRED']}    Critical: {count['CRITICAL']}    "
                                 f"High: {count['HIGH']}    Watch: {count['WATCH']}    "
                                 f"Low shelf: {count['LOW SHELF']}    |    "
                                 f"Boxes AT RISK of expiring unsold: {tool.fmt_qty(at_risk)} "
                                 f"({len(r['at_risk'])} batches)")

        rows = r["attention"] if self.only_attention.get() else r["batches"]
        self.tree.delete(*self.tree.get_children())
        for b in rows:
            tags = (b["Alert"],) if b["Alert"] in COLOURS else ()
            self.tree.insert("", "end", values=[show(c, b[c]) for c in BATCH_COLS], tags=tags)

        self.email.delete("1.0", "end")
        self.email.insert("1.0", r["email_body"])

    def copy_email(self):
        self.clipboard_clear()
        self.clipboard_append(self.email.get("1.0", "end"))
        messagebox.showinfo("Copied", "Email copied to clipboard.")

    def save_email(self):
        path = filedialog.asksaveasfilename(defaultextension=".txt", initialfile="expiry_email.txt")
        if path:
            with open(path, "w", encoding="utf-8") as f:
                f.write(self.email.get("1.0", "end"))


if __name__ == "__main__":
    ExpiryApp().mainloop()
