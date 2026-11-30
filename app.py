"""
HAB Pharmaceuticals - Inventory Reorder & Expiry Tool (desktop window)

Start it with:
    python app.py

Uses only tkinter, which comes with Python, so there is nothing extra to install.
All calculations are in inventory_tool.py; this file only shows the results.
"""
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

import config
import inventory_tool as tool
from controls import DateField, NumberField

ITEM_COLS = ["Item Code", "Product", "Sellable Stock", "Pending Orders", "Net Available", "Reorder Level",
             "Suggested Order Qty", "PM Vendor", "Lead Time (days)"]
EXPIRY_COLS = ["Item Code", "Product", "Batch No", "Expiry Date", "Days to Expiry", "Stock Qty", "Location",
               "Expiry Status"]
ALL_COLS = ["Item Code", "Product", "Sellable Stock", "Expired Stock", "Pending Orders", "Net Available",
            "Reorder Level", "Suggested Order Qty", "Status"]
ISSUE_COLS = ["Severity", "Source", "Excel Row", "Item Code", "Problem", "Action Taken"]
# Shorter column headings so they fit on smaller / scaled screens.
SHORT = {"Sellable Stock": "Sellable", "Pending Orders": "Pending", "Net Available": "Net Avail",
         "Reorder Level": "Reorder Lvl", "Suggested Order Qty": "ORDER QTY", "Lead Time (days)": "Lead (days)",
         "Expired Stock": "Expired", "Days to Expiry": "Days Left", "Expiry Status": "Status"}
WIDE = {"Product": 260, "Problem": 420, "Action Taken": 340, "PM Vendor": 150, "Location": 110}


def show_value(v):
    if v is None:
        return "-"
    if hasattr(v, "strftime"):
        return tool.fmt_date(v)
    if isinstance(v, (int, float)):
        return tool.fmt_qty(v)
    return str(v)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("HAB Pharmaceuticals - Inventory Reorder & Expiry Tool")
        # Fit the screen (Windows display scaling can make a fixed size too big).
        w, h = min(1300, self.winfo_screenwidth() - 40), min(760, self.winfo_screenheight() - 80)
        self.geometry(f"{w}x{h}+10+10")
        try:
            self.state("zoomed")  # open maximised on Windows
        except tk.TclError:
            pass
        self.result = None

        self.inv_path = tk.StringVar(value=config.INVENTORY_FILE)
        self.sales_path = tk.StringVar(value=config.SALES_ORDERS_FILE)
        self._pending = None

        self.build_inputs()
        self.build_summary()
        self.build_tabs()
        self.bind("<F5>", self.refresh)
        self.run()

    # ---- layout -----------------------------------------------------------
    def build_inputs(self):
        box = ttk.LabelFrame(self, text="Input files and rules", padding=8)
        box.pack(fill="x", padx=10, pady=(10, 4))

        for row, (label, var) in enumerate([("Inventory file:", self.inv_path),
                                            ("Sales Orders file:", self.sales_path)]):
            ttk.Label(box, text=label).grid(row=row, column=0, sticky="w")
            ttk.Entry(box, textvariable=var, width=80).grid(row=row, column=1, sticky="we", padx=5, pady=2)
            ttk.Button(box, text="Browse...", command=lambda v=var: self.browse(v)).grid(row=row, column=2)

        rules = ttk.Frame(box)
        rules.grid(row=2, column=0, columnspan=3, sticky="w", pady=(6, 0))
        # Settings: change any of them and the results update automatically.
        ttk.Label(rules, text="Today:").pack(side="left")
        self.date_field = DateField(rules, config.TODAY, self.schedule_run)
        self.date_field.pack(side="left", padx=(4, 16))
        ttk.Label(rules, text="Near-expiry (days):").pack(side="left")
        self.near_field = NumberField(rules, config.NEAR_EXPIRY_DAYS, 0, 730, 5, self.schedule_run)
        self.near_field.pack(side="left", padx=(4, 16))
        ttk.Label(rules, text=f"Orders counted: {', '.join(config.COUNTED_ORDER_STATUSES)}").pack(side="left")
        ttk.Button(rules, text="⟳ Refresh (F5)", command=self.refresh).pack(side="left", padx=(16, 8))
        ttk.Button(rules, text="Save Excel report", command=self.save_report).pack(side="left")
        box.columnconfigure(1, weight=1)

    def build_summary(self):
        self.summary = ttk.Label(self, font=("Segoe UI", 12, "bold"), padding=(12, 6))
        self.summary.pack(fill="x")
        # Shows which files are loaded and when, so a Refresh is visible.
        self.status = ttk.Label(self, foreground="#555555", padding=(12, 0, 12, 4))
        self.status.pack(fill="x")

    def build_tabs(self):
        self.tabs = ttk.Notebook(self)
        self.tabs.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        self.tree_reorder = self.make_table("Reorder", ITEM_COLS)
        self.tree_expiry = self.make_table("Expiry", EXPIRY_COLS)
        self.tree_expiry.tag_configure("Expired", background="#f8d7da")
        self.tree_expiry.tag_configure("Near expiry", background="#fff3cd")
        self.tree_all = self.make_table("All items", ALL_COLS)
        self.tree_issues = self.make_table("Data issues", ISSUE_COLS)
        self.tree_issues.tag_configure("Warning", background="#fff3cd")

        frame = ttk.Frame(self.tabs, padding=6)
        self.tabs.add(frame, text="Email draft")
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x")
        ttk.Button(buttons, text="Copy email", command=self.copy_email).pack(side="left")
        ttk.Button(buttons, text="Save email as .txt", command=self.save_email).pack(side="left", padx=6)
        self.email = tk.Text(frame, font=("Consolas", 10), wrap="none")
        scroll_y = ttk.Scrollbar(frame, orient="vertical", command=self.email.yview)
        scroll_x = ttk.Scrollbar(frame, orient="horizontal", command=self.email.xview)
        self.email.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        scroll_x.pack(side="bottom", fill="x")
        scroll_y.pack(side="right", fill="y")
        self.email.pack(fill="both", expand=True, pady=(6, 0))

    def make_table(self, title, columns):
        frame = ttk.Frame(self.tabs, padding=6)
        self.tabs.add(frame, text=title)
        tree = ttk.Treeview(frame, columns=columns, show="headings")
        text_cols = set(WIDE) | {"Item Code", "Batch No", "Severity", "Source", "Status", "Expiry Status",
                                 "Expiry Date"}
        for c in columns:
            tree.heading(c, text=SHORT.get(c, c))
            # Columns shrink/grow with the window; minwidth keeps numbers readable.
            tree.column(c, width=WIDE.get(c, 90), minwidth=60, stretch=True,
                        anchor="w" if c in text_cols else "e")
        scroll_y = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        scroll_x = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        scroll_x.pack(side="bottom", fill="x")
        scroll_y.pack(side="right", fill="y")
        tree.pack(fill="both", expand=True)
        return tree

    # ---- actions ----------------------------------------------------------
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
        today, near_days = self.date_field.get(), self.near_field.get_int()
        problems = []
        if today is None:
            problems.append("Today: type a date like 15/01/2027")
        if near_days is None:
            problems.append("Near-expiry: whole number 0-730")
        if problems:
            self.show_error("   ".join(problems))
            return
        try:
            self.result = tool.analyse(self.inv_path.get(), self.sales_path.get(), today=today,
                                       near_days=near_days)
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
                                f"Today {self.result['today']:%d-%b-%Y} · near-expiry {self.result['near_days']} days   (edit the Excel, Ctrl+S, then Refresh / F5)")

    def show_results(self):
        r = self.result
        boxes = sum(s["Suggested Order Qty"] for s in r["reorder"])
        expired = sum(1 for b in r["expiry"] if b["Expiry Status"] == "Expired")
        near = sum(1 for b in r["expiry"] if b["Expiry Status"] == "Near expiry")
        warnings = sum(1 for i in r["issues"] if i["Severity"] == "Warning")
        self.summary.config(text=f"Items to order: {len(r['reorder'])}  ({tool.fmt_qty(boxes)} boxes)      "
                                 f"Expired batches: {expired}      Near-expiry batches: {near}      "
                                 f"Data issues to check: {warnings}")

        self.fill(self.tree_reorder, r["reorder"], ITEM_COLS)
        self.fill(self.tree_expiry, r["expiry"], EXPIRY_COLS, tag_col="Expiry Status")
        self.fill(self.tree_all, r["summary"], ALL_COLS)
        self.fill(self.tree_issues, r["issues"], ISSUE_COLS, tag_col="Severity")
        self.email.delete("1.0", "end")
        self.email.insert("1.0", r["email_body"])

    def fill(self, tree, rows, columns, tag_col=None):
        tree.delete(*tree.get_children())
        for row in rows:
            tags = (row[tag_col],) if tag_col else ()
            tree.insert("", "end", values=[show_value(row[c]) for c in columns], tags=tags)

    def copy_email(self):
        self.clipboard_clear()
        self.clipboard_append(self.email.get("1.0", "end"))
        messagebox.showinfo("Copied", "Email copied to clipboard.")

    def save_email(self):
        path = filedialog.asksaveasfilename(defaultextension=".txt", initialfile="email_draft.txt")
        if path:
            with open(path, "w", encoding="utf-8") as f:
                f.write(self.email.get("1.0", "end"))

    def save_report(self):
        if not self.result:
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                            initialfile=f"inventory_report_{self.result['today']:%Y%m%d}.xlsx")
        if path:
            try:
                tool.save_excel_report(self.result, path)
                messagebox.showinfo("Saved", f"Report saved to:\n{path}")
            except PermissionError:
                messagebox.showerror("Cannot save", "Close the file in Excel first, then try again.")


if __name__ == "__main__":
    App().mainloop()
