"""
Shared controls for the rule settings (used by app.py and expiry_app.py).

- Date box with  -30 / -1 / +1 / +30 day  buttons and Reset.
  Accepts 15/01/2027, 15-01-2027, 15.01.2027, 15-Jan-2027, 2027-01-15 ...
- Number boxes with up/down arrows.
- Any change re-calculates automatically (no need to press a button).
"""
import tkinter as tk
from datetime import datetime, timedelta
from tkinter import ttk

DATE_FORMATS = ["%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%y", "%d-%m-%y", "%d-%b-%Y", "%d %b %Y",
                "%d-%B-%Y", "%d %B %Y", "%Y-%m-%d"]


def parse_user_date(text):
    text = text.strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


class DateField(ttk.Frame):
    def __init__(self, parent, start_date, on_change):
        super().__init__(parent)
        self.default = start_date
        self.on_change = on_change
        self.var = tk.StringVar(value=start_date.strftime("%d/%m/%Y"))
        for text, days in (("−30", -30), ("−1", -1)):
            ttk.Button(self, text=text, width=4, command=lambda d=days: self.shift(d)).pack(side="left")
        entry = ttk.Entry(self, textvariable=self.var, width=12, justify="center")
        entry.pack(side="left", padx=3)
        entry.bind("<Return>", lambda e: self.on_change())
        entry.bind("<FocusOut>", lambda e: self.on_change())
        for text, days in (("+1", 1), ("+30", 30)):
            ttk.Button(self, text=text, width=4, command=lambda d=days: self.shift(d)).pack(side="left")
        ttk.Button(self, text="Reset", width=6, command=self.reset).pack(side="left", padx=(3, 0))

    def get(self):
        return parse_user_date(self.var.get())

    def shift(self, days):
        current = self.get() or self.default
        self.var.set((current + timedelta(days=days)).strftime("%d/%m/%Y"))
        self.on_change()

    def reset(self):
        self.var.set(self.default.strftime("%d/%m/%Y"))
        self.on_change()


class NumberField(ttk.Spinbox):
    def __init__(self, parent, value, low, high, step, on_change, width=5):
        self.var = tk.StringVar(value=str(value))
        super().__init__(parent, from_=low, to=high, increment=step, textvariable=self.var, width=width,
                         justify="center", command=on_change)
        self.low, self.high = low, high
        self.bind("<Return>", lambda e: on_change())
        self.bind("<FocusOut>", lambda e: on_change())

    def get_int(self):
        try:
            value = int(float(self.var.get().strip()))
        except ValueError:
            return None
        return value if self.low <= value <= self.high else None
