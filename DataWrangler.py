"""
Data Explorer
-------------
Load a csv or Excel file into pandas dataframe, then interactively 
preview, clean, filter, aggregate, visualize, and expore the data.

requirements: 
    - pandas
    - numpy
    - matplotlib

pip install -r requirements.txt

This will install the necessary dependencies for the Data Explorer.

Usage:
    python DataWrangler.py 
for a file path
    python DataWrangler.py <file_path>

# This will open the file directly
"""

import operator
import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from matplotlib.figure import Figure

from dataWrangler_gui import MAX_TABLE_ROWS

FILE_TYPES = [
    ("Spreadsheets", "*.csv *.xlsx *xlsm *.xls"),
    ("CSV files", "*.csv"),
    ("Excel Files", "*.xlsx *.xlsm *.xls"),
    ("All files", "*.*"),
    ]
COMPARISON_OPS = {
    "==": operator.eq,
    "!=": operator.ne,
    ">": operator.gt,
    "<": operator.lt,
    ">=": operator.ge,
    "<=": operator.le
    }
MAX_TABLE_ROWS = 1000 # keeps the table responsive for large files

# -------------------------------------------------------------------------------------------
# Form Dialog: a small reusable popup that collects several inputs at once
# -------------------------------------------------------------------------------------------

def choice_field(name, label, options):
    return {"name": name, "label": label, "type": "choice", "options": options}
def text_field(name, label, default=""):
    return {"name": name, "label": label, "type": "text", "default": default}

class FormDialog(tk.Toplevel):
    """Modal dialog. Access the answers in .result (a dict), or None if cancelled."""

    def __init__(self, parent, title, fields):
        super().__init__(parent)
        self.title(title)
        self.transient(parent)
        self.resizable(False, False)
        self.result = None
        self._vars = {}

        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)

        for row, field in enumerate(fields):
            ttk.Label(body, text=field["label"]).grid(
                row=row, column=0, sticky="w", padx=(0, 10), pady=4)
            var = tk.StringVar(value=field.get("default", ""))
            if field["type"] == "choice":
                widget = ttk.Combobox(body, textvariable=var, values=field["options"],
                                      state="readonly", width=34)
                if field["options"]:
                    var.set(field["options"][0])
            else:
                widget = ttk.Entry(body, textvariable=var, width=36)
            widget.grid(row=row, column=1, sticky="ew", pady=4)
            self._vars[field["name"]] = var

        buttons = ttk.Frame(body)
        buttons.grid(row=len(fields), column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(buttons, text='Cancel', command=self.destroy).pack(side="right", padx=4)
        ttk.Button(buttons, text="OK", command=self._on_ok).pack(side="right")

        self.bind("<Return>", lambda _e: self._on_ok())
