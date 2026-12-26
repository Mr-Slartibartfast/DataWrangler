"""
Data Wrangler GUI
-------------
A tkinter desktop app: pick a csv or Excel file,
view it in a table, then user the sidebar to clean,
filter, aggregate, visualize, and explore the data and save

Requirements (see requirements.txt):
pip install requirements.txt
   tkinter ships with Python on Windows and MacOS, but may need to be installed separately on some Linux distributions.

Run 
    python dataWrangler_gui.py
"""

from doctest import COMPARISON_FLAGS
import operator
import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pandas as pd
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from matplotlib.figure import Figure

FILE_TYPES = [
    ("Spreadsheets", "*.csv *.xlsx *.xls"),
    ("CSV files", "*.csv"),
    ("Excel files", "*.xlsx *.xls"),
    ("All files", "*.*"),
    ]
COMPARISON_OPS = {
    "==": operator.eq,
    "!=": operator.ne,
    "<": operator.lt,
    ">": operator.gt,
    "<=": operator.le,
    ">=": operator.ge
}
MAX_TABLE_ROWS = 1000  # Maximum number of rows to display in the table

#----------------------------------------------------------------------------------------------------------------------------------
# Form Dialog: a small reusable popup that collects several inputs at once
#----------------------------------------------------------------------------------------------------------------------------------

def choice_field(name, label, options):
    return {"name": name, "label": label, "type": "choice", "options": options}

def text_field(name, label, default=""):
    return {"name": name, "label": label, "type": "text", "default": default}

class FormDialog(tk.Toplevel):
    """ Model dialog. Access the answers in .result (a dict), or None if cancelled."""
    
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
            ttk.Label(body, text=field["label"]).grid(row=row, column=0, sticky="w",padx=(0,10), pady=4)
            var = tk.StringVar(value=field.get("default", ""))
            if field["type"] == "choice":
                widget = ttk.Combobox(body, textvariable=var, values=field["options"], state="readonly", width=34)
                if field["options"]:
                    var.set(field["options"][0])  # Set default to first option
            else: 
                 widget = ttk.Entry(body, textvariable=var, width=36)
            widget.grid(row=row, column=1, sticky="ew", pady=4)
            self._vars[field["name"]] = var

        buttons = ttk.Frame(body)
        buttons.grid(row=len(fields), column=0, columnspan=2, sticky="e" ,pady=(14,0))
        ttk.Button(buttons, text="Cancel", command=self.destroy).pack(side="right",padx=4)
        ttk.Button(buttons, text="OK", command=self._on_ok).pack(side="right",padx=4)
        self.bind("<Return>", lambda event: self._on_ok())
        self.bind("<Escape>", lambda event: self.destroy())
        self.grab_set()
        self.wait_window()

        def _on_ok(self):
            self.result = {name: var.get() for name, var in self._vars.items()}
            self.destroy()

# -----------------------------------------------------------------------------------------------------------------------------------
# Main Application 
# -----------------------------------------------------------------------------------------------------------------------------------

class DataWranglerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Data Wrangler GUI")
        self.geometry("1200x700")
        self.minsize(900, 600)
        self.original = None
        self.df = None
        self.action_buttons = []
        self.filtered_dataframe = None
        self.build_ui()
        self._set_actions_enabled(False)

    def _build_ui(self):
        top = ttk.Frame(self, padding=8)
        top.pack(side="top", fill="x")
        ttk.Button(top, text="Open File...", command=self._open_file).pack(side="left")
        self.file_label = ttk.Label(top, text="No File Loaded", anchor="w")
        self.file_label.pack(side="left", padx=12)
        self.status = ttk.Label(self, anchor="w", relief="sunken", padding=(6,2))
        self.status.pack(side="bottom", fill="x")
        sidebar = ttk.Frame(self, padding=(8, 0, 4, 8))
        sidebar.pack(side="left", fill="y")
        sections = [
            ("View", [
                ("Show data table", self.show_table),
                ("Summary statistics", self.summary),
                ]),
            ("Clean", [
                ("Drop missing values", self.drop_missing),
                ("Fill missing values", self.fill_missing),
                ("Remove Duplicates", self.remove_duplicates),
                ("Drop Columns", self.drop_columns),
                ("Rename columns", self.rename_columns),
                ("Change data types", self.change_data_types),
                ]),
            ("Explore", [
                ("Filter rows", self.filter_rows),
                ("Sort rows", self.sort_rows),
                ("Group by and aggregate", self.group_by_aggregate),
                ]),
            ("Visualize", [
                ("Plot histogram", self.plot_histogram),
                ("Plot scatter plot", self.plot_scatter),
                ("Plot line chart", self.plot_line_chart),
                ("Plot bar chart", self.plot_bar_chart),
                ("Create a chart", self.visualize),
                ]),
            ("File", [
                ("Open", self._open_file),
                ("Save", self._save_file),
                ("Exit", self.destroy),
                ("Reset to original", self.reset),
                ]),
            ]
        for heading, items in sections:
            ttk.Label(sidebar, text=heading, font=("Arial", 10, "bold")).pack(
                anchor="w", pady=(10, 2))
            for label, method in items:
                    btn = ttk.Button(sidebar, text=label, width=30,
                                 command=lambda m=method: self._run(m))
                    btn.pack(fill="x", pady=1)
                    self.action_buttons.append(btn)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(side="left", fill="both", expand=True, padx=(0,8), pady=8)

            # Data tab: a scrollable table
        self.table_tab = ttk.Frame(self.notebook)
        self.tree = ttk.Treeview(self.table_tab, show="headings")
        ysb = ttk.Scrollbar(self.table_tab, orient="vertical", command=self.tree.yview)
        xsb = ttk.Scrollbar(self.table_tab, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        self.table_tab.rowconfigure(0, weight=1)
        self.table_tab.columnconfigure(0, weight=1)
        self.notebook.add(self.table_tab, text="Data")

        # Output tab: for plots and summaries
        self.output_tab = ttk.Frame(self.notebook)
        self.output = tk.Text(self.output_tab, wrap="none", font=("Courier", 10), state="disabled")
        self.output.pack(fill="both", expand=True)
        self.notebook.add(self.output_tab, text="Output")
        out_y = ttk.Scrollbar(self.output_tab, orient="vertical", command=self.output.yview)
        out_x = ttk.Scrollbar(self.output_tab, orient="horizontal", command=self.output.xview)
        self.output.configure(yscrollcommand=out_y.set, xscrollcommand=out_x.set)
        self.output.grid(row=0, column=0, sticky="nsew")
        out_y.grid(row=0, column=1, sticky="ns")
        out_x.grid(row=1, column=0, sticky="ew")
        self.output_tab.rowconfigure(0, weight=1)
        self.output_tab.columnconfigure(0, weight=1)
        self.notebook.add(self.output_tab, text="Output")

        # Chart tab: charts are drawn here with a zoom/save toolbar

        self.chart_tab = ttk.Frame(self.notebook)
        self.notebook.add(self.chart_tab, text="Chart")
        ttk.Label(self.chart_tab, text="Charts will be displayed here.").pack(pady=40)

    # Helpers

    def _set_actions_enabled(self, enabled):
        for btn in self.action_buttons:
            btn.state(["!disabled"] if enabled else ["disabled"])

    def _status(self, message):
        self.status.config(text=message)

    def _run(self, method):
        try:
            method()
        except Exception as exc:
            messagebox.showerror("Something went wrong", str(exc), parent=self)

    def _require_data(self):
        if self.df is None:
            raise ValueError("No data loaded. Please open a CSV or Excel file first.")

    def _numeric_cols(self):
        cols = list(self.df.select_dtypes("number").columns)
        if not cols:
            raise ValueError("No numeric columns found in the data.")
        return cols

    def _choose(self, title, label, options):
        """ Show a single-choice popup and return the selected option """
        dialog = FormDialog(self, title, [choice_field("choice", label, options)])
        return dialog.result["choice"] if dialog.result else None

    def show_text(self, text):
        self.output.config(state="normal")
        self.output.delete("1.0", "end")
        self.output.insert("1.0", text)
        self.output.config(state="disabled")
        self.notebook.select(self.output_tab)

    def show_tables(self, tables):
        self._require_data()
        self.tree.delete(*self.tree.get_children())
        cols = list(self.df.columns)
        ids = [f"c{i}" for i in range(len(cols))]
        self.tree.configure(columns=ids)
        for cid, name in zip(ids, cols):
            self.tree.heading(cid, text=name)
            self.tree.column(cid, width=130, minwidth=60, stretch=False, anchor="w")
        for _, row in self.df.head(MAX_TABLE_ROWS).iterrows():
            self.tree.insert("", "end", values=["" if pd.isna(v) else v for v in row])
        self.notebook.select(self.table_tab)
        note = f" (showing first {MAX_TABLE_ROWS} rows)" if len(self.df) > MAX_TABLE_ROWS else ""
        self.status(f"{len(self.df)} rows, {len(self.df.columns)} columns{note}")

    def _show_chart(self, fig):
        for widget in self.chart_tab.winfo_children():
            widget.destroy()
        canvas = FigureCanvasTkAgg(fig, master=self.chart_tab)
        toolbar = NavigationToolbar2Tk(canvas, self.chart_tab) # zoom, pan, save
        toolbar.update()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        canvas.draw()
        self.notebook.select(self.chart_tab)

    # File handling

    def open_file(self):
        path = filedialog.askopenfilename(parent=self, filetypes=FILE_TYPES)
        if not path:
            return
        try:
            ext = os.path.splitext(path)[1].lower()
            if ext == ".csv":
                df = pd.read_csv(path)
            else:
                sheet = 0
                sheets = pd.ExcelFile(path).sheet_names
                if len(sheets) > 1:
                    sheet = self._choose("Choose Sheet", "Select a sheet to load:", sheets)
                    if sheet is None:
                        return
                df = pd.read_excel(path, sheet_name=sheet)
        except Exception as exc:
            messagebox.showerror("Error loading file", str(exc), parent=self)
            return
        df.columns = [str(c) for c in df.columns]
        self.original = df.copy()
        self.df = df.copy()
        self.file_label.config(text=os.path.basename(path))
        self._set_actions_enabled(True)
        self.show_table()

    def save_data(self):
        self._require_data()
        path = filedialog.asksaveasfilename(
            parent=self, defaultextension=".csv",
            filetypes=[("CSV Files", "*.csv"), ("Excel Files", "*.xlsx")],
            initialfile="cleaned_data.csv")
        if not path:
            return
        if path.lower().endswith(".xlsx"):
            self.df.to_excel(path, index=False)
        else:
            self.df.to_csv(path, index=False)
        self._status(f"Saved {len(self.df)} rows, {len(self.df.columns)} columns to {os.path.basename(path)}")

    def reset(self):
        self._require_data()
        self.df = self.original.copy()
        self.show_table()

    # view

    def summary(self):
        self._require_data()
        df = self.df
        info = pd.DataFrame({
            "dtype": df.dtypes.astype(str),
            "missing": df.isna().sum(),
            "missing %": (df.isna().mean() * 100).round(1),
        })
        parts = [
            f"Shape: {df.shape[0]} rows, {df.shape[1]} columns",
            "",
            "Column types and missing values:",
            info.to_string(),
        ]
        numeric = df.select_dtypes("number")
        if not numeric.empty:
            parts += ["", "Numeric summary:",
            numeric.describe().T.round(2).to_string()]
        self.show_text("\n".join(parts))

    # clean

    def drop_missing(self):
        self._require_data()
        before = len(self.df)
        self.df = self.df.dropna()
        self.show_table()
        self._status(f"Removed {before - len(self.df)} rows with missing values.")

    def fill_missing(self):
        self._require_data()
        dialog = FormDialog(self, "Fill Missing Values", [
            choice_field("col", "Column", list(self.df.columns)),
            choice_field("method", "Fill with", ["mean", "median", "zero", "custom text"]),
            text_field("text", "Custom text (if chosen)","Unknown"),
            ])
        if not dialog.result:
            return
        col = dialog.result["col"]
        method = dialog.result["method"]
        if method == "custom text":
            value = dialog.result["text"]
        elif method == "zero":
            value = 0
        else:
            if not pd.api.types.is_numeric_dtype(self.df[col]):
                raise ValueError(f"Column '{col}' is not numeric, so mean/median can't be used.")
            value = self.df[col].mean() if method == "mean" else self.df[col].median()
        self.df[col] = self.df[col].fillna(value)
        self.show_table()
        self._status(f"Filled missing values in '{col}'.")

        def remove_duplicates(self):
            self._require_data()
            before = len(self.df)
            self.df = self.df.drop_duplicates()
            self.show_table()
            self._status(f"Removed {before - len(self.df)} duplicate rows.")

        def drop_columns(self):
            self._require_data()
            col = self._choose("Drop Column", "Select a column to drop:", list(self.df.columns))
            if col is None:
                return
            self.df = self.df.drop(columns=[col])
            self.show_table()
            self._status(f"Dropped column '{col}'.")

        def rename_columns(self):
            self._require_data()
            dialog = FormDialog(self, "Rename Columns", [
                choice_field("col", "Column to rename", list(self.df.columns)),
                text_field("new", "New name",""),
            ])
            if not dialog.result or not dialog.result["new"].strip():
                return
            old, new = dialog.result["col"], dialog.result["new"].strip()
            self.df = self.df.rename(columns={old: new})
            self.show_table()
            self._status(f"Renamed column '{old}' to '{new}'.")

        def change_data_types(self):
            self.require_data()
            dialog = FormDialog(self, "Change Data Types", [
                choice_field("col", "Column", list(self.df.columns)),
                choice_field("dtype", "New data type", ["int", "float", "str", "datetime"]),
            ])
            if not dialog.result:
                return
            col, dtype = dialog.result["col"], dialog.result["dtype"]
            if dtype == "datetime":
                self.df[col] = pd.to_datetime(self.df[col], errors="coerce")
            elif dtype == "numeric":
                self.df[col] = pd.to_numeric(self.df[col], errors="coerce")
            else:
                self.df[col] = self.df[col].astype(str)
            self.show_table()
            self._status(f"Coverted '{col}' to {dtype}. Unreadable values became blank")

        # explore

        def filter_rows(self):
            self._require_data()
            dialog = FormDialog(self, "Filter rows",[
                choice_field("col","Column", list(self.df.columns)),
                choice_field("op", "Condition", list(COMPARISON_OPS) + ["contains"]),
                text_field("value", "Value", ""),
                ])
            if not dialog.result:
                return
            col, op = dialog.result["col"], dialog.result["op"]
            raw = dialog.result["value"].strip()
            if not raw:
                raise ValueError("Enter a value to compare against")

            if op == "contains":
                mask = self.df[col].astype(str).str.contains(raw, case=False, na=False, regex=False)
            else:
                value = raw
                if pd.api.types.is_numeric_dtype(self.df[col]):
                    value = pd.to_numeric(raw)  # raises a clear error if not a number
                mask = COMPARISON_OPS[op](self.df[col], value)
 
            self.df = self.df[mask]
            self.show_table()
            self._status(f"{len(self.df)} rows match. Use 'Reset to original data' to restore all rows.")

