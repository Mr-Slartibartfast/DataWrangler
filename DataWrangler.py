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
        self.bind("<Escape>", lambda _e: self.destroy())

        self.grab_set()
        self.wait_window()

    def _on_ok(self):
        self.result = {name: var.get() for name, var in self._vars.items()}
        self.destroy()

class DataWranglerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Data Wrangler")
        self.geometry("1150x720")
        self.minsize(900, 560)

        self.original = None
        self.df = None
        self.action_buttons = []
        self._build_ui()

# -- Layout -------------------------------------------------------------------------

    def _build_ui(self):
        top = ttk.Frame(self, padding=8)
        top.pack(side="top", fill="x")
        ttk.Button(top, text="Open File...", command=self.open_file).pack(side="left")
        self.file_label = ttk.Label(top, text="No file loaded")
        self.file_label.pack(side="left", padx=12)

        self.status = ttk.Label(self, anchor="w", relief="sunken", padding=(6,12))
        self.status.pack(side="bottom", fill="x")

        sidebar = ttk.Frame(self, padding=(8, 0, 4, 8))
        sidebar.pack(side="left", fill="y")

        sections = [
            ("View", [
                ("Show data table", self.show_table),
                ("Summary statistics", self.summary),
                ]),
            ("Clean", [
                ("Drop rows with missing values", self.drop_missing),
                ("Fill missing values", self.fill_missing),
                ("Remove duplicate rows", self.remove_duplicates),
                ("Drop a column", self.drop_column),
                ("Rename a column", self.rename_column),
                ("Convert column type", self.convert_type),
                ]),
            ("Explore", [
                ("Filter rows", self.filter_rows),
                ("Sort rows", self.sort_rows),
                ("Group and aggregate", self.aggregate)
                ]),
            ("Visualize", [
                ("Create a chart", self.visualize),
                ]),
            ("File", [
                ("Save data...", self.save_data),
                ("Reset to original data", self.reset),
                ]),
            ]
        for heading, items in sections:
            ttk.Label(sidebar, text=heading, font=("Arial", 10, "bold")).pack(
                anchor="w", pady=(10,2))
            for label, method in items:
                btn = ttk.Button(sidebar, text=label, width=30,
                                 command=lambda m=method: self._run(m))
                btn.pack(fill="x", pady=1)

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
 
        # Output tab: text results such as summaries and aggregations
        self.output_tab = ttk.Frame(self.notebook)
        self.output = tk.Text(self.output_tab, wrap="none", font=("Courier", 10),
                              state="disabled")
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
        ttk.Label(self.chart_tab, text="Charts you create will appear here.").pack(pady=40)
 
    # -- helpers ------------------------------------------------------------
 
    def _set_actions_enabled(self, enabled):
        for btn in self.action_buttons:
            btn.state(["!disabled"] if enabled else ["disabled"])
 
    def _status(self, message):
        self.status.config(text=message)
 
    def _run(self, method):
        """Run an action and show any error in a popup instead of crashing."""
        try:
            method()
        except Exception as exc:
            messagebox.showerror("Something went wrong", str(exc), parent=self)
 
    def _require_data(self):
        if self.df is None:
            raise ValueError("Open a file first.")
 
    def _numeric_cols(self):
        cols = list(self.df.select_dtypes("number").columns)
        if not cols:
            raise ValueError("This data has no numeric columns for this operation.")
        return cols
 
    def _choose(self, title, label, options):
        """Show a single-choice popup and return the selected option, or None."""
        dialog = FormDialog(self, title, [choice_field("choice", label, options)])
        return dialog.result["choice"] if dialog.result else None
 
    def show_text(self, text):
        self.output.configure(state="normal")
        self.output.delete("1.0", "end")
        self.output.insert("1.0", text)
        self.output.configure(state="disabled")
        self.notebook.select(self.output_tab)
 
    def show_table(self):
        self._require_data()
        self.tree.delete(*self.tree.get_children())
        cols = list(self.df.columns)
        ids = [f"c{i}" for i in range(len(cols))]  # Treeview IDs must be simple strings
        self.tree.configure(columns=ids)
        for cid, name in zip(ids, cols):
            self.tree.heading(cid, text=name)
            self.tree.column(cid, width=130, minwidth=60, stretch=False, anchor="w")
 
        for _, row in self.df.head(MAX_TABLE_ROWS).iterrows():
            self.tree.insert("", "end", values=["" if pd.isna(v) else v for v in row])
 
        self.notebook.select(self.table_tab)
        note = f" (showing first {MAX_TABLE_ROWS})" if len(self.df) > MAX_TABLE_ROWS else ""
        self._status(f"{len(self.df)} rows x {len(cols)} columns{note}")
 
    def _show_chart(self, fig):
        for widget in self.chart_tab.winfo_children():
            widget.destroy()
        canvas = FigureCanvasTkAgg(fig, master=self.chart_tab)
        toolbar = NavigationToolbar2Tk(canvas, self.chart_tab)  # zoom, pan, save
        toolbar.update()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        canvas.draw()
        self.notebook.select(self.chart_tab)
 
    # -- file handling ------------------------------------------------------
 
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
                    sheet = self._choose("Choose a sheet",
                                         "This workbook has several sheets:", sheets)
                    if sheet is None:
                        return
                df = pd.read_excel(path, sheet_name=sheet)
        except Exception as exc:
            messagebox.showerror("Could not open file", str(exc), parent=self)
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
            filetypes=[("CSV file", "*.csv"), ("Excel file", "*.xlsx")],
            initialfile="cleaned_data.csv")
        if not path:
            return
        if path.lower().endswith(".xlsx"):
            self.df.to_excel(path, index=False)
        else:
            self.df.to_csv(path, index=False)
        self._status(f"Saved {len(self.df)} rows to {os.path.basename(path)}")
 
    def reset(self):
        self._require_data()
        self.df = self.original.copy()
        self.show_table()
 
    # -- view ---------------------------------------------------------------
 
    def summary(self):
        self._require_data()
        df = self.df
        info = pd.DataFrame({
            "dtype": df.dtypes.astype(str),
            "missing": df.isna().sum(),
            "missing %": (df.isna().mean() * 100).round(1),
        })
        parts = [
            f"Shape: {df.shape[0]} rows x {df.shape[1]} columns",
            "",
            "Column types and missing values:",
            info.to_string(),
        ]
        numeric = df.select_dtypes("number")
        if not numeric.empty:
            parts += ["", "Numeric summary:", numeric.describe().T.round(2).to_string()]
        self.show_text("\n".join(parts))
 
    # -- clean --------------------------------------------------------------
 
    def drop_missing(self):
        self._require_data()
        before = len(self.df)
        self.df = self.df.dropna()
        self.show_table()
        self._status(f"Removed {before - len(self.df)} rows with missing values.")
 
    def fill_missing(self):
        self._require_data()
        dialog = FormDialog(self, "Fill missing values", [
            choice_field("col", "Column", list(self.df.columns)),
            choice_field("method", "Fill with",
                         ["mean", "median", "zero", "custom text"]),
            text_field("text", "Custom text (if chosen)", "Unknown"),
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
                raise ValueError(f"'{col}' is not numeric, so mean/median can't be used.")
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
 
    def drop_column(self):
        self._require_data()
        col = self._choose("Drop a column", "Column to drop:", list(self.df.columns))
        if col is None:
            return
        self.df = self.df.drop(columns=[col])
        self.show_table()
        self._status(f"Dropped '{col}'.")
 
    def rename_column(self):
        self._require_data()
        dialog = FormDialog(self, "Rename a column", [
            choice_field("col", "Column", list(self.df.columns)),
            text_field("new", "New name", ""),
        ])
        if not dialog.result or not dialog.result["new"].strip():
            return
        old, new = dialog.result["col"], dialog.result["new"].strip()
        self.df = self.df.rename(columns={old: new})
        self.show_table()
        self._status(f"Renamed '{old}' to '{new}'.")
 
    def convert_type(self):
        self._require_data()
        dialog = FormDialog(self, "Convert column type", [
            choice_field("col", "Column", list(self.df.columns)),
            choice_field("target", "Convert to", ["numeric", "datetime", "text"]),
        ])
        if not dialog.result:
            return
        col, target = dialog.result["col"], dialog.result["target"]
        if target == "numeric":
            self.df[col] = pd.to_numeric(self.df[col], errors="coerce")
        elif target == "datetime":
            self.df[col] = pd.to_datetime(self.df[col], errors="coerce")
        else:
            self.df[col] = self.df[col].astype(str)
        self.show_table()
        self._status(f"Converted '{col}' to {target}. Unreadable values became blank.")
 
    # -- explore ------------------------------------------------------------
 
    def filter_rows(self):
        self._require_data()
        dialog = FormDialog(self, "Filter rows", [
            choice_field("col", "Column", list(self.df.columns)),
            choice_field("op", "Condition", list(COMPARISON_OPS) + ["contains"]),
            text_field("value", "Value", ""),
        ])
        if not dialog.result:
            return
        col, op = dialog.result["col"], dialog.result["op"]
        raw = dialog.result["value"].strip()
        if not raw:
            raise ValueError("Enter a value to compare against.")
 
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
 
    def sort_rows(self):
        self._require_data()
        dialog = FormDialog(self, "Sort rows", [
            choice_field("col", "Sort by", list(self.df.columns)),
            choice_field("order", "Order", ["Ascending", "Descending"]),
        ])
        if not dialog.result:
            return
        self.df = self.df.sort_values(by=dialog.result["col"],
                                      ascending=dialog.result["order"] == "Ascending")
        self.show_table()
 
    def aggregate(self):
        self._require_data()
        num = self._numeric_cols()
        dialog = FormDialog(self, "Group and aggregate", [
            choice_field("group", "Group by", list(self.df.columns)),
            choice_field("value", "Value to aggregate", num),
            choice_field("agg", "Calculation",
                         ["sum", "mean", "count", "min", "max", "median"]),
        ])
        if not dialog.result:
            return
        group, value, agg = (dialog.result[k] for k in ("group", "value", "agg"))
        result = self.df.groupby(group)[value].agg(agg).sort_values(ascending=False)
        self.show_text(f"{agg} of '{value}' by '{group}':\n\n{result.to_string()}")
 
    # -- visualize ----------------------------------------------------------
 
    def visualize(self):
        self._require_data()
        kind = self._choose("Chart type", "Choose a chart type:", [
            "Histogram", "Bar chart", "Line chart", "Scatter plot", "Box plot",
        ])
        if not kind:
            return
 
        all_cols = list(self.df.columns)
        num = self._numeric_cols()
 
        if kind == "Histogram":
            fields = [choice_field("col", "Numeric column", num),
                      text_field("bins", "Number of bins", "20"),
                      text_field("title", "Title (optional)")]
        elif kind == "Bar chart":
            fields = [choice_field("cat", "Category column", all_cols),
                      choice_field("val", "Numeric column to total", num),
                      text_field("title", "Title (optional)")]
        elif kind == "Line chart":
            fields = [choice_field("x", "X-axis (e.g. date or order)", all_cols),
                      choice_field("y", "Y-axis (numeric)", num),
                      text_field("title", "Title (optional)")]
        elif kind == "Scatter plot":
            fields = [choice_field("x", "X-axis (numeric)", num),
                      choice_field("y", "Y-axis (numeric)", num),
                      text_field("title", "Title (optional)")]
        else:  # Box plot
            fields = [choice_field("col", "Numeric column", num),
                      text_field("title", "Title (optional)")]
 
        dialog = FormDialog(self, kind, fields)
        if not dialog.result:
            return
        p = dialog.result
 
        fig = Figure(figsize=(9, 5.5), dpi=100)
        ax = fig.add_subplot(111)
 
        if kind == "Histogram":
            bins = int(p["bins"] or 20)
            self.df[p["col"]].dropna().plot(kind="hist", bins=bins, ax=ax, edgecolor="black")
            ax.set_xlabel(p["col"])
            default_title = f"Distribution of {p['col']}"
 
        elif kind == "Bar chart":
            totals = (self.df.groupby(p["cat"])[p["val"]].sum()
                      .sort_values(ascending=False).head(15))
            totals.plot(kind="bar", ax=ax)
            ax.set_xlabel(p["cat"])
            ax.set_ylabel(f"Total {p['val']}")
            default_title = f"Total {p['val']} by {p['cat']} (top 15)"
 
        elif kind == "Line chart":
            data = self.df[[p["x"], p["y"]]].dropna().sort_values(by=p["x"])
            ax.plot(data[p["x"]].astype(str), data[p["y"]], marker="o")
            ax.tick_params(axis="x", rotation=45)
            ax.set_xlabel(p["x"])
            ax.set_ylabel(p["y"])
            default_title = f"{p['y']} over {p['x']}"
 
        elif kind == "Scatter plot":
            data = self.df[[p["x"], p["y"]]].dropna()
            ax.scatter(data[p["x"]], data[p["y"]], alpha=0.7)
            ax.set_xlabel(p["x"])
            ax.set_ylabel(p["y"])
            default_title = f"{p['y']} vs {p['x']}"
 
        else:  # Box plot
            self.df[[p["col"]]].dropna().plot(kind="box", ax=ax)
            ax.set_ylabel(p["col"])
            default_title = f"Spread of {p['col']}"
 
        ax.set_title(p.get("title") or default_title)
        ax.grid(alpha=0.3)
        fig.tight_layout()
        self._show_chart(fig)
 
 
if __name__ == "__main__":
    DataWranglerApp().mainloop()