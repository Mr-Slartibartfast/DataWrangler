# Data Wrangler

Data Wrangler is a Python app for loading CSV and Excel files and exploring them without writing code. Open a file, then clean, filter, summarize, aggregate, chart, and save your data from a simple desktop interface. A terminal version is also included.

## Features

- **Open CSV and Excel files** (`.csv`, `.xlsx`, `.xlsm`, and `.xls`), including choosing a sheet from multi-sheet workbooks
- **View** the data in a scrollable table and see summary statistics and missing-value counts
- **Clean** the data by dropping or filling missing values, removing duplicates, dropping or renaming columns, and converting column types
- **Explore** the data by filtering rows, sorting, and grouping with sum, mean, count, min, max, or median
- **Visualize** with histograms, bar charts, line charts, scatter plots, and box plots, with zoom and save tools
- **Save** your work back to CSV or Excel, or reset to the original data at any time

## Requirements

- Python 3.9 or newer
- The libraries listed in `requirements.txt`:
  - pandas
  - openpyxl
  - matplotlib
- tkinter, which is included with Python on Windows and macOS

## Installation

1. Clone or download this repository:

   ```bash
   git clone https://github.com/your-username/data-wrangler.git
   cd data-wrangler
   ```

2. (Recommended) Create and activate a virtual environment:

   ```bash
   python -m venv venv
   # Windows
   venv\Scripts\activate
   # macOS / Linux
   source venv/bin/activate
   ```

3. Install the required libraries:

   ```bash
   pip install -r requirements.txt
   ```

   To open legacy `.xls` files, also install `xlrd`:

   ```bash
   pip install xlrd
   ```

On Linux, if the GUI fails to start with an error about `_tkinter`, install Tk support first. On Debian or Ubuntu:

```bash
sudo apt install python3-tk
```

## Usage

### Graphical interface (recommended)

```bash
python dataWrangler_gui.py
```

1. Click **Open file...** and select a CSV or Excel file.
2. Use the sidebar to choose an action. Most actions open a short popup to collect your choices.
3. Review results in the **Data** (table), **Output** (text results), and **Chart** tabs.
4. Click **Save data...** to export your work.

Buttons stay disabled until a file is loaded. Errors appear in a popup rather than closing the app.

### Terminal interface

```bash
python dataWrangler.py                # prompts for a file path
python dataWrangler.py sales.xlsx     # opens the file directly
```

Follow the numbered menu to perform the same operations. Charts are displayed and also saved as PNG files in a `plots/` folder.

## Notes

- The table view shows the first 1,000 rows for performance. Summaries, filters, and charts use the full dataset.
- The Chart tab shows the most recent chart. Use the toolbar's save button to keep an image.
- Operations work on a working copy, so your original file is never changed unless you save over it.

## Project structure

```
data-wrangler/
├── dataWrangler_gui.py   # Graphical interface (tkinter)
├── dataWrangler.py       # Terminal interface
├── requirements.txt      # Python dependencies
└── README.md
```

## License

Add your chosen license here (for example, MIT).
