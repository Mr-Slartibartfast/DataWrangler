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
import sys
import datetime
import pandas as pd
import matplotlib.pyplot as plt
import numpy as np