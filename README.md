# MediaRadar Script — Social Competitive Reporting Tools

Python scripts for transforming raw competitive spend data into clean, analysis-ready Excel files. Built for social media analytics teams working with MediaRadar exports.

---

## Scripts

### `social_combined.py`
Consolidates a multi-tab monthly Excel file (one tab per month) into a single **Social Combined** master tab, stacking all months vertically for easy filtering and analysis.

**Input**
Any `.xlsx` file with monthly tabs named in the format `Social [Month] [YY]` (e.g. `Social Oct 25`, `Social Jan 26`). Each tab must contain a header row with the following columns (order doesn't matter):

| Column | Description |
|---|---|
| `Parent` | Parent company name |
| `Product Line` | Product line |
| `Detailed Category` | Detailed category |
| `Snapchat` | Snapchat spend ($) |
| `TikTok` | TikTok spend ($) |
| `Podcast` | Podcast spend ($) |

**Output**
A new file with all original tabs preserved, plus a new **Social Combined** tab prepended as the first sheet, containing:

| Column | Description |
|---|---|
| `Month` | Formatted as `M/1/YYYY` (e.g. `10/1/2025`) |
| `Parent` | Parent company |
| `Product Line` | Product line |
| `Detailed Category` | Detailed category |
| `Snapchat` | Snapchat spend — currency formatted |
| `TikTok` | TikTok spend — currency formatted |
| `Podcast` | Podcast spend — currency formatted |

**Formatting applied:** Frozen header row · Alternating row shading · Auto-filter · Currency formatting · Auto-sized columns

---

### `transpose_competitive.py`
Unpivots wide-format competitive spend data (months as columns) into a long/tidy format — one row per brand per month — ready for Datorama, Tableau, or any BI tool.

**Input**
Any `.xlsx` file with a `Report` sheet where months are spread across columns (e.g. `Jan 2025 $`, `Feb 2025 $`). The script automatically finds the header row by looking for `PARENT`.

Configure files to process at the top of the script:

```python
FILES = [
    {
        'input':   'your_input_file.xlsx',
        'output':  'your_output_file_Transposed.xlsx',
        'id_cols': ['PARENT', 'ADVERTISER', 'BRAND', 'PRODUCT', 'MEDIA', 'MARKET', 'PROPERTY'],
    },
]
```

The `id_cols` list defines which columns are identifiers (everything else is treated as a month/spend column). Adjust this to match your file's structure — `PROPERTY` is optional and can be removed if not present.

**Output**
A new file with the original sheets preserved, plus a **Transposed** tab prepended as the first sheet:

| Column | Description |
|---|---|
| `PARENT` | Parent company |
| `ADVERTISER` | Advertiser |
| `BRAND` | Brand |
| `PRODUCT` | Product |
| `MEDIA` | Media type |
| `MARKET` | Market |
| `PROPERTY` | Property (if applicable) |
| `Month` | Formatted as `M/1/YYYY` |
| `Spend ($)` | Spend value — currency formatted |

Rows with $0 or blank spend are automatically dropped. Output is sorted by brand then chronologically by month.

**Formatting applied:** Frozen header row · Alternating row shading · Auto-filter · Currency formatting · Auto-sized columns

---

## Requirements

```bash
pip install pandas openpyxl
```

---

## Running Locally

```bash
# Social Combined
python social_combined.py

# Transpose
python transpose_competitive.py
```

Update the `INPUT_FILE` / `OUTPUT_FILE` variables in `social_combined.py`, or the `FILES` list in `transpose_competitive.py`, to point to your files before running.

---

## Running via Google Colab (No Python Required)

For non-technical users, both scripts can be run entirely in the browser using Google Colab — no installation needed.

**3-cell setup:**

**Cell 1 — Upload files**
```python
from google.colab import files
uploaded = files.upload()
```

**Cell 2 — Run script**
```python
import os

# ⚠️ Update this to match the exact name of your uploaded data file
old_filename = 'Your_File_Name_Here.xlsx'
new_filename  = 'Your_File_Name_Here_clean.xlsx'

if os.path.exists(old_filename):
    os.rename(old_filename, new_filename)
    print(f'Renamed to {new_filename}')
else:
    print(f'Error: {old_filename} not found.')

exec(open('social_combined.py').read())   # or transpose_competitive.py
```

**Cell 3 — Download output**
```python
files.download('Output_File_Name.xlsx')
```

Upload both your `.xlsx` data file and the `.py` script when the file picker appears in Cell 1.

---

## Notes

- Column detection is name-based, not position-based — minor layout changes in the source file won't break the scripts
- The `social_combined.py` script skips tabs it can't parse (e.g. summary or cover sheets) and logs a warning
- Both scripts preserve all original sheets in the output file
