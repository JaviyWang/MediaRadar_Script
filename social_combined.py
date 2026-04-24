import pandas as pd
import shutil
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── CONFIG ────────────────────────────────────────────────────────────────────
INPUT_FILE  = '80_Acres_Farms_10_25-2_26_Snapchat-TikTok-Podcast_Competitive_4_10_26.xlsx'
OUTPUT_FILE = '80_Acres_Farms_Social_Combined.xlsx'
# ─────────────────────────────────────────────────────────────────────────────

MONTH_MAP = {
    'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6,
    'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12
}


def parse_month_from_sheet(sheet_name):
    """Convert tab name like 'Social Nov 25' → '11/1/2025'."""
    parts = sheet_name.lower().split()
    for i, p in enumerate(parts):
        if p in MONTH_MAP:
            month = MONTH_MAP[p]
            year_str = parts[i + 1] if i + 1 < len(parts) else None
            if year_str:
                year = int(year_str)
                if year < 100:
                    year += 2000
                return f"{month}/1/{year}"
    return None


def get_col_index(header_row, col_name):
    """Find a column's index by name (case-insensitive)."""
    for i, val in enumerate(header_row):
        if isinstance(val, str) and val.strip().lower() == col_name.strip().lower():
            return i
    return None


def extract_rows(src):
    xl = pd.ExcelFile(src)
    all_rows = []

    for sheet_name in xl.sheet_names:
        month_val = parse_month_from_sheet(sheet_name)
        df = pd.read_excel(src, sheet_name=sheet_name, header=None)

        # Find the header row by looking for 'Parent'
        header_row_idx = None
        for i, row in df.iterrows():
            if 'Parent' in row.values:
                header_row_idx = i
                break
        if header_row_idx is None:
            print(f"WARNING: Could not find header row in '{sheet_name}', skipping.")
            continue

        headers = df.iloc[header_row_idx].tolist()

        # Locate columns by name (not position)
        parent_col  = get_col_index(headers, 'Parent')
        pl_col      = get_col_index(headers, 'Product Line')
        dc_col      = get_col_index(headers, 'Detailed Category')
        snap_col    = get_col_index(headers, 'Snapchat')
        tiktok_col  = get_col_index(headers, 'TikTok')
        podcast_col = get_col_index(headers, 'Podcast')

        # Data starts 2 rows after header (skip the Totals row)
        for i in range(header_row_idx + 2, len(df)):
            row = df.iloc[i]
            parent = row.iloc[parent_col] if parent_col is not None else None

            # Stop at blank rows
            if pd.isna(parent) or str(parent).strip() == '':
                continue

            def safe(col):
                val = row.iloc[col] if col is not None else None
                return 0 if pd.isna(val) else val

            all_rows.append({
                'Month':             month_val,
                'Parent':            parent,
                'Product Line':      row.iloc[pl_col]  if pl_col  is not None else None,
                'Detailed Category': row.iloc[dc_col]  if dc_col  is not None else None,
                'Snapchat':          safe(snap_col),
                'TikTok':            safe(tiktok_col),
                'Podcast':           safe(podcast_col),
            })

    return all_rows


def write_combined_tab(dst, all_rows):
    wb = load_workbook(dst)

    if 'Social Combined' in wb.sheetnames:
        del wb['Social Combined']

    ws = wb.create_sheet('Social Combined', 0)

    # Styles
    header_font = Font(name='Arial', bold=True, color='FFFFFF', size=11)
    header_fill = PatternFill('solid', start_color='1F4E79')
    data_font   = Font(name='Arial', size=10)
    alt_fill    = PatternFill('solid', start_color='D6E4F0')
    center      = Alignment(horizontal='center', vertical='center')
    left        = Alignment(horizontal='left',   vertical='center')
    thin_border = Border(bottom=Side(style='thin', color='BFBFBF'))

    columns    = ['Month', 'Parent', 'Product Line', 'Detailed Category', 'Snapchat', 'TikTok', 'Podcast']
    col_widths = [14,       38,       35,              30,                  14,         14,        14]

    # Header row
    for col_idx, (col_name, width) in enumerate(zip(columns, col_widths), 1):
        cell            = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font       = header_font
        cell.fill       = header_fill
        cell.alignment  = center
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[1].height = 22

    # Data rows
    for row_idx, row_data in enumerate(all_rows, 2):
        fill = alt_fill if row_idx % 2 == 0 else None
        for col_idx, col_name in enumerate(columns, 1):
            val            = row_data[col_name]
            cell           = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font      = data_font
            cell.border    = thin_border
            if fill:
                cell.fill  = fill
            if col_name in ('Month', 'Snapchat', 'TikTok', 'Podcast'):
                cell.alignment = center
            else:
                cell.alignment = left
            if col_name in ('Snapchat', 'TikTok', 'Podcast'):
                cell.number_format = '$#,##0;($#,##0);-'

    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}1"

    wb.save(dst)
    print(f"✓ Social Combined tab written — {len(all_rows)} rows across {len(set(r['Month'] for r in all_rows))} months.")


if __name__ == '__main__':
    shutil.copy(INPUT_FILE, OUTPUT_FILE)
    rows = extract_rows(INPUT_FILE)
    write_combined_tab(OUTPUT_FILE, rows)
