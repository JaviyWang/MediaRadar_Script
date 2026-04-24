import pandas as pd
import shutil
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FILES = [
    {
        'input':  '80_Acres_Farms_Social__FB___IG__2025-2026_Competitive_4_10_26.xlsx',
        'output': '80_Acres_Farms_Social_FB_IG_Transposed.xlsx',
        'id_cols': ['PARENT', 'ADVERTISER', 'BRAND', 'PRODUCT', 'MEDIA', 'MARKET', 'PROPERTY'],
    },
    {
        'input':  '80_Acres_Farms_2025-2026_4_10_26.xlsx',
        'output': '80_Acres_Farms_2025-2026_Transposed.xlsx',
        'id_cols': ['PARENT', 'ADVERTISER', 'BRAND', 'PRODUCT', 'MEDIA', 'MARKET'],
    },
]


def process_file(cfg):
    src = cfg['input']
    dst = cfg['output']
    id_cols = cfg['id_cols']

    xl = pd.ExcelFile(src)
    df_raw = pd.read_excel(xl, sheet_name='Report', header=None)

    # Find header row (contains 'PARENT')
    header_idx = None
    for i, row in df_raw.iterrows():
        if 'PARENT' in row.values:
            header_idx = i
            break
    if header_idx is None:
        raise ValueError(f"Could not find header row in {src}")

    df = pd.read_excel(src, sheet_name='Report', header=header_idx)

    # Strip column name whitespace
    df.columns = [str(c).strip() for c in df.columns]

    # Drop TOTAL $ column and any fully-empty rows
    df = df.drop(columns=[c for c in df.columns if 'TOTAL' in c.upper()], errors='ignore')
    df = df.dropna(subset=['PARENT'])
    df = df[df['PARENT'].astype(str).str.strip() != '']
    df = df[df['PARENT'].astype(str).str.strip().str.upper() != 'GRAND TOTAL']

    # Identify month columns (everything not in id_cols)
    month_cols = [c for c in df.columns if c not in id_cols]

    # Clean up month column names: "Jan 2025  $" → "1/1/2025"
    def fmt_month(col):
        clean = col.replace('$', '').strip()
        try:
            dt = pd.to_datetime(clean, format='mixed')
            return f"{dt.month}/1/{dt.year}"
        except Exception:
            return clean

    rename_map = {c: fmt_month(c) for c in month_cols}
    df = df.rename(columns=rename_map)
    month_cols_clean = list(rename_map.values())

    # Melt / unpivot
    df_melted = df.melt(
        id_vars=id_cols,
        value_vars=month_cols_clean,
        var_name='Month',
        value_name='Spend ($)',
    )

    # Drop rows where spend is 0 or NaN
    df_melted = df_melted[df_melted['Spend ($)'].notna()]
    df_melted = df_melted[df_melted['Spend ($)'] != 0]

    # Parse Month into a proper date for sorting
    df_melted['_month_dt'] = pd.to_datetime(df_melted['Month'], format='%m/%d/%Y')
    df_melted = df_melted.sort_values(id_cols + ['_month_dt']).drop(columns=['_month_dt'])
    df_melted = df_melted.reset_index(drop=True)

    # Write to Excel with formatting
    shutil.copy(src, dst)
    wb = load_workbook(dst)

    if 'Transposed' in wb.sheetnames:
        del wb['Transposed']
    ws = wb.create_sheet('Transposed', 0)

    header_font = Font(name='Arial', bold=True, color='FFFFFF', size=11)
    header_fill = PatternFill('solid', start_color='1F4E79')
    data_font   = Font(name='Arial', size=10)
    alt_fill    = PatternFill('solid', start_color='D6E4F0')
    center      = Alignment(horizontal='center', vertical='center')
    left        = Alignment(horizontal='left',   vertical='center')
    thin_border = Border(bottom=Side(style='thin', color='BFBFBF'))

    output_cols = id_cols + ['Month', 'Spend ($)']
    col_widths  = {
        'PARENT': 30, 'ADVERTISER': 30, 'BRAND': 30, 'PRODUCT': 35,
        'MEDIA': 16, 'MARKET': 20, 'PROPERTY': 18,
        'Month': 14, 'Spend ($)': 16,
    }

    for col_idx, col_name in enumerate(output_cols, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font      = header_font
        cell.fill      = header_fill
        cell.alignment = center
        ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(col_name, 18)
    ws.row_dimensions[1].height = 22

    for row_idx, (_, row) in enumerate(df_melted.iterrows(), 2):
        fill = alt_fill if row_idx % 2 == 0 else None
        for col_idx, col_name in enumerate(output_cols, 1):
            val  = row[col_name]
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font   = data_font
            cell.border = thin_border
            if fill:
                cell.fill = fill
            if col_name in ('Month', 'Spend ($)'):
                cell.alignment = center
            else:
                cell.alignment = left
            if col_name == 'Spend ($)':
                cell.number_format = '$#,##0.00;($#,##0.00);-'

    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f"A1:{get_column_letter(len(output_cols))}1"

    wb.save(dst)
    print(f"✓ {dst}  →  {len(df_melted)} rows  |  {df_melted['Month'].nunique()} months")


if __name__ == '__main__':
    for cfg in FILES:
        process_file(cfg)
