import pandas as pd
import os
from datetime import datetime

# ============================================================================
# CONFIGURATION - Modify these paths for future comparisons
# ============================================================================

# File 1: Inventory Products (typically the source/bill data)
FILE1_PATH = os.path.join(os.path.dirname(__file__), 'spreadsheet', 'OdooProducts.csv')
FILE1_NAME = 'Odoo Products'
FILE1_DATE_COL = 'Date'
FILE1_DELIVERY_COL = 'Delivery Date'
FILE1_QUANTITY_COL = 'Quantity'
FILE1_VALUE_COL = 'Debit'
FILE1_PRODUCT_COL = 'Label'

# File 2: Factory Products (filter by purchaseId only)
FILE2_PATH = os.path.join(os.path.dirname(__file__), 'spreadsheet', 'FactoryProducts.csv')
FILE2_NAME = 'Factory Products'
FILE2_DATE_COL = 'time'
FILE2_QUANTITY_COL = 'quantity'
FILE2_VALUE_COL = 'value'
FILE2_PRODUCT_COL = 'product'
FILE2_PURCHASE_COL = 'purchaseId'  # Filter by this column

# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def extract_category(label):
    """Extract product category from label"""
    if pd.isna(label):
        return 'Unknown'
    first_part = str(label).split('\n')[0]
    if ']' in first_part:
        category = first_part.split(']', 1)[1].strip()
        return category
    return first_part.strip()

def format_worksheet(ws, header_rows=1):
    """Apply formatting to worksheet"""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF', size=11)
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    number_alignment = Alignment(horizontal='right', vertical='center')
    
    # Format headers
    for row in range(1, header_rows + 1):
        for cell in ws[row]:
            if cell.value:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center_alignment
                cell.border = border
    
    # Format data cells
    for row in ws.iter_rows(min_row=header_rows + 1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.border = border
            if cell.column == 1:
                cell.alignment = Alignment(horizontal='left', vertical='center')
            else:
                cell.alignment = number_alignment
    
    # Adjust column widths
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Freeze header row
    ws.freeze_panes = f'A{header_rows + 1}'

# ============================================================================
# PROCESS FILE 1: Inventory Products
# ============================================================================

print("\n" + "="*80)
print("PROCESSING FILE 1: Inventory Products")
print("="*80 + "\n")

df1 = pd.read_csv(FILE1_PATH)
df1[FILE1_DATE_COL] = pd.to_datetime(df1[FILE1_DATE_COL])
df1[FILE1_DELIVERY_COL] = pd.to_datetime(df1[FILE1_DELIVERY_COL], errors='coerce')
df1[FILE1_DELIVERY_COL].fillna(df1[FILE1_DATE_COL], inplace=True)

df1['Category'] = df1[FILE1_PRODUCT_COL].apply(extract_category)
df1['Bill Month'] = df1[FILE1_DATE_COL].dt.to_period('M')
df1['Delivery Month'] = df1[FILE1_DELIVERY_COL].dt.to_period('M')
df1['Date Mismatch'] = df1['Bill Month'] != df1['Delivery Month']

print(f"Total records: {len(df1)}")
print(f"Date range: {df1[FILE1_DATE_COL].min()} to {df1[FILE1_DATE_COL].max()}")
print(f"Months: {sorted(df1['Bill Month'].unique())}")

# Create summary for File 1
file1_monthly = df1.groupby('Bill Month').agg({
    FILE1_QUANTITY_COL: 'sum',
    FILE1_VALUE_COL: 'sum',
    'Number': 'count'
}).reset_index()
file1_monthly.columns = ['Month', 'Total Quantity', 'Total Value', 'Count']
file1_monthly['Total Quantity'] = file1_monthly['Total Quantity'].round(2)
file1_monthly['Total Value'] = file1_monthly['Total Value'].round(2)

print("\nFile 1 Monthly Summary:")
print(file1_monthly.to_string(index=False))

# ============================================================================
# PROCESS FILE 2: Factory Products
# ============================================================================

print("\n" + "="*80)
print("PROCESSING FILE 2: Factory Products")
print("="*80 + "\n")

# Try different encodings
encodings = ['utf-8', 'latin-1', 'iso-8859-1', 'cp1252']
df2 = None
for encoding in encodings:
    try:
        df2 = pd.read_csv(FILE2_PATH, encoding=encoding)
        print(f"Successfully read file with {encoding} encoding")
        break
    except:
        continue

if df2 is None:
    print(f"ERROR: Could not read {FILE2_PATH} with any encoding")
    exit(1)

# Filter only purchase records
purchase_records = df2[df2[FILE2_PURCHASE_COL].notna() & (df2[FILE2_PURCHASE_COL] != '')]
print(f"Total records in file: {len(df2)}")
print(f"Purchase records (purchaseId not empty): {len(purchase_records)}")

df2_filtered = purchase_records.copy()
df2_filtered[FILE2_DATE_COL] = pd.to_datetime(df2_filtered[FILE2_DATE_COL])
df2_filtered['Delivery Month'] = df2_filtered[FILE2_DATE_COL].dt.to_period('M')

print(f"Date range: {df2_filtered[FILE2_DATE_COL].min()} to {df2_filtered[FILE2_DATE_COL].max()}")
print(f"Months: {sorted(df2_filtered['Delivery Month'].unique())}")

# Create summary for File 2
file2_monthly = df2_filtered.groupby('Delivery Month').agg({
    FILE2_QUANTITY_COL: 'sum',
    FILE2_VALUE_COL: 'sum',
    FILE2_PURCHASE_COL: 'count'
}).reset_index()
file2_monthly.columns = ['Month', 'Total Quantity', 'Total Value', 'Count']
file2_monthly['Total Quantity'] = file2_monthly['Total Quantity'].round(2)
file2_monthly['Total Value'] = file2_monthly['Total Value'].round(2)

print("\nFile 2 Monthly Summary (Purchase Records Only):")
print(file2_monthly.to_string(index=False))

# ============================================================================
# COMPARISON ANALYSIS
# ============================================================================

print("\n" + "="*80)
print("COMPARISON ANALYSIS")
print("="*80 + "\n")

# Prepare comparison dataframe
file1_comp = file1_monthly.copy()
file1_comp.columns = ['Month', 'File1 Qty', 'File1 Value', 'File1 Count']

file2_comp = file2_monthly.copy()
file2_comp.columns = ['Month', 'File2 Qty', 'File2 Value', 'File2 Count']

comparison = pd.merge(file1_comp, file2_comp, on='Month', how='outer')
comparison = comparison.sort_values('Month')

# Calculate differences
comparison['Qty Diff'] = comparison['File1 Qty'] - comparison['File2 Qty']
comparison['Value Diff'] = comparison['File1 Value'] - comparison['File2 Value']

# Fill NaN with 0 for easier reading
comparison = comparison.fillna(0)

print("Month-by-Month Comparison:")
print(comparison.to_string(index=False))

# Calculate totals
print("\n" + "-"*80)
print("TOTALS:")
print("-"*80)
print(f"File 1 - Total Quantity: {file1_monthly['Total Quantity'].sum():.2f}")
print(f"File 2 - Total Quantity: {file2_monthly['Total Quantity'].sum():.2f}")
print(f"Difference: {file1_monthly['Total Quantity'].sum() - file2_monthly['Total Quantity'].sum():.2f}")

print(f"\nFile 1 - Total Value: {file1_monthly['Total Value'].sum():.2f}")
print(f"File 2 - Total Value: {file2_monthly['Total Value'].sum():.2f}")
print(f"Difference: {file1_monthly['Total Value'].sum() - file2_monthly['Total Value'].sum():.2f}")

# ============================================================================
# EXPORT TO EXCEL
# ============================================================================

excel_file = os.path.join(os.path.dirname(__file__), 'spreadsheet', 'comparison_summary.xlsx')
writer = pd.ExcelWriter(excel_file, engine='openpyxl')

# Write sheets
file1_monthly.to_excel(writer, sheet_name='File1 Summary', index=False)
file2_monthly.to_excel(writer, sheet_name='File2 Summary', index=False)
comparison.to_excel(writer, sheet_name='Comparison', index=False)

# Write detailed monthly breakdowns
for month in sorted(df1['Bill Month'].unique()):
    month_data = df1[df1['Bill Month'] == month].copy()
    month_summary = month_data.groupby('Category').agg({
        FILE1_QUANTITY_COL: 'sum',
        FILE1_VALUE_COL: 'sum',
        'Number': 'count'
    }).reset_index()
    month_summary.columns = ['Category', 'Quantity', 'Value', 'Count']
    month_summary['Quantity'] = month_summary['Quantity'].round(2)
    month_summary['Value'] = month_summary['Value'].round(2)
    month_summary = month_summary.sort_values('Value', ascending=False)
    
    sheet_name = f"F1_{str(month).replace('-', '_')}"
    month_summary.to_excel(writer, sheet_name=sheet_name, index=False)

for month in sorted(df2_filtered['Delivery Month'].unique()):
    month_data = df2_filtered[df2_filtered['Delivery Month'] == month].copy()
    month_summary = month_data.groupby(FILE2_PRODUCT_COL).agg({
        FILE2_QUANTITY_COL: 'sum',
        FILE2_VALUE_COL: 'sum',
        FILE2_PURCHASE_COL: 'count'
    }).reset_index()
    month_summary.columns = ['Product', 'Quantity', 'Value', 'Count']
    month_summary['Quantity'] = month_summary['Quantity'].round(2)
    month_summary['Value'] = month_summary['Value'].round(2)
    month_summary = month_summary.sort_values('Value', ascending=False)
    
    sheet_name = f"F2_{str(month).replace('-', '_')}"
    month_summary.to_excel(writer, sheet_name=sheet_name, index=False)

# Format all sheets
for sheet_name in writer.sheets:
    ws = writer.sheets[sheet_name]
    format_worksheet(ws)

writer.close()

print("\n" + "="*80)
print(f"Comparison Excel file saved to: {excel_file}")
print("="*80 + "\n")
