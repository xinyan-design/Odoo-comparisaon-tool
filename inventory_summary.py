import pandas as pd
import os

# Define the CSV file path
csv_file = os.path.join(os.path.dirname(__file__), 'spreadsheet', 'inventoryProducts.csv')

# Read the CSV file
df = pd.read_csv(csv_file)

# Convert Date and Delivery Date to datetime
df['Date'] = pd.to_datetime(df['Date'])
df['Delivery Date'] = pd.to_datetime(df['Delivery Date'], errors='coerce')

# If Delivery Date is empty, use Date value
df['Delivery Date'].fillna(df['Date'], inplace=True)

# Extract product category from the Label column
# The label format is "[ID] Category Name\nProduct Code"
# We'll extract the category (the text between brackets and the actual category name)
def extract_category(label):
    if pd.isna(label):
        return 'Unknown'
    # Split by newline and take the first part
    first_part = str(label).split('\n')[0]
    # Remove the bracketed number and get the category name
    if ']' in first_part:
        category = first_part.split(']', 1)[1].strip()
        return category
    return first_part.strip()

# Apply the extraction function
df['Category'] = df['Label'].apply(extract_category)

# Extract year-month for grouping
df['Bill Month'] = df['Date'].dt.to_period('M')
df['Delivery Month'] = df['Delivery Date'].dt.to_period('M')

# Identify date mismatches (where delivery month != bill month)
df['Date Mismatch'] = df['Bill Month'] != df['Delivery Month']

# Create summary by month
monthly_summary = df.groupby('Bill Month').agg({
    'Quantity': 'sum',
    'Unit Price': 'mean',
    'Debit': 'sum',
    'Number': 'count'  # Count of transactions
}).reset_index()

monthly_summary.columns = ['Month', 'Total Quantity', 'Avg Unit Price', 'Total Debit', 'Transaction Count']
monthly_summary['Total Quantity'] = monthly_summary['Total Quantity'].round(2)
monthly_summary['Avg Unit Price'] = monthly_summary['Avg Unit Price'].round(2)
monthly_summary['Total Debit'] = monthly_summary['Total Debit'].round(2)

# Create mismatch summary
mismatch_df = df[df['Date Mismatch'] == True].copy()
mismatch_summary = mismatch_df.groupby(['Bill Month', 'Delivery Month']).agg({
    'Quantity': 'sum',
    'Debit': 'sum',
    'Number': 'count'
}).reset_index()

mismatch_summary.columns = ['Bill Month', 'Delivery Month', 'Quantity', 'Debit', 'Count']
mismatch_summary['Quantity'] = mismatch_summary['Quantity'].round(2)
mismatch_summary['Debit'] = mismatch_summary['Debit'].round(2)

# Create Excel workbook with separate sheets for each month
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

excel_file = os.path.join(os.path.dirname(__file__), 'spreadsheet', 'inventory_summary.xlsx')
writer = pd.ExcelWriter(excel_file, engine='openpyxl')

# Define styles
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

def format_worksheet(ws, header_rows=1):
    """Apply formatting to worksheet"""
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
            if cell.column == 1:  # Category/Month column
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

# Write monthly summaries
for month in sorted(df['Bill Month'].unique()):
    month_data = df[df['Bill Month'] == month].copy()
    month_category_summary = month_data.groupby('Category').agg({
        'Quantity': 'sum',
        'Unit Price': 'mean',
        'Debit': 'sum',
        'Number': 'count'
    }).reset_index()
    
    month_category_summary.columns = ['Category', 'Total Quantity', 'Avg Unit Price', 'Total Debit', 'Transaction Count']
    month_category_summary['Total Quantity'] = month_category_summary['Total Quantity'].round(2)
    month_category_summary['Avg Unit Price'] = month_category_summary['Avg Unit Price'].round(2)
    month_category_summary['Total Debit'] = month_category_summary['Total Debit'].round(2)
    month_category_summary = month_category_summary.sort_values('Total Debit', ascending=False)
    
    sheet_name = str(month).replace('-', '_')
    month_category_summary.to_excel(writer, sheet_name=sheet_name, index=False)

# Write overall summary
monthly_summary.to_excel(writer, sheet_name='Summary by Month', index=False)

# Write mismatch summary
mismatch_summary.to_excel(writer, sheet_name='Date Mismatches', index=False)

# Write detailed mismatch records
if len(mismatch_df) > 0:
    mismatch_details = mismatch_df[['Date', 'Delivery Date', 'Bill Month', 'Delivery Month', 'Number', 'Category', 'Quantity', 'Debit']].copy()
    mismatch_details = mismatch_details.sort_values(['Bill Month', 'Delivery Month'])
    mismatch_details.to_excel(writer, sheet_name='Mismatch Details', index=False)

# Apply formatting to all sheets
for sheet_name in writer.sheets:
    ws = writer.sheets[sheet_name]
    format_worksheet(ws)

writer.close()

# Display console output
print("\n" + "="*80)
print("INVENTORY PRODUCTS SUMMARY BY MONTH")
print("="*80 + "\n")
print("Monthly Summary:")
print(monthly_summary.to_string(index=False))
print("\n" + "="*80)
print("\nDate Mismatches (Delivery Month != Bill Month):")
print("="*80)
if len(mismatch_summary) > 0:
    print(mismatch_summary.to_string(index=False))
    print(f"\nTotal mismatched records: {len(mismatch_df)}")
    print(f"Total quantity affected: {mismatch_df['Quantity'].sum():.2f}")
    print(f"Total debit affected: {mismatch_df['Debit'].sum():.2f}")
else:
    print("No date mismatches found.")

print("\n" + "="*80)
print(f"Excel file saved to: {excel_file}\n")
print("Sheets created:")
for month in sorted(df['Bill Month'].unique()):
    print(f"  - {str(month).replace('-', '_')}")
print("  - Summary by Month")
print("  - Date Mismatches")
if len(mismatch_df) > 0:
    print("  - Mismatch Details")
print("="*80 + "\n")
