import pandas as pd
import os
from datetime import datetime

# ============================================================================
# CONFIGURATION - Modify these paths for comparisons
# ============================================================================

# File 1: Odoo Products (bill/source data)
FILE1_PATH = os.path.join(os.path.dirname(__file__), 'spreadsheet', 'OdooProducts.csv')
FILE1_NAME = 'Odoo Products'
FILE1_DATE_COL = 'Date'
FILE1_DELIVERY_COL = 'Delivery Date'
FILE1_QUANTITY_COL = 'Quantity'
FILE1_VALUE_COL = 'Value'  # Will be calculated as Debit - Credit
FILE1_PRODUCT_COL = 'Label'

# Product adjustments (discount/adjustment factors)
# Format: {'Product Name': adjustment_factor (e.g., 0.85 for 15% discount)}
PRODUCT_ADJUSTMENTS = {
    'White Battery': 0.85  # Apply 15% discount (multiply by 0.85)
}

# File 2: Factory Products (filter by purchaseId only)
FILE2_PATH = os.path.join(os.path.dirname(__file__), 'spreadsheet', 'FactoryProducts.csv')
FILE2_NAME = 'Factory Products'
FILE2_DATE_COL = 'time'
FILE2_QUANTITY_COL = 'quantity'
FILE2_VALUE_COL = 'value'
FILE2_PRODUCT_COL = 'product'
FILE2_PURCHASE_COL = 'purchaseId'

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
# LOAD DATA
# ============================================================================

print("\n" + "="*80)
print("LOADING DATA FILES")
print("="*80 + "\n")

# Load File 1
df1 = pd.read_csv(FILE1_PATH)
df1[FILE1_DATE_COL] = pd.to_datetime(df1[FILE1_DATE_COL])
df1[FILE1_DELIVERY_COL] = pd.to_datetime(df1[FILE1_DELIVERY_COL], errors='coerce')
df1[FILE1_DELIVERY_COL].fillna(df1[FILE1_DATE_COL], inplace=True)

# Create value column: Debit - Credit (credits will be negative)
df1['Value'] = df1['Debit'].fillna(0) - df1['Credit'].fillna(0)

df1['Category'] = df1[FILE1_PRODUCT_COL].apply(extract_category)
df1['Bill Month'] = df1[FILE1_DATE_COL].dt.to_period('M')
df1['Delivery Month'] = df1[FILE1_DELIVERY_COL].dt.to_period('M')

# Apply product adjustments
adjustment_applied = []
for product, factor in PRODUCT_ADJUSTMENTS.items():
    mask = df1['Category'] == product
    if mask.any():
        original_qty = df1.loc[mask, FILE1_QUANTITY_COL].sum()
        df1.loc[mask, FILE1_QUANTITY_COL] = df1.loc[mask, FILE1_QUANTITY_COL] * factor
        adjusted_qty = df1.loc[mask, FILE1_QUANTITY_COL].sum()
        adjustment_applied.append(f"{product}: {original_qty:.2f} -> {adjusted_qty:.2f} (x{factor})")

print(f"File 1 loaded: {len(df1)} records")
if adjustment_applied:
    print("\nProduct adjustments applied:")
    for adj in adjustment_applied:
        print(f"  - {adj}")
print(f"Available months in File 1: {sorted(df1['Bill Month'].unique())}\n")

# Load File 2
encodings = ['utf-8', 'latin-1', 'iso-8859-1', 'cp1252']
df2 = None
for encoding in encodings:
    try:
        df2 = pd.read_csv(FILE2_PATH, encoding=encoding)
        break
    except:
        continue

if df2 is None:
    print(f"ERROR: Could not read {FILE2_PATH}")
    exit(1)

# Filter File 2 for purchase records only
df2_filtered = df2[df2[FILE2_PURCHASE_COL].notna() & (df2[FILE2_PURCHASE_COL] != '')].copy()
df2_filtered[FILE2_DATE_COL] = pd.to_datetime(df2_filtered[FILE2_DATE_COL])
df2_filtered['Delivery Month'] = df2_filtered[FILE2_DATE_COL].dt.to_period('M')

print(f"File 2 loaded: {len(df2)} total records, {len(df2_filtered)} purchase records")
print(f"Available months in File 2: {sorted(df2_filtered['Delivery Month'].unique())}\n")

# ============================================================================
# USER INPUT - SELECT MONTH
# ============================================================================

# Get available months in both files
months_f1 = sorted(df1['Bill Month'].unique())
months_f2 = sorted(df2_filtered['Delivery Month'].unique())
available_months = sorted(set(list(months_f1) + list(months_f2)))

print("="*80)
print("AVAILABLE MONTHS FOR COMPARISON")
print("="*80)
for i, month in enumerate(available_months, 1):
    f1_count = len(df1[df1['Bill Month'] == month])
    f2_count = len(df2_filtered[df2_filtered['Delivery Month'] == month])
    print(f"{i}. {month} (File1: {f1_count} records, File2: {f2_count} records)")

print("\n")
while True:
    try:
        choice = int(input("Select month number to compare: "))
        if 1 <= choice <= len(available_months):
            selected_month = available_months[choice - 1]
            break
        else:
            print(f"Please enter a number between 1 and {len(available_months)}")
    except ValueError:
        print("Please enter a valid number")

print(f"\nSelected Month: {selected_month}\n")

# ============================================================================
# FILTER DATA FOR SELECTED MONTH
# ============================================================================

df1_month = df1[df1['Delivery Month'] == selected_month].copy()
df2_month = df2_filtered[df2_filtered['Delivery Month'] == selected_month].copy()

print(f"File 1 records for {selected_month}: {len(df1_month)}")
print(f"File 2 records for {selected_month}: {len(df2_month)}\n")

# ============================================================================
# CREATE PRODUCT SUMMARIES
# ============================================================================

# File 1 - Group by Category
f1_summary = df1_month.groupby('Category').agg({
    FILE1_QUANTITY_COL: 'sum',
    FILE1_VALUE_COL: 'sum',
    'Number': 'count'
}).reset_index()
f1_summary.columns = ['Product', 'Quantity', 'Value', 'Count']
f1_summary['Quantity'] = f1_summary['Quantity'].round(2)
f1_summary['Value'] = f1_summary['Value'].round(2)
f1_summary = f1_summary.sort_values('Value', ascending=False).reset_index(drop=True)

# File 2 - Group by Product
f2_summary = df2_month.groupby(FILE2_PRODUCT_COL).agg({
    FILE2_QUANTITY_COL: 'sum',
    FILE2_VALUE_COL: 'sum',
    FILE2_PURCHASE_COL: 'count'
}).reset_index()
f2_summary.columns = ['Product', 'Quantity', 'Value', 'Count']
f2_summary['Quantity'] = f2_summary['Quantity'].round(2)
f2_summary['Value'] = f2_summary['Value'].round(2)
f2_summary = f2_summary.sort_values('Value', ascending=False).reset_index(drop=True)

# ============================================================================
# CREATE SIDE-BY-SIDE COMPARISON
# ============================================================================

# Rename columns for merge
f1_summary.columns = ['Product', 'F1_Qty', 'F1_Value', 'F1_Count']
f2_summary.columns = ['Product', 'F2_Qty', 'F2_Value', 'F2_Count']

# Merge on product
comparison = pd.merge(f1_summary, f2_summary, on='Product', how='outer').fillna(0)

# Calculate differences
comparison['Qty_Diff'] = (comparison['F1_Qty'] - comparison['F2_Qty']).round(2)
comparison['Value_Diff'] = (comparison['F1_Value'] - comparison['F2_Value']).round(2)

# Add adjusted quantity column for White Battery (apply 15% discount reversal to Factory)
comparison['F2_Qty_Adjusted'] = comparison.apply(
    lambda row: row['F2_Qty'] * 0.85 if row['Product'] == 'White Battery' else row['F2_Qty'],
    axis=1
).round(2)
comparison['Qty_Diff_Adjusted'] = (comparison['F1_Qty'] - comparison['F2_Qty_Adjusted']).round(2)

# Identify mismatches (where both files have data but differ)
comparison['Has_Mismatch'] = (
    ((comparison['F1_Qty'] != 0) & (comparison['F2_Qty'] != 0) & (comparison['Qty_Diff'] != 0)) |
    ((comparison['F1_Value'] != 0) & (comparison['F2_Value'] != 0) & (comparison['Value_Diff'] != 0))
)

# Sort by value differences
comparison = comparison.sort_values('Value_Diff', key=abs, ascending=False)

print("="*80)
print(f"PRODUCT COMPARISON FOR {selected_month}")
print("="*80 + "\n")

print("File 1 (Odoo) Summary:")
print(f1_summary.to_string(index=False))
print(f"\nTotal Quantity: {f1_summary['F1_Qty'].sum():.2f}")
print(f"Total Value: {f1_summary['F1_Value'].sum():.2f}")

print("\n" + "-"*80 + "\n")

print("File 2 (Factory) Summary:")
print(f2_summary.to_string(index=False))
print(f"\nTotal Quantity: {f2_summary['F2_Qty'].sum():.2f}")
print(f"Total Value: {f2_summary['F2_Value'].sum():.2f}")

print("\n" + "-"*80 + "\n")

# Find mismatches
mismatches = comparison[comparison['Has_Mismatch']].copy()
print(f"MISMATCHES FOUND: {len(mismatches)}\n")
if len(mismatches) > 0:
    print("Products with differences:")
    for idx, row in mismatches.iterrows():
        print(f"\n  {row['Product']}")
        print(f"    Quantity: F1={row['F1_Qty']:.2f}, F2={row['F2_Qty']:.2f}, Diff={row['Qty_Diff']:.2f}")
        print(f"    Value:    F1={row['F1_Value']:.2f}, F2={row['F2_Value']:.2f}, Diff={row['Value_Diff']:.2f}")

# ============================================================================
# CREATE DETAILED PRODUCT ANALYSIS WITH QUANTITY MATCHING
# ============================================================================

print("\n" + "="*80)
print("DETAILED TRANSACTION ANALYSIS")
print("="*80 + "\n")

# Get list of mismatched products
mismatched_products = mismatches['Product'].tolist()

# Create detailed analysis for mismatched products
detailed_analysis = []

for product in mismatched_products:
    print(f"\nAnalyzing: {product}")
    print("-" * 80)
    
    # Get transactions from both files
    f1_trans = df1_month[df1_month['Category'] == product].copy()
    f2_trans = df2_month[df2_month[FILE2_PRODUCT_COL] == product].copy()
    
    if len(f1_trans) == 0 and len(f2_trans) == 0:
        continue
    
    # Round values to integers for comparison
    f1_trans['Value_Rounded'] = f1_trans[FILE1_VALUE_COL].round(0).astype(int)
    f2_trans['Value_Rounded'] = f2_trans[FILE2_VALUE_COL].round(0).astype(int)
    
    print(f"  File1: {len(f1_trans)} transactions, Total Qty: {f1_trans[FILE1_QUANTITY_COL].sum():.2f}")
    print(f"  File2: {len(f2_trans)} transactions, Total Qty: {f2_trans[FILE2_QUANTITY_COL].sum():.2f}")
    
    # Try to match by VALUE (primary) and quantity (secondary)
    f1_trans_sorted = f1_trans.sort_values(FILE1_VALUE_COL).reset_index(drop=True)
    f2_trans_sorted = f2_trans.sort_values(FILE2_VALUE_COL).reset_index(drop=True)
    
    unmatched_f1 = []
    unmatched_f2 = list(range(len(f2_trans_sorted)))
    
    # Try to match F1 transactions with F2 by VALUE first
    for idx1, row1 in f1_trans_sorted.iterrows():
        val1_rounded = round(row1[FILE1_VALUE_COL], 0)
        val1_abs = abs(val1_rounded)  # Use absolute value to handle credits
        qty1 = row1[FILE1_QUANTITY_COL]
        matched = False
        
        for idx2 in unmatched_f2[:]:
            row2 = f2_trans_sorted.iloc[idx2]
            val2_rounded = round(row2[FILE2_VALUE_COL], 0)
            val2_abs = abs(val2_rounded)  # Use absolute value
            qty2 = row2[FILE2_QUANTITY_COL]
            
            # Primary match: absolute values match (within 1 unit rounding)
            # This handles Odoo credits (negative) matching with Factory debits (positive)
            val_match = abs(val1_abs - val2_abs) <= 1
            # Secondary match: quantities are reasonably close (within 30%)
            qty_match = (abs(qty1 - qty2) <= 1) if min(qty1, qty2) < 10 else (abs(qty1 - qty2) / min(qty1, qty2) < 0.3)
            
            if val_match and qty_match:
                unmatched_f2.remove(idx2)
                matched = True
                break
        
        if not matched:
            unmatched_f1.append({
                'source': 'File1',
                'bill': row1.get('Number', 'N/A'),
                'date': row1.get('Date', 'N/A'),
                'quantity': row1[FILE1_QUANTITY_COL],
                'value': row1[FILE1_VALUE_COL],
                'value_rounded': val1_rounded
            })
    
    # Remaining unmatched F2 transactions
    for idx2 in unmatched_f2:
        row2 = f2_trans_sorted.iloc[idx2]
        unmatched_f1.append({
            'source': 'File2',
            'bill': row2.get(FILE2_PURCHASE_COL, 'N/A'),
            'date': row2.get(FILE2_DATE_COL, 'N/A'),
            'quantity': row2[FILE2_QUANTITY_COL],
            'value': row2[FILE2_VALUE_COL],
            'value_rounded': round(row2[FILE2_VALUE_COL], 0)
        })
    
    if unmatched_f1:
        print(f"  WARNING: Unmatched transactions: {len(unmatched_f1)}")
        for um in unmatched_f1:
            print(f"      {um['source']:6s} | Qty: {um['quantity']:12.2f} | Value: {um['value_rounded']:12.0f} | {um['bill']}")
    else:
        print(f"  OK: All transactions matched!")

# ============================================================================
# EXPORT TO EXCEL
# ============================================================================

excel_file = os.path.join(
    os.path.dirname(__file__), 
    'spreadsheet', 
    f'comparison_{selected_month}.xlsx'
)

writer = pd.ExcelWriter(excel_file, engine='openpyxl')

# Sheet 1: File 1 Summary
f1_summary_export = f1_summary.copy()
f1_summary_export['F1_Value'] = f1_summary_export['F1_Value'].round(0).astype(int)
f1_summary_export.to_excel(writer, sheet_name='File1 Summary', index=False)

# Sheet 2: File 2 Summary
f2_summary_export = f2_summary.copy()
f2_summary_export['F2_Value'] = f2_summary_export['F2_Value'].round(0).astype(int)
f2_summary_export.to_excel(writer, sheet_name='File2 Summary', index=False)

# Sheet 3: Side-by-side Comparison with better headers
comparison_export = comparison[['Product', 'F1_Qty', 'F2_Qty', 'F2_Qty_Adjusted', 'Qty_Diff', 'Qty_Diff_Adjusted', 'F1_Value', 'F2_Value', 'Value_Diff', 'F1_Count', 'F2_Count']].copy()
comparison_export.columns = ['Product', 'Odoo Qty', 'Factory Qty', 'Factory Qty (15% adj)', 'Qty Diff (orig)', 'Qty Diff (adj)', 'Odoo Value', 'Factory Value', 'Value Diff', 'Odoo Count', 'Factory Count']
comparison_export['Odoo Value'] = comparison_export['Odoo Value'].round(0).astype(int)
comparison_export['Factory Value'] = comparison_export['Factory Value'].round(0).astype(int)
comparison_export['Value Diff'] = comparison_export['Value Diff'].round(0).astype(int)
comparison_export.to_excel(writer, sheet_name='All Products Comparison', index=False)

# Sheet 4: Value Differences only with better headers
if len(mismatches) > 0:
    mismatches_export = mismatches[['Product', 'F1_Qty', 'F2_Qty', 'Qty_Diff', 'F1_Value', 'F2_Value', 'Value_Diff']].copy()
    # Add adjusted quantities for mismatches
    mismatches_export['F2_Qty_Adjusted'] = mismatches_export.apply(
        lambda row: row['F2_Qty'] * 0.85 if row['Product'] == 'White Battery' else row['F2_Qty'],
        axis=1
    ).round(2)
    mismatches_export['Qty_Diff_Adjusted'] = (mismatches_export['F1_Qty'] - mismatches_export['F2_Qty_Adjusted']).round(2)
    
    mismatches_export = mismatches_export[['Product', 'F1_Qty', 'F2_Qty', 'F2_Qty_Adjusted', 'Qty_Diff', 'Qty_Diff_Adjusted', 'F1_Value', 'F2_Value', 'Value_Diff']]
    mismatches_export.columns = ['Product', 'Odoo Qty', 'Factory Qty', 'Factory Qty (15% adj)', 'Qty Diff (orig)', 'Qty Diff (adj)', 'Odoo Value', 'Factory Value', 'Value Diff']
    mismatches_export['Odoo Value'] = mismatches_export['Odoo Value'].round(0).astype(int)
    mismatches_export['Factory Value'] = mismatches_export['Factory Value'].round(0).astype(int)
    mismatches_export['Value Diff'] = mismatches_export['Value Diff'].round(0).astype(int)
    mismatches_export.to_excel(writer, sheet_name='Value Differences', index=False)

# Sheet 4b: Detailed Unmatched Transactions - VALUE MISMATCHES ONLY (side-by-side for main mismatched products)
# Focus on: Dross, Crude Lead, Motor Battery, White Battery
focus_products = ['Dross', 'Crude Lead - Other-P', 'Crude Lead - Pb-P', 'Crude Lead - Motor-P', 'Motor Battery', 'White Battery']

unmatched_f1_list = []
unmatched_f2_list = []

for product in focus_products:
    # Get transactions from both files
    f1_trans = df1_month[df1_month['Category'] == product].copy()
    f2_trans = df2_month[df2_month[FILE2_PRODUCT_COL] == product].copy()
    
    if len(f1_trans) == 0 and len(f2_trans) == 0:
        continue
    
    # Sort by value
    f1_trans_sorted = f1_trans.sort_values(FILE1_VALUE_COL).reset_index(drop=True)
    f2_trans_sorted = f2_trans.sort_values(FILE2_VALUE_COL).reset_index(drop=True)
    
    unmatched_f2_indices = list(range(len(f2_trans_sorted)))
    matched_f1_indices = set()
    
    # PASS 1: Match by VALUE ONLY (values within ±1 are considered matched)
    for idx1, row1 in f1_trans_sorted.iterrows():
        val1_rounded = round(row1[FILE1_VALUE_COL], 0)
        matched = False
        
        for idx2 in unmatched_f2_indices[:]:
            row2 = f2_trans_sorted.iloc[idx2]
            val2_rounded = round(row2[FILE2_VALUE_COL], 0)
            
            # Match only on VALUE (within ±1) - keep sign as is, don't use absolute
            val_match = abs(val1_rounded - val2_rounded) <= 1
            
            if val_match:
                # Value matches, remove from unmatched and mark as matched
                unmatched_f2_indices.remove(idx2)
                matched_f1_indices.add(idx1)
                matched = True
                break
    
    # PASS 2: Try combining unmatched F1 transactions (BILL + RBILL) to match F2
    unmatched_f1_indices = [i for i in range(len(f1_trans_sorted)) if i not in matched_f1_indices]
    
    for idx2 in unmatched_f2_indices[:]:
        row2 = f2_trans_sorted.iloc[idx2]
        val2_rounded = round(row2[FILE2_VALUE_COL], 0)
        
        # Try to find combination of unmatched F1 transactions that sum to F2 value
        for start_idx in range(len(unmatched_f1_indices)):
            combined_val = 0
            combined_indices = []
            
            for i in range(start_idx, min(start_idx + 5, len(unmatched_f1_indices))):  # Limit to 5 transactions to avoid too many combinations
                idx1 = unmatched_f1_indices[i]
                row1 = f1_trans_sorted.iloc[idx1]
                val1_rounded = round(row1[FILE1_VALUE_COL], 0)
                combined_val += val1_rounded
                combined_indices.append(idx1)
                
                # Check if combined value matches F2
                if abs(combined_val - val2_rounded) <= 1:
                    for ci in combined_indices:
                        matched_f1_indices.add(ci)
                    unmatched_f2_indices.remove(idx2)
                    break
    
    # Add remaining unmatched F1 transactions
    for idx1 in range(len(f1_trans_sorted)):
        if idx1 not in matched_f1_indices:
            row1 = f1_trans_sorted.iloc[idx1]
            val1_rounded = round(row1[FILE1_VALUE_COL], 0)
            
            # Skip 0-value transactions (return bills that are already processed)
            if val1_rounded != 0:
                unmatched_f1_list.append({
                    'Product': product,
                    'Bill #': row1.get('Number', ''),
                    'Date': row1.get('Date', ''),
                    'Qty': row1[FILE1_QUANTITY_COL],
                    'Value': int(val1_rounded)
                })
    
    # Remaining unmatched F2 - these have no value match in Odoo
    for idx2 in unmatched_f2_indices:
        row2 = f2_trans_sorted.iloc[idx2]
        val2_rounded = int(round(row2[FILE2_VALUE_COL], 0))
        
        # Skip 0-value transactions
        if val2_rounded != 0:
            unmatched_f2_list.append({
                'Product': product,
                'PurchaseID': str(row2.get(FILE2_PURCHASE_COL, '')),
                'Date': row2.get(FILE2_DATE_COL, ''),
                'Qty': row2[FILE2_QUANTITY_COL],
                'Value': val2_rounded
            })

# Create side-by-side tables in Excel
if unmatched_f1_list or unmatched_f2_list:
    # Create DataFrames
    if unmatched_f1_list:
        odoo_unmatched_df = pd.DataFrame(unmatched_f1_list).sort_values(['Product', 'Value'])
    else:
        odoo_unmatched_df = pd.DataFrame()
    
    if unmatched_f2_list:
        factory_unmatched_df = pd.DataFrame(unmatched_f2_list).sort_values(['Product', 'Value'])
    else:
        factory_unmatched_df = pd.DataFrame()
    
    # Write to a temporary sheet first
    temp_sheet_name = 'Unmatched Transactions'
    if not odoo_unmatched_df.empty:
        odoo_unmatched_df.to_excel(writer, sheet_name=temp_sheet_name, index=False, startrow=0, startcol=0)
    if not factory_unmatched_df.empty:
        factory_unmatched_df.to_excel(writer, sheet_name=temp_sheet_name, index=False, startrow=0, startcol=6)

# ============================================================================
# CREATE DATE DIFFERENCE SHEET - Show Odoo transactions where Bill Date != Delivery Date (month level)
# ============================================================================

# Sheet: Odoo Bill/Delivery Date Differences
odoo_date_diff_list = []
for product in focus_products:
    f1_trans = df1_month[df1_month['Category'] == product].copy()
    
    if len(f1_trans) == 0:
        continue
    
    # Find transactions where Bill Month != Delivery Month
    for idx, row in f1_trans.iterrows():
        bill_month = row.get('Bill Month')
        delivery_month = row.get('Delivery Month')
        
        if bill_month != delivery_month:
            val_rounded = round(row[FILE1_VALUE_COL], 0)
            if val_rounded != 0:  # Skip zero-value transactions
                odoo_date_diff_list.append({
                    'Product': product,
                    'Bill #': row.get('Number', ''),
                    'Bill Date': str(row.get('Date', '')).split(' ')[0],
                    'Bill Month': str(bill_month),
                    'Delivery Date': str(row.get('Delivery Date', '')).split(' ')[0],
                    'Delivery Month': str(delivery_month),
                    'Quantity': row[FILE1_QUANTITY_COL],
                    'Value': int(val_rounded)
                })

if odoo_date_diff_list:
    odoo_diff_df = pd.DataFrame(odoo_date_diff_list).sort_values(['Product', 'Bill Month'])
    odoo_diff_df.to_excel(writer, sheet_name='Odoo Bill-Delivery Diff', index=False)

# Sheet 5: All detailed Odoo records
df1_month_export = df1_month[['Number', 'Date', 'Delivery Date', 'Category', FILE1_QUANTITY_COL, FILE1_VALUE_COL]].copy()
df1_month_export.columns = ['Bill #', 'Bill Date', 'Delivery Date', 'Product', 'Quantity', 'Value']
df1_month_export['Value'] = df1_month_export['Value'].round(0).astype(int)
df1_month_export = df1_month_export.sort_values('Product')
df1_month_export.to_excel(writer, sheet_name='Odoo All Details', index=False)

# Sheet 6: All detailed Factory records
df2_month_export = df2_month[['time', FILE2_PRODUCT_COL, FILE2_QUANTITY_COL, FILE2_VALUE_COL, FILE2_PURCHASE_COL]].copy()
df2_month_export.columns = ['Date', 'Product', 'Quantity', 'Value', 'PurchaseID']
df2_month_export['Value'] = df2_month_export['Value'].round(0).astype(int)
df2_month_export = df2_month_export.sort_values('Product')
df2_month_export.to_excel(writer, sheet_name='Factory All Details', index=False)

# ============================================================================
# APPLY FORMATTING AND HIGHLIGHTING
# ============================================================================

from openpyxl.styles import PatternFill

def highlight_mismatched_rows(ws, mismatched_products, product_col_idx=3):
    """Highlight rows in detail sheets where product is in mismatched list"""
    error_fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')  # Light yellow
    
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=2):
        cell_value = row[product_col_idx - 1].value  # Get product column value
        if cell_value in mismatched_products:
            for cell in row:
                cell.fill = error_fill

# Apply formatting to all sheets
for sheet_name in writer.sheets:
    ws = writer.sheets[sheet_name]
    
    # Apply basic formatting
    format_worksheet(ws)
    
    # Highlight mismatch sheets
    if 'Mismatch' in sheet_name or 'Differences' in sheet_name:
        highlight_mismatched_rows(ws, mismatched_products, product_col_idx=4)

writer.close()

print("\n" + "="*80)
print(f"Comparison Excel file saved to:")
print(f"  {excel_file}")
print("="*80)
print("\nSheets created:")
print("  1. File1 Summary - Odoo products and totals")
print("  2. File2 Summary - Factory products and totals")
print("  3. All Products Comparison - Side-by-side comparison (Odoo vs Factory)")
if len(mismatches) > 0:
    print("  4. Value Differences - Only products with value mismatches")
if unmatched_f1_list or unmatched_f2_list:
    print("  5. Unmatched Transactions - Side-by-side VALUE MISMATCHES (Odoo vs Factory)")
if odoo_date_diff_list:
    print("  6. Odoo Bill-Delivery Diff - Odoo transactions where Bill Date differs from Delivery Date (by month)")
    print("  7. Odoo All Details - All detailed records from Odoo")
    print("  8. Factory All Details - All detailed records from Factory")
else:
    print("  6. Odoo All Details - All detailed records from Odoo")
    print("  7. Factory All Details - All detailed records from Factory")
print("="*80 + "\n")
