import pandas as pd
import os

# Define paths
FILE1_PATH = os.path.join(os.path.dirname(__file__), 'spreadsheet', 'OdooProducts.csv')

def extract_category(label):
    """Extract product category from label"""
    if pd.isna(label):
        return 'Unknown'
    first_part = str(label).split('\n')[0]
    if ']' in first_part:
        category = first_part.split(']', 1)[1].strip()
        return category
    return first_part.strip()

# Load Odoo data
df1 = pd.read_csv(FILE1_PATH)

# Convert dates
df1['Date'] = pd.to_datetime(df1['Date'])
df1['Delivery Date'] = pd.to_datetime(df1['Delivery Date'], errors='coerce')

# Fill missing Delivery Dates with Bill Date
df1['Delivery Date'].fillna(df1['Date'], inplace=True)

# Create category
df1['Category'] = df1['Label'].apply(extract_category)

# Calculate value
df1['Value'] = df1['Debit'].fillna(0) - df1['Credit'].fillna(0)

# Create periods
df1['Bill Month'] = df1['Date'].dt.to_period('M')
df1['Delivery Month'] = df1['Delivery Date'].dt.to_period('M')

# Find transactions with different months
month_diff = df1[df1['Bill Month'] != df1['Delivery Month']].copy()

print(f"Total Odoo transactions: {len(df1)}")
print(f"Transactions with DIFFERENT MONTHS (Bill vs Delivery): {len(month_diff)}")
print()

if len(month_diff) > 0:
    month_diff_sorted = month_diff.sort_values(['Category', 'Date'])
    
    display_cols = ['Date', 'Delivery Date', 'Bill Month', 'Delivery Month', 'Category', 'Number', 'Quantity', 'Debit', 'Credit', 'Value']
    
    print(month_diff_sorted[display_cols].to_string())
    print()
    print(f"\n\nSummary by Product:")
    summary = month_diff.groupby('Category').agg({
        'Number': 'count',
        'Quantity': 'sum',
        'Value': 'sum'
    }).rename(columns={'Number': 'Count'})
    summary['Avg Value'] = summary['Value'] / summary['Count']
    print(summary)
else:
    print("No transactions found with different Bill and Delivery months!")
