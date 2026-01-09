import pandas as pd

# Load Odoo data
df1 = pd.read_csv('spreadsheet/OdooProducts.csv')

# Create Category
def extract_category(label):
    """Extract product category from label"""
    if pd.isna(label):
        return 'Unknown'
    first_part = str(label).split('\n')[0]
    if ']' in first_part:
        category = first_part.split(']', 1)[1].strip()
        return category
    return first_part.strip()

df1['Category'] = df1['Label'].apply(extract_category)
df1['Date'] = pd.to_datetime(df1['Date'])
df1['Delivery Date'] = pd.to_datetime(df1['Delivery Date'], errors='coerce')
df1['Value'] = df1['Debit'].fillna(0) - df1['Credit'].fillna(0)

# Focus on White Battery credit (negative values)
white_battery = df1[df1['Category'] == 'White Battery'].copy()
white_battery_credit = white_battery[white_battery['Value'] < 0].copy()

print(f'White Battery total: {len(white_battery)}')
print(f'White Battery credit (negative Value): {len(white_battery_credit)}')
print()

# Find where Bill Date and Delivery Date months differ
white_battery_credit['Bill Month'] = white_battery_credit['Date'].dt.to_period('M')
white_battery_credit['Delivery Month'] = pd.to_datetime(white_battery_credit['Delivery Date'], errors='coerce').dt.to_period('M')

month_diff = white_battery_credit[white_battery_credit['Bill Month'] != white_battery_credit['Delivery Month']].copy()

print(f'Credit transactions with different Bill Month vs Delivery Month: {len(month_diff)}')
print()

if len(month_diff) > 0:
    print('Transactions with month differences:')
    print(month_diff[['Date', 'Delivery Date', 'Bill Month', 'Delivery Month', 'Number', 'Quantity', 'Value']].to_string())
else:
    print('No month differences found')
    print()
    print('All White Battery Credit transactions:')
    print(white_battery_credit[['Date', 'Delivery Date', 'Number', 'Quantity', 'Value']].head(20).to_string())
