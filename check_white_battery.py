import pandas as pd
import os

# Load Odoo data
file_path = os.path.join('spreadsheet', 'OdooProducts.csv')
df = pd.read_csv(file_path)

print('First 5 rows - Date column:')
print(df[['Date', 'Label', 'Quantity']].head())
print()

# Try different date format
df['Date_parsed'] = pd.to_datetime(df['Date'], errors='coerce')
print('Date parsing result (first 10):')
print(df['Date_parsed'].head(10))
print()
print('Failed parses:', df['Date_parsed'].isna().sum())
print()

# Extract product name
def extract_product(label):
    if pd.isna(label):
        return 'Unknown'
    first_part = str(label).split('\n')[0]
    if ']' in first_part:
        return first_part.split(']', 1)[1].strip()
    return first_part.strip()

df['Product'] = df['Label'].apply(extract_product)

# By month - Bill Month and Delivery Month
df['Month_Bill'] = df['Date_parsed'].dt.to_period('M')

df['Delivery_Date'] = pd.to_datetime(df['Delivery Date'], errors='coerce')
df['Delivery_Date'].fillna(df['Date_parsed'], inplace=True)
df['Month_Delivery'] = df['Delivery_Date'].dt.to_period('M')

# Group all White Battery
wb = df[df['Product'] == 'White Battery']
print('White Battery records found:', len(wb))
print('Total Quantity (all months):', wb['Quantity'].sum())
print()

# Monthly breakdown by BILL Month
print('White Battery by BILL Month:')
wb_bill = wb.groupby('Month_Bill')['Quantity'].sum().sort_index()
print(wb_bill)
print()

# Monthly breakdown by DELIVERY Month
print('White Battery by DELIVERY Month:')
wb_delivery = wb.groupby('Month_Delivery')['Quantity'].sum().sort_index()
print(wb_delivery)
print()

# Check specific months
nov_2025 = pd.Period('2025-11', 'M')
dec_2025 = pd.Period('2025-12', 'M')
print('November 2025 (BILL):', wb_bill.get(nov_2025, 'Not found'))
print('November 2025 (DELIVERY):', wb_delivery.get(nov_2025, 'Not found'))
print()
print('December 2025 (BILL):', wb_bill.get(dec_2025, 'Not found'))
print('December 2025 (DELIVERY):', wb_delivery.get(dec_2025, 'Not found'))
