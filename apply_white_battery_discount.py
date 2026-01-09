import pandas as pd
import os

# Read the Odoo Products CSV
csv_file = 'd:\\Coding Project\\Odoo demo\\spreadsheet\\OdooProducts.csv'
df = pd.read_csv(csv_file)

# Display before
print("BEFORE UPDATE:")
print("="*80)
white_battery_before = df[df['Label'].str.contains('White Battery', case=False, na=False)]
print(f"White Battery records: {len(white_battery_before)}")
print(f"Total White Battery Quantity: {white_battery_before['Quantity'].sum():.2f}")
print(f"Total White Battery Debit: {white_battery_before['Debit'].sum():.2f}\n")

# Apply 15% discount to White Battery quantities
mask = df['Label'].str.contains('White Battery', case=False, na=False)
original_qty = df.loc[mask, 'Quantity'].sum()

df.loc[mask, 'Quantity'] = df.loc[mask, 'Quantity'] * 0.85

adjusted_qty = df.loc[mask, 'Quantity'].sum()

print("AFTER UPDATE (15% discount applied):")
print("="*80)
white_battery_after = df[df['Label'].str.contains('White Battery', case=False, na=False)]
print(f"White Battery records: {len(white_battery_after)}")
print(f"Total White Battery Quantity: {white_battery_after['Quantity'].sum():.2f}")
print(f"Total White Battery Debit: {white_battery_after['Debit'].sum():.2f}\n")

print(f"Quantity change: {original_qty:.2f} → {adjusted_qty:.2f}")
print(f"Reduction: {original_qty - adjusted_qty:.2f} units (-15%)\n")

# Save back to CSV
df.to_csv(csv_file, index=False)
print(f"✓ File updated and saved: {csv_file}\n")
