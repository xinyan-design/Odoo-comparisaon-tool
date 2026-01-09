import pandas as pd
import os

# Read the Odoo Products CSV
csv_file = 'd:\\Coding Project\\Odoo demo\\spreadsheet\\OdooProducts.csv'
df = pd.read_csv(csv_file)

# Restore White Battery to original by dividing by 0.85
mask = df['Label'].str.contains('White Battery', case=False, na=False)
df.loc[mask, 'Quantity'] = df.loc[mask, 'Quantity'] / 0.85

# Save back to CSV
df.to_csv(csv_file, index=False)
print("✓ OdooProducts.csv restored to original quantities\n")
