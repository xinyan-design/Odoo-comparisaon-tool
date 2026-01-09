import pandas as pd
import os

# Define the CSV file path
csv_file = os.path.join(os.path.dirname(__file__), 'spreadsheet', 'inventoryProducts.csv')

# Read the CSV file
df = pd.read_csv(csv_file)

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

# Group by category and summarize
summary = df.groupby('Category').agg({
    'Quantity': 'sum',
    'Unit Price': 'mean',
    'Debit': 'sum',
    'Number': 'count'  # Count of transactions
}).reset_index()

# Rename columns for clarity
summary.columns = ['Category', 'Total Quantity', 'Avg Unit Price', 'Total Debit', 'Transaction Count']

# Round numeric columns for better readability
summary['Total Quantity'] = summary['Total Quantity'].round(2)
summary['Avg Unit Price'] = summary['Avg Unit Price'].round(2)
summary['Total Debit'] = summary['Total Debit'].round(2)

# Sort by Total Debit in descending order
summary = summary.sort_values('Total Debit', ascending=False)

# Display the summary
print("\n" + "="*80)
print("INVENTORY PRODUCTS SUMMARY BY CATEGORY")
print("="*80 + "\n")
print(summary.to_string(index=False))
print("\n" + "="*80)
print(f"Total Categories: {len(summary)}")
print(f"Total Quantity: {summary['Total Quantity'].sum():.2f}")
print(f"Total Value (Debit): {summary['Total Debit'].sum():.2f}")
print("="*80 + "\n")

# Optional: Save the summary to a new CSV file
output_file = os.path.join(os.path.dirname(__file__), 'spreadsheet', 'inventory_summary.csv')
summary.to_csv(output_file, index=False)
print(f"Summary saved to: {output_file}\n")
