# CSV Comparison Script

## Overview
This script compares two CSV files and generates a detailed analysis report.

**File:** `compare_csv_files.py`

## How to Use for Future Comparisons

### Step 1: Update File Paths
Edit the configuration section at the top of `compare_csv_files.py`:

```python
# File 1: Source data (e.g., Odoo Products)
FILE1_PATH = 'path/to/file1.csv'
FILE1_NAME = 'File 1 Name'
FILE1_DATE_COL = 'Date'                    # Column with bill/transaction date
FILE1_DELIVERY_COL = 'Delivery Date'       # Column with delivery date
FILE1_QUANTITY_COL = 'Quantity'            # Column with quantity
FILE1_VALUE_COL = 'Debit'                  # Column with financial value
FILE1_PRODUCT_COL = 'Label'                # Column with product/category info

# File 2: Data to compare (e.g., Factory Products)
FILE2_PATH = 'path/to/file2.csv'
FILE2_NAME = 'File 2 Name'
FILE2_DATE_COL = 'time'                    # Column with transaction date
FILE2_QUANTITY_COL = 'quantity'            # Column with quantity
FILE2_VALUE_COL = 'value'                  # Column with financial value
FILE2_PRODUCT_COL = 'product'              # Column with product name
FILE2_PURCHASE_COL = 'purchaseId'          # Column to filter by (if needed)
```

### Step 2: Run the Script
```bash
python compare_csv_files.py
```

## Output

The script generates:

1. **Console Output** - Monthly summaries and comparison analysis
2. **Excel File** - `comparison_summary.xlsx` with:
   - File 1 Summary (aggregated by month)
   - File 2 Summary (aggregated by month)
   - Comparison (side-by-side comparison)
   - File1_YYYY_MM sheets (detailed breakdown by month and category)
   - File2_YYYY_MM sheets (detailed breakdown by month and product)

## Features

### File 1 Processing
- Groups by Bill Month
- Extracts product categories from labels
- Identifies delivery date mismatches (if delivery month ≠ bill month)
- Treats empty delivery dates as the bill date

### File 2 Processing
- Filters only rows with purchaseId (purchase records)
- Groups by Delivery Month
- Summarizes by product
- Works with different file encodings (utf-8, latin-1, iso-8859-1, cp1252)

### Comparison Analysis
- Side-by-side monthly comparison
- Calculates quantity and value differences
- Identifies months with mismatches
- Generates totals and summary statistics

## Example: Current Comparison

Files Compared:
- **File 1:** OdooProducts.csv (Odoo inventory/billing data)
- **File 2:** FactoryProducts.csv (Factory production data, purchase records only)

Results Location: `spreadsheet/comparison_summary.xlsx`

Key Findings:
- File 1: 8,680,715.52 total quantity
- File 2 (purchases only): 7,739,814.27 total quantity
- Difference: 940,901.25 units
- Most data alignment in Nov-Dec 2025
