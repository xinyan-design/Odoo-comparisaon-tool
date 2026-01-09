# Odoo Inventory Demo

A Python script to read and summarize inventory products by category from CSV files.

## Features

- **Read CSV Data** - Loads inventory products from `inventoryProducts.csv`
- **Category Extraction** - Automatically extracts product categories from labels
- **Summary Reports** - Groups products by category with:
  - Total Quantity
  - Average Unit Price
  - Total Debit (value)
  - Transaction Count
- **Export Results** - Saves summary to `inventory_summary.csv`

## Project Structure

```
Odoo demo/
├── inventory_summary.py       # Main script
├── spreadsheet/
│   ├── inventoryProducts.csv  # Input inventory data
│   └── inventory_summary.csv  # Generated summary report
├── .gitignore
└── README.md
```

## Requirements

- Python 3.7+
- pandas

## Installation

1. Install required packages:
```bash
python -m pip install pandas
```

## Usage

Run the script:
```bash
python inventory_summary.py
```

The script will:
1. Read `inventoryProducts.csv`
2. Extract product categories from the Label column
3. Generate a summary grouped by category
4. Display results in the console
5. Save the summary to `inventory_summary.csv`

## Output Example

```
INVENTORY PRODUCTS SUMMARY BY CATEGORY

Category                          Total Quantity  Avg Unit Price  Total Debit  Transaction Count
White Battery                     2699231.14     35.11           95154532.47  286
Motor Battery                     1052955.00     29.56           31006954.10  156
Dry Battery                       428490.00      28.65           12261976.40  72
...
```

## License

MIT

## Author

Created for Odoo Inventory Management Demo
