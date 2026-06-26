# Excel Data Processor

Batch Excel file processing tool. Merge, split, format, and convert spreadsheet files automatically.

## Features

- **Merge** multiple Excel/CSV files into one
- **Split** by column value into separate files
- **Format** with colored headers and auto-width columns
- **Convert** CSV to Excel and vice versa

## Quick Start

\\\ash
pip install openpyxl pandas
python excel_processor.py
\\\

## Usage

\\\python
from excel_processor import *

# Merge all Excel files in a folder
merge_excel_files('data/*.xlsx', 'output.xlsx')

# Split by department column
split_excel_by_column('sales.xlsx', 'Department')

# Format with custom header color
format_excel('report.xlsx', header_color='#2E7D32')

# Convert CSV to Excel
convert_csv_to_excel('data.csv')
\\\

## Demo

Run \python excel_processor.py\ to generate sample data and test all functions.
