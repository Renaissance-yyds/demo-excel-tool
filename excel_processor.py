# Excel Data Processor
# Batch merge, split, format, and convert Excel files
# pip install openpyxl pandas

import os
import glob
from datetime import datetime


def merge_excel_files(input_pattern, output_file=None):
    '''Merge multiple Excel files into one.'''
    import pandas as pd
    files = sorted(glob.glob(input_pattern))
    if not files:
        print(f'No files found matching: {input_pattern}')
        return
    frames = []
    for f in files:
        df = pd.read_excel(f, engine='openpyxl')
        df['_source_file'] = os.path.basename(f)
        frames.append(df)
    result = pd.concat(frames, ignore_index=True)
    if output_file is None:
        output_file = f'merged_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
    result.to_excel(output_file, index=False, engine='openpyxl')
    print(f'Merged {len(files)} files -> {output_file} ({len(result)} rows)')
    return output_file


def split_excel_by_column(input_file, column, output_dir=None):
    '''Split one Excel file into multiple by a column value.'''
    import pandas as pd
    df = pd.read_excel(input_file, engine='openpyxl')
    if column not in df.columns:
        print(f"Column '{column}' not found. Available: {list(df.columns)}")
        return
    groups = df.groupby(column)
    if output_dir is None:
        output_dir = 'split_output'
    os.makedirs(output_dir, exist_ok=True)
    count = 0
    for name, group in groups:
        name_safe = str(name)[:50].replace('/', '_').replace('\\\\', '_')
        out = os.path.join(output_dir, f'{name_safe}.xlsx')
        group.to_excel(out, index=False, engine='openpyxl')
        count += 1
        print(f'  [{count}] {name}: {len(group)} rows -> {out}')
    print(f'Split into {count} files in {output_dir}/')
    return count


def format_excel(input_file, output_file=None, header_color='#4472C4'):
    '''Apply header formatting and auto-width to an Excel file.'''
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = load_workbook(input_file)
    ws = wb.active
    header_fill = PatternFill(
        start_color=header_color.replace('#', ''),
        end_color=header_color.replace('#', ''),
        fill_type='solid'
    )
    header_font = Font(bold=True, color='FFFFFF')
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center')
    for col in ws.columns:
        max_len = max(len(str(c.value or '')) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 50)
    if output_file is None:
        base, ext = os.path.splitext(input_file)
        output_file = f'{base}_formatted{ext}'
    wb.save(output_file)
    print(f'Formatted: {input_file} -> {output_file}')
    return output_file


def convert_csv_to_excel(input_csv, output_xlsx=None):
    '''Convert CSV file(s) to Excel format.'''
    import pandas as pd
    files = [input_csv] if '*' not in input_csv else glob.glob(input_csv)
    for f in files:
        df = pd.read_csv(f, encoding='utf-8-sig')
        out = output_xlsx if output_xlsx else os.path.splitext(f)[0] + '.xlsx'
        df.to_excel(out, index=False, engine='openpyxl')
        print(f'Converted: {f} -> {out} ({len(df)} rows)')


# Demo: generate sample data and show it works
if __name__ == '__main__':
    import pandas as pd
    os.makedirs('_demo_output', exist_ok=True)
    
    # Create sample sales data
    dept_data = {
        'Name': ['Alice', 'Bob', 'Charlie', 'Diana', 'Eve', 'Frank'],
        'Department': ['Sales', 'Engineering', 'Sales', 'Marketing', 'Engineering', 'Marketing'],
        'Revenue': [12000, 8500, 15000, 9200, 11000, 7800],
        'Month': ['Jan', 'Jan', 'Jan', 'Jan', 'Jan', 'Jan']
    }
    df = pd.DataFrame(dept_data)
    sample_file = '_demo_output/sales_data.xlsx'
    df.to_excel(sample_file, index=False, engine='openpyxl')
    print(f'Created sample: {sample_file}')
    
    # Test merge
    df2 = df.copy()
    df2['Month'] = ['Feb'] * len(df2)
    df2.to_excel('_demo_output/sales_feb.xlsx', index=False, engine='openpyxl')
    merge_excel_files('_demo_output/sales_*.xlsx', '_demo_output/merged.xlsx')
    
    # Test split
    split_excel_by_column(sample_file, 'Department')
    
    # Test format
    format_excel(sample_file)
    
    # Test csv conversion
    df.to_csv('_demo_output/sales_data.csv', index=False)
    convert_csv_to_excel('_demo_output/sales_data.csv')
    
    print('\\nAll demos completed successfully!')
    print('Output files are in _demo_output/')
