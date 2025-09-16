

# editor.py now contains only core Excel data handling functions (no GUI logic)
import pandas as pd

def load_excel_file(file_path):
    """Load an Excel file and return the sheet names."""
    excel_file = pd.ExcelFile(file_path)
    return excel_file, excel_file.sheet_names

def load_sheet(excel_file, sheet_name):
    """Load a sheet from an Excel file as a DataFrame."""
    return excel_file.parse(sheet_name)

def search_rows(df, column, value):
    """Search for rows in a DataFrame where column contains value (case-insensitive)."""
    return df[df[column].astype(str).str.contains(value, case=False, na=False)]

def update_row(df, idx, new_data):
    """Update a row in a DataFrame at index idx with new_data (dict of column: value)."""
    for col, val in new_data.items():
        df.at[idx, col] = val
    return df

def save_sheet_to_excel(df, file_path, sheet_name):
    """Save a DataFrame to an Excel file, replacing the given sheet."""
    with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)