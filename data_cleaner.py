
import pandas as pd
import os
import re
from typing import List, Tuple, Optional

def _is_potential_header(row: pd.Series, non_null_threshold: float = 0.5, string_threshold: float = 0.5) -> bool:
    """Check if a row is a potential header."""
    if row.isnull().all():
        return False
    
    non_null_count = row.notna().sum()
    if (non_null_count / len(row)) < non_null_threshold:
        return False
    
    string_cells = 0
    for cell in row.dropna():
        if isinstance(cell, str) and not cell.isnumeric():
            string_cells += 1
    
    if non_null_count > 0 and (string_cells / non_null_count) >= string_threshold:
        return True
    
    return False

def _find_header_row_index(df: pd.DataFrame, max_rows_to_check: int = 20) -> Optional[int]:
    """Identify the header row index."""
    for i, row in df.head(max_rows_to_check).iterrows():
        if _is_potential_header(row):
            return i
    return None

def _clean_column_name(name: str) -> str:
    """Clean a single column name according to the specified rules."""
    if not isinstance(name, str):
        name = str(name)
    
    name = name.strip().lower()
    name = name.replace('%', 'percent')
    name = re.sub(r'[\s\(\)]+', '_', name)  # Replace spaces and parentheses with underscore
    name = re.sub(r'[^a-z0-9_]+', '', name) # Remove special characters except underscore
    name = re.sub(r'__+', '_', name)        # Replace multiple underscores with single
    name = name.strip('_')
    
    return name

def _get_unique_column_names(columns: List[str]) -> List[str]:
    """Ensure all column names are unique."""
    seen = {}
    new_columns = []
    for col in columns:
        if col in seen:
            seen[col] += 1
            new_columns.append(f"{col}_{seen[col]}")
        else:
            seen[col] = 0
            new_columns.append(col)
    return new_columns

def _get_output_filename(sheet_title: str) -> str:
    """Generate a clean CSV filename from a sheet title."""
    clean_title = sheet_title.strip().lower()
    clean_title = re.sub(r'\s+', '_', clean_title)
    clean_title = re.sub(r'[^a-z0-9_]+', '', clean_title)
    return f"{clean_title}.csv"

import glob

def clean_excel_to_csv(input_path: str, output_folder: str, state_name: str):
    """
    Cleans an Excel file by processing each valid sheet into a clean CSV file.

    Args:
        input_path (str): The file path for the input Excel workbook.
        output_folder (str): The base folder where the cleaned CSV files will be saved.
        state_name (str): The name of the state, used to create a subfolder.
    """
    state_output_folder = os.path.join(output_folder, state_name)
    if not os.path.exists(state_output_folder):
        os.makedirs(state_output_folder)
        print(f"Created output folder: {state_output_folder}")

    try:
        xls = pd.ExcelFile(input_path, engine='openpyxl')
    except FileNotFoundError:
        print(f"Error: Input file not found at {input_path}")
        return
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return

    sheets_to_ignore = ['introduction', 'dictionary', 'note', 'metadata', 'summary']

    for sheet_name in xls.sheet_names:
        print(f"--- Processing sheet: '{sheet_name}' for file {os.path.basename(input_path)} ---")

        if any(keyword in sheet_name.lower() for keyword in sheets_to_ignore):
            print("Skipping sheet based on ignore list.")
            continue

        df = pd.read_excel(xls, sheet_name=sheet_name, header=None)

        if df.empty:
            print("Skipping empty sheet.")
            continue

        # 1. Header Detection
        header_index = _find_header_row_index(df)
        
        if header_index is None:
            print("No valid header row found. Skipping sheet.")
            continue
        
        print(f"Header row detected at index: {header_index}")

        # 2. Multi-row Header Handling
        header_rows = 1
        headers = df.iloc[header_index].copy()
        
        # Check if the next row is also part of the header
        if header_index + 1 < len(df):
            next_row = df.iloc[header_index + 1]
            if _is_potential_header(next_row, string_threshold=0.3):
                print("Multi-row header detected.")
                header_rows = 2
                # Forward-fill top header for merged cells
                headers.ffill(inplace=True)
                
                combined_headers = []
                for i, top_val in enumerate(headers):
                    bottom_val = next_row.iloc[i]
                    top_str = str(top_val) if pd.notna(top_val) else ''
                    bottom_str = str(bottom_val) if pd.notna(bottom_val) else ''
                    
                    # Combine, remove duplicate words, and clean up
                    combined = f"{top_str}_{bottom_str}"
                    parts = combined.split('_')
                    unique_parts = []
                    for part in parts:
                        if part and part not in unique_parts:
                            unique_parts.append(part)
                    
                    combined_headers.append("_".join(unique_parts))
                headers = combined_headers
        
        # 3. Column Cleaning
        cleaned_headers = [_clean_column_name(h) for h in headers]
        unique_headers = _get_unique_column_names(cleaned_headers)
        
        # 4. Set Data and Headers
        df.columns = unique_headers
        df = df.iloc[header_index + header_rows:].reset_index(drop=True)

        # 5. Remove Structural Noise
        # Drop fully empty columns and rows
        df.dropna(axis=1, how='all', inplace=True)
        df.dropna(axis=0, how='all', inplace=True)
        
        # Remove rows with noise keywords
        noise_patterns = ['note:', 'source:', 'data captured', r'https?://']
        for pattern in noise_patterns:
            # Check each cell in the row for the pattern
            mask = df.apply(lambda row: row.astype(str).str.contains(pattern, case=False, na=False).any(), axis=1)
            df = df[~mask]
        
        # Remove footer rows (high null percentage at the bottom)
        last_valid_index = -1
        for i in range(len(df) - 1, -1, -1):
            row = df.iloc[i]
            null_percentage = row.isnull().sum() / len(row)
            if null_percentage < 0.7:
                last_valid_index = i
                break
        
        if last_valid_index != -1:
            df = df.iloc[:last_valid_index + 1]

        if df.empty:
            print("Sheet is empty after cleaning. Skipping.")
            continue

        # 6. Output to CSV
        output_filename = _get_output_filename(sheet_name)
        output_path = os.path.join(state_output_folder, output_filename)
        
        df.to_csv(output_path, index=False)
        print(f"Successfully saved cleaned data to '{output_path}'")


if __name__ == '__main__':
    # Define base input and output paths
    BASE_INPUT_FOLDER = 'Raw_data'
    BASE_OUTPUT_FOLDER = 'cleaned_data'

    # Find all state directories
    state_folders = [f for f in os.scandir(BASE_INPUT_FOLDER) if f.is_dir()]

    for state_dir in state_folders:
        state_name = state_dir.name
        print(f"\n===== Processing state: {state_name} =====")
        
        # Find all excel files in the state directory
        excel_files = glob.glob(os.path.join(state_dir.path, '*.xlsx')) + \
                      glob.glob(os.path.join(state_dir.path, '*.xls'))

        if not excel_files:
            print(f"No Excel files found for {state_name}.")
            continue
            
        for excel_path in excel_files:
            print(f"\nStarting cleaning process for '{excel_path}'...")
            clean_excel_to_csv(excel_path, BASE_OUTPUT_FOLDER, state_name)

    print("\n===== All states processed. Cleaning process finished. =====")
