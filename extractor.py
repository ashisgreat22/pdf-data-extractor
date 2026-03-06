import os
import argparse
import pandas as pd
import pdfplumber
from pathlib import Path
from typing import List, Union, Dict
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.worksheet import Worksheet

def extract_tables_from_pdf(pdf_path: Union[str, Path]) -> List[pd.DataFrame]:
    """
    Extracts all tabular data from a given PDF file.
    Returns a list of pandas DataFrames.
    """
    path_obj = Path(pdf_path)
    print(f"[*] Processing: {path_obj.name}")
    tables = []

    try:
        with pdfplumber.open(path_obj) as pdf:
            for i, page in enumerate(pdf.pages):
                # Try multiple extraction strategies for better accuracy
                # Strategy 1: lines-based (better for clear tables)
                extracted = page.extract_table(table_settings={
                    "vertical_strategy": "lines",
                    "horizontal_strategy": "lines",
                    "intersection_y_tolerance": 10,
                    "intersection_x_tolerance": 10,
                    "min_words_vertical": 3,
                })

                # Fallback to text-based if lines didn't work well
                if not extracted or all(len(row) < 2 for row in extracted):
                    extracted = page.extract_table(table_settings={
                        "vertical_strategy": "text",
                        "horizontal_strategy": "text",
                        "intersection_y_tolerance": 10,
                        "intersection_x_tolerance": 10,
                    })

                if extracted:
                    # Clean out empty rows
                    cleaned_table = []
                    for row in extracted:
                        # Remove rows that are completely empty
                        if any(cell and str(cell).strip() for cell in row):
                            # Clean cell values - strip whitespace
                            cleaned_row = [str(cell).strip() if cell else "" for cell in row]
                            cleaned_table.append(cleaned_row)

                    if cleaned_table:
                        # Assume first row is header
                        df = pd.DataFrame(cleaned_table[1:], columns=cleaned_table[0])
                        # Add metadata for tracking
                        df['Source_File'] = path_obj.name
                        df['Source_Page'] = i + 1
                        tables.append(df)

        return tables
    except Exception as e:
        print(f"[!] Error processing {path_obj}: {e}")
        return []

def make_unique_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Rename duplicate columns to make them unique."""
    cols = df.columns.tolist()
    seen: Dict[str, int] = {}
    new_cols = []

    for col in cols:
        if col in seen:
            seen[col] += 1
            new_col = f"{col}_{seen[col]}"
        else:
            seen[col] = 0
            new_col = col
        new_cols.append(new_col)

    df.columns = new_cols
    return df

def format_excel_workbook(output_file: Union[str, Path]) -> None:
    """
    Apply professional formatting to the Excel file:
    - Freeze top row (headers stay visible when scrolling)
    - Bold headers
    - Auto-adjust column widths based on content
    """
    print("[*] Applying Excel formatting...")

    wb = load_workbook(output_file)

    for sheet_name in wb.sheetnames:
        ws: Worksheet = wb[sheet_name]

        # Freeze top row
        ws.freeze_panes = 'A2'

        # Bold headers (row 1)
        header_font = Font(bold=True, size=12, color="FFFFFF")
        header_fill = PatternFill(start_color="4A90E2", end_color="4A90E2", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")

        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment

        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter

            for cell in column:
                try:
                    if cell.value:
                        cell_length = len(str(cell.value))
                        if cell_length > max_length:
                            max_length = cell_length
                except Exception:
                    pass

            # Set width with some padding (max 50 to prevent overly wide columns)
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width

        # Add alternating row colors for better readability (optional)
        for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row)):
            fill = PatternFill(start_color="FFFFFF" if row_idx % 2 == 0 else "F8F9FA",
                            end_color="FFFFFF" if row_idx % 2 == 0 else "F8F9FA",
                            fill_type="solid")
            for cell in row:
                cell.fill = fill

    wb.save(output_file)
    print("[*] Excel formatting applied: frozen headers, bold headers, auto-widths")

def generate_safe_sheet_name(base_name: str, existing_names: List[str]) -> str:
    """
    Generates an Excel-safe sheet name (max 31 chars) and ensures uniqueness.
    """
    # Excel max length is 31
    # We reserve 3 chars for potential suffix " (N)" or "_N" if needed, though strictly we might just cut off.
    # Simple truncation to start
    truncated = base_name[:31]
    
    if truncated not in existing_names:
        return truncated
    
    # If collision, we need to shorten and append a number
    # Try appending _1, _2 until unique
    counter = 1
    while True:
        suffix = f"_{counter}"
        # Ensure we have space for suffix
        allowed_len = 31 - len(suffix)
        candidate = base_name[:allowed_len] + suffix
        if candidate not in existing_names:
            return candidate
        counter += 1

def process_directory(input_dir: Union[str, Path], output_file: Union[str, Path]) -> None:
    """
    Scan directory for PDFs, extract tables, and write to separate Excel sheets.
    """
    input_path = Path(input_dir)
    if not input_path.exists():
        print(f"[!] Input directory '{input_dir}' not found.")
        return

    # Use pathlib for globbing
    pdf_files = list(input_path.glob("*.pdf"))
    if not pdf_files:
        print(f"[-] No PDF files found in '{input_dir}'.")
        return

    print(f"[*] Found {len(pdf_files)} PDF files. Initiating extraction pipeline...")

    # Dictionary to store DataFrames by sheet name
    sheets: Dict[str, pd.DataFrame] = {}
    total_rows = 0

    for pdf_path in pdf_files:
        df_list = extract_tables_from_pdf(pdf_path)

        if df_list:
            base_name = pdf_path.stem
            
            # If multiple tables in one PDF
            if len(df_list) > 1:
                for idx, df in enumerate(df_list):
                    raw_name = f"{base_name}_{idx+1}"
                    sheet_name = generate_safe_sheet_name(raw_name, list(sheets.keys()))
                    sheets[sheet_name] = df
                    total_rows += len(df)
            else:
                sheet_name = generate_safe_sheet_name(base_name, list(sheets.keys()))
                sheets[sheet_name] = df_list[0]
                total_rows += len(df_list[0])

    if not sheets:
        print("[-] No tabular data could be extracted from the provided files.")
        return

    # Export each DataFrame to a separate sheet in the Excel file
    print(f"[*] Writing {len(sheets)} sheets to Excel file...")

    try:
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            for sheet_name, df in sheets.items():
                # Clean data before export
                for col in df.columns:
                    if df[col].dtype == object:
                        df[col] = df[col].apply(lambda x: str(x).strip() if pd.notnull(x) else x)
                df.to_excel(writer, sheet_name=sheet_name, index=False)

        # Apply professional formatting after pandas writes the file
        format_excel_workbook(output_file)

        print(f"[SUCCESS] Pipeline complete. Data exported to {output_file}")
        print(f"          Total rows extracted: {total_rows}")
        print(f"          Sheets created: {list(sheets.keys())}")

    except Exception as e:
        print(f"[!] Error during export phase: {e}")
        import traceback
        traceback.print_exc()

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description="Extract and normalize tabular data from bulk PDFs into Excel.")
    parser.add_argument('-i', '--input', default='./input_pdfs', help="Directory containing source PDFs")
    parser.add_argument('-o', '--output', default='Master_Extraction.xlsx', help="Path for the output Excel file")
    
    args = parser.parse_args()
    
    # Ensure input dir exists for the user
    os.makedirs(args.input, exist_ok=True)
    
    process_directory(args.input, args.output)
