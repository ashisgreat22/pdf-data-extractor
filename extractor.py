import os
import argparse
import pandas as pd
import pdfplumber
import glob

def extract_tables_from_pdf(pdf_path):
    """
    Extracts all tabular data from a given PDF file.
    Returns a list of pandas DataFrames.
    """
    print(f"[*] Processing: {os.path.basename(pdf_path)}")
    tables = []

    try:
        with pdfplumber.open(pdf_path) as pdf:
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
                        df = pd.DataFrame(cleaned_table[1:], columns=cleaned_table[0])
                        # Add metadata for tracking
                        df['Source_File'] = os.path.basename(pdf_path)
                        df['Source_Page'] = i + 1
                        tables.append(df)

        return tables
    except Exception as e:
        print(f"[!] Error processing {pdf_path}: {e}")
        return []

def make_unique_columns(df):
    """Rename duplicate columns to make them unique."""
    cols = df.columns.tolist()
    seen = {}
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

def process_directory(input_dir, output_file):
    """
    Scan directory for PDFs, extract tables, and write to separate Excel sheets.
    """
    if not os.path.exists(input_dir):
        print(f"[!] Input directory '{input_dir}' not found.")
        return

    pdf_files = glob.glob(os.path.join(input_dir, "*.pdf"))
    if not pdf_files:
        print(f"[-] No PDF files found in '{input_dir}'.")
        return

    print(f"[*] Found {len(pdf_files)} PDF files. Initiating extraction pipeline...")

    # Dictionary to store DataFrames by sheet name
    sheets = {}
    total_rows = 0

    for pdf_path in pdf_files:
        df_list = extract_tables_from_pdf(pdf_path)

        if df_list:
            # Create sheet name from filename (remove .pdf extension)
            sheet_name = os.path.basename(pdf_path).replace('.pdf', '')

            # If multiple tables in one PDF, create separate sheets
            if len(df_list) > 1:
                for idx, df in enumerate(df_list):
                    sheet_name_with_num = f"{sheet_name}_{idx+1}"
                    sheets[sheet_name_with_num] = df
                    total_rows += len(df)
            else:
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
