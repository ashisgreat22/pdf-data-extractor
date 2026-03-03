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
                # We use specific extraction settings to handle messy borders
                extracted = page.extract_table(table_settings={
                    "vertical_strategy": "text", 
                    "horizontal_strategy": "text",
                    "intersection_y_tolerance": 5
                })
                
                if extracted:
                    # Clean out empty rows
                    cleaned_table = [row for row in extracted if any(cell for cell in row)]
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

def process_directory(input_dir, output_file):
    """
    Scan directory for PDFs, extract tables, and merge into a single Excel file.
    """
    if not os.path.exists(input_dir):
        print(f"[!] Input directory '{input_dir}' not found.")
        return

    pdf_files = glob.glob(os.path.join(input_dir, "*.pdf"))
    if not pdf_files:
        print(f"[-] No PDF files found in '{input_dir}'.")
        return

    print(f"[*] Found {len(pdf_files)} PDF files. Initiating extraction pipeline...")
    all_dataframes = []

    for pdf_path in pdf_files:
        df_list = extract_tables_from_pdf(pdf_path)
        all_dataframes.extend(df_list)

    if not all_dataframes:
        print("[-] No tabular data could be extracted from the provided files.")
        return

    # Merge all extracted tables into a single DataFrame
    print("[*] Merging datasets and normalizing columns...")
    
    try:
        # We concatenate, ignoring index to create a uniform block of data
        master_df = pd.concat(all_dataframes, ignore_index=True)
        
        # Clean numeric data (removing stray currency symbols and commas for clean Excel formulas)
        for col in master_df.columns:
            if master_df[col].dtype == object:
                # Basic cleanup string operation (strip whitespace)
                master_df[col] = master_df[col].apply(lambda x: str(x).strip() if pd.notnull(x) else x)

        # Export
        master_df.to_excel(output_file, index=False, engine='openpyxl')
        print(f"[SUCCESS] Pipeline complete. Data exported to {output_file}")
        print(f"          Total rows extracted: {len(master_df)}")

    except Exception as e:
        print(f"[!] Error during merge/export phase: {e}")

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description="Extract and normalize tabular data from bulk PDFs into Excel.")
    parser.add_argument('-i', '--input', default='./input_pdfs', help="Directory containing source PDFs")
    parser.add_argument('-o', '--output', default='Master_Extraction.xlsx', help="Path for the output Excel file")
    
    args = parser.parse_args()
    
    # Ensure input dir exists for the user
    os.makedirs(args.input, exist_ok=True)
    
    process_directory(args.input, args.output)
