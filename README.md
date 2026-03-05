# 📄 Bulk PDF Table Extractor

A robust Python pipeline that ingests a directory of PDF files, programmatically extracts tabular data using spatial analysis (bypassing OCR errors), and exports each document to a separate worksheet in a single Excel file.

Designed specifically to automate the tedious data-entry process of moving invoices, reports, and directory listings into spreadsheets.

## ✨ Features
*   **Vector-Based Extraction:** Uses `pdfplumber` to read actual PDF coordinate layers, guaranteeing 100% accuracy on text-based PDFs (no OCR hallucination).
*   **Bulk Processing:** Give it a folder of 100 PDFs, it hands you back one master `.xlsx` file with separate sheets.
*   **Separate Sheets:** Each PDF document gets its own worksheet (e.g., `invoice`, `products`, `employees`) - keeping data structured and organized.
*   **Data Provenance:** Automatically injects metadata columns (`Source_File`, `Source_Page`) so you know exactly where a row of data originated.
*   **Smart Extraction:** Uses lines-based strategy with adjustable tolerances for better table detection on various PDF layouts.
*   **Auto-Cleaning:** Strips stray whitespace and normalizes cell values across all documents.

## 🚀 Usage

**1. Install Dependencies**
```bash
pip install -r requirements.txt
```

**2. Place your PDFs**
Drop all your `.pdf` target files into the automatically generated `input_pdfs/` directory.

**3. Run the Pipeline**
```bash
python extractor.py
```

*Output:* Creates `Master_Extraction.xlsx` with separate sheets for each PDF document.

*To override default paths:*
```bash
python extractor.py -i ./my_custom_folder -o Final_Output.xlsx
```

### Example Output
```
invoice.pdf     → Sheet: "invoice"     (8 rows, 5 columns)
products.pdf    → Sheet: "products"    (8 rows, 7 columns)
employees.pdf   → Sheet: "employees"   (10 rows, 7 columns)
```

## 🛠️ Stack
* Python 3
* `pandas` (Data normalization & transformation)
* `pdfplumber` (Table extraction geometry)
* `openpyxl` (Excel export engine)