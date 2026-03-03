# 📄 Bulk PDF Table Extractor

A robust Python pipeline that ingests a directory of PDF files, programmatically extracts tabular data using spatial analysis (bypassing OCR errors), and cleanly merges the output into a single, normalized `Excel` file.

Designed specifically to automate the tedious data-entry process of moving invoices, reports, and directory listings into spreadsheets.

## ✨ Features
*   **Vector-Based Extraction:** Uses `pdfplumber` to read actual PDF coordinate layers, guaranteeing 100% accuracy on text-based PDFs (no OCR hallucination).
*   **Bulk Processing:** Give it a folder of 100 PDFs, it hands you back one master `.xlsx` file.
*   **Data Provenance:** Automatically injects metadata columns (`Source_File`, `Source_Page`) so you know exactly where a row of data originated.
*   **Auto-Cleaning:** Strips stray whitespace and normalizes column headers across multiple documents during the merge phase.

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

*To override default paths:*
```bash
python extractor.py -i ./my_custom_folder -o Final_Output.xlsx
```

## 🛠️ Stack
* Python 3
* `pandas` (Data normalization & transformation)
* `pdfplumber` (Table extraction geometry)
* `openpyxl` (Excel export engine)