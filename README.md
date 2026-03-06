# 📄 Bulk PDF Table Extractor

A production-grade Python pipeline that ingests directories of PDF files, programmatically extracts tabular data using spatial analysis, and consolidates them into a structured Excel workbook.

> **Portfolio Note:** This tool was designed to eliminate manual data entry errors. It prioritizes data integrity (provenance tracking) and engineering robustness (type safety, reproducible environments) over simple script-kiddie automation.

## ✨ Key Features

### 🛡️ Robust Engineering
*   **Vector-Based Precision:** Bypasses OCR to read the PDF's internal coordinate layer, ensuring 100% character accuracy for text-based documents.
*   **Smart Extraction Strategy:** Implements a two-pass algorithm:
    1.  **Line Detection:** Prioritizes explicit table borders for high-structure documents.
    2.  **Spatial Analysis:** Fallback strategy that detects table structures based on text alignment and whitespace for borderless tables.
*   **Edge Case Handling:** Automatically truncates sheet names to meet Excel's 31-character limit and handles filename collisions (e.g., `report_jan_01...` vs `report_jan_02...`) gracefully.
*   **Type Safety:** Fully typed codebase using modern Python type hinting (`typing.List`, `typing.Union`, etc.).

### 📊 Data Integrity
*   **Provenance Tracking:** Automatically injects `Source_File` and `Source_Page` columns into every row, allowing analysts to audit data back to the original PDF.
*   **Auto-Cleaning:** Strips stray whitespace, normalizes cell values, and filters empty rows before they hit the dataset.

### 📦 Reproducibility
*   **Nix Flake Support:** Includes a `flake.nix` file for a purely reproducible development environment, ensuring the tool runs identically on any Linux/macOS machine.

## 🚀 Usage

### Option A: Standard Python (Pip)
1.  **Install Dependencies:**
    ```bash
    pip install -r requirements.txt
    ```
2.  **Run the Pipeline:**
    ```bash
    # Process default 'input_pdfs/' directory
    python extractor.py

    # OR specify custom paths
    python extractor.py -i ./my_invoices -o Monthly_Report.xlsx
    ```

### Option B: Nix (Reproducible)
If you have [Nix](https://nixos.org/) installed, you can enter a pre-configured shell with all dependencies ready:
```bash
nix develop
python extractor.py
```

## 🛠️ Technical Stack
*   **Core Logic:** Python 3.13+ (Typed)
*   **Data Processing:** `pandas` (Normalization & DataFrame manipulation)
*   **PDF Analysis:** `pdfplumber` (Coordinate-based extraction)
*   **Excel Engine:** `openpyxl` (Formatting, pane freezing, style injection)
*   **Infrastructure:** `Nix` (Dependency pinning & environment isolation)

## 📂 Project Structure
```
.
├── extractor.py       # Main pipeline logic (Type-hinted & Documented)
├── flake.nix          # Nix environment definition
├── requirements.txt   # PyPI dependencies
└── README.md          # Documentation
```
