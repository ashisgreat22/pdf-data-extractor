{
  description = "Bulk PDF Table Extractor - Python pipeline for extracting tabular data from PDFs into Excel";

  inputs = {
    nixpkgs.url = "github:nixos/nixpkgs/nixos-unstable";
    flake-utils.url = "github:numtide/flake-utils";
  };

  outputs = { self, nixpkgs, flake-utils }:
    flake-utils.lib.eachDefaultSystem (system:
      let
        pkgs = nixpkgs.legacyPackages.${system};
        python = pkgs.python3;
        pythonPackages = pkgs.python3Packages;
      in {
        packages.default = python.withPackages (ps: with ps; [
          pandas
          pdfplumber
          openpyxl
        ]);

        devShells.default = pkgs.mkShell {
          buildInputs = [
            (python.withPackages (ps: with ps; [
              pandas
              pdfplumber
              openpyxl
              reportlab
            ]))
            pkgs.chromium
          ];

          shellHook = ''
            echo "📄 PDF Table Extractor - Development Environment"
            echo ""
            echo "Dependencies available:"
            echo "  - Python $(python --version)"
            echo "  - pandas $(python -c "import pandas; print(pandas.__version__)" 2>/dev/null || echo "loaded")"
            echo "  - pdfplumber $(python -c "import pdfplumber; print(pdfplumber.__version__)" 2>/dev/null || echo "loaded")"
            echo "  - openpyxl $(python -c "import openpyxl; print(openpyxl.__version__)" 2>/dev/null || echo "loaded")"
            echo ""
            echo "Usage:"
            echo "  1. Place PDFs in input_pdfs/ directory"
            echo "  2. Run: python extractor.py"
            echo "  3. Output will be Master_Extraction.xlsx"
            echo ""
            echo "Custom paths:"
            echo "  python extractor.py -i ./my_folder -o output.xlsx"
            echo ""
          '';
        };
      }
    );
}
