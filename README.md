# Lab Tools

An Excel add-in, backed by Python, that fills spreadsheets with results parsed from Gaussian and ORCA output files.

## Features
- **Extract Data:** finds the matching output files and writes energies and formulas into the active sheet
- **Multithreaded parsing with a persistent cache:** unchanged files are not read again
- **Input file generation:** writes ORCA and Gaussian input files from existing results
- **SI tables:** builds Word tables of structures and thermochemistry
- **GaussView mode:** double-click a name to open its structure

## Setup (Windows, desktop Excel)
1. Build the add-in: `python build_addin.py` (needs xlwings and pywin32, with Excel's
   "Trust access to the VBA project object model" turned on).
2. Build the portable Python: `python installer/support/build_runtime.py`
3. Run `installer/install_labtools.bat`.

## Command line
`python extract_data.py --workbook X.xlsx --logs DIR --out Y.xlsx`

## Tests
`python tests/test_all.py` (needs openpyxl)

All names and values in the tests are placeholders.
