# NIST_Data_Retriever.py

## Description

`NIST_Data_Retriever.py` is designed to enrich a working analytical dataset with metadata retrieved from a NIST library dataset. The script performs row-wise matching based on compound names and fills missing chemical identifiers and physicochemical properties such as:

- InChIKey
- Retention indices (RI)
- CAS number
- Molecular formula
- Molecular weight.

The script also formats the output Excel file for downstream inspection and reporting.

## What does the script do

The script does the following:

1. Loads input files via GUI selection. A file selection dialog is opened, allowing the user to select a `.xlsx`, `.csv`, or `.txt` working and NIST library files for processing.
2. Input validation. Verifies that both files contain a "Name" column. If missing, the execution stops with error.
3. Creation of NIST lookup table:

- Converts the NIST dataset into a dictionary-like structure `nist_lookup = df2.set_index('Name', drop=False)`.
- Enables fast exact matching by compound name.

4. Column preparation in working file.

- InChIKey column. If `"InChIKey"` does not exist, it is inserted immediately after `"Name"`.
- Retention Index columns. If `"R.I. delta"` exists, inserts the following columns after it: `"RI_Semi-Std_NP", "RI_Std_NP", "RI_AI"`. If not, these columns are appended at the end.

5. Data retrieval from NIST. For each row in the working file, the script uses exact match on `"Name"` and skips rows where `"Name"` contains `"Feature"` or no match is found in NIST.

- InChIKey is filled only if missing or empty in working file. Source column in NIST: `"InChIKey"`.
- Retention indices filling: `"RI_Semi-Std_NP" ← "RI"`, `"RI_Std_NP" ← "RI StdNP"`, `"RI_AI" ← "RI AI Semi-StdNP"`. Only filled if target cells are empty.
- CAS number validation and filling: Uses is_valid_cas() in valid format `NNNNNN-NN-N`; if invalid or missing, replaced with `"CAS Number"` from NIST.
- Formula and molecular weight: `"Formula"` ← `"Formula"`, `"M.W."` ← `"Mw"`; only filled when missing.

6. Exports results to Excel. Output file is saved as `InitialFilename_NISTed.xlsx`.
7. Excel formatting. The script applies extensive formatting using `openpyxl`, e.g., column coloring and sizing.

## Prerequisites

Before using the script, several applications/tools have to be installed:

1. Visual Studio Code; https://code.visualstudio.com/download.
2. Python 3; https://www.python.org/downloads/windows/.
3. Python Extension in Visual Studio Code > Extensions (`Ctrl + Shift + X`) > Search “python” > Press `Install`.

Then, the required packages, i.e. `pandas` and `openpyxl`, must be installed as follows:
Visual Studio Code > Terminal > New Terminal > In terminal, type `pip install pandas openpyxl` > Press `Enter`.

## How to use the script

To use the script, the following steps must be executed:

1. Run the script:

- Right mouse click anywhere in Visual Studio Code script file > Run Python > Run Python File in Terminal or press `play` button in the top-right corner.

2. Select input files:

- A file dialog window will appear
- Select `.xlsx`, `.csv`, or `.txt` files
- Click `Open`.

## Notes and recommendations

**Input data requirements**

1. Working file (File 1) - Mandatory column:

- `"Name"` (used as primary matching key)
- Strongly recommended columns: `"InChIKey", "CAS", "Formula", "M.W.", "R.I. delta"` (for structured RI insertion).

2. NIST library file (File 2) - Mandatory column:

- `"Name"`
- Required for enrichment: `"InChIKey", "RI", "RI StdNP", "RI AI Semi-StdNP", "CAS Number", "Formula", "Mw"`.

**NB!** The script does not perform fuzzy matching, hence, ensure consistent naming between datasets. Exact-match dependency on `"Name"`.

## License

[![MIT License](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/license/mit)

Intended for academic and research use.
