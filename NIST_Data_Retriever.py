import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
import os
import time
import datetime
from datetime import datetime
import re
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.worksheet.dimensions import ColumnDimension

def is_valid_cas(cas):
    # Check if a string matches the standard CAS number format: NNNNNN-NN-N
    if isinstance(cas, str):
        return bool(re.match(r'^\d{2,7}-\d{2}-\d$', cas.strip()))
    return False

def main():
    # GUI setup
    root = tk.Tk()
    root.withdraw()

    # File selection
    file1_path = filedialog.askopenfilename(title="Select first file (Working File)", filetypes=[("All files", "*.csv *.txt *.xlsx")])
    file2_path = filedialog.askopenfilename(title="Select second file (NIST Library)", filetypes=[("All files", "*.csv *.txt *.xlsx")])

    if not file1_path or not file2_path:
        messagebox.showerror("Error", "You must select two files.")
        return

    print("-"*150)
    print(f"File 1 (working): {file1_path}")
    print(f"File 2 (NIST): {file2_path}")
    print("-"*150)
    print(f"Loading files... ", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))

    # Load files
    def read_file(path):
        ext = os.path.splitext(path)[-1].lower()
        if ext == '.xlsx':
            return pd.read_excel(path, engine='openpyxl')
        elif ext in ['.csv', '.txt']:
            return pd.read_csv(path, sep=None, engine='python')
        else:
            raise ValueError(f"Unsupported file format: {ext}")

    try:
        df1 = read_file(file1_path)
        df2 = read_file(file2_path)
        print(f"Files loaded.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
        print("-"*150)
    except Exception as e:
        messagebox.showerror("Error", f"Failed to load files: {e}")
        return

    start_time = time.time()
    print("-"*150)
    print("Starting NIST data retrieval. It will take a while...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    print("-"*150)

    # Check for 'Name' column
    if 'Name' not in df1.columns or 'Name' not in df2.columns:
        messagebox.showerror("Error", "'Name' column must be present in both files.")
        return

    print("'Name' column found in both files. Proceeding...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    print("-"*150)
    
    # Create lookup dictionary from NIST
    nist_lookup = df2.set_index('Name', drop=False)
    print("Dictionary with NIST data created.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    print("-"*150)

    # Add or use existing 'InChIKey' column
    if 'InChIKey' not in df1.columns:
        df1.insert(df1.columns.get_loc('Name') + 1, 'InChIKey', "")

    # Add or use existing RI columns
    if 'R.I. delta' in df1.columns:
        delta_index = df1.columns.get_loc('R.I. delta') + 1
        if 'RI_Semi-Std_NP' not in df1.columns:
            df1.insert(delta_index, 'RI_Semi-Std_NP', "")
        if 'RI_Std_NP' not in df1.columns:
            df1.insert(delta_index + 1, 'RI_Std_NP', "")
        if 'RI_AI' not in df1.columns:
            df1.insert(delta_index + 2, 'RI_AI', "")
    else:
        print("Warning: 'R.I. delta' column not found. RI fields will be added at the end.")
        print("-"*150)
        if 'RI_Semi-Std_NP' not in df1.columns:
            df1['RI_Semi-Std_NP'] = ""
        if 'RI_Std_NP' not in df1.columns:
            df1['RI_Std_NP'] = ""
        if 'RI_AI' not in df1.columns:
            df1['RI_AI'] = ""

    # Fill in missing fields from NIST
    print(f"Retrieving data from NIST file...", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    for idx, row in df1.iterrows():
        name = row['Name']
        if 'Feature' in str(name):
            continue  # Skip rows where 'Name' contains 'Feature'
        if name not in nist_lookup.index:
            continue  # No match in NIST   

        nist_row = nist_lookup.loc[name]

        # InChIKey
        if pd.isna(row.get('InChIKey')) or row.get('InChIKey') == "":
            df1.at[idx, 'InChIKey'] = nist_row.get('InChIKey', "")

        # RI columns
        if pd.isna(row.get('RI_Semi-Std_NP')) or row.get('RI_Semi-Std_NP') == "":
            df1.at[idx, 'RI_Semi-Std_NP'] = nist_row.get('RI', "")
        if pd.isna(row.get('RI_Std_NP')) or row.get('RI_Std_NP') == "":
            df1.at[idx, 'RI_Std_NP'] = nist_row.get('RI StdNP', "")
        if pd.isna(row.get('RI_AI')) or row.get('RI_AI') == "":
            df1.at[idx, 'RI_AI'] = nist_row.get('RI AI Semi-StdNP', "")

        # Fill missing CAS, Formula, M.W.
        cas_value = row.get('CAS')
        if 'CAS' in df1.columns and (pd.isna(cas_value) or not is_valid_cas(cas_value)):
            df1.at[idx, 'CAS'] = nist_row.get('CAS Number', "")
        if 'Formula' in df1.columns and (pd.isna(row.get('Formula')) or row.get('Formula') == ""):
            df1.at[idx, 'Formula'] = nist_row.get('Formula', "")
        if 'M.W.' in df1.columns and (pd.isna(row.get('M.W.')) or row.get('M.W.') == ""):
            df1.at[idx, 'M.W.'] = nist_row.get('Mw', "")

    print(f"Done retrieving data from NIST file.", datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    print("-"*150)

    # Format output Excel file
    def apply_excel_formatting(file_path, cutoff_value):
        wb = openpyxl.load_workbook(file_path)
        ws = wb.active

        # Create fills
        fills = {
            "pale_yellow": PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid"),
            "pale_blue": PatternFill(start_color="CCFFFF", end_color="CCFFFF", fill_type="solid"),
            "pale_orange": PatternFill(start_color="FFE5CC", end_color="FFE5CC", fill_type="solid"),
            "pale_fuchsia": PatternFill(start_color="FFCCE5", end_color="FFCCE5", fill_type="solid"),
            "pale_red": PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid"),
            "light_grey": PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid"),
            "dark_grey": PatternFill(start_color="FF808080", end_color="FF808080", fill_type="solid"),
            "deep_yellow": PatternFill(start_color="FFD966", end_color="FFD966", fill_type="solid"),
            "green": PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        }

        # Map of column header to fill
        col_color_map = {
            "ID": "pale_yellow",
            "Med RT1 (sec)": "pale_blue",
            "Med RT2 (sec)": "pale_blue",
            "R.I. calc": "pale_orange",
            "DN": "pale_fuchsia",
            "DF (%)": "pale_fuchsia",
            "Samples": "pale_red",
            "Base mass": "light_grey"
        }

        # Find header row and build column index
        header = [cell.value for cell in ws[1]]
        col_idx = {col: idx + 1 for idx, col in enumerate(header)}

        # Highlight full columns based on header
        for colname, fillkey in col_color_map.items():
            if colname in col_idx:
                col_letter = openpyxl.utils.get_column_letter(col_idx[colname])
                for row in range(1, ws.max_row + 1):
                    ws[f"{col_letter}{row}"].fill = fills[fillkey]
        
        # Prevent Excel from converting CAS# to date/time
        if "CAS" in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx["CAS"])
            for row in range(2, ws.max_row + 1):
                cell = ws[f"{col_letter}{row}"]
                cell.number_format = "@"
        if "CAS_PubChem" in col_idx:
            col_letter = openpyxl.utils.get_column_letter(col_idx["CAS"])
            for row in range(2, ws.max_row + 1):
                cell = ws[f"{col_letter}{row}"]
                cell.number_format = "@"

        # Headers alignment and row height
        for cell in ws[1]:
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws.row_dimensions[1].height = 60

        # Freeze top row
        ws.freeze_panes = "A2"

        # Set zoom level to 80%
        ws.sheet_view.zoomScale = 80

        # Set column widths safely
        for cols, width in [
            (["Merged features", "Concerns", "Edited", "EDIT", "Quality", "Duplicate", "Delete", "Source",
            "QM vs. BM", "Priority", "Ranking", "CL Sync2D", "CL", "RI Est, RI AI", "CommonName",
            "TargetHit", "NormanHit", "Priority_1", "Priority_2", "Priority_3", "Priority_4", "Samples"], 2.8),
            (["Quant mass", "Base mass", "Int(QM):Int(BM) (%)", "DN", "DN blanks", "DN UMU blanks",
            "DF (%)", "DF blanks (%)", "DF UMU blanks (%)", "DN CZ", "DF CZ (%)", "DN EE", "DF EE (%)",
            "DN IT", "DF IT (%)", "DN NL", "DF NL (%)", "DN PT", "DF PT (%)", "DN SI", "DF SI (%)",
            "DN UK", "DF UK (%)", "DN unknowns", "DF unknowns (%)", "Med RT2 (sec)", "Min RT2 (sec)",
            "Mean RT2 (sec)", "Max RT2 (sec)", "%RSD RT1", "%RSD RT2"], 4.6),
            (["0 count", "M.W.", "Similarity", "Reverse", "Probability (%)", "R.I. delta"], 5),
            (["R.I. calc", "R.I. lib", "RI_Semi-Std_NP", "RI_Std_NP", "RI_AI"], 6),
            (["Med RT1 (sec)", "Min RT1 (sec)", "Mean RT1 (sec)", "Max RT1 (sec)"], 8),
            (["Name", "Class Sync2D", "Lib. search review", "Reason"], 52)
        ]:
            for col in cols:
                if col in col_idx:
                    col_letter = openpyxl.utils.get_column_letter(col_idx[col])
                    ws.column_dimensions[col_letter].width = width

        # Auto-adjust selected columns (approximate by content length)
        auto_cols = ["ID", "Area ave.", "Formula", "CAS", "CAS_PubChem", "CAS_Consensus", "R.I. source", "Keep", "Classifications", "LOD", 
                     "Class", "Area_Mean(UMU blanks)", "Area_Mean(Samples)", "Area_Mean_Ratio(UMU)", "Area_Median(Samples)", "Area_Median(UMU blanks)", 
                    "Area_Median_Ratio(UMU)", "Area_Median(FB)", "Area_Median_Ratio(FB)"]
        # Safely round 'Area ave.' column if it exists
        if "Area ave." in df1.columns:
            try:
                df1["Area ave."] = pd.to_numeric(df1["Area ave."], errors="coerce").round(0).astype("Int64")
            except Exception as e:
                print(f"Warning: Could not round 'Area ave.': {e}")
                print("!"*150)
        for col in auto_cols:
            if col in col_idx:
                col_letter = openpyxl.utils.get_column_letter(col_idx[col])
                max_length = 0
                for row in ws.iter_rows(min_row=2, min_col=col_idx[col], max_col=col_idx[col]):
                    for cell in row:
                        try:
                            if cell.value:
                                max_length = max(max_length, len(str(cell.value)))
                        except:
                            pass
                adjusted_width = min(max_length + 2, 100)
                ws.column_dimensions[col_letter].width = adjusted_width

        # Priority column
        if "Priority" in col_idx:
            col = openpyxl.utils.get_column_letter(col_idx["Priority"])
            ws.conditional_formatting.add(f"{col}2:{col}{ws.max_row}", ColorScaleRule(
                start_type='num', start_value=0, start_color='F8696B',
                mid_type='num', mid_value=1, mid_color='FFEB84',
                end_type='num', end_value=2, end_color='63BE7B'))

        # Ranking column
        if "Ranking" in col_idx:
            col = openpyxl.utils.get_column_letter(col_idx["Ranking"])
            ws.conditional_formatting.add(f"{col}2:{col}{ws.max_row}", ColorScaleRule(
                start_type='num', start_value=0, start_color='F8696B',
                mid_type='num', mid_value=1, mid_color='FFEB84',
                end_type='num', end_value=2, end_color='63BE7B'))

        # Values after “Samples”
        if "Samples" in col_idx:
            start_col = col_idx["Samples"] + 1
            for col in range(start_col, ws.max_column + 1):
                col_letter = openpyxl.utils.get_column_letter(col)
                header_value = ws[f"{col_letter}1"].value
                if header_value is None:
                    continue
                range_str = f"{col_letter}2:{col_letter}{ws.max_row}"
                # 0 → grey
                ws.conditional_formatting.add(range_str, CellIsRule(operator='equal', formula=['0'], fill=fills["dark_grey"]))
                # -cutoff → deep yellow
                ws.conditional_formatting.add(range_str, CellIsRule(operator='equal', formula=[str(cutoff_value)], fill=fills["deep_yellow"]))
                ws.conditional_formatting.add(range_str, CellIsRule(operator='lessThan', formula=['0'], fill=fills["deep_yellow"]))
                # > 0 → green
                ws.conditional_formatting.add(range_str, CellIsRule(operator='greaterThan', formula=['0'], fill=fills["green"]))

        # Save workbook
        wb.save(file_path)
        print(f"Formatting applied and saved to: {file_path}")
        print(150 * "-")

    # Save results
    if file1_path:
        print(f"Writing data to the output file...")
        base, ext = os.path.splitext(file1_path)
        processed_path = f"{base}_NISTed.xlsx"
        df1.to_excel(processed_path, index=False, engine='openpyxl')

        # Apply formatting
        apply_excel_formatting(processed_path, cutoff_value=-18250)

        print(f"Processed data saved to: {processed_path}")
        print(150*"-")
    else:
        print(150*"!")
        print("No file selected.")
        print(150*"!")

    elapsed = time.time() - start_time
    print(f"Processing completed in {elapsed:.2f} seconds.")
    print("-"*150)
    print("-"*150)

if __name__ == "__main__":
    main()
