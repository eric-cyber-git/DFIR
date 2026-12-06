"""WinIR v1.0.0 - legacy baseline/target CSV differential analysis. FROZEN.

Preserved unchanged at git tag v1.0.0 and on branch v1-legacy because the
write-up at https://www.eric-cyber.com/labs/windows-ir-differential-triage/
describes this code. Do not add features here.

Superseded by the v2 differential engine under analysis/winir/differential/,
which compares normalized observations rather than CSV columns.

Component: legacy_v1   Version: 1.0.0 (frozen)   See VERSIONING.md
"""

__version__ = "1.0.0"

import re
import pandas as pd
import shutil
import os
import json
import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill

# === STAGE 1: CASE MANAGEMENT ===
def get_next_case_number(case_root_path):
    case_numbers = [int(num) for num in os.listdir(case_root_path)]
    return max(case_numbers) + 1

def create_case_folder_structure(case_root_path, case_number):
    case_path = os.path.join(case_root_path, str(case_number))
    os.mkdir(case_path)
    
    baseline_path = os.path.join(case_path, "Baseline")
    target_path = os.path.join(case_path, "Target")
    output_path = os.path.join(case_path, "Output")
    os.mkdir(output_path)

    return {
        "case": case_path,
        "baseline": baseline_path,
        "target": target_path,
        "output": output_path
    }

# === STAGE 2: FILE PREP ===
def move_case_txt_files(source_folder, dest_folder):
    for file in os.listdir(source_folder):
        if file.endswith('.txt'):
            shutil.move(os.path.join(source_folder, file), dest_folder)

def move_target_and_baseline_files(target_src, target_dest, baseline_src, baseline_dest):
    shutil.move(target_src, target_dest)
    shutil.copytree(baseline_src, baseline_dest)

def rename_files_with_prefix(path, prefix):
    renamed_files = []
    for file in os.listdir(path):
        new_name = f"{prefix}_{file}"
        src = os.path.join(path, file)
        dst = os.path.join(path, new_name)
        os.rename(src, dst)
        renamed_files.append(dst)
    return renamed_files

def move_files_to_output(src_folder, dest_folder):
    for file in os.listdir(src_folder):
        shutil.move(os.path.join(src_folder, file), dest_folder)

# === STAGE 3: CSV MERGE AND CLEAN ===
ILLEGAL_CHARACTERS_RE = re.compile(r'[\000-\010]|[\013-\014]|[\016-\037]')

def merge_csvs_to_excel(output_folder):
    csv_file_path = os.listdir(output_folder)
    csv_data_dict = []

    for file in csv_file_path:
        if not file.endswith(".csv"):
            continue
        formatted_name = file.split(".")[0]
        print(formatted_name)
        df = pd.read_csv(os.path.join(output_folder, file))
        csv_data_dict.append({"Sheet_Name": formatted_name, "Data_Frame": df})

    with pd.ExcelWriter(os.path.join(output_folder, "unified_book.xlsx"), engine="xlsxwriter") as writer:
        for entry in csv_data_dict:
            df_clean = entry["Data_Frame"].map(lambda x: ILLEGAL_CHARACTERS_RE.sub('---', x) if isinstance(x, str) else x)
            df_clean.to_excel(writer, sheet_name=entry["Sheet_Name"], index=False)

# === STAGE 4: CONDITIONAL FORMATTING ===
def find_column_letter(sheet, column_name):
    for cell in sheet[1]:
        if str(cell.value).lstrip("\ufeff") == column_name:
            return cell.column_letter
    raise KeyError(f"no column named '{column_name}' in {sheet.title}")

def build_rule_from_header(xl_workbook, sheet_name, column_name):
    """Build a highlight rule from a column header instead of a fixed letter.

    Third-party tool output (for example Eric Zimmerman's tools) can reorder
    its columns between releases, so these rules look the column up by name in
    both the target and the baseline sheet, and size the range to the data.
    """
    target = xl_workbook[sheet_name]
    baseline = xl_workbook["baseline_" + sheet_name[len("target_"):]]
    t_col = find_column_letter(target, column_name)
    b_col = find_column_letter(baseline, column_name)
    last_row = max(target.max_row, 2)
    cell_range = f"{t_col}2:{t_col}{last_row}"
    formula = (f"AND(COUNTIF({baseline.title}!${b_col}:${b_col}, {t_col}2) = 0, "
               f"{t_col}2<>\"\")")
    return cell_range, formula

def apply_conditional_formatting(config_path, output_folder, case_number):
    xl_path = os.path.join(output_folder, "unified_book.xlsx")
    xl_workbook = openpyxl.load_workbook(xl_path)

    with open(config_path) as f:
        config_data = json.load(f)

    yellowfill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

    for entry in config_data:
        try:
            sheet_name = entry["Sheet_name"]
            if "Column" in entry:
                cell_range, formula = build_rule_from_header(xl_workbook, sheet_name, entry["Column"])
            else:
                cell_range = entry["Cell_Range"]
                formula = entry["Formula"]

            sheet = xl_workbook[sheet_name]
            sheet.conditional_formatting.add(cell_range, FormulaRule(formula=[formula], fill=yellowfill))
        except Exception as e:
            print(f"Highlighting skipped for {entry['Sheet_name']}: {e}")

    final_name = f"01_Formatted_unified_book_{str(case_number)}.xlsx"
    xl_workbook.save(os.path.join(output_folder, final_name))
    os.system(f'start EXCEL.EXE "{os.path.join(output_folder, final_name)}"')

# === MAIN EXECUTION ===
def main():
    WinIR_Config_Folder = os.getenv('WinIR_Config_Folder')
    WinIR_Case_folder = os.getenv('WinIR_Case_folder')
    case_data = os.getenv('WinIR_Case_Data')
    baseline_backup = os.getenv('WinIR_Baseline_Backup')

    case_number = get_next_case_number(WinIR_Case_folder)
    paths = create_case_folder_structure(WinIR_Case_folder, case_number)

    move_case_txt_files(case_data, paths["case"])
    move_target_and_baseline_files(
        case_data,
        paths["target"],
        baseline_backup,
        paths["baseline"]
    )

    rename_files_with_prefix(paths["baseline"], "baseline")
    rename_files_with_prefix(paths["target"], "target")

    move_files_to_output(paths["baseline"], paths["output"])
    move_files_to_output(paths["target"], paths["output"])

    merge_csvs_to_excel(paths["output"])
    apply_conditional_formatting(
        os.path.join(WinIR_Config_Folder, "CF_config.json"),
        paths["output"],
        case_number
    )

if __name__ == "__main__":
    main()
