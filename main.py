import pandas as pd
import shutil
import logging
import os
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from copy import copy

# ── Folder paths ──────────────────────────────────────────────────────────────
INPUT_FOLDER   = "input"
OUTPUT_FOLDER  = "output"
ARCHIVE_FOLDER = "archive"
LOG_FOLDER     = "logs"

# ── Logging setup ─────────────────────────────────────────────────────────────
os.makedirs(LOG_FOLDER, exist_ok=True)
logging.basicConfig(
    filename=os.path.join(LOG_FOLDER, f"run_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"),
    level=logging.INFO,
    format="%(asctime)s — %(message)s"
)

# ── Column names ──────────────────────────────────────────────────────────────
COL_B = "Calling Request Name"
COL_C = "Called Program Name"
COL_D = "Called Object Type"
COL_E = "Called Object Name"
COL_F = "Called Proc. Block Type"
COL_G = "Called Proc. Block Name"
COL_H = "Called Class Name"

def deduplicate(df):
    """Applies all deduplication rules and returns the cleaned dataframe."""
    total_removed = 0

    rules = [
        ([COL_D, COL_E], "D & E"),
        ([COL_F, COL_G], "F & G"),
        ([COL_B],        "B"),
        ([COL_C],        "C"),
        ([COL_H],        "H"),
    ]

    for cols, label in rules:
        before = len(df)
        df = df.drop_duplicates(subset=cols, keep="first")
        removed = before - len(df)
        total_removed += removed
        logging.info(f"Rule {label}: removed {removed} duplicates")

    # Final pass — fully identical rows
    before = len(df)
    df = df.drop_duplicates(keep="first")
    removed = before - len(df)
    total_removed += removed
    logging.info(f"All columns: removed {removed} duplicates")
    logging.info(f"Total duplicates removed: {total_removed}")

    return df, total_removed

def copy_header_formatting(input_path, output_path):
    """Copies header row formatting from original file to cleaned output file."""
    original_wb = load_workbook(input_path)
    original_ws = original_wb.active

    output_wb = load_workbook(output_path)
    output_ws = output_wb.active

    # Copy formatting from each header cell in row 1
    for col in range(1, original_ws.max_column + 1):
        original_cell = original_ws.cell(row=1, column=col)
        output_cell = output_ws.cell(row=1, column=col)

        if original_cell.has_style:
            output_cell.font      = copy(original_cell.font)
            output_cell.fill      = copy(original_cell.fill)
            output_cell.alignment = copy(original_cell.alignment)
            output_cell.border    = copy(original_cell.border)

        # Copy column width
        col_letter = original_ws.cell(row=1, column=col).column_letter
        if col_letter in original_ws.column_dimensions:
            output_ws.column_dimensions[col_letter].width = \
                original_ws.column_dimensions[col_letter].width

    output_wb.save(output_path)

def run_pipeline():
    # Find the first Excel file in the input folder
    files = [f for f in os.listdir(INPUT_FOLDER) if f.endswith(".xlsx")]

    if not files:
        logging.info("No files found in input folder. Exiting.")
        print("No files found in input folder.")
        return

    filename = files[0]
    input_path = os.path.join(INPUT_FOLDER, filename)
    logging.info(f"Processing file: {filename}")

    # Read and deduplicate with pandas
    df = pd.read_excel(input_path)
    logging.info(f"Rows before cleaning: {len(df)}")

    df_cleaned, total_removed = deduplicate(df)
    logging.info(f"Rows after cleaning: {len(df_cleaned)}")

    # Write cleaned data to output with pandas
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    output_filename = f"cleaned_{filename}"
    output_path = os.path.join(OUTPUT_FOLDER, output_filename)
    df_cleaned.to_excel(output_path, index=False)

    # Apply original header formatting using OpenPyXL
    copy_header_formatting(input_path, output_path)
    logging.info(f"Cleaned file saved to: {output_path}")

    # Move original to archive
    os.makedirs(ARCHIVE_FOLDER, exist_ok=True)
    shutil.move(input_path, os.path.join(ARCHIVE_FOLDER, filename))
    logging.info(f"Original file archived.")

    print(f"Done. {total_removed} duplicates removed.")
    print(f"Cleaned file saved to: {output_path}")

if __name__ == "__main__":
    run_pipeline()
