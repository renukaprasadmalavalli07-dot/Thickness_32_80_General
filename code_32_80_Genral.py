import os
import sys
import pandas as pd
from docx import Document

# ------------------ CONFIG - edit these paths if needed -----------------------
CSV_PATH = r"PosiSoft_20251119_162902_Export.csv"   # input CSV (uploaded)
TEMPLATE_DOCX = r"Thickness_80_160.docx"            # your template (uploaded)
OUTPUT_DOCX = r"Thickness_filled_combined.docx"     # output file (new)
THICKNESS_COL_CANDIDATES = [
    "Thickness", "Thickness (microns)", "Thickness (µm)",
    "Thickness (mm)", "Value", "Reading", "Reading_No"
]


BLOCKS = [
    {"rows": 8, "cols": 10, "name": "80-point", "default_fill": "column"},  # 8x10 => 80
    {"rows": 8, "cols": 4,  "name": "32-point", "default_fill": "row"},     # 8x4  => 32 (row-first)
]


GLOBAL_FILL_MODE = "column"  # options: "column" or "row"
# -----------------------------------------------------------------------------


def find_thickness_column(df):
    for name in THICKNESS_COL_CANDIDATES:
        if name in df.columns:
            return name
    cols_lower = {c.lower(): c for c in df.columns}
    if "thickness" in cols_lower:
        return cols_lower["thickness"]
    numeric_cols = df.select_dtypes(include=["number"]).columns
    if len(numeric_cols) > 0:
        return numeric_cols[0]
    return df.columns[0]


def table_is_big_enough(table, req_rows, req_cols):
    return len(table.rows) >= req_rows and len(table.columns) >= req_cols


def fill_block_rowwise(table, vals_iter, rows, cols):
    consumed = 0
    for r in range(rows):
        for c in range(cols):
            try:
                v = next(vals_iter)
            except StopIteration:
                return consumed
            cell = table.rows[r].cells[c]
            if cell.paragraphs:
                cell.paragraphs[0].text = str(v)
                for p in cell.paragraphs[1:]:
                    p.text = ""
            else:
                cell.text = str(v)
            consumed += 1
    return consumed


def fill_block_columnwise(table, vals_iter, rows, cols):
    consumed = 0
    for c in range(cols):
        for r in range(rows):
            try:
                v = next(vals_iter)
            except StopIteration:
                return consumed
            cell = table.rows[r].cells[c]
            if cell.paragraphs:
                cell.paragraphs[0].text = str(v)
                for p in cell.paragraphs[1:]:
                    p.text = ""
            else:
                cell.text = str(v)
            consumed += 1
    return consumed


def main():
    # 1) Read CSV
    try:
        df = pd.read_csv(CSV_PATH)
    except Exception as e:
        print(f"Error reading CSV '{CSV_PATH}': {e}")
        sys.exit(1)

    thickness_col = find_thickness_column(df)
    print(f"Using thickness column: {thickness_col}")

    values = df[thickness_col].dropna().tolist()
    total_values = len(values)
    print(f"Total thickness values found: {total_values}")
    if total_values == 0:
        print("No values to fill. Exiting.")
        return

    values_iter = iter(values)

    # 2) Open the template doc
    try:
        doc = Document(TEMPLATE_DOCX)
    except Exception as e:
        print(f"Error opening Word template '{TEMPLATE_DOCX}': {e}")
        sys.exit(1)

    total_consumed = 0
    table_index = 0
    sheet_index = 0

    # 3) Iterate tables and process blocks in BLOCKS priority order
    for table in doc.tables:
        table_index += 1
        chosen_block = None
        for b in BLOCKS:
            if table_is_big_enough(table, b["rows"], b["cols"]):
                chosen_block = b
                break
        if not chosen_block:
            continue

        sheet_index += 1
        rows = chosen_block["rows"]
        cols = chosen_block["cols"]
        fill_mode = chosen_block.get("default_fill", GLOBAL_FILL_MODE) or GLOBAL_FILL_MODE

        if fill_mode == "row":
            consumed = fill_block_rowwise(table, values_iter, rows, cols)
            mode_descr = "row-wise"
        else:
            consumed = fill_block_columnwise(table, values_iter, rows, cols)
            mode_descr = "column-wise"

        total_consumed += consumed
        start_val = (sheet_index - 1) * (rows * cols) + 1
        end_val = start_val + consumed - 1
        print(f"Table #{table_index} -> {chosen_block['name']} (top-left {rows}x{cols}): "
              f"filled {consumed} values ({mode_descr}) values {start_val}..{end_val}.")

        if total_consumed >= total_values:
            break

    print(f"Finished: consumed {total_consumed} / {total_values} values.")
    if total_consumed < total_values:
        print(f"Warning: {total_values - total_consumed} values remain unused (no more matching blocks).")

    # 4) Save output (ensure directory exists)
    out_dir = os.path.dirname(OUTPUT_DOCX)
    if out_dir and not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    try:
        doc.save(OUTPUT_DOCX)
        print(f"Saved filled document to: {OUTPUT_DOCX}")
    except PermissionError:
        print(f"PermissionError: cannot write {OUTPUT_DOCX}. Close it in Word if open and try again.")
        sys.exit(1)


if __name__ == "__main__":
    main()

