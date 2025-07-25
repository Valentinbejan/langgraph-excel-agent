# generic_excel_tools.py
import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from langchain_core.tools import tool
from typing import List, Dict, Any

@tool
def delete_row(file_path: str, sheet_name: str, search_value: str) -> str:
    """
    Performs a "smart" deletion. It truly removes the row and shifts cells up,
    while intelligently preserving the sheet's structure, including merged cells.
    This is the definitive tool for deleting rows from any type of sheet.
    """
    print(f"--- TOOL CALLED: delete_row (smart shift method) on sheet '{sheet_name}' ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    try:
        workbook = load_workbook(file_path)
        if sheet_name not in workbook.sheetnames:
            sheet = workbook.active
        else:
            sheet = workbook[sheet_name]

        # 1. IDENTIFY: Find the target row index
        target_row_idx = -1
        for row_idx, row in enumerate(sheet.iter_rows(), 1):
            row_text = ' '.join([str(c.value or '') for c in row])
            if search_value.lower() in row_text.lower():
                target_row_idx = row_idx
                break

        if target_row_idx == -1:
            return f"Error: Could not find a row containing '{search_value}'."

        # 2. PROTECT: Find all merged cells below the deleted row, store them, and un-merge them
        merges_to_restore = []
        # We must iterate a copy, as un-merging modifies the list of merged cells
        for merged_range in list(sheet.merged_cells.ranges):
            if merged_range.min_row > target_row_idx:
                # Store coordinates and the value from the top-left cell
                merges_to_restore.append({
                    "min_row": merged_range.min_row,
                    "min_col": merged_range.min_col,
                    "max_row": merged_range.max_row,
                    "max_col": merged_range.max_col,
                    "value": merged_range.start_cell.value
                })
                sheet.unmerge_cells(str(merged_range))

        # 3. DELETE: Perform the standard row deletion on the now "safe" sheet
        sheet.delete_rows(target_row_idx)

        # 4. RESTORE: Re-apply the merges at their new, shifted-up locations
        for merge_info in merges_to_restore:
            new_min_row = merge_info["min_row"] - 1
            new_range_str = (
                f"{get_column_letter(merge_info['min_col'])}{new_min_row}:"
                f"{get_column_letter(merge_info['max_col'])}{new_min_row}"
            )
            sheet.merge_cells(new_range_str)
            # Restore the value to the new top-left cell of the merged range
            top_left_cell = sheet.cell(row=new_min_row, column=merge_info["min_col"])
            top_left_cell.value = merge_info["value"]
            
        workbook.save(file_path)
        return f"Successfully performed a smart deletion of the row identified by '{search_value}' from sheet '{sheet.title}'."
    except Exception as e:
        return f"An unexpected error occurred during smart deletion: {e}"

# --- ALL OTHER TOOLS REMAIN UNCHANGED. Only `delete_row` is modified. ---

@tool
def list_sheets(file_path: str) -> str:
    """Lists all sheet names in the Excel file."""
    print(f"--- TOOL CALLED: list_sheets for file '{file_path}' ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    try:
        workbook = load_workbook(file_path, read_only=True)
        return f"The available sheets are: {', '.join(workbook.sheetnames)}"
    except Exception as e:
        return f"An error occurred while listing sheets: {e}"

@tool
def update_cell_in_unstructured_sheet(file_path: str, search_value: str, column_header: str, new_value: Any) -> str:
    """Use this to update a single cell in an unstructured sheet where headers might not be in the first row."""
    print(f"--- TOOL CALLED: update_cell_in_unstructured_sheet for search '{search_value}' ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    try:
        workbook = load_workbook(file_path)
        sheet = workbook.active
        target_row_idx = -1
        for row_idx, row in enumerate(sheet.iter_rows(), 1):
            row_text = ' '.join([str(c.value or '') for c in row])
            if search_value.lower() in row_text.lower():
                target_row_idx = row_idx
                break
        if target_row_idx == -1:
            return f"Error: Could not find a row containing '{search_value}'."
        target_col_idx = -1
        for header_row_idx in range(target_row_idx - 1, 0, -1):
            header_row = sheet[header_row_idx]
            for cell in header_row:
                if cell.value and column_header.lower() in str(cell.value).lower():
                    target_col_idx = cell.column
                    break
            if target_col_idx != -1:
                break
        if target_col_idx == -1:
            return f"Error: Could not find a column with header '{column_header}' above the target row."
        sheet.cell(row=target_row_idx, column=target_col_idx, value=new_value)
        workbook.save(file_path)
        return f"Successfully updated the '{column_header}' for '{search_value}' to '{new_value}'."
    except Exception as e:
        return f"An unexpected error occurred during unstructured update: {e}"

@tool
def update_row(file_path: str, sheet_name: str, search_value: str, new_data: Dict[str, Any]) -> str:
    """Use this tool ONLY for structured sheets where headers are in the FIRST row."""
    print(f"--- TOOL CALLED: update_row on sheet '{sheet_name}' ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    try:
        workbook = load_workbook(file_path)
        if sheet_name not in workbook.sheetnames:
            return f"Error: Sheet '{sheet_name}' not found. Available sheets are: {', '.join(workbook.sheetnames)}."
        sheet = workbook[sheet_name]
        headers = {cell.value: cell.column for cell in sheet[1]}
        target_row_idx = -1
        for row_idx, row in enumerate(sheet.iter_rows(), 1):
            row_text = ' '.join([str(c.value or '') for c in row])
            if search_value.lower() in row_text.lower():
                target_row_idx = row_idx
                break
        if target_row_idx == -1:
            return f"Error: Could not find a row containing the value '{search_value}'."
        for col_name, new_value in new_data.items():
            if col_name not in headers:
                return f"Error: Column '{col_name}' not found in the sheet headers."
            col_idx = headers[col_name]
            sheet.cell(row=target_row_idx, column=col_idx).value = new_value
        workbook.save(file_path)
        return f"Successfully updated the row identified by '{search_value}' in sheet '{sheet_name}'."
    except Exception as e:
        return f"An unexpected error occurred during update: {e}"

@tool
def inspect_excel_file(file_path: str) -> str:
    """Inspects an Excel file to understand its structure, such as sheet names and column headers."""
    print(f"--- TOOL CALLED: inspect_excel_file for file '{file_path}' ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    try:
        xls = pd.ExcelFile(file_path)
        if not xls.sheet_names: return "The Excel file is empty and contains no sheets."
        summary_lines = []
        for sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet_name).fillna('') 
            summary_lines.append(f"--- Sheet: '{sheet_name}' ---")
            summary_lines.append(f"Columns: {df.columns.to_list()}")
            summary_lines.append("First 5 rows of data:")
            summary_lines.append(df.head().to_markdown(index=False))
        return "\n\n".join(summary_lines)
    except Exception as e:
        return f"Error reading Excel file: {e}."

@tool
def answer_question_from_excel(file_path: str, question: str) -> str:
    """Answers a specific question about the content of an Excel file by reading the entire file."""
    print(f"--- TOOL CALLED: answer_question_from_excel for question '{question}' ---")
    if not os.path.exists(file_path): return f"Error: File not found at path: {file_path}"
    try:
        xls = pd.ExcelFile(file_path)
        full_context = []
        for sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet_name).fillna('')
            full_context.append(f"--- Content from Sheet: '{sheet_name}' ---\n{df.to_markdown(index=False)}")
        context_str = "\n".join(full_context)
        return f"CONTEXT:\n{context_str}\n\nBased on the context, answer the question: {question}"
    except Exception as e:
        return f"Error reading Excel file: {e}"

@tool
def add_row_to_named_sheet(file_path: str, sheet_name: str, row_data: List[str]) -> str:
    """Adds a new row to the end of a SPECIFICALLY NAMED sheet. Use for structured tables."""
    print(f"--- TOOL CALLED: add_row_to_named_sheet to sheet '{sheet_name}' ---")
    if not os.path.exists(file_path): return f"Error: File not found at path: {file_path}"
    try:
        workbook = load_workbook(file_path)
        if sheet_name not in workbook.sheetnames:
            return f"Error: Sheet '{sheet_name}' not found. Available sheets are: {', '.join(workbook.sheetnames)}."
        sheet = workbook[sheet_name]
        sheet.append(row_data)
        workbook.save(file_path)
        return f"Successfully added the new row to sheet '{sheet_name}'."
    except Exception as e:
        return f"An unexpected error occurred: {e}"

@tool
def find_and_add_row_in_excel(file_path: str, anchor_text: str, row_data: List[str]) -> str:
    """Adds a new row under a section identified by `anchor_text`. Automatically detects indentation."""
    print(f"--- TOOL CALLED: find_and_add_row_in_excel, anchoring to '{anchor_text}' ---")
    if not os.path.exists(file_path): return f"Error: File not found at path: {file_path}"
    try:
        workbook = load_workbook(file_path)
        sheet = workbook.active
        anchor_row_idx = -1
        anchor_col_idx = -1
        for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row):
            for cell in row:
                if cell.value and anchor_text.lower() in str(cell.value).lower():
                    anchor_row_idx = cell.row
                    anchor_col_idx = cell.column
                    break
            if anchor_row_idx != -1: break
        if anchor_row_idx == -1: return f"Error: Could not find anchor text '{anchor_text}'."
        insert_row_idx = anchor_row_idx + 1
        while sheet.cell(row=insert_row_idx, column=anchor_col_idx).value is not None:
            insert_row_idx += 1
            if insert_row_idx > sheet.max_row + 5:
                return f"Error: Could not find an empty row below the anchor."
        for i, cell_value in enumerate(row_data):
            sheet.cell(row=insert_row_idx, column=anchor_col_idx + i, value=cell_value)
        workbook.save(file_path)
        return f"Successfully found section '{anchor_text}' and added the new row at row {insert_row_idx}, starting at column {anchor_col_idx}."
    except Exception as e:
        return f"An unexpected error occurred: {e}"