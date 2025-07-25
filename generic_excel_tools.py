# generic_excel_tools.py
import os
import pandas as pd
from openpyxl import load_workbook
from langchain_core.tools import tool
from typing import List

@tool
def inspect_excel_file(file_path: str) -> str:
    """
    Inspects an Excel file to understand its structure, such as sheet names and column headers.
    Returns a summary of each sheet, its columns, and the first 5 rows. Use this to understand the file's layout.
    """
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
    """
    Use this to answer a specific question about the content of an Excel file by reading the entire file.
    """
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
    """
    Adds a new row of data to the end of a SPECIFICALLY NAMED sheet.
    This is the most efficient tool for adding data to structured tables when the sheet name is known.
    Use this INSTEAD of 'find_and_add_row_in_excel' if the file has clean, structured tables with clear sheet names.
    The `row_data` must be a list of values in the correct column order.
    """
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
    """
    Adds a new row of data under a section identified by some `anchor_text`.
    This tool automatically detects the correct starting column based on the anchor's position.
    Use this for unstructured files where data is indented. You do NOT need to add empty strings to the row_data; the tool handles that.
    Just provide the data for the new row, e.g., ['Functionality', 'Description', 'Status'].
    """
    print(f"--- TOOL CALLED: find_and_add_row_in_excel, anchoring to '{anchor_text}' ---")
    if not os.path.exists(file_path): return f"Error: File not found at path: {file_path}"
    try:
        workbook = load_workbook(file_path)
        sheet = workbook.active
        anchor_row_idx = -1
        anchor_col_idx = -1  # We will now capture the anchor's column

        # Step 1: Find the anchor's row and column
        for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row):
            for cell in row:
                if cell.value and anchor_text.lower() in str(cell.value).lower():
                    anchor_row_idx = cell.row
                    anchor_col_idx = cell.column # Capture the column index
                    break
            if anchor_row_idx != -1: break
        
        if anchor_row_idx == -1: return f"Error: Could not find anchor text '{anchor_text}'."

        # Step 2: Find the first empty row below the anchor, checking the anchor's column
        insert_row_idx = anchor_row_idx + 1
        # Start looking from one row below the anchor
        while sheet.cell(row=insert_row_idx, column=anchor_col_idx).value is not None:
            insert_row_idx += 1
            if insert_row_idx > sheet.max_row + 5: # Failsafe to prevent infinite loop
                return f"Error: Could not find an empty row below the anchor."

        # Step 3: Write the new data, starting at the detected anchor column
        for i, cell_value in enumerate(row_data):
            # The column is now dynamic: anchor_col_idx + the list index
            sheet.cell(row=insert_row_idx, column=anchor_col_idx + i, value=cell_value)
            
        workbook.save(file_path)
        return f"Successfully found section '{anchor_text}' and added the new row at row {insert_row_idx}, starting at column {anchor_col_idx}."
    except Exception as e:
        return f"An unexpected error occurred: {e}"