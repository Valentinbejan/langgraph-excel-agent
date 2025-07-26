# generic_excel_tools.py
import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side, NamedStyle
from langchain_core.tools import tool
from typing import List, Dict, Any, Optional

def find_local_status_column(sheet, row_idx: int) -> Optional[int]:
    """
    Finds the Status column for a specific row by looking for the nearest header row above it.
    This is designed for unstructured sheets with multiple tables.
    """
    # Look upward from the current row to find the nearest header row
    for header_row_idx in range(row_idx - 1, 0, -1):
        row_values = [str(cell.value or '').lower() for cell in sheet[header_row_idx]]
        # Check if this looks like a header row (contains "status" and at least one other expected header)
        if "status" in row_values and any(h in row_values for h in ["descriere scurta", "functionalitate", "functionality"]):
            # Find the column index of "status"
            for col_idx, cell in enumerate(sheet[header_row_idx], 1):
                if cell.value and "status" in str(cell.value).lower():
                    return col_idx
            break
    return None

def copy_cell_format_from_above(sheet, row_idx: int, copy_all_columns: bool = True):
    """
    Copies all formatting (alignment, font, borders) from the row above for each cell in the current row.
    If copy_all_columns is True, copies formatting for all columns, not just those with values.
    """
    if row_idx <= 1:
        return  # No row above to copy from
    
    max_col = sheet.max_column if copy_all_columns else sheet.max_column
    
    for col_idx in range(1, max_col + 1):
        current_cell = sheet.cell(row=row_idx, column=col_idx)
        above_cell = sheet.cell(row=row_idx - 1, column=col_idx)
        
        # Copy formatting regardless of whether the current cell has a value
        # This ensures borders are copied even to empty cells
        
        # Copy alignment
        if above_cell.alignment:
            current_cell.alignment = Alignment(
                horizontal=above_cell.alignment.horizontal,
                vertical=above_cell.alignment.vertical,
                text_rotation=above_cell.alignment.text_rotation,
                wrap_text=above_cell.alignment.wrap_text,
                shrink_to_fit=above_cell.alignment.shrink_to_fit,
                indent=above_cell.alignment.indent
            )
        
        # Copy font
        if above_cell.font:
            current_cell.font = Font(
                name=above_cell.font.name,
                size=above_cell.font.size,
                bold=above_cell.font.bold,
                italic=above_cell.font.italic,
                vertAlign=above_cell.font.vertAlign,
                underline=above_cell.font.underline,
                strike=above_cell.font.strike,
                color=above_cell.font.color
            )
        
        # Copy borders - this is especially important
        if above_cell.border:
            current_cell.border = Border(
                left=Side(
                    border_style=above_cell.border.left.border_style,
                    color=above_cell.border.left.color
                ) if above_cell.border.left else None,
                right=Side(
                    border_style=above_cell.border.right.border_style,
                    color=above_cell.border.right.color
                ) if above_cell.border.right else None,
                top=Side(
                    border_style=above_cell.border.top.border_style,
                    color=above_cell.border.top.color
                ) if above_cell.border.top else None,
                bottom=Side(
                    border_style=above_cell.border.bottom.border_style,
                    color=above_cell.border.bottom.color
                ) if above_cell.border.bottom else None,
                diagonal=Side(
                    border_style=above_cell.border.diagonal.border_style,
                    color=above_cell.border.diagonal.color
                ) if above_cell.border.diagonal else None,
                diagonal_direction=above_cell.border.diagonal_direction,
                outline=above_cell.border.outline,
                diagonalUp=above_cell.border.diagonalUp,
                diagonalDown=above_cell.border.diagonalDown
            )
        
        # Copy number format
        if above_cell.number_format:
            current_cell.number_format = above_cell.number_format
        
        # Copy fill (but this might be overridden by status-based styling)
        if above_cell.fill and above_cell.fill.fill_type:
            current_cell.fill = PatternFill(
                fill_type=above_cell.fill.fill_type,
                start_color=above_cell.fill.start_color,
                end_color=above_cell.fill.end_color
            )

def apply_row_style_based_on_status(sheet, row_idx: int, status_col_idx: Optional[int] = None):
    """
    Applies appropriate styling to a row based on its status value.
    First copies all formatting from the row above, then applies status-specific styling.
    """
    # First, copy all formatting from the row above (including borders for all cells)
    copy_cell_format_from_above(sheet, row_idx, copy_all_columns=True)
    
    if status_col_idx is None:
        # Try to find the local Status column for this row
        status_col_idx = find_local_status_column(sheet, row_idx)
    
    if status_col_idx is None:
        print(f"Warning: Could not find Status column for row {row_idx}")
        return
    
    # Get the status value
    status_cell = sheet.cell(row=row_idx, column=status_col_idx)
    status_value = str(status_cell.value or "").lower().strip()
    
    # Apply manual styling based on status
    # We'll use manual styling instead of built-in styles to avoid the StyleProxy error
    if "done" in status_value:
        fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        font_color = "006100"
        font_bold = True
    elif "in testing" in status_value or "testing" in status_value:
        fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        font_color = "9C5700"
        font_bold = False
    elif "partial" in status_value:
        fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        font_color = "9C0006"
        font_bold = False
    else:
        return  # No status-based styling needed
    
    # Apply the styling to all cells in the row with content
    for cell in sheet[row_idx]:
        if cell.value is not None:
            # Apply fill
            cell.fill = fill
            
            # Update font while preserving other properties
            if cell.font:
                cell.font = Font(
                    name=cell.font.name,
                    size=cell.font.size,
                    bold=font_bold,
                    italic=cell.font.italic,
                    vertAlign=cell.font.vertAlign,
                    underline=cell.font.underline,
                    strike=cell.font.strike,
                    color=font_color
                )

@tool
def update_cell_in_unstructured_sheet(file_path: str, search_value: str, column_header: str, new_value: Any) -> str:
    """
    Performs a robust update on a single cell in a sheet with multiple, unstructured tables (like the 'BID' file).
    It finds the specific table the target row belongs to and uses its local headers to ensure the correct column is updated.
    Automatically applies styling based on Status column values.
    """
    print(f"--- TOOL CALLED: update_cell_in_unstructured_sheet (robust method) for search '{search_value}' ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    try:
        workbook = load_workbook(file_path)
        sheet = workbook.active

        # Step 1: Find the target row
        target_row_idx = -1
        for row_idx, row in enumerate(sheet.iter_rows(min_row=1, max_row=sheet.max_row), 1):
            row_text = ' '.join([str(c.value or '') for c in row])
            if search_value.lower() in row_text.lower():
                target_row_idx = row_idx
                break
        
        if target_row_idx == -1:
            return f"Error: Could not find a row containing '{search_value}'."

        # Step 2: Find the nearest header row for the table this row belongs to
        header_row_idx = -1
        header_map = {}
        for idx in range(target_row_idx - 1, 0, -1):
            current_row = sheet[idx]
            # A row is considered a header if it contains at least two of the expected labels
            potential_headers = [str(cell.value or '').lower() for cell in current_row]
            if any(h in potential_headers for h in ["status", "descriere scurta", "functionalitate"]):
                header_row_idx = idx
                # Step 3: Build the precise header-to-column map from this specific row
                for cell in current_row:
                    if cell.value:
                        header_map[str(cell.value)] = cell.column
                break
        
        if not header_map:
            return f"Error: Could not find a valid header row above the row containing '{search_value}'."

        # Step 4: Find the correct column index from our precise map
        target_col_idx = -1
        status_col_idx = None
        # Allow for partial matches in keys, e.g., 'Status' should match 'Status'
        for header_text, col_idx in header_map.items():
            if column_header.lower() in header_text.lower():
                target_col_idx = col_idx
            if "status" in header_text.lower():
                status_col_idx = col_idx
        
        if target_col_idx == -1:
            found_headers = ", ".join(header_map.keys())
            return f"Error: Column '{column_header}' not found in the table's local headers. Found headers: [{found_headers}]."

        # Step 5: Perform the surgical update and provide a detailed success message
        cell_to_update = sheet.cell(row=target_row_idx, column=target_col_idx)
        original_value = cell_to_update.value
        cell_to_update.value = new_value
        
        # Apply styling based on the status column
        apply_row_style_based_on_status(sheet, target_row_idx, status_col_idx)
        
        workbook.save(file_path)

        return (f"Update successful. In row {target_row_idx}, found the local header '{column_header}' in column {get_column_letter(target_col_idx)}. "
                f"Changed cell {get_column_letter(target_col_idx)}{target_row_idx} from '{original_value}' to '{new_value}'. "
                f"Row styling and formatting has been applied based on status.")
    except Exception as e:
        return f"An unexpected error occurred during robust update: {e}"

@tool
def insert_row_after_anchor(file_path: str, anchor_text: str, row_data: List[str], position: str = "below") -> str:
    """
    Inserts a new row above or below a row containing the anchor text.
    This actually creates a new row and shifts existing content down, properly handling merged cells.
    Automatically applies styling based on Status column values and copies formatting.
    
    Args:
        file_path: Path to the Excel file
        anchor_text: Text to search for in the Excel file
        row_data: List of values to insert in the new row
        position: "above" or "below" - where to insert relative to anchor (default: "below")
    """
    print(f"--- TOOL CALLED: insert_row_after_anchor, anchoring to '{anchor_text}', position: {position} ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    
    if position not in ["above", "below"]:
        return f"Error: position must be 'above' or 'below', got '{position}'"
    
    try:
        workbook = load_workbook(file_path)
        sheet = workbook.active
        
        # Find the anchor row
        anchor_row_idx = -1
        anchor_col_idx = 1  # Default to column A
        
        for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row):
            for cell in row:
                if cell.value and anchor_text.lower() in str(cell.value).lower():
                    anchor_row_idx = cell.row
                    anchor_col_idx = cell.column
                    break
            if anchor_row_idx != -1:
                break
        
        if anchor_row_idx == -1:
            return f"Error: Could not find anchor text '{anchor_text}' in the file."
        
        # Determine where to insert
        if position == "below":
            insert_row_idx = anchor_row_idx + 1
        else:  # above
            insert_row_idx = anchor_row_idx
        
        # Handle merged cells before insertion
        merges_to_restore = []
        for merged_range in list(sheet.merged_cells.ranges):
            # If the merged range is at or below the insertion point, it needs to be adjusted
            if merged_range.min_row >= insert_row_idx:
                merges_to_restore.append({
                    "min_row": merged_range.min_row,
                    "max_row": merged_range.max_row,
                    "min_col": merged_range.min_col,
                    "max_col": merged_range.max_col,
                    "value": sheet.cell(merged_range.min_row, merged_range.min_col).value
                })
                sheet.unmerge_cells(str(merged_range))
        
        # Insert a new row at the specified position
        sheet.insert_rows(insert_row_idx)
        
        # Add the data to the new row
        for i, cell_value in enumerate(row_data):
            sheet.cell(row=insert_row_idx, column=anchor_col_idx + i, value=cell_value)
        
        # Apply styling based on status (this will also copy formatting from above)
        apply_row_style_based_on_status(sheet, insert_row_idx)
        
        # Restore merged cells with adjusted row positions
        for merge_info in merges_to_restore:
            new_min_row = merge_info["min_row"] + 1
            new_max_row = merge_info["max_row"] + 1
            new_range_str = (
                f"{get_column_letter(merge_info['min_col'])}{new_min_row}:"
                f"{get_column_letter(merge_info['max_col'])}{new_max_row}"
            )
            sheet.merge_cells(new_range_str)
            # Restore the value in the top-left cell of the merged range
            sheet.cell(row=new_min_row, column=merge_info["min_col"]).value = merge_info["value"]
        
        workbook.save(file_path)
        
        return f"Successfully inserted a new row {position} '{anchor_text}' at row {insert_row_idx}, starting at column {get_column_letter(anchor_col_idx)}. Merged cells have been preserved and formatting applied."
    
    except Exception as e:
        return f"An unexpected error occurred while inserting row: {e}"

@tool
def insert_row_at_position(file_path: str, sheet_name: str, row_number: int, row_data: List[str]) -> str:
    """
    Inserts a new row at a specific row number in a named sheet.
    Existing rows at and below this position are shifted down, properly handling merged cells.
    Automatically applies styling based on Status column values and copies formatting.
    
    Args:
        file_path: Path to the Excel file
        sheet_name: Name of the sheet to insert into
        row_number: Row number where to insert (1-based)
        row_data: List of values to insert in the new row
    """
    print(f"--- TOOL CALLED: insert_row_at_position at row {row_number} in sheet '{sheet_name}' ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    
    if row_number < 1:
        return f"Error: Row number must be 1 or greater, got {row_number}"
    
    try:
        workbook = load_workbook(file_path)
        
        if sheet_name not in workbook.sheetnames:
            return f"Error: Sheet '{sheet_name}' not found. Available sheets are: {', '.join(workbook.sheetnames)}."
        
        sheet = workbook[sheet_name]
        
        # Handle merged cells before insertion
        merges_to_restore = []
        for merged_range in list(sheet.merged_cells.ranges):
            # If the merged range is at or below the insertion point, it needs to be adjusted
            if merged_range.min_row >= row_number:
                merges_to_restore.append({
                    "min_row": merged_range.min_row,
                    "max_row": merged_range.max_row,
                    "min_col": merged_range.min_col,
                    "max_col": merged_range.max_col,
                    "value": sheet.cell(merged_range.min_row, merged_range.min_col).value
                })
                sheet.unmerge_cells(str(merged_range))
        
        # Insert a new row at the specified position
        sheet.insert_rows(row_number)
        
        # Add the data to the new row
        for col_idx, cell_value in enumerate(row_data, 1):
            sheet.cell(row=row_number, column=col_idx, value=cell_value)
        
        # Apply styling based on status (this will also copy formatting from above)
        apply_row_style_based_on_status(sheet, row_number)
        
        # Restore merged cells with adjusted row positions
        for merge_info in merges_to_restore:
            new_min_row = merge_info["min_row"] + 1
            new_max_row = merge_info["max_row"] + 1
            new_range_str = (
                f"{get_column_letter(merge_info['min_col'])}{new_min_row}:"
                f"{get_column_letter(merge_info['max_col'])}{new_max_row}"
            )
            sheet.merge_cells(new_range_str)
            # Restore the value in the top-left cell of the merged range
            sheet.cell(row=new_min_row, column=merge_info["min_col"]).value = merge_info["value"]
        
        workbook.save(file_path)
        
        return f"Successfully inserted a new row at position {row_number} in sheet '{sheet_name}'. Merged cells have been preserved and formatting applied."
    
    except Exception as e:
        return f"An unexpected error occurred while inserting row: {e}"

@tool
def apply_styling_to_all_rows(file_path: str) -> str:
    """
    Applies appropriate styling to all rows in the Excel file based on their Status values.
    Also ensures proper formatting is copied from adjacent rows.
    Useful for refreshing the styling of an existing file.
    """
    print(f"--- TOOL CALLED: apply_styling_to_all_rows ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    
    try:
        workbook = load_workbook(file_path)
        sheets_processed = []
        
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            rows_styled = 0
            
            # Apply styling to each row
            for row_idx in range(1, sheet.max_row + 1):
                # Check if this row has content
                row_has_content = any(cell.value for cell in sheet[row_idx])
                if row_has_content:
                    # Check if it's a header row (skip styling for headers)
                    row_values = [str(cell.value or '').lower() for cell in sheet[row_idx]]
                    is_header = "status" in row_values and any(h in row_values for h in ["descriere scurta", "functionalitate", "functionality"])
                    
                    if not is_header:
                        apply_row_style_based_on_status(sheet, row_idx)
                        rows_styled += 1
            
            sheets_processed.append(f"{sheet_name} ({rows_styled} rows styled)")
        
        workbook.save(file_path)
        return f"Successfully applied styling and formatting to all rows based on status. Sheets processed: {', '.join(sheets_processed)}"
    
    except Exception as e:
        return f"An unexpected error occurred while applying styling: {e}"

@tool
def find_and_add_row_in_excel(file_path: str, anchor_text: str, row_data: List[str], insert_mode: bool = True) -> str:
    """
    Adds a new row under a section identified by `anchor_text`.
    Automatically applies styling based on Status column values and copies formatting.
    
    Args:
        file_path: Path to the Excel file
        anchor_text: Text to search for as the anchor point
        row_data: List of values to add
        insert_mode: If True, inserts a new row. If False, finds empty row (legacy behavior)
    """
    print(f"--- TOOL CALLED: find_and_add_row_in_excel, anchoring to '{anchor_text}', insert_mode: {insert_mode} ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    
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
            if anchor_row_idx != -1:
                break
        
        if anchor_row_idx == -1:
            return f"Error: Could not find anchor text '{anchor_text}'."
        
        if insert_mode:
            # Insert a new row below the anchor
            insert_row_idx = anchor_row_idx + 1
            
            # Handle merged cells before insertion
            merges_to_restore = []
            for merged_range in list(sheet.merged_cells.ranges):
                # If the merged range is at or below the insertion point, it needs to be adjusted
                if merged_range.min_row >= insert_row_idx:
                    merges_to_restore.append({
                        "min_row": merged_range.min_row,
                        "max_row": merged_range.max_row,
                        "min_col": merged_range.min_col,
                        "max_col": merged_range.max_col,
                        "value": sheet.cell(merged_range.min_row, merged_range.min_col).value
                    })
                    sheet.unmerge_cells(str(merged_range))
            
            sheet.insert_rows(insert_row_idx)
            
            # Add the data to the new row
            for i, cell_value in enumerate(row_data):
                sheet.cell(row=insert_row_idx, column=anchor_col_idx + i, value=cell_value)
            
            # Apply styling based on status (this will also copy formatting from above, including borders)
            apply_row_style_based_on_status(sheet, insert_row_idx)
            
            # Restore merged cells with adjusted row positions
            for merge_info in merges_to_restore:
                new_min_row = merge_info["min_row"] + 1
                new_max_row = merge_info["max_row"] + 1
                new_range_str = (
                    f"{get_column_letter(merge_info['min_col'])}{new_min_row}:"
                    f"{get_column_letter(merge_info['max_col'])}{new_max_row}"
                )
                sheet.merge_cells(new_range_str)
                # Restore the value in the top-left cell of the merged range
                sheet.cell(row=new_min_row, column=merge_info["min_col"]).value = merge_info["value"]
            
            workbook.save(file_path)
            return f"Successfully inserted a new row below '{anchor_text}' at row {insert_row_idx}, starting at column {anchor_col_idx}. Merged cells have been preserved and formatting applied."
        else:
            # Legacy behavior: find empty row
            insert_row_idx = anchor_row_idx + 1
            while sheet.cell(row=insert_row_idx, column=anchor_col_idx).value is not None:
                insert_row_idx += 1
                if insert_row_idx > sheet.max_row + 5:
                    return f"Error: Could not find an empty row below the anchor."
            
            for i, cell_value in enumerate(row_data):
                sheet.cell(row=insert_row_idx, column=anchor_col_idx + i, value=cell_value)
            
            # Apply styling based on status (this will also copy formatting from above)
            apply_row_style_based_on_status(sheet, insert_row_idx)
            
            workbook.save(file_path)
            return f"Successfully found section '{anchor_text}' and added the new row at row {insert_row_idx}, starting at column {anchor_col_idx}. Formatting and styling applied."
    
    except Exception as e:
        return f"An unexpected error occurred: {e}"

@tool
def update_row(file_path: str, sheet_name: str, search_value: str, new_data: Dict[str, Any]) -> str:
    """
    Use this tool ONLY for structured sheets where headers are in the FIRST row.
    Automatically applies styling based on Status column values.
    """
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
        
        # Apply styling based on status
        apply_row_style_based_on_status(sheet, target_row_idx)
        
        workbook.save(file_path)
        return f"Successfully updated the row identified by '{search_value}' in sheet '{sheet_name}'. Styling applied based on status."
    except Exception as e:
        return f"An unexpected error occurred during update: {e}"

@tool
def delete_row(file_path: str, sheet_name: str, search_value: str) -> str:
    """Performs a "smart" deletion. It truly removes the row and shifts cells up, while intelligently preserving the sheet's structure, including merged cells."""
    print(f"--- TOOL CALLED: delete_row (smart shift method) on sheet '{sheet_name}' ---")
    if not os.path.exists(file_path):
        return f"Error: File not found at path: {file_path}"
    try:
        workbook = load_workbook(file_path)
        if sheet_name not in workbook.sheetnames:
            sheet = workbook.active
        else:
            sheet = workbook[sheet_name]
        target_row_idx = -1
        for row_idx, row in enumerate(sheet.iter_rows(), 1):
            row_text = ' '.join([str(c.value or '') for c in row])
            if search_value.lower() in row_text.lower():
                target_row_idx = row_idx
                break
        if target_row_idx == -1:
            return f"Error: Could not find a row containing '{search_value}'."
        merges_to_restore = []
        for merged_range in list(sheet.merged_cells.ranges):
            if merged_range.min_row > target_row_idx:
                merges_to_restore.append({
                    "min_row": merged_range.min_row, "min_col": merged_range.min_col,
                    "max_row": merged_range.max_row, "max_col": merged_range.max_col,
                    "value": merged_range.start_cell.value
                })
                sheet.unmerge_cells(str(merged_range))
        sheet.delete_rows(target_row_idx)
        for merge_info in merges_to_restore:
            new_min_row = merge_info["min_row"] - 1
            new_max_row = merge_info["max_row"] - 1
            new_range_str = (
                f"{get_column_letter(merge_info['min_col'])}{new_min_row}:"
                f"{get_column_letter(merge_info['max_col'])}{new_max_row}"
            )
            sheet.merge_cells(new_range_str)
            top_left_cell = sheet.cell(row=new_min_row, column=merge_info["min_col"])
            top_left_cell.value = merge_info["value"]
        workbook.save(file_path)
        return f"Successfully performed a smart deletion of the row identified by '{search_value}' from sheet '{sheet.title}'."
    except Exception as e:
        return f"An unexpected error occurred during smart deletion: {e}"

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
    """
    Adds a new row to the end of a SPECIFICALLY NAMED sheet. Use for structured tables.
    Automatically applies styling based on Status column values and copies formatting.
    """
    print(f"--- TOOL CALLED: add_row_to_named_sheet to sheet '{sheet_name}' ---")
    if not os.path.exists(file_path): return f"Error: File not found at path: {file_path}"
    try:
        workbook = load_workbook(file_path)
        if sheet_name not in workbook.sheetnames:
            return f"Error: Sheet '{sheet_name}' not found. Available sheets are: {', '.join(workbook.sheetnames)}."
        sheet = workbook[sheet_name]
        sheet.append(row_data)
        
        # Apply styling to the newly added row
        new_row_idx = sheet.max_row
        apply_row_style_based_on_status(sheet, new_row_idx)
        
        workbook.save(file_path)
        return f"Successfully added the new row to sheet '{sheet_name}' with appropriate styling and formatting."
    except Exception as e:
        return f"An unexpected error occurred: {e}"