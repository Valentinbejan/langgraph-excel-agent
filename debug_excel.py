# debug_excel.py
from openpyxl import load_workbook

FILE_PATH = "BID - Grad de Finalizare (1).xlsx"

try:
    workbook = load_workbook(FILE_PATH, data_only=True)
    sheet = workbook.active
    
    print(f"--- Debugging Excel File: {FILE_PATH} ---")
    print(f"Max rows with data: {sheet.max_row}")
    print(f"Max columns with data: {sheet.max_column}")
    print("-" * 40)
    
    # Let's print the first 20 rows, cell by cell, to see the exact content
    for row_idx in range(1, 21):
        # Format the row number to be nicely aligned
        print(f"Row {row_idx:<2}: ", end="")
        
        # Get the first 4 cells of the row
        row_values = [sheet.cell(row=row_idx, column=col_idx).value for col_idx in range(1, 5)]
        
        # Print each cell's content and type for detailed inspection
        for cell_value in row_values:
            # Format the output to be readable
            cell_str = str(cell_value).replace('\n', '\\n')[:25] # Show first 25 chars
            print(f"| {cell_str:<25} (type: {type(cell_value).__name__:<10})", end=" ")
        print("|") # End the line

except FileNotFoundError:
    print(f"Error: Could not find the file at {FILE_PATH}")
except Exception as e:
    print(f"An unexpected error occurred: {e}")