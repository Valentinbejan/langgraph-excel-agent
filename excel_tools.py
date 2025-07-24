# excel_tools.py

import pandas as pd
from langchain_core.tools import tool
from openpyxl import load_workbook

# Define the path to your Excel file as a constant
EXCEL_FILE_PATH = "BID - Grad de Finalizare (1).xlsx"

def get_all_tables_as_text():
    """
    Parses the specific Excel file to find all tables and returns them
    as a single formatted string for the LLM to read.
    This version is tailored to the file's specific layout where data starts in Column B.
    """
    try:
        workbook = load_workbook(EXCEL_FILE_PATH, data_only=True)
        sheet = workbook.active
        
        all_tables_text = ""
        # The header text we are looking for in columns B, C, and D
        header_texts = ["Functionalitate / Modul", "Descriere scurta", "Status"]
        
        # Iterate through all rows to find our table headers
        for row_idx in range(1, sheet.max_row + 1):
            # We read from column 2 (B) to column 4 (D)
            row_values = [sheet.cell(row=row_idx, column=col).value for col in range(2, 5)]
            cleaned_row = [str(cell).strip() if cell is not None else "" for cell in row_values]
            
            # Check if this row is a table header
            if cleaned_row == header_texts:
                # The table name is in the row above the header, also in Column B
                table_name_cell = sheet.cell(row=row_idx - 1, column=2)
                table_name = table_name_cell.value if table_name_cell.value else f"Table at row {row_idx}"
                all_tables_text += f"\n--- Table: {table_name} ---\n"
                
                data_rows = []
                # Start reading data from the row immediately after the header
                for data_row_idx in range(row_idx + 1, sheet.max_row + 1):
                    # The end of the table is when Column B is empty
                    first_cell = sheet.cell(row=data_row_idx, column=2).value
                    if first_cell is None or str(first_cell).strip() == "":
                        break
                    
                    # Get values from columns B, C, and D for the current data row
                    data_row_values = [sheet.cell(row=data_row_idx, column=col).value for col in range(2, 5)]
                    data_rows.append(data_row_values)
                
                # Convert the collected data to a pandas DataFrame for nice formatting
                if data_rows:
                    table_df = pd.DataFrame(data_rows, columns=header_texts)
                    all_tables_text += table_df.to_string(index=False) + "\n"

        if not all_tables_text:
            return "Error: No valid tables with the expected headers were found starting in Column B of the Excel file."

        return all_tables_text

    except FileNotFoundError:
        return f"Error: The file '{EXCEL_FILE_PATH}' was not found."
    except Exception as e:
        return f"An unexpected error occurred while reading the Excel file: {e}"


@tool
def query_compliance_data(query: str) -> str:
    """
    Use this tool to answer questions about compliance, features, modules, or their status.
    It reads all the data from the compliance matrix Excel file to find the answer.
    Example query: "What is the status of the 'Scalabilitate' feature?"
    """
    print(f"--- TOOL CALLED: query_compliance_data with query: '{query}' ---")
    file_content = get_all_tables_as_text()
    
    if "Error" in file_content:
        return file_content
    
    return f"Here is the data from the compliance file. Please answer the user's query '{query}' based ONLY on this data:\n\n{file_content}"


@tool
def add_compliance_row(module: str, functionality: str, description: str, status: str) -> str:
    """
    Use this tool to add a new row of data to a specific module in the compliance matrix Excel file.
    You must provide the module name (e.g., 'Modul 4 – Ofertare'), functionality, description, and status for the new row.
    """
    print(f"--- TOOL CALLED: add_compliance_row to module '{module}' ---")
    try:
        workbook = load_workbook(EXCEL_FILE_PATH)
        sheet = workbook.active
        
        target_row_idx = -1
        # Look for the module name in Column B
        for row_idx in range(1, sheet.max_row + 1):
            cell_value = str(sheet.cell(row=row_idx, column=2).value).strip() if sheet.cell(row=row_idx, column=2).value else ""
            if module.strip().lower() in cell_value.lower():
                target_row_idx = row_idx
                break
        
        if target_row_idx == -1:
            return f"Error: Module '{module}' not found in Column B of the Excel file."

        # Find the first empty row in Column B after the module header
        append_row_idx = target_row_idx + 2
        while sheet.cell(row=append_row_idx, column=2).value is not None:
            append_row_idx += 1
            
        # Write the new data starting from Column B
        sheet.cell(row=append_row_idx, column=2, value=functionality)
        sheet.cell(row=append_row_idx, column=3, value=description)
        sheet.cell(row=append_row_idx, column=4, value=status)
        
        workbook.save(EXCEL_FILE_PATH)
        
        return f"Successfully added the new row to module '{module}'."
    except FileNotFoundError:
        return f"Error: The file '{EXCEL_FILE_PATH}' was not found."
    except Exception as e:
        return f"An unexpected error occurred while writing to the Excel file: {e}"