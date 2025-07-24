# generic_excel_tools.py

import pandas as pd
from langchain_core.tools import tool
from openpyxl import load_workbook

def _get_all_tables_as_text(file_path: str):
    """
    Internal helper function to robustly parse the entire Excel file and return its
    contents as a single string. This is the logic we perfected during debugging.
    """
    try:
        workbook = load_workbook(file_path, data_only=True)
        sheet = workbook.active
        all_tables_text = ""
        header_texts = ["Functionalitate / Modul", "Descriere scurta", "Status"]

        for row_idx in range(1, sheet.max_row + 1):
            row_values = [sheet.cell(row=row_idx, column=col).value for col in range(2, 5)]
            cleaned_row = [str(cell).strip() if cell is not None else "" for cell in row_values]
            
            if cleaned_row == header_texts:
                table_name_cell = sheet.cell(row=row_idx - 1, column=2)
                table_name = table_name_cell.value if table_name_cell.value else f"Table at row {row_idx}"
                all_tables_text += f"\n--- Table: {table_name} ---\n"
                data_rows = []
                for data_row_idx in range(row_idx + 1, sheet.max_row + 1):
                    first_cell = sheet.cell(row=data_row_idx, column=2).value
                    if first_cell is None or str(first_cell).strip() == "":
                        break
                    data_row_values = [sheet.cell(row=data_row_idx, column=col).value for col in range(2, 5)]
                    data_rows.append(data_row_values)
                if data_rows:
                    table_df = pd.DataFrame(data_rows, columns=header_texts)
                    all_tables_text += table_df.to_string(index=False) + "\n"
        
        if not all_tables_text: # Fallback for other excel formats
            df = pd.read_excel(file_path)
            return df.to_string()

        return all_tables_text
    except Exception as e:
        return f"Error reading Excel file: {e}"


@tool
def answer_question_from_excel(file_path: str, question: str) -> str:
    """
    Use this primary tool to answer any question about the contents of an Excel file.
    It will read the entire file and find the most relevant information to answer the question.
    """
    print(f"--- TOOL CALLED: answer_question_from_excel for file '{file_path}' ---")
    
    # The tool now does the heavy lifting of reading the file internally.
    context = _get_all_tables_as_text(file_path)
    
    if "Error" in context:
        return context

    # We return the full context and the question. The agent's LLM will do the final step of finding the answer.
    return f"CONTEXT: \n{context}\n\nQUESTION: {question}\n\nBased on the context above, please provide a direct answer to the question."


@tool
def add_row_to_excel(file_path: str, module: str, functionality: str, description: str, status: str) -> str:
    """
    Use this tool to add a new row of data to a specific module in the compliance matrix Excel file.
    This tool is for the specific BID format. You must provide the module, functionality, description, and status.
    """
    print(f"--- TOOL CALLED: add_row_to_excel to module '{module}' ---")
    try:
        workbook = load_workbook(file_path)
        sheet = workbook.active
        target_row_idx = -1
        for row_idx in range(1, sheet.max_row + 1):
            cell_value = str(sheet.cell(row=row_idx, column=2).value).strip() if sheet.cell(row=row_idx, column=2).value else ""
            if module.strip().lower() in cell_value.lower():
                target_row_idx = row_idx
                break
        if target_row_idx == -1: return f"Error: Module '{module}' not found."
        append_row_idx = target_row_idx + 2
        while sheet.cell(row=append_row_idx, column=2).value is not None: append_row_idx += 1
        sheet.cell(row=append_row_idx, column=2, value=functionality)
        sheet.cell(row=append_row_idx, column=3, value=description)
        sheet.cell(row=append_row_idx, column=4, value=status)
        workbook.save(file_path)
        return f"Successfully added the new row to module '{module}'."
    except Exception as e:
        return f"An unexpected error occurred: {e}"