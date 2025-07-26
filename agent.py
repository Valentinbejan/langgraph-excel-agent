# agent.py
import os
from dotenv import load_dotenv
from langchain_openai import ChatOpenAI
from langgraph.graph import END, MessagesState, StateGraph
from langgraph.prebuilt import ToolNode

# Import the final, complete toolset including the new styling tool
from generic_excel_tools import (
    inspect_excel_file, 
    answer_question_from_excel, 
    add_row_to_named_sheet, 
    find_and_add_row_in_excel,
    list_sheets,
    update_row,
    delete_row,
    update_cell_in_unstructured_sheet,
    insert_row_after_anchor,
    insert_row_at_position,
    apply_styling_to_all_rows  # NEW TOOL
)

load_dotenv()

# The final, most versatile tool list
tools = [
    inspect_excel_file, 
    answer_question_from_excel, 
    add_row_to_named_sheet, 
    find_and_add_row_in_excel,
    list_sheets,
    update_row,
    delete_row,
    update_cell_in_unstructured_sheet,
    insert_row_after_anchor,
    insert_row_at_position,
    apply_styling_to_all_rows  # NEW TOOL
]
tool_node = ToolNode(tools)

# Configure the model to use the new tools
model = ChatOpenAI(
    model="deepseek/deepseek-chat-v3-0324:free",
    temperature=0,
    openai_api_key=os.environ.get("OPENROUTER_API_KEY"),
    openai_api_base="https://openrouter.ai/api/v1",
    default_headers={
        "HTTP-Referer": "http://localhost:3000", # Replace with your actual referrer
        "X-Title": "Universal Excel Agent" 
    }
).bind_tools(tools)

def should_continue(state: MessagesState):
    if state["messages"][-1].tool_calls:
        return "tools"
    return END

def call_model(state: MessagesState):
    response = model.invoke(state["messages"])
    return {"messages": [response]}

workflow = StateGraph(MessagesState)
workflow.add_node("agent", call_model)
workflow.add_node("tools", tool_node)
workflow.set_entry_point("agent")
workflow.add_conditional_edges("agent", should_continue, {"tools": "tools", END: END})
workflow.add_edge("tools", "agent")
app = workflow.compile()