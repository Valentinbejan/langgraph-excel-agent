import os
from dotenv import load_dotenv
from langchain_openai import ChatOpenAI
from langgraph.graph import END, MessagesState, StateGraph
from langgraph.prebuilt import ToolNode

# Import our custom tools from the other file
from excel_tools import query_compliance_data, add_compliance_row

# Load environment variables from .env file
load_dotenv()

# Define the list of tools the agent can use
tools = [query_compliance_data, add_compliance_row]
tool_node = ToolNode(tools)

# Configure the agent's "brain" (the LLM)
# Using a capable model is important for good tool-use reasoning
model = ChatOpenAI(
    model="deepseek/deepseek-chat-v3-0324:free", # <-- UPDATED MODEL
    temperature=0,
    openai_api_key=os.environ.get("OPENROUTER_API_KEY"),
    openai_api_base="https://openrouter.ai/api/v1",
    default_headers={
        "HTTP-Referer": "http://localhost:3000",
        "X-Title": "LangGraph Excel Agent"
    }
).bind_tools(tools)

# Define the function that determines whether to continue or end the loop
def should_continue(state: MessagesState) -> str:
    """
    Router that decides whether to call a tool or end the process.
    """
    last_message = state["messages"][-1]
    # If the LLM's last response was a tool call, then we should call the tools.
    if last_message.tool_calls:
        return "tools"
    # Otherwise, the LLM has responded directly to the user, so we can end.
    return END

# Define the node that calls the LLM
def call_model(state: MessagesState):
    """
    The 'brain' of the agent. This node calls the LLM to decide what to do.
    """
    response = model.invoke(state["messages"])
    # The response is added to the state's message list
    return {"messages": [response]}

# Define the graph structure
workflow = StateGraph(MessagesState)

# Add the two main nodes: the 'agent' (which calls the model) and the 'tools' (which executes tools)
workflow.add_node("agent", call_model)
workflow.add_node("tools", tool_node)

# The graph starts with the 'agent' node
workflow.set_entry_point("agent")

# Add the conditional edge. After the 'agent' node, it will either
# call the 'tools' node or 'END' based on the 'should_continue' function.
workflow.add_conditional_edges(
    "agent",
    should_continue,
    {
        "tools": "tools",
        END: END
    }
)

# This is the loop: after the 'tools' node runs, it always goes back to the 'agent' node to
# let the LLM process the tool's output.
workflow.add_edge("tools", "agent")

# Compile the graph into a runnable application
app = workflow.compile()