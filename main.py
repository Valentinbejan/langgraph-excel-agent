# main.py
import os
from agent import app
from langchain_core.messages import HumanMessage

# --- User Interaction Setup ---
# A simple way to manage the file path.
# We'll ask for it once at the start and validate it.
file_path = ""
while not file_path:
    temp_path = input("Please enter the path to your Excel file (e.g., 'BID - Grad de Finalizare (1).xlsx'): ")
    if os.path.exists(temp_path):
        file_path = temp_path
    else:
        print(f"Error: File not found at '{temp_path}'. Please check the path and try again.")
        # Provide a hint if the example file from the prompt exists
        example_file = "BID - Grad de Finalizare (1).xlsx"
        if os.path.exists(example_file):
            print(f"Hint: The example file '{example_file}' is available in this directory.")

print("-" * 50)
print(f"File '{file_path}' loaded.")
print("Universal Excel Bot is ready! Ask questions or give commands about the file.")
print("Example: 'What are the columns in this file?' or 'Add a row with data [value1, value2] under row containing XYZ.'")
print("You can now add rows above or below specific content!")
print("Type 'exit' to end.")
print("-" * 50)

conversation_history = []

while True:
    user_input = input("You: ")
    if user_input.lower() == 'exit':
        break
    
    # We inject the file path into the user's message so the LLM knows which file to work on.
    # This makes the agent stateless regarding the file path.
    prompt_with_context = f"Using the file at '{file_path}', {user_input}"
    
    # Add the user's message (with file context) to the conversation history
    conversation_history.append(HumanMessage(content=prompt_with_context))
    
    # Invoke the LangGraph agent
    result = app.invoke({"messages": conversation_history})
    
    # The final response is the last message in the returned state
    final_response = result["messages"][-1]
    
    # Add the bot's response to the history for future turns
    conversation_history.append(final_response)
    
    # Print the content of the response
    print(f"Bot: {final_response.content}")