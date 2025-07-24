from agent import app
from langchain_core.messages import HumanMessage

# We will maintain the conversation history in this list.
# This is important so the agent remembers previous parts of the conversation.
conversation_history = []

print("Excel Compliance Bot is ready! Ask a question or give a command. Type 'exit' to end.")
print("-" * 50)

while True:
    # Get input from the user
    user_input = input("You: ")
    if user_input.lower() == 'exit':
        break
    
    # Add the user's message to the conversation history
    conversation_history.append(HumanMessage(content=user_input))
    
    # Invoke the LangGraph agent with the current conversation history
    result = app.invoke({"messages": conversation_history})
    
    # The agent's final response is the last message in the result
    final_response = result["messages"][-1]
    
    # Add the AI's response to the history as well
    conversation_history.append(final_response)
    
    # Print the response content for the user
    print(f"Bot: {final_response.content}")