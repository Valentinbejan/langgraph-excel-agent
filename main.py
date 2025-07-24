# main.py
from agent import app
from langchain_core.messages import HumanMessage

conversation_history = []

print("Smarter Excel Bot is ready! Ask a question or give a command. Type 'exit' to end.")
print("-" * 50)

while True:
    user_input = input("You: ")
    if user_input.lower() == 'exit':
        break
    
    conversation_history.append(HumanMessage(content=user_input))
    
    result = app.invoke({"messages": conversation_history})
    
    final_response = result["messages"][-1]
    conversation_history.append(final_response)
    
    print(f"Bot: {final_response.content}")