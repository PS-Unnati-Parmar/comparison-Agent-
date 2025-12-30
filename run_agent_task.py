import os
import sys
from agent import DatabaseComparisonAgent

def run_interactive_session():
    print("🤖 Database Comparison Agent (AI Powered)")
    print("=========================================")
    print("Note: This agent requires a valid GEMINI_API_KEY environment variable.")
    
    agent = DatabaseComparisonAgent()
    
    if not agent.model:
        print("\n❌ CRITICAL: Agent failed to initialize LLM (Missing API Key).")
        print("Please set GEMINI_API_KEY and restart.")
        return

    print("\n✅ Agent Initialized. I am ready to help you compare Excel files.")
    print("   Tip: You can say 'Compare DATA_v38.xlsx and DATA_v39.xlsx'")
    print("   Type 'exit' to quit.\n")

    while True:
        try:
            user_input = input("👤 You: ")
            if user_input.lower() in ['exit', 'quit']:
                print("🤖 Agent: Goodbye!")
                break
                
            if not user_input.strip():
                continue

            print("🤖 Agent is thinking...", end="\r")
            
            # The agent processes the input (and may perform multiple tool calls internally if we upgrade it, 
            # currently it does single-turn tool use which is sufficient for many tasks or requires user follow-up)
            response = agent.process_user_input(user_input)
            
            # Clear the "thinking" line
            print(" " * 50, end="\r")
            print(f"🤖 Agent: {response}\n")

        except KeyboardInterrupt:
            print("\n🤖 Agent: Operation interrupted.")
            break
        except Exception as e:
            print(f"\n❌ Error: {e}")

if __name__ == "__main__":
    run_interactive_session()
