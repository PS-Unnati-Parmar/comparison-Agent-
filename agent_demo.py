import os
import sys
from excel_database_comparison import ExcelDatabaseComparator

# In a real Agent, this would be handled by an LLM (OpenAI/Gemini)
# attempting to map user text to these specific tools.

class DatabaseComparisonAgent:
    def __init__(self):
        self.comparator = None
        self.state = "IDLE"  # IDLE, LOADED, COMPARED
        self.messages = []

    def process_user_input(self, user_text):
        """
        This is the 'Brain' of the agent.
        In a real scenario, you send `user_text` to an LLM, and the LLM returns a function call.
        Here, we simulate that logic with simple if/else for demonstration.
        """
        user_text = user_text.lower()
        response = ""

        if "set files" in user_text or "init" in user_text:
            # Simulated: Extraction of parameters from text
            # In real AI, the LLM extracts these paths
            v38 = r"c:\ident_agent\DATA_v38.xlsx"
            v39 = r"c:\ident_agent\DATA_v39.xlsx"
            
            response = self.tool_initialize_comparator(v38, v39)

        elif "load" in user_text:
            if not self.comparator:
                 return "❌ You need to tell me which files to use first! (Try 'set files')"
            response = self.tool_load_data()

        elif "compare" in user_text:
            if self.state == "IDLE":
                return "❌ Please load data first."
            response = self.tool_run_comparison()

        elif "report" in user_text:
            if self.state != "COMPARED":
                return "❌ I haven't finished the comparison yet."
            response = self.tool_generate_report()

        elif "summary" in user_text or "stats" in user_text:
            if self.state != "COMPARED":
                return "❌ No comparison data available."
            response = self.tool_get_summary()

        elif "help" in user_text:
            response = """
🤖 **Agent Capabilities:**
1. 'set files' - Initialize with default files
2. 'load' - Read the Excel files
3. 'compare' - Run the comparison logic
4. 'summary' - Show the stats
5. 'report' - Generate the Excel file
6. 'exit' - Quit
            """
        else:
            response = "I didn't understand that. Type 'help' to see what I can do."

        return response

    # =========================================================================
    # TOOLS (The Skills) - Wrappers around your existing logic
    # =========================================================================

    def tool_initialize_comparator(self, file1, file2):
        try:
            self.comparator = ExcelDatabaseComparator(file1, file2)
            return f"✅ Okay, I'm ready to work with:\n  File 1: {file1}\n  File 2: {file2}"
        except Exception as e:
            return f"❌ Error initializing: {str(e)}"

    def tool_load_data(self):
        try:
            self.comparator.load_excel_data()
            self.state = "LOADED"
            return "✅ Data loaded into memory."
        except Exception as e:
            return f"❌ Error loading data: {str(e)}"

    def tool_run_comparison(self):
        try:
            results = self.comparator.compare_databases()
            self.state = "COMPARED"
            added = len(results['added'])
            deleted = len(results['deleted'])
            modified = len(results['modified'])
            return f"✅ Comparison Complete.\n  - Added: {added}\n  - Deleted: {deleted}\n  - Modified: {modified}"
        except Exception as e:
            return f"❌ Error comparing: {str(e)}"

    def tool_generate_report(self):
        try:
            filename = r"c:\ident_agent\agent_generated_report.xlsx"
            self.comparator.generate_excel_report(filename)
            return f"✅ Report generated: {filename}"
        except Exception as e:
            return f"❌ Error generating report: {str(e)}"

    def tool_get_summary(self):
        # We can implement a custom summary string return here
        if self.comparator:
            # We capture stdout or just format a string
            added = len(self.comparator.added_records)
            deleted = len(self.comparator.deleted_records)
            return f"📊 Current Stats: +{added} / -{deleted} records."

# =============================================================================
# MAIN LOOP
# =============================================================================
def run_agent():
    print("🤖 Database Comparison Agent Initialized.")
    print("Type 'help' for commands.")
    
    agent = DatabaseComparisonAgent()

    while True:
        user_input = input("\n👤 User: ")
        if user_input.lower() in ['exit', 'quit']:
            print("🤖 Agent: Goodbye!")
            break
        
        # Agent "Thinks" and "Acts"
        response = agent.process_user_input(user_input)
        
        print(f"🤖 Agent: {response}")

if __name__ == "__main__":
    run_agent()
