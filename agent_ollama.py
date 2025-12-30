import json
import ollama
from excel_database_comparison import ExcelDatabaseComparator

class OllamaDatabaseAgent:
    def __init__(self, model_name="llama3"):
        self.model = model_name
        self.comparator = None
        self.system_prompt = """
You are the Database Comparison Agent. Your job is to help users compare two Excel databases (v38 and v39).
You have access to a specific set of tools to perform actions.

TOOLS AVAILABLE:
1. `initialize_comparator`: Use this when the user has uploaded new files. (Context: Files are already at specific paths handled by the system).
2. `load_data`: Reads the Excel files into memory. Must be done before comparing.
3. `compare_databases`: Runs the logic to find added, deleted, and modified records.
4. `get_summary`: Returns a short statistical summary of the comparison.
5. `generate_report`: Creates the final Excel files.

INSTRUCTIONS:
- When the user asks to do something that requires a tool, you MUST respond with a JSON object in this EXACT format:
  {"tool": "tool_name", "reason": "short explanation"}
- Do NOT include any other text when invoking a tool. Just the JSON.
- If no tool is needed (just chatting), respond normally as text.
- If the user asks to "start" or "do it all", you can process step-by-step. Start with `load_data` if initialized.
- If the user explicitly asks for the report, call `generate_report`.

Current functionalities are strictly limited to the tools listed.
"""

    def set_comparator(self, v38_path, v39_path):
        """Initialize the inner tool with file paths."""
        try:
            self.comparator = ExcelDatabaseComparator(v38_path, v39_path)
            return True, "✅ Comparator initialized with uploaded files."
        except Exception as e:
            return False, f"❌ Error initializing comparator: {str(e)}"

    def chat(self, user_input, history=[]):
        """
        Process a user input, interact with Ollama, and execute tools if requested.
        Returns the final agent response string.
        """
        # 1. Construct messages for Ollama
        messages = [{'role': 'system', 'content': self.system_prompt}]
        
        # Add history
        for msg in history:
            messages.append(msg)
            
        # Add current user input
        messages.append({'role': 'user', 'content': user_input})

        # 2. Call Ollama
        try:
            response = ollama.chat(model=self.model, messages=messages)
            content = response['message']['content']
        except Exception as e:
            return f"❌ Error connecting to Ollama: {str(e)}. Make sure Ollama is running (`ollama serve`)."

        # 3. Check for Tool Invocation (JSON detection)
        if "{" in content and "tool" in content:
            try:
                # Attempt to parse JSON (handling potential markdown wrappers)
                json_str = content
                if "```json" in json_str:
                    json_str = json_str.split("```json")[1].split("```")[0]
                elif "```" in json_str:
                    json_str = json_str.split("```")[1].split("```")[0]
                
                tool_req = json.loads(json_str.strip())
                tool_name = tool_req.get("tool")
                
                # EXECUTE TOOL
                execution_result = self._execute_tool(tool_name)
                
                # 4. Feed result back to Ollama to get a natural response
                follow_up_messages = messages.copy()
                follow_up_messages.append({'role': 'assistant', 'content': content})
                follow_up_messages.append({'role': 'user', 'content': f"Tool Output: {execution_result}. Please inform the user."})
                
                final_response = ollama.chat(model=self.model, messages=follow_up_messages)
                return final_response['message']['content']

            except json.JSONDecodeError:
                # If parsing fails, just return the content (maybe it wasn't a tool call)
                return content
            except Exception as e:
                return f"❌ Error executing tool: {str(e)}"
        
        return content

    def _execute_tool(self, tool_name):
        """Executes the specific python logic based on tool name."""
        if not self.comparator and tool_name != "initialize_comparator":
            return "❌ Error: No files loaded. Please upload files and ask to initialize first."

        if tool_name == "initialize_comparator":
            return "Comparator is managed via the UI file uploader. Please ensure files are uploaded."

        if tool_name == "load_data":
            try:
                self.comparator.load_excel_data()
                return "✅ Data successfully loaded into memory."
            except Exception as e:
                return f"❌ Error loading data: {str(e)}"

        elif tool_name == "compare_databases":
            try:
                res = self.comparator.compare_databases()
                summary = f"Comparison done. Added: {len(res['added'])}, Deleted: {len(res['deleted'])}, Modified: {len(res['modified'])}"
                return f"✅ {summary}"
            except Exception as e:
                return f"❌ Error comparing: {str(e)}"

        elif tool_name == "get_summary":
            if not self.comparator.added_records:
                return "No comparison data found. Run 'compare' first."
            return f"Summary: +{len(self.comparator.added_records)} / -{len(self.comparator.deleted_records)} / ~{len(self.comparator.modified_records)}"

        elif tool_name == "generate_report":
            try:
                # Generate unique timestamped filename
                from datetime import datetime
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                output_path = f"comparison_report_{timestamp}.xlsx"
                
                self.comparator.generate_excel_report(output_path)
                return f"✅ Report generated: {output_path}"
            except Exception as e:
                return f"❌ Error generating report: {str(e)}"

        return f"Unknown tool: {tool_name}"
