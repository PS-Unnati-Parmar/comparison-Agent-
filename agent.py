import os
import json
import google.generativeai as genai
from groq import Groq
import ollama
from dotenv import load_dotenv
from agent_system_prompt import AGENT_SYSTEM_PROMPT
from excel_database_comparison import ExcelDatabaseComparator

# Load environment variables
load_dotenv()

# =========================================================================
# CONFIGURATION
# =========================================================================

class DatabaseComparisonAgent:
    def __init__(self, api_key=None, provider="gemini", model_name=None, log_callback=None):
        self.comparator = None
        self.state = "IDLE"  # IDLE, INITIALIZED, LOADED, COMPARED
        self.chat_history = []
        self.log_callback = log_callback if log_callback else print
        self.provider = provider.lower()
        self.model = None
        self.client = None
        
        # Default model names if not provided
        self.model_name = model_name

        # Setup Model Provider
        if self.provider == "gemini":
            final_key = api_key if api_key else os.getenv("GEMINI_API_KEY")
            if final_key:
                genai.configure(api_key=final_key)
                self.model = genai.GenerativeModel("gemini-pro")
                self.chat = self.model.start_chat(history=[])
            else:
                self.log_callback("⚠️ WARNING: No Gemini API Key found.")
        
        elif self.provider == "groq":
            final_key = api_key if api_key else os.getenv("GROQ_API_KEY")
            if final_key:
                self.client = Groq(api_key=final_key)
                if not self.model_name: self.model_name = "llama3-70b-8192" # Using a strong model for reasoning
            else:
                self.log_callback("⚠️ WARNING: No Groq API Key found.")

        elif self.provider == "ollama":
            # Ollama runs locally, no API key usually needed.
            # We use the python library which connects to localhost:11434 by default
            if not self.model_name: self.model_name = "llama3" # Default to llama3
            self.log_callback(f"🚀 Using Local Ollama with model: {self.model_name}")

        # Add system prompt
        self.system_prompt = AGENT_SYSTEM_PROMPT

    def _get_available_tools(self):
        """Returns a JSON description of available tools for the LLM."""
        return [
            {
                "name": "initialize_comparator",
                "description": "Initialize the comparator with two Excel file paths (v38 and v39).",
                "parameters": {
                    "type": "object",
                    "properties": {
                        "file1_path": {"type": "string", "description": "Absolute path to the first Excel file (v38)"},
                        "file2_path": {"type": "string", "description": "Absolute path to the second Excel file (v39)"}
                    },
                    "required": ["file1_path", "file2_path"]
                }
            },
            {
                "name": "load_data",
                "description": "Load the data from the initialized Excel files into memory. Must be called after initialization.",
                "parameters": {"type": "object", "properties": {}}
            },
            {
                "name": "run_comparison",
                "description": "Run the logic to compare the two loaded datasets. Must be called after loading.",
                "parameters": {"type": "object", "properties": {}}
            },
            {
                "name": "generate_report",
                "description": "Generate the final Excel report with the comparison results.",
                "parameters": {
                    "type": "object",
                    "properties": {
                        "output_path": {"type": "string", "description": "Path to save the report (e.g., 'report.xlsx')"}
                    },
                    "required": ["output_path"]
                }
            },
            {
                "name": "get_summary",
                "description": "Get a text summary of the comparison statistics (added, deleted, modified counts).",
                "parameters": {"type": "object", "properties": {}}
            },
            {
                "name": "list_working_directory_files",
                "description": "List all files in the current directory to help locate Excel files.",
                "parameters": {"type": "object", "properties": {}}
            }
        ]

    def _query_model(self, prompt):
        """Helper to send prompt to the selected model and get text response."""
        if self.provider == "gemini":
            if not self.model: return "Error: Gemini not initialized."
            response = self.chat.send_message(prompt)
            return response.text.strip()
            
        elif self.provider == "groq":
            if not self.client: return "Error: Groq not initialized."
            
            # Groq doesn't have a stateful 'chat' object like utils, so we pass history if needed
            # For this simple implementation, we'll just send the full prompt context each time
            completion = self.client.chat.completions.create(
                model=self.model_name,
                messages=[
                    {"role": "system", "content": self.system_prompt},
                    {"role": "user", "content": prompt}
                ],
                temperature=0,
                max_tokens=1024,
                response_format={"type": "json_object"} # Force JSON for tool usage if supported or rely on prompt
            )
            return completion.choices[0].message.content.strip()

        elif self.provider == "ollama":
            try:
                response = ollama.chat(model=self.model_name, messages=[
                    {'role': 'system', 'content': self.system_prompt},
                    {'role': 'user', 'content': prompt},
                ], format='json') # Ollama supports format='json' to force valid JSON output
                return response['message']['content']
            except Exception as e:
                return f"Error querying Ollama: {str(e)}"
        
        return "Error: Unknown provider"

    def process_user_input(self, user_text):
        """
        Main Agent Loop with Multi-Step Execution
        """
        if (self.provider == "gemini" and not self.model) or (self.provider == "groq" and not self.client):
            return f"❌ Error: API Key for {self.provider} not found."

        # Initial Prompt construction
        # Note: We include system prompt in the messages for Groq, but also in the text for context if needed.
        # To simplify switching, we will keep the text-based prompt structure for the logical loop.
        
        full_prompt_text = f"""
Current Agent State: {self.state}

Available Tools:
{json.dumps(self._get_available_tools(), indent=2)}

INSTRUCTIONS:
- You are in a loop. You can call multiple tools in sequence if needed.
- If you call a tool, output ONLY valid JSON: {{ "tool": "name", "arguments": {{...}} }}
- If you are done or need to ask the user something, output text.
- Current User Request: "{user_text}"
"""

        try:
            # First interaction
            # For Gemini, system prompt is already in history or we send it.
            # For Groq, we handle it in _query_model.
            
            current_response_text = self._query_model(full_prompt_text)
            
            MAX_STEPS = 10
            steps = 0
            
            while steps < MAX_STEPS:
                # Check for Tool Call
                is_tool_call = False
                files_json_start = current_response_text.find('{')
                files_json_end = current_response_text.rfind('}')
                
                if files_json_start != -1 and "tool" in current_response_text:
                    try:
                        potential_json = current_response_text[files_json_start:files_json_end+1]
                        tool_call = json.loads(potential_json)
                        
                        if "tool" in tool_call:
                            is_tool_call = True
                            tool_name = tool_call.get("tool")
                            args = tool_call.get("arguments", {})
                            
                            self.log_callback(f"⚙️  (Step {steps+1}) Executing: {tool_name}")
                            
                            # Execute Tool
                            tool_result = self._execute_tool(tool_name, args)
                            
                            # Send result back to LLM
                            follow_up = f"Previous prompt: {full_prompt_text}\n\nTool '{tool_name}' Output: {tool_result}\n\nContinue? If done, provide summary."
                            # For Groq, we might need to maintain the conversation history list manually for best results,
                            # but purely iterative prompting works for simple tasks too.
                            
                            current_response_text = self._query_model(follow_up)
                            steps += 1
                            
                    except json.JSONDecodeError:
                        is_tool_call = False 
                
                if not is_tool_call:
                    return current_response_text
            
            return "⚠️ Agent stopped after maximum steps."

        except Exception as e:
            return f"❌ Agent Error: {str(e)}"

    def _execute_tool(self, tool_name, args):
        """Executes the mapped python function."""
        try:
            if tool_name == "initialize_comparator":
                return self.tool_initialize_comparator(args.get('file1_path'), args.get('file2_path'))
            elif tool_name == "load_data":
                return self.tool_load_data()
            elif tool_name == "run_comparison":
                return self.tool_run_comparison()
            elif tool_name == "generate_report":
                return self.tool_generate_report(args.get('output_path'))
            elif tool_name == "get_summary":
                return self.tool_get_summary()
            elif tool_name == "list_working_directory_files":
                return self.tool_list_files()
            else:
                return f"Unknown tool: {tool_name}"
        except Exception as e:
            return f"Tool Execution Error: {str(e)}"

    # =========================================================================
    # TOOL IMPLEMENTATIONS
    # =========================================================================

    def tool_list_files(self):
        files = [f for f in os.listdir('.') if os.path.isfile(f)]
        return f"Files in directory: {', '.join(files)}"

    def tool_initialize_comparator(self, file1, file2):
        # Resolve to absolute paths if just filenames are given
        if not os.path.isabs(file1): file1 = os.path.abspath(file1)
        if not os.path.isabs(file2): file2 = os.path.abspath(file2)
        
        if not os.path.exists(file1): return f"Error: File not found: {file1}"
        if not os.path.exists(file2): return f"Error: File not found: {file2}"

        self.comparator = ExcelDatabaseComparator(file1, file2)
        self.state = "INITIALIZED"
        return f"Comparator initialized with {os.path.basename(file1)} and {os.path.basename(file2)}"

    def tool_load_data(self):
        if not self.comparator: return "Error: Comparator not initialized. Use initialize_comparator first."
        self.comparator.load_excel_data()
        self.state = "LOADED"
        return "Data loaded successfully."

    def tool_run_comparison(self):
        if not self.comparator: return "Error: Comparator not initialized."
        results = self.comparator.compare_databases()
        self.state = "COMPARED"
        return f"Comparison done. Added: {len(results['added'])}, Deleted: {len(results['deleted'])}, Modified: {len(results['modified'])}"

    def tool_generate_report(self, output_path):
        if not self.comparator: return "Error: Comparator not initialized."
        if not output_path: output_path = "comparison_report.xlsx"
        self.comparator.generate_excel_report(output_path)
        return f"Report generated at {output_path}"

    def tool_get_summary(self):
        if not self.comparator or not self.comparator.added_records is not None:
            return "No comparison data found."
        
        added = len(self.comparator.added_records)
        deleted = len(self.comparator.deleted_records)
        modified = len(self.comparator.modified_records)
        return f"Stats - Added: {added}, Deleted: {deleted}, Modified: {modified}"
