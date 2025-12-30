# Agent Architecture Design

## Overview
This agent is designed to automate the comparison of Excel database exports (specifically v38 vs v39) to identify data changes. It uses an LLM (Gemini) generic reasoning engine to convert high-level user commands into specific tool executions.

## Components

### 1. The Brain (`agent.py`)
- **LLM**: Google Gemini Pro (via `google.generativeai`).
- **Logic**: ReAct-style loop. The agent reasons about the user request, checks its tools, executes them, and observes the output.
- **State**: Tracks whether data is "Initialized", "Loaded", or "Compared".

### 2. The Interaction (`run_agent_task.py`)
- CLI entry point.
- Interactive session loop.
- Captures User input and displays Agent output.

### 3. The Tools (`excel_database_comparison.py`)
- **initialize_comparator(file1, file2)**: Sets the files to work on.
- **load_data()**: Reads Excel files into Pandas DataFrames.
- **run_comparison()**: Performs the set logic to find Adds/Deletes/Mods.
- **generate_report(path)**: Writes the result to formatted Excel.
- **list_working_directory_files()**: Helper to let the agent "see" files.

### 4. Configuration
- **System Prompt** (`agent_system_prompt.py`): Defines the persona and generic instructions.
- **Environment**: `GEMINI_API_KEY` must be set.

## Workflow
1. **User** starts `run_agent_task.py`.
2. **User** types: "Compare the two data files in this folder."
3. **Agent** (LLM): Calls `list_working_directory_files`.
4. **Agent** (Tool): Returns `["DATA_v38.xlsx", "DATA_v39.xlsx", ...]`.
5. **Agent** (LLM): Reasoning -> "I see the files. I will initialize." -> Calls `initialize_comparator`.
6. **Agent** (LLM): Calls `load_data`.
7. **Agent** (LLM): Calls `run_comparison`.
8. **Agent** (LLM): Calls `generate_report`.
9. **Agent** (LLM): Returns text "I have compared the files and generated the report."
