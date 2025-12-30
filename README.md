# 🤖 AI Database Comparison Agent

A "Local First" Agentic AI tool that automatically compares two Excel database versions and generates a detailed audit report. 

Powered by **Ollama** (Llama 3) and **Streamlit**.

## 🌟 Features
*   **100% Local Processing**: Uses local LLMs (via Ollama) so no data leaves your machine.
*   **Agentic Workflow**: You don't run scripts; you give the Agent files, and it decides how to process them.
*   **Automatic Diffing**: Identifies Added (A), Deleted (D), and Modified (M) records.
*   **Detailed Insights**: For modified records, shows exactly which fields changed (`Old Value -> New Value`).
*   **No Hardcoding**: The Agent dynamically selects tools based on the conversation context.

## 🛠️ Prerequisites

1.  **Python 3.10+** installed.
2.  **Ollama** installed and running.
    *   Download from [ollama.com](https://ollama.com).
    *   Pull the default model: 
        ```bash
        ollama pull llama3
        ```

## 📦 Installation

1.  Clone this repository.
2.  Install the required Python packages:
    ```bash
    pip install -r requirements.txt
    ```

## 🚀 How to Run

1.  **Start Ollama Backend** (in a separate terminal):
    ```bash
    ollama serve
    ```

2.  **Launch the App**:
    ```bash
    streamlit run streamlit_app.py
    ```

3.  **Usage**:
    *   Open your browser to the URL shown (usually `http://localhost:8501`).
    *   Upload your "Old" Excel file (Base Version).
    *   Upload your "New" Excel file (Latest Version).
    *   The Agent will automatically process the files and generate a download link for the report.

## 📁 Project Structure

*   `streamlit_app.py`: The Frontend UI.
*   `agent_ollama.py`: The "Brain" (AI Logic).
*   `excel_database_comparison.py`: The "Hands" (Data Processing Logic).
*   `requirements.txt`: Project dependencies.
