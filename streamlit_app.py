import streamlit as st
import os
import time
from agent_ollama import OllamaDatabaseAgent

# Page Config
st.set_page_config(page_title="AI Database Agent", page_icon="🤖", layout="wide")

# Custom CSS for "Premium" feel
st.markdown("""
<style>
    .stApp {
        background-color: #0e1117;
        color: #fafafa;
    }
    .stButton>button {
        background-color: #FF4B4B;
        color: white;
        border-radius: 20px;
        padding: 0.5rem 2rem;
        border: none;
    }
    .stButton>button:hover {
        background-color: #FF2B2B;
    }
    .chat-message {
        padding: 1.5rem; border-radius: 0.5rem; margin-bottom: 1rem; display: flex
    }
    .chat-message.user {
        background-color: #2b313e
    }
    .chat-message.bot {
        background-color: #475063
    }
</style>
""", unsafe_allow_html=True)

# Title
st.title("🤖 Intelligent Database Comparison Agent")
st.caption("Powered by Ollama (Local LLM)")

# Sidebar for Configuration
with st.sidebar:
    st.header("⚙️ Configuration")
    model_name = st.text_input("Ollama Model Name", value="llama3")
    st.info("Make sure you have Ollama installed and running:\n`ollama serve`\n`ollama pull llama3`")
    
    st.divider()
    
    st.header("📂 Data Upload")
    uploaded_v38 = st.file_uploader("Upload Old File (Base Version)", type=["xlsx"])
    uploaded_v39 = st.file_uploader("Upload New File (Latest Version)", type=["xlsx"])
    
    if st.button("🔄 Reset Agent"):
        st.session_state.messages = []
        st.session_state.agent = None
        st.rerun()

# Initialize Session State
if "messages" not in st.session_state:
    st.session_state.messages = [{"role": "assistant", "content": "Hello! I am your AI agent. Upload your files and I can compare them for you/."}]

if "agent" not in st.session_state:
    st.session_state.agent = OllamaDatabaseAgent(model_name=model_name)

# Handling File Uploads
if uploaded_v38 and uploaded_v39:
    # Save files to disk so the comparator can read them (standard pandas read_excel path)
    with open("temp_v38.xlsx", "wb") as f:
        f.write(uploaded_v38.getbuffer())
    with open("temp_v39.xlsx", "wb") as f:
        f.write(uploaded_v39.getbuffer())
        
    # Check if we need to initialize the agent's comparator
    if st.session_state.agent.comparator is None:
        success, msg = st.session_state.agent.set_comparator(os.path.abspath("temp_v38.xlsx"), os.path.abspath("temp_v39.xlsx"))
        if success:
            st.toast(msg, icon="✅")
            
            # AUTOMATICALLY RUN THE WORKFLOW
            with st.status("🚀 Automatically processing files...", expanded=True) as status:
                st.write("📂 Loading data into memory...")
                res_load = st.session_state.agent._execute_tool("load_data")
                if "Error" in res_load:
                    status.update(label="❌ Error Loading", state="error")
                    st.error(res_load)
                    st.stop()
                st.write(res_load)
                
                st.write("🔍 Running comparison logic...")
                res_compare = st.session_state.agent._execute_tool("compare_databases")
                if "Error" in res_compare:
                    status.update(label="❌ Error Comparing", state="error")
                    st.error(res_compare)
                    st.stop()
                st.write(res_compare)
                
                st.write("📝 Generating Excel report...")
                res_report = st.session_state.agent._execute_tool("generate_report")
                if "Error" in res_report:
                    status.update(label="❌ Error Reporting", state="error")
                    st.error(res_report)
                    st.stop()
                st.write(res_report)
                
                # Extract filename from response (Expected: "✅ Report generated: <filename>")
                if "Report generated:" in res_report:
                    generated_file = res_report.split("Report generated:")[1].strip()
                    st.session_state['latest_report'] = generated_file
                
                status.update(label="✅ Processing Complete!", state="complete")
                
            # Add a final message to chat history so the user sees it there too
            st.session_state.messages.append({"role": "assistant", "content": f"I have automatically processed your files. The report is ready: {st.session_state.get('latest_report', 'unknown')}"})
            
        else:
            st.error(msg)
            
    # Show Download Button if report exists in session state
    if 'latest_report' in st.session_state and os.path.exists(st.session_state['latest_report']):
        with open(st.session_state['latest_report'], "rb") as file:
            st.download_button(
                label=f"📥 Download Report ({st.session_state['latest_report']})",
                data=file,
                file_name=st.session_state['latest_report'],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download_btn_sidebar"
            )
            
# Chat UI
for message in st.session_state.messages:
    with st.chat_message(message["role"]):
        st.markdown(message["content"])

# Chat Input (Disabled for automated flow)
# if prompt := st.chat_input("Ask the agent to compare files or generate a report..."):
#     ... (Logic removed to enforce automated flow)
