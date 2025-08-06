from langgraph.graph import StateGraph, END
from langchain.chains import ConversationalRetrievalChain, LLMChain
from langchain_community.vectorstores import FAISS
from langchain.memory import ConversationBufferMemory
from langchain_huggingface import HuggingFaceEmbeddings
from langchain_groq import ChatGroq
from langchain.document_loaders import PyPDFLoader
from langchain.memory import ConversationBufferMemory
from typing import TypedDict, Optional
from langchain.prompts import ChatPromptTemplate, PromptTemplate
from pptx import Presentation
from pptx.util import Inches
from langchain.sql_database import SQLDatabase
import sqlite3
import pandas as pd
import streamlit as st
import os
import ppt_utils_work  # Your PPT utilities module
from dotenv import load_dotenv
load_dotenv()

if 'messages' not in st.session_state:
    st.session_state.messages = []
st.set_page_config(page_title="Multi-Bot System", layout="wide")

# API Key configuration
groq_api_key = st.secrets["GROQ_API_KEY1"]
api_key = groq_api_key
embedding = HuggingFaceEmbeddings(model_name="all-MiniLM-L6-v2")

llm = ChatGroq(
    groq_api_key=api_key,
    model_name="llama-3.3-70b-versatile"
)

@st.cache_resource
def create_qa_chain(pdf_path):
    loader = PyPDFLoader(pdf_path)
    pages = loader.load_and_split()
    vectordb = FAISS.from_documents(pages, embedding)

    memory = ConversationBufferMemory(memory_key="chat_history", return_messages=True)

    qa_chain = ConversationalRetrievalChain.from_llm(
        llm=llm,
        retriever=vectordb.as_retriever(search_kwargs={"k": 4}),
        memory=memory
    )
    return qa_chain

# State schema
class AgentState(TypedDict):
    question: str
    answer: Optional[str]
    # PPT related fields
    ppt: Optional[bool]
    ppt_file_content: Optional[str]
    filename: Optional[str]
    summary: Optional[str]
    slide_plan: Optional[list]
    slide_visuals: Optional[list]
    slide_desc: Optional[list]
    slides_content: Optional[list]
    # Excel related fields
    excel: Optional[bool]
    excel_path: Optional[str]
    excel_name: Optional[str]
    # Agent identification
    agent_type: Optional[str]

# Create agents with their own PDFs
agent_a_chain = create_qa_chain("data/Diabetes_CT.pdf")
agent_c_chain = create_qa_chain("data/leukemia.pdf")

def escape_pipes(val):
    if isinstance(val, str):
        return val.replace("|", "\\|")
    return val

# Agent functions
def agent_a(state):
    result = agent_a_chain({"question": state["question"]})
    return {"answer": result["answer"], "agent_type": "Clinical Trial Agent for Phase 2 Diabetes"}

def agent_b(state):
    """SQL agent that queries database, formats results as a table, and saves to Excel if results exceed 5 rows."""
    llm_sql = ChatGroq(
        groq_api_key=api_key,
        model_name="llama-3.3-70b-versatile",
        temperature=0.4
    )
    
    prompt = ChatPromptTemplate.from_template(
        """
        You are a helpful assistant that translates natural language into SQL queries.
        Use the following database schema:

        {schema}
        
        Translate the following question into a SQL query:

        Question: {question}

        SQL Query:

        Return only the SQL query in response and nothing else. 
        Don't add any backticks in response
        """
    )
    
    try:
        # Generate SQL query
        chain = LLMChain(llm=llm_sql, prompt=prompt)
        db = SQLDatabase.from_uri("sqlite:///./test.db")
        schema = db.get_table_info()
        sql_query = chain.run({"schema": schema, "question": state["question"]})
        
        # Execute query and get results
        conn = sqlite3.connect('test.db')
        df_full = pd.read_sql_query(sql_query, conn)
        
        # Get display version (top 5 rows)
        df_display = df_full.head(5)
        escaped_df_display = df_display.applymap(escape_pipes)
        
        # Prepare base response
        response = {"answer": escaped_df_display.to_markdown(index=False), "agent_type": "Clinical Trial Database Agent", "excel": False}
        
        # If more than 5 rows, save to Excel
        if len(df_full) > 5:
            excel_filename = "query_results.xlsx"
            excel_path = os.path.join("output", excel_filename)
            
            # Ensure output directory exists
            os.makedirs("output", exist_ok=True)
            
            # Save full results to Excel
            df_full.to_excel(excel_path, index=False)
            
            # Update response with Excel info
            response.update({"excel": True, "excel_path": excel_path, "excel_name": excel_filename,
                "answer": (f"{escaped_df_display.to_markdown(index=False)}\n\n"
                          f"*Showing top 5 of {len(df_full)} results. "
                          f"Download Excel file for complete data.*")
            })
        
        conn.close()
        return response
        
    except Exception as e:
        print(f"Error in agent_b: {e}")
        return {"answer": f"Error processing query: {str(e)}", "agent_type": "Clinical Trial Database Agent Error"}
    finally:
        if 'conn' in locals():
            conn.close()

def agent_c(state):
    result = agent_c_chain({"question": state["question"]})
    return {"answer": result["answer"], "agent_type": "Protocol Agent for Leukemia"}

def agent_d(state):
    llm_generic = ChatGroq(
        groq_api_key=api_key,
        model_name="llama-3.3-70b-versatile",
        temperature=0.4
    )
    prompt = ChatPromptTemplate.from_template(
        """
        You are a helpful assistant that can answer generic questions about the multi agent system which is built to answer questions related to Cancer,
        Leukemia in children and Empagliflozin a drug for Type 2 Diabetes.

        Question: {question}

        Response:
        """
    )
    chain = LLMChain(llm=llm_generic, prompt=prompt)

    result = chain.run({"question": state["question"]})
    return {"answer": result, "agent_type": "Generic Assistant"}

def agent_e(state):
    """PPT Generation Agent using ppt_utils"""
    try:
        question = state["question"]
        pdf_path = "data/sdlc_2.pdf"
        
        # Ensure output directory exists
        os.makedirs("output", exist_ok=True)
        
        # Load and summarize PDF
        pdf_data = ppt_utils_work.load_pdf_with_pymupdf(pdf_path)
        pdf_summary = ppt_utils_work.summarize_pdf(pdf_data, api_key)
        
        # Plan slide deck
        slide_plan_details = ppt_utils_work.plan_slide_deck(pdf_summary, question, pdf_path, api_key)
        slide_plan = slide_plan_details['slide_plan']
        slide_descriptions = slide_plan_details['slide_desc']
        slide_visuals = slide_plan_details['slide_visuals']
        
        # Generate slide content
        slides_content = ppt_utils_work.generate_slide_content(
            pdf_summary, question, slide_plan, slide_visuals, slide_descriptions, api_key
        )
        
        # Build PPT
        ppt_path = ppt_utils_work.build_ppt(slides_content['slides_content'], slide_visuals)
        
        response = {
            "answer": f"Slide deck created successfully! The presentation contains {len(slide_plan)} slides covering the key aspects of your question about SDLC.",
            "ppt": True,
            "ppt_file_content": ppt_path,
            "filename": "sdlc_presentation.pptx",
            "agent_type": "Slide Deck Generation Agent"
        }
        
        return response
        
    except Exception as e:
        print(f"Error in agent_e (PPT): {e}")
        return {
            "answer": f"Error creating presentation: {str(e)}",
            "agent_type": "Slide Deck Generation Agent - Error"
        }

def error_handler_agent(state):
    return {"answer": "The question seems to be out of context, please ask something else.", "agent_type": "Error Handler"}

# Agent descriptions for router
agent_descriptions = {
    "agent_a": "An expert in answering questions related to Clinical Phase 3 for Diabetes with a PDF name as: Empagliflozin for Type 2 Diabetes Mellitus: An Overview of Phase 3 Clinical Trials",
    "agent_b": "A SQL expert agent which is capable of answering questions from the sqlite database that contains structured information related to various cancer studies. It includes detailed records of study attributes, likely involving metadata such as study titles, cancer types, institutions, study status, dates, and other relevant biomedical or research parameters.",
    "agent_c": "An expert in answering questions related to the Protocol Manual for Leukemia, the protocol contains details relevant to: Compliance with a protocol for acute lymphoblastic leukemia in childhood",
    "agent_d": "You are an expert in answering generic questions which can be about you or your work related questions.",
    "agent_e": "An agent that is expert in creating PowerPoint presentations (PPT's) and slide decks based on the SDLC process documentation. This agent can create comprehensive presentations with proper slide structure, content, and visual elements."
}

def supervisor_router(state):
    question = state["question"]

    system_prompt = """
    You are a router for a multi-agent system. Given a user question and a list of available agents with their descriptions,
    choose the best agent to handle the query.

    If any of the user question is not directly related to any of the agents, return "No agent selected".

    For response only return the Agent name and nothing else.

    Agents:
    {agent_list}

    User question:
    {question}
    """

    prompt = PromptTemplate.from_template(system_prompt)
    formatted_prompt = prompt.format(
        agent_list="\n".join([f"{name}: {desc}" for name, desc in agent_descriptions.items()]),
        question=question
    )

    response = llm.invoke(formatted_prompt)
    selected = response.content.strip().lower()
    print("Router agent selection:", selected)
    
    # Sanitize response to match node names
    if "agent_a" in selected:
        return "agent_a"
    elif "agent_b" in selected:
        return "agent_b"
    elif "agent_c" in selected:
        return "agent_c"
    elif "agent_d" in selected:
        return "agent_d"
    elif "agent_e" in selected:
        return "agent_e"
    else:
        print("No matching agent found")
        return "error_handler_agent"

@st.cache_resource
def chatbot_func():
    print("Initializing chatbot workflow...")
    
    # LangGraph Workflow
    workflow = StateGraph(state_schema=AgentState)
    workflow.add_node("supervisor", supervisor_router)
    workflow.add_node("agent_a", agent_a)
    workflow.add_node("agent_b", agent_b)
    workflow.add_node("agent_c", agent_c)
    workflow.add_node("agent_d", agent_d)
    workflow.add_node("agent_e", agent_e)
    workflow.add_node("error_handler_agent", error_handler_agent)
    workflow.set_conditional_entry_point(supervisor_router)

    workflow.add_edge("agent_a", END)
    workflow.add_edge("agent_b", END)
    workflow.add_edge("agent_c", END)
    workflow.add_edge("agent_d", END)
    workflow.add_edge("agent_e", END)
    workflow.add_edge("error_handler_agent", END)
    
    return workflow.compile()

graph = chatbot_func()

# Custom CSS for left alignment
st.markdown("""
<style>
    .main .block-container {
        padding-left: 2rem;
        padding-right: 10rem;
    }
</style>
""", unsafe_allow_html=True)

# Initialize session state for chat history
if "chat_history" not in st.session_state:
    st.session_state.chat_history = []

# st.markdown("<h1 style='text-align: center;'>Multi-Bot System</h1>", unsafe_allow_html=True)
# st.markdown("""
# <div style='text-align: center; padding: 20px;'>
#     <div style='display: flex; justify-content: center; align-items: center; gap: 15px;'>
#         <img src='https://raw.githubusercontent.com/microsoft/fluentui-emoji/main/assets/Robot/3D/robot_3d.png' 
#              width='60px' 
#              alt='Bot Logo'/>
#         <h1>Multi-Bot System</h1>
#     </div>
#     <div style='max-width: 800px; margin: 20px auto; color: #666; font-size: 1.1em; line-height: 1.5;'>
#         A multi-agent bot system with multiple specialized agents to collaboratively process and answer queries. 
#         Each agent contributes its domain expertise, enabling accurate, context-aware responses.
#     </div>
#     <div style='max-width: 800px; margin: 10px auto; color: #555; font-size: 0.9em; line-height: 1.4;'>
#         <p>Our system includes specialized agents for:</p>
#         <ul style='list-style: none; padding: 0;'>
#             <li> Clinical Trial Agent for Phase 2 Diabetes</li>
#             <li> Clinical Trial Database Agent</li>
#             <li> Protocol Agent for Leukemia</li>
#             <li> Slide Deck Generation Agent</li>
#         </ul>
#     </div>
#     <hr style='margin: 20px auto; width: 50%; border-color: #ddd;'>
# </div>
# """, unsafe_allow_html=True)
st.markdown("""
<div style='padding: 20px;'>
    <div style='display: flex; justify-content: center; align-items: center; gap: 15px; margin-bottom: 1.5rem;'>
        <img src='https://raw.githubusercontent.com/microsoft/fluentui-emoji/main/assets/Robot/3D/robot_3d.png' 
             width='60px' 
             alt='Bot Logo'/>
        <h1 style='margin: 0;'>Multi-Bot System</h1>
    </div>
    <div style='max-width: 800px; margin: 0 auto; text-align: left;'>
        <p style='color: #666; font-size: 1.1em; line-height: 1.5; margin-bottom: 1.5rem;'>
            A multi-agent bot system with multiple specialized agents to collaboratively process and answer queries. 
            Each agent contributes its domain expertise, enabling accurate, context-aware responses.
        </p>
        <p style='font-weight: 600; color: #555; margin-bottom: 0.5rem;'>
            Our system includes specialized agents for:
        </p>
        <div style='padding-left: 1rem; color: #555; font-size: 1em; line-height: 1.6;'>
            Clinical Trial Agent for Phase 2 Diabetes<br>
            Clinical Trial Database Agent<br>
            Protocol Agent for Leukemia<br>
            Slide Deck Generation Agent
        </div>
    </div>
    <hr style='margin: 20px -20px; border: none; height: 1px; background-color: #ddd; width: calc(100% + 40px);'>
</div>
""", unsafe_allow_html=True)

# Display previous chat history
for message in st.session_state.chat_history:
    if message["sender"] == "Human":
        with st.chat_message("Human"):
            st.markdown(message["content"])
    elif message["sender"] == "AI":
        with st.chat_message("AI"):
            if message.get("agent_type"):
                # st.markdown(
                #     f"<h3 style='color: #2b01be;'><small>Answer from the </small><b style='font-weight:900;'>{message['agent_type']}</b></h3>",
                #     unsafe_allow_html=True
                # )
                st.markdown(
                    f"""
                    <div style="display: flex; align-items: center; gap: 0.5rem;">
                    <span style="font-size: 1.25rem; color: #2b01be;">
                        Answer from the <b>{message['agent_type']}</b>
                    </span>
                    </div>
                    """,
                    unsafe_allow_html=True
                )
            
            # Display answer
            st.markdown(message["content"])
            
            # Download buttons
            col1, col2 = st.columns(2)
            
            # PPT download
            if message.get("ppt", False):
                with col1:
                    try:
                        with open(message["ppt_file_content"], "rb") as f:
                            ppt_bytes = f.read()
                        st.download_button(
                            "📊 Download PPT",
                            ppt_bytes,
                            message.get("filename", "presentation.pptx"),
                            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                            key=f"ppt_{message['id']}"
                        )
                    except Exception as e:
                        st.error(f"Could not open PPT: {e}")
            
            # Excel download
            if message.get("excel", False):
                with col2:
                    try:
                        with open(message["excel_path"], "rb") as f:
                            excel_bytes = f.read()
                        st.download_button(
                            "📈 Download Excel",
                            excel_bytes,
                            message.get("excel_name", "data.xlsx"),
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"excel_{message['id']}"
                        )
                    except Exception as e:
                        st.error(f"Could not open Excel: {e}")

st.markdown(
    """
    <p style='margin-bottom:0.5rem; color:gray; font-size:0.9em;'>
      🤖 Responses are generated using LLMs and may not always be accurate.
      Please verify any critical information.
    </p>
    """,
    unsafe_allow_html=True,
)
# Input for new user query
user_query = st.chat_input("Enter your question...")

if user_query is not None and user_query.strip() != "":
    # Generate unique ID for this conversation
    message_id = len(st.session_state.chat_history)
    
    # Append the human message to chat history
    st.session_state.chat_history.append({
        "sender": "Human", 
        "content": user_query,
        "id": message_id
    })
    
    # Display the human message
    with st.chat_message("Human"):
        st.markdown(user_query)
    
    # Get response from your graph
    with st.chat_message("AI"):
        with st.spinner("Getting response..."):
            result = graph.invoke({"question": user_query})
        
        agent_type = result.get("agent_type", "Assistant")
        if agent_type:
            # st.markdown(
            #     f"<h3 style='color: #2b01be;'><small>Answer from the </small><b style='font-weight:900;'>{agent_type}</b></h3>",
            #     unsafe_allow_html=True
            # )
            st.markdown(
                f"""
                <div style="display: flex; align-items: center; gap: 0.5rem;">
                <span style="font-size: 1.25rem; color: #2b01be;">
                    Answer from the <b>{agent_type}</b>
                </span>
                </div>
                """,
                unsafe_allow_html=True
            )
        
        # Display answer
        answer = result.get("answer", "No answer returned.")
        st.markdown(answer)
        
        # Download buttons
        col1, col2 = st.columns(2)
        
        # PPT download
        if result.get("ppt", False):
            with col1:
                try:
                    with open(result["ppt_file_content"], "rb") as f:
                        ppt_bytes = f.read()
                    st.download_button(
                        "📊 Download PPT",
                        ppt_bytes,
                        result.get("filename", "presentation.pptx"),
                        "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        key=f"ppt_current_{message_id}"
                    )
                except Exception as e:
                    st.error(f"Could not open PPT: {e}")
        
        # Excel download
        if result.get("excel", False):
            with col2:
                try:
                    with open(result["excel_path"], "rb") as f:
                        excel_bytes = f.read()
                    st.download_button(
                        "📈 Download Excel",
                        excel_bytes,
                        result.get("excel_name", "data.xlsx"),
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"excel_current_{message_id}"
                    )
                except Exception as e:
                    st.error(f"Could not open Excel: {e}")
    
    # Append the AI response to chat history
    st.session_state.chat_history.append({
        "sender": "AI",
        "content": answer,
        "agent_type": agent_type,
        "ppt": result.get("ppt", False),
        "ppt_file_content": result.get("ppt_file_content"),
        "filename": result.get("filename"),
        "excel": result.get("excel", False),
        "excel_path": result.get("excel_path"),
        "excel_name": result.get("excel_name"),
        "id": message_id
    })