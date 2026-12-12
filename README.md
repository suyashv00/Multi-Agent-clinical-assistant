# Multi-Agent Clinical Trial Assistant

A Streamlit chatbot that routes each question to one of five specialized agents for
clinical-trial and protocol documents, orchestrated with LangGraph.

## What this is

Instead of one generic RAG bot, an LLM-based supervisor reads the question and routes it
to the agent built for that job:

- **Clinical trial agent** — RAG over a Phase 3 diabetes trial PDF (FAISS + sentence
  embeddings, conversational memory).
- **Protocol agent** — RAG over a pediatric leukemia treatment protocol PDF.
- **Database agent** — translates the question into SQL, runs it against a SQLite
  database of cancer studies, and returns a formatted table; result sets over 5 rows are
  also written to a downloadable Excel file.
- **Slide-deck agent** — summarizes a source PDF, plans a slide outline, generates
  per-slide content, and assembles a downloadable PowerPoint deck.
- **Generic agent** — answers questions about the system itself when nothing else
  matches.
- If the question doesn't fit any agent, a fallback handler says so instead of guessing.

## Architecture

```
user question
      │
      ▼
 supervisor (LLM router, picks one of 5 agents by description)
      │
      ├─ agent_a   RAG: diabetes trial PDF (FAISS + ConversationalRetrievalChain)
      ├─ agent_b   Text-to-SQL: question → SQL → SQLite → table (+ Excel for >5 rows)
      ├─ agent_c   RAG: leukemia protocol PDF
      ├─ agent_d   Generic Q&A about the system
      └─ agent_e   PDF → summary → slide plan → slide content → .pptx
      │
      ▼
 Streamlit chat UI (download buttons for PPT / Excel outputs)
```

Built with LangGraph for orchestration, LangChain for the RAG chains and SQL agent,
FAISS for vector search, Hugging Face sentence embeddings, and Groq-hosted Llama 3.3 70B
for generation. The slide-deck agent uses `python-pptx` and PyMuPDF for PDF parsing.

## Run it

```bash
pip install -r requirements.txt
streamlit run app.py
```

Requires a Groq API key (`GROQ_API_KEY1` in Streamlit secrets) and the sample PDFs /
SQLite database in `data/`.

## Notes

This was built to explore a supervisor-routed multi-agent pattern — one LLM decides
*which* specialist should answer, rather than every query going through the same
retrieval pipeline. The sample documents (a diabetes trial PDF, a leukemia protocol, and
a cancer-studies database) are illustrative, not real patient data.
