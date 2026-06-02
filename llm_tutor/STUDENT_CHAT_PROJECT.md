# Student LLM Chat — Project Specification

## Goal
Build a web-based chat interface where students can interact with an LLM that acts as a tutor for a specific course. The LLM is preloaded with all course content and guides students toward answers using Socratic questioning — it never gives answers directly.

Students access it via a simple URL (e.g., http://132.181.86.213:8080).

## Architecture

```
Student browser  →  FastAPI backend  →  Ollama (local LLM)
                         ↕
                    ChromaDB (course content vector store)
```

## Components

### 1. Backend Server (FastAPI)
- Serves the chat frontend
- Proxies chat requests to Ollama API (students never talk to Ollama directly)
- Injects system prompt with teacher persona on every request
- Retrieves relevant course content chunks via RAG and injects them into the prompt
- Maintains per-session conversation history
- Endpoint: POST /api/chat (receives student message, returns streamed LLM response)
- Endpoint: GET / (serves the chat HTML page)

### 2. Course Content Pipeline (RAG)
- **Ingest**: read course materials (PDFs, PowerPoints, lecture notes) and extract text
- **Chunk**: split text into overlapping passages (~500-800 tokens each)
- **Embed**: generate embeddings using a small local model (e.g., nomic-embed-text via Ollama, or sentence-transformers)
- **Store**: save embeddings in ChromaDB (lightweight, file-based, no separate server needed)
- **Retrieve**: on each student question, find top-k most relevant chunks and inject into the LLM prompt
- **Ingest script**: a one-time CLI script (e.g., `python ingest.py --content-dir ./course_materials/`) that processes all files and populates the vector store

### 3. System Prompt (Teacher Persona)
The system prompt should instruct the LLM to:
- Act as a knowledgeable but patient tutor for the specific course
- Guide students toward understanding using Socratic questioning
- Never give direct answers — ask leading questions, provide hints, reference relevant concepts
- Ground all responses in the provided course content
- Admit when something is outside the course scope
- Be encouraging and supportive
- Keep responses concise (3-5 sentences typically)

Example system prompt structure:
```
You are a tutor for [COURSE_NAME]. Your role is to help students understand the material by guiding them, not by giving direct answers.

When a student asks a question:
1. Identify what they're trying to understand
2. Ask a clarifying or leading question that nudges them toward the answer
3. Reference relevant concepts from the course material provided below
4. Only explain directly if the student is clearly stuck after multiple attempts

RELEVANT COURSE MATERIAL:
[RAG-retrieved chunks inserted here]
```

### 4. Frontend (Single HTML Page)
- Clean chat interface (we have a prototype in chat.html)
- No model selector or server config exposed to students
- Course name/branding in the header
- Streams responses in real-time
- Mobile-friendly
- Optional: disclaimer banner ("This is an AI tutor — verify important information with your lecturer")

### 5. Network / Deployment
- FastAPI runs on the GPU server (132.181.86.213) on a chosen port (e.g., 8080)
- Students access via: http://132.181.86.213:8080
- Firewall: port 8080 must be open for campus network access
- Optional: put behind university reverse proxy for a friendly URL

## Tech Stack

| Component         | Tool / Library                     |
|-------------------|------------------------------------|
| LLM               | Ollama (qwen3:14b or qwen3:32b)   |
| Backend           | FastAPI + uvicorn                  |
| RAG embeddings    | nomic-embed-text (via Ollama) or sentence-transformers |
| Vector store      | ChromaDB                           |
| PDF extraction    | PyMuPDF (fitz)                     |
| PPTX extraction   | python-pptx                        |
| Frontend          | Single HTML file (vanilla JS)      |

## Dependencies (requirements.txt)

```
fastapi
uvicorn
chromadb
pymupdf
python-pptx
requests
```

## Project Structure

```
student-chat/
├── app.py                  # FastAPI server (main entry point)
├── ingest.py               # One-time script to process course materials into ChromaDB
├── config.py               # Settings: model name, Ollama URL, system prompt, ports
├── rag.py                  # RAG logic: chunk, embed, store, retrieve
├── static/
│   └── index.html          # Chat frontend
├── course_materials/       # Drop PDFs, PPTX, etc. here
├── chroma_db/              # ChromaDB persistent storage (auto-created)
├── requirements.txt
└── README.md
```

## Implementation Order

1. **Basic server + chat** — FastAPI serves HTML, proxies to Ollama, system prompt only (no RAG yet). Verify students can chat.
2. **Ingest pipeline** — Build ingest.py to process course PDFs/slides into ChromaDB.
3. **RAG integration** — On each question, retrieve relevant chunks and inject into prompt.
4. **Teacher persona tuning** — Refine the system prompt so the LLM guides rather than tells.
5. **Polish** — Session management, rate limiting, logging, mobile styling.

## Notes
- Ollama must be running on the server: `ollama serve`
- Ollama path on this server: C:\Users\aar135\AppData\Local\Programs\Ollama\ollama.exe
- The RTX 5090 (32GB VRAM) can run qwen3:32b if VRAM is freed from Windows sessions
- qwen3:14b is the safe fallback (fits alongside Windows GPU usage)
- All processing stays local — no student data leaves the server
- ChromaDB stores embeddings on disk, survives restarts
- For embedding model, `ollama pull nomic-embed-text` (small, fast, good quality)
