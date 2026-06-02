"""FastAPI server for the ENCN205 LLM Tutor."""

import json
import uuid
from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
import requests

from config import OLLAMA_BASE_URL, MODEL_NAME, SYSTEM_PROMPT, HOST, PORT

app = FastAPI()

# Per-session conversation history (in-memory, lost on restart)
sessions: dict[str, list[dict]] = {}

MAX_HISTORY = 20  # keep last N messages per session


@app.get("/", response_class=HTMLResponse)
async def index():
    with open("static/index.html", encoding="utf-8") as f:
        return f.read()


@app.post("/api/chat")
async def chat(request: Request):
    body = await request.json()
    message = body.get("message", "").strip()
    session_id = body.get("session_id", str(uuid.uuid4()))

    if not message:
        return {"error": "Empty message"}

    # Get or create session history
    if session_id not in sessions:
        sessions[session_id] = []
    history = sessions[session_id]

    # Build the system prompt (no RAG yet -- placeholder for context)
    system = SYSTEM_PROMPT.replace("{{context}}", "(No course materials loaded yet -- RAG pipeline not active.)")

    # Build messages for Ollama
    messages = [{"role": "system", "content": system}]
    messages.extend(history[-MAX_HISTORY:])
    messages.append({"role": "user", "content": message})

    # Add user message to history
    history.append({"role": "user", "content": message})

    def generate():
        try:
            resp = requests.post(
                f"{OLLAMA_BASE_URL}/api/chat",
                json={"model": MODEL_NAME, "messages": messages, "stream": True},
                stream=True,
                timeout=120,
            )
            resp.raise_for_status()

            full_response = []
            for line in resp.iter_lines():
                if line:
                    chunk = json.loads(line)
                    token = chunk.get("message", {}).get("content", "")
                    if token:
                        full_response.append(token)
                        yield f"data: {json.dumps({'token': token, 'session_id': session_id})}\n\n"
                    if chunk.get("done"):
                        break

            # Save assistant response to history
            history.append({"role": "assistant", "content": "".join(full_response)})

            # Trim history
            if len(history) > MAX_HISTORY * 2:
                sessions[session_id] = history[-MAX_HISTORY:]

            yield f"data: {json.dumps({'done': True, 'session_id': session_id})}\n\n"

        except requests.ConnectionError:
            yield f"data: {json.dumps({'error': 'Cannot connect to Ollama. Is it running? Start it with: ollama serve'})}\n\n"
        except Exception as e:
            yield f"data: {json.dumps({'error': str(e)})}\n\n"

    return StreamingResponse(generate(), media_type="text/event-stream")


if __name__ == "__main__":
    import uvicorn
    print(f"Starting ENCN205 LLM Tutor on http://localhost:{PORT}")
    print(f"Model: {MODEL_NAME}")
    print(f"Ollama: {OLLAMA_BASE_URL}")
    uvicorn.run(app, host=HOST, port=PORT)
