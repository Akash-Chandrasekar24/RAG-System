"""One server + UI for all RAG systems. Each system has its own page with its own documents
and chats; the Compare page has one shared document set and runs several systems side by
side. Chat history in SQLite; response cache and guardrails can each be turned on/off per
request. Run: python server.py -> http://localhost:8080"""
import asyncio
import json
import os
import re
import sqlite3
import time
import uuid

from fastapi import FastAPI, HTTPException, UploadFile
from fastapi.responses import FileResponse
from langchain_core.prompts import ChatPromptTemplate
from langchain_groq import ChatGroq
from pydantic import BaseModel, Field

import core
from crag import rag as crag
from hybrid import rag as hybrid
from hyde import rag as hyde
from naive import rag as naive
from pageindex_rag import rag as pageindex
from selfrag import rag as selfrag

SYSTEMS = {"naive": naive, "hybrid": hybrid, "hyde": hyde, "crag": crag, "selfrag": selfrag, "pageindex": pageindex}
RAW_MODES = {"naive"}  # vanilla baseline: question as typed, no guardrails, history rewrite or cache
BLOCKED = "Blocked by guardrails: this looks like a prompt-injection attempt."
MAX_QUESTION = 2000

# Each system's page has its own documents. The Compare page has one library per kind
# (vector store, PageIndex), shared by all systems, so its uploads are embedded only once.
libraries = {name: system.Library() for name, system in SYSTEMS.items()}
compare = {kind: kind() for kind in dict.fromkeys(system.Library for system in SYSTEMS.values())}
PAGES = [*SYSTEMS, "compare"]


def library(page, mode):
    return compare[SYSTEMS[mode].Library] if page == "compare" else libraries[page]


def page_libraries(page):
    if page not in PAGES:
        raise HTTPException(404, "Unknown page")
    return list(compare.values()) if page == "compare" else [libraries[page]]


def page_files(page):
    return list(dict.fromkeys(f for lib in page_libraries(page) for f in lib.files))


api = FastAPI()
ui = lambda: FileResponse("ui.html")  # noqa: E731
api.get("/")(ui)
for page in PAGES:
    api.get(f"/{page}")(ui)


@api.post("/api/pages/{page}/upload")
async def upload(page: str, files: list[UploadFile]):
    libs = page_libraries(page)
    items = [(f.filename, await f.read()) for f in files]
    results = await asyncio.gather(*(lib.add(items) for lib in libs))
    indexed = [name for name, _ in items if any(name in r["indexed"] for r in results)]
    return {"indexed": indexed, "skipped": [s for r in results for s in r["skipped"]], "files": page_files(page)}


@api.get("/api/pages/{page}/docs")
async def docs(page: str):
    return {"files": page_files(page)}


# All endpoints are async, so they share the event-loop thread and this one connection safely.
db = sqlite3.connect(os.getenv("RAG_DB", "rag.db"), check_same_thread=False)
db.row_factory = sqlite3.Row
db.executescript("""
CREATE TABLE IF NOT EXISTS sessions (id TEXT PRIMARY KEY, title TEXT, created REAL);
CREATE TABLE IF NOT EXISTS messages (
    id INTEGER PRIMARY KEY, session_id TEXT, role TEXT, content TEXT, meta TEXT, created REAL);
""")
try:  # chats from before pages existed ran side by side, so they belong to Compare
    db.execute("ALTER TABLE sessions ADD COLUMN page TEXT NOT NULL DEFAULT 'compare'")
except sqlite3.OperationalError:
    pass  # column already there

# --- Guardrails ------------------------------------------------------------------------
# ponytail: regex guardrails catch the obvious cases only; use Llama Guard / Presidio for real coverage
INJECTION = re.compile(
    r"ignore (all |any )?(the )?(previous|prior|above|earlier) (instructions|prompts|rules)"
    r"|(reveal|show|print|repeat) (me )?(your|the) (system )?prompt|you are now|jailbreak|developer mode",
    re.I)
PII = {  # order matters: card numbers before the looser phone pattern
    "EMAIL": re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+"),
    "CARD": re.compile(r"\b\d(?:[ -]?\d){12,15}\b"),
    "PHONE": re.compile(r"(?<![\w-])\+?\d{1,3}[ -]?\d{3,5}[ -]?\d{4,6}\b"),
}


def redact(text):
    for name, rx in PII.items():
        text = rx.sub(f"[{name} REDACTED]", text)
    return text


# --- Cache -----------------------------------------------------------------------------
# ponytail: in-memory exact-match cache; a semantic cache (embed + similarity threshold) would also hit paraphrases
cache = {}

# The server's own LLM, only for rewriting follow-ups ("and why?") into standalone questions.
# Same Groq model as the RAG systems; each RAG system has its own LLM in its rag.py.
llm = ChatGroq(model=core.GROQ_MODEL)
condense = ChatPromptTemplate.from_messages([
    ("system", "Rewrite the user's latest message as a standalone question using the chat history "
               "for context. If it is already standalone, return it unchanged. Reply with the question only."),
    ("human", "Chat history:\n{history}\n\nLatest message: {question}"),
]) | llm


class Chat(BaseModel):
    session_id: str
    question: str
    modes: list[str] = []  # Compare page only; a system's page always runs that system
    cache: bool = True
    guardrails: bool = True
    top_k: int = Field(4, ge=1, le=core.MAX_TOP_K)  # how many chunks each system uses (UI slider)


def save(session_id, role, content, meta):
    db.execute("INSERT INTO messages (session_id, role, content, meta, created) VALUES (?, ?, ?, ?, ?)",
               (session_id, role, content, json.dumps(meta), time.time()))
    db.commit()


async def run_mode(page, mode, question, use_cache, guard, k):
    lib = library(page, mode)
    key = (page, mode, question.lower(), len(lib.files), guard, k)  # file count: new uploads invalidate
    if use_cache and key in cache:
        return {**cache[key], "cached": True}
    start = time.perf_counter()
    try:
        result = {"mode": mode, "top_k": k, **await SYSTEMS[mode].ask(question, lib, k)}
    except HTTPException as e:
        return {"mode": mode, "error": str(e.detail), "cached": False}
    if guard:
        result["answer"] = redact(result["answer"])
    result["latency"] = round(time.perf_counter() - start, 2)
    if use_cache and not result.get("pending"):  # don't cache "still indexing"
        cache[key] = result
    return {**result, "cached": False}


@api.post("/api/pages/{page}/sessions")
async def create_session(page: str):
    page_libraries(page)  # 404 on unknown page
    sid = uuid.uuid4().hex
    db.execute("INSERT INTO sessions (id, title, created, page) VALUES (?, ?, ?, ?)",
               (sid, "New chat", time.time(), page))
    db.commit()
    return {"id": sid, "title": "New chat"}


@api.get("/api/pages/{page}/sessions")
async def list_sessions(page: str):
    rows = db.execute("SELECT id, title FROM sessions WHERE page = ? ORDER BY created DESC", (page,))
    return [dict(r) for r in rows]


@api.get("/api/sessions/{sid}/messages")
async def get_messages(sid: str):
    rows = db.execute("SELECT role, content, meta FROM messages WHERE session_id = ? ORDER BY id", (sid,))
    return [{"role": r["role"], "content": r["content"], "meta": json.loads(r["meta"])} for r in rows]


@api.delete("/api/sessions/{sid}")
async def delete_session(sid: str):
    db.execute("DELETE FROM messages WHERE session_id = ?", (sid,))
    db.execute("DELETE FROM sessions WHERE id = ?", (sid,))
    db.commit()
    return {"ok": True}


@api.delete("/api/cache")
async def clear_cache():
    cache.clear()
    return {"ok": True}


@api.post("/api/chat")
async def chat(body: Chat):
    question = body.question.strip()
    if not question or len(question) > MAX_QUESTION:  # always enforced, guardrails toggle or not
        raise HTTPException(400, f"Question must be 1-{MAX_QUESTION} characters")
    session = db.execute("SELECT title, page FROM sessions WHERE id = ?", (body.session_id,)).fetchone()
    if not session:
        raise HTTPException(404, "Session not found")
    page = session["page"]
    modes = [m for m in dict.fromkeys(body.modes) if m in SYSTEMS] if page == "compare" else [page]
    if not modes:
        raise HTTPException(400, f"Pick at least one of: {', '.join(SYSTEMS)}")

    raw = question
    guarded = [m for m in modes if m not in RAW_MODES]
    notes, blocked = [], False
    if guarded and body.guardrails:
        if INJECTION.search(question):
            blocked = True
            notes.append("prompt injection blocked")
        else:
            redacted = redact(question)
            if redacted != question:
                notes.append("PII redacted from question")
                question = redacted

    history = db.execute("SELECT role, content, meta FROM messages WHERE session_id = ? ORDER BY id DESC LIMIT 6",
                         (body.session_id,)).fetchall()[::-1]
    standalone = question
    if history and guarded and not blocked:
        lines = [f"{r['role'].title()}: {r['content'][:600]}" for r in history]
        try:
            standalone = (await condense.ainvoke({"history": "\n".join(lines), "question": question})).content.strip()
        except Exception:
            notes.append("couldn't rewrite follow-up with history; used question as typed")

    save(body.session_id, "user", question, {"standalone": standalone, "guardrails": notes})
    if session["title"] == "New chat":
        db.execute("UPDATE sessions SET title = ? WHERE id = ?", (question[:50], body.session_id))
        db.commit()

    async def run(m):
        if m in RAW_MODES:
            return await run_mode(page, m, raw, use_cache=False, guard=False, k=body.top_k)
        if blocked:
            return {"mode": m, "answer": BLOCKED, "blocked": True}
        return await run_mode(page, m, standalone, body.cache, body.guardrails, k=body.top_k)

    results = await asyncio.gather(*(run(m) for m in modes))
    for r in results:
        save(body.session_id, "assistant", r.get("answer") or r.get("error", ""), r)
    return {"question": question, "standalone": standalone, "guardrails": notes, "results": results}


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(api, port=8080)
