"""PageIndex: vectorless, reasoning-based RAG (SDK: https://docs.pageindex.ai/sdk).

  1. Index  - uploaded PDF / Word / PowerPoint files go to PageIndex cloud, which builds a
              table-of-contents tree for each one (sections, page ranges, summaries).
  2. Pick   - our Groq LLM reads the trees and reasons about which sections hold the answer.
  3. Read   - we fetch just those pages from PageIndex.
  4. Answer - our Groq LLM answers from those pages, citing page numbers.
No embeddings or similarity search. Needs PAGEINDEX_API_KEY in .env.
(The folder isn't called "pageindex" so it doesn't hide the SDK package of that name.)"""
import asyncio
import os
import tempfile

from fastapi import HTTPException
from langchain_core.prompts import ChatPromptTemplate
from langchain_groq import ChatGroq
from pageindex import PageIndexClient
from pydantic import BaseModel

import core

SUPPORTED = {".pdf", ".doc", ".docx", ".pptx"}  # what PageIndex cloud indexes
MAX_PAGE_CHARS = 3000  # per page, keeps prompts inside Groq's free-tier token limit
key = os.getenv("PAGEINDEX_API_KEY")
client = PageIndexClient(api_key=key) if key else None

# This system's own LLM: Groq, same model as every other RAG system (reads GROQ_API_KEY).
llm = ChatGroq(model=core.GROQ_MODEL)


class Pick(BaseModel):
    thinking: str        # why these sections
    section_ids: list[str]


# Step 2: table of contents + question -> which sections to open
picker = ChatPromptTemplate.from_messages([
    ("system", "You are a PageIndex RAG assistant. Below is the table of contents of each document. "
               "Pick the ids of the sections (at most {k}) most likely to contain the answer."),
    ("human", "Question: {question}\n\nTable of contents:\n{toc}"),
]) | llm.with_structured_output(Pick)

# Step 4: pages + question -> answer
answer_chain = ChatPromptTemplate.from_messages([
    ("system", "You are a PageIndex RAG assistant. The context below holds the pages chosen from the "
               "table of contents. Answer only from it and mention the page numbers you used. "
               "If the answer isn't there, say so.\n\n"
               "Context:\n{context}"),
    ("human", "{question}"),
]) | llm


def submit_one(filename, data):
    with tempfile.TemporaryDirectory() as d:  # the SDK takes a file path
        path = os.path.join(d, os.path.basename(filename))
        with open(path, "wb") as f:
            f.write(data)
        return client.submit_document(path)["doc_id"]  # returns at once; indexing continues in the cloud


class Library:
    """One page's documents in PageIndex cloud (files[i] is the name of doc_ids[i]).
    The app forgets the ids on restart; the files stay in your PageIndex account."""

    def __init__(self):
        self.files, self.doc_ids = [], []

    async def add(self, items):
        indexed, skipped = [], []
        for name, data in items:
            if not client:
                skipped.append({"file": name, "reason": "PageIndex: PAGEINDEX_API_KEY not set"})
            elif os.path.splitext(name or "")[1].lower() not in SUPPORTED:
                skipped.append({"file": name, "reason": "PageIndex only takes PDF, Word, PowerPoint"})
            else:
                try:
                    self.doc_ids.append(await asyncio.to_thread(submit_one, name, data))
                    self.files.append(name)
                    indexed.append(name)
                except Exception as e:
                    skipped.append({"file": name, "reason": f"PageIndex upload failed: {e}"})
        return {"indexed": indexed, "skipped": skipped}


def table_of_contents(docs):
    """docs: [(name, doc_id)] -> (outline text for the LLM, {section id: (name, doc_id, pages, title)})."""
    lines, sections = [], {}

    def walk(nodes, name, doc_id, n, depth):
        for node in nodes:
            sid = f"{n}.{node['node_id']}"
            pages = f"{node.get('start_index')}-{node.get('end_index')}"
            summary = " ".join((node.get("summary") or node.get("prefix_summary") or "").split())[:150]
            lines.append(f"{'  ' * depth}[{sid}] {node['title']} (pages {pages}): {summary}")
            sections[sid] = (name, doc_id, pages, node["title"])
            walk(node.get("nodes") or [], name, doc_id, n, depth + 1)

    for n, (name, doc_id) in enumerate(docs):
        lines.append(f"Document {n}: {name}")
        walk(client.get_tree(doc_id, node_summary=True, include_text=False)["result"], name, doc_id, n, 1)
    return "\n".join(lines), sections


def read_pages(picked):
    """Fetch the text of each picked section's pages from PageIndex."""
    sources = []
    for name, doc_id, pages, title in picked:
        for page in client.get_page_content(doc_id, pages):
            sources.append(f"{name}, page {page['page_index']} ({title})\n{page['markdown'][:MAX_PAGE_CHARS]}")
    return sources


async def ask(question, lib, k=4):  # top-k = the most sections the LLM may open
    if not lib.doc_ids:
        return {"answer": "No PDF, Word or PowerPoint on this page yet (PageIndex only indexes those).",
                "sources": []}
    try:
        status = await asyncio.to_thread(lambda: [client.get_document(d)["status"] for d in lib.doc_ids])
        ready = [(name, d) for name, d, s in zip(lib.files, lib.doc_ids, status) if s == "completed"]
        if not ready:
            return {"answer": "PageIndex is still indexing your documents. Try again in a minute.", "sources": [],
                    "trace": [f"{name}: {s}" for name, s in zip(lib.files, status)], "pending": True}
        toc, sections = await asyncio.to_thread(table_of_contents, ready)                    # 1. tree
        pick = await picker.ainvoke({"question": question, "toc": toc, "k": k})               # 2. reason
        picked = [sections[s] for s in dict.fromkeys(pick.section_ids) if s in sections][:k]
        sources = await asyncio.to_thread(read_pages, picked)                                 # 3. read
        resp = await answer_chain.ainvoke({"context": core.numbered(sources), "question": question})  # 4. answer
    except Exception as e:
        raise HTTPException(502, f"PageIndex/Groq error: {e}")
    trace = [f"searched the table of contents of {len(ready)} document(s)", f"thinking: {pick.thinking}"]
    trace += [f"opened: {name}, pages {pages} ({title})" for name, _, pages, title in picked] or ["opened: nothing relevant"]
    return {"answer": resp.content, "sources": sources, "trace": trace}
