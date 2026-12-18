"""Hybrid + Rerank RAG: BM25 keyword search + MiniLM vector search, merged with Reciprocal
Rank Fusion, then a cross-encoder reranks the ~10-20 candidates down to the best k (top-k from the UI)."""
from fastapi import HTTPException
from langchain_core.prompts import ChatPromptTemplate
from langchain_groq import ChatGroq

import core

Library = core.Library

# This system's own LLM: Groq, same model as every other RAG system (reads GROQ_API_KEY).
llm = ChatGroq(model=core.GROQ_MODEL)

prompt = ChatPromptTemplate.from_messages([
    ("system", "You are a hybrid RAG assistant. The context below was found by keyword and meaning "
               "search, then reranked. Answer only from it. If the answer isn't there, say so.\n\n"
               "Context:\n{context}"),
    ("human", "{question}"),
])
chain = prompt | llm  # documents + question -> answer


async def ask(question, lib, k=4):
    if not lib.hybrid:
        return {"answer": core.NO_DOCS, "sources": []}
    sources = [d.page_content for d in await lib.hybrid_search(question, k)]  # hybrid search + rerank to k
    try:
        resp = await chain.ainvoke({"context": core.numbered(sources), "question": question})
    except Exception as e:
        raise HTTPException(502, f"Groq API error: {e}")
    return {"answer": resp.content, "sources": sources}
