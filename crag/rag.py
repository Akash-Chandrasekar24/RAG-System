"""Corrective RAG (CRAG): after retrieval, the LLM grades which chunks actually help
answer the question, then picks one of three actions:
  - correct   (all chunks relevant)  -> answer from the documents
  - ambiguous (some relevant)        -> relevant chunks + web search results
  - incorrect (none relevant)        -> rewrite the query and answer from web search
Retrieves with the page's hybrid retriever + reranker."""
import asyncio

from ddgs import DDGS
from fastapi import HTTPException
from langchain_core.prompts import ChatPromptTemplate
from langchain_groq import ChatGroq
from pydantic import BaseModel

import core

Library = core.Library

# This system's own LLM: Groq, same model as every other RAG system (reads GROQ_API_KEY).
llm = ChatGroq(model=core.GROQ_MODEL)


class Grade(BaseModel):
    relevant_ids: list[int]


grader = ChatPromptTemplate.from_messages([
    ("system", "Return the ids of the documents that help answer the question. "
               "Return an empty list if none do."),
    ("human", "{docs}\n\nQuestion: {question}"),
]) | llm.with_structured_output(Grade)

rewriter = ChatPromptTemplate.from_messages([
    ("system", "Turn the question into a short web search query. Reply with the query only."),
    ("human", "{question}"),
]) | llm

answer_chain = ChatPromptTemplate.from_messages([
    ("system", "You are a corrective RAG assistant. The context below holds the relevant documents "
               "and, if needed, web search results. Answer only from it. If the answer isn't there, "
               "say so.\n\n"
               "Context:\n{context}"),
    ("human", "{question}"),
]) | llm


def web_search(query, n=3):
    try:
        results = DDGS().text(query, max_results=n)
    except Exception:  # DuckDuckGo rate-limits and raises on "no results"; treat both as empty
        return []
    return [f"{r['title']}\n{r['body']}\n(source: {r['href']})" for r in results]


async def ask(question, lib, k=4):
    try:
        docs = [d.page_content for d in await lib.hybrid_search(question, k)] if lib.hybrid else []
        ids = (await grader.ainvoke({"docs": core.numbered(docs), "question": question})).relevant_ids if docs else []
        relevant = [docs[i] for i in sorted(set(ids)) if 0 <= i < len(docs)]

        action = "correct" if docs and len(relevant) == len(docs) else "ambiguous" if relevant else "incorrect"
        web_query = None
        if action != "correct":
            web_query = (await rewriter.ainvoke({"question": question})).content.strip().strip('"')
            relevant += await asyncio.to_thread(web_search, web_query)
        if not relevant:
            return {"answer": "Nothing relevant found in the documents or on the web.", "sources": [],
                    "action": action, "web_query": web_query}
        resp = await answer_chain.ainvoke({"context": core.numbered(relevant), "question": question})
    except Exception as e:
        raise HTTPException(502, f"Upstream error: {e}")
    return {"answer": resp.content, "sources": relevant, "action": action, "web_query": web_query}
