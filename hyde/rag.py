"""HyDE RAG: the LLM first writes a hypothetical answer, and that answer (not the
question) is embedded and used to search, since it reads more like the documents do."""
from fastapi import HTTPException
from langchain_core.prompts import ChatPromptTemplate
from langchain_groq import ChatGroq

import core

Library = core.Library

# This system's own LLM: Groq, same model as every other RAG system (reads GROQ_API_KEY).
llm = ChatGroq(model=core.GROQ_MODEL)

# Step 1: question -> hypothetical answer passage
hyde_chain = ChatPromptTemplate.from_messages([
    ("system", "Write a short passage (3-5 sentences) that answers the question, "
               "written like a paragraph from a document."),
    ("human", "{question}"),
]) | llm

# Final step: retrieved documents + question -> answer
answer_chain = ChatPromptTemplate.from_messages([
    ("system", "You are a HyDE RAG assistant. Answer only from the context below. "
               "If the answer isn't there, say so.\n\n"
               "Context:\n{context}"),
    ("human", "{question}"),
]) | llm


async def ask(question, lib, k=4):
    if not lib.chunks:
        return {"answer": core.NO_DOCS, "sources": []}
    try:
        hypothetical = (await hyde_chain.ainvoke({"question": question})).content
        candidates = await lib.store.asimilarity_search(hypothetical, k=core.MAX_TOP_K)
        # Rerank against the real question, so a wrong guess can't pick the final k chunks.
        sources = [d.page_content for d in core.rerank(question, candidates, k)]
        resp = await answer_chain.ainvoke({"context": core.numbered(sources), "question": question})
    except Exception as e:
        raise HTTPException(502, f"Groq API error: {e}")
    return {"answer": resp.content, "sources": sources, "hypothetical": hypothetical}
