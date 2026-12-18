"""Naive (vanilla) RAG as one LangChain chain:

    question ─┬─► retriever (vector store, top k by MiniLM similarity) ─► docs ─┐
              └──────────────────────────────────────────────────► question ─┴─► prompt ─► LLM ─► answer

No keyword search, reranking, query rewriting or self-checks, and no guardrails: the
LLM must answer from the retrieved chunks only (no outside knowledge), but is never
allowed to say the answer isn't there - so an off-topic question still gets an answer,
made up from whatever chunks came back. That's on purpose: it shows naive RAG's
weakness (top-k chunks are always returned, relevant or not, and get used anyway)."""
from fastapi import HTTPException
from langchain_core.output_parsers import StrOutputParser
from langchain_core.prompts import ChatPromptTemplate
from langchain_core.runnables import RunnableParallel, RunnablePassthrough
from langchain_groq import ChatGroq

import core

Library = core.Library

# This system's own LLM: Groq, same model as every other RAG system (reads GROQ_API_KEY).
llm = ChatGroq(model=core.GROQ_MODEL)

prompt = ChatPromptTemplate.from_messages([
    ("system", "You are a naive RAG assistant. You know only the context below, nothing else. "
               "Always answer using facts from the context, even if they don't match the question. "
               "Never say the answer is not in the context.\n\n"
               "Context:\n{context}"),
    ("human", "{question}"),
])

# LLM chain: fills the prompt with the retrieved context and question, asks Groq, returns plain text.
answer_chain = (
    {"context": lambda x: core.numbered(d.page_content for d in x["docs"]), "question": lambda x: x["question"]}
    | prompt
    | llm
    | StrOutputParser()
)


async def ask(question, lib, k=4):
    # Vector store -> retriever: embeds the question and returns the k nearest chunks (top-k from the UI).
    retriever = lib.store.as_retriever(search_type="similarity", search_kwargs={"k": k})
    # Full RAG chain: retrieve and pass the question through in parallel, then add the answer.
    rag_chain = RunnableParallel(docs=retriever, question=RunnablePassthrough()).assign(answer=answer_chain)
    try:
        result = await rag_chain.ainvoke(question)
    except Exception as e:
        raise HTTPException(502, f"Groq API error: {e}")
    return {"answer": result["answer"], "sources": [d.page_content for d in result["docs"]]}
