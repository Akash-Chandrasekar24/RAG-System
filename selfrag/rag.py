"""Self-RAG: the LLM reflects on its own work at each step.
  1. Retrieve?  - decide whether the question needs the documents at all
  2. Relevant?  - grade the retrieved chunks, keep only useful ones
  3. Grounded?  - check the answer is supported by those chunks (else regenerate)
  4. Useful?    - check the answer actually addresses the question (else rewrite query, retry)
Retrieves with the page's hybrid retriever + reranker."""
from fastapi import HTTPException
from langchain_core.prompts import ChatPromptTemplate
from langchain_groq import ChatGroq
from pydantic import BaseModel

import core

Library = core.Library
MAX_ROUNDS = 3

# This system's own LLM: Groq, same model as every other RAG system (reads GROQ_API_KEY).
# It plays every role below: judge, rewriter and answerer.
llm = ChatGroq(model=core.GROQ_MODEL)


class Verdict(BaseModel):
    yes: bool


class Grade(BaseModel):
    relevant_ids: list[int]


def structured(system, schema):
    return ChatPromptTemplate.from_messages([("system", system), ("human", "{input}")]) \
        | llm.with_structured_output(schema)


needs_retrieval = structured(  # step 1
    "Does this question need the user's documents? Greetings, chit-chat and maths don't. "
    "yes=true if it does.", Verdict)
grade_docs = structured(  # step 2
    "Return the ids of the documents that help answer the question. Return an empty list if none do.", Grade)
is_grounded = structured(  # step 3
    "yes=true only if every claim in the answer is supported by the documents.", Verdict)
is_useful = structured(  # step 4
    "yes=true if the answer really answers the question (not 'I don't know').", Verdict)
rewrite = ChatPromptTemplate.from_messages([
    ("system", "Rewrite the question so a document search finds better matches. Reply with the question only."),
    ("human", "{input}"),
]) | llm
direct = ChatPromptTemplate.from_messages([("human", "{input}")]) | llm  # no-retrieval answer
answer_chain = ChatPromptTemplate.from_messages([
    ("system", "You are a self-RAG assistant. Answer only from the context below; every claim will be "
               "checked against it. If the answer isn't there, say so.\n\n"
               "Context:\n{context}"),
    ("human", "{question}"),
]) | llm


async def ask(question, lib, k=4):
    trace = []
    try:
        if not lib.hybrid or not (await needs_retrieval.ainvoke({"input": question})).yes:
            trace.append("retrieve: no")
            return {"answer": (await direct.ainvoke({"input": question})).content, "sources": [], "trace": trace}

        query, best = question, None  # best = last answer that passed the grounding check
        for round_ in range(1, MAX_ROUNDS + 1):
            docs = [d.page_content for d in await lib.hybrid_search(query, k)]
            ids = (await grade_docs.ainvoke({"input": f"{core.numbered(docs)}\n\nQuestion: {question}"})).relevant_ids
            relevant = [docs[i] for i in sorted(set(ids)) if 0 <= i < len(docs)]
            trace.append(f"round {round_}: query={query!r}, relevant {len(relevant)}/{len(docs)}")

            if relevant:
                answer = (await answer_chain.ainvoke({"context": core.numbered(relevant), "question": question})).content
                check = f"<documents>\n{core.numbered(relevant)}\n</documents>\n<answer>\n{answer}\n</answer>"
                if not (await is_grounded.ainvoke({"input": check})).yes:
                    trace.append("  grounded: no -> regenerating")
                    continue  # ponytail: retries with the same query; a stricter prompt could follow
                trace.append("  grounded: yes")
                best = (answer, relevant)
                if (await is_useful.ainvoke({"input": f"Question: {question}\nAnswer: {answer}"})).yes:
                    trace.append("  useful: yes -> done")
                    return {"answer": answer, "sources": relevant, "trace": trace}
                trace.append("  useful: no")

            query = (await rewrite.ainvoke({"input": query})).content.strip().strip('"')
    except Exception as e:
        raise HTTPException(502, f"Groq API error: {e}")
    trace.append("gave up after max rounds")
    if best:
        return {"answer": best[0], "sources": best[1], "trace": trace}
    return {"answer": "I couldn't find a well-supported answer in the documents.", "sources": [], "trace": trace}
