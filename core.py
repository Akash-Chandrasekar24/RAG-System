"""Shared pieces every RAG system uses: MiniLM embeddings, the cross-encoder reranker,
file -> text extraction, and Library: one page's documents in a vector store.
The LLM is NOT shared: each RAG system creates its own Groq LLM in its rag.py, all with
the same model (GROQ_MODEL below)."""
import asyncio
import io
import os

import pypdfium2 as pdfium
from dotenv import load_dotenv
from langchain_classic.retrievers import EnsembleRetriever
from langchain_community.cross_encoders import HuggingFaceCrossEncoder
from langchain_community.retrievers import BM25Retriever
from langchain_core.vectorstores import InMemoryVectorStore
from langchain_huggingface import HuggingFaceEmbeddings
from langchain_text_splitters import RecursiveCharacterTextSplitter
from markitdown import MarkItDown

load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"))
if not os.getenv("GROQ_API_KEY"):
    raise SystemExit("GROQ_API_KEY is not set. Put GROQ_API_KEY=gsk_... in a .env file in this folder "
                     "(get a key at https://console.groq.com/keys), then start again.")

NO_DOCS = "No documents on this page yet. Upload some first."
GROQ_MODEL = os.getenv("GROQ_MODEL", "openai/gpt-oss-20b")  # the one model every RAG system's LLM uses
# ONNX runtime: same MiniLM vectors as PyTorch, ~4x faster on CPU
embeddings = HuggingFaceEmbeddings(
    model_name="sentence-transformers/all-MiniLM-L6-v2",
    model_kwargs={"backend": "onnx", "model_kwargs": {"file_name": "onnx/model.onnx"}},
)
cross_encoder = HuggingFaceCrossEncoder(model_name="cross-encoder/ms-marco-MiniLM-L-6-v2")
splitter = RecursiveCharacterTextSplitter(chunk_size=800, chunk_overlap=100)
converter = MarkItDown()
MAX_TOP_K = 10  # top-k (chosen in the UI) can be 1..10; searches fetch 10 candidates so any k fits


def numbered(docs):
    return "\n\n".join(f"<doc id={i}>\n{d}\n</doc>" for i, d in enumerate(docs))


def rerank(question, docs, k):
    """The cross-encoder reads the question and each chunk together and scores how well the
    chunk answers it (more accurate than vector similarity). Keep the best k chunks."""
    scores = cross_encoder.score([(question, d.page_content) for d in docs])
    ranked = sorted(zip(scores, docs), key=lambda pair: pair[0], reverse=True)
    return [doc for _, doc in ranked[:k]]


def extract_text(filename, data):
    """PDF, Word, PowerPoint, Excel, HTML, CSV, JSON, Outlook .msg ... -> text via MarkItDown;
    anything else is accepted if it is valid UTF-8 text (code, logs, .txt with odd extensions)."""
    ext = os.path.splitext(filename or "")[1].lower()
    if ext == ".pdf":  # pypdfium2 is ~150x faster than MarkItDown's pdfminer on PDFs
        try:
            doc = pdfium.PdfDocument(data)
        except pdfium.PdfiumError:
            raise ValueError("unreadable or encrypted PDF") from None
        try:
            return "\n\n".join(page.get_textpage().get_text_range() for page in doc)
        finally:
            doc.close()
    try:
        return converter.convert_stream(io.BytesIO(data), file_extension=ext).text_content
    except Exception:
        try:
            return data.decode("utf-8")
        except UnicodeDecodeError:
            raise ValueError("unsupported file type") from None


class Library:
    """One page's documents: chunks in a MiniLM vector store, plus a hybrid retriever
    (BM25 keyword + vector search merged with Reciprocal Rank Fusion).
    In memory, so it's empty again after a restart."""

    def __init__(self):
        self.files, self.chunks, self.hybrid = [], [], None
        self.store = InMemoryVectorStore(embeddings)

    async def add(self, items):
        """items: [(filename, bytes)]. Files convert in parallel; new chunks embed in one batch."""
        async def convert(name, data):
            try:
                return await asyncio.to_thread(extract_text, name, data)
            except ValueError as e:
                return e

        indexed, skipped, new = [], [], []
        for (name, _), text in zip(items, await asyncio.gather(*(convert(n, d) for n, d in items))):
            texts = [] if isinstance(text, ValueError) else splitter.split_text(text)
            if isinstance(text, ValueError):
                skipped.append({"file": name, "reason": str(text)})
            elif not texts:
                skipped.append({"file": name, "reason": "no text found (scanned PDF/image? needs OCR)"})
            else:
                new.extend(texts)
                indexed.append(name)
        if new:
            await self.store.aadd_texts(new)
            self.chunks.extend(new)
            self.files.extend(indexed)
            # ponytail: BM25 rebuilt on every upload; fine for thousands of chunks
            self.hybrid = EnsembleRetriever(retrievers=[BM25Retriever.from_texts(self.chunks, k=MAX_TOP_K),
                                                        self.store.as_retriever(search_kwargs={"k": MAX_TOP_K})],
                                            weights=[0.5, 0.5])
        return {"indexed": indexed, "skipped": skipped}

    async def hybrid_search(self, question, k):
        """Hybrid search (10 keyword + 10 vector candidates), reranked down to the best k chunks."""
        candidates = await self.hybrid.ainvoke(question)
        return await asyncio.to_thread(rerank, question, candidates, k)
