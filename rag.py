"""RAG pipeline (LangChain): PDF -> chunks -> embeddings -> vector store -> relevant passages."""
import hashlib, io, json, os, time
from urllib import error, request as urlrequest

from langchain_core.documents import Document
from langchain_core.embeddings import Embeddings
from langchain_core.vectorstores import InMemoryVectorStore
from langchain_text_splitters import RecursiveCharacterTextSplitter
from pypdf import PdfReader

API = "https://generativelanguage.googleapis.com/v1beta/models/"
_cache = {}  # file hash -> (store, chunks), so the same PDF is indexed only once


def call_gemini(path, payload, tries=6, timeout=90):
    """POST to Gemini, waiting and retrying when it is busy or rate limited."""
    key = os.getenv("GEMINI_API_KEY", "").strip()
    if not key:
        raise RuntimeError("GEMINI_API_KEY is missing in .env")
    for n in range(tries):
        req = urlrequest.Request(API + path, data=json.dumps(payload).encode(),
                                 headers={"Content-Type": "application/json", "x-goog-api-key": key})
        try:
            with urlrequest.urlopen(req, timeout=timeout) as res:
                return json.load(res)
        except error.HTTPError as e:
            if e.code in (429, 500, 503) and n < tries - 1:
                time.sleep(min(10 * (n + 1), 40))
                continue
            raise RuntimeError(f"Gemini error {e.code}: {e.read().decode(errors='replace')[:300]}")
        except (TimeoutError, error.URLError) as e:
            if n == tries - 1:
                raise RuntimeError(f"Gemini did not respond ({e}). Check your internet or try again.")


class GeminiEmbeddings(Embeddings):
    model = "gemini-embedding-001"

    def _embed(self, texts, task):
        out = []
        for i in range(0, len(texts), 20):
            reqs = [{"model": f"models/{self.model}", "taskType": task, "outputDimensionality": 768,
                     "content": {"parts": [{"text": t}]}} for t in texts[i:i + 20]]
            reply = call_gemini(f"{self.model}:batchEmbedContents", {"requests": reqs})
            out += [e["values"] for e in reply["embeddings"]]
        return out

    def embed_documents(self, texts):
        return self._embed(texts, "RETRIEVAL_DOCUMENT")

    def embed_query(self, text):
        return self._embed([text], "RETRIEVAL_QUERY")[0]


def _index(raw):
    key = hashlib.sha256(raw).hexdigest()
    if key not in _cache:
        pages = [Document(page_content=p.extract_text() or "", metadata={"page": n})
                 for n, p in enumerate(PdfReader(io.BytesIO(raw)).pages, 1)]
        splitter = RecursiveCharacterTextSplitter(chunk_size=3000, chunk_overlap=300)
        chunks = splitter.split_documents([p for p in pages if p.page_content.strip()])
        if not chunks:
            raise ValueError("No text found in this PDF. It may be scanned; upload page photos instead.")
        if len(chunks) > 600:
            raise ValueError("This PDF is too large for the free tier. Split it into parts.")
        store = InMemoryVectorStore(GeminiEmbeddings())
        store.add_documents(chunks)
        if len(_cache) >= 5:
            _cache.pop(next(iter(_cache)))
        _cache[key] = (store, chunks)
    return _cache[key]


def retrieve(raw, query, k=14):
    """Passages for the topic; with no topic, an even sample across the whole document."""
    store, chunks = _index(raw)
    if query.strip():
        docs = store.similarity_search(query, k=k)
    else:
        step = max(1.0, len(chunks) / 24)
        docs = [chunks[int(i * step)] for i in range(min(24, len(chunks)))]
    docs = sorted(docs, key=lambda d: d.metadata["page"])
    return "\n\n".join(f"[Page {d.metadata['page']}]\n{d.page_content}" for d in docs)
