"""
semantic_index.py

Provides "meaning-based" search on top of the chunk text, so a query
phrased differently than the source document can still match it.

Two backends, chosen automatically:

1. PREFERRED: sentence-transformers ("all-MiniLM-L6-v2"). Produces real
   dense embeddings. Requires a one-time model download (~80MB) the
   first time it runs on a machine with internet access; after that it
   runs fully offline, satisfying the "no API cost" / "runs offline"
   requirement.

2. FALLBACK: scikit-learn TF-IDF + TruncatedSVD (a classic "latent
   semantic" model). No downloads required at all, works on fully
   offline machines. Lower quality than real embeddings but still
   catches synonyms/related terms better than plain keyword matching.

The indexer tries (1) first and silently falls back to (2) if the
model can't be loaded, so the tool works whether or not the machine
it's running on has outbound internet access.
"""
import os
import pickle
import numpy as np

BACKEND_TRANSFORMER = "sentence-transformers"
BACKEND_TFIDF = "tfidf_svd"

_MODEL_NAME = "all-MiniLM-L6-v2"


def _try_load_transformer():
    try:
        from sentence_transformers import SentenceTransformer
        model = SentenceTransformer(_MODEL_NAME)
        return model
    except Exception:
        return None


class SemanticIndex:
    def __init__(self):
        self.backend = None
        self.vectors = None          # np.ndarray, shape (n_chunks, dim)
        self.vectorizer = None       # only for tfidf backend
        self.svd = None              # only for tfidf backend
        self._transformer_model = None

    # ---------- building ----------

    def build(self, texts):
        """Builds the semantic index from a list of chunk texts."""
        model = _try_load_transformer()
        if model is not None:
            self.backend = BACKEND_TRANSFORMER
            self._transformer_model = model
            self.vectors = np.array(model.encode(texts, show_progress_bar=False))
            return

        # Fallback: TF-IDF + SVD ("lite" semantic search, no downloads)
        from sklearn.feature_extraction.text import TfidfVectorizer
        from sklearn.decomposition import TruncatedSVD

        self.backend = BACKEND_TFIDF
        self.vectorizer = TfidfVectorizer(
            max_features=20000, stop_words="english", ngram_range=(1, 2)
        )
        tfidf_matrix = self.vectorizer.fit_transform(texts)
        n_components = min(200, max(2, tfidf_matrix.shape[1] - 1), tfidf_matrix.shape[0] - 1)
        n_components = max(n_components, 2)
        self.svd = TruncatedSVD(n_components=n_components, random_state=42)
        self.vectors = self.svd.fit_transform(tfidf_matrix)

    # ---------- querying ----------

    def embed_query(self, query):
        if self.backend == BACKEND_TRANSFORMER:
            return np.array(self._transformer_model.encode([query], show_progress_bar=False))[0]
        elif self.backend == BACKEND_TFIDF:
            tfidf_vec = self.vectorizer.transform([query])
            return self.svd.transform(tfidf_vec)[0]
        raise RuntimeError("Semantic index not built/loaded")

    def scores(self, query):
        """Cosine similarity between query and every chunk vector."""
        q = self.embed_query(query)
        v = self.vectors
        q_norm = q / (np.linalg.norm(q) + 1e-9)
        v_norms = np.linalg.norm(v, axis=1) + 1e-9
        sims = (v @ q_norm) / v_norms
        return sims

    # ---------- persistence ----------

    def save(self, path):
        os.makedirs(path, exist_ok=True)
        np.save(os.path.join(path, "vectors.npy"), self.vectors)
        with open(os.path.join(path, "backend.txt"), "w") as f:
            f.write(self.backend)
        if self.backend == BACKEND_TFIDF:
            with open(os.path.join(path, "vectorizer.pkl"), "wb") as f:
                pickle.dump(self.vectorizer, f)
            with open(os.path.join(path, "svd.pkl"), "wb") as f:
                pickle.dump(self.svd, f)

    def load(self, path):
        self.vectors = np.load(os.path.join(path, "vectors.npy"))
        with open(os.path.join(path, "backend.txt")) as f:
            self.backend = f.read().strip()
        if self.backend == BACKEND_TFIDF:
            with open(os.path.join(path, "vectorizer.pkl"), "rb") as f:
                self.vectorizer = pickle.load(f)
            with open(os.path.join(path, "svd.pkl"), "rb") as f:
                self.svd = pickle.load(f)
        elif self.backend == BACKEND_TRANSFORMER:
            self._transformer_model = _try_load_transformer()
            if self._transformer_model is None:
                raise RuntimeError(
                    "Index was built with sentence-transformers but the model "
                    "can't be loaded now (no internet for first-time download?). "
                    "Re-run indexing on a machine with internet access, or "
                    "delete the index/ folder to rebuild with the offline "
                    "TF-IDF fallback."
                )
