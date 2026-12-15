import numpy as np
from sklearn.feature_extraction.text import TfidfVectorizer

docs = [
    "Python lists store items and support slicing and loops.",
    "REST APIs use GET to read data and POST to create new items.",
    "RAG splits documents into chunks and retrieves relevant context.",
    "Cosine similarity measures how close two text vectors are.",
]

vec = TfidfVectorizer()
doc_vecs = vec.fit_transform(docs).toarray()
print("vector shape:", doc_vecs.shape)

query = "how does RAG find similar text?"
q_vec = vec.transform([query]).toarray()[0]

norms = np.linalg.norm(doc_vecs, axis=1) * np.linalg.norm(q_vec)
scores = np.where(norms > 0, (doc_vecs @ q_vec) / norms, 0.0)
for i, s in enumerate(scores):
    print(f"doc {i}: score={round(float(s), 3)}")

top_ids = np.argsort(scores)[::-1][:2]
context = "\n".join(docs[i] for i in top_ids)
messages = [
    {"role": "system", "content": "Answer using only the given context."},
    {"role": "user", "content": f"Context:\n{context}\n\nQuestion: {query}"},
]
print("top context:")
print(context)
print("prompt roles:", [m["role"] for m in messages])
